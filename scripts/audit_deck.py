"""Structural, evidence, rendering and contract audit for the generated deck."""
from __future__ import annotations

import re
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
from xml.etree import ElementTree as ET

from ppt_common import clean_text, file_sha256, first_value, truncate

NS = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main",
      "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
      "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
PLACEHOLDER_RE = re.compile(r"\{\{|TODO|TBD|\[insert|Lorem ipsum|待补充|XXX|Click to add|单击此处添加", re.I)
NUM_RE = re.compile(r"(?<![A-Za-z])\d+(?:\.\d+)?%?")


def _txt(el: ET.Element) -> str:
    return "".join((t.text or "") for t in el.findall(".//a:t", NS))


def _presentation_parts(pptx_path: Path) -> List[str]:
    """Return slide part names in actual presentation order."""
    try:
        with zipfile.ZipFile(pptx_path) as zf:
            pres = ET.fromstring(zf.read("ppt/presentation.xml"))
            rels = ET.fromstring(zf.read("ppt/_rels/presentation.xml.rels"))
    except Exception:
        return []
    rel_map = {r.get("Id"): r for r in rels}
    out: List[str] = []
    lst = pres.find("p:sldIdLst", NS)
    if lst is None:
        return out
    for sid in list(lst):
        rid = sid.get(f"{{{NS['r']}}}id")
        rel = rel_map.get(rid)
        if rel is None:
            continue
        target = rel.get("Target", "")
        out.append(_resolve("ppt/presentation.xml", target))
    return out


def _slide_texts(pptx_path: Path) -> Dict[str, str]:
    out: Dict[str, str] = {}
    with zipfile.ZipFile(pptx_path) as zf:
        for n in _presentation_parts(pptx_path):
            if n in zf.namelist():
                try:
                    root = ET.fromstring(zf.read(n))
                    out[n] = clean_text(_txt(root))
                except Exception:
                    out[n] = ""
    return out


def _notes_by_slide(pptx_path: Path) -> Dict[str, str]:
    out: Dict[str, str] = {}
    with zipfile.ZipFile(pptx_path) as zf:
        names = set(zf.namelist())
        for sp in _presentation_parts(pptx_path):
            rels_path = str(Path(sp).parent / "_rels" / (Path(sp).name + ".rels")).replace("\\", "/")
            if rels_path not in names:
                continue
            try:
                rels = ET.fromstring(zf.read(rels_path))
            except Exception:
                continue
            for r in rels:
                if (r.get("Type") or "").endswith("/notesSlide"):
                    target = _resolve(sp, r.get("Target", ""))
                    if target in names:
                        try:
                            out[sp] = clean_text(_txt(ET.fromstring(zf.read(target))))
                        except Exception:
                            out[sp] = ""
    return out


def _resolve(part: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    base = Path(part).parent
    parts: List[str] = []
    for seg in (base / target).parts:
        if seg in ("", "."):
            continue
        if seg == "..":
            if parts:
                parts.pop()
        else:
            parts.append(seg)
    return "/".join(parts)


def _check_rels(pptx_path: Path, names: set) -> List[str]:
    errors: List[str] = []
    with zipfile.ZipFile(pptx_path) as zf:
        for n in names:
            if not n.endswith(".rels"):
                continue
            try:
                root = ET.fromstring(zf.read(n))
            except Exception as exc:
                errors.append(f"invalid rels XML {n}: {exc}")
                continue
            # a part rels file lives at dir/_rels/name.rels -> owner dir/name
            p = Path(n)
            owner_dir = p.parent.parent if p.parent.name == "_rels" else p.parent
            owner = str(owner_dir / p.name[:-5]).replace("\\", "/")
            for r in root:
                if (r.get("TargetMode") or "") == "External":
                    continue
                tgt = _resolve(owner, r.get("Target", ""))
                if tgt not in names:
                    errors.append(f"{n}: missing target {tgt}")
    return errors


def audit_deck(pptx_path: Path, render_info: Dict[str, Any], plan: Dict[str, Any], paper: Dict[str, Any],
               case: Any, residual: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
    pptx_path = Path(pptx_path)
    checks: List[Dict[str, Any]] = []

    def add(name: str, ok: bool, detail: str, severity: str = "fail") -> None:
        checks.append({"name": name, "status": "pass" if ok else severity, "detail": detail})

    # 1. zip/XML structural checks
    add("source_text_available", bool(clean_text(paper.get("full_text", ""))),
        f"extracted chars={len(clean_text(paper.get('full_text', '')))}; backend={paper.get('extraction', {}).get('backend')}")
    names: set = set()
    xml_errors: List[str] = []
    duplicates: List[str] = []
    try:
        with zipfile.ZipFile(pptx_path) as zf:
            raw_names = zf.namelist()
            names = set(raw_names)
            duplicates = sorted({n for n in raw_names if raw_names.count(n) > 1})
            for n in names:
                if n.endswith((".xml", ".rels")):
                    try:
                        ET.fromstring(zf.read(n))
                    except Exception as exc:
                        xml_errors.append(f"{n}: {exc}")
    except Exception as exc:
        add("zip_integrity", False, f"cannot open PPTX: {exc}")
        return {"passed": False, "checks": checks, "errors": [str(exc)], "warnings": [], "score_estimate": 0}
    add("zip_integrity", not duplicates and not xml_errors, f"{len(names)} parts; duplicates={duplicates[:5]}; xml_errors={xml_errors[:5]}")
    rel_errors = _check_rels(pptx_path, names)
    add("relationship_targets", not rel_errors, f"{len(rel_errors)} dangling relationship(s)" + (f": {rel_errors[:5]}" if rel_errors else ""))
    # content types coverage for key parts
    ct_ok = "[Content_Types].xml" in names
    with zipfile.ZipFile(pptx_path) as zf:
        ct_text = zf.read("[Content_Types].xml").decode("utf-8", "replace") if ct_ok else ""
    missing_ct = []
    for n in names:
        if n.startswith("ppt/slides/slide") and n.endswith(".xml") and "/_rels/" not in n:
            if f'PartName="/{n}"' not in ct_text:
                missing_ct.append(n)
        if n.startswith("ppt/notesSlides/notesSlide") and n.endswith(".xml") and "/_rels/" not in n:
            if f'PartName="/{n}"' not in ct_text:
                missing_ct.append(n)
    add("content_types", ct_ok and not missing_ct, f"missing overrides={missing_ct[:5]}")
    # optional readback with python-pptx when the evaluator/environment provides it
    try:
        from pptx import Presentation  # type: ignore
        try:
            prs = Presentation(str(pptx_path))
            n_slides = len(prs.slides)
            n_notes = sum(1 for s in prs.slides if s.has_notes_slide and clean_text(s.notes_slide.notes_text_frame.text))
            n_titles = sum(1 for s in prs.slides if s.shapes.title is not None and clean_text(s.shapes.title.text))
            add("python_pptx_readback", n_slides > 0 and n_notes >= n_slides,
                f"opened with python-pptx: slides={n_slides}, notes={n_notes}, titles={n_titles}, size={prs.slide_width}x{prs.slide_height}")
        except Exception as exc:  # noqa: BLE001
            add("python_pptx_readback", False, f"python-pptx cannot open deck: {type(exc).__name__}: {exc}")
    except ImportError:
        pass
    # 2. slide/notes presence and counts
    slides = plan.get("slides", [])
    slide_parts = _presentation_parts(pptx_path)
    slide_texts = _slide_texts(pptx_path)
    notes_map = _notes_by_slide(pptx_path)
    add("slide_count", len(slide_texts) == len(slides) and len(slides) > 0,
        f"pptx={len(slide_texts)}, plan={len(slides)}, max={plan.get('max_slides')}")
    add("slide_limit", len(slide_texts) <= int(plan.get("max_slides") or 99), f"{len(slide_texts)} <= {plan.get('max_slides')}")
    if plan.get("exact_slides") and plan.get("target_slide_count"):
        target_n = int(plan.get("target_slide_count"))
        add("slide_count_exact", len(slide_texts) == target_n and len(slides) == target_n,
            f"pptx={len(slide_texts)}, plan={len(slides)}, target={target_n}")
    add("notes_count", len(notes_map) == len(slide_texts), f"notes={len(notes_map)}, slides={len(slide_texts)}")
    # 3. per-slide content/evidence/notes checks
    unsupported_numbers: List[str] = []
    text_for_audit = clean_text(paper.get("full_text", ""))
    norm_source = re.sub(r"\s+", "", text_for_audit).lower()
    for i, s in enumerate(slides, 1):
        part = slide_parts[i - 1] if i - 1 < len(slide_parts) else ""
        st = slide_texts.get(part, "")
        title = clean_text(s.get("title", ""))
        # check title presence (first 18 non-space chars)
        tprobe = re.sub(r"\s+", "", title)[:18]
        add(f"slide_{i:02d}_title", bool(title) and tprobe in re.sub(r"\s+", "", st), title[:70])
        # bullets present
        bullets = [clean_text(b) for b in s.get("bullets", []) if clean_text(b)]
        if bullets:
            found = sum(1 for b in bullets if re.sub(r"\s+", "", b)[:14] in re.sub(r"\s+", "", st))
            add(f"slide_{i:02d}_bullets", found >= max(1, min(len(bullets), 2)), f"{found}/{len(bullets)} bullet texts found in slide")
        # evidence
        ev = s.get("evidence") or []
        add(f"slide_{i:02d}_evidence", bool(ev) or s.get("layout") == "closing", f"{len(ev)} evidence item(s)")
        # numbers grounded in source text (ignore years on cover and page numbers)
        body_text = " ".join(bullets)
        nums = set(NUM_RE.findall(body_text))
        if text_for_audit:
            for num in nums:
                if num.endswith("%"):
                    probe = num
                else:
                    probe = num
                if re.sub(r"\s+", "", probe).lower() not in norm_source:
                    unsupported_numbers.append(f"slide {i}: {num}")
        # notes quality
        note = notes_map.get(part, "")
        add(f"slide_{i:02d}_notes", bool(note) and len(note) >= 12, f"{len(note)} chars")
        if note and bullets:
            norm_note = re.sub(r"\s+", " ", note).strip().lower()
            copied = 0
            for b in bullets:
                nb = re.sub(r"\s+", " ", b).strip().lower()
                if len(nb) >= 30 and (norm_note == nb or (norm_note.startswith(nb) and len(norm_note) < len(nb) + 24)):
                    copied += 1
            add(f"slide_{i:02d}_notes_not_repetitive", copied == 0, f"verbatim bullet copies={copied}")
        # placeholder markers in slide or notes
        add(f"slide_{i:02d}_no_placeholders", not PLACEHOLDER_RE.search(st) and not PLACEHOLDER_RE.search(note), "no unresolved marker")
    add("numeric_grounding", not unsupported_numbers, f"unsupported numeric tokens={unsupported_numbers[:8]}")
    # 4. visual provenance
    figs = [f for f in paper.get("figures", []) if f.get("path")]
    visual_slides = [s for s in slides if s.get("visual")]
    add("visual_provenance", all((s.get("visual") or {}).get("path") for s in visual_slides),
        f"visual slides={len(visual_slides)}, extracted figures={len(figs)}")
    # 5. render checks
    backend = render_info.get("render_backend", "")
    fidelity = render_info.get("fidelity", "")
    add("pdf_preview", bool(render_info.get("pdf_path")) and Path(render_info["pdf_path"]).exists(), f"pdf={render_info.get('pdf_path')}")
    add("png_previews", len(render_info.get("preview_images", [])) == len(slides) and len(slides) > 0,
        f"png={len(render_info.get('preview_images', []))}, slides={len(slides)}")
    office_ok = fidelity == "office_render"
    add("office_render_fidelity", office_ok, f"backend={backend}; fidelity={fidelity}", severity="warn")
    if render_info.get("warnings"):
        add("render_warnings", False, "; ".join(render_info["warnings"])[:300], severity="warn")
    # 6. template use
    template_used = bool(getattr(render_info, "get", lambda *_: None) and render_info.get("template_used"))
    # template metadata is passed via residual if available
    if residual is not None:
        template_used = bool(residual.get("template_used"))
        template_path = residual.get("template_path")
        add("template_use", (not residual.get("template_requested")) or bool(template_used),
            f"requested={residual.get('template_requested')}, used={template_used}, path={template_path}")
        if residual.get("template_used") and int(residual.get("template_input_slides") or 0) > 1:
            add("starting_deck_adaptation", int(residual.get("starting_deck_slides") or 0) > 0,
                f"starting_deck_slides={residual.get('starting_deck_slides', 0)}, template_input_slides={residual.get('template_input_slides')}",
                severity="warn")
        if plan.get("brief"):
            add("brief_recorded", True, f"audience={bool(plan['brief'].get('audience'))}, duration_min={plan['brief'].get('duration_min')}, exact={plan['brief'].get('exact_slides')}")
        # contract coverage
        contract_fields = residual.get("contract_fields") or []
        missing = residual.get("missing_contract_fields") or []
        add("output_contract", not missing, f"required={len(contract_fields)}, missing={missing[:8]}")
    # 7. summary/score heuristic (not a platform score)
    hard_fail = [c for c in checks if c["status"] == "fail"]
    warns = [c for c in checks if c["status"] == "warn"]
    score = 100.0
    score -= 10.0 * len([c for c in hard_fail if c["name"] in ("zip_integrity", "relationship_targets", "content_types", "slide_count", "notes_count", "output_contract")])
    score -= 3.0 * len([c for c in hard_fail if c["name"] not in ("zip_integrity", "relationship_targets", "content_types", "slide_count", "notes_count", "output_contract")])
    score -= 2.0 * len(warns)
    score = max(0, min(100, round(score, 1)))
    return {
        "passed": not hard_fail,
        "checks": checks,
        "errors": [c["name"] + ": " + c["detail"] for c in hard_fail],
        "warnings": [c["name"] + ": " + c["detail"] for c in warns],
        "summary": {"pass": sum(1 for c in checks if c["status"] == "pass"), "warn": len(warns), "fail": len(hard_fail)},
        "score_estimate": score,
        "estimated_score_note": "Internal structural/evidence heuristic only; not the platform's rubric score.",
        "render_backend": backend,
        "render_fidelity": fidelity,
        "pptx_sha256": file_sha256(pptx_path),
    }
