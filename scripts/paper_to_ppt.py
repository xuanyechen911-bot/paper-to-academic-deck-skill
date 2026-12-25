#!/usr/bin/env python3
"""Paper -> academic presentation end-to-end runner.

Usage:
  python paper_to_ppt.py --case /input/case.json --out /app/output
  python paper_to_ppt.py --paper paper.pdf --out output --slides 10 --language zh
Exit codes: 0 = deck produced (success/partial), 1 = no deck / fatal input error.
"""
from __future__ import annotations

import argparse
import datetime as _dt
import json
import os
import platform
import re
import sys
import traceback
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

ROOT = Path(__file__).resolve().parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from audit_deck import audit_deck
from outline_planner import plan_deck, save_plan
from pdf_extract import extract_paper, save_extraction
from ppt_common import (CANONICAL_FIELDS, as_list, clean_text, collect_inputs, contract_fields,
                        deep_find_values, extract_case_id, extract_constraints, file_sha256, first_value,
                        load_case, normalize_path, read_json, slugify, truncate, write_json)
from pptx_writer import build_deck
from render_preview import render_deck


def _safe(v: Any) -> Any:
    if isinstance(v, Path):
        return str(v)
    if isinstance(v, dict):
        return {k: _safe(x) for k, x in v.items()}
    if isinstance(v, list):
        return [_safe(x) for x in v]
    return v


def _field_key(key: Any) -> str:
    if isinstance(key, dict):
        for k in ("name", "key", "field", "id"):
            if k in key:
                return _field_key(key[k])
        return ""
    return re.sub(r"[^a-z0-9\u4e00-\u9fff]+", "", str(key).lower())


def _contract_entries(case: Any) -> List[Any]:
    vals = deep_find_values(case, ["output_contract", "output_contract_fields", "contract", "required_fields"])
    for v in vals:
        if isinstance(v, dict):
            return list(v.keys())
        if isinstance(v, list):
            return list(v)
    return []


def _contract_value(key: Any, ctx: Dict[str, Any]) -> Any:
    k = _field_key(key)
    plan = ctx["plan"]
    slides = plan.get("slides", [])
    pptx_path = ctx.get("pptx_path")
    pdf_path = ctx.get("pdf_path")
    previews = ctx.get("preview_images", [])
    preview_dir = ctx.get("preview_dir")
    audit = ctx.get("audit", {})
    evidence_map = ctx.get("evidence_map", {})
    notes = ctx.get("speaker_notes", {})
    outline = ctx.get("outline", [])
    main_result = ctx.get("main_result", {})
    sources = ctx.get("sources", {})
    uncertainty = ctx.get("uncertainty", [])
    limitations = ctx.get("limitations", [])
    change_log = ctx.get("change_log", [])
    template_info = ctx.get("template_info", {})
    render_info = ctx.get("render_info", {})
    # ordered specific -> generic
    if "audience" in k:
        return (plan.get("brief") or {}).get("audience", "")
    if "duration" in k or "minutes" in k or "timelimit" in k or "talktime" in k or k in ("time", "talklength"):
        return (plan.get("brief") or {}).get("duration_min")
    if "targetslides" in k or "exactslides" in k:
        return plan.get("target_slide_count")
    if "brief" in k:
        return plan.get("brief", {})
    if "caseid" in k or k in ("id", "inputid", "instanceid"):
        return ctx["case_id"]
    if k == "provenance":
        return ctx.get("provenance", {})
    if "status" in k or k in ("state", "runstate"):
        return ctx["status"]
    if "template" in k and ("used" in k or "applied" in k):
        return bool(template_info.get("used"))
    if "startingdeck" in k and ("adapted" in k or "used" in k):
        return bool(template_info.get("starting_deck_adapted"))
    if "startingdeck" in k and ("slides" in k or "count" in k):
        return int(template_info.get("starting_deck_slides") or 0)
    if "startingdeck" in k and "variant" in k:
        return int(template_info.get("starting_deck_variants") or 0)
    if "templateinputslides" in k or "templateinputcount" in k:
        return int(template_info.get("template_input_slides") or 0)
    if "render" in k and ("backend" in k or "engine" in k):
        return render_info.get("render_backend", "")
    if "render" in k and "fidelity" in k:
        return render_info.get("fidelity", "")
    if "warnings" in k:
        return ctx.get("warnings", [])
    if "outputdir" in k:
        return str(ctx.get("out_dir", ""))
    if "previewcount" in k:
        return len(previews)
    if "evidenc" in k and "count" in k:
        return sum(len(s.get("evidence", [])) for s in slides)
    if any(x in k for x in ("pptxpath", "presentationpath", "deckpath", "editablepptx", "editablepresentation", "editablefile", "slidefile", "slidepath", "outputpptx")) or k in ("pptx", "deck", "presentation", "editable"):
        return str(pptx_path) if pptx_path else None
    if "pdf" in k and any(x in k for x in ("path", "file", "preview", "render", "export")) or k == "pdf":
        return str(pdf_path) if pdf_path else None
    if any(x in k for x in ("previewdir", "renderdir", "pngdir", "imagedir")):
        return str(preview_dir) if preview_dir else None
    if any(x in k for x in ("previewimages", "previewpng", "previews", "renderedimages", "renders", "images", "screenshots", "pngs")):
        return previews
    if any(x in k for x in ("preview", "renderimage", "thumbnail")):
        return previews[0] if previews else None
    if any(x in k for x in ("evidencmap", "evidenc", "citation", "sourcemapping", "provenance", "locator")):
        return evidence_map
    if any(x in k for x in ("speakernote", "notes", "script", "talktrack", "narration")):
        return notes
    if any(x in k for x in ("slideplan", "outline", "deckplan", "pageplan", "storyline", "narrative")):
        return plan if "plan" in k or "narrative" in k else outline
    if k in ("slides", "pages", "slide", "page") or "slideoutline" in k:
        return outline
    if any(x in k for x in ("audit", "validation", "quality", "qa", "checkreport")):
        return audit
    if any(x in k for x in ("limitation", "caveat", "scope")):
        return limitations
    if any(x in k for x in ("uncertain", "ambigu", "unknown")):
        return uncertainty
    if any(x in k for x in ("mainresult", "keyresult", "finding", "answer", "summary", "takeaway")):
        return main_result
    if any(x in k for x in ("source", "inputfile", "paper", "material", "reference")):
        return sources
    if any(x in k for x in ("changelog", "version", "history", "provenance")):
        return change_log
    if "template" in k:
        return template_info
    if any(x in k for x in ("render", "lm", "office")):
        return render_info
    if "title" in k:
        return plan.get("title", "")
    if "author" in k:
        return plan.get("authors", "")
    if any(x in k for x in ("slidecount", "pagecount", "numslide", "numslide")):
        return len(slides)
    if "language" in k or "lang" in k:
        return plan.get("language", "en")
    if any(x in k for x in ("metric", "figure", "table", "visual")):
        table_evidence = []
        for s in slides:
            if s.get("table"):
                table_evidence.append(s.get("table"))
            for ev in s.get("evidence", []) or []:
                if ev.get("kind") == "table":
                    table_evidence.append({"label": ev.get("label", ""), "locator": ev.get("locator", ""),
                                           "caption": ev.get("quote", "")})
        return {"figures": [s.get("visual") for s in slides if s.get("visual")],
                "tables": table_evidence,
                "counts": {"slides": len(slides), "figures": sum(1 for s in slides if s.get("visual")),
                           "tables": len(table_evidence)}}
    if any(x in k for x in ("file", "path", "artifact", "output")):
        return {"pptx_path": str(pptx_path) if pptx_path else None,
                "pdf_path": str(pdf_path) if pdf_path else None,
                "preview_dir": str(preview_dir) if preview_dir else None}
    return {
        "requested_field": str(key),
        "status": ctx.get("status"),
        "summary": main_result,
        "artifacts": {"pptx_path": str(pptx_path) if pptx_path else None,
                      "pdf_path": str(pdf_path) if pdf_path else None,
                      "preview_dir": str(preview_dir) if preview_dir else None},
        "audit_passed": audit.get("passed") if isinstance(audit, dict) else None,
        "note": "Generic report because no specific alias matched this output_contract field.",
    }


def _build_evidence_map(plan: Dict[str, Any], paper: Dict[str, Any]) -> Dict[str, Any]:
    by_slide: Dict[str, Any] = {}
    for s in plan.get("slides", []):
        sid = s.get("slide_id")
        by_slide[sid] = {
            "slide_id": sid,
            "title": s.get("title", ""),
            "key_message": s.get("key_message", s.get("title", "")),
            "layout": s.get("layout", "content"),
            "claims": [{"text": truncate(b, 220)} for b in s.get("bullets", [])],
            "evidence": s.get("evidence", []),
            "visual": {k: v for k, v in (s.get("visual") or {}).items() if k != "path"} if s.get("visual") else None,
            "notes": s.get("notes", ""),
        }
    return {
        "deck": {"title": plan.get("title", ""), "paper_title": plan.get("paper_title", plan.get("title", "")),
                 "authors": plan.get("authors", ""), "brief": plan.get("brief", {}),
                 "source_paper": paper.get("path", ""), "page_count": paper.get("page_count", 0),
                 "figure_count": len(paper.get("figures", []))},
        "by_slide": by_slide,
        "slides": list(by_slide.values()),
        "locator_convention": "p. = PDF page (1-based); section/figure labels as printed in the paper; quotes are extracted text, not paraphrases.",
        "limits": "Evidence locators are page-level from extracted text; verify exact column/paragraph in the original PDF when precision matters.",
    }


def _build_uncertainty(paper: Dict[str, Any], constraints: Dict[str, Any], template_info: Dict[str, Any],
                       render_info: Dict[str, Any], plan: Dict[str, Any]) -> List[Dict[str, str]]:
    out: List[Dict[str, str]] = []
    ex = paper.get("extraction", {})
    if not paper.get("full_text", "").strip():
        out.append({"issue": "no_extractable_text", "impact": "The deck cannot quote results; title/questions are placeholders and must be verified.",
                    "evidence": "PDF may be scanned, encrypted, or empty", "mitigation": "Run OCR, decrypt, or provide a text/DOCX version."})
    elif ex.get("encrypted"):
        out.append({"issue": "pdf_encrypted", "impact": "Some or all PDF content may be inaccessible.",
                    "evidence": "poppler reported an encryption/password/permission message",
                    "mitigation": "Decrypt the PDF or provide an unprotected copy."})
    elif ex.get("backend") in ("pdftotext", "pymupdf", "pdfplumber", "pypdf", "PyPDF2"):
        out.append({"issue": "pdf_text_layer_only", "impact": "Two-column reading order, equations, superscripts and hyphenated words may be imperfect.",
                    "evidence": f"extraction backend={ex.get('backend')}, pages={ex.get('pages')}",
                    "mitigation": "Spot-check exact numbers and quotes against the PDF page locators in the evidence map."})
    if template_info.get("requested") and not template_info.get("used"):
        out.append({"issue": "template_not_applied", "impact": "The deck uses a clean academic theme instead of the requested template.",
                    "evidence": template_info.get("error") or "template path missing/unreadable", "mitigation": "Provide a valid .pptx/.potx path or check the case manifest."})
    if render_info.get("fidelity") != "office_render":
        out.append({"issue": "office_render_unavailable", "impact": "PDF/PNG previews are layout previews, not pixel-faithful Office renders; fonts may reflow in PowerPoint.",
                    "evidence": f"render_backend={render_info.get('render_backend') or 'none'}; fidelity={render_info.get('fidelity') or 'none'}",
                    "mitigation": "Open in PowerPoint/LibreOffice and export PDF for final visual QA."})
    if any((f.get("source") or "").endswith("fallback") for f in paper.get("figures", [])):
        out.append({"issue": "figure_page_snapshot_fallback", "impact": "A figure may include surrounding page text/panels rather than a tight crop.",
                    "evidence": "PyMuPDF embedded-image extraction unavailable; page render used", "mitigation": "Replace with a tight crop from the original figure if needed."})
    if not plan.get("limitations"):
        out.append({"issue": "no_explicit_limitations", "impact": "The paper may not have a dedicated limitations statement; no external boundary was invented.",
                    "evidence": "No limitation/future-work sentence passed extraction", "mitigation": "Review the Discussion/Conclusion manually before claiming limitations."})
    if constraints.get("template_requested") and template_info.get("fallback_default"):
        out.append({"issue": "template_fallback", "impact": "Template loading failed and a clean theme was generated.",
                    "evidence": template_info.get("error", ""), "mitigation": "Repair the template package and rerun."})
    return out


def _template_colors(constraints: Dict[str, Any]) -> Optional[Dict[str, str]]:
    theme = constraints.get("theme")
    if isinstance(theme, dict):
        out = {}
        for k, v in theme.items():
            if isinstance(v, str) and re.fullmatch(r"[0-9A-Fa-f]{6}", v):
                out[k] = v.upper()
        return out or None
    return None


def run(case_path: Path, out_dir: Path, paper_override: Optional[Path] = None,
        template_override: Optional[Path] = None, slides_override: Optional[int] = None,
        language_override: Optional[str] = None, no_render: bool = False) -> Dict[str, Any]:
    out_dir = Path(out_dir).resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    started = _dt.datetime.now(_dt.timezone.utc).isoformat()
    case: Any = {}
    case_id = f"case-{slugify(out_dir.name)}"
    case_error = ""
    try:
        case, cpath = load_case(str(case_path))
        case_id = extract_case_id(case, case_id)
    except Exception as exc:  # noqa: BLE001
        case_error = f"{type(exc).__name__}: {exc}"
        cpath = Path(case_path)
    constraints = extract_constraints(case) if isinstance(case, (dict, list)) else {}
    inputs = collect_inputs(case, cpath if isinstance(cpath, Path) else Path(case_path)) if case else {"paper": None, "template": None, "files": []}
    paper_path = Path(paper_override).resolve() if paper_override else inputs.get("paper")
    template_path = Path(template_override).resolve() if template_override else inputs.get("template")
    # A requested-but-missing template must be reported, not silently treated as absent.
    if template_path is None and isinstance(constraints.get("template_path"), str):
        raw = constraints["template_path"]
        bases = [cpath.parent if isinstance(cpath, Path) else Path.cwd(), Path.cwd()]
        for base in bases:
            cand = Path(raw)
            if not cand.is_absolute():
                cand = base / cand
            if cand.exists():
                template_path = cand.resolve()
                break
        if template_path is None:
            template_path = (bases[0] / raw).resolve() if not Path(raw).is_absolute() else Path(raw)
    template_refs = []
    for key in ("template", "template_path", "template_file", "master", "master_path", "pptx_template"):
        try:
            template_refs.extend([v for v in deep_find_values(case, [key]) if isinstance(v, str) and v.strip()])
        except Exception:
            pass
    template_requested = bool(template_override or inputs.get("template") or template_refs)
    if slides_override:
        constraints["slide_count"] = slides_override
        constraints["exact_slides"] = True
    if language_override:
        constraints["language"] = language_override
    template_info: Dict[str, Any] = {"requested": template_requested, "used": False, "path": str(template_path) if template_path else None,
                                      "error": "", "fallback_default": False,
                                      "sha256": file_sha256(Path(template_path)) if template_path and Path(template_path).exists() else ""}
    render_info: Dict[str, Any] = {"pdf_path": None, "preview_dir": str(out_dir / "previews"), "preview_images": [],
                                   "render_backend": "", "fidelity": "", "warnings": [], "page_count": 0}
    paper: Dict[str, Any] = {"title": "", "authors": "", "venue": "", "year": "", "abstract": "", "sections": [],
                             "captions": [], "figures": [], "pages": [], "page_count": 0, "full_text": "",
                             "extraction": {"backend": "none", "pages": 0, "chars": 0, "figures": 0, "warnings": []}}
    warnings: List[str] = []
    if case_error:
        warnings.append(f"case load failed: {case_error}")
    if paper_path and Path(paper_path).exists():
        try:
            paper = extract_paper(Path(paper_path), out_dir, lang_hint=constraints.get("language"))
            save_extraction(paper, out_dir)
        except Exception as exc:  # noqa: BLE001
            warnings.append(f"paper extraction failed: {type(exc).__name__}: {exc}")
    else:
        warnings.append("paper input not found; generating a transparent placeholder deck is not attempted unless requested")
    if not paper.get("full_text", "").strip():
        warnings.append("no extractable paper text; slide content is limited to metadata/template")
    plan = plan_deck(paper, case, constraints)
    plan_path = save_plan(plan, out_dir)
    # Template sanity check and build
    footer = clean_text(constraints.get("footer") or f"{plan.get('title', '')} · {plan.get('venue', '')}".strip(" ·"))
    if template_path and not Path(template_path).exists():
        template_info["error"] = f"template path not found: {template_path}"
        template_info["fallback_default"] = True
        warnings.append(template_info["error"])
        template_path = None
    deck_path = out_dir / "deck.pptx"
    builder_error = ""
    build_meta: Dict[str, Any] = {}
    try:
        build_deck(plan, deck_path, template_path=template_path, footer=footer, theme_colors=_template_colors(constraints), meta_out=build_meta)
        template_info["used"] = bool(build_meta.get("template_used"))
        template_info["fallback_default"] = bool(build_meta.get("template_fallback"))
        template_info["error"] = build_meta.get("template_error") or template_info.get("error", "")
        template_info["starting_deck_slides"] = build_meta.get("starting_deck_slides", 0)
        template_info["starting_deck_adapted"] = bool(build_meta.get("starting_deck_adapted"))
        template_info["starting_deck_variants"] = build_meta.get("starting_deck_variants", 0)
        template_info["template_input_slides"] = build_meta.get("template_input_slides", 0)
        fonts = {"latin": build_meta.get("font_latin", "Arial"),
                 "east_asian": build_meta.get("font_east_asian", "Microsoft YaHei"),
                 "source": build_meta.get("font_source", "default academic theme")}
        if template_path and not template_info["used"]:
            warnings.append("template failed to load; clean academic theme used: " + (template_info.get("error") or "unknown"))
    except Exception as exc:  # noqa: BLE001
        builder_error = f"{type(exc).__name__}: {exc}"
        warnings.append(f"template/deck build failed: {builder_error}")
        try:
            build_deck(plan, deck_path, template_path=None, footer=footer, theme_colors=_template_colors(constraints))
            template_info["fallback_default"] = True
        except Exception as exc2:  # noqa: BLE001
            builder_error = builder_error + f"; default build failed: {type(exc2).__name__}: {exc2}"
            deck_path = None
    # Render
    if deck_path and Path(deck_path).exists() and not no_render:
        try:
            render_info = render_deck(deck_path, out_dir, plan=plan, prefix="deck")
        except Exception as exc:  # noqa: BLE001
            render_info["warnings"].append(f"render failed: {type(exc).__name__}: {exc}")
            render_info["render_backend"] = "failed"
            render_info["fidelity"] = "none"
    evidence_map = _build_evidence_map(plan, paper)
    notes = {s.get("slide_id"): s.get("speaker_notes") or s.get("notes", "") for s in plan.get("slides", [])}
    outline = [{"slide_id": s.get("slide_id"), "layout": s.get("layout"), "title": s.get("title"),
                "key_message": s.get("key_message", ""), "evidence_count": len(s.get("evidence", [])),
                "has_visual": bool(s.get("visual")), "notes_chars": len(s.get("notes", ""))} for s in plan.get("slides", [])]
    for s in plan.get("slides", []):
        s["notes"] = s.get("notes") or ""
        s["speaker_notes"] = s["notes"]
    evidence_path = out_dir / "evidence_map.json"
    write_json(evidence_path, evidence_map)
    write_json(out_dir / "speaker_notes.json", notes)
    (out_dir / "speaker_notes.md").write_text(
        "\n\n".join(f"## {sid}\n\n{note}" for sid, note in notes.items()) + "\n", encoding="utf-8")
    # Sources / provenance
    sources = {"paper": {"path": paper.get("path", str(paper_path) if paper_path else ""),
                         "sha256": file_sha256(Path(paper_path)) if paper_path and Path(paper_path).exists() else "",
                         "metadata": {k: paper.get(k) for k in ("title", "authors", "venue", "year", "page_count")},
                         "extraction": paper.get("extraction", {})},
               "case": {"path": str(cpath) if isinstance(cpath, Path) else "",
                        "sha256": file_sha256(cpath) if isinstance(cpath, Path) and cpath.exists() else ""},
               "template": template_info,
               "fonts": fonts if "fonts" in locals() else {"latin": "Arial", "east_asian": "Microsoft YaHei", "source": "default academic theme"},
               "input_files": [{"kind": f.get("kind"), "path": f.get("path"), "sha256": file_sha256(Path(f["path"])) if Path(f["path"]).exists() else ""} for f in inputs.get("files", [])],
               "outputs": {}}
    for p in [deck_path, Path(render_info["pdf_path"]) if render_info.get("pdf_path") else None, plan_path, evidence_path]:
        if p and Path(p).exists():
            sources["outputs"][Path(p).name] = {"path": str(Path(p)), "sha256": file_sha256(Path(p)), "bytes": Path(p).stat().st_size}
    # Contract
    contract_raw = _contract_entries(case)
    contract_keys = []
    for k in contract_raw:
        kk = k
        if isinstance(k, dict):
            kk = k.get("name") or k.get("key") or k.get("field") or k.get("id") or next(iter(k.keys()), "")
        if kk is not None and str(kk).strip():
            contract_keys.append(kk)
    # canonical context
    provenance = {"runner": "paper_to_ppt.py", "started_utc": started,
                  "finished_utc": _dt.datetime.now(_dt.timezone.utc).isoformat(),
                  "python": sys.version.split()[0], "platform": platform.platform(),
                  "cwd": str(Path.cwd()), "output_dir": str(out_dir),
                  "version": "2.0.0"}
    ctx: Dict[str, Any] = {
        "case_id": case_id, "status": "success", "plan": plan, "pptx_path": str(deck_path) if deck_path else None,
        "pdf_path": render_info.get("pdf_path"), "preview_images": render_info.get("preview_images", []),
        "preview_dir": render_info.get("preview_dir"), "evidence_map": evidence_map, "speaker_notes": notes,
        "outline": outline, "sources": sources, "render_info": render_info, "template_info": template_info,
        "limitations": list(plan.get("limitations", [])), "uncertainty": [], "change_log": [], "main_result": {},
        "audit": {}, "provenance": provenance, "out_dir": str(out_dir), "warnings": warnings,
    }
    main_result = {
        "title": plan.get("title", ""),
        "thesis": plan.get("narrative", ""),
        "brief": plan.get("brief", {}),
        "key_findings": [s.get("key_message") or s.get("title") for s in plan.get("slides", [])
                         if s.get("layout") not in ("title", "closing")][:5],
        "evidence_locator_example": next((s.get("evidence", [{}])[0].get("locator", "") for s in plan.get("slides", []) if s.get("evidence")), ""),
    }
    ctx["main_result"] = main_result
    change_log = [
        {"version": "2.0.0", "change": "fixed-count/brief adaptation, starting-deck skeleton, table evidence and table citations",
         "slide_count": len(plan.get("slides", [])), "target_slide_count": plan.get("target_slide_count"),
         "exact_slides": plan.get("exact_slides"), "brief": plan.get("brief", {}),
         "template_used": template_info.get("used", False),
         "starting_deck_slides": template_info.get("starting_deck_slides", 0),
         "render_backend": render_info.get("render_backend", "")},
    ]
    ctx["change_log"] = change_log
    uncertainty = _build_uncertainty(paper, constraints, template_info, render_info, plan)
    if not paper_path or not Path(paper_path).exists():
        uncertainty.insert(0, {"issue": "paper_input_missing",
                               "impact": "No source paper was found, so the deck contains no paper-grounded scientific claims.",
                               "evidence": f"paper_path={paper_path}", "mitigation": "Provide a valid paper path in case.json or --paper."})
    ctx["uncertainty"] = uncertainty
    # Audit needs residual contract info; build contract values first, then audit, then update contract audit fields.
    residual = {"template_requested": template_requested, "template_used": template_info.get("used", False),
                "template_path": template_info.get("path"), "contract_fields": contract_keys,
                "missing_contract_fields": [],
                "starting_deck_slides": template_info.get("starting_deck_slides", 0),
                "template_input_slides": template_info.get("template_input_slides", 0)}
    audit = audit_deck(deck_path, render_info, plan, paper, case, residual=residual) if deck_path and Path(deck_path).exists() else {
        "passed": False, "checks": [], "errors": ["no deck produced"], "warnings": warnings, "summary": {"pass": 0, "warn": 0, "fail": 1},
        "score_estimate": 0, "estimated_score_note": "Internal structural/evidence heuristic only; not the platform's rubric score."}
    # Determine status
    hard_fail = [c for c in audit.get("checks", []) if c.get("status") == "fail"]
    if not deck_path or not Path(deck_path).exists():
        status = "failed"
    elif hard_fail or (render_info.get("fidelity") not in ("office_render",) and render_info.get("render_backend") == "failed"):
        status = "partial"
    elif not paper.get("full_text", "").strip():
        status = "partial"
    elif warnings and any("failed" in w for w in warnings):
        status = "partial"
    else:
        status = "success"
    ctx["status"] = status
    ctx["audit"] = audit
    # Contract fields: fill all requested keys, preserving the exact key names.
    contract_values: Dict[str, Any] = {}
    missing_contract: List[str] = []
    for key in contract_keys:
        val = _contract_value(key, ctx)
        contract_values[str(key)] = val
        if val is None or val == "" or (isinstance(val, dict) and "value" in val and val.get("value") is None and "note" in val):
            missing_contract.append(str(key))
    residual["missing_contract_fields"] = missing_contract
    # re-audit contract coverage now that values are known
    if deck_path and Path(deck_path).exists():
        audit = audit_deck(deck_path, render_info, plan, paper, case, residual=residual)
        ctx["audit"] = audit
        if missing_contract:
            status = "partial" if status == "success" else status
            ctx["status"] = status
    result: Dict[str, Any] = {
        "case_id": case_id,
        "status": status,
        "pptx_path": str(deck_path) if deck_path else None,
        "pdf_path": render_info.get("pdf_path"),
        "preview_dir": render_info.get("preview_dir"),
        "preview_images": render_info.get("preview_images", []),
        "slide_plan": plan,
        "outline": outline,
        "evidence_map": evidence_map,
        "speaker_notes": notes,
        "audit": audit,
        "sources": sources,
        "uncertainty": uncertainty,
        "limitations": plan.get("limitations", []),
        "change_log": change_log,
        "provenance": provenance,
        "main_result": main_result,
        "brief": plan.get("brief", {}),
        "template": template_info,
        "fonts": fonts if "fonts" in locals() else {"latin": "Arial", "east_asian": "Microsoft YaHei", "source": "default academic theme"},
        "render": {k: v for k, v in render_info.items() if k not in ("preview_images",)},
        "contract_fields": contract_keys,
        "contract_values": contract_values,
        "missing_contract_fields": missing_contract,
        "warnings": warnings + audit.get("warnings", []),
    }
    # Preserve exact output_contract keys at top level too (unless collision with canonical keys).
    for k, v in contract_values.items():
        result[k] = v
    # If original output_contract is a dict/list, retain a copy for traceability under a non-colliding key.
    if isinstance(case, dict) and "output_contract" in case:
        result["output_contract_original"] = case["output_contract"]
    write_json(out_dir / "result.json", result)
    write_json(out_dir / "audit.json", audit)
    return result


def main(argv: Optional[List[str]] = None) -> int:
    ap = argparse.ArgumentParser(description="Convert a research paper into an evidence-grounded academic presentation")
    ap.add_argument("--case", default=None, help="case.json path (default /input/case.json or ./case.json)")
    ap.add_argument("--paper", default=None, help="paper PDF/DOCX/MD/TXT override")
    ap.add_argument("--template", default=None, help="PPTX/POTX template override")
    ap.add_argument("--out", default=None, help="output directory (default /app/output when writable)")
    ap.add_argument("--slides", type=int, default=None, help="exact target slide count override")
    ap.add_argument("--language", default=None, choices=["en", "zh"], help="deck language override")
    ap.add_argument("--no-render", action="store_true", help="skip PDF/PNG render attempt")
    ap.add_argument("--json", action="store_true", help="print full JSON result")
    args = ap.parse_args(argv)
    case_path: Optional[Path] = Path(args.case) if args.case else None
    if case_path is None:
        for cand in (Path("/input/case.json"), Path("case.json"), Path("input/case.json")):
            if cand.exists():
                case_path = cand
                break
        if case_path is None:
            case_path = Path("case.json")
    out_arg = args.out
    if out_arg is None:
        out_arg = "/app/output" if Path("/app").exists() else "output"
    out_dir = Path(out_arg)
    try:
        res = run(case_path, out_dir, paper_override=Path(args.paper) if args.paper else None,
                  template_override=Path(args.template) if args.template else None,
                  slides_override=args.slides, language_override=args.language, no_render=args.no_render)
        print(json.dumps({"case_id": res.get("case_id"), "status": res.get("status"),
                          "pptx_path": res.get("pptx_path"), "pdf_path": res.get("pdf_path"),
                          "slides": len(res.get("slide_plan", {}).get("slides", [])),
                          "audit_passed": res.get("audit", {}).get("passed"),
                          "warnings": res.get("warnings", [])[:8]},
                         ensure_ascii=False, indent=2))
        return 0 if res.get("pptx_path") else 1
    except Exception as exc:  # noqa: BLE001
        # last-resort failure contract, never invent a deck
        err = {"case_id": "case-unknown", "status": "failed", "error": f"{type(exc).__name__}: {exc}",
               "traceback": traceback.format_exc()[-4000:], "pptx_path": None, "audit": {"passed": False}}
        try:
            write_json(out_dir / "result.json", err)
        except Exception:
            pass
        print(json.dumps(err, ensure_ascii=False, indent=2), file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
