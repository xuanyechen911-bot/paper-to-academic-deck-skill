"""Paper extraction: PDF/DOCX/Markdown/text -> structured pages, sections, captions, figures."""
from __future__ import annotations

import html
import os
import re
import shutil
import tempfile
import time
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
import xml.etree.ElementTree as ET

from ppt_common import clean_text, run_cmd, which, write_json

SECTION_EN = re.compile(
    r"^(?:[0-9]+(?:\.[0-9]+)*\.?\s*)?"
    r"(Abstract|Introduction|Background|Related Work|Methods?|Materials and Methods|Methodology|"
    r"Experimental(?: Setup| Section)?|Results?|Results and Discussion|Discussion|Limitations?|"
    r"Conclusion(?:s)?|Concluding Remarks|Acknowledg(?:e)?ments?|References|Appendix|Supplementary(?: Information)?)"
    r"\s*[:.]?\s*$", re.I)
SECTION_ZH = re.compile(
    r"^(?:[一二三四五六七八九十]+[、.．]\s*|[0-9]+(?:\.[0-9]+)*[、.．]?\s*)?"
    r"(摘要|引言|背景|相关工作|方法|材料与方法|实验|结果与分析|结果|讨论|局限(?:性)?|结论|致谢|参考文献|附录|补充材料)\s*[:：]?\s*$")
CAPTION_RE = re.compile(
    r"^\s*(Fig(?:ure)?\.?\s*\d+[A-Za-z]?(?:\s*[.:：-])?|Table\s*\d+[A-Za-z]?(?:\s*[.:：-])?|"
    r"图\s*\d+[A-Za-z]?(?:\s*[.:：-])?|表\s*\d+[A-Za-z]?(?:\s*[.:：-])?)\s*(.+)$", re.I)
SCHEMATIC_WORDS = re.compile(r"schematic|示意|illustration|conceptual|overview|workflow|framework|pipeline|流程|架构", re.I)
FIGURE_WORDS = re.compile(r"\bfig(?:ure)?\b|图\s*\d+|表\s*\d+|\btable\b", re.I)


def _decode_text_file(path: Path) -> str:
    raw = path.read_bytes()
    for enc in ("utf-8-sig", "utf-8", "gb18030", "latin-1"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", "replace")


def _read_docx(path: Path) -> Tuple[str, List[Dict[str, Any]], List[str]]:
    """Extract paragraphs and embedded media from a .docx without requiring python-docx."""
    warnings: List[str] = []
    paragraphs: List[str] = []
    media: List[bytes] = []
    try:
        with zipfile.ZipFile(path) as zf:
            names = zf.namelist()
            doc_name = "word/document.xml" if "word/document.xml" in names else None
            if doc_name:
                root = ET.fromstring(zf.read(doc_name))
                ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
                for p in root.findall(".//w:p", ns):
                    texts = [t.text or "" for t in p.findall(".//w:t", ns)]
                    if texts:
                        paragraphs.append("".join(texts))
            for n in names:
                if n.startswith("word/media/") and not n.endswith("/"):
                    try:
                        media.append(zf.read(n))
                    except Exception:
                        pass
    except Exception as exc:  # noqa: BLE001
        warnings.append(f"docx extraction failed: {exc}")
    return "\n".join(paragraphs), [{"bytes": b} for b in media], warnings


def _docx_tables(path: Path) -> List[Dict[str, Any]]:
    """Extract basic DOCX table cells as editable rows (stdlib only)."""
    out: List[Dict[str, Any]] = []
    try:
        with zipfile.ZipFile(path) as zf:
            root = ET.fromstring(zf.read("word/document.xml"))
            ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
            for tbl in root.findall(".//w:tbl", ns):
                rows = []
                for tr in tbl.findall("./w:tr", ns):
                    cells = []
                    for tc in tr.findall("./w:tc", ns):
                        texts = [t.text or "" for t in tc.findall(".//w:t", ns)]
                        cells.append(" ".join("".join(texts).split()))
                    if cells:
                        rows.append(cells)
                if rows:
                    out.append({"rows": rows, "page": 1})
    except Exception:
        pass
    return out


def _extract_pdf_tables_fitz(path: Path) -> List[Dict[str, Any]]:
    """Use PyMuPDF's table finder when available; never require it."""
    out: List[Dict[str, Any]] = []
    try:
        import fitz  # type: ignore
        doc = fitz.open(str(path))
        for page in doc:
            finder = getattr(page, "find_tables", None)
            if not callable(finder):
                continue
            try:
                found = finder()
                tables = getattr(found, "tables", [])
            except Exception:
                continue
            for t in tables:
                try:
                    rows = t.extract()
                except Exception:
                    continue
                rows = [[re.sub(r"\s+", " ", str(c or "")).strip() for c in row] for row in (rows or [])]
                rows = [r for r in rows if any(r)]
                if rows:
                    out.append({"rows": rows[:20], "page": int(page.number) + 1})
        doc.close()
    except Exception:
        pass
    return out


def _docx_metadata(text: str, paragraphs: List[str]) -> Dict[str, Any]:
    lines = [p.strip() for p in paragraphs if p.strip()]
    title = lines[0] if lines else ""
    authors = ""
    if len(lines) > 1:
        cand = lines[1]
        if len(cand) < 220 and not SECTION_EN.match(cand) and not SECTION_ZH.match(cand):
            authors = cand
    return {"title": title, "authors": authors, "venue": "", "year": _find_year(text), "abstract": ""}


def _find_year(text: str) -> str:
    m = re.search(r"\b(19|20)\d{2}\b", text or "")
    return m.group(0) if m else ""


def _pdf_text_pdftotext(path: Path, warnings: List[str], work_dir: Optional[Path] = None) -> Tuple[List[str], str]:
    tool = which("pdftotext")
    if not tool:
        return [], ""
    # Avoid the system temp dir (may be read-only) and avoid long nested temp paths
    # (Windows MAX_PATH can make poppler fail to create the output file).
    base = Path(work_dir) if work_dir else Path.cwd()
    try:
        base.mkdir(parents=True, exist_ok=True)
    except Exception:
        base = Path.cwd()
    outp = base / f".ppt_txt_{os.getpid()}_{time.time_ns() % 100000000}.txt"
    try:
        rc, out, err = run_cmd([tool, "-layout", "-enc", "UTF-8", str(path), str(outp)], timeout=180)
        if not outp.exists() or outp.stat().st_size == 0:
            warnings.append(f"pdftotext failed ({rc}): {err[:300]}")
            return [], ""
        if rc != 0:
            # Poppler can return nonzero while still writing a usable text layer (e.g. missing
            # nameToUnicode data on a non-ASCII Windows profile). Keep the text and record it.
            warnings.append(f"pdftotext returned {rc} but produced text; stderr: {err[:240]}")
        if re.search(r"encrypted|password|permission", err, re.I):
            warnings.append("PDF appears encrypted or password-protected")
        text = outp.read_text(encoding="utf-8", errors="replace")
    finally:
        try:
            outp.unlink(missing_ok=True)
        except Exception:
            pass
    pages = [p.strip("\n") for p in text.split("\f")]
    if pages and not pages[-1].strip():
        pages = pages[:-1]
    return pages, text


def _pdf_text_fitz(path: Path) -> Tuple[List[str], str, Dict[str, Any]]:
    try:
        import fitz  # type: ignore
    except Exception:
        return [], "", {}
    try:
        doc = fitz.open(str(path))
        pages = []
        for page in doc:
            pages.append(page.get_text("text") or "")
        meta = doc.metadata or {}
        text = "\n\f\n".join(pages)
        return pages, text, meta
    except Exception:
        return [], "", {}


def _extract_pdf_figures_fitz(path: Path, out_dir: Path, pages_text: List[str], captions: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    try:
        import fitz  # type: ignore
    except Exception:
        return []
    figures: List[Dict[str, Any]] = []
    out_dir.mkdir(parents=True, exist_ok=True)
    try:
        doc = fitz.open(str(path))
    except Exception:
        return []
    counter = 0
    for pno, page in enumerate(doc, 1):
        imgs = page.get_images(full=True)
        for img in imgs:
            xref = img[0]
            try:
                info = doc.extract_image(xref)
                ext = info.get("ext", "png")
                data = info.get("image", b"")
                if len(data) < 2000:
                    continue
                counter += 1
                fp = out_dir / f"page{pno:02d}_image{counter:03d}.{ext}"
                fp.write_bytes(data)
                # associate with the closest caption on the same page (caption after image usually)
                page_caps = [c for c in captions if c.get("page") == pno]
                cap = next((c for c in page_caps if c.get("kind") == "figure"), None) or (page_caps[0] if page_caps else None)
                figures.append({
                    "label": cap.get("label") if cap else f"Page {pno} image {counter}",
                    "caption": cap.get("caption") if cap else "",
                    "page": pno,
                    "kind": cap.get("kind", "figure") if cap else "figure",
                    "path": str(fp),
                    "width": info.get("width"),
                    "height": info.get("height"),
                    "source": "pdf_embedded_image",
                    "schematic": bool(SCHEMATIC_WORDS.search((cap or {}).get("caption", ""))),
                })
            except Exception:
                continue
        # If a page has a figure caption but no extractable embedded image, use a page snapshot only when
        # there is no image on that page; this keeps a visible, traceable figure rather than an empty gap.
        if not imgs and any(c.get("kind") in ("figure", "table") for c in captions if c.get("page") == pno):
            try:
                pix = page.get_pixmap(dpi=120)
                counter += 1
                fp = out_dir / f"page{pno:02d}_snapshot{counter:03d}.png"
                pix.save(str(fp))
                cap = next(c for c in captions if c.get("page") == pno and c.get("kind") in ("figure", "table"))
                figures.append({
                    "label": cap.get("label"), "caption": cap.get("caption"), "page": pno,
                    "kind": cap.get("kind", "figure"),
                    "path": str(fp), "width": pix.width, "height": pix.height,
                    "source": "pdf_page_snapshot_fallback",
                    "schematic": bool(SCHEMATIC_WORDS.search(cap.get("caption", ""))),
                })
            except Exception:
                pass
    return figures


def _pdf_text_libs(path: Path, warnings: List[str]) -> Tuple[List[str], str, str]:
    """Optional pure-Python PDF readers when poppler/PyMuPDF are unavailable."""
    last_err = ""
    try:
        import pdfplumber  # type: ignore
        with pdfplumber.open(str(path)) as pdf:
            pages = [(p.extract_text() or "") for p in pdf.pages]
        if any(p.strip() for p in pages):
            return pages, "pdfplumber", ""
    except Exception as exc:  # noqa: BLE001
        last_err = f"{type(exc).__name__}: {exc}"
    try:
        from pypdf import PdfReader  # type: ignore
        reader = PdfReader(str(path))
        pages = [(p.extract_text() or "") for p in reader.pages]
        if any(p.strip() for p in pages):
            return pages, "pypdf", ""
    except Exception as exc:  # noqa: BLE001
        last_err = f"{type(exc).__name__}: {exc}"
    try:
        import PyPDF2  # type: ignore
        reader = PyPDF2.PdfReader(str(path))
        pages = [(p.extract_text() or "") for p in reader.pages]
        if any(p.strip() for p in pages):
            return pages, "PyPDF2", ""
    except Exception as exc:  # noqa: BLE001
        last_err = f"{type(exc).__name__}: {exc}"
    if last_err:
        warnings.append(f"optional PDF text backends unavailable/failed: {last_err[:200]}")
    return [], "", ""


def _extract_pdf_figures_pdftoppm(path: Path, out_dir: Path, captions: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """Fallback when PyMuPDF is absent: render pages that have figure/table captions."""
    tool = which("pdftoppm")
    if not tool:
        return []
    out_dir.mkdir(parents=True, exist_ok=True)
    caps_by_page: Dict[int, List[Dict[str, Any]]] = {}
    for c in captions:
        if c.get("page") and c.get("caption"):
            caps_by_page.setdefault(int(c["page"]), []).append(c)
    figures: List[Dict[str, Any]] = []
    for pno in sorted(caps_by_page):
        page_caps = caps_by_page[pno]
        if not any(c.get("kind") in ("figure", "table") for c in page_caps):
            continue
        prefix = out_dir / f"page{pno:02d}"
        rc, _, _ = run_cmd([tool, "-png", "-r", "110", "-f", str(pno), "-l", str(pno), str(path), str(prefix)], timeout=120)
        if rc != 0:
            continue
        hits = sorted(out_dir.glob(f"page{pno:02d}-*.png"))
        if not hits:
            continue
        cap = next((c for c in page_caps if c.get("kind") == "figure"), None) or page_caps[0]
        figures.append({
            "label": cap.get("label") if cap else f"Page {pno}",
            "caption": cap.get("caption") if cap else "",
            "page": pno,
            "kind": cap.get("kind", "figure") if cap else "figure",
            "path": str(hits[0]),
            "source": "pdftoppm_page_snapshot_fallback",
            "schematic": bool(SCHEMATIC_WORDS.search((cap or {}).get("caption", ""))),
        })
    return figures


def _reflow_lines(lines: List[str]) -> str:
    """Join PDF hard-wrapped lines into paragraphs while preserving explicit breaks."""
    paras: List[str] = []
    cur = ""
    for raw in lines:
        ln = raw.strip()
        if not ln:
            if cur:
                paras.append(cur)
                cur = ""
            continue
        if not cur:
            cur = ln
            continue
        if cur.endswith("-") and ln[:1].islower():
            cur = cur[:-1] + ln
        elif (not re.search(r"[.!?。！？:：;；)]$", cur)
              and (ln[:1].islower() or len(cur) > 55
                   or re.match(r"^(?:and|or|but|which|that|with|from|for|to|of|in|on|by|as|than)\b", ln, re.I))):
            cur += " " + ln
        else:
            paras.append(cur)
            cur = ln
    if cur:
        paras.append(cur)
    return "\n\n".join(paras)


def _parse_pages(pages: List[str], lang_hint: str = "en") -> Tuple[List[Dict[str, Any]], str, str]:
    """Detect section headings and captions, return sections/captions/abstract."""
    sections: List[Dict[str, Any]] = []
    captions: List[Dict[str, Any]] = []
    current = {"heading": "Front matter", "level": 0, "_lines": [], "page_start": 1, "page_end": 1}

    def close_current(end_page: int) -> None:
        text = _reflow_lines(current.pop("_lines", []))
        if text.strip():
            current["text"] = text
            current["page_end"] = end_page
            sections.append(dict(current))

    for pno, page in enumerate(pages, 1):
        lines = [ln.strip() for ln in page.splitlines()]
        skip: set = set()
        for idx, line in enumerate(lines):
            if idx in skip or not line:
                continue
            # Markdown headings: allow leading #, **bold**, or numbered headings.
            heading_probe = re.sub(r"^#{1,6}\s*", "", line)
            heading_probe = re.sub(r"^\*{1,2}(.+?)\*{1,2}$", r"\1", heading_probe).strip()
            m = SECTION_EN.match(heading_probe) or SECTION_ZH.match(heading_probe)
            if m and len(heading_probe) <= 100:
                close_current(pno)
                current = {"heading": heading_probe.strip(" .:："), "level": 1, "_lines": [], "page_start": pno, "page_end": pno}
                continue
            cm = CAPTION_RE.match(line)
            if cm:
                label = re.sub(r"\s+", " ", cm.group(1)).strip()
                label = re.sub(r"[.:：\-]+$", "", label).strip()
                cap_text = cm.group(2).strip()
                # merge continuation lines that belong to the caption; skip them in the body
                j = idx + 1
                while j < len(lines) and len(cap_text) < 260:
                    nxt = lines[j]
                    if not nxt or SECTION_EN.match(nxt) or SECTION_ZH.match(nxt) or CAPTION_RE.match(nxt):
                        break
                    if re.match(r"^(?:[0-9]+(?:\.[0-9]+)*\.?\s+)?[A-Z][A-Za-z ]{3,40}$", nxt):
                        break
                    if re.match(r"^[−\-+]?\d+(?:\.\d+)?$", nxt) or nxt in ("x", "y", "signal"):
                        break
                    cap_text += " " + nxt
                    skip.add(j)
                    j += 1
                kind = "table" if re.match(r"^表|table", label, re.I) else "figure"
                captions.append({"label": label, "caption": clean_text(cap_text), "page": pno, "kind": kind,
                                 "schematic": bool(SCHEMATIC_WORDS.search(cap_text))})
                continue
            current["_lines"].append(line)
        current["page_end"] = pno
    close_current(current.get("page_end", len(pages)))
    full_text = "\n".join(pages)
    abstract = ""
    for sec in sections:
        h = sec["heading"].lower()
        if "abstract" in h or "摘要" in h:
            abstract = clean_text(sec["text"])[:3000]
            break
    if not abstract:
        m = re.search(r"(?:Abstract|摘要)\s*[:：]?\s*(.{80,2200}?)(?=\n\s*(?:Introduction|引言|Keywords|关键词|1\.? ?Introduction)|\Z)", full_text, re.S | re.I)
        if m:
            abstract = clean_text(m.group(1))
    return sections, captions, abstract


def _metadata_from_text(pages: List[str], meta: Dict[str, Any], lang_hint: str) -> Dict[str, Any]:
    first = clean_text(pages[0]) if pages else ""
    lines = [re.sub(r"^#{1,6}\s*", "", ln.strip()) for ln in first.splitlines() if ln.strip()]
    title = (meta.get("title") or "").strip()
    if not title and lines:
        # The first page's first line is normally the title; only fall back to the longest
        # early line if the first line is clearly a header/affiliation/heading.
        first_line = lines[0]
        bad_first = bool(SECTION_EN.match(first_line) or SECTION_ZH.match(first_line) or CAPTION_RE.match(first_line)
                         or re.search(r"@|University|Institute|Department|大学|研究所|学院|arXiv|bioRxiv|doi:|^Nature\b|^Science\b|^Cell\b", first_line, re.I)
                         or len(first_line) < 8)
        if not bad_first and len(first_line) <= 220:
            title = first_line
        else:
            cand = [ln for ln in lines[:8] if 8 <= len(ln) <= 160 and not CAPTION_RE.match(ln)
                    and not SECTION_EN.match(ln) and not SECTION_ZH.match(ln)]
            title = max(cand, key=len) if cand else first_line
    authors = (meta.get("author") or "").strip()
    if not authors:
        # Explicit labels are common in Chinese and English manuscripts.
        for ln in lines[:10]:
            m = re.match(r"^(?:作者|authors?|by)\s*[:：]?\s*(.+)$", ln, re.I)
            if m and len(m.group(1)) < 220:
                authors = m.group(1).strip()
                break
    if not authors:
        for ln in lines[:10]:
            if re.search(r"@|University|Institute|Department|大学|研究所|学院", ln) and len(ln) < 220:
                authors = ln
                break
    if not authors and len(lines) > 1 and len(lines[1]) < 200 and not SECTION_EN.match(lines[1]):
        authors = lines[1]
    venue = ""
    for ln in lines[:15]:
        if not ln or ln == title or ln == authors:
            continue
        if re.search(r"^(?:Venue|Journal|Conference|Proceedings|arXiv|bioRxiv|会议|期刊)\b|Nature|Science|Cell|Physical Review|IEEE|Proceedings|Conference|Journal|Transactions|ACM|LNCS", ln, re.I):
            # avoid treating a title that happens to contain 'Cell' or 'Science' as the venue
            if title and (ln in title or title in ln):
                continue
            venue = ln[:200]
            break
    venue = re.sub(r"^(?:Venue|会议|期刊)\s*[:：]\s*", "", venue, flags=re.I).strip()
    year = _find_year(first[:1200]) or _find_year(" ".join(lines[:15]))
    return {"title": clean_text(title), "authors": clean_text(authors), "venue": clean_text(venue), "year": year}


def extract_paper(path: Path, out_dir: Path, lang_hint: str = "en") -> Dict[str, Any]:
    """Extract text, sections, captions and available figures from a paper."""
    path = Path(path)
    warnings: List[str] = []
    pages: List[str] = []
    text = ""
    meta: Dict[str, Any] = {}
    backend = ""
    ext = path.suffix.lower()
    if ext == ".pdf":
        pages, text = _pdf_text_pdftotext(path, warnings, work_dir=out_dir)
        fitz_pages, fitz_text, fitz_meta = _pdf_text_fitz(path)
        if len("".join(fitz_pages)) > len("".join(pages)):
            pages, text, meta = fitz_pages, fitz_text, fitz_meta
            backend = "pymupdf"
        elif pages:
            backend = "pdftotext"
        if not pages and fitz_pages:
            pages = fitz_pages
            backend = "pymupdf"
        if not pages or len("".join(pages)) < 80:
            lib_pages, lib_backend, lib_warn = _pdf_text_libs(path, warnings)
            if len("".join(lib_pages)) > len("".join(pages)):
                pages = lib_pages
                backend = lib_backend
        if not pages:
            # last resort: OCR/text render; no OCR tool is assumed, record the limitation
            warnings.append("PDF has no extractable text layer; scanned pages need OCR or manual transcription")
    elif ext == ".docx":
        text, media, w = _read_docx(path)
        warnings.extend(w)
        pages = [text]
        backend = "docx_xml"
        meta = _docx_metadata(text, [p for p in text.splitlines() if p.strip()])
        tables = _docx_tables(path)
    elif ext in (".md", ".txt", ".tex", ".html", ".htm"):
        text = _decode_text_file(path)
        if ext in (".html", ".htm"):
            text = re.sub(r"<script.*?</script>|<style.*?</style>", " ", text, flags=re.S | re.I)
            text = html.unescape(re.sub(r"<[^>]+>", " ", text))
        pages = [text]
        backend = "text"
    else:
        warnings.append(f"unsupported paper format: {ext}")
    # Table rows are optional; when a PDF has no table finder this stays empty and
    # the planner still preserves the table caption as a locator-only evidence page.
    if ext == ".pdf" and "tables" not in locals():
        tables = _extract_pdf_tables_fitz(path)
    tables = tables if "tables" in locals() else []
    pages = [p if isinstance(p, str) else str(p) for p in pages]
    if not pages:
        pages = [""]
    sections, captions, abstract = _parse_pages(pages, lang_hint)
    if not meta:
        meta = {}
    md = _metadata_from_text(pages, meta, lang_hint)
    md["abstract"] = abstract or md.get("abstract", "")
    figures: List[Dict[str, Any]] = []
    fig_dir = Path(out_dir) / "extracted_figures"
    if ext == ".pdf":
        figures = _extract_pdf_figures_fitz(path, fig_dir, pages, captions)
        if not figures:
            figures = _extract_pdf_figures_pdftoppm(path, fig_dir, captions)
    elif ext == ".docx":
        # save embedded dx, media if any
        try:
            with zipfile.ZipFile(path) as zf:
                media_names = [n for n in zf.namelist() if n.startswith("word/media/")]
                fig_dir.mkdir(parents=True, exist_ok=True)
                for i, n in enumerate(media_names[:30], 1):
                    fp = fig_dir / f"docx_image_{i:02d}{Path(n).suffix or '.png'}"
                    fp.write_bytes(zf.read(n))
                    cap = captions[i - 1] if i - 1 < len(captions) else None
                    figures.append({"label": cap.get("label") if cap else f"Embedded image {i}",
                                    "caption": cap.get("caption") if cap else "", "page": 1,
                                    "path": str(fp), "source": "docx_media",
                                    "schematic": bool(SCHEMATIC_WORDS.search((cap or {}).get("caption", "")))})
        except Exception as exc:
            warnings.append(f"docx media extraction failed: {exc}")
    # drop empty front matter duplicate and attach captions to figures where possible
    for fig in figures:
        if not fig.get("caption"):
            for cap in captions:
                if cap.get("page") == fig.get("page") and cap.get("kind") == "figure":
                    fig["caption"] = cap.get("caption", "")
                    fig["label"] = cap.get("label", fig.get("label"))
                    fig["schematic"] = bool(SCHEMATIC_WORDS.search(fig["caption"]))
                    break
    for i, t in enumerate(tables):
        cap = next((c for c in captions if c.get("kind") == "table" and c.get("page") == t.get("page")), None)
        if cap is None and i < len([c for c in captions if c.get("kind") == "table"]):
            cap = [c for c in captions if c.get("kind") == "table"][i]
        if cap:
            t["label"] = cap.get("label", "")
            t["caption"] = cap.get("caption", "")
            t["page"] = cap.get("page", t.get("page", 1))
    result = {
        "path": str(path),
        "title": md.get("title", ""),
        "authors": md.get("authors", ""),
        "venue": md.get("venue", ""),
        "year": md.get("year", ""),
        "abstract": md.get("abstract", ""),
        "sections": sections,
        "captions": captions,
        "figures": figures,
        "tables": tables,
        "pages": [{"page": i + 1, "text": p} for i, p in enumerate(pages)],
        "page_count": len(pages),
        "full_text": "\n".join(pages),
        "extraction": {"backend": backend or "unknown", "chars": len("\n".join(pages)),
                       "pages": len(pages), "figures": len(figures), "tables": len(tables),
                       "encrypted": any("encrypted" in w.lower() or "password" in w.lower() for w in warnings),
                       "warnings": warnings},
    }
    return result


def save_extraction(extraction: Dict[str, Any], out_dir: Path) -> Path:
    p = Path(out_dir) / "paper_extract.json"
    write_json(p, extraction)
    return p
