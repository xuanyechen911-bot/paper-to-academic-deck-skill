"""Render PPTX to PDF/PNG when an office renderer is available; otherwise make an honest layout preview."""
from __future__ import annotations

import os
import re
import shutil
import subprocess
import tempfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from ppt_common import clean_text, ensure_dir, run_cmd, which, write_json


def _find_soffice() -> Optional[str]:
    for name in ("soffice", "libreoffice", "libreoffice7.6", "office-renderer", "office_renderer", "unoconv"):
        p = which(name)
        if p:
            return p
    env = os.environ.get("OFFICE_RENDERER")
    if env and Path(env).exists():
        return env
    return None


def _find_font(size: int) -> Any:
    from PIL import ImageFont  # type: ignore
    candidates = [
        "C:/Windows/Fonts/msyh.ttc", "C:/Windows/Fonts/msyhbd.ttc", "C:/Windows/Fonts/arial.ttf",
        "C:/Windows/Fonts/calibri.ttf", "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
        "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
        "/System/Library/Fonts/Supplemental/Arial.ttf",
    ]
    for c in candidates:
        if Path(c).exists():
            try:
                return ImageFont.truetype(c, size=size)
            except Exception:
                continue
    try:
        return ImageFont.load_default()
    except Exception:
        return None


def _wrap(draw: Any, text: str, font: Any, max_width: int) -> List[str]:
    words = str(text).split()
    if not words:
        return [""]
    lines: List[str] = []
    cur = words[0]
    for w in words[1:]:
        test = cur + " " + w
        try:
            width = draw.textlength(test, font=font)
        except Exception:
            width = len(test) * 8
        if width <= max_width:
            cur = test
        else:
            lines.append(cur)
            cur = w
    lines.append(cur)
    return lines


def _fallback_preview(plan: Dict[str, Any], out_dir: Path, prefix: str) -> Tuple[Path, List[Path], List[str]]:
    from PIL import Image, ImageDraw  # type: ignore
    warnings: List[str] = []
    preview_dir = ensure_dir(Path(out_dir) / "previews")
    W, H = 1280, 720
    slides = plan.get("slides", [])
    images: List[Image.Image] = []
    paths: List[Path] = []
    for i, s in enumerate(slides, 1):
        img = Image.new("RGB", (W, H), "#FFFFFF")
        d = ImageDraw.Draw(img)
        # accent bar
        d.rectangle([60, 36, 150, 44], fill="#1F4E79")
        title_font = _find_font(34 if len(s.get("title", "")) < 45 else 26)
        body_font = _find_font(21)
        small_font = _find_font(14)
        y = 62
        for line in _wrap(d, s.get("title", ""), title_font, W - 120):
            d.text((60, y), line, fill="#1F4E79", font=title_font)
            y += 42
        if s.get("subtitle"):
            y += 8
            for line in _wrap(d, s.get("subtitle", ""), body_font, W - 120):
                d.text((60, y), line, fill="#475569", font=body_font)
                y += 28
        y += 18
        vis = s.get("visual") or {}
        img_w = 480 if vis.get("path") else 0
        text_w = W - 120 - (img_w + 36 if img_w else 0)
        for b in s.get("bullets", [])[:6]:
            for line in _wrap(d, b, body_font, text_w):
                d.text((80, y), "• " + line if line == _wrap(d, b, body_font, text_w)[0] else "  " + line, fill="#1F2937", font=body_font)
                y += 30
            y += 8
        if vis.get("path") and Path(vis["path"]).exists():
            try:
                pic = Image.open(vis["path"]).convert("RGB")
                pic.thumbnail((480, 430))
                img.paste(pic, (W - 60 - pic.width, 170))
                cap = clean_text(vis.get("caption", ""))[:110]
                if cap:
                    d.text((W - 60 - pic.width, 170 + pic.height + 8), cap, fill="#475569", font=small_font)
            except Exception as exc:
                warnings.append(f"preview image skipped: {exc}")
        d.text((60, 686), f"{i} / {len(slides)}", fill="#64748B", font=small_font)
        fp = preview_dir / f"slide_{i:02d}.png"
        img.save(fp)
        paths.append(fp)
        images.append(img)
    pdf_path = Path(out_dir) / f"{prefix}.pdf"
    if images:
        images[0].save(pdf_path, "PDF", resolution=120.0, save_all=True, append_images=images[1:])
    else:
        Image.new("RGB", (W, H), "white").save(pdf_path, "PDF", resolution=120.0)
    return pdf_path, paths, warnings


def _pdf_pages_to_png(pdf_path: Path, preview_dir: Path, prefix: str = "slide") -> List[Path]:
    pdftoppm = which("pdftoppm")
    if pdftoppm:
        rc, out, err = run_cmd([pdftoppm, "-png", "-r", "140", str(pdf_path), str(preview_dir / prefix)], timeout=180)
        if rc == 0:
            return sorted(preview_dir.glob(f"{prefix}-*.png"))
    # PyMuPDF fallback
    try:
        import fitz  # type: ignore
        doc = fitz.open(str(pdf_path))
        paths = []
        for i, page in enumerate(doc, 1):
            pix = page.get_pixmap(dpi=140)
            fp = preview_dir / f"{prefix}-{i:02d}.png"
            pix.save(str(fp))
            paths.append(fp)
        return paths
    except Exception:
        return []


def render_deck(pptx_path: Path, out_dir: Path, plan: Optional[Dict[str, Any]] = None,
                prefix: str = "deck") -> Dict[str, Any]:
    pptx_path = Path(pptx_path)
    out_dir = ensure_dir(out_dir)
    preview_dir = ensure_dir(out_dir / "previews")
    result: Dict[str, Any] = {
        "pptx_path": str(pptx_path), "pdf_path": None, "preview_dir": str(preview_dir),
        "preview_images": [], "page_count": 0, "render_backend": "", "warnings": [],
        "fidelity": "",
    }
    pdf_path = out_dir / f"{prefix}.pdf"
    # Remove stale render outputs so a failed rerun cannot be mistaken for a fresh render.
    try:
        if pdf_path.exists():
            pdf_path.unlink()
        for old in preview_dir.glob("slide-*.png"):
            old.unlink()
        for old in preview_dir.glob("slide_*.png"):
            old.unlink()
    except Exception as exc:  # noqa: BLE001
        result["warnings"].append(f"could not clear stale previews: {exc}")
    renderer = _find_soffice()
    if renderer:
        # LibreOffice-compatible CLI is the reliable path; office-renderer wrappers may differ.
        name = Path(renderer).name.lower()
        if "soffice" in name or "libreoffice" in name:
            rc, out, err = run_cmd([renderer, "--headless", "--norestore", "--convert-to", "pdf", "--outdir", str(out_dir), str(pptx_path)], timeout=240)
            produced = sorted(out_dir.glob("*.pdf"), key=lambda p: p.stat().st_mtime, reverse=True)
            if produced:
                if produced[0] != pdf_path:
                    try:
                        shutil.move(str(produced[0]), str(pdf_path))
                    except Exception:
                        pdf_path = produced[0]
                result["render_backend"] = "libreoffice"
                result["fidelity"] = "office_render"
            else:
                result["warnings"].append(f"LibreOffice produced no PDF (rc={rc}): {(err or out)[:300]}")
        elif "unoconv" in name:
            rc, out, err = run_cmd([renderer, "-f", "pdf", "-o", str(out_dir), str(pptx_path)], timeout=240)
            produced = sorted(out_dir.glob("*.pdf"), key=lambda p: p.stat().st_mtime, reverse=True)
            if produced:
                if produced[0] != pdf_path:
                    try:
                        shutil.move(str(produced[0]), str(pdf_path))
                    except Exception:
                        pdf_path = produced[0]
                result["render_backend"] = "unoconv"
                result["fidelity"] = "office_render"
            else:
                result["warnings"].append(f"unoconv produced no PDF (rc={rc}): {(err or out)[:300]}")
        else:
            # Generic office-renderer wrappers vary; try the common command shapes and
            # accept any PDF produced in the output directory. Never claim Office fidelity
            # unless a PDF was actually produced by this renderer.
            before = {p.resolve() for p in out_dir.glob("*.pdf")}
            attempts = [
                ["--input", str(pptx_path), "--output", str(pdf_path)],
                ["--input", str(pptx_path), "--output-dir", str(out_dir), "--format", "pdf"],
                ["--input", str(pptx_path), "--output-dir", str(out_dir)],
                ["--file", str(pptx_path), "--out", str(out_dir)],
                [str(pptx_path), "--output", str(out_dir)],
                [str(pptx_path), str(pdf_path)],
                [str(pptx_path), str(out_dir)],
            ]
            for args in attempts:
                rc, out, err = run_cmd([renderer] + args, timeout=240)
                candidates = [p for p in out_dir.glob("*.pdf") if p.resolve() not in before]
                if not candidates and pdf_path.exists() and pdf_path.stat().st_size > 1000:
                    candidates = [pdf_path]
                if candidates:
                    produced = sorted(candidates, key=lambda p: p.stat().st_mtime, reverse=True)[0]
                    if produced.resolve() != pdf_path.resolve():
                        try:
                            shutil.move(str(produced), str(pdf_path))
                        except Exception:
                            pdf_path = produced
                    result["render_backend"] = name
                    result["fidelity"] = "office_render"
                    break
                result["warnings"].append(f"{name} attempt failed (rc={rc}): {(err or out)[:200]}")
    if not pdf_path.exists() or pdf_path.stat().st_size < 500:
        if plan:
            pdf_path, previews, warnings = _fallback_preview(plan, out_dir, prefix)
            result["warnings"].extend(warnings)
            result["preview_images"] = [str(p) for p in previews]
            result["render_backend"] = "pillow_fallback"
            result["fidelity"] = "layout_preview_not_office_render"
        else:
            result["warnings"].append("no renderer and no slide plan; PDF preview unavailable")
    if pdf_path.exists():
        result["pdf_path"] = str(pdf_path)
        if not result["preview_images"]:
            imgs = _pdf_pages_to_png(pdf_path, preview_dir, prefix="slide")
            if not imgs:
                # last resort: use PIL to rasterize the first PDF is not feasible; fall back to plan
                if plan:
                    _, imgs, warnings = _fallback_preview(plan, out_dir, prefix)
                    result["warnings"].extend(warnings)
            result["preview_images"] = [str(p) for p in imgs]
        result["page_count"] = len(result["preview_images"])
        if not result["page_count"]:
            try:
                data = Path(pdf_path).read_bytes()
                result["page_count"] = len(re.findall(rb"/Type\s*/Page\b", data))
            except Exception:
                pass
    return result
