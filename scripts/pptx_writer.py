"""Zero-dependency editable PPTX writer with optional template/master preservation.

The writer creates a valid OOXML presentation using stdlib zipfile + XML strings. It can
either build a clean academic deck or reuse a supplied .pptx/.potx template: the template's
master, layouts, theme, media and (when present) first slide skeleton are preserved, while
new content slides are created on the template's layouts.
"""
from __future__ import annotations

import re
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape

from ppt_common import clean_text, ensure_dir, truncate

NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"
NS = {"a": NS_A, "p": NS_P, "r": NS_R}
ET.register_namespace("a", NS_A)
ET.register_namespace("p", NS_P)
ET.register_namespace("r", NS_R)
ET.register_namespace("", NS_CT)

EMU_IN = 914400
SLIDE_W = 12192000
SLIDE_H = 6858000

DEFAULT_COLORS = {
    "dark": "111827", "text": "1F2937", "muted": "475569", "accent": "1F4E79",
    "accent2": "2E75B6", "light": "F3F6FA", "white": "FFFFFF", "line": "CBD5E1",
}

DEFAULT_THEME = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="{NS_A}" name="Academic">
  <a:themeElements>
    <a:clrScheme name="Academic">
      <a:dk1><a:srgbClr val="111827"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="1F2937"/></a:dk2><a:lt2><a:srgbClr val="F3F6FA"/></a:lt2>
      <a:accent1><a:srgbClr val="1F4E79"/></a:accent1><a:accent2><a:srgbClr val="2E75B6"/></a:accent2>
      <a:accent3><a:srgbClr val="0F766E"/></a:accent3><a:accent4><a:srgbClr val="B45309"/></a:accent4>
      <a:accent5><a:srgbClr val="6D28D9"/></a:accent5><a:accent6><a:srgbClr val="BE123C"/></a:accent6>
      <a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="Academic">
      <a:majorFont><a:latin typeface="Arial"/><a:ea typeface="Microsoft YaHei"/><a:cs typeface="Arial"/></a:majorFont>
      <a:minorFont><a:latin typeface="Arial"/><a:ea typeface="Microsoft YaHei"/><a:cs typeface="Arial"/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="Academic">
      <a:fillStyleLst>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
      </a:fillStyleLst>
      <a:lnStyleLst>
        <a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>
        <a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>
        <a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>
      </a:lnStyleLst>
      <a:effectStyleLst>
        <a:effectStyle><a:effectLst/></a:effectStyle>
        <a:effectStyle><a:effectLst/></a:effectStyle>
        <a:effectStyle><a:effectLst/></a:effectStyle>
      </a:effectStyleLst>
      <a:bgFillStyleLst>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
      </a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>
</a:theme>'''


def _p(tag: str) -> str:
    return f"{{{NS_P}}}{tag}"


def _a(tag: str) -> str:
    return f"{{{NS_A}}}{tag}"


def xesc(s: Any) -> str:
    return escape(clean_text(s), {'"': "&quot;", "'": "&apos;"})


def emu(inches: float) -> int:
    return int(round(inches * EMU_IN))


def pposix(value: Any) -> str:
    return str(value).replace("\\", "/")


def _fit_box(path: Path, x: int, y: int, cx: int, cy: int) -> Tuple[int, int, int, int]:
    """Fit an image inside a box while preserving aspect ratio (centered)."""
    try:
        from PIL import Image  # type: ignore
        with Image.open(path) as im:
            w, h = im.size
        if w > 0 and h > 0:
            scale = min(cx / w, cy / h)
            nw, nh = int(w * scale), int(h * scale)
            return x + (cx - nw) // 2, y + (cy - nh) // 2, nw, nh
    except Exception:
        pass
    return x, y, cx, cy


def _text_run(text: str, size: int = 1800, bold: bool = False, color: str = "1F2937",
              font: str = "Arial", italic: bool = False) -> str:
    return (f'<a:r><a:rPr lang="en-US" sz="{size}" b="{1 if bold else 0}" i="{1 if italic else 0}" dirty="0">'
            f'<a:solidFill><a:srgbClr val="{color}"/></a:solidFill>'
            f'<a:latin typeface="{xesc(font)}"/><a:ea typeface="Microsoft YaHei"/></a:rPr>'
            f'<a:t>{xesc(text)}</a:t></a:r>')


def _paragraph(text: str, size: int = 1800, bold: bool = False, color: str = "1F2937",
               bullet: bool = False, level: int = 0, align: str = "l", space_after: int = 500,
               font: str = "Arial") -> str:
    ppr = f'<a:pPr algn="{align}" marL="{int(level*0.25*EMU_IN)}" indent="{0 if not bullet else -180000}">'
    if bullet:
        ppr += '<a:buChar char="•"/></a:pPr>'
    else:
        ppr += '<a:buNone/></a:pPr>'
    return (f'<a:p>{ppr}{_text_run(text, size, bold, color, font)}'
            f'<a:endParaRPr lang="en-US" sz="{size}"/></a:p>')


def _body(paragraphs_xml: List[str]) -> str:
    if not paragraphs_xml:
        paragraphs_xml = ["<a:p/>"]
    return ('<p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" anchor="t">'
            '<a:normAutofit/></a:bodyPr><a:lstStyle/>' + "".join(paragraphs_xml) + '</p:txBody>')


def _shape_textbox(sid: int, name: str, x: int, y: int, cx: int, cy: int,
                   paragraphs: List[str], anchor: str = "t", fill: Optional[str] = None,
                   line: Optional[str] = None, radius: bool = False) -> str:
    fill_xml = f'<a:solidFill><a:srgbClr val="{fill}"/></a:solidFill>' if fill else "<a:noFill/>"
    line_xml = f'<a:ln w="12700"><a:solidFill><a:srgbClr val="{line}"/></a:solidFill></a:ln>' if line else '<a:ln><a:noFill/></a:ln>'
    geom = "roundRect" if radius else "rect"
    return (f'<p:sp><p:nvSpPr><p:cNvPr id="{sid}" name="{xesc(name)}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr/></p:nvSpPr>'
            f'<p:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
            f'<a:prstGeom prst="{geom}"><a:avLst/></a:prstGeom>{fill_xml}{line_xml}</p:spPr>'
            f'<p:txBody><a:bodyPr wrap="square" lIns="91440" tIns="45720" rIns="91440" bIns="45720" anchor="{anchor}"><a:normAutofit/></a:bodyPr><a:lstStyle/>'
            + ("".join(paragraphs) if paragraphs else "<a:p/>") + '</p:txBody></p:sp>')


def _shape_placeholder(sid: int, name: str, ph_type: str, idx: Optional[str], paragraphs: List[str],
                       x: Optional[int] = None, y: Optional[int] = None, cx: Optional[int] = None, cy: Optional[int] = None) -> str:
    ph = f'<p:ph type="{ph_type}"' + (f' idx="{idx}"' if idx is not None else "") + '/>'
    xfrm = ""
    if None not in (x, y, cx, cy):
        xfrm = f'<a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
    return (f'<p:sp><p:nvSpPr><p:cNvPr id="{sid}" name="{xesc(name)}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'
            f'<p:nvPr>{ph}</p:nvPr></p:nvSpPr><p:spPr>{xfrm}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
            f'<p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" anchor="t"><a:normAutofit/></a:bodyPr><a:lstStyle/>'
            + "".join(paragraphs) + '</p:txBody></p:sp>')


def _shape_picture(sid: int, name: str, rid: str, x: int, y: int, cx: int, cy: int) -> str:
    return (f'<p:pic><p:nvPicPr><p:cNvPr id="{sid}" name="{xesc(name)}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>'
            f'<p:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
            f'<p:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>')


def _shape_table(sid: int, name: str, x: int, y: int, cx: int, cy: int,
                 rows: List[List[str]], header: bool = True, font_size: int = 1300) -> str:
    nrows = max(1, len(rows))
    ncols = max(1, max(len(r) for r in rows))
    col_w = max(1, cx // ncols)
    row_h = max(1, cy // nrows)
    trs = []
    for ri, row in enumerate(rows):
        cells = []
        for ci in range(ncols):
            txt = row[ci] if ci < len(row) else ""
            fill = "1F4E79" if (header and ri == 0) else ("F3F6FA" if ri % 2 == 0 else "FFFFFF")
            color = "FFFFFF" if (header and ri == 0) else "1F2937"
            paras = [_paragraph(txt, font_size, bold=(header and ri == 0), color=color)]
            cells.append(f'<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>' + "".join(paras) + f'</a:txBody><a:tcPr marL="45720" marR="45720" marT="22860" marB="22860"><a:solidFill><a:srgbClr val="{fill}"/></a:solidFill></a:tcPr></a:tc>')
        trs.append(f'<a:tr h="{row_h}">' + "".join(cells) + '</a:tr>')
    return (f'<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="{sid}" name="{xesc(name)}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>'
            f'<p:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></p:xfrm>'
            f'<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">'
            f'<a:tbl><a:tblPr firstRow="{1 if header else 0}" bandRow="1"/><a:tblGrid>'
            + "".join(f'<a:gridCol w="{col_w}"/>' for _ in range(ncols))
            + '</a:tblGrid>' + "".join(trs) + '</a:tbl></a:graphicData></a:graphic></p:graphicFrame>')


class DeckBuilder:
    def __init__(self, template_path: Optional[Path] = None, language: str = "en",
                 slide_w: int = SLIDE_W, slide_h: int = SLIDE_H, theme_colors: Optional[Dict[str, str]] = None):
        self.language = language
        self.slide_w = slide_w
        self.slide_h = slide_h
        self.colors = dict(DEFAULT_COLORS)
        if theme_colors:
            self.colors.update({k: v for k, v in theme_colors.items() if isinstance(v, str)})
        self.font_latin = "Arial"
        self.parts: Dict[str, bytes] = {}
        self.template = Path(template_path) if template_path and Path(template_path).exists() else None
        self.template_slides: List[str] = []
        self.slide_parts: List[str] = []
        self.notes_parts: List[str] = []
        self.media: List[Tuple[str, bytes]] = []
        self._media_counter = 0
        self._slide_counter = 0
        self._rel_counter = 0
        self._has_notes_master = False
        self._cover_template_slide: Optional[str] = None
        self._content_skeleton: Dict[str, Any] = {}
        self._content_skeletons: List[Dict[str, Any]] = []
        self._skeleton_used = 0
        self.used_template = False
        self.template_error = ""
        self.layouts: Dict[str, Dict[str, Any]] = {}
        self.presentation_extra_rels: Dict[str, str] = {}
        self.pres_sld_ids: List[Tuple[int, str]] = []
        self.content_overrides: Dict[str, str] = {}
        self._load_base()

    # ---------- base loading ----------
    def _load_base(self) -> None:
        if self.template:
            try:
                self._load_template()
                self.used_template = True
                return
            except Exception as exc:  # noqa: BLE001
                # Fall back to a clean default deck, but keep a visible provenance note.
                self.template_error = f"template load failed: {exc}"
                self.parts = {}
        self._build_default_base()

    def _load_template(self) -> None:
        assert self.template
        with zipfile.ZipFile(self.template) as zf:
            names = zf.namelist()
            self.parts = {n: zf.read(n) for n in names if not n.endswith("/")}
        pres = ET.fromstring(self.parts["ppt/presentation.xml"])
        sz = pres.find(_p("sldSz"))
        if sz is not None:
            self.slide_w = int(sz.get("cx", self.slide_w))
            self.slide_h = int(sz.get("cy", self.slide_h))
        # theme colors / fonts
        theme_name = None
        if "ppt/theme/theme1.xml" in self.parts:
            theme_name = "ppt/theme/theme1.xml"
        else:
            for n in self.parts:
                if re.match(r"ppt/theme/theme\\d+\\.xml$", n):
                    theme_name = n
                    break
        self.theme_path = theme_name
        if theme_name:
            try:
                th = ET.fromstring(self.parts[theme_name])
                cs = th.find(".//a:clrScheme", NS)
                if cs is not None:
                    mapping = {"dk1": "text", "lt1": "white", "dk2": "dark", "accent1": "accent", "accent2": "accent2", "lt2": "light"}
                    for src, dst in mapping.items():
                        el = cs.find(_a(src))
                        if el is not None:
                            clr = el.find(_a("srgbClr"))
                            if clr is not None and clr.get("val"):
                                self.colors[dst] = clr.get("val")
                fs = th.find(".//a:fontScheme", NS)
                if fs is not None:
                    lat = fs.find(".//a:minorFont/a:latin", NS)
                    if lat is not None and lat.get("typeface"):
                        self.font_latin = lat.get("typeface")
            except Exception:
                pass
        self.font_latin = getattr(self, "font_latin", "Arial")
        # presentation rels
        rels_path = "ppt/_rels/presentation.xml.rels"
        rels = ET.fromstring(self.parts[rels_path]) if rels_path in self.parts else ET.Element(f"{{{NS_REL}}}Relationships")
        self.pres_rels_root = rels
        rel_map = {r.get("Id"): r for r in rels}
        self.pres_rel_map = rel_map
        # identify master/layouts
        layout_paths: List[str] = []
        for r in list(rels):
            tgt = r.get("Target", "")
            typ = r.get("Type", "")
            if typ.endswith("/slideMaster"):
                mp = self._norm_target("ppt/presentation.xml", tgt)
                mrels_path = pposix(Path(mp).parent / "_rels" / (Path(mp).name + ".rels"))
                if mrels_path in self.parts:
                    mrels = ET.fromstring(self.parts[mrels_path])
                    for mr in mrels:
                        mt = mr.get("Target", "")
                        if mr.get("Type", "").endswith("/slideLayout"):
                            layout_paths.append(self._norm_target(mp, mt))
            if typ.endswith("/notesMaster"):
                self._has_notes_master = True
                self.notes_master_path = self._norm_target("ppt/presentation.xml", tgt)
        # existing slides
        old_slides: List[str] = []
        sld_id_lst = pres.find(_p("sldIdLst"))
        if sld_id_lst is not None:
            for sid in list(sld_id_lst):
                rid = sid.get(f"{{{NS_R}}}id")
                rel = rel_map.get(rid)
                if rel is not None and rel.get("Target", "").endswith(".xml"):
                    old_slides.append(self._norm_target("ppt/presentation.xml", rel.get("Target", "")))
        self.template_slides = old_slides
        self._capture_content_skeleton(old_slides)
        # remove existing slides/notes from parts and presentation relationships
        keep_first = old_slides[0] if old_slides else None
        for old in old_slides:
            if old == keep_first:
                continue
            self._remove_part(old)
        for n in list(self.parts):
            if n.startswith("ppt/notesSlides/") and n.endswith(".xml"):
                self._remove_part(n)
        # remove old slide relationship entries (keep cover later)
        keep_rels = set()
        if keep_first:
            for rid, rel in rel_map.items():
                if self._norm_target("ppt/presentation.xml", rel.get("Target", "")) == keep_first:
                    keep_rels.add(rid)
        for r in list(rels):
            typ = r.get("Type", "")
            if typ.endswith("/slide") and r.get("Id") not in keep_rels:
                rels.remove(r)
        if sld_id_lst is not None:
            for sid in list(sld_id_lst):
                rid = sid.get(f"{{{NS_R}}}id")
                if rid not in keep_rels:
                    sld_id_lst.remove(sid)
        # if keep_first, delete its notes relation (notes slide parts were removed)
        if keep_first:
            self._cover_template_slide = keep_first
        # layout metadata
        self.layout_paths = layout_paths
        self.layouts = {}
        for lp in layout_paths:
            self.layouts[lp] = self._inspect_layout(lp)
        # content types root
        if "[Content_Types].xml" in self.parts:
            self.ct_root = ET.fromstring(self.parts["[Content_Types].xml"])
        else:
            self.ct_root = ET.Element(f"{{{NS_CT}}}Types")
        # drop overrides for parts removed while clearing the template's old slides
        for ov in list(self.ct_root.findall(f"{{{NS_CT}}}Override")):
            pn = (ov.get("PartName") or "").lstrip("/")
            if pn and pn not in self.parts:
                self.ct_root.remove(ov)
        # clean the kept cover slide's relationship file from stale notes-slide links
        if self._cover_template_slide:
            cpath = self._cover_template_slide
            crels = pposix(Path(cpath).parent / "_rels" / (Path(cpath).name + ".rels"))
            if crels in self.parts:
                try:
                    cr = ET.fromstring(self.parts[crels])
                    for r in list(cr):
                        if (r.get("Type") or "").endswith("/notesSlide") or (r.get("Target") or "").strip("/").startswith("notesSlides/"):
                            cr.remove(r)
                    self.parts[crels] = ET.tostring(cr, encoding="utf-8", xml_declaration=True)
                except Exception:
                    pass
        # presentation tree
        self.pres_root = pres
        self.pres_rels_root = rels

    def _capture_content_skeleton(self, old_slides: List[str]) -> None:
        """Remember one text-based starting-deck content slide for later adaptation.

        A template is often an actual starting deck: its content slide skeletons carry
        per-slide backgrounds, shapes, and placeholder geometry that a layout alone does
        not reproduce. We clone one clean (no photo) content skeleton and replace its
        placeholder text; figure/table slides still use the template layout so an image
        does not collide with sample artwork.
        """
        self._content_skeleton = {}
        self._content_skeletons = []
        for old in old_slides[1:]:
            raw = self.parts.get(old)
            if not raw:
                continue
            try:
                root = ET.fromstring(raw)
            except Exception:
                continue
            if root.findall(".//p:pic", NS):
                continue
            ph_types = []
            for ph in root.findall(".//p:ph", NS):
                ph_types.append(ph.get("type", "body"))
            if not any(t in ("body", "obj", "tbl", "chart", "dgm", "pic") for t in ph_types):
                continue
            title_text = ""
            for sp in root.findall(".//p:sp", NS):
                ph = sp.find(".//p:ph", NS)
                if ph is not None and ph.get("type", "body") in ("title", "ctrTitle"):
                    title_text = "".join((t.text or "") for t in sp.findall(".//a:t", NS))
                    break
            if re.search(r"thank|question|q\s*&\s*a|讨论|谢谢|提问", title_text, re.I):
                continue
            rels_path = pposix(Path(old).parent / "_rels" / (Path(old).name + ".rels"))
            rels_raw = self.parts.get(rels_path, b"")
            try:
                if rels_raw:
                    rels_root = ET.fromstring(rels_raw)
                    for r in list(rels_root):
                        if (r.get("Type") or "").endswith("/notesSlide"):
                            rels_root.remove(r)
                    rels_raw = ET.tostring(rels_root, encoding="utf-8", xml_declaration=True)
            except Exception:
                rels_raw = b""
            self._content_skeletons.append({"source": old, "xml": raw, "rels": rels_raw,
                                             "title": title_text})
        if self._content_skeletons:
            self._content_skeleton = self._content_skeletons[0]

    def _replace_skeleton_text(self, root: ET.Element, title: str, subtitle: str,
                               bullets: List[str]) -> None:
        title_paras = [_paragraph(title, 2400 if len(title) <= 72 else 2000, True,
                                  self.colors["dark"], font=self.font_latin)]
        body_paras = [_paragraph(b, 1700 if len(bullets) <= 3 else 1500, False, self.colors["text"],
                                 bullet=True, space_after=600, font=self.font_latin) for b in bullets[:6]]
        sub_paras = [_paragraph(subtitle, 1700, False, self.colors["muted"], font=self.font_latin)] if subtitle else []
        did_title = False
        did_body = False
        for sp in root.findall(".//p:sp", NS):
            ph = sp.find(".//p:ph", NS)
            if ph is None:
                continue
            typ = ph.get("type", "body")
            tx = sp.find(_p("txBody"))
            if tx is None:
                continue
            if typ in ("title", "ctrTitle"):
                paras = title_paras
                did_title = True
            elif typ in ("subTitle",):
                paras = sub_paras
            elif typ in ("body", "obj", "tbl", "chart", "dgm"):
                if did_body:
                    paras = ["<a:p/>"]
                else:
                    paras = body_paras
                    did_body = True
            else:
                continue
            for child in list(tx):
                if child.tag == _a("p"):
                    tx.remove(child)
            for frag in paras:
                tx.append(ET.fromstring(f'<root xmlns:a="{NS_A}">{frag}</root>')[0])
        if not did_title:
            texts = root.findall(".//a:t", NS)
            if texts:
                texts[0].text = title
        if not did_body and bullets:
            sp_tree = root.find(".//p:spTree", NS)
            if sp_tree is not None:
                frag = _shape_textbox(905, "Body", emu(0.7), emu(1.4), emu(11.95), emu(5.35), body_paras)
                sp_tree.append(ET.fromstring(f'<root xmlns:p="{NS_P}" xmlns:a="{NS_A}" xmlns:r="{NS_R}">{frag}</root>')[0])

    def _add_skeleton_slide(self, slide_plan: Dict[str, Any], index: int, total: int, footer: str) -> str:
        self._skeleton_used += 1
        skel = self._content_skeletons[(index - 2) % max(1, len(self._content_skeletons))]
        self._slide_counter += 1
        num = self._slide_counter
        while f"ppt/slides/slide{num}.xml" in self.parts:
            num += 1
        self._slide_counter = max(self._slide_counter, num)
        slide_path = f"ppt/slides/slide{num}.xml"
        root = ET.fromstring(skel["xml"])
        title = clean_text(slide_plan.get("title", ""))
        subtitle = clean_text(slide_plan.get("subtitle", ""))
        bullets = [clean_text(b) for b in (slide_plan.get("bullets") or []) if clean_text(b)]
        self._replace_skeleton_text(root, title, subtitle, bullets)
        # Add a restrained footer/page marker only when the starting slide does not
        # already contain the supplied footer text; template artwork is left intact.
        raw_text = "".join((t.text or "") for t in root.findall(".//a:t", NS))
        sp_tree = root.find(".//p:spTree", NS)
        if sp_tree is not None:
            extra = ""
            if footer and clean_text(footer) not in raw_text:
                extra += _shape_textbox(906, "Footer", emu(0.65), emu(7.12), emu(10.4), emu(0.26),
                                        [_paragraph(truncate(footer, 90), 850, False, self.colors["muted"], font=self.font_latin)])
            if not re.search(r"\b\d+\s*/\s*\d+\b|slide number|页码", raw_text, re.I):
                extra += _shape_textbox(907, "Slide number", emu(11.55), emu(7.12), emu(1.1), emu(0.26),
                                        [_paragraph(f"{index} / {total}", 850, False, self.colors["muted"], align="r", font=self.font_latin)])
            for frag in (extra,):
                if frag:
                    sp_tree.append(ET.fromstring(f'<root xmlns:p="{NS_P}" xmlns:a="{NS_A}" xmlns:r="{NS_R}">{frag}</root>')[0])
        xml = ET.tostring(root, encoding="unicode")
        xml = xml.replace("ns0:", "p:").replace("ns1:", "r:").replace("ns2:", "a:")
        self.parts[slide_path] = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + xml).encode("utf-8")
        rels_raw = skel.get("rels") or self._rels_xml([]).encode("utf-8")
        self.parts[f"ppt/slides/_rels/slide{num}.xml.rels"] = rels_raw
        self.slide_parts.append(slide_path)
        self._add_notes(slide_plan, slide_path)
        return slide_path

    def _remove_part(self, name: str) -> None:
        self.parts.pop(name, None)
        rels = pposix(Path(name).parent / "_rels" / (Path(name).name + ".rels"))
        self.parts.pop(rels, None)

    def _norm_target(self, base_part: str, target: str) -> str:
        target = target.lstrip("/")
        if target.startswith("ppt/"):
            return target
        base_dir = Path(base_part).parent
        # resolve .. and .
        parts = []
        for seg in (base_dir / target).parts:
            if seg in ("", "."):
                continue
            if seg == "..":
                if parts:
                    parts.pop()
            else:
                parts.append(seg)
        return "/".join(parts)

    def _inspect_layout(self, layout_path: str) -> Dict[str, Any]:
        info: Dict[str, Any] = {"path": layout_path, "name": Path(layout_path).stem, "placeholders": [], "title": None, "body": None, "subtitle": None}
        try:
            root = ET.fromstring(self.parts[layout_path])
            cSld = root.find(_p("cSld"))
            if cSld is not None:
                info["name"] = cSld.get("name", info["name"])
            for sp in root.findall(".//p:sp", NS):
                ph = sp.find(".//p:ph", NS)
                if ph is None:
                    continue
                ph_type = ph.get("type", "body")
                ph_idx = ph.get("idx")
                info["placeholders"].append({"type": ph_type, "idx": ph_idx})
                if ph_type in ("title", "ctrTitle") and info["title"] is None:
                    info["title"] = {"type": ph_type, "idx": ph_idx}
                elif ph_type in ("subTitle",) and info["subtitle"] is None:
                    info["subtitle"] = {"type": ph_type, "idx": ph_idx}
                elif ph_type in ("body", "obj", "pic", "tbl", "chart", "dgm", "media", "clipArt") and info["body"] is None:
                    info["body"] = {"type": ph_type, "idx": ph_idx}
        except Exception:
            pass
        return info

    def _select_layout(self, kind: str) -> Optional[str]:
        if not self.layouts:
            return None
        items = list(self.layouts.values())
        if kind == "title":
            for it in items:
                nm = (it.get("name", "") + " " + it.get("path", "")).lower()
                if ("title" in nm or "cover" in nm or "封面" in nm) and ("content" not in nm and "正文" not in nm):
                    if it.get("subtitle") or it.get("body"):
                        return it["path"]
            for it in items:
                if it.get("subtitle"):
                    return it["path"]
        else:
            for it in items:
                nm = (it.get("name", "") + " " + it.get("path", "")).lower()
                if ("content" in nm or "正文" in nm or "title and content" in nm) and it.get("body"):
                    return it["path"]
            for it in items:
                if it.get("body"):
                    return it["path"]
        return items[0]["path"] if items else None

    def _build_default_base(self) -> None:
        self.parts = {}
        self.layout_paths = ["ppt/slideLayouts/slideLayout1.xml", "ppt/slideLayouts/slideLayout2.xml"]
        self.layouts = {
            "ppt/slideLayouts/slideLayout1.xml": {"path": "ppt/slideLayouts/slideLayout1.xml", "name": "Title Slide", "title": {"type": "title", "idx": None}, "subtitle": {"type": "subTitle", "idx": "1"}, "body": None},
            "ppt/slideLayouts/slideLayout2.xml": {"path": "ppt/slideLayouts/slideLayout2.xml", "name": "Title and Content", "title": {"type": "title", "idx": None}, "subtitle": None, "body": {"type": "body", "idx": "1"}},
        }
        self.theme_path = "ppt/theme/theme1.xml"
        self.notes_master_path = "ppt/notesMasters/notesMaster1.xml"
        self._has_notes_master = True
        self.parts["ppt/theme/theme1.xml"] = DEFAULT_THEME.encode("utf-8")
        self.parts["ppt/slideMasters/slideMaster1.xml"] = self._master_xml().encode("utf-8")
        self.parts["ppt/slideMasters/_rels/slideMaster1.xml.rels"] = self._rels_xml([
            ("rId1", "slideLayout", "slideLayout1.xml", "../slideLayouts/slideLayout1.xml"),
            ("rId2", "slideLayout", "slideLayout2.xml", "../slideLayouts/slideLayout2.xml"),
            ("rId3", "theme", "theme1.xml", "../theme/theme1.xml"),
        ]).encode("utf-8")
        self.parts["ppt/slideLayouts/slideLayout1.xml"] = self._layout_xml("Title Slide", "title", [
            ("title", None, 0.8, 1.55, 11.73, 1.5),
            ("subTitle", "1", 0.8, 3.35, 11.73, 1.4),
        ]).encode("utf-8")
        self.parts["ppt/slideLayouts/slideLayout2.xml"] = self._layout_xml("Title and Content", "obj", [
            ("title", None, 0.65, 0.35, 12.0, 0.85),
            ("body", "1", 0.7, 1.4, 11.95, 5.35),
        ]).encode("utf-8")
        for lp in self.layout_paths:
            self.parts[f"ppt/slideLayouts/_rels/{Path(lp).name}.rels"] = self._rels_xml([
                ("rId1", "slideMaster", "slideMaster1.xml", "../slideMasters/slideMaster1.xml")
            ]).encode("utf-8")
        self.parts["ppt/notesMasters/notesMaster1.xml"] = self._notes_master_xml().encode("utf-8")
        self.parts["ppt/notesMasters/_rels/notesMaster1.xml.rels"] = self._rels_xml([
            ("rId1", "theme", "theme1.xml", "../theme/theme1.xml")
        ]).encode("utf-8")
        self.parts["ppt/presProps.xml"] = self._pres_props_xml().encode("utf-8")
        self.parts["ppt/viewProps.xml"] = self._view_props_xml().encode("utf-8")
        self.parts["ppt/tableStyles.xml"] = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                                              f'<a:tblStyleLst xmlns:a="{NS_A}" def="{ "0" }"/>').encode("utf-8")
        self.parts["docProps/core.xml"] = self._core_xml().encode("utf-8")
        self.parts["docProps/app.xml"] = self._app_xml().encode("utf-8")
        self.pres_root = ET.fromstring(f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="{NS_A}" xmlns:r="{NS_R}" xmlns:p="{NS_P}" saveSubsetFonts="1">
 <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
 <p:notesMasterIdLst><p:notesMasterId id="2147483648" r:id="rId2"/></p:notesMasterIdLst>
 <p:sldIdLst/>
 <p:sldSz cx="{self.slide_w}" cy="{self.slide_h}" type="screen16x9"/>
 <p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>''')
        self.pres_rels_root = ET.fromstring(f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="{NS_REL}">
 <Relationship Id="rId1" Type="{NS_R}/slideMaster" Target="slideMasters/slideMaster1.xml"/>
 <Relationship Id="rId2" Type="{NS_R}/notesMaster" Target="notesMasters/notesMaster1.xml"/>
 <Relationship Id="rId3" Type="{NS_R}/theme" Target="theme/theme1.xml"/>
 <Relationship Id="rId4" Type="{NS_R}/presProps" Target="presProps.xml"/>
 <Relationship Id="rId5" Type="{NS_R}/viewProps" Target="viewProps.xml"/>
 <Relationship Id="rId6" Type="{NS_R}/tableStyles" Target="tableStyles.xml"/>
</Relationships>''')
        # ct root built at save; seed overrides not needed
        self.ct_root = ET.Element(f"{{{NS_CT}}}Types")
        self.pres_extra_rel_start = 20

    def _rels_xml(self, rels: List[Tuple[str, str, str, str]]) -> str:
        base = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        out = [f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="{NS_REL}">']
        for rid, kind, _name, target in rels:
            if kind in ("slideLayout", "slideMaster", "theme", "slide", "notesSlide", "notesMaster", "image", "presProps", "viewProps", "tableStyles"):
                typ = f"{base}/{kind}"
            else:
                typ = kind
            out.append(f'<Relationship Id="{rid}" Type="{typ}" Target="{xesc(target)}"/>')
        out.append("</Relationships>")
        return "".join(out)

    def _master_xml(self) -> str:
        c = self.colors
        shapes = []
        shapes.append(_shape_textbox(2, "Title Placeholder", emu(0.65), emu(0.35), emu(12.0), emu(0.85),
                                     [_paragraph("Title", 3000, True, c["dark"], font=self.font_latin)]))
        shapes.append(_shape_textbox(3, "Body Placeholder", emu(0.7), emu(1.4), emu(11.95), emu(5.35),
                                     [_paragraph("Body", 1800, False, c["text"], font=self.font_latin)]))
        return (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sldMaster xmlns:a="{NS_A}" xmlns:r="{NS_R}" xmlns:p="{NS_P}">'
                f'<p:cSld name="Academic Master"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
                f'<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
                + "".join(shapes) + '</p:spTree></p:cSld>'
                '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
                '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/><p:sldLayoutId id="2147483650" r:id="rId2"/></p:sldLayoutIdLst>'
                '<p:txStyles><p:titleStyle><a:lvl1pPr><a:defRPr sz="3000" b="1"><a:solidFill><a:schemeClr val="dk1"/></a:solidFill><a:latin typeface="Arial"/></a:defRPr></a:lvl1pPr></p:titleStyle>'
                '<p:bodyStyle><a:lvl1pPr><a:defRPr sz="1800"><a:solidFill><a:schemeClr val="dk1"/></a:solidFill><a:latin typeface="Arial"/></a:defRPr></a:lvl1pPr></p:bodyStyle>'
                '<p:otherStyle><a:lvl1pPr><a:defRPr sz="1800"><a:solidFill><a:schemeClr val="dk1"/></a:solidFill><a:latin typeface="Arial"/></a:defRPr></a:lvl1pPr></p:otherStyle></p:txStyles></p:sldMaster>')

    def _layout_xml(self, name: str, typ: str, placeholders: List[Tuple[str, Optional[str], float, float, float, float]]) -> str:
        shapes = []
        sid = 2
        for ph_type, ph_idx, x, y, cx, cy in placeholders:
            ph = f'<p:ph type="{ph_type}"' + (f' idx="{ph_idx}"' if ph_idx is not None else "") + '/>'
            shapes.append(f'<p:sp><p:nvSpPr><p:cNvPr id="{sid}" name="{xesc(ph_type)} {sid}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr>{ph}</p:nvPr></p:nvSpPr>'
                          f'<p:spPr><a:xfrm><a:off x="{emu(x)}" y="{emu(y)}"/><a:ext cx="{emu(cx)}" cy="{emu(cy)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
                          f'<p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>')
            sid += 1
        return (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sldLayout xmlns:a="{NS_A}" xmlns:r="{NS_R}" xmlns:p="{NS_P}" type="{typ}" preserve="1">'
                f'<p:cSld name="{xesc(name)}"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
                f'<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
                + "".join(shapes) + '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>')

    def _notes_master_xml(self) -> str:
        body = _shape_placeholder(2, "Notes Placeholder", "body", "1", [_paragraph("Notes", 1200, False, "1F2937")])
        return (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:notesMaster xmlns:a="{NS_A}" xmlns:r="{NS_R}" xmlns:p="{NS_P}">'
                f'<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
                f'<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
                + body + '</p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
                '<p:notesStyle><a:lvl1pPr><a:defRPr sz="1200"><a:solidFill><a:schemeClr val="dk1"/></a:solidFill><a:latin typeface="Arial"/></a:defRPr></a:lvl1pPr></p:notesStyle></p:notesMaster>')

    def _pres_props_xml(self) -> str:
        return f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:presentationPr xmlns:a="{NS_A}" xmlns:r="{NS_R}" xmlns:p="{NS_P}"/>'

    def _view_props_xml(self) -> str:
        return f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:viewPr xmlns:a="{NS_A}" xmlns:r="{NS_R}" xmlns:p="{NS_P}"/>'

    def _core_xml(self) -> str:
        return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
                'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
                '<dc:title>Academic presentation</dc:title><dc:creator>paper-to-academic-deck</dc:creator><cp:lastModifiedBy>paper-to-academic-deck</cp:lastModifiedBy></cp:coreProperties>')

    def _app_xml(self) -> str:
        return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" '
                'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
                '<Application>paper-to-academic-deck</Application><PresentationFormat>Widescreen</PresentationFormat></Properties>')

    # ---------- public build ----------
    def add_slide(self, slide_plan: Dict[str, Any], index: int, total: int, footer: str = "") -> str:
        self._slide_counter += 1
        self._slide_media_rels = []
        num = self._slide_counter
        # The kept template cover may not be slide1.xml; never overwrite it.
        while f"ppt/slides/slide{num}.xml" in self.parts:
            num += 1
        self._slide_counter = max(self._slide_counter, num)
        layout_path = self._select_layout("title" if slide_plan.get("layout") == "title" else "content")
        layout = self.layouts.get(layout_path or "", {})
        shapes: List[str] = []
        sid = 2
        # reusable page chrome: top accent bar and footer
        w = self.slide_w
        h = self.slide_h
        is_title = slide_plan.get("layout") == "title"
        is_closing = slide_plan.get("layout") == "closing"
        # Adapt a starting-deck content slide when it is text-only; visual/table pages
        # use the layout so new media does not collide with sample artwork.
        if (index > 1 and self._content_skeletons and not is_title
                and not slide_plan.get("visual") and not slide_plan.get("table")):
            return self._add_skeleton_slide(slide_plan, index, total, footer)
        if not is_title and not self.used_template:
            shapes.append(_shape_textbox(sid, "Accent bar", emu(0.65), emu(0.22), emu(1.05), emu(0.07),
                                         [], fill=self.colors["accent"]))
            sid += 1
        # Title placeholder or explicit textbox
        title_text = clean_text(slide_plan.get("title", ""))
        title_len = len(title_text)
        if is_title:
            title_size = 3200 if title_len <= 42 else 2800 if title_len <= 72 else 2400 if title_len <= 110 else 2000 if title_len <= 160 else 1700
        else:
            title_size = 3000 if title_len <= 36 else 2400 if title_len <= 72 else 2000 if title_len <= 110 else 1800
        title_paras = [_paragraph(title_text, title_size, True, self.colors["dark"] if not is_title else self.colors["accent"], font=self.font_latin)]
        ph_title = layout.get("title") if layout else None
        if ph_title and not (self._cover_template_slide and index == 1 and slide_plan.get("layout") == "title"):
            shapes.append(_shape_placeholder(sid, "Title", ph_title.get("type", "title"), ph_title.get("idx"), title_paras))
        else:
            shapes.append(_shape_textbox(sid, "Title", emu(0.65), emu(0.40), emu(12.0), emu(0.9), title_paras))
        sid += 1
        # Subtitle
        subtitle = clean_text(slide_plan.get("subtitle", ""))
        if subtitle:
            sub_paras = [_paragraph(subtitle, 1800, False, self.colors["muted"], font=self.font_latin)]
            ph_sub = layout.get("subtitle") if layout else None
            if ph_sub and is_title:
                shapes.append(_shape_placeholder(sid, "Subtitle", ph_sub.get("type", "subTitle"), ph_sub.get("idx"), sub_paras))
            else:
                shapes.append(_shape_textbox(sid, "Subtitle", emu(0.7), emu(1.35), emu(11.9), emu(0.6), sub_paras))
            sid += 1
        bullets = [clean_text(b) for b in (slide_plan.get("bullets") or []) if clean_text(b)]
        visual = slide_plan.get("visual") or {}
        table = slide_plan.get("table")
        # Layout geometry (inches)
        body_x, body_y, body_w, body_h = 0.7, 1.4, 11.95, 5.35
        if is_title:
            body_x, body_y, body_w, body_h = 0.8, 4.95, 11.7, 1.2
        if visual and visual.get("path"):
            # picture on right, bullets on left
            body_x, body_y, body_w, body_h = 0.65, 1.45, 6.1, 5.25
            pic_x, pic_y, pic_w, pic_h = 6.95, 1.45, 5.7, 4.55
            try:
                rid, img_part = self._add_media(Path(visual["path"]))
                fx, fy, fcx, fcy = _fit_box(Path(visual["path"]), emu(pic_x), emu(pic_y), emu(pic_w), emu(pic_h - 0.55))
                shapes.append(_shape_picture(sid, "Figure", rid, fx, fy, fcx, fcy))
                sid += 1
                cap = truncate(visual.get("caption", ""), 150)
                if cap:
                    cap_text = f'{visual.get("label", "Figure")}: {cap}'
                    if visual.get("schematic"):
                        cap_text += "（示意图，非测量数据）" if self.language == "zh" else " (schematic, not measured data)"
                    shapes.append(_shape_textbox(sid, "Figure caption", emu(pic_x), emu(pic_y + pic_h - 0.05), emu(pic_w), emu(0.55),
                                                 [_paragraph(cap_text, 1050, False, self.colors["muted"], font=self.font_latin)]))
                sid += 1
            except Exception:
                visual = {}
        if bullets:
            if is_title:
                # authors / meta line under subtitle, not bulleted
                paras = [_paragraph(b, 1500, False, self.colors["muted"], align="l", font=self.font_latin) for b in bullets[:3]]
                shapes.append(_shape_textbox(sid, "Author line", emu(body_x), emu(4.75), emu(body_w), emu(body_h), paras))
            else:
                n = len(bullets)
                fsize = 1800 if n <= 3 else 1600 if n <= 4 else 1450
                paras = []
                for i, b in enumerate(bullets[:6]):
                    txt = b
                    # split overly long bullets into a second paragraph without bullet?
                    paras.append(_paragraph(txt, fsize, False, self.colors["text"], bullet=True, space_after=650, font=self.font_latin))
                ph_body = layout.get("body") if layout else None
                if ph_body and not visual and not is_title:
                    # Inherit the template layout's placeholder geometry instead of
                    # forcing our default body box onto a custom master/layout.
                    shapes.append(_shape_placeholder(sid, "Body", ph_body.get("type", "body"), ph_body.get("idx"), paras))
                else:
                    shapes.append(_shape_textbox(sid, "Body", emu(body_x), emu(body_y), emu(body_w), emu(body_h), paras))
            sid += 1
        if table:
            rows = table.get("rows") or table.get("data") if isinstance(table, dict) else table
            if isinstance(rows, list) and rows:
                rows = [[clean_text(c) for c in (r if isinstance(r, list) else [r])] for r in rows[:10]]
                shapes.append(_shape_table(sid, "Table", emu(0.7), emu(1.45), emu(11.9), emu(5.2), rows,
                                           header=table.get("header", True) if isinstance(table, dict) else True))
                sid += 1
        # Footer and page number
        if not is_title:
            foot = truncate(footer or "", 90)
            if foot:
                shapes.append(_shape_textbox(sid, "Footer", emu(0.65), emu(7.12), emu(10.6), emu(0.26),
                                             [_paragraph(foot, 850, False, self.colors["muted"], font=self.font_latin)]))
                sid += 1
            shapes.append(_shape_textbox(sid, "Slide number", emu(11.55), emu(7.12), emu(1.1), emu(0.26),
                                         [_paragraph(f"{index} / {total}", 850, False, self.colors["muted"], align="r", font=self.font_latin)]))
            sid += 1
        # slide XML
        if index == 1 and self._cover_template_slide:
            slide_xml = self._cover_from_template(slide_plan, title_text, subtitle, bullets)
            slide_path = self._cover_template_slide
            # ensure cover has layout rel: template slide rels already point to a layout; keep
            rels_path = pposix(Path(slide_path).parent / "_rels" / (Path(slide_path).name + ".rels"))
            if rels_path not in self.parts:
                self.parts[rels_path] = self._rels_xml([]).encode("utf-8")
            # add picture/footer? skip to avoid corrupting template cover
            self.parts[slide_path] = slide_xml.encode("utf-8")
            self.slide_parts.append(slide_path)
            self._add_notes(slide_plan, slide_path)
            return slide_path
        slide_xml = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld xmlns:a="{NS_A}" xmlns:r="{NS_R}" xmlns:p="{NS_P}">'
                     f'<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
                     f'<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
                     + "".join(shapes) + '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>')
        slide_path = f"ppt/slides/slide{num}.xml"
        self.parts[slide_path] = slide_xml.encode("utf-8")
        rels = []
        if layout_path:
            rels.append(("rId1", "slideLayout", Path(layout_path).name, f"../slideLayouts/{Path(layout_path).name}"))
        # image relationship(s)
        for i, (rid, part) in enumerate(self.media):
            pass
        # add media rels for this slide (track last image rid via _add_media return)
        # _add_media registers in self._slide_media_rels list
        for j, (rid, target) in enumerate(getattr(self, "_slide_media_rels", []), start=2):
            rels.append((f"rId{j}", "image", Path(target).name, target))
        self._slide_media_rels = []
        # notes relationship added later with next rid
        rels_path = f"ppt/slides/_rels/slide{num}.xml.rels"
        self.parts[rels_path] = self._rels_xml(rels).encode("utf-8")
        self.slide_parts.append(slide_path)
        self._add_notes(slide_plan, slide_path)
        return slide_path

    def _cover_from_template(self, slide_plan: Dict[str, Any], title: str, subtitle: str, bullets: List[str]) -> str:
        path = self._cover_template_slide
        assert path
        try:
            root = ET.fromstring(self.parts[path])
            texts = root.findall(".//a:t", NS)
            if not texts:
                # Graphic-only cover: keep its artwork and add explicit text boxes on top.
                paras_title = [_paragraph(title, 3200 if len(title) <= 42 else 2400 if len(title) <= 80 else 1900,
                                          True, self.colors["accent"], font=self.font_latin)]
                paras_sub = [_paragraph(subtitle, 1800, False, self.colors["muted"], font=self.font_latin)] if subtitle else []
                paras_auth = [_paragraph(b, 1500, False, self.colors["muted"], font=self.font_latin) for b in bullets[:2]]
                extra = _shape_placeholder(900, "Cover title", "title", None, paras_title,
                                           emu(0.8), emu(1.55), emu(11.7), emu(1.6))
                if paras_sub:
                    extra += _shape_textbox(901, "Cover subtitle", emu(0.8), emu(3.3), emu(11.7), emu(0.7), paras_sub)
                if paras_auth:
                    extra += _shape_textbox(902, "Cover authors", emu(0.8), emu(4.2), emu(11.7), emu(0.8), paras_auth)
                raw = self.parts[path].decode("utf-8")
                if "</p:spTree>" in raw:
                    raw = raw.replace("</p:spTree>", extra + "</p:spTree>", 1)
                    return raw
                # last resort: append to the parsed tree
                sp_tree = root.find(".//p:spTree", NS)
                if sp_tree is not None:
                    for frag in (extra,):
                        sp_tree.append(ET.fromstring(f'<root xmlns:p="{NS_P}" xmlns:a="{NS_A}" xmlns:r="{NS_R}">{frag}</root>')[0])
                return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + ET.tostring(root, encoding="unicode")
            replacements = [title, subtitle] + bullets
            ri = 0
            for t in texts:
                if ri >= len(replacements):
                    break
                replacement = replacements[ri]
                t.text = replacement
                ri += 1
            # remove old notes rel / ensure slide layout retained
            xml = ET.tostring(root, encoding="unicode")
            # ElementTree uses ns0; rewrite common namespaces to a/p/r for reliability
            xml = xml.replace("ns0:", "p:").replace("ns1:", "r:").replace("ns2:", "a:")
            # If the template cover has fewer text nodes than our cover fields, add the
            # missing subtitle/author line rather than silently dropping them.
            extra = ""
            if subtitle and subtitle not in xml:
                extra += _shape_textbox(903, "Cover subtitle", emu(0.8), emu(3.3), emu(11.7), emu(0.7),
                                        [_paragraph(subtitle, 1800, False, self.colors["muted"], font=self.font_latin)])
            if bullets and bullets[0] not in xml:
                extra += _shape_textbox(904, "Cover authors", emu(0.8), emu(4.2), emu(11.7), emu(0.8),
                                        [_paragraph(b, 1500, False, self.colors["muted"], font=self.font_latin) for b in bullets[:2]])
            if extra and "</p:spTree>" in xml:
                xml = xml.replace("</p:spTree>", extra + "</p:spTree>", 1)
            return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + xml
        except Exception:
            # fall back to a simple title slide XML
            body = _paragraph(title, 3200, True, self.colors["accent"]) + _paragraph(subtitle, 1800, False, self.colors["muted"])
            return (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld xmlns:a="{NS_A}" xmlns:r="{NS_R}" xmlns:p="{NS_P}"><p:cSld><p:spTree>'
                    '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>'
                    + _shape_textbox(2, "Title", emu(0.8), emu(1.6), emu(11.7), emu(2.8), [body]) + '</p:spTree></p:cSld></p:sld>')

    def _add_media(self, path: Path) -> Tuple[str, str]:
        if not hasattr(self, "_slide_media_rels") or self._slide_media_rels is None:
            self._slide_media_rels = []
        ext = path.suffix.lower() or ".png"
        if ext == ".jpeg":
            ext = ".jpg"
        if ext not in (".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff", ".emf", ".wmf"):
            ext = ".png"
        self._media_counter += 1
        target = f"ppt/media/image{self._media_counter}{ext}"
        self.parts[target] = path.read_bytes()
        rid = f"rId{len(self._slide_media_rels) + 2}"
        self._slide_media_rels.append((rid, f"../media/{Path(target).name}"))
        return rid, target

    def _add_notes(self, slide_plan: Dict[str, Any], slide_path: str) -> None:
        notes = clean_text(slide_plan.get("notes") or slide_plan.get("speaker_notes") or "")
        if not notes:
            notes = "" if self.language != "zh" else "本页无额外讲稿备注。"
        nnum = len(self.notes_parts) + 1
        notes_path = f"ppt/notesSlides/notesSlide{nnum}.xml"
        # notes body placeholder idx=1; minimal valid notes slide
        body = _shape_placeholder(2, "Notes Placeholder", "body", "1", [_paragraph(notes, 1200, False, "1F2937")])
        xml = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:notes xmlns:a="{NS_A}" xmlns:r="{NS_R}" xmlns:p="{NS_P}">'
               f'<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
               f'<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
               + body + '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>')
        self.parts[notes_path] = xml.encode("utf-8")
        # notes rels: notesMaster + slide
        nm = getattr(self, "notes_master_path", "ppt/notesMasters/notesMaster1.xml")
        rels = [("rId1", "notesMaster", Path(nm).name, f"../notesMasters/{Path(nm).name}"),
                ("rId2", "slide", Path(slide_path).name, f"../slides/{Path(slide_path).name}")]
        self.parts[f"ppt/notesSlides/_rels/notesSlide{nnum}.xml.rels"] = self._rels_xml(rels).encode("utf-8")
        # slide -> notes rel
        srels_path = pposix(Path(slide_path).parent / "_rels" / (Path(slide_path).name + ".rels"))
        srels = ET.fromstring(self.parts.get(srels_path, self._rels_xml([]).encode("utf-8")))
        for r in list(srels):
            if (r.get("Type") or "").endswith("/notesSlide"):
                srels.remove(r)
        existing_ids = {r.get("Id") for r in srels}
        nrid_num = 2
        while f"rId{nrid_num}" in existing_ids:
            nrid_num += 1
        nrel = ET.SubElement(srels, f"{{{NS_REL}}}Relationship")
        nrel.set("Id", f"rId{nrid_num}")
        nrel.set("Type", f"{NS_R}/notesSlide")
        nrel.set("Target", f"../notesSlides/notesSlide{nnum}.xml")
        self.parts[srels_path] = ET.tostring(srels, encoding="utf-8", xml_declaration=True)
        self.notes_parts.append(notes_path)

    def _ensure_notes_master(self) -> None:
        if getattr(self, "_has_notes_master", False) and getattr(self, "notes_master_path", None) in self.parts:
            return
        self.notes_master_path = "ppt/notesMasters/notesMaster1.xml"
        self.parts[self.notes_master_path] = self._notes_master_xml().encode("utf-8")
        self.parts["ppt/notesMasters/_rels/notesMaster1.xml.rels"] = self._rels_xml([
            ("rId1", "theme", "theme1.xml", "../theme/theme1.xml")
        ]).encode("utf-8")
        # add to presentation rels
        ids = {r.get("Id") for r in self.pres_rels_root}
        n = 1
        while f"rId{n}" in ids:
            n += 1
        r = ET.SubElement(self.pres_rels_root, f"{{{NS_REL}}}Relationship")
        r.set("Id", f"rId{n}")
        r.set("Type", f"{NS_R}/notesMaster")
        r.set("Target", "notesMasters/notesMaster1.xml")
        self._has_notes_master = True

    def _register_slide(self, slide_path: str) -> None:
        # add relationship in presentation rels and sldId
        ids = {r.get("Id") for r in self.pres_rels_root}
        n = 10
        while f"rId{n}" in ids:
            n += 1
        rid = f"rId{n}"
        rel = ET.SubElement(self.pres_rels_root, f"{{{NS_REL}}}Relationship")
        rel.set("Id", rid)
        rel.set("Type", f"{NS_R}/slide")
        rel.set("Target", f"slides/{Path(slide_path).name}")
        sld_id_lst = self.pres_root.find(_p("sldIdLst"))
        if sld_id_lst is None:
            sld_id_lst = ET.SubElement(self.pres_root, _p("sldIdLst"))
        max_id = 256
        for x in sld_id_lst:
            try:
                max_id = max(max_id, int(x.get("id", "0")))
            except Exception:
                pass
        sid = ET.SubElement(sld_id_lst, _p("sldId"))
        sid.set("id", str(max_id + 1))
        sid.set(f"{{{NS_R}}}id", rid)

    def _add_content_type(self, part: str, content_type: str) -> None:
        # part without leading slash
        hit = None
        for ov in self.ct_root.findall(f"{{{NS_CT}}}Override"):
            if ov.get("PartName") == "/" + part:
                hit = ov
                break
        if hit is None:
            ov = ET.SubElement(self.ct_root, f"{{{NS_CT}}}Override")
            ov.set("PartName", "/" + part)
            ov.set("ContentType", content_type)
        else:
            hit.set("ContentType", content_type)

    def _ensure_default_content_types(self) -> None:
        defaults = {d.get("Extension") for d in self.ct_root.findall(f"{{{NS_CT}}}Default")}
        for ext, ct in [("rels", "application/vnd.openxmlformats-package.relationships+xml"),
                        ("xml", "application/xml"), ("png", "image/png"), ("jpg", "image/jpeg"),
                        ("jpeg", "image/jpeg"), ("gif", "image/gif"), ("bmp", "image/bmp")]:
            if ext not in defaults:
                d = ET.SubElement(self.ct_root, f"{{{NS_CT}}}Default")
                d.set("Extension", ext)
                d.set("ContentType", ct)

    def save(self, path: Path) -> Path:
        path = Path(path)
        ensure_dir(path.parent)
        self._ensure_notes_master()
        # register slides created but not yet in presentation
        existing_targets = {r.get("Target") for r in self.pres_rels_root}
        for sp in self.slide_parts:
            tgt = f"slides/{Path(sp).name}"
            if tgt not in existing_targets:
                self._register_slide(sp)
        # ensure notes master + all required parts referenced by content types
        self._ensure_default_content_types()
        ct_map = {
            "ppt/presentation.xml": "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
            "ppt/slideMasters/slideMaster1.xml": "application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml",
            "ppt/slideLayouts/slideLayout1.xml": "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml",
            "ppt/slideLayouts/slideLayout2.xml": "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml",
            "ppt/notesMasters/notesMaster1.xml": "application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml",
            "ppt/theme/theme1.xml": "application/vnd.openxmlformats-officedocument.theme+xml",
            "ppt/presProps.xml": "application/vnd.openxmlformats-officedocument.presentationml.presProps+xml",
            "ppt/viewProps.xml": "application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml",
            "ppt/tableStyles.xml": "application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml",
            "docProps/core.xml": "application/vnd.openxmlformats-package.core-properties+xml",
            "docProps/app.xml": "application/vnd.openxmlformats-officedocument.extended-properties+xml",
        }
        for part, ct in ct_map.items():
            if part in self.parts:
                self._add_content_type(part, ct)
        for sp in self.slide_parts:
            self._add_content_type(sp, "application/vnd.openxmlformats-officedocument.presentationml.slide+xml")
        for np in self.notes_parts:
            self._add_content_type(np, "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml")
        # any template layout/master parts keep their existing overrides; ensure missing overrides for parts that exist
        for part in self.parts:
            if part.startswith("ppt/slideLayouts/") and part.endswith(".xml") and "/_rels/" not in part:
                self._add_content_type(part, "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml")
            elif part.startswith("ppt/slideMasters/") and part.endswith(".xml") and "/_rels/" not in part:
                self._add_content_type(part, "application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml")
            elif part.startswith("ppt/notesMasters/") and part.endswith(".xml") and "/_rels/" not in part:
                self._add_content_type(part, "application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml")
            elif part.startswith("ppt/theme/") and part.endswith(".xml"):
                self._add_content_type(part, "application/vnd.openxmlformats-officedocument.theme+xml")
        # write content types and presentation / rels
        # remove overrides for parts that do not exist (stale template references)
        for ov in list(self.ct_root.findall(f"{{{NS_CT}}}Override")):
            pn = (ov.get("PartName") or "").lstrip("/")
            if pn and pn not in self.parts:
                self.ct_root.remove(ov)
        self.parts["[Content_Types].xml"] = ET.tostring(self.ct_root, encoding="utf-8", xml_declaration=True)
        self.parts["ppt/presentation.xml"] = ET.tostring(self.pres_root, encoding="utf-8", xml_declaration=True)
        self.parts["ppt/_rels/presentation.xml.rels"] = ET.tostring(self.pres_rels_root, encoding="utf-8", xml_declaration=True)
        # root rels
        if "_rels/.rels" not in self.parts:
            self.parts["_rels/.rels"] = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="{NS_REL}">'
                                         f'<Relationship Id="rId1" Type="{NS_R}/officeDocument" Target="ppt/presentation.xml"/>'
                                         f'<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
                                         f'<Relationship Id="rId3" Type="{NS_R}/extended-properties" Target="docProps/app.xml"/></Relationships>').encode("utf-8")
        # write zip
        tmp = path.with_suffix(path.suffix + ".tmp")
        normalized_parts: Dict[str, bytes] = {}
        for k, v in self.parts.items():
            normalized_parts[pposix(k)] = v
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zf:
            # content types first
            zf.writestr("[Content_Types].xml", normalized_parts["[Content_Types].xml"])
            for name, data in sorted(normalized_parts.items()):
                if name == "[Content_Types].xml":
                    continue
                zf.writestr(name, data)
        tmp.replace(path)
        return path


def build_deck(plan: Dict[str, Any], out_path: Path, template_path: Optional[Path] = None,
               footer: str = "", theme_colors: Optional[Dict[str, str]] = None,
               meta_out: Optional[Dict[str, Any]] = None) -> Path:
    lang = plan.get("language", "en")
    builder = DeckBuilder(template_path=template_path, language=lang, theme_colors=theme_colors)
    slides = plan.get("slides", [])
    total = len(slides)
    for i, slide in enumerate(slides, 1):
        builder.add_slide(slide, i, total, footer=footer)
    saved = builder.save(out_path)
    if meta_out is not None:
        meta_out["template_used"] = bool(builder.used_template)
        meta_out["template_error"] = builder.template_error
        meta_out["template_fallback"] = bool(template_path and not builder.used_template)
        meta_out["font_latin"] = builder.font_latin
        meta_out["font_east_asian"] = "Microsoft YaHei"
        meta_out["font_source"] = "template theme" if builder.used_template else "default academic theme"
        meta_out["starting_deck_slides"] = builder._skeleton_used
        meta_out["starting_deck_adapted"] = bool(builder._skeleton_used)
        meta_out["starting_deck_variants"] = len(builder._content_skeletons)
        meta_out["template_input_slides"] = len(builder.template_slides)
    return saved
