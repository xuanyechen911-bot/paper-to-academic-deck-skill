"""Narrative extraction and slide-plan generation grounded in paper evidence."""
from __future__ import annotations

import math
import re
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from ppt_common import _as_int, clean_text, first_value, split_sentences, truncate, write_json

ROLE_RULES = [
    ("abstract", r"abstract|摘要"),
    ("intro", r"introduction|background|引言|背景|绪论"),
    ("related", r"related work|literature|相关工作|文献综述"),
    ("methods", r"method|materials and methods|methodology|experimental|approach|方法|材料与方法|实验"),
    ("results", r"result|evaluation|experiment|ablation|结果|实验分析"),
    ("discussion", r"discussion|讨论"),
    ("limitations", r"limitation|future work|局限|不足|展望"),
    ("conclusion", r"conclusion|concluding|summary|结论|总结"),
    ("references", r"references|bibliography|acknowledg|参考文献|致谢"),
]

CONTRIB_WORDS = re.compile(
    r"\b(we|this (?:paper|work|study|article))\b.{0,60}\b(propose|present|introduce|develop|show|demonstrate|find|report|achieve|outperform|improve|reduce|increase|novel|first)\b|"
    r"首次|提出|表明|证明|发现|优于|提升|降低|实现|显著", re.I)
NUMBER_WORDS = re.compile(r"\d+(?:\.\d+)?\s*(?:%|percent|倍|×|x\b|ms\b|s\b|nm\b|μm\b|°C\b|K\b|eV\b|MeV\b|GeV\b|Hz\b|MHz\b|GHz\b|km\b|m\b|cm\b|mm\b|kg\b|g\b|mL\b|µL\b|nM\b|μM\b|mM\b|p\s*[<=>]\s*0?\.\d+|R\^?2|AUC|F1)", re.I)
ANY_NUMBER = re.compile(r"\d+(?:\.\d+)?")
LIMIT_WORDS = re.compile(r"limitation|caveat|future work|does not|cannot|only tested|not (?:yet )?tested|small sample|limited to|局限|不足|尚未|仅|不能|无法|未来工作", re.I)
METHOD_WORDS = re.compile(r"\b(algorithm|model|network|framework|pipeline|simulation|experiment|dataset|training|optimization|method)\b|算法|模型|框架|流程|仿真|实验|数据集|训练|优化|方法", re.I)


def section_role(heading: str) -> str:
    h = clean_text(heading).lower()
    for role, pat in ROLE_RULES:
        if re.search(pat, h, re.I):
            return role
    return "other"


def detect_lang(text: str, hint: Optional[str] = None) -> str:
    if hint in ("zh", "en"):
        return hint
    sample = (text or "")[:8000]
    cjk = len(re.findall(r"[\u4e00-\u9fff]", sample))
    latin = len(re.findall(r"[A-Za-z]", sample))
    if cjk > 30 and cjk * 4 > latin:
        return "zh"
    return "en"


def _sentence_items(paper: Dict[str, Any]) -> List[Dict[str, Any]]:
    items: List[Dict[str, Any]] = []
    order = 0
    sections = paper.get("sections", [])
    has_body_sections = any(section_role(sec.get("heading", "")) not in ("other", "references") for sec in sections)
    for sec in sections:
        heading = sec.get("heading", "")
        role = section_role(heading)
        if role == "references":
            continue
        if has_body_sections and clean_text(heading).lower() in ("front matter", "frontmatter", "title", "cover"):
            # Title/authors/venue are not evidence sentences for the research-question slide.
            continue
        page = sec.get("page_start", 1)
        paragraphs = [p.strip() for p in re.split(r"\n\s*\n|\n", sec.get("text", "")) if p.strip()]
        for para in paragraphs:
            # skip heading echo and caption-only lines
            if len(para) < 20 or re.match(r"^(Fig(?:ure)?\.?|Table|图\s*\d|表\s*\d)\b", para, re.I):
                continue
            for sent in split_sentences(para, "zh" if re.search(r"[\u4e00-\u9fff]", para) else "en"):
                s = clean_text(sent)
                min_len = 10 if re.search(r"[\u4e00-\u9fff]", s) else 20
                if len(s) < min_len or len(s) > 600:
                    continue
                score = 0.0
                if CONTRIB_WORDS.search(s):
                    score += 3.0
                if NUMBER_WORDS.search(s) or ANY_NUMBER.search(s):
                    score += 2.5
                if METHOD_WORDS.search(s):
                    score += 1.0
                if role == "abstract":
                    score += 1.5
                elif role == "results":
                    score += 2.0
                elif role == "methods":
                    score += 1.0
                elif role == "discussion":
                    score += 1.0
                elif role == "conclusion":
                    score += 2.0
                elif role == "intro":
                    score += 0.5
                if LIMIT_WORDS.search(s):
                    score += 2.0
                if re.match(r"^\s*(?:\[\d+\]|\(\d+\)|[0-9]+\.)\s", s):
                    score -= 2.0
                score += min(len(s), 180) / 500.0
                order += 1
                items.append({"sentence": s, "section": heading, "role": role, "page": page,
                              "order": order, "score": round(score, 3), "has_number": bool(NUMBER_WORDS.search(s) or ANY_NUMBER.search(s)),
                              "is_limitation": bool(LIMIT_WORDS.search(s)),
                              "is_contribution": bool(CONTRIB_WORDS.search(s))})
    return items


def _caption_items(paper: Dict[str, Any]) -> List[Dict[str, Any]]:
    items = []
    for c in paper.get("captions", []):
        if not c.get("caption"):
            continue
        items.append({"kind": c.get("kind", "figure"), "label": c.get("label", ""),
                      "caption": clean_text(c.get("caption", "")), "page": c.get("page", 1),
                      "schematic": bool(c.get("schematic"))})
    return items


def _best(items: List[Dict[str, Any]], n: int, predicate=None) -> List[Dict[str, Any]]:
    subset = [x for x in items if predicate(x)] if predicate else list(items)
    chosen = sorted(subset, key=lambda x: (-x.get("score", 0), x.get("page", 0)))[:n]
    return sorted(chosen, key=lambda x: x.get("order", 0))


def _best_roles(items: List[Dict[str, Any]], n: int, roles: List[str]) -> List[Dict[str, Any]]:
    for role in roles:
        cands = sorted([i for i in items if i.get("role") == role], key=lambda y: (-y.get("score", 0), y.get("page", 0)))
        if cands:
            return sorted(cands[:n], key=lambda y: y.get("order", 0))
    return []


def _evidence_from_item(item: Dict[str, Any], locator_prefix: str = "") -> Dict[str, Any]:
    page = item.get("page", 1)
    label = item.get("label") or item.get("section") or ""
    locator = f"p. {page}" + (f", {label}" if label else "")
    if locator_prefix:
        locator = locator_prefix + " · " + locator
    return {"kind": item.get("kind", "sentence"), "locator": locator, "page": page,
            "section": item.get("section", ""), "label": label,
            "quote": item.get("caption") if item.get("kind") in ("figure", "table") else item.get("sentence", ""),
            "confidence": 0.85 if item.get("kind") in ("figure", "table") else 0.8}


def _pick_title(items: List[Dict[str, Any]], role: str, fallback: str, lang: str) -> str:
    cands = [x for x in items if x.get("role") == role] if role else items
    if not cands:
        cands = items
    if not cands:
        return fallback
    s = sorted(cands, key=lambda x: -x["score"])[0]["sentence"]
    s = re.sub(r"^(?:We|Here|In this (?:paper|work|study)|This (?:paper|work|study))\s+", "", s, flags=re.I)
    # Prefer a compact clause that still appears verbatim-ish in the source.
    for sep in ("; ", " while ", ", compared with", ", indicating", ", which ", ", and ", ", a "):
        if sep in s and len(s.split(sep, 1)[0]) >= 22:
            s = s.split(sep, 1)[0]
            break
    if lang == "zh":
        for sep in ("；", "，表明", "，而", "，这"):
            if sep in s and len(s.split(sep, 1)[0]) >= 12:
                s = s.split(sep, 1)[0]
                break
    return truncate(s, 88 if lang == "en" else 52)


def _extract_limitations(items: List[Dict[str, Any]], paper: Dict[str, Any], lang: str) -> List[str]:
    hits = [x for x in items if x.get("is_limitation")]
    # also look at discussion/conclusion sections explicitly for sentences containing uncertainty verbs
    extra = []
    for sec in paper.get("sections", []):
        if section_role(sec.get("heading", "")) in ("discussion", "limitations", "conclusion"):
            for sent in split_sentences(sec.get("text", "")):
                if re.search(r"\b(however|although|may|could|might|not|only|further|remains?|limitation|uncertain|bias)\b|但|然而|仅|可能|尚未|不能|局限", sent, re.I) and len(sent) > 25:
                    extra.append({"sentence": clean_text(sent), "page": sec.get("page_start", 1), "score": 1.0})
    all_hits = hits + extra
    out: List[str] = []
    seen: List[str] = []
    for h in sorted(all_hits, key=lambda x: -x.get("score", 0)):
        s = clean_text(h["sentence"])
        key = re.sub(r"\s+", "", s).lower()
        if len(key) < 12:
            continue
        # Avoid near-duplicates/containment, which often appear when a section is
        # extracted both as sentence items and as discussion/conclusion text.
        if any(key == old or (len(key) > 30 and key in old) or (len(old) > 30 and old in key) for old in seen):
            continue
        seen.append(key)
        out.append(s)
        if len(out) >= 3:
            break
    return out


def _find_figure_for_text(text: str, captions: List[Dict[str, Any]]) -> Optional[Dict[str, Any]]:
    # match figure/table number explicitly cited in the sentence
    m = re.search(r"\b(?:Fig(?:ure)?\.?|Table)\s*(\d+)|(?:图|表)\s*(\d+)", text, re.I)
    if m:
        num = m.group(1) or m.group(2)
        kind = "table" if re.search(r"table|表", m.group(0), re.I) else "figure"
        for c in captions:
            if c.get("kind") == kind and re.search(rf"\b{num}\b", c.get("label", "")):
                return c
    return None


def _match_evidence(text: str, items: List[Dict[str, Any]], captions: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """Find the closest extracted sentences/captions for a user-supplied outline slide."""
    probe = clean_text(text)
    if not probe:
        return []
    p_tokens = {w.lower() for w in re.findall(r"[A-Za-z]{3,}|\d+(?:\.\d+)?", probe)}
    p_cjk = set(re.findall(r"[\u4e00-\u9fff]{2}", probe))
    scored = []
    for it in items:
        s = it.get("sentence", "")
        toks = {w.lower() for w in re.findall(r"[A-Za-z]{3,}|\d+(?:\.\d+)?", s)}
        cjk = set(re.findall(r"[\u4e00-\u9fff]{2}", s))
        score = len(p_tokens & toks) + len(p_cjk & cjk) * 1.5
        if score > 0:
            scored.append((score, it))
    cap_scored = []
    for c in captions:
        s = c.get("caption", "")
        toks = {w.lower() for w in re.findall(r"[A-Za-z]{3,}|\d+(?:\.\d+)?", s)}
        cjk = set(re.findall(r"[\u4e00-\u9fff]{2}", s))
        score = len(p_tokens & toks) + len(p_cjk & cjk) * 1.5
        if score > 0:
            cap_scored.append((score, c))
    out: List[Dict[str, Any]] = []
    for score, it in sorted(scored, key=lambda x: -x[0])[:2]:
        out.append(_evidence_from_item(it))
    for score, c in sorted(cap_scored, key=lambda x: -x[0])[:1]:
        out.append({"kind": c.get("kind", "figure"), "locator": f"p. {c.get('page', '?')}, {c.get('label', '')}".strip(", "),
                    "page": c.get("page", 1), "label": c.get("label", ""), "quote": c.get("caption", ""), "confidence": 0.8})
    return out


def _condense(text: str, limit: int, lang: str = "en") -> str:
    """Prefer a complete clause over a mid-word ellipsis when a sentence is too long."""
    s = clean_text(text)
    if len(s) <= limit:
        return s
    separators = ["; ", "；", ", while ", ", compared with", ", indicating", ", which ", ", and ", ", but ", "，表明", "，而", "，这"]
    candidates = []
    for sep in separators:
        if sep in s:
            first = s.split(sep, 1)[0].strip()
            if 18 <= len(first) <= limit:
                candidates.append(first)
    if candidates:
        # keep the longest complete clause; it usually preserves the main number/claim
        return max(candidates, key=len)
    return truncate(s, limit)


def _notes_for_slide(slide: Dict[str, Any], lang: str, next_title: str = "") -> str:
    title = slide.get("title", "")
    layout = slide.get("layout", "content")
    ev = slide.get("evidence", [])
    quote = ev[0].get("quote", "") if ev else ""
    loc = ev[0].get("locator", "") if ev else ""
    if lang == "zh":
        if layout == "title":
            parts = [f"开场先点题：「{title}」。用一句话说明这篇论文要回答的问题和汇报主线，不要逐字读作者单位。"]
        elif layout == "closing":
            parts = ["留出提问时间；先请对方指出最关心的页面或证据，再回到对应页的定位，不要泛泛重复结论。"]
        elif slide.get("visual"):
            parts = [f"先读图注和坐标/图例，再说明这张图支持的主张：「{title}」。"]
            if slide["visual"].get("schematic"):
                parts.append("注意：这是示意图/流程图，不是实验测量数据，不能把图上的结构当作结果数值。")
        elif slide.get("limitations"):
            parts = ["这一页主动交代研究边界，避免把作者未声明的外推说成结论。"]
        elif "方法" in title:
            parts = ["按“输入→处理→训练/评估”的顺序讲方法，强调它如何回答上一页的问题，不要逐条念页面文字。"]
        elif "结论" in title or "takeaway" in title.lower():
            parts = ["收束到两三条可带走的结论，并区分论文原文结论与自己的解释。"]
        else:
            parts = [f"这页回答的问题是：「{title}」。先给判断，再用原文证据支撑，不要逐条朗读正文。"]
        if quote:
            parts.append(f"被追问时回到 {loc}，原句是“{truncate(quote, 110)}”。")
        if slide.get("limitations") and layout != "title":
            parts.append("边界：" + "；".join(truncate(x, 70) for x in slide["limitations"][:2]))
        if next_title:
            parts.append(f"过渡到下一页「{next_title}」。")
        return "".join(parts)
    if layout == "title":
        parts = [f"Open by naming the paper and the single question it answers: {title}. Do not read the author affiliation."]
    elif layout == "closing":
        parts = ["Open the floor for questions. Ask which slide or claim the audience wants to inspect, then return to that slide's locator instead of repeating the conclusions."]
    elif slide.get("visual"):
        parts = [f"Read the caption and axes/legend first, then state the claim this exhibit supports: {title}."]
        if slide["visual"].get("schematic"):
            parts.append("Caution: this is a schematic/workflow, not measured experimental data; do not present its shapes as result values.")
    elif slide.get("limitations"):
        parts = ["Use this slide to state the study boundary explicitly; do not convert an unstated extension into a conclusion."]
    elif "method" in title.lower():
        parts = ["Walk through input, processing, and training/evaluation in that order, and connect each step to the question left open on the previous slide; do not read the bullets verbatim."]
    elif "conclusion" in title.lower() or "takeaway" in title.lower():
        parts = ["Close with two or three takeaways and separate the paper's own conclusion from your interpretation."]
    else:
        parts = [f"This slide answers: {title}. Give the judgment first, then support it with the source evidence rather than reading the bullets."]
    if quote:
        parts.append(f"If questioned, point to {loc} and quote: \"{truncate(quote, 120)}\".")
    if slide.get("limitations") and layout != "title":
        parts.append("Boundary: " + "; ".join(truncate(x, 90) for x in slide["limitations"][:2]))
    if next_title:
        parts.append(f"Transition to the next slide: {next_title}.")
    return " ".join(parts)


def _normalize_existing_outline(case: Any, paper: Dict[str, Any], lang: str, max_slides: int) -> Optional[List[Dict[str, Any]]]:
    vals = []
    for key in ("slide_plan", "outline", "slides", "deck_outline", "page_plan"):
        v = first_value(case, [key])
        if isinstance(v, list):
            vals = v
            break
        if isinstance(v, dict) and isinstance(v.get("slides"), list):
            vals = v["slides"]
            break
    if not vals:
        return None
    slides = []
    for i, item in enumerate(vals[:max_slides], 1):
        if isinstance(item, str):
            item = {"title": item}
        if not isinstance(item, dict):
            continue
        title = clean_text(item.get("title") or item.get("claim") or item.get("heading") or f"Slide {i}")
        bullets = item.get("bullets") or item.get("points") or item.get("content") or []
        if isinstance(bullets, str):
            bullets = [b.strip(" -•") for b in bullets.splitlines() if b.strip()]
        slides.append({
            "slide_id": f"S{i:02d}", "layout": item.get("layout", "content"),
            "title": title, "subtitle": clean_text(item.get("subtitle", "")),
            "bullets": [clean_text(b) for b in bullets if clean_text(b)][:6],
            "visual": item.get("visual") or item.get("figure") or item.get("image"),
            "table": item.get("table"),
            "evidence": item.get("evidence") or item.get("sources") or [],
            "notes": clean_text(item.get("notes") or item.get("speaker_notes") or ""),
            "key_message": clean_text(item.get("key_message", title)),
        })
    return slides or None


def _audience_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, dict):
        return "；".join(_audience_text(v) for v in value.values() if _audience_text(v))
    if isinstance(value, (list, tuple)):
        return "；".join(_audience_text(v) for v in value if _audience_text(v))
    return clean_text(value)[:240]


def _trim_slides(slides: List[Dict[str, Any]], limit: int, lang: str, existing: bool) -> List[Dict[str, Any]]:
    """Keep the main line when a hard page limit is smaller than the generated deck."""
    if len(slides) <= limit or limit <= 0:
        return slides
    if existing:
        return slides[:limit]
    cover = next((s for s in slides if s.get("layout") == "title"), slides[0])
    closing = next((s for s in reversed(slides) if s.get("layout") == "closing"), None)
    body = [s for s in slides if s is not cover and s is not closing]
    def pick(pat: str, pool=body):
        return next((s for s in pool if re.search(pat, s.get("title", ""), re.I)), None)
    q = pick(r"research question|研究问题|motivation|问题与动机")
    method = pick(r"\bmethod\b|方法主线")
    lim = pick(r"limitation|局限|边界")
    concl = pick(r"conclusion|结论|takeaway")
    results = [s for s in body if s not in (q, method, lim, concl)]
    chosen: List[Dict[str, Any]] = [cover]
    def add(s):
        if s is not None and s not in chosen and len(chosen) < limit:
            chosen.append(s)
    if limit <= 3:
        add(results[0] if results else None)
        add(concl)
        return chosen
    add(q)
    if limit == 4:
        add(results[0] if results else None)
        add(concl)
    elif limit == 5:
        add(method or (results[0] if results else None))
        add(results[0] if method and results else None)
        add(concl)
    else:
        add(method)
        budget_results = max(1, min(3, limit - 4 - (1 if lim else 0) - (1 if concl else 0)))
        for s in results[:budget_results]:
            add(s)
        add(lim)
        add(concl)
    # Fill any remaining slots with the closest unused body slides in original order.
    for s in body:
        add(s)
    if closing is not None and len(chosen) < limit:
        chosen.append(closing)
    return chosen[:limit]


def _backup_slides(paper: Dict[str, Any], items: List[Dict[str, Any]], captions: List[Dict[str, Any]],
                   slides: List[Dict[str, Any]], lang: str) -> List[Dict[str, Any]]:
    """Content-bearing appendix pages used only to satisfy an exact fixed slide count."""
    out: List[Dict[str, Any]] = []
    used_labels = set()
    used_quotes = set()
    for s in slides:
        for ev in s.get("evidence", []) or []:
            if ev.get("label"):
                used_labels.add(ev.get("label"))
            if ev.get("quote"):
                used_quotes.add(re.sub(r"\s+", "", ev.get("quote", ""))[:80])
        if s.get("visual") and s["visual"].get("label"):
            used_labels.add(s["visual"].get("label"))
    # 1. figures/tables not yet used as an exhibit
    for c in captions:
        if c.get("label") in used_labels or not c.get("caption"):
            continue
        cap = clean_text(c.get("caption", ""))
        actual = next((f for f in paper.get("figures", []) if f.get("label") == c.get("label") and f.get("path")), None)
        visual = None
        if actual and actual.get("path") and Path(actual["path"]).exists():
            visual = {"path": actual["path"], "label": c.get("label"), "caption": cap,
                      "page": c.get("page"), "schematic": c.get("schematic", False),
                      "source": actual.get("source", "")}
        title = f"{'图表' if lang == 'zh' else 'Backup'}: {c.get('label') or c.get('kind')} — {truncate(cap, 52 if lang == 'en' else 30)}"
        out.append({"layout": "figure" if visual else "content", "title": title, "subtitle": "",
                    "bullets": [truncate(cap, 150 if lang == "en" else 85)], "visual": visual, "table": None,
                    "evidence": [{"kind": c.get("kind", "figure"), "locator": f"p. {c.get('page', '?')}, {c.get('label', '')}".strip(", "),
                                  "page": c.get("page", 1), "label": c.get("label", ""), "quote": cap, "confidence": 0.8}],
                    "key_message": title})
        used_labels.add(c.get("label"))
    # 2. method details not already on a slide
    shown = " ".join(" ".join(s.get("bullets", [])) for s in slides).lower()
    for role, title_en, title_zh in (("methods", "Backup: method details", "备查：方法细节"),
                                     ("discussion", "Backup: discussion and interpretation", "备查：讨论与解释"),
                                     ("results", "Backup: additional results", "备查：补充结果")):
        pool = [x for x in items if x.get("role") == role and x.get("sentence", "").lower()[:60] not in shown]
        if role == "results":
            pool = [x for x in pool if x.get("has_number")]
        pool = sorted(pool, key=lambda x: (-x.get("score", 0), x.get("page", 0)))[:4]
        if not pool:
            continue
        bullets = [_condense(x["sentence"], 125 if lang == "en" else 72, lang) for x in pool[:3]]
        out.append({"layout": "content", "title": title_zh if lang == "zh" else title_en, "subtitle": "",
                    "bullets": bullets, "visual": None, "table": None,
                    "evidence": [_evidence_from_item(x) for x in pool[:3]],
                    "key_message": title_zh if lang == "zh" else title_en})
    # 3. any remaining source sentences (avoid padding with unsupported filler)
    shown_lower = " ".join(" ".join(s.get("bullets", [])) for s in slides).lower()
    unused = [x for x in items if x.get("sentence", "").lower()[:60] not in shown_lower
              and not x.get("is_limitation")]
    unused = sorted(unused, key=lambda x: (-x.get("score", 0), x.get("page", 0)))[:3]
    if unused:
        title = "备查：补充原文证据" if lang == "zh" else "Backup: additional source evidence"
        out.append({"layout": "content", "title": title, "subtitle": "",
                    "bullets": [_condense(x["sentence"], 125 if lang == "en" else 72, lang) for x in unused],
                    "visual": None, "table": None,
                    "evidence": [_evidence_from_item(x) for x in unused], "key_message": title})
    # 4. explicit evidence/source map as a final backup
    refs = [c for c in captions if c.get("caption")][:4]
    if refs:
        bullets = [f"{c.get('label', 'Figure/Table')}: {truncate(c.get('caption', ''), 105)}" for c in refs]
        out.append({"layout": "content", "title": "备查：图表与来源索引" if lang == "zh" else "Backup: figure/table evidence index",
                    "subtitle": "", "bullets": bullets, "visual": None, "table": None,
                    "evidence": [{"kind": c.get("kind", "figure"), "locator": f"p. {c.get('page', '?')}, {c.get('label', '')}".strip(", "),
                                  "page": c.get("page", 1), "label": c.get("label", ""), "quote": c.get("caption", ""), "confidence": 0.75}
                                 for c in refs], "key_message": "图表与来源索引"})
    return out


def plan_deck(paper: Dict[str, Any], case: Any, constraints: Dict[str, Any], lang: Optional[str] = None) -> Dict[str, Any]:
    """Create an evidence-grounded slide plan. Never invents numeric results."""
    lang = lang or detect_lang(paper.get("full_text", ""), constraints.get("language"))
    requested = _as_int(constraints.get("slide_count")) if "slide_count" in constraints else None
    exact = bool(constraints.get("exact_slides")) and requested is not None
    if requested is not None:
        max_slides = requested
    elif constraints.get("duration_min"):
        try:
            max_slides = int(round(float(constraints["duration_min"]) * 0.8)) + 2
        except (TypeError, ValueError):
            max_slides = 10
    else:
        max_slides = 10
    max_slides = max(3, min(20, max_slides))
    target_count = max_slides if exact else None
    existing = _normalize_existing_outline(case, paper, lang, max_slides)
    items = _sentence_items(paper)
    captions = _caption_items(paper)
    paper_title = paper.get("title") or ("研究汇报" if lang == "zh" else "Research presentation")
    title = clean_text(constraints.get("title") or "") or paper_title
    authors = paper.get("authors", "")
    venue = paper.get("venue", "")
    year = paper.get("year", "")
    audience = _audience_text(constraints.get("audience"))
    brief = {"audience": audience, "duration_min": constraints.get("duration_min"),
             "target_slides": target_count, "max_slides": max_slides,
             "exact_slides": exact, "language": lang}
    limitations = _extract_limitations(items, paper, lang)
    abstract = paper.get("abstract", "")
    if existing:
        slides = existing
    else:
        slides: List[Dict[str, Any]] = []
        # 1 cover
        subtitle_bits = [x for x in (venue, year) if x]
        if title != paper_title and paper_title:
            subtitle_bits.insert(0, paper_title)
        slides.append({"slide_id": "S01", "layout": "title", "title": title,
                       "subtitle": " · ".join(subtitle_bits) if subtitle_bits else ("学术汇报" if lang == "zh" else "Academic presentation"),
                       "bullets": [authors] if authors else [], "visual": None, "table": None,
                       "evidence": [{"kind": "front_matter", "locator": "p. 1, title/authors", "quote": truncate(f"{paper_title} {authors}".strip(), 240), "confidence": 0.9}]})
        # 2 question / motivation
        q_items = _best_roles(items, 4, ["intro", "other", "abstract"])
        if not q_items:
            q_items = _best(items, 4)
        q_bullets = [_condense(x["sentence"], 120 if lang == "en" else 68, lang) for x in q_items]
        if not q_bullets:
            q_bullets = ["材料未提供可提取正文；请核对原文后补充研究问题。" if lang == "zh" else "No extractable body text was found; verify the source before adding the research question."]
        q_title = "研究问题与动机" if lang == "zh" else "Research question and motivation"
        for it in q_items:
            m = re.search(r"(?:we|this (?:paper|study|work))\s+(?:ask|test|examine|investigate|explore)\s+(?:whether|if|how)\s+(.+)", it.get("sentence", ""), re.I)
            if m:
                cand = clean_text(m.group(1)).rstrip(" .;")
                if cand:
                    cand = cand[0].upper() + cand[1:]
                if len(cand) >= 12:
                    q_title = truncate(cand + "?", 88 if lang == "en" else 52)
                    break
        slides.append({"slide_id": "S02", "layout": "content",
                       "title": q_title,
                       "subtitle": "", "bullets": q_bullets, "visual": None, "table": None,
                       "evidence": [_evidence_from_item(x) for x in q_items],
                       "key_message": q_title})
        # 3 method overview
        m_items = _best(items, 4, lambda x: x["role"] == "methods")
        if not m_items:
            m_items = _best(items, 4, lambda x: bool(METHOD_WORDS.search(x["sentence"])))
        if m_items:
            slides.append({"slide_id": "S03", "layout": "content",
                           "title": ("方法主线：作者如何回答" if lang == "zh" else "Method: how the authors address the question"),
                           "subtitle": "", "bullets": [_condense(x["sentence"], 130 if lang == "en" else 76, lang) for x in m_items[:4]],
                           "visual": None, "table": None, "evidence": [_evidence_from_item(x) for x in m_items[:4]],
                           "key_message": "方法主线"})
        # 4-6 results
        r_items = _best(items, 12, lambda x: x["role"] == "results" and x.get("has_number"))
        if not r_items:
            r_items = _best(items, 12, lambda x: x.get("has_number"))
        if not r_items:
            r_items = _best(items, 12, lambda x: x["role"] == "results")
        # group into up to 3 result slides, prefer distinct numeric sentences
        result_groups: List[List[Dict[str, Any]]] = []
        if r_items:
            pool = list(r_items)
            n_result_slides = min(3, max(1, int(math.ceil(len(pool) / 3.0))))
            if max_slides <= 6:
                n_result_slides = 1
            elif max_slides <= 7:
                n_result_slides = min(2, n_result_slides)
            for k in range(n_result_slides):
                start = k * len(pool) // n_result_slides
                end = (k + 1) * len(pool) // n_result_slides
                chunk = pool[start:end]
                if chunk:
                    result_groups.append(chunk)
        for k, chunk in enumerate(result_groups, 1):
            claim = _pick_title(chunk, "", "关键结果" if lang == "zh" else "Key result", lang)
            fig = None
            for it in chunk:
                fig = _find_figure_for_text(it["sentence"], captions)
                if fig:
                    break
            if fig is None:
                # Only attach an uncited figure when its caption shares a distinctive topic
                # with the result sentences; otherwise a mismatched figure would mislead.
                stop = set("the a an and or of to in for on with from by is are was were be this that these those we our their its as at into using based across".split())
                chunk_terms = {w.lower() for w in re.findall(r"[A-Za-z]{4,}", " ".join(x["sentence"] for x in chunk)) if w.lower() not in stop}
                for c in captions:
                    if c.get("kind") != "figure":
                        continue
                    cap_terms = {w.lower() for w in re.findall(r"[A-Za-z]{4,}", c.get("caption", "")) if w.lower() not in stop}
                    overlap = chunk_terms & cap_terms
                    if len(overlap) >= 2 and ("ablation" not in cap_terms or "ablation" in chunk_terms):
                        fig = c
                        break
            visual = None
            if fig:
                # actual extracted figure image path matched by label/page
                actual = next((f for f in paper.get("figures", []) if f.get("label") == fig.get("label") or f.get("page") == fig.get("page")), None)
                if actual and actual.get("path"):
                    visual = {"path": actual["path"], "label": fig.get("label"), "caption": fig.get("caption", ""),
                              "page": fig.get("page"), "schematic": fig.get("schematic", False), "source": actual.get("source", "")}
            slides.append({"slide_id": f"S{len(slides)+1:02d}", "layout": "figure" if visual else "content",
                           "title": claim, "subtitle": "", "bullets": [_condense(x["sentence"], 135 if lang == "en" else 82, lang) for x in chunk[:3]],
                           "visual": visual, "table": None, "evidence": [_evidence_from_item(x) for x in chunk],
                           "key_message": claim})
        # If a paper has figures/tables but none was tied to a numeric result, add one
        # explicit caption-grounded visual slide rather than silently dropping the exhibit.
        if captions and not any(s.get("visual") for s in slides) and len(slides) < max_slides:
            cap = next((c for c in captions if c.get("kind") == "figure" and c.get("caption")), None)
            if cap is None:
                # Table captions are handled below so any extracted cell grid can be
                # rendered as a real editable table instead of a standalone caption.
                cap = None
            if cap:
                actual = next((f for f in paper.get("figures", []) if f.get("label") == cap.get("label") or f.get("page") == cap.get("page")), None)
                visual = None
                if actual and actual.get("path"):
                    visual = {"path": actual["path"], "label": cap.get("label"), "caption": cap.get("caption", ""),
                              "page": cap.get("page"), "schematic": cap.get("schematic", False), "source": actual.get("source", "")}
                cap_claim = truncate(cap.get("caption", ""), 68 if lang == "en" else 40)
                title = f"{cap.get('label', 'Figure')} — {cap_claim}" if cap.get("label") else cap_claim
                bullets = [truncate(cap.get("caption", ""), 150 if lang == "en" else 85)]
                slides.append({"slide_id": f"S{len(slides)+1:02d}", "layout": "figure" if visual else "content",
                               "title": title, "subtitle": "", "bullets": bullets, "visual": visual, "table": None,
                               "evidence": [{"kind": "figure" if cap.get("kind") == "figure" else "table",
                                             "locator": f"p. {cap.get('page', '?')}, {cap.get('label', '')}".strip(", "),
                                             "page": cap.get("page", 1), "label": cap.get("label", ""),
                                             "quote": cap.get("caption", ""), "confidence": 0.8}],
                               "key_message": title})
        # Preserve table references explicitly even when a figure already occupies a
        # result page; do not drop a table caption merely because no cell grid was parsed.
        used_labels = set()
        for s in slides:
            for ev in s.get("evidence", []) or []:
                if ev.get("label"):
                    used_labels.add(ev["label"])
            if s.get("visual") and s["visual"].get("label"):
                used_labels.add(s["visual"]["label"])
        table_caps = [c for c in captions if c.get("kind") == "table" and c.get("caption")
                      and c.get("label") not in used_labels]
        for cap in table_caps:
            if len(slides) >= max_slides:
                break
            cap_text = clean_text(cap.get("caption", ""))
            title = f"{cap.get('label', 'Table')} — {truncate(cap_text, 58 if lang == 'en' else 34)}"
            tbl = next((t for t in paper.get("tables", []) or []
                        if (t.get("label") and t.get("label") == cap.get("label"))
                        or t.get("page") == cap.get("page")), None)
            rows = tbl.get("rows") if tbl else None
            note = ("表格数据来自原文抽取；讲表时先读题注、行列含义和单位，并回到原页核对。"
                    if tbl and lang == "zh" else
                    "The table grid was extracted from the source; read the caption, row/column meanings and units, and verify against the source page."
                    if tbl else
                    "表格数据未逐格重排；讲表时先读题注、行列含义和单位，并回到原页核对。"
                    if lang == "zh" else
                    "The table grid was not re-typeset; read the caption, row/column meanings and units, and verify against the source page.")
            slides.append({"slide_id": f"S{len(slides)+1:02d}", "layout": "content",
                           "title": title, "subtitle": "", "bullets": [] if rows else [truncate(cap_text, 150 if lang == "en" else 85)],
                           "visual": None, "table": {"rows": rows[:8], "header": True} if rows else None,
                           "evidence": [{"kind": "table", "locator": f"p. {cap.get('page', '?')}, {cap.get('label', '')}".strip(", "),
                                         "page": cap.get("page", 1), "label": cap.get("label", ""),
                                         "quote": cap_text, "confidence": 0.8}],
                           "notes": note, "key_message": title})
        # 7 limitations / discussion
        if limitations:
            lim_texts = [_condense(x, 120 if lang == "en" else 70, lang) for x in limitations[:3]]
            lim_ev = []
            for l in limitations[:3]:
                pg = next((x.get("page") for x in items if x.get("sentence") == l), None)
                pg = pg or _locate_page(paper, l)
                lim_ev.append({"kind": "sentence", "locator": f"p. {pg}" if pg else "p. ?",
                               "page": pg, "quote": l, "confidence": 0.75})
            slides.append({"slide_id": f"S{len(slides)+1:02d}", "layout": "content",
                           "title": ("局限与边界" if lang == "zh" else "Limitations and scope"),
                           "subtitle": "", "bullets": lim_texts, "visual": None, "table": None,
                           "evidence": lim_ev,
                           "limitations": limitations[:3], "key_message": "局限与边界"})
        # 8 conclusion
        c_items = _best(items, 4, lambda x: x.get("role") == "conclusion")
        if not c_items:
            # No explicit conclusion: prefer the paper's own contribution sentences.
            c_items = _best(items, 4, lambda x: x.get("role") == "abstract" and x.get("is_contribution"))
            if not c_items:
                c_items = _best(items, 4, lambda x: x.get("role") == "abstract")
            if not c_items:
                c_items = _best(items, 4, lambda x: x.get("role") == "discussion" and not x.get("is_limitation"))
        if not c_items:
            c_items = _best(items, 4)
        # Keep conclusions separate from the limitations slide; use non-limitation sentences first.
        non_lim = [x for x in c_items if not x.get("is_limitation")]
        if non_lim:
            c_items = non_lim[:3]
        if c_items:
            slides.append({"slide_id": f"S{len(slides)+1:02d}", "layout": "content",
                           "title": ("结论与可带走的三点" if lang == "zh" else "Conclusions and three takeaways"),
                           "subtitle": "", "bullets": [_condense(x["sentence"], 130 if lang == "en" else 78, lang) for x in c_items[:3]],
                           "visual": None, "table": None, "evidence": [_evidence_from_item(x) for x in c_items[:3]],
                           "key_message": "结论"})
        # 9 closing / references
        if len(slides) < max_slides and (not exact or len(slides) < target_count):
            refs = [c for c in captions if c.get("kind") in ("figure", "table")]
            ref_bullets = ["Questions and discussion." if lang == "en" else "问题与讨论。"]
            if refs:
                locator = "; ".join(f"p. {c.get('page', '?')}, {c.get('label', '')}".strip(", ") for c in refs[:2])
                quote = "；".join(f"{c['label']} {c['caption']}" for c in refs[:2])[:400]
                kind = "references"
            else:
                locator = "p. 1, title/authors"
                quote = truncate(f"{paper_title} {authors}".strip(), 240)
                kind = "front_matter"
            slides.append({"slide_id": f"S{len(slides)+1:02d}", "layout": "closing",
                           "title": ("谢谢 · 问题与讨论" if lang == "zh" else "Thank you · Questions"),
                           "subtitle": author_line(paper), "bullets": ref_bullets, "visual": None, "table": None,
                           "evidence": [{"kind": kind, "locator": locator,
                                         "quote": quote, "confidence": 0.6}],
                           "key_message": "Q&A"})
        # trim to max slides while preserving the main line
        slides = _trim_slides(slides, max_slides, lang, existing=bool(existing))
    # Fixed slide count: add content-bearing appendix pages before the closing page.
    if target_count and len(slides) < target_count:
        backups = _backup_slides(paper, items, captions, slides, lang)
        closing = next((s for s in reversed(slides) if s.get("layout") == "closing"), None)
        body = [s for s in slides if s is not closing]
        body_target = target_count - (1 if closing is not None else 0)
        while len(body) < body_target and backups:
            body.append(backups.pop(0))
        while len(body) < body_target:
            body.append({"layout": "content", "title": "备查：边界与使用说明" if lang == "zh" else "Backup: scope and usage notes",
                         "subtitle": "", "bullets": ["No additional source-grounded backup content was available; see the evidence map and uncertainty record."
                                                      if lang == "en" else "没有更多可回溯的补充内容；请查看证据映射与不确定性记录。"],
                         "visual": None, "table": None,
                         "evidence": [{"kind": "front_matter", "locator": "p. 1, title/authors",
                                       "quote": truncate(f"{paper_title} {authors}".strip(), 220), "confidence": 0.6}],
                         "key_message": "Scope"})
        if closing is not None:
            body.append(closing)
        slides = body[:target_count]
    # Enrich user-supplied outlines that arrived without evidence links.
    for s in slides:
        if not s.get("evidence") and s.get("layout") != "closing":
            probe = " ".join([s.get("title", "")] + s.get("bullets", []))
            ev = _match_evidence(probe, items, captions)
            if ev:
                s["evidence"] = ev
            elif s.get("layout") == "title":
                s["evidence"] = [{"kind": "front_matter", "locator": "p. 1, title/authors",
                                  "quote": truncate(f"{paper_title} {authors}".strip(), 240), "confidence": 0.9}]
            else:
                s["evidence"] = [{"kind": "outline", "locator": "user-supplied outline",
                                  "quote": truncate(probe, 240), "confidence": 0.4}]
    # enforce ids/layouts, max slides, notes, page numbers
    for i, s in enumerate(slides[:max_slides], 1):
        s["slide_id"] = f"S{i:02d}"
        s.setdefault("layout", "content")
        s.setdefault("bullets", [])
        s.setdefault("evidence", [])
        s.setdefault("visual", None)
        s.setdefault("table", None)
        if s.get("layout") == "title" and not s.get("evidence"):
            s["evidence"] = [{"kind": "front_matter", "locator": "p. 1, title/authors",
                              "quote": truncate(f"{paper_title} {authors}".strip(), 240), "confidence": 0.9}]
        if not s.get("notes"):
            nxt = slides[i]["title"] if i < len(slides) else ""
            s["notes"] = _notes_for_slide(s, lang, nxt)
        if i == 1 and (audience or constraints.get("duration_min")):
            prefix_bits = []
            if audience:
                prefix_bits.append(f"听众：{audience}。" if lang == "zh" else f"Audience: {audience}.")
            if constraints.get("duration_min"):
                prefix_bits.append(f"计划时长：{constraints['duration_min']} 分钟。" if lang == "zh" else f"Planned talk length: {constraints['duration_min']} minutes.")
            s["notes"] = " ".join(prefix_bits) + " " + s["notes"]
        s["speaker_notes"] = s["notes"]
        s["visual"] = _resolve_visual(s.get("visual"), paper)
    slides = slides[:max_slides]
    # ensure a closing slide exists only when there is spare budget; never replace a
    # substantive conclusion with Q&A just to satisfy a layout convention.
    if not any(s.get("layout") == "closing" for s in slides) and len(slides) < max_slides:
        qa_bullets = ["Questions and discussion." if lang == "en" else "问题与讨论。"]
        slides.append({"slide_id": f"S{len(slides)+1:02d}", "layout": "closing",
                       "title": "谢谢 · 问题与讨论" if lang == "zh" else "Thank you · Questions",
                       "subtitle": author_line(paper), "bullets": qa_bullets, "visual": None, "table": None,
                       "evidence": [], "notes": "邀请提问，并说明备份证据所在页。" if lang == "zh" else "Invite questions and point to backup evidence."})
    return {"language": lang, "title": title, "paper_title": paper_title,
            "authors": authors, "venue": venue, "year": year, "brief": brief,
            "slide_count": len(slides), "max_slides": max_slides,
            "target_slide_count": target_count, "exact_slides": exact,
            "narrative": _narrative_summary(slides, lang),
            "limitations": limitations, "slides": slides}


def _locate_page(paper: Dict[str, Any], text: str) -> Optional[int]:
    needle = re.sub(r"\s+", "", (text or "")).lower()[:80]
    if not needle:
        return None
    for p in paper.get("pages", []) or []:
        hay = re.sub(r"\s+", "", p.get("text", "")).lower()
        if needle in hay:
            return int(p.get("page", 1))
    return None


def author_line(paper: Dict[str, Any]) -> str:
    bits = [paper.get("authors", ""), paper.get("venue", ""), paper.get("year", "")]
    return " · ".join(x for x in bits if x)


def _resolve_visual(visual: Any, paper: Dict[str, Any]) -> Optional[Dict[str, Any]]:
    if not visual:
        return None
    if isinstance(visual, str):
        visual = {"path": visual}
    if not isinstance(visual, dict):
        return None
    if visual.get("path") and Path(visual["path"]).exists():
        return visual
    label = visual.get("label") or visual.get("id")
    if label:
        for f in paper.get("figures", []):
            if f.get("label") == label and f.get("path") and Path(f["path"]).exists():
                out = dict(visual)
                out.update({"path": f["path"], "caption": f.get("caption", visual.get("caption", "")),
                            "page": f.get("page"), "schematic": f.get("schematic", False)})
                return out
    return None


def _narrative_summary(slides: List[Dict[str, Any]], lang: str) -> str:
    titles = [s.get("title", "") for s in slides]
    if lang == "zh":
        return " → ".join(titles[:8]) + (" → …" if len(titles) > 8 else "")
    return " → ".join(titles[:8]) + (" → …" if len(titles) > 8 else "")


def save_plan(plan: Dict[str, Any], out_dir: Path) -> Path:
    p = Path(out_dir) / "slide_plan.json"
    write_json(p, plan)
    return p
