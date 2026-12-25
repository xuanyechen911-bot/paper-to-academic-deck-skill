"""Shared helpers for paper-to-academic-deck (zero hard dependencies beyond stdlib)."""
from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import sys
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Sequence, Tuple

TEXT_EXTS = {".pdf", ".pptx", ".potx", ".docx", ".md", ".txt", ".tex", ".html", ".htm", ".json", ".csv", ".tsv", ".yaml", ".yml"}
PAPER_EXTS = {".pdf", ".docx", ".md", ".txt", ".tex", ".html", ".htm"}
TEMPLATE_EXTS = {".pptx", ".potx"}

CANONICAL_FIELDS = [
    "case_id", "status", "pptx_path", "pdf_path", "preview_dir", "preview_images",
    "slide_plan", "outline", "evidence_map", "speaker_notes", "audit",
    "sources", "uncertainty", "limitations", "change_log", "provenance",
]


def read_json(path: Path) -> Any:
    return json.loads(Path(path).read_text(encoding="utf-8-sig"))


def write_json(path: Path, data: Any) -> None:
    Path(path).parent.mkdir(parents=True, exist_ok=True)
    Path(path).write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def run_cmd(cmd: Sequence[str], timeout: int = 120, cwd: Optional[Path] = None) -> Tuple[int, str, str]:
    try:
        proc = subprocess.run(
            [str(c) for c in cmd],
            cwd=str(cwd) if cwd else None,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            timeout=timeout,
            check=False,
        )
        return proc.returncode, proc.stdout.decode("utf-8", "replace"), proc.stderr.decode("utf-8", "replace")
    except Exception as exc:  # noqa: BLE001
        return 127, "", f"{type(exc).__name__}: {exc}"


def which(name: str) -> Optional[str]:
    found = shutil.which(name)
    if found:
        return found
    env_bin = os.environ.get("POPPLER_BIN") or os.environ.get("POPPLER_PATH")
    if env_bin:
        for cand in (Path(env_bin) / name, Path(env_bin) / f"{name}.exe"):
            if cand.exists():
                return str(cand)
    # Common locations, including poppler bundled with the Bohrium runtime.
    candidates = [
        Path("C:/Program Files/LibreOffice/program/soffice.exe"),
        Path("C:/Program Files (x86)/LibreOffice/program/soffice.exe"),
        Path("/usr/bin/soffice"),
        Path("/usr/bin/libreoffice"),
        Path("/usr/local/bin/soffice"),
        Path("/opt/libreoffice/program/soffice"),
        Path("/usr/bin") / name,
        Path("/usr/local/bin") / name,
    ]
    for c in candidates:
        if c.exists():
            return str(c)
    if name in ("pdftotext", "pdftoppm", "pdfimages"):
        runtime = Path.home() / "AppData" / "Local" / "com.bohrium.runtime"
        try:
            hits = sorted(runtime.glob(f"windows-x86_64/poppler-*/dependencies/poppler/Library/bin/{name}.exe"))
            hits += sorted(runtime.glob(f"windows-x86_64/poppler-*/dependencies/poppler/Library/bin/{name}"))
            if hits:
                return str(hits[0])
        except Exception:
            pass
    return None


def find_first_tool(names: Iterable[str]) -> Optional[str]:
    for n in names:
        p = which(n)
        if p:
            return p
    return None


def as_list(value: Any) -> List[Any]:
    if value is None:
        return []
    if isinstance(value, list):
        return value
    if isinstance(value, tuple):
        return list(value)
    return [value]


def deep_iter(obj: Any, path: Tuple[str, ...] = ()):  # yields (path_tuple, value)
    if isinstance(obj, dict):
        for k, v in obj.items():
            yield from deep_iter(v, path + (str(k),))
    elif isinstance(obj, list):
        for i, v in enumerate(obj):
            yield from deep_iter(v, path + (str(i),))
    else:
        yield path, obj


def deep_find_values(obj: Any, keys: Sequence[str]) -> List[Any]:
    keyset = {k.lower() for k in keys}
    out: List[Any] = []
    if isinstance(obj, dict):
        for k, v in obj.items():
            if str(k).lower() in keyset:
                out.append(v)
            out.extend(deep_find_values(v, keys))
    elif isinstance(obj, list):
        for v in obj:
            out.extend(deep_find_values(v, keys))
    return out


def first_value(obj: Any, keys: Sequence[str], default: Any = None) -> Any:
    vals = deep_find_values(obj, keys)
    for v in vals:
        if v not in (None, "", [], {}):
            return v
    return default


def normalize_path(value: Any, roots: Sequence[Path]) -> Optional[Path]:
    if isinstance(value, dict):
        for k in ("path", "file", "file_path", "url", "src", "source", "value"):
            if k in value:
                p = normalize_path(value[k], roots)
                if p:
                    return p
        return None
    if not isinstance(value, (str, os.PathLike)):
        return None
    s = str(value).strip()
    if not s or s.startswith(("http://", "https://", "data:")):
        return None
    s = s.strip('"\'')
    p = Path(s)
    candidates = [p] if p.is_absolute() else [r / p for r in roots]
    for c in candidates:
        try:
            if c.exists() and c.is_file():
                return c.resolve()
        except OSError:
            continue
    return None


def collect_inputs(case: Any, case_path: Path, out_dir: Optional[Path] = None) -> Dict[str, Any]:
    """Find paper, template, and other input files referenced anywhere in case.json.

    Returns absolute paths; no assumption about the organizer's key names.
    """
    case_dir = case_path.parent if case_path.is_file() else case_path
    roots = [case_dir, Path.cwd()]
    if out_dir:
        roots.append(out_dir)
    for extra in (Path("/input"), Path("/app/input"), Path("/app/work")):
        if extra.exists():
            roots.append(extra)
    found: Dict[str, Any] = {"paper": None, "template": None, "files": [], "all": []}
    seen = set()
    for _, val in deep_iter(case):
        p = normalize_path(val, roots)
        if p and p not in seen:
            seen.add(p)
            found["all"].append(p)
            if p.suffix.lower() in TEMPLATE_EXTS:
                found["files"].append({"kind": "template", "path": str(p)})
                if found["template"] is None or "template" in str(p).lower():
                    found["template"] = p
            elif p.suffix.lower() in PAPER_EXTS:
                found["files"].append({"kind": "paper", "path": str(p)})
                if found["paper"] is None or any(k in str(p).lower() for k in ("paper", "article", "manuscript")):
                    found["paper"] = p
            elif p.suffix.lower() in TEXT_EXTS:
                found["files"].append({"kind": "input", "path": str(p)})
    # File-system discovery only when the case does not explicitly reference that input.
    paper_refs = [v for v in deep_find_values(case, ["paper", "paper_path", "paper_file", "manuscript", "article", "pdf_path"]) if isinstance(v, str) and v.strip()]
    template_refs = [v for v in deep_find_values(case, ["template", "template_path", "template_file", "master", "master_path", "pptx_template"]) if isinstance(v, str) and v.strip()]
    if found["paper"] is None and not paper_refs:
        candidates = []
        for root in roots[:2]:
            try:
                candidates.extend(sorted(root.glob("*.pdf")))
                candidates.extend(sorted(root.glob("*.docx")))
            except OSError:
                pass
        if candidates:
            found["paper"] = candidates[0].resolve()
    # Do not guess a template from arbitrary .pptx files in the input directory:
    # a wrong template silently changes the deck. Only explicit case references or
    # the --template override are used.
    return found


def contract_fields(case: Any) -> List[Any]:
    vals = deep_find_values(case, ["output_contract", "output_contract_fields", "contract", "required_fields"])
    for v in vals:
        if isinstance(v, dict):
            return list(v.keys())
        if isinstance(v, list):
            return v
    return []


def extract_case_id(case: Any, fallback: str = "case-unknown") -> str:
    v = first_value(case, ["case_id", "caseId", "id", "task_id", "instance_id"])
    if isinstance(v, (str, int, float)):
        return str(v)
    return fallback


def _as_int(value: Any) -> Optional[int]:
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return int(value)
    if isinstance(value, str):
        m = re.search(r"\d+(?:\.\d+)?", value)
        if m:
            try:
                return int(float(m.group(0)))
            except ValueError:
                return None
    return None


def extract_constraints(case: Any) -> Dict[str, Any]:
    """Gather slide/audience/template constraints from common key spellings.

    ``slide_count``/``num_slides``/``target_slides`` are treated as an exact target
    (organizer-frozen tasks often say "fixed slide count"); ``max_slides`` and
    ``slide_limit`` are upper bounds only.
    """
    c: Dict[str, Any] = {}
    aliases = {
        "audience": ["audience", "target_audience", "listeners", "听众", "听众对象", "汇报对象"],
        "duration_min": ["duration_min", "duration_minutes", "duration", "talk_minutes", "time_min", "time_limit",
                         "talk_time", "minutes", "时长", "分钟", "汇报时长", "演讲时长"],
        "language": ["language", "lang", "语言"],
        "template_path": ["template", "template_path", "template_file", "master", "master_path", "pptx_template", "模板"],
        "template_mode": ["template_mode", "deck_mode", "mode"],
        "title": ["title", "deck_title", "talk_title", "题目"],
        "footer": ["footer", "footer_text", "页脚"],
        "theme": ["theme", "palette", "style"],
        "output_dir": ["output_dir", "out_dir"],
        "brief": ["brief", "talk_brief", "instruction", "constraints_text"],
    }
    for key, names in aliases.items():
        for v in deep_find_values(case, names):
            if v not in (None, "", [], {}):
                c[key] = v
                break
    # Exact count vs. upper bound. Do not treat an explicit outline list as a count.
    exact_names = ["slide_count", "num_slides", "target_slides", "required_slides", "slide_target",
                   "deck_slides", "slides"]
    max_names = ["max_slides", "slide_limit", "max_slide_count", "max_pages", "page_limit"]
    exact_val = None
    for v in deep_find_values(case, exact_names):
        n = _as_int(v)
        if n is not None and n > 0:
            exact_val = n
            break
    max_val = None
    for v in deep_find_values(case, max_names):
        n = _as_int(v)
        if n is not None and n > 0:
            max_val = n
            break
    if exact_val is not None:
        c["slide_count"] = exact_val
        c["exact_slides"] = True
    elif max_val is not None:
        c["max_slides"] = max_val
        c["slide_count"] = max_val
        c["exact_slides"] = False
    if "duration_min" in c:
        n = _as_int(c["duration_min"])
        if n is not None:
            c["duration_min"] = n
        else:
            c.pop("duration_min", None)
    if isinstance(c.get("language"), str):
        lang = c["language"].lower()
        if any(x in lang for x in ("zh", "中", "cn", "中文")):
            c["language"] = "zh"
        elif any(x in lang for x in ("en", "英")):
            c["language"] = "en"
    return c


def clean_text(text: Any, max_chars: Optional[int] = None) -> str:
    if text is None:
        return ""
    s = str(text)
    s = s.replace("\u00a0", " ").replace("\u3000", " ").replace("\r", " ")
    s = re.sub(r"[\t ]+", " ", s)
    s = re.sub(r" *\n *", "\n", s)
    s = re.sub(r"\n{3,}", "\n\n", s)
    s = s.strip()
    if max_chars and len(s) > max_chars:
        s = s[: max_chars - 1].rstrip() + "…"
    return s


def split_sentences(text: str, lang: str = "en") -> List[str]:
    text = clean_text(text)
    if not text:
        return []
    if lang == "zh":
        parts = re.split(r"(?<=[。！？!?；;])\s*", text)
    else:
        parts = re.split(r"(?<=[.!?])\s+(?=[A-Z0-9(\[])", text)
    return [p.strip() for p in parts if len(p.strip()) >= 8]


def truncate(text: str, limit: int) -> str:
    text = clean_text(text)
    if len(text) <= limit:
        return text
    cut = text[:limit]
    # avoid cutting mid-word for Latin text
    if " " in cut and re.search(r"[A-Za-z0-9]$", cut):
        cut = cut[: cut.rfind(" ")]
    return cut.rstrip(" ,;:，。；：") + "…"


def slugify(text: str, max_len: int = 48) -> str:
    s = re.sub(r"[^A-Za-z0-9\u4e00-\u9fff]+", "-", str(text)).strip("-").lower()
    return (s or "deck")[:max_len].strip("-") or "deck"


def ensure_dir(path: Path) -> Path:
    Path(path).mkdir(parents=True, exist_ok=True)
    return Path(path)


def file_sha256(path: Path) -> str:
    import hashlib
    h = hashlib.sha256()
    with Path(path).open("rb") as fh:
        for chunk in iter(lambda: fh.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def relpath_str(path: Any, base: Path) -> str:
    try:
        return str(Path(path).resolve().relative_to(Path(base).resolve()))
    except Exception:
        return str(path)


def load_case(case_arg: str) -> Tuple[Any, Path]:
    p = Path(case_arg).resolve()
    if p.is_dir():
        for name in ("case.json", "task.json", "input.json"):
            cand = p / name
            if cand.exists():
                p = cand
                break
        else:
            raise FileNotFoundError(f"no case.json in {p}")
    data = read_json(p)
    # Some organizers wrap the case in {"case": {...}}; keep wrapper but also expose nested lookup.
    return data, p
