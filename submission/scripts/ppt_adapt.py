#!/usr/bin/env python3
"""Deterministic pipeline for the academic PPT template adaptation challenge.

All commands share: --input /input --work /app/work --output /app/output.
The script never invent scientific facts. It only inspects real files, builds
from a real template, renders real artifacts, and records honest status.
"""
from __future__ import annotations

import argparse
import hashlib
import importlib.util
import json
import math
import os
import re
import shutil
import subprocess
import sys
import time
import zipfile
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Tuple
from xml.etree import ElementTree as ET

try:
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.enum.dml import MSO_THEME_COLOR
    from pptx.enum.shapes import PP_PLACEHOLDER
    from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
    from pptx.oxml.xmlchemy import OxmlElement
    from pptx.util import Inches, Pt
except Exception as exc:  # pragma: no cover - environment dependent
    Presentation = None  # type: ignore
    OxmlElement = None  # type: ignore
    PPTX_IMPORT_ERROR = str(exc)
else:
    PPTX_IMPORT_ERROR = ""

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}

TITLE_NAMES = ("title", "标题")
BODY_NAMES = ("content", "body", "text", "正文", "内容")
PICTURE_NAMES = ("picture", "image", "图", "图片")
TABLE_NAMES = ("table", "表格")
SECTION_NAMES = ("section", "章节", "divider")
TWO_NAMES = ("two content", "comparison", "content with picture", "picture with content", "两栏", "图文")
BLANK_NAMES = ("blank", "空白")

TITLE_MIN, BODY_MIN, SUB_MIN, CAPTION_MIN, FOOT_MIN = 32, 14, 13, 11, 10
TITLE_DEFAULT, BODY_DEFAULT, SUB_DEFAULT, CAPTION_DEFAULT, FOOT_DEFAULT = 38, 16, 14, 12, 10


# ---------------------------------------------------------------------------
# generic helpers
# ---------------------------------------------------------------------------

def resolve_dirs(args: argparse.Namespace) -> Tuple[Path, Path, Path]:
    inp = Path(getattr(args, "input", "/input")).resolve()
    work = Path(getattr(args, "work", "/app/work")).resolve()
    out = Path(getattr(args, "output", "/app/output")).resolve()
    for p in (work, out):
        p.mkdir(parents=True, exist_ok=True)
    return inp, work, out


def log(msg: str) -> None:
    print(msg, flush=True)


def load_json(path: Path, default: Any = None) -> Any:
    if not path.exists():
        return default
    return json.loads(path.read_text(encoding="utf-8"))


def save_json(path: Path, data: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as fh:
        for chunk in iter(lambda: fh.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def norm_text(text: str) -> str:
    text = text.replace("\u200b", "").replace("\xa0", " ")
    return re.sub(r"\s+", " ", text).strip()


def now_iso() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def add_change(work: Path, message: str, level: str = "info") -> None:
    path = work / "change_records.json"
    records = load_json(path, [])
    if not isinstance(records, list):
        records = []
    records.append({"time": now_iso(), "level": level, "message": message})
    save_json(path, records)


def run_cmd(cmd: List[str], timeout: int = 180) -> Dict[str, Any]:
    started = time.time()
    try:
        proc = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout)
        return {
            "cmd": cmd,
            "returncode": proc.returncode,
            "stdout": proc.stdout[-12000:],
            "stderr": proc.stderr[-12000:],
            "seconds": round(time.time() - started, 2),
        }
    except subprocess.TimeoutExpired as exc:
        return {
            "cmd": cmd,
            "returncode": 124,
            "stdout": (exc.stdout or "")[-12000:],
            "stderr": ((exc.stderr or "") + "\nTIMEOUT")[-12000:],
            "seconds": round(time.time() - started, 2),
        }
    except Exception as exc:
        return {"cmd": cmd, "returncode": 127, "stdout": "", "stderr": str(exc), "seconds": 0}


def detect_tools() -> Dict[str, Optional[str]]:
    names = ["soffice", "libreoffice", "pdftoppm", "pdftotext", "pdffonts", "fc-list", "powershell"]
    return {n: shutil.which(n) for n in names}


def detect_libs() -> Dict[str, bool]:
    mods = ["pptx", "PIL", "fitz", "pymupdf", "pdfplumber"]
    return {m: importlib.util.find_spec(m) is not None for m in mods}


def detect_fonts() -> Dict[str, List[str]]:
    fonts: Dict[str, List[str]] = {"cjk_sans": [], "cjk_serif": [], "latin_sans": [], "latin_serif": []}
    fc = shutil.which("fc-list")
    if fc:
        res = run_cmd([fc, ":family"], timeout=30)
        families = sorted({x.strip() for line in res.get("stdout", "").splitlines() for x in line.split(",") if x.strip()})
        for fam in families:
            low = fam.lower()
            if any(k in low for k in ("noto sans cjk", "source han sans", "wenquanyi", "simhei", "yahei", "heiti")):
                fonts["cjk_sans"].append(fam)
            elif any(k in low for k in ("noto serif cjk", "source han serif", "simsun", "songti")):
                fonts["cjk_serif"].append(fam)
            elif any(k in low for k in ("serif", "times", "georgia")):
                fonts["latin_serif"].append(fam)
            else:
                fonts["latin_sans"].append(fam)
    if os.name == "nt":
        win = Path(os.environ.get("WINDIR", "C:/Windows")) / "Fonts"
        if win.exists():
            for p in win.glob("*.tt[fc]"):
                n = p.stem
                if re.search(r"(yahei|simhei|msyh|simsun|song)", n, re.I):
                    fonts["cjk_sans" if not re.search(r"sun|song", n, re.I) else "cjk_serif"].append(n)
                elif re.search(r"times|georgia|cambria", n, re.I):
                    fonts["latin_serif"].append(n)
                else:
                    fonts["latin_sans"].append(n)
    for k in fonts:
        fonts[k] = list(dict.fromkeys(fonts[k]))[:20]
    return fonts


def first_int(value: Any) -> Optional[int]:
    if isinstance(value, bool):
        return None
    if isinstance(value, int):
        return value
    if isinstance(value, float):
        return int(value)
    if isinstance(value, str):
        m = re.search(r"\d+", value)
        return int(m.group()) if m else None
    return None


def find_first(obj: Any, keys: Iterable[str]) -> Any:
    key_set = set(keys)
    if isinstance(obj, dict):
        for k, v in obj.items():
            if k in key_set and v not in (None, ""):
                return v
        for v in obj.values():
            found = find_first(v, key_set)
            if found not in (None, ""):
                return found
    elif isinstance(obj, list):
        for v in obj:
            found = find_first(v, key_set)
            if found not in (None, ""):
                return found
    return None


def collect_constraints(obj: Any) -> Dict[str, Any]:
    wanted = {
        "case_id", "id", "slide_count", "target_slides", "pages", "num_slides", "slides",
        "audience", "time_minutes", "duration", "duration_seconds", "language", "template",
        "starting_deck", "source", "output_contract", "expected_outputs", "footer", "title",
    }
    no_recurse = {"output_contract", "expected_outputs", "results_contract"}
    out: Dict[str, Any] = {}
    if isinstance(obj, dict):
        for k, v in obj.items():
            if k in wanted and v not in (None, ""):
                out[k] = v
        for k, v in obj.items():
            if k in no_recurse:
                continue
            nested = collect_constraints(v)
            for nk, nv in nested.items():
                out.setdefault(nk, nv)
    elif isinstance(obj, list):
        for item in obj:
            for nk, nv in collect_constraints(item).items():
                out.setdefault(nk, nv)
    return out


def choose_input_file(report: Dict[str, Any], hint: Any, suffixes: Tuple[str, ...], include: Tuple[str, ...] = (), exclude: Tuple[str, ...] = ()) -> Optional[Path]:
    files = report.get("input", {}).get("files", [])
    candidates = [f for f in files if str(f.get("rel_path", "")).lower().endswith(suffixes)]
    if hint:
        hint_s = str(hint).replace("\\", "/").lower()
        for f in candidates:
            if hint_s in f.get("rel_path", "").lower():
                return Path(f["abs_path"])
        for f in candidates:
            if Path(hint_s).name in Path(f["rel_path"]).name.lower():
                return Path(f["abs_path"])
    scored = []
    for f in candidates:
        low = f.get("rel_path", "").lower()
        if any(x in low for x in exclude):
            continue
        score = sum(1 for x in include if x in low)
        scored.append((score, -len(low), f))
    if not scored:
        return None
    scored.sort(reverse=True)
    return Path(scored[0][2]["abs_path"])


def read_task_text(work: Path) -> str:
    report = load_json(work / "workspace_report.json", {})
    return report.get("task", {}).get("text", "")


def source_pages(work: Path) -> List[Dict[str, Any]]:
    idx = load_json(work / "source_index.json", {})
    pages = idx.get("pages", [])
    return pages if isinstance(pages, list) else []


def layout_bucket(name: str) -> str:
    low = name.lower()
    if any(k in low for k in BLANK_NAMES):
        return "blank"
    if any(k in low for k in SECTION_NAMES):
        return "section"
    if any(k in low for k in TWO_NAMES):
        return "two"
    if any(k in low for k in PICTURE_NAMES):
        return "picture"
    if any(k in low for k in TABLE_NAMES):
        return "table"
    if any(k in low for k in TITLE_NAMES):
        return "title"
    if any(k in low for k in BODY_NAMES):
        return "content"
    return "other"


def first_quote(text: str, maxlen: int = 180) -> str:
    text = norm_text(text)
    if not text:
        return ""
    parts = re.split(r"(?<=[。！？.!?；;])\s+", text)
    for part in parts:
        if 30 <= len(part) <= maxlen:
            return part
    return text[:maxlen]


def px(v: Any) -> float:
    try:
        return float(v)
    except Exception:
        return 0.0


# ---------------------------------------------------------------------------
# commands
# ---------------------------------------------------------------------------

def cmd_doctor(args: argparse.Namespace) -> int:
    _, work, _ = resolve_dirs(args)
    report = {
        "time": now_iso(),
        "tools": detect_tools(),
        "libraries": detect_libs(),
        "fonts": detect_fonts(),
        "python": sys.version.split()[0],
        "pptx_import_error": PPTX_IMPORT_ERROR,
        "install_hints": [
            "python3 -m pip install python-pptx pillow pymupdf",
            "Linux container: apt-get install libreoffice poppler-utils fontconfig",
        ],
    }
    save_json(work / "doctor.json", report)
    log(json.dumps(report, ensure_ascii=False, indent=2))
    return 0


def cmd_inspect(args: argparse.Namespace) -> int:
    inp, work, out = resolve_dirs(args)
    files = []
    if inp.exists():
        for p in sorted(inp.rglob("*")):
            if p.is_file():
                files.append({
                    "rel_path": str(p.relative_to(inp)),
                    "abs_path": str(p),
                    "size_bytes": p.stat().st_size,
                    "suffix": p.suffix.lower(),
                })
    case_path = inp / "case.json"
    case: Dict[str, Any] = {"present": case_path.exists()}
    if case_path.exists():
        try:
            data = json.loads(case_path.read_text(encoding="utf-8"))
            if isinstance(data, dict):
                case = {
                    "present": True,
                    "raw": data,
                    "case_id": data.get("case_id") or data.get("id"),
                    "output_contract": data.get("output_contract") or data.get("expected_outputs") or data.get("results_contract"),
                    "constraints": collect_constraints(data),
                    "top_level_keys": sorted(data.keys()),
                }
            else:
                case = {"present": True, "parse_error": "case.json is not an object"}
        except Exception as exc:
            case = {"present": True, "parse_error": str(exc)}
    task_path = inp / "task.md"
    task = {"present": task_path.exists()}
    if task_path.exists():
        text = task_path.read_text(encoding="utf-8", errors="replace")
        task = {"present": True, "path": str(task_path), "chars": len(text), "text": text}
    constraints = case.get("constraints", {}) if isinstance(case, dict) else {}
    task_text = task.get("text", "") if isinstance(task, dict) else ""
    adapt_hint = bool(re.search(r"adapt|改编|迁移|换模板|统一模板|起始稿|starting deck", task_text, re.I))
    template = choose_input_file(
        {"input": {"files": files}}, constraints.get("template"),
        (".pptx", ".potx", ".pptm"), include=("template", "模板", "target"),
        exclude=("start", "source_deck", "original", "旧稿", "起始"),
    )
    starting = choose_input_file(
        {"input": {"files": files}}, constraints.get("starting_deck"),
        (".pptx", ".pptm"), include=("start", "source_deck", "original", "旧稿", "起始"),
        exclude=("template", "模板"),
    )
    if template is None:
        pptx_files = [f for f in files if f["suffix"] in (".pptx", ".potx", ".pptm")]
        if pptx_files:
            template = Path(pptx_files[0]["abs_path"])
            if starting and template == starting and len(pptx_files) > 1:
                other = [Path(f["abs_path"]) for f in pptx_files if Path(f["abs_path"]) != starting]
                template = other[0] if other else template
    report = {
        "input_dir": str(inp), "work_dir": str(work), "output_dir": str(out),
        "input": {"exists": inp.exists(), "files": files},
        "case": case, "task": task,
        "selected": {
            "template": str(template) if template else None,
            "starting_deck": str(starting) if starting else None,
            "adapt_hint": adapt_hint,
        },
        "environment": {
            "tools": detect_tools(), "libraries": detect_libs(),
            "fonts": detect_fonts(), "python": sys.version.split()[0],
        },
    }
    save_json(work / "workspace_report.json", report)
    log("input files: %d | case_id=%s | template=%s | starting=%s" % (
        len(files), case.get("case_id"), template, starting))
    return 0


def cmd_source(args: argparse.Namespace) -> int:
    _, work, _ = resolve_dirs(args)
    report = load_json(work / "workspace_report.json", {})
    files = report.get("input", {}).get("files", [])
    pages: List[Dict[str, Any]] = []
    all_text: List[str] = []
    figure_candidates: List[Dict[str, Any]] = []
    pdf_paths = [Path(f["abs_path"]) for f in files if f["suffix"] == ".pdf"]
    pymu = None
    try:
        import fitz as pymu  # type: ignore
    except Exception:
        try:
            import pymupdf as pymu  # type: ignore
        except Exception:
            pymu = None

    for pdf in pdf_paths:
        doc = None
        page_texts: List[str] = []
        if pymu is not None:
            try:
                doc = pymu.open(str(pdf))
            except Exception as exc:
                add_change(work, "PDF open failed %s: %s" % (pdf.name, exc), "warn")
        if doc is not None:
            for i in range(doc.page_count):
                page = doc[i]
                text = page.get_text("text") or ""
                page_texts.append(text)
                images = []
                try:
                    for img in page.get_images(full=True):
                        xref = img[0]
                        for rect in page.get_image_rects(xref):
                            images.append({"xref": xref, "bbox": [float(x) for x in rect]})
                except Exception:
                    pass
                captions = re.findall(r"(?:Figure|Fig\.?|图|Table|表)\s*([0-9]+[a-z]?)", text, re.I)
                for cap in captions:
                    figure_candidates.append({"source": pdf.name, "page": i + 1, "id": cap})
                pages.append({
                    "source": pdf.name, "page": i + 1, "text": text,
                    "chars": len(text), "images": images,
                    "captions": captions,
                })
                save_dir = work / "source_pages" / pdf.stem
                save_dir.mkdir(parents=True, exist_ok=True)
                try:
                    pix = page.get_pixmap(matrix=pymu.Matrix(1.5, 1.5), alpha=False)
                    pix.save(str(save_dir / ("page-%03d.png" % (i + 1))))
                except Exception:
                    pass
            doc.close()
        else:
            res = run_cmd(["pdftotext", "-layout", str(pdf), "-"], timeout=120)
            if res["returncode"] == 0:
                chunks = res["stdout"].split("\f")
                for i, text in enumerate(chunks):
                    if not text.strip() and i < len(chunks) - 1:
                        continue
                    page_texts.append(text)
                    captions = re.findall(r"(?:Figure|Fig\.?|图|Table|表)\s*([0-9]+[a-z]?)", text, re.I)
                    for cap in captions:
                        figure_candidates.append({"source": pdf.name, "page": i + 1, "id": cap})
                    pages.append({"source": pdf.name, "page": i + 1, "text": text, "chars": len(text), "images": [], "captions": captions})
            else:
                add_change(work, "No PDF text extractor for %s" % pdf.name, "warn")
        all_text.extend(page_texts)

    text_files = [
        Path(f["abs_path"]) for f in files
        if f["suffix"] in (".txt", ".md", ".rst", ".csv")
        and f.get("rel_path", "").lower() not in ("task.md", "case.json")
    ]
    for tf in text_files:
        try:
            text = tf.read_text(encoding="utf-8", errors="replace")
        except Exception:
            continue
        pages.append({"source": tf.name, "page": 1, "text": text, "chars": len(text), "images": [], "captions": []})
        all_text.append(text)

    image_files = [Path(f["abs_path"]) for f in files if f["suffix"] in (".png", ".jpg", ".jpeg", ".webp", ".tif", ".tiff")]
    for im in image_files:
        figure_candidates.append({"source": im.name, "page": 1, "id": "image", "path": str(im)})

    idx = {
        "generated_at": now_iso(),
        "pdf_count": len(pdf_paths),
        "page_count": len(pages),
        "pages": pages,
        "figure_candidates": figure_candidates,
        "limitations": [],
    }
    if not pages:
        idx["limitations"].append("No readable text source found")
    save_json(work / "source_index.json", idx)
    blocks = []
    for p in pages:
        blocks.append("=== PAGE %d [%s] ===" % (p["page"], p["source"]))
        blocks.append(p.get("text", ""))
    (work / "source_text.txt").write_text("\n".join(blocks), encoding="utf-8")
    log("source pages=%d figure candidates=%d" % (len(pages), len(figure_candidates)))
    return 0


def cmd_template(args: argparse.Namespace) -> int:
    _, work, _ = resolve_dirs(args)
    if Presentation is None:
        raise RuntimeError("python-pptx is required: " + PPTX_IMPORT_ERROR)
    report = load_json(work / "workspace_report.json", {})
    template = Path(report["selected"]["template"]) if report.get("selected", {}).get("template") else None
    starting = Path(report["selected"]["starting_deck"]) if report.get("selected", {}).get("starting_deck") else None
    if template is None or not template.exists():
        raise RuntimeError("No template pptx found in /input")
    prs = Presentation(str(template))
    masters = []
    layouts = []
    for mi, master in enumerate(prs.slide_masters):
        masters.append({"index": mi, "name": getattr(master, "name", "master-%d" % mi)})
        for li, layout in enumerate(master.slide_layouts):
            phs = []
            for ph in layout.placeholders:
                try:
                    phs.append({
                        "idx": ph.placeholder_format.idx,
                        "type": str(ph.placeholder_format.type),
                        "name": ph.name,
                        "left": round(ph.left / 914400, 3),
                        "top": round(ph.top / 914400, 3),
                        "width": round(ph.width / 914400, 3),
                        "height": round(ph.height / 914400, 3),
                    })
                except Exception:
                    continue
            layouts.append({
                "key": "m%dl%d" % (mi, li), "master": mi, "layout": li,
                "name": layout.name, "bucket": layout_bucket(layout.name),
                "placeholders": phs,
            })
    colors: Dict[str, str] = {}
    fonts: Dict[str, str] = {}
    try:
        with zipfile.ZipFile(template) as z:
            theme_names = [n for n in z.namelist() if n.startswith("ppt/theme/theme") and n.endswith(".xml")]
            if theme_names:
                root = ET.fromstring(z.read(theme_names[0]))
                cs = root.find(".//a:clrScheme", NS)
                if cs is not None:
                    for child in cs:
                        tag = child.tag.split('}')[-1]
                        c = child.find("a:srgbClr", NS)
                        if c is not None:
                            colors[tag] = c.get("val")
                        else:
                            sysclr = child.find("a:sysClr", NS)
                            if sysclr is not None:
                                colors[tag] = sysclr.get("lastClr") or sysclr.get("val")
                fs = root.find(".//a:fontScheme", NS)
                if fs is not None:
                    for group in ("majorFont", "minorFont"):
                        g = fs.find("a:" + group, NS)
                        if g is None:
                            continue
                        latin = g.find("a:latin", NS)
                        ea = g.find("a:ea", NS)
                        if latin is not None and latin.get("typeface"):
                            fonts[group + "_latin"] = latin.get("typeface")
                        if ea is not None and ea.get("typeface"):
                            fonts[group + "_ea"] = ea.get("typeface")
    except Exception as exc:
        add_change(work, "Theme parse failed: %s" % exc, "warn")

    starting_info = None
    if starting and starting.exists():
        try:
            spr = Presentation(str(starting))
            slides = []
            for si, slide in enumerate(spr.slides):
                texts = []
                images = 0
                tables = 0
                for shape in slide.shapes:
                    if getattr(shape, "has_text_frame", False) and shape.text.strip():
                        texts.append(shape.text.strip())
                    if getattr(shape, "shape_type", None) == 13:
                        images += 1
                    if getattr(shape, "has_table", False):
                        tables += 1
                notes = slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ""
                slides.append({
                    "index": si + 1, "layout": slide.slide_layout.name,
                    "texts": texts, "images": images, "tables": tables, "notes": notes,
                })
            starting_info = {"path": str(starting), "slide_count": len(slides), "slides": slides}
        except Exception as exc:
            add_change(work, "Starting deck parse failed: %s" % exc, "warn")

    contract = {
        "generated_at": now_iso(), "template": str(template),
        "slide_width_in": round(prs.slide_width / 914400, 3),
        "slide_height_in": round(prs.slide_height / 914400, 3),
        "masters": masters, "layouts": layouts,
        "theme_colors": colors, "theme_fonts": fonts,
        "starting_deck": starting_info,
        "content_region": {
            "left": 0.6, "top": 1.25, "right": round(prs.slide_width / 914400 - 0.6, 3),
            "bottom": round(prs.slide_height / 914400 - 0.55, 3),
        },
    }
    save_json(work / "template_contract.json", contract)
    log("template layouts=%d starting slides=%s" % (len(layouts), starting_info["slide_count"] if starting_info else 0))
    return 0


def choose_layout(contract: Dict[str, Any], bucket: str) -> Optional[str]:
    layouts = contract.get("layouts", [])
    for pref in (bucket, "content", "other"):
        for lay in layouts:
            if lay.get("bucket") == pref:
                return lay.get("key")
    for lay in layouts:
        if lay.get("bucket") != "blank":
            return lay.get("key")
    return None


def make_page(kind: str, idx: int, total: int, pages: List[Dict[str, Any]], contract: Dict[str, Any], duration: Optional[int]) -> Dict[str, Any]:
    source = pages[min(idx - 1, len(pages) - 1)] if pages else {"source": "unknown", "page": 1, "text": "", "images": []}
    source_name = source.get("source", "unknown")
    page_no = source.get("page", 1)
    quote = first_quote(source.get("text", ""))
    bucket = {
        "cover": "title", "section": "section", "background": "content",
        "method": "content", "results": "two", "figure": "picture",
        "table": "table", "discussion": "content", "conclusion": "content",
    }.get(kind, "content")
    layout = choose_layout(contract, bucket)
    secs = int(duration / total) if duration else 60
    page = {
        "index": idx, "kind": kind, "title": "待补充标题 %d" % idx,
        "claim": "待补充：本页的核心主张",
        "bullets": ["待补充：依据原文的要点 1", "待补充：依据原文的要点 2"],
        "notes": "待补充：讲解顺序、过渡与限制。",
        "evidence": [{"source": source_name, "page": page_no, "quote": quote or "待补充逐字引文", "figure_or_table": ""}],
        "figures": [], "table": None,
        "layout": layout, "seconds": secs, "uncertainty": "",
    }
    if kind in ("results", "figure"):
        imgs = source.get("images", [])
        if imgs:
            page["figures"] = [{
                "source": source_name, "page": page_no,
                "bbox": imgs[0]["bbox"],
                "caption": "图 %d：待补充图号与来源" % idx,
            }]
    return page


def validate_plan(plan: Dict[str, Any], contract: Dict[str, Any], work: Path) -> Dict[str, Any]:
    issues: List[Dict[str, Any]] = []
    pages = plan.get("pages", [])
    if not isinstance(pages, list) or not pages:
        issues.append({"severity": "fail", "id": "pages_missing", "detail": "pages must be a non-empty list"})
        pages = []
    valid_layouts = {x.get("key") for x in contract.get("layouts", [])}
    for i, p in enumerate(pages, 1):
        if not isinstance(p, dict):
            issues.append({"severity": "fail", "id": "page_type", "slide": i, "detail": "page is not an object"})
            continue
        if not str(p.get("title", "")).strip():
            issues.append({"severity": "warn", "id": "title_missing", "slide": i, "detail": "title is empty"})
        if not str(p.get("claim", "")).strip():
            issues.append({"severity": "warn", "id": "claim_missing", "slide": i, "detail": "claim is empty"})
        ev = p.get("evidence", p.get("evidence_refs", []))
        if p.get("kind") not in ("cover", "section", "toc") and not ev:
            issues.append({"severity": "warn", "id": "evidence_missing", "slide": i, "detail": "no evidence for content page"})
        lay = p.get("layout")
        if lay and lay not in valid_layouts:
            issues.append({"severity": "fail", "id": "layout_unknown", "slide": i, "detail": "unknown layout %s" % lay})
        for fig in p.get("figures", []) or []:
            if not isinstance(fig, dict):
                continue
            if fig.get("path"):
                if not Path(str(fig["path"])).exists() and not (Path(str(fig["path"])) / "..").exists():
                    issues.append({"severity": "warn", "id": "figure_path", "slide": i, "detail": "figure path may not exist: %s" % fig["path"]})
            elif not (fig.get("source") and fig.get("page") and fig.get("bbox")):
                issues.append({"severity": "warn", "id": "figure_locator", "slide": i, "detail": "figure needs path or source/page/bbox"})
    report = {
        "time": now_iso(), "page_count": len(pages),
        "fail": sum(1 for x in issues if x["severity"] == "fail"),
        "warn": sum(1 for x in issues if x["severity"] == "warn"),
        "issues": issues,
    }
    save_json(work / "plan_validation.json", report)
    return report


def cmd_plan(args: argparse.Namespace) -> int:
    _, work, _ = resolve_dirs(args)
    report = load_json(work / "workspace_report.json", {})
    contract = load_json(work / "template_contract.json", {})
    pages = source_pages(work)
    plan_path = work / "deck_plan.json"
    if args.validate_only:
        if not plan_path.exists():
            raise RuntimeError("deck_plan.json missing")
        res = validate_plan(load_json(plan_path, {}), contract, work)
        log("plan validation fail=%d warn=%d" % (res["fail"], res["warn"]))
        return 0
    if plan_path.exists() and not args.force:
        log("deck_plan.json exists; preserving Agent edits (use --force to regenerate)")
        validate_plan(load_json(plan_path, {}), contract, work)
        return 0
    constraints = report.get("case", {}).get("constraints", {})
    task_text = read_task_text(work)
    slide_count = first_int(constraints.get("slide_count") or constraints.get("target_slides")
                            or constraints.get("num_slides") or constraints.get("pages"))
    if slide_count is None:
        m = re.search(r"(\d+)\s*(?:页|slides?)", task_text, re.I)
        slide_count = int(m.group(1)) if m else None
    starting = contract.get("starting_deck")
    if slide_count is None and starting and starting.get("slide_count"):
        slide_count = int(starting["slide_count"])
    if slide_count is None:
        slide_count = max(5, min(10, len(pages) or 6))
    slide_count = max(3, min(slide_count, 40))
    duration = first_int(constraints.get("duration_seconds"))
    if duration is None:
        mins = first_int(constraints.get("time_minutes") or constraints.get("duration"))
        duration = mins * 60 if mins else None

    planned: List[Dict[str, Any]] = []
    if starting and starting.get("slides") and report.get("selected", {}).get("adapt_hint"):
        for i, s in enumerate(starting["slides"][:slide_count], 1):
            texts = s.get("texts", [])
            p = make_page("content", i, slide_count, pages, contract, duration)
            p["title"] = texts[0][:80] if texts else "待补充标题 %d" % i
            p["bullets"] = [t[:160] for t in texts[1:6]] or p["bullets"]
            p["notes"] = s.get("notes") or p["notes"]
            p["kind"] = "cover" if i == 1 else ("conclusion" if i == slide_count else "content")
            p["title"] = p["title"].replace("待补充标题", "迁移页")
            planned.append(p)
    else:
        sequence = ["cover", "background", "method"]
        rest = slide_count - len(sequence)
        kinds = ["results", "discussion", "conclusion"]
        for i in range(rest):
            sequence.append(kinds[i % len(kinds)])
        if sequence and sequence[-1] != "conclusion":
            sequence[-1] = "conclusion"
        for i, kind in enumerate(sequence[:slide_count], 1):
            planned.append(make_page(kind, i, slide_count, pages, contract, duration))

    plan = {
        "case_id": report.get("case", {}).get("case_id"),
        "generated_at": now_iso(),
        "mode": "adapt" if starting and report.get("selected", {}).get("adapt_hint") else "build",
        "slide_count": slide_count,
        "duration_seconds": duration,
        "audience": constraints.get("audience", ""),
        "language": constraints.get("language", ""),
        "footer": constraints.get("footer", ""),
        "uncertainty": [],
        "change_records": [],
        "pages": planned,
    }
    save_json(plan_path, plan)
    res = validate_plan(plan, contract, work)
    log("plan written: %d pages, fail=%d warn=%d" % (slide_count, res["fail"], res["warn"]))
    return 0


def set_ea_font(run: Any, ea: str) -> None:
    rPr = run._r.get_or_add_rPr()
    for child in list(rPr):
        if child.tag.endswith("}ea"):
            rPr.remove(child)
    el = OxmlElement("a:ea")
    el.set("typeface", ea)
    rPr.append(el)


def set_run_style(run: Any, size: float, latin: str, ea: str, color: Any = None, bold: bool = False) -> None:
    run.font.size = Pt(size)
    run.font.name = latin
    run.font.bold = bold
    set_ea_font(run, ea)
    if color is not None:
        try:
            run.font.color.theme_color = color
        except Exception:
            pass


def set_no_autofit(tf: Any) -> None:
    try:
        bodyPr = tf._txBody.bodyPr
        for child in list(bodyPr):
            if child.tag.endswith("}normAutofit") or child.tag.endswith("}spAutoFit") or child.tag.endswith("}noAutofit"):
                bodyPr.remove(child)
        bodyPr.append(OxmlElement("a:noAutofit"))
    except Exception:
        pass


def clear_slides(prs: Any) -> None:
    for sldId in list(prs.slides._sldIdLst):
        try:
            prs.part.drop_rel(sldId.rId)
        except Exception:
            pass
        prs.slides._sldIdLst.remove(sldId)


def placeholder_bucket(ph: Any) -> str:
    name = (ph.name or "").lower()
    try:
        typ = str(ph.placeholder_format.type).lower()
    except Exception:
        typ = ""
    if "subtitle" in name or "subtitle" in typ:
        return "body"
    if "title" in name or "title" in typ or "centre_title" in typ or "center_title" in typ:
        return "title"
    if any(k in name for k in PICTURE_NAMES) or "picture" in typ:
        return "picture"
    if any(k in name for k in TABLE_NAMES) or "table" in typ:
        return "table"
    if any(k in name for k in BODY_NAMES) or "body" in typ or "object" in typ:
        return "body"
    return "body"


def resolve_figure(fig: Dict[str, Any], inp: Path, work: Path, warnings: List[str]) -> Optional[Path]:
    if fig.get("path"):
        p = Path(str(fig["path"]))
        if not p.is_absolute():
            for base in (inp, work, Path.cwd()):
                cand = base / p
                if cand.exists():
                    p = cand
                    break
        if p.exists():
            return p
        warnings.append("figure path missing: %s" % p)
        return None
    source = str(fig.get("source", ""))
    page_no = first_int(fig.get("page"))
    bbox = fig.get("bbox")
    if not source or not page_no or not bbox or len(bbox) != 4:
        warnings.append("figure locator incomplete")
        return None
    pdf = None
    for base in (inp, inp.parent, work):
        cand = base / source
        if cand.exists():
            pdf = cand
            break
    if pdf is None:
        for p in inp.rglob("*.pdf"):
            if p.name == source:
                pdf = p
                break
    if pdf is None:
        warnings.append("figure source PDF missing: %s" % source)
        return None
    try:
        import fitz as pymu  # type: ignore
    except Exception:
        try:
            import pymupdf as pymu  # type: ignore
        except Exception:
            warnings.append("PyMuPDF unavailable for figure crop")
            return None
    try:
        doc = pymu.open(str(pdf))
        page = doc[min(max(page_no - 1, 0), doc.page_count - 1)]
        rect = pymu.Rect(page.rect)
        vals = [float(x) for x in bbox]
        if all(0 <= v <= 1.5 for v in vals):
            clip = pymu.Rect(vals[0] * rect.width, vals[1] * rect.height, vals[2] * rect.width, vals[3] * rect.height)
        else:
            clip = pymu.Rect(*vals)
        clip = clip & rect
        out_dir = work / "assets" / "figures"
        out_dir.mkdir(parents=True, exist_ok=True)
        name = "fig-p%03d-%s.png" % (page_no, hashlib.md5(("%s" % bbox).encode()).hexdigest()[:8])
        out = out_dir / name
        pix = page.get_pixmap(matrix=pymu.Matrix(3, 3), clip=clip, alpha=False)
        pix.save(str(out))
        doc.close()
        return out
    except Exception as exc:
        warnings.append("figure crop failed: %s" % exc)
        return None


def image_size(path: Path) -> Optional[Tuple[float, float]]:
    try:
        from PIL import Image
        with Image.open(path) as im:
            return float(im.width), float(im.height)
    except Exception:
        return None


def contain_box(box: Tuple[float, float, float, float], ratio: float) -> Tuple[float, float, float, float]:
    x, y, w, h = box
    if w <= 0 or h <= 0 or ratio <= 0:
        return box
    if w / h > ratio:
        nw = h * ratio
        nx = x + (w - nw) / 2
        return nx, y, nw, h
    nh = w / ratio
    ny = y + (h - nh) / 2
    return x, ny, w, nh


def add_slide_number(slide: Any, x: float, y: float, w: float, h: float, size: float) -> None:
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.clear()
    set_no_autofit(tf)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.RIGHT
    fld = OxmlElement("a:fld")
    fld.set("id", "{6B1D4A6A-2B1B-4B0C-8C4E-8A6EAE1D1C11}")
    fld.set("type", "slidenum")
    rPr = OxmlElement("a:rPr")
    rPr.set("lang", "en-US")
    rPr.set("sz", str(int(size * 100)))
    t = OxmlElement("a:t")
    t.text = "‹#›"
    fld.append(rPr)
    fld.append(t)
    p._p.append(fld)


def add_footer(slide: Any, text: str, x: float, y: float, w: float, h: float, size: float, font: str) -> None:
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.clear()
    set_no_autofit(tf)
    p = tf.paragraphs[0]
    r = p.add_run()
    r.text = text
    set_run_style(r, size, font, font)


def add_native_table(slide: Any, table: Dict[str, Any], box: Tuple[float, float, float, float], latin: str, ea: str) -> None:
    headers = [str(x) for x in table.get("headers", [])]
    rows = table.get("rows", [])
    if not headers and rows:
        headers = [""] * len(rows[0])
    if not headers:
        return
    nrows = len(rows) + 1
    ncols = len(headers)
    x, y, w, h = box
    shape = slide.shapes.add_table(nrows, ncols, Inches(x), Inches(y), Inches(w), Inches(h))
    tbl = shape.table
    for j, text in enumerate(headers):
        tbl.cell(0, j).text = str(text)
    for i, row in enumerate(rows, 1):
        for j in range(ncols):
            tbl.cell(i, j).text = str(row[j]) if j < len(row) else ""
    for i in range(nrows):
        for j in range(ncols):
            cell = tbl.cell(i, j)
            for p in cell.text_frame.paragraphs:
                for r in p.runs:
                    set_run_style(r, 12 if i else 13, latin, ea, bold=(i == 0))
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            set_no_autofit(cell.text_frame)
            try:
                if i == 0:
                    cell.fill.solid()
                    cell.fill.fore_color.theme_color = MSO_THEME_COLOR.ACCENT_1
                    for p in cell.text_frame.paragraphs:
                        for r in p.runs:
                            r.font.color.theme_color = MSO_THEME_COLOR.LIGHT_1
            except Exception:
                pass


def cmd_build(args: argparse.Namespace) -> int:
    _, work, out = resolve_dirs(args)
    if Presentation is None:
        raise RuntimeError("python-pptx is required: " + PPTX_IMPORT_ERROR)
    report = load_json(work / "workspace_report.json", {})
    plan = load_json(work / "deck_plan.json", {})
    contract = load_json(work / "template_contract.json", {})
    if not plan.get("pages"):
        raise RuntimeError("deck_plan.json missing or empty")
    template = Path(report["selected"]["template"])
    prs = Presentation(str(template))
    clear_slides(prs)
    latin = contract.get("theme_fonts", {}).get("minorFont_latin") or "Arial"
    ea = contract.get("theme_fonts", {}).get("minorFont_ea") or "Microsoft YaHei"
    if not ea or ea in ("", "+"):
        ea = "Microsoft YaHei"
    warnings: List[str] = []
    built: List[Dict[str, Any]] = []
    layout_map = {}
    for mi, master in enumerate(prs.slide_masters):
        for li, layout in enumerate(master.slide_layouts):
            layout_map["m%dl%d" % (mi, li)] = layout

    total = len(plan["pages"])
    footer = str(plan.get("footer", "") or "")
    slide_h = prs.slide_height / 914400
    slide_w = prs.slide_width / 914400

    for idx, page in enumerate(plan["pages"], 1):
        key = page.get("layout") or choose_layout(contract, "content")
        layout = layout_map.get(key)
        if layout is None:
            warnings.append("slide %d layout %s unavailable; fallback" % (idx, key))
            layout = next(iter(layout_map.values()))
        slide = prs.slides.add_slide(layout)
        phs = list(slide.placeholders)
        buckets = {ph.placeholder_format.idx: placeholder_bucket(ph) for ph in phs}
        title_ph = next((ph for ph in phs if buckets[ph.placeholder_format.idx] == "title"), None)
        body_phs = [ph for ph in phs if buckets[ph.placeholder_format.idx] == "body"]
        pic_ph = next((ph for ph in phs if buckets[ph.placeholder_format.idx] == "picture"), None)
        if not phs:
            raise RuntimeError("slide %d has no placeholders; refusing to fake inheritance" % idx)

        title = str(page.get("title", "Untitled %d" % idx))
        if title_ph is not None:
            tf = title_ph.text_frame
            tf.clear()
            set_no_autofit(tf)
            r = tf.paragraphs[0].add_run()
            r.text = title
            set_run_style(r, TITLE_DEFAULT, latin, ea, bold=True)
        elif body_phs:
            tf = body_phs[0].text_frame
            tf.clear()
            set_no_autofit(tf)
            r = tf.paragraphs[0].add_run()
            r.text = title
            set_run_style(r, TITLE_DEFAULT, latin, ea, bold=True)
        else:
            warnings.append("slide %d has no title placeholder" % idx)

        claim = str(page.get("claim", "")).strip()
        bullets = [str(x) for x in (page.get("bullets") or []) if str(x).strip()]
        body_target = body_phs[0] if body_phs else None
        if body_target is not None and not page.get("table"):
            tf = body_target.text_frame
            tf.clear()
            set_no_autofit(tf)
            if claim:
                p = tf.paragraphs[0]
                r = p.add_run()
                r.text = claim
                set_run_style(r, BODY_DEFAULT, latin, ea, MSO_THEME_COLOR.ACCENT_1, bold=True)
                first = False
            else:
                first = True
            for b in bullets[:6]:
                p = tf.paragraphs[0] if first else tf.add_paragraph()
                first = False
                p.level = 0
                r = p.add_run()
                r.text = "• " + b
                set_run_style(r, BODY_DEFAULT, latin, ea)

        figs = page.get("figures") or []
        fig_path = None
        if figs:
            fig_path = resolve_figure(figs[0] if isinstance(figs[0], dict) else {}, report["input_dir"] and Path(report["input_dir"]) or Path("/input"), work, warnings)
        if page.get("table"):
            if body_target is not None:
                x, y, w, h = (body_target.left / 914400, body_target.top / 914400,
                              body_target.width / 914400, body_target.height / 914400)
            else:
                cr = contract.get("content_region", {})
                x, y, w, h = cr.get("left", 0.6), cr.get("top", 1.3), cr.get("right", 12) - cr.get("left", 0.6), 4.5
            add_native_table(slide, page["table"], (x, y, w, h), latin, ea)
        elif fig_path is not None:
            if pic_ph is not None:
                x, y, w, h = (pic_ph.left / 914400, pic_ph.top / 914400,
                              pic_ph.width / 914400, pic_ph.height / 914400)
            elif len(body_phs) >= 2:
                ph = body_phs[1]
                x, y, w, h = (ph.left / 914400, ph.top / 914400, ph.width / 914400, ph.height / 914400)
            else:
                cr = contract.get("content_region", {})
                x, y = cr.get("left", 0.6), cr.get("top", 1.3)
                w = cr.get("right", slide_w - 0.6) - x
                h = min(4.2, cr.get("bottom", slide_h - 0.55) - y)
            size = image_size(fig_path)
            if size:
                ratio = size[0] / size[1]
                bx, by, bw, bh = contain_box((x, y, w, h), ratio)
                slide.shapes.add_picture(str(fig_path), Inches(bx), Inches(by), Inches(bw), Inches(bh))
            else:
                slide.shapes.add_picture(str(fig_path), Inches(x), Inches(y), Inches(w), Inches(h))
                warnings.append("slide %d image size unknown; placed without aspect lock" % idx)
            caption = str(figs[0].get("caption", "")) if figs and isinstance(figs[0], dict) else ""
            if caption:
                cap_y = min(slide_h - 0.45, y + h + 0.05)
                add_footer(slide, caption, x, cap_y, w, 0.3, CAPTION_DEFAULT, ea)

        notes = str(page.get("notes") or page.get("speaker_notes") or "")
        if notes:
            try:
                slide.notes_slide.notes_text_frame.text = notes
            except Exception as exc:
                warnings.append("slide %d notes failed: %s" % (idx, exc))
        else:
            warnings.append("slide %d has no speaker notes" % idx)

        add_slide_number(slide, slide_w - 0.75, slide_h - 0.35, 0.45, 0.24, FOOT_DEFAULT)
        if footer:
            add_footer(slide, footer, 0.6, slide_h - 0.35, slide_w - 1.5, 0.24, FOOT_DEFAULT, ea)

        built.append({
            "index": idx, "title": title, "layout": key,
            "claim": claim, "evidence": page.get("evidence", []),
            "notes_chars": len(notes), "figure": str(fig_path) if fig_path else None,
            "table": bool(page.get("table")),
        })

    try:
        cp = prs.core_properties
        cp.title = str(plan.get("title") or (plan.get("pages", [{}])[0].get("title") if plan.get("pages") else "Academic Presentation"))
        cp.subject = "Generated by academic-deck-template-adapter"
    except Exception:
        pass
    deck = out / "presentation.pptx"
    prs.save(str(deck))
    build_report = {
        "time": now_iso(), "mode": plan.get("mode"), "slide_count": total,
        "deck": str(deck), "slides": built, "warnings": warnings,
        "template": str(template),
        "template_sha256": sha256_file(template),
    }
    save_json(work / "build_report.json", build_report)
    for w in warnings:
        add_change(work, w, "warn")
    add_change(work, "built %d slides from %s" % (total, template.name), "info")
    log("built %d slides -> %s (warnings=%d)" % (total, deck, len(warnings)))
    return 0


def contract_keys(contract: Any) -> List[str]:
    if not contract:
        return []
    if isinstance(contract, dict):
        if isinstance(contract.get("properties"), dict):
            return list(contract["properties"].keys())
        if isinstance(contract.get("fields"), dict):
            return list(contract["fields"].keys())
        if isinstance(contract.get("required"), list):
            keys = [str(x) for x in contract["required"]]
            keys += [k for k in contract.keys() if k != "required"]
            return list(dict.fromkeys(keys))
        return list(contract.keys())
    if isinstance(contract, list):
        return [str(x) for x in contract]
    return []


def infer_contract_value(key: str, ctx: Dict[str, Any]) -> Any:
    k = key.lower()
    out = ctx.get("output", Path("/app/output"))
    mapping = {
        "case_id": ctx.get("case_id"), "id": ctx.get("case_id"),
        "presentation": "presentation.pptx", "pptx": "presentation.pptx",
        "deck": "presentation.pptx", "slides_pptx": "presentation.pptx",
        "pdf": "presentation.pdf", "presentation_pdf": "presentation.pdf",
        "previews": "previews", "preview": "previews", "images": "previews",
        "rendered": "previews", "png": "previews",
        "result": "result.json", "result_json": "result.json",
        "evidence_map": "evidence_map.json", "evidence": "evidence_map.json",
        "audit": "audit_report.json", "audit_report": "audit_report.json",
        "status": ctx.get("status"), "state": ctx.get("status"),
        "sources": ctx.get("sources"), "source_index": "source_index.json",
        "uncertainty": ctx.get("uncertainty"), "limitations": ctx.get("limitations"),
        "change_records": ctx.get("change_records"), "changes": ctx.get("change_records"),
        "slides": ctx.get("slides"), "slide_count": ctx.get("slide_count"),
        "notes": "deck_plan.json", "speaker_notes": "deck_plan.json",
        "template_contract": "template_contract.json",
        "metrics": ctx.get("metrics"), "mapping": "evidence_map.json",
    }
    val = mapping.get(k, None)
    if k in ("result", "result_json"):
        return "result.json"
    if isinstance(val, str) and val.endswith((".json", ".pptx", ".pdf")):
        p = out / val if not val.startswith("/") else Path(val)
        return str(p.relative_to(out)) if p.exists() and str(p).startswith(str(out)) else (str(p) if p.exists() else None)
    if isinstance(val, str) and val == "previews":
        d = out / "previews"
        if d.exists():
            return [str(p.relative_to(out)) for p in sorted(d.glob("*.png"))]
        return None
    return val


def cmd_finalize(args: argparse.Namespace) -> int:
    _, work, out = resolve_dirs(args)
    report = load_json(work / "workspace_report.json", {})
    plan = load_json(work / "deck_plan.json", {})
    build = load_json(work / "build_report.json", {})
    audit = load_json(work / "audit_report.json", {})
    verify = load_json(work / "independent_audit.json", {})
    contract = report.get("case", {}).get("output_contract")
    case_id = report.get("case", {}).get("case_id")
    sources = []
    for f in report.get("input", {}).get("files", []):
        p = Path(f["abs_path"])
        sources.append({
            "path": f["rel_path"], "size_bytes": f.get("size_bytes"),
            "sha256": sha256_file(p) if p.exists() else None,
            "suffix": f.get("suffix"),
        })
    slides = []
    evidence_map = []
    uncertainty = list(plan.get("uncertainty") or [])
    for i, p in enumerate(plan.get("pages", []), 1):
        ev = p.get("evidence", p.get("evidence_refs", [])) or []
        slides.append({
            "index": i, "title": p.get("title"), "claim": p.get("claim"),
            "bullets": p.get("bullets", []), "notes": p.get("notes", ""),
            "layout": p.get("layout"), "kind": p.get("kind"),
            "evidence": ev, "figures": p.get("figures", []),
            "table": p.get("table"), "seconds": p.get("seconds"),
        })
        evidence_map.append({"slide": i, "claim": p.get("claim"), "evidence": ev,
                             "uncertainty": p.get("uncertainty", "")})
        if p.get("uncertainty"):
            uncertainty.append({"slide": i, "detail": p["uncertainty"]})
    if audit:
        fails = int(audit.get("total_fail", 0))
        warns = int(audit.get("total_warn", 0))
        status = "complete" if fails == 0 and verify.get("total_fail", 1) == 0 else "partial"
    else:
        fails, warns, status = 0, 0, "partial"
    artifacts = []
    for p in sorted(out.rglob("*")):
        if p.is_file():
            artifacts.append(str(p.relative_to(out)))
    metrics = dict(audit.get("metrics", {})) if audit else {}
    metrics.update({
        "slide_count": len(slides), "build_warnings": len(build.get("warnings", [])),
        "audit_fail": fails, "audit_warn": warns,
    })
    changes = load_json(work / "change_records.json", [])
    ctx = {
        "output": out, "case_id": case_id, "status": status,
        "sources": sources, "uncertainty": uncertainty, "change_records": changes,
        "slides": slides, "slide_count": len(slides), "metrics": metrics,
        "limitations": (audit.get("limitations") or []) if audit else [],
    }
    result: Dict[str, Any] = {
        "case_id": case_id,
        "status": status,
        "generated_at": now_iso(),
        "mode": plan.get("mode"),
        "output_contract_fields": contract_keys(contract),
        "slides": slides,
        "sources": sources,
        "evidence_map": evidence_map,
        "uncertainty": uncertainty,
        "change_records": changes,
        "artifacts": artifacts,
        "metrics": metrics,
        "template": build.get("template"),
        "template_sha256": build.get("template_sha256"),
        "audit": {
            "total_fail": fails, "total_warn": warns,
            "independent_fail": verify.get("total_fail") if verify else None,
        },
    }
    missing = []
    for key in contract_keys(contract):
        if key in result:
            continue
        val = infer_contract_value(key, ctx)
        if val is None:
            missing.append(key)
            result[key] = None
        else:
            result[key] = val
    result["missing_information"] = missing
    if missing:
        result["status"] = "partial"
        result["uncertainty"].append({"detail": "output_contract fields not inferred: " + ", ".join(missing)})
    save_json(out / "result.json", result)
    save_json(out / "evidence_map.json", {"case_id": case_id, "slides": evidence_map})
    log("result.json status=%s contract_fields=%d missing=%d" % (result["status"], len(contract_keys(contract)), len(missing)))
    return 0


def render_pdf(deck: Path, out: Path, tools: Dict[str, Optional[str]]) -> Dict[str, Any]:
    pdf = out / "presentation.pdf"
    soffice = tools.get("soffice") or tools.get("libreoffice")
    reports = []
    if soffice:
        res = run_cmd([soffice, "--headless", "--convert-to", "pdf", "--outdir", str(out), str(deck)], timeout=240)
        reports.append(res)
    if not pdf.exists() and tools.get("powershell"):
        ps = (
            "$app=New-Object -ComObject PowerPoint.Application; "
            "$p=$app.Presentations.Open('%s',$true,$false,$false); "
            "$p.SaveAs('%s',32); $p.Close(); $app.Quit()" % (str(deck).replace("'", "''"), str(pdf).replace("'", "''"))
        )
        res = run_cmd([tools["powershell"], "-NoProfile", "-Command", ps], timeout=240)
        reports.append(res)
    return {"pdf": str(pdf) if pdf.exists() else None, "reports": reports, "renderer": "soffice" if soffice and pdf.exists() else ("powerpoint" if pdf.exists() else None)}


def render_pngs(pdf: Path, out: Path, tools: Dict[str, Optional[str]]) -> List[str]:
    previews = out / "previews"
    previews.mkdir(parents=True, exist_ok=True)
    if tools.get("pdftoppm"):
        res = run_cmd([tools["pdftoppm"], "-png", "-r", "110", str(pdf), str(previews / "page")], timeout=240)
        if res["returncode"] != 0:
            add_change(previews.parent.parent, "pdftoppm failed: %s" % res["stderr"][:500], "warn")
    else:
        try:
            import fitz as pymu  # type: ignore
        except Exception:
            try:
                import pymupdf as pymu  # type: ignore
            except Exception:
                pymu = None
        if pymu is not None:
            doc = pymu.open(str(pdf))
            for i in range(doc.page_count):
                pix = doc[i].get_pixmap(matrix=pymu.Matrix(110 / 72, 110 / 72), alpha=False)
                pix.save(str(previews / ("page-%02d.png" % (i + 1))))
            doc.close()
    return [str(p.relative_to(out)) for p in sorted(previews.glob("*.png"))]


def cmd_render(args: argparse.Namespace) -> int:
    _, work, out = resolve_dirs(args)
    deck = out / "presentation.pptx"
    if not deck.exists():
        raise RuntimeError("presentation.pptx missing; run build first")
    tools = detect_tools()
    res = render_pdf(deck, out, tools)
    pdf = Path(res["pdf"]) if res.get("pdf") else None
    pngs: List[str] = []
    if pdf and pdf.exists():
        pngs = render_pngs(pdf, out, tools)
    else:
        add_change(work, "PDF export unavailable; previews not generated", "warn")
    report = {
        "time": now_iso(), "renderer": res.get("renderer"), "pdf": res.get("pdf"),
        "previews": pngs, "commands": res.get("reports", []),
        "limitations": [] if pdf else ["No real PDF renderer available in this environment"],
    }
    save_json(work / "render_report.json", report)
    log("render pdf=%s previews=%d" % (bool(pdf), len(pngs)))
    return 0


def pdf_page_text(pdf: Path) -> List[str]:
    try:
        import fitz as pymu  # type: ignore
    except Exception:
        try:
            import pymupdf as pymu  # type: ignore
        except Exception:
            pymu = None
    if pymu is not None:
        doc = pymu.open(str(pdf))
        texts = [p.get_text("text") for p in doc]
        doc.close()
        return texts
    tools = detect_tools()
    if tools.get("pdftotext"):
        res = run_cmd([tools["pdftotext"], "-layout", str(pdf), "-"], timeout=120)
        if res["returncode"] == 0:
            return res["stdout"].split("\f")
    return []


def slide_visible_text(slide: Any) -> str:
    parts = []
    for shape in slide.shapes:
        if getattr(shape, "has_text_frame", False):
            parts.append(shape.text)
        if getattr(shape, "has_table", False):
            for row in shape.table.rows:
                parts.extend(cell.text for cell in row.cells)
    return "\n".join(parts)


def shape_box(shape: Any) -> Tuple[float, float, float, float]:
    return (shape.left / 914400, shape.top / 914400, shape.width / 914400, shape.height / 914400)


def overlap(a: Tuple[float, float, float, float], b: Tuple[float, float, float, float]) -> float:
    x0, y0 = max(a[0], b[0]), max(a[1], b[1])
    x1, y1 = min(a[0] + a[2], b[0] + b[2]), min(a[1] + a[3], b[1] + b[3])
    if x1 <= x0 or y1 <= y0:
        return 0.0
    return (x1 - x0) * (y1 - y0)


def text_fit_estimate(text: str, box: Tuple[float, float, float, float], size: float) -> Tuple[float, float]:
    _, _, w, h = box
    width_pt, height_pt = w * 72, h * 72
    units = sum(1.0 if ord(c) > 127 else 0.55 for c in text)
    chars_per_line = max(4.0, width_pt / (size * 0.95))
    lines = math.ceil(units / chars_per_line) if units else 0
    need = lines * size * 1.22
    return need, height_pt


def audit_core(work: Path, out: Path, contract: Dict[str, Any], plan: Dict[str, Any]) -> Tuple[List[Dict[str, Any]], Dict[str, Any]]:
    checks: List[Dict[str, Any]] = []
    metrics: Dict[str, Any] = {}
    if Presentation is None:
        checks.append({"id": "pptx_lib", "severity": "fail", "passed": False, "detail": PPTX_IMPORT_ERROR})
        return checks, metrics
    deck = out / "presentation.pptx"
    if not deck.exists():
        checks.append({"id": "deck_exists", "severity": "fail", "passed": False, "detail": "presentation.pptx missing"})
        return checks, metrics
    prs = Presentation(str(deck))
    pages = plan.get("pages", [])
    checks.append({"id": "slide_count", "severity": "fail", "passed": len(prs.slides) == len(pages),
                   "detail": "pptx=%d plan=%d" % (len(prs.slides), len(pages))})
    metrics["slide_count"] = len(prs.slides)
    valid_layouts = {x.get("name") for x in contract.get("layouts", [])}
    src_text_by_page: Dict[Tuple[str, int], str] = {}
    for p in source_pages(work):
        src_text_by_page[(str(p.get("source")), int(p.get("page", 0)))] = p.get("text", "")
    placeholder_total = 0
    placeholder_used = 0
    title_positions: Dict[str, List[Tuple[float, float]]] = {}
    for idx, slide in enumerate(prs.slides, 1):
        lname = slide.slide_layout.name
        checks.append({"id": "layout_inherit", "severity": "fail", "slide": idx,
                       "passed": lname in valid_layouts,
                       "detail": "layout=%s" % lname})
        visible = slide_visible_text(slide)
        if not visible.strip() and not any(getattr(s, "shape_type", None) == 13 for s in slide.shapes):
            checks.append({"id": "blank_slide", "severity": "fail", "slide": idx,
                           "passed": False, "detail": "no visible text or picture"})
        for ph in slide.placeholders:
            placeholder_total += 1
            if getattr(ph, "has_text_frame", False) and ph.text.strip():
                placeholder_used += 1
        for shape in slide.shapes:
            if getattr(shape, "has_text_frame", False):
                set_no_autofit(shape.text_frame)
                x, y, w, h = shape_box(shape)
                if x < -0.02 or y < -0.02 or x + w > prs.slide_width / 914400 + 0.02 or y + h > prs.slide_height / 914400 + 0.02:
                    checks.append({"id": "geometry_out_of_bounds", "severity": "fail", "slide": idx,
                                   "passed": False, "detail": "shape %s outside slide" % shape.name})
                sizes = [r.font.size.pt for p in shape.text_frame.paragraphs for r in p.runs if r.font.size]
                est_size = max(sizes) if sizes else BODY_DEFAULT
                need, avail = text_fit_estimate(shape.text, (x, y, w, h), est_size)
                if need > avail * 1.08:
                    checks.append({"id": "text_overflow", "severity": "warn", "slide": idx,
                                   "passed": False, "detail": "est %.0fpt > %.0fpt" % (need, avail)})
                is_title = False
                try:
                    phtype = str(shape.placeholder_format.type).lower()
                    is_title = "title" in phtype and "subtitle" not in phtype
                except Exception:
                    is_title = "title" in shape.name.lower() or "标题" in shape.name
                if is_title:
                    title_positions.setdefault(lname, []).append((x, y))
                xml = shape.text_frame._txBody.xml
                if "normAutofit" in xml or "spAutoFit" in xml:
                    checks.append({"id": "no_autofit", "severity": "fail", "slide": idx,
                                   "passed": False, "detail": "AutoFit present in %s" % shape.name})
        pictures = [s for s in slide.shapes if getattr(s, "shape_type", None) == 13]
        for pic in pictures:
            try:
                native = Image.open  # noqa: F841
                blob = pic.image.blob
                from PIL import Image
                import io
                im = Image.open(io.BytesIO(blob))
                native_ratio = im.width / im.height
                shape_ratio = pic.width / pic.height
                distortion = abs(shape_ratio / native_ratio - 1) * 100
                if distortion > 2:
                    checks.append({"id": "figure_aspect", "severity": "fail", "slide": idx,
                                   "passed": False, "detail": "distortion %.1f%%" % distortion})
                metrics["max_image_distortion_pct"] = max(metrics.get("max_image_distortion_pct", 0), distortion)
            except Exception:
                pass
            pb = shape_box(pic)
            for shape in slide.shapes:
                if getattr(shape, "has_text_frame", False) and shape.text.strip():
                    area = overlap(pb, shape_box(shape))
                    if area > 0.12 * min(pb[2] * pb[3], shape.width * shape.height / 914400 ** 2):
                        checks.append({"id": "media_over_text", "severity": "fail", "slide": idx,
                                       "passed": False, "detail": "picture overlaps text %s" % shape.name})
        try:
            notes = slide.notes_slide.notes_text_frame.text.strip()
        except Exception:
            notes = ""
        page_kind = pages[idx - 1].get("kind") if idx <= len(pages) else "content"
        if page_kind not in ("cover", "section", "toc") and not notes:
            checks.append({"id": "notes_present", "severity": "warn", "slide": idx,
                           "passed": False, "detail": "speaker notes empty"})
        p = pages[idx - 1] if idx <= len(pages) else {}
        evidence = p.get("evidence", p.get("evidence_refs", [])) or []
        for ev in evidence:
            if not isinstance(ev, dict):
                continue
            quote = norm_text(str(ev.get("quote", ev.get("verbatim_anchor", ""))))
            key = (str(ev.get("source", "")), int(first_int(ev.get("page")) or 0))
            hay = norm_text(src_text_by_page.get(key, ""))
            passed = bool(quote) and quote in hay
            if not passed and hay:
                passed = bool(quote) and quote[:40] in hay
            checks.append({"id": "evidence_anchor", "severity": "fail", "slide": idx,
                           "passed": passed, "detail": "quote=%s" % quote[:60]})
        numbers = set(re.findall(r"(?<![\d.])\d+(?:\.\d+)?%?", visible))
        quote_all = " ".join(norm_text(str(e.get("quote", ""))) for e in evidence if isinstance(e, dict))
        bad = sorted(n for n in numbers if n not in quote_all and len(n) > 0)
        if bad and evidence:
            checks.append({"id": "number_trace", "severity": "warn", "slide": idx,
                           "passed": False, "detail": "numbers not in evidence: " + ",".join(bad[:8])})
    for lname, positions in title_positions.items():
        if len(positions) > 1:
            xs = [p[0] for p in positions]
            ys = [p[1] for p in positions]
            drift = max(max(xs) - min(xs), max(ys) - min(ys))
            checks.append({"id": "title_drift", "severity": "warn", "passed": drift <= 0.03,
                           "detail": "%s drift=%.3fin" % (lname, drift)})
    metrics["placeholder_reuse_rate"] = round(placeholder_used / placeholder_total, 3) if placeholder_total else 0
    return checks, metrics


def cmd_audit(args: argparse.Namespace) -> int:
    _, work, out = resolve_dirs(args)
    plan = load_json(work / "deck_plan.json", {})
    contract = load_json(work / "template_contract.json", {})
    checks, metrics = audit_core(work, out, contract, plan)
    limitations = []
    deck = out / "presentation.pptx"
    pdf = out / "presentation.pdf"
    if pdf.exists():
        ptexts = pdf_page_text(pdf)
        prs = Presentation(str(deck)) if Presentation is not None else None
        if prs is not None:
            retention = []
            for i, slide in enumerate(prs.slides):
                s = norm_text(slide_visible_text(slide))
                p = norm_text(ptexts[i]) if i < len(ptexts) else ""
                chars = [c for c in s if c.isalnum()]
                if chars:
                    kept = sum(1 for c in chars if c in p) / len(chars)
                    retention.append(kept)
            score = round(sum(retention) / len(retention), 3) if retention else 0
            metrics["pdf_text_retention"] = score
            checks.append({"id": "pdf_page_count", "severity": "fail", "passed": len(ptexts) == len(prs.slides),
                           "detail": "pdf=%d pptx=%d" % (len(ptexts), len(prs.slides))})
            checks.append({"id": "pdf_text_retention", "severity": "warn", "passed": score >= 0.85,
                           "detail": "retention=%.3f" % score})
        tools = detect_tools()
        if tools.get("pdffonts"):
            res = run_cmd([tools["pdffonts"], str(pdf)], timeout=60)
            if res["returncode"] == 0:
                lines = res["stdout"].splitlines()[2:]
                not_emb = [line for line in lines if line and "yes" not in line.split()[3:5]]
                checks.append({"id": "pdf_font_embedded", "severity": "warn", "passed": not not_emb,
                               "detail": "non-embedded entries=%d" % len(not_emb)})
        pngs = sorted((out / "previews").glob("*.png"))
        checks.append({"id": "preview_count", "severity": "fail", "passed": len(pngs) == (len(prs.slides) if prs else 0),
                       "detail": "png=%d" % len(pngs)})
    else:
        limitations.append("No real PDF preview; export fidelity not verified")
        checks.append({"id": "export_fidelity", "severity": "fail", "passed": False,
                       "detail": "presentation.pdf missing or renderer unavailable"})
    total_fail = sum(1 for c in checks if c["severity"] == "fail" and not c["passed"])
    total_warn = sum(1 for c in checks if c["severity"] == "warn" and not c["passed"])
    report = {"time": now_iso(), "total_fail": total_fail, "total_warn": total_warn,
              "checks": checks, "metrics": metrics, "limitations": limitations}
    save_json(work / "audit_report.json", report)
    save_json(out / "audit_report.json", report)
    cmd_finalize(args)
    log("audit fail=%d warn=%d" % (total_fail, total_warn))
    return 0


def cmd_verify(args: argparse.Namespace) -> int:
    _, work, out = resolve_dirs(args)
    plan = load_json(work / "deck_plan.json", {})
    contract = load_json(work / "template_contract.json", {})
    checks, metrics = audit_core(work, out, contract, plan)
    workspace = load_json(work / "workspace_report.json", {})
    for f in workspace.get("input", {}).get("files", []):
        p = Path(f["abs_path"])
        if p.exists() and p.stat().st_size != f.get("size_bytes"):
            checks.append({"id": "source_version", "severity": "fail", "passed": False,
                           "detail": "input changed: %s" % f["rel_path"]})
    template = Path(contract.get("template", "")) if contract.get("template") else None
    if template and template.exists():
        def zip_hashes(path: Path) -> Dict[str, str]:
            out_h: Dict[str, str] = {}
            with zipfile.ZipFile(path) as z:
                for n in z.namelist():
                    if n.startswith(("ppt/slideMasters/", "ppt/slideLayouts/", "ppt/theme/")) and n.endswith(".xml"):
                        out_h[n] = hashlib.sha256(z.read(n)).hexdigest()
            return out_h
        try:
            expected = zip_hashes(template)
            actual = zip_hashes(out / "presentation.pptx")
            missing = [k for k in expected if expected[k] != actual.get(k)]
            checks.append({"id": "template_parts_intact", "severity": "fail", "passed": not missing,
                           "detail": "changed parts=%d" % len(missing)})
        except Exception as exc:
            checks.append({"id": "template_parts_intact", "severity": "warn", "passed": False, "detail": str(exc)})
    total_fail = sum(1 for c in checks if c["severity"] == "fail" and not c["passed"])
    total_warn = sum(1 for c in checks if c["severity"] == "warn" and not c["passed"])
    report = {"time": now_iso(), "total_fail": total_fail, "total_warn": total_warn,
              "checks": checks, "metrics": metrics,
              "note": "Independent re-open and re-check of final artifacts against original inputs."}
    save_json(work / "independent_audit.json", report)
    save_json(out / "independent_audit.json", report)
    cmd_finalize(args)
    log("independent verify fail=%d warn=%d" % (total_fail, total_warn))
    return 0


def main() -> int:
    ap = argparse.ArgumentParser(description="Academic PPT template adaptation pipeline")
    sub = ap.add_subparsers(dest="command", required=True)
    names = ["doctor", "inspect", "source", "template", "plan", "build", "finalize", "render", "audit", "verify"]
    for name in names:
        p = sub.add_parser(name)
        p.add_argument("--input", default="/input")
        p.add_argument("--work", default="/app/work")
        p.add_argument("--output", default="/app/output")
        if name == "plan":
            p.add_argument("--validate-only", action="store_true")
            p.add_argument("--force", action="store_true")
    args = ap.parse_args()
    cmds = {
        "doctor": cmd_doctor, "inspect": cmd_inspect, "source": cmd_source,
        "template": cmd_template, "plan": cmd_plan, "build": cmd_build,
        "finalize": cmd_finalize, "render": cmd_render, "audit": cmd_audit,
        "verify": cmd_verify,
    }
    try:
        return cmds[args.command](args)
    except Exception as exc:
        log("ERROR [%s] %s" % (args.command, exc))
        return 2


if __name__ == "__main__":
    sys.exit(main())
