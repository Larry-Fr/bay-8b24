#!/usr/bin/env python3
"""Unified case/workorder/resources intake, dual PDF extraction, captions, CSV/XLSX and PDF cropping."""
from __future__ import annotations

import csv
import importlib.util
import json
import re
import shutil
import subprocess
import unicodedata
import zipfile
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET

CAP_EN = re.compile(r"(?i)\b((?:Fig(?:ure)?|Table|Supplementary\s+(?:Fig(?:ure)?|Table))\s*\.?\s*[A-Za-z]?\d+[a-z]?)\b")
CAP_ZH = re.compile(r"((?:附图|附表|图|表)\s*[A-Za-z]?\d+(?:[-–—.]\d+)?[a-zA-Z]?)")
NUM_PAT = re.compile(r"(?<![A-Za-z0-9_])([+-]?\d+(?:,\d{3})*(?:\.\d+)?(?:\s*(?:%|‰|pp|ms|s|min|h|Hz|kHz|MHz|mV|V|mA|A|W|kW|MW|GW|TWh|GWh|nm|μm|um|mm|cm|m|km|mg|g|kg|°C|℃|K|Pa|kPa|MPa|GPa|mol|mM|μM|FLOPs|BLEU|dB))?)")
TPL_HINT = re.compile(r"(?i)(template|master|theme|style|brand|layout|母版|模板|版式|汇报模板|院系|部门汇报|seminar)")
DECK_HINT = re.compile(r"(?i)(start|draft|old|legacy|source|initial|original|work|工作稿|旧稿|原稿|初稿)")


def read_json(path: Path) -> Any:
    return json.loads(path.read_text(encoding="utf-8-sig"))


def probe_environment(input_dir: Path) -> dict[str, Any]:
    """Probe Python modules, CLI tools, and environment/resources.yaml safely (no secrets)."""
    mods = ["pptx", "PIL", "lxml", "pymupdf", "fitz", "pypdf", "pdfplumber", "openpyxl"]
    tools = ["soffice", "libreoffice", "pdftoppm", "pdftotext", "pdfinfo", "pdffonts", "pdfimages", "fc-match", "tesseract"]
    env_info: dict[str, Any] = {
        "modules": {m: bool(importlib.util.find_spec(m)) for m in mods},
        "tools": {t: shutil.which(t) for t in tools},
        "resources_yaml": None,
        "renderer_templates": [],
    }
    candidates = [
        input_dir / "environment" / "resources.yaml",
        input_dir.parent / "environment" / "resources.yaml",
        Path("/app/environment/resources.yaml"),
        Path("/environment/resources.yaml"),
        Path("environment/resources.yaml"),
    ]
    for cand in candidates:
        if cand.is_file():
            txt = cand.read_text(encoding="utf-8", errors="replace")
            env_info["resources_yaml"] = str(cand)
            safe_lines = []
            for ln in txt.splitlines():
                if re.search(r"(?i)(api[_-]?key|token|secret|password)\s*[:=]", ln):
                    k = ln.split(":", 1)[0].split("=", 1)[0].strip()
                    safe_lines.append(f"{k}: [REDACTED_KEY_ONLY]")
                else:
                    safe_lines.append(ln)
                    if any(tok in ln.lower() for tok in ("office-renderer", "soffice", "libreoffice", "{in}", "{out}")):
                        env_info["renderer_templates"].append(ln.strip())
            env_info["resources_excerpt"] = "\n".join(safe_lines[:60])
            break
    return env_info


def _parse_int(val: Any) -> int | None:
    if isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return int(val)
    if isinstance(val, str):
        m = re.search(r"\d+", val)
        return int(m.group(0)) if m else None
    return None


def _parse_duration_seconds(obj: dict[str, Any], task_text: str) -> int | None:
    for k in ("duration_seconds", "budget_seconds", "talk_seconds", "time_limit_seconds"):
        if k in obj and _parse_int(obj[k]):
            return _parse_int(obj[k])
    for k in ("duration_minutes", "talk_minutes", "duration_min", "time_minutes", "duration"):
        if k in obj:
            v = obj[k]
            if isinstance(v, (int, float)):
                return int(v * 60) if v <= 120 else int(v)
            if isinstance(v, str):
                m_s = re.search(r"(\d+)\s*(?:s|sec|seconds|秒)", v, re.I)
                m_m = re.search(r"(\d+)\s*(?:m|min|minutes|分钟|分)", v, re.I)
                if m_s:
                    return int(m_s.group(1))
                if m_m:
                    return int(m_m.group(1)) * 60
    m_s = re.search(r"(?:总时长|时长|时间|duration)[^\d\n]{0,12}(\d+)\s*(?:秒|seconds?|s\b)", task_text, re.I)
    if m_s:
        return int(m_s.group(1))
    m_m = re.search(r"(?:总时长|时长|汇报时间|duration)[^\d\n]{0,12}(\d+)\s*(?:分钟|min(?:utes?)?)", task_text, re.I)
    if m_m:
        return int(m_m.group(1)) * 60
    return None


def parse_case_and_workorders(input_dir: Path) -> dict[str, Any]:
    """Read case.json, task.md, and any external workorders/material.json with constraint provenance."""
    case_path = input_dir / "case.json"
    case = read_json(case_path) if case_path.is_file() else {}
    task_path = input_dir / "task.md"
    task_text = task_path.read_text(encoding="utf-8", errors="replace") if task_path.is_file() else ""

    workorders: list[dict[str, Any]] = []
    for p in sorted(input_dir.rglob("*.json")):
        if p.name == "case.json":
            continue
        low = p.name.lower()
        if any(k in low for k in ("workorder", "brief", "material", "spec", "contract", "manifest")):
            try:
                workorders.append({"path": p.relative_to(input_dir).as_posix(), "data": read_json(p)})
            except Exception:
                pass

    merged: dict[str, Any] = {}
    if isinstance(case, dict):
        merged.update(case)
        for sub_k in ("constraints", "inputs"):
            if isinstance(case.get(sub_k), dict):
                merged.update(case[sub_k])
    for wo in workorders:
        if isinstance(wo["data"], dict):
            for k, v in wo["data"].items():
                if k not in merged or merged[k] in (None, "", []):
                    merged[k] = v

    mode, s_min, s_max = "unspecified", None, None
    for k in ("exact_slides", "exact_visible_slides", "slide_count_exact", "target_slides", "slide_count", "slides_exact", "count"):
        if k in merged and _parse_int(merged[k]):
            n = _parse_int(merged[k])
            mode, s_min, s_max = "exact", n, n
            break
    if mode == "unspecified":
        lo = _parse_int(merged.get("min_slides") or merged.get("min_pages"))
        hi = _parse_int(merged.get("max_slides") or merged.get("max_pages") or merged.get("slide_limit"))
        if lo and hi:
            mode = "exact" if lo == hi else "range"
            s_min, s_max = lo, hi
        elif hi:
            mode, s_min, s_max = "max", 1, hi
        elif lo:
            mode, s_min, s_max = "min", lo, None

    if mode == "unspecified" and task_text:
        m_ex = re.search(r"(?:恰好|正好|固定|共计|exactly)\s*(\d+)\s*(?:页|张|slides?)", task_text, re.I)
        m_rng = re.search(r"(\d+)\s*[-–—~至到]\s*(\d+)\s*(?:页|张|slides?)", task_text, re.I)
        m_mx = re.search(r"(?:不超过|最多|上限|at most|max(?:imum)?)\s*(\d+)\s*(?:页|张|slides?)", task_text, re.I)
        if m_ex:
            n = int(m_ex.group(1))
            mode, s_min, s_max = "exact", n, n
        elif m_rng:
            a, b = int(m_rng.group(1)), int(m_rng.group(2))
            mode, s_min, s_max = ("exact" if a == b else "range"), min(a, b), max(a, b)
        elif m_mx:
            mode, s_min, s_max = "max", 1, int(m_mx.group(1))

    # Identify template & starting deck robustly
    all_files = [f for f in sorted(input_dir.rglob("*")) if f.is_file()]
    ppt_files = [f for f in all_files if f.suffix.lower() in (".pptx", ".potx", ".potm")]

    def _resolve_input_ref(keys: tuple[str, ...]) -> Path | None:
        for k in keys:
            v = merged.get(k)
            if isinstance(v, str) and v.strip():
                cand = (input_dir / v).resolve()
                if cand.is_file():
                    return cand
                by_name = [f for f in all_files if f.name == Path(v).name]
                if by_name:
                    return by_name[0]
        return None

    tpl = _resolve_input_ref(("target_template", "template", "template_path", "template_pptx", "style_pptx", "master_pptx"))
    deck = _resolve_input_ref(("starting_deck", "source_deck", "draft_pptx", "input_deck", "deck_path", "source_pptx"))

    remaining = [f for f in ppt_files if f != tpl and f != deck]
    if tpl is None:
        potx = [f for f in remaining if f.suffix.lower() in (".potx", ".potm")]
        if potx:
            tpl = potx[0]
            remaining.remove(tpl)
    if tpl is None and remaining:
        hits = [f for f in remaining if TPL_HINT.search(f.name)]
        if hits:
            tpl = hits[0]
            remaining.remove(tpl)
    if deck is None and remaining:
        hits = [f for f in remaining if DECK_HINT.search(f.name)]
        if hits:
            deck = hits[0]
            remaining.remove(deck)
    if tpl is None and len(remaining) == 1:
        tpl = remaining.pop(0)
    elif deck is None and len(remaining) == 1:
        deck = remaining.pop(0)

    contract = None
    for ck in ("output_contract", "result_schema", "expected_output", "contract"):
        if ck in case:
            contract = case[ck]
            break
    if contract is None:
        for wo in workorders:
            if isinstance(wo["data"], dict) and "output_contract" in wo["data"]:
                contract = wo["data"]["output_contract"]
                break

    return {
        "case_id": case.get("case_id", merged.get("case_id")),
        "case": case,
        "task_excerpt": task_text[:1500],
        "workorders": [w["path"] for w in workorders],
        "constraints": {
            "slide_count_mode": mode, "slide_count_min": s_min, "slide_count_max": s_max,
            "duration_seconds": _parse_duration_seconds(merged, task_text),
            "audience": merged.get("audience"), "language": merged.get("language"),
            "output_paths": merged.get("output_paths", {}),
            "required_files": merged.get("required_files", []),
        },
        "output_contract": contract,
        "target_template": str(tpl) if tpl else None,
        "starting_deck": str(deck) if deck else None,
        "files": [f.relative_to(input_dir).as_posix() for f in all_files],
    }


def _extract_pdf_pages(pdf_path: Path) -> tuple[list[str], list[str], str]:
    """Return (linear_pages, layout_pages, engine_name)."""
    linear: list[str] = []
    layout: list[str] = []
    engine = "none"
    if shutil.which("pdftotext"):
        try:
            r1 = subprocess.run(["pdftotext", str(pdf_path), "-"], capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=45)
            r2 = subprocess.run(["pdftotext", "-layout", str(pdf_path), "-"], capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=45)
            if r1.returncode == 0:
                linear = r1.stdout.split("\f")
                if linear and not linear[-1].strip():
                    linear.pop()
                engine = "pdftotext"
            if r2.returncode == 0:
                layout = r2.stdout.split("\f")
                if layout and not layout[-1].strip():
                    layout.pop()
        except Exception:
            pass
    if not linear:
        try:
            try:
                import pymupdf as fitz  # type: ignore
            except ImportError:
                import fitz  # type: ignore
            with fitz.open(pdf_path) as doc:
                linear = [pg.get_text("text") for pg in doc]
                layout = [pg.get_text("text", sort=True) for pg in doc]
                engine = "pymupdf"
        except Exception:
            pass
    if not linear:
        try:
            from pypdf import PdfReader  # type: ignore
            reader = PdfReader(str(pdf_path))
            linear = [(pg.extract_text() or "") for pg in reader.pages]
            layout = list(linear)
            engine = "pypdf"
        except Exception:
            pass
    if not layout:
        layout = list(linear)
    return linear, layout, engine


def extract_sources(input_dir: Path, work_dir: Path) -> dict[str, Any]:
    """Extract PDFs (linear + layout), text/md, CSV/TSV (full row count), XLSX and caption index."""
    work_dir.mkdir(parents=True, exist_ok=True)
    pdfs_out: list[dict[str, Any]] = []
    tables_out: list[dict[str, Any]] = []
    texts_out: list[dict[str, Any]] = []
    captions: list[dict[str, Any]] = []
    primary_metrics: set[str] = set()

    for f in sorted(input_dir.rglob("*")):
        if not f.is_file():
            continue
        rel = f.relative_to(input_dir).as_posix()
        ext = f.suffix.lower()
        if ext == ".pdf":
            linear, layout, engine = _extract_pdf_pages(f)
            safe = re.sub(r"[^\w\u4e00-\u9fff.-]+", "_", f.stem)
            src_txt = work_dir / f"source-{safe}.txt"
            lay_txt = work_dir / f"layout-{safe}.txt"
            src_txt.write_text("\n\n".join(f"<!-- page: {i} -->\n{t}" for i, t in enumerate(linear, 1)), encoding="utf-8")
            lay_txt.write_text("\n\n".join(f"<!-- page: {i} -->\n{t}" for i, t in enumerate(layout, 1)), encoding="utf-8")
            stripped_chars = sum(len(re.sub(r"[\s\f]+", "", p)) for p in linear)
            avg_chars = stripped_chars / max(len(linear), 1)
            scanned = (len(linear) > 0 and avg_chars < 50) or stripped_chars < 50
            seen_caps: set[tuple[int, str]] = set()
            for pi, pg_txt in enumerate(linear, 1):
                for m in NUM_PAT.finditer(pg_txt):
                    tok = m.group(1).strip()
                    if len(tok) >= 2:
                        primary_metrics.add(tok)
                for pat in (CAP_EN, CAP_ZH):
                    for m in pat.finditer(pg_txt):
                        lbl = re.sub(r"\s+", " ", m.group(1)).strip()
                        key = (pi, lbl.lower())
                        if key not in seen_caps:
                            seen_caps.add(key)
                            start = max(0, m.start() - 20)
                            end = min(len(pg_txt), m.end() + 100)
                            captions.append({"file": rel, "page": pi, "label": lbl, "snippet": " ".join(pg_txt[start:end].split())})
            pdfs_out.append({
                "file": rel, "pages": len(linear), "engine": engine,
                "stripped_chars": stripped_chars, "scanned": scanned, "ocr_recommended": scanned,
                "source_txt": src_txt.name, "layout_txt": lay_txt.name,
            })
        elif ext in (".csv", ".tsv"):
            delim = "\t" if ext == ".tsv" else ","
            with f.open("r", encoding="utf-8-sig", errors="replace", newline="") as fp:
                rows = list(csv.reader(fp, delimiter=delim))
            header = rows[0] if rows else []
            data_rows = rows[1:] if len(rows) > 1 else []
            for row in data_rows[:200]:
                for cell in row:
                    for m in NUM_PAT.finditer(cell):
                        primary_metrics.add(m.group(1).strip())
            tables_out.append({
                "file": rel, "kind": ext.lstrip("."), "columns": header,
                "row_count": len(data_rows), "preview_rows": data_rows[:8],
            })
        elif ext in (".txt", ".md", ".rst") and f.name != "task.md":
            txt = f.read_text(encoding="utf-8-sig", errors="replace")
            for m in NUM_PAT.finditer(txt):
                primary_metrics.add(m.group(1).strip())
            texts_out.append({"file": rel, "chars": len(txt), "lines": len(txt.splitlines())})
        elif ext == ".xlsx":
            try:
                with zipfile.ZipFile(f, "r") as xz:
                    sheets = sorted(n for n in xz.namelist() if re.match(r"xl/worksheets/sheet\d+\.xml$", n))
                    tables_out.append({"file": rel, "kind": "xlsx", "sheet_count": len(sheets)})
            except Exception as exc:
                tables_out.append({"file": rel, "kind": "xlsx", "error": str(exc)})

    return {
        "pdfs": pdfs_out, "tables": tables_out, "texts": texts_out,
        "captions": captions, "primary_source_metrics_count": len(primary_metrics),
        "primary_source_metrics_sample": sorted(primary_metrics)[:120],
    }


def crop_pdf_region(pdf_path: Path, page: int, bbox: tuple[float, float, float, float], dpi: int, out_path: Path) -> dict[str, Any]:
    """Crop normalized (x0,y0,x1,y1 in 0..1) region from physical 1-based PDF page."""
    x0, y0, x1, y1 = bbox
    if not (0.0 <= x0 < x1 <= 1.0 and 0.0 <= y0 < y1 <= 1.0):
        raise ValueError(f"bbox must satisfy 0<=x0<x1<=1 and 0<=y0<y1<=1, got {bbox}")
    out_path.parent.mkdir(parents=True, exist_ok=True)
    try:
        try:
            import pymupdf as fitz  # type: ignore
        except ImportError:
            import fitz  # type: ignore
        with fitz.open(pdf_path) as doc:
            pg = doc[page - 1]
            r = pg.rect
            clip = fitz.Rect(r.width * x0, r.height * y0, r.width * x1, r.height * y1)
            pix = pg.get_pixmap(dpi=dpi, clip=clip, alpha=False)
            pix.save(str(out_path))
            return {"ok": True, "engine": "pymupdf", "out": str(out_path), "px": [pix.width, pix.height]}
    except ImportError:
        pass
    if shutil.which("pdftoppm"):
        from PIL import Image  # type: ignore
        stem = out_path.with_suffix("")
        subprocess.run(["pdftoppm", "-f", str(page), "-l", str(page), "-singlefile", "-r", str(dpi), "-png", str(pdf_path), str(stem)], check=True, timeout=60)
        full = stem.with_suffix(".png")
        with Image.open(full) as im:
            w, h = im.size
            cropped = im.crop((int(w * x0), int(h * y0), int(w * x1), int(h * y1)))
            cropped.save(out_path)
            return {"ok": True, "engine": "pdftoppm+PIL", "out": str(out_path), "px": list(cropped.size)}
    raise RuntimeError("Neither PyMuPDF (fitz) nor pdftoppm is available for crop-pdf")


def normalize_for_match(text: str) -> str:
    """NFKC + unwrap hyphenated line-breaks + collapse whitespace/punctuation for robust CJK/EN quote matching."""
    t = unicodedata.normalize("NFKC", text or "")
    t = re.sub(r"([A-Za-z])-\s*\n\s*([A-Za-z])", r"\1\2", t)
    t = re.sub(r"[\s\f\u200b\ufeff]+", "", t)
    return t.lower()
