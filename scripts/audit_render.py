#!/usr/bin/env python3
"""Independent 1..N PPTX audit, chart/evidence cross-check, renderer discovery, and PDF/PNG parity."""
from __future__ import annotations

import os
import posixpath
import re
import shlex
import shutil
import struct
import subprocess
import tempfile
import zipfile
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET

from ooxml_inspect import NS, inspect_pptx, sha256_file
from source_intake import CAP_EN, CAP_ZH, normalize_for_match

JUNK_PAT = re.compile(r"(?i)(click to add|lorem ipsum|example\s+title|替换此处|点击添加|示例标题|占位文字)")
PHYS_UNIT_PAT = re.compile(r"(?i)\b(mV|V|mA|A|W|kW|MW|GW|TWh|nm|μm|mm|cm|mg|g|kg|°C|℃|Pa|kPa|MPa|FLOPs|BLEU|s|ms|min|h)\b")


def _img_px_stdlib(data: bytes) -> tuple[int, int] | None:
    if len(data) >= 24 and data[:8] == b"\x89PNG\r\n\x1a\n":
        return struct.unpack(">II", data[16:24])
    if len(data) >= 4 and data[:2] == b"\xff\xd8":
        i = 2
        while i + 9 < len(data):
            if data[i] != 0xFF:
                i += 1
                continue
            m = data[i + 1]
            if m in (0xC0, 0xC1, 0xC2, 0xC3):
                h, w = struct.unpack(">HH", data[i + 5:i + 9])
                return w, h
            i += 2 if (m in (0xD8, 0xD9) or 0xD0 <= m <= 0xD7) else 2 + max(struct.unpack(">H", data[i + 2:i + 4])[0], 2)
    return None


def _rels_simple(zf: zipfile.ZipFile, part: str) -> dict[str, str]:
    d, f = posixpath.split(part)
    rp = posixpath.join(d, "_rels", f"{f}.rels") if d else f"_rels/{f}.rels"
    if rp not in zf.namelist():
        return {}
    base = posixpath.dirname(part)
    return {
        rel.attrib.get("Id", ""): posixpath.normpath(posixpath.join(base, rel.attrib.get("Target", ""))).lstrip("/")
        for rel in ET.fromstring(zf.read(rp)).findall("rel:Relationship", NS)
        if rel.attrib.get("TargetMode") != "External"
    }


def _check_image_distortions(pptx_path: Path) -> list[dict[str, Any]]:
    issues = []
    with zipfile.ZipFile(pptx_path, "r") as zf:
        pres = ET.fromstring(zf.read("ppt/presentation.xml"))
        prels = _rels_simple(zf, "ppt/presentation.xml")
        for si, sid in enumerate(pres.findall("p:sldIdLst/p:sldId", NS), 1):
            spart = prels.get(sid.attrib.get(f"{{{NS['r']}}}id", ""), "")
            if not spart or spart not in zf.namelist():
                continue
            sroot, srels = ET.fromstring(zf.read(spart)), _rels_simple(zf, spart)
            for pic in sroot.findall(".//p:pic", NS):
                blip, ext = pic.find(".//a:blip", NS), pic.find(".//a:xfrm/a:ext", NS)
                if blip is None or ext is None:
                    continue
                ip = srels.get(blip.attrib.get(f"{{{NS['r']}}}embed", ""), "")
                if not ip or ip not in zf.namelist():
                    continue
                px = _img_px_stdlib(zf.read(ip))
                cx, cy = int(ext.attrib.get("cx", 0)), int(ext.attrib.get("cy", 0))
                if not px or not px[0] or not px[1] or cx <= 0 or cy <= 0:
                    continue
                diff = abs((cx / cy) - (px[0] / px[1])) / max(px[0] / px[1], 1e-6)
                if diff > 0.015:
                    issues.append({"slide": si, "part": ip, "distortion_pct": round(diff * 100, 2), "severity": "error" if diff > 0.05 else "warning"})
    return issues


def _check_chart_workbooks(deck_info: dict[str, Any]) -> list[dict[str, Any]]:
    findings = []
    for sl in deck_info["slides"]:
        for ci, ch in enumerate(sl["charts"], 1):
            wb_rows = (ch.get("workbook") or {}).get("rows", [])
            wb_nums = {str(c).strip() for r in wb_rows for c in r if str(c).strip()}
            for ser in ch.get("series", []):
                sname = ser.get("name", "")
                for v in ser.get("values", []):
                    vs = str(v).strip()
                    if wb_rows and vs and vs not in wb_nums:
                        try:
                            fv = float(vs)
                            matched = any(abs(float(x) - fv) < 1e-4 for x in wb_nums if re.match(r"^[+-]?\d", x))
                        except ValueError:
                            matched = False
                        if not matched:
                            findings.append({"slide": sl["page"], "chart": ci, "series": sname, "code": "chart_cache_workbook_mismatch", "value": vs})
                fmt = ser.get("format_code", "") + " " + " ".join(ch.get("axis_num_fmts", []))
                if "%" in fmt and PHYS_UNIT_PAT.search(sname):
                    findings.append({"slide": sl["page"], "chart": ci, "series": sname, "code": "chart_percent_on_physical_unit", "format": fmt.strip()})
    return findings


def _load_source_pages(work_dir: Path) -> dict[str, dict[int, str]]:
    pages_by_file: dict[str, dict[int, str]] = {}
    for txt_file in sorted(work_dir.glob("source-*.txt")):
        chunks = re.split(r"<!--\s*page:\s*(\d+)\s*-->", txt_file.read_text(encoding="utf-8", errors="replace"))
        pages_by_file[txt_file.name] = {int(chunks[i]): chunks[i + 1] for i in range(1, len(chunks) - 1, 2)}
    return pages_by_file


def audit_deck(
    pptx_path: Path, template_info: dict[str, Any] | None, starting_info: dict[str, Any] | None,
    sources_info: dict[str, Any] | None, constraints: dict[str, Any], result_data: dict[str, Any] | None, work_dir: Path,
) -> dict[str, Any]:
    """Audit slides 1..N equally; separate hard errors from soft advisory warnings."""
    errors: list[dict[str, Any]] = []
    warnings: list[dict[str, Any]] = []
    deck = inspect_pptx(pptx_path)
    visible = [s for s in deck["slides"] if not s["hidden"]]
    n_vis = len(visible)
    if n_vis == 0:
        errors.append({"code": "EMPTY_DECK", "msg": "Presentation has 0 visible slides."})

    mode, s_min, s_max = constraints.get("slide_count_mode", "unspecified"), constraints.get("slide_count_min"), constraints.get("slide_count_max")
    if mode == "exact" and s_max is not None and n_vis != s_max:
        errors.append({"code": "SLIDE_COUNT_EXACT_MISMATCH", "msg": f"Visible slides={n_vis}, required exact={s_max}."})
    elif mode in ("max", "range") and s_max is not None and n_vis > s_max:
        errors.append({"code": "SLIDE_COUNT_EXCEEDED", "msg": f"Visible slides={n_vis} exceeds max={s_max}."})
    elif mode == "range" and s_min is not None and n_vis < s_min:
        errors.append({"code": "SLIDE_COUNT_BELOW_MIN", "msg": f"Visible slides={n_vis} below min={s_min}."})

    if template_info:
        t_masters = {m["hash"] for m in template_info["masters"]}
        t_layouts = {l["layout_hash"] for l in template_info["layouts"]}
        t_names = {l["name"] for l in template_info["layouts"]}
        inherited = 0
        for s in visible:
            if (s.get("master_hash") in t_masters) or (s.get("layout_hash") in t_layouts) or (s.get("layout_name") in t_names):
                inherited += 1
            else:
                warnings.append({"code": "SLIDE_LAYOUT_UNMATCHED", "slide": s["page"], "layout": s.get("layout_name")})
        if visible and inherited == 0:
            errors.append({"code": "ZERO_TEMPLATE_INHERITANCE", "msg": "None of the slides inherit any layout/master from target template."})
        if deck["size_emu"] != template_info["size_emu"]:
            warnings.append({"code": "SLIDE_SIZE_DIFFERS", "deck": deck["size_pt"], "template": template_info["size_pt"]})

    for img_issue in _check_image_distortions(pptx_path):
        (errors if img_issue["severity"] == "error" else warnings).append(
            {"code": "IMAGE_DISTORTION" if img_issue["severity"] == "error" else "IMAGE_DISTORTION_MINOR", **img_issue}
        )

    sw, sh = deck["size_pt"]
    page_checks, missing_notes = [], []
    for s in visible:
        slide_texts, oob, junk, ph_filled = [], [], [], 0
        for shp in s["shapes"]:
            txt = shp.get("text", "")
            if txt:
                slide_texts.append(txt)
                if "ph_idx" in shp:
                    ph_filled += 1
                if JUNK_PAT.search(txt):
                    junk.append(txt[:60])
            box = shp.get("box_pt")
            if box and len(box) == 4 and (box[0] < -12 or box[1] < -12 or box[0] + box[2] > sw + 12 or box[1] + box[3] > sh + 12):
                oob.append({"shape_id": shp["shape_id"], "box_pt": box})
        if junk:
            warnings.append({"code": "TEMPLATE_JUNK_TEXT", "slide": s["page"], "samples": junk})
        if oob:
            warnings.append({"code": "SHAPE_OUT_OF_BOUNDS", "slide": s["page"], "shapes": oob})
        if not s["notes"].strip():
            missing_notes.append(s["page"])
        page_checks.append({
            "slide": s["page"], "layout": s["layout_name"], "placeholders_filled": ph_filled,
            "tables": len(s["tables"]), "charts": len(s["charts"]), "has_notes": bool(s["notes"].strip()),
            "text_chars": sum(len(t) for t in slide_texts),
        })
    if missing_notes:
        warnings.append({"code": "MISSING_SPEAKER_NOTES", "slides": missing_notes})
    warnings.extend(_check_chart_workbooks(deck))

    pdfs = (sources_info or {}).get("pdfs", [])
    all_scanned = bool(pdfs) and all(p.get("scanned") for p in pdfs)
    known_caps = {re.sub(r"\s+", "", c["label"]).lower() for c in (sources_info or {}).get("captions", [])}
    src_pages = _load_source_pages(work_dir)
    all_src_norm = normalize_for_match(" ".join(t for pm in src_pages.values() for t in pm.values()))

    if not all_scanned and known_caps:
        for s in visible:
            full_t = " ".join(shp.get("text", "") for shp in s["shapes"])
            for pat in (CAP_EN, CAP_ZH):
                for m in pat.finditer(full_t):
                    if re.sub(r"\s+", "", m.group(1)).lower() not in known_caps:
                        warnings.append({"code": "UNLISTED_FIGURE_OR_TABLE_REF", "slide": s["page"], "ref": m.group(1)})

    if isinstance(result_data, dict):
        evs = result_data.get("evidence_map") or []
        total_sec = sum(int(e["seconds"]) for e in evs if isinstance(e, dict) and isinstance(e.get("seconds"), (int, float)))
        budget = constraints.get("duration_seconds")
        if budget and total_sec and total_sec > budget:
            warnings.append({"code": "PACING_EXCEEDS_BUDGET", "planned_seconds": total_sec, "budget_seconds": budget})
        if all_src_norm:
            for e in evs:
                q = e.get("quote", "") if isinstance(e, dict) else ""
                if q and len(normalize_for_match(q)) >= 8 and normalize_for_match(q) not in all_src_norm:
                    warnings.append({"code": "QUOTE_NOT_LITERAL_MATCH", "slide": e.get("slide"), "quote": q[:80]})
        if starting_info and isinstance(result_data.get("migration"), list):
            covered = {m.get("old") for m in result_data["migration"] if isinstance(m, dict)}
            missing_old = [s["page"] for s in starting_info["slides"] if s["page"] not in covered]
            if missing_old:
                warnings.append({"code": "STARTING_SLIDES_UNACCOUNTED", "missing_old_pages": missing_old})

    return {
        "pptx_path": str(pptx_path), "pptx_sha256": deck["sha256"],
        "visible_slides": n_vis, "total_slides": deck["total_slide_count"],
        "errors": errors, "warnings": warnings, "page_checks": page_checks,
    }


def _discover_renderer(explicit: str | None, resources_templates: list[str] | None) -> tuple[str, list[str] | str | None]:
    cmd_str = explicit or os.environ.get("PGDECK_RENDERER_CMD", "").strip()
    if cmd_str:
        return "custom", cmd_str
    for ln in (resources_templates or []):
        if "{in}" in ln and "{out}" in ln:
            m = re.search(r"([A-Za-z0-9_./\\-]+\s+.*\{in\}.*\{out\}.*)", ln)
            if m:
                return "resources_yaml", m.group(1).strip().strip("\"'")
    for bin_name in ("soffice", "libreoffice"):
        p = shutil.which(bin_name)
        if p:
            return "libreoffice", [p]
    for win_lo in (r"C:\Program Files\LibreOffice\program\soffice.exe", r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"):
        if Path(win_lo).is_file():
            return "libreoffice", [win_lo]
    return "none", None


def _split_cmd(cmd_str: str) -> list[str]:
    parts = shlex.split(cmd_str, posix=(os.name != "nt"))
    return [p[1:-1] if len(p) >= 2 and p[0] == p[-1] and p[0] in ("'", '"') else p for p in parts]


def render_and_verify(
    pptx_path: Path, pdf_out: Path, previews_dir: Path, work_dir: Path,
    renderer_cmd: str | None = None, resources_templates: list[str] | None = None, expected_slides: int | None = None,
) -> dict[str, Any]:
    """Atomically render PPTX -> PDF -> PNGs, verify page count, fonts, CJK-safe recall, and contact sheet."""
    report: dict[str, Any] = {
        "pptx_sha256": sha256_file(pptx_path), "pdf_path": None, "pdf_sha256": None,
        "png_paths": [], "status": "unrendered", "renderer": "none", "errors": [], "warnings": [],
    }
    kind, spec = _discover_renderer(renderer_cmd, resources_templates)
    report["renderer"] = kind

    with tempfile.TemporaryDirectory(prefix="pptv9_ren_") as tmp:
        tmp_dir = Path(tmp)
        tmp_pdf = tmp_dir / f"{pptx_path.stem}.pdf"
        if kind in ("custom", "resources_yaml") and isinstance(spec, str):
            filled = spec.replace("{in}", f'"{pptx_path.resolve()}"').replace("{out}", f'"{tmp_pdf}"').replace("{outdir}", f'"{tmp_dir}"')
            r = subprocess.run(_split_cmd(filled), capture_output=True, text=True, timeout=120)
            if r.returncode != 0:
                report["warnings"].append(f"Custom renderer exited {r.returncode}: {r.stderr[:200]}")
        elif kind == "libreoffice" and isinstance(spec, list):
            lo_prof = tmp_dir / "lo_profile"
            lo_prof.mkdir(exist_ok=True)
            cmd = [spec[0], f"-env:UserInstallation={lo_prof.resolve().as_uri()}", "--headless", "--convert-to", "pdf", "--outdir", str(tmp_dir), str(pptx_path.resolve())]
            r = subprocess.run(cmd, capture_output=True, text=True, timeout=120)
            if r.returncode != 0:
                report["warnings"].append(f"LibreOffice exited {r.returncode}: {r.stderr[:200]}")

        if tmp_pdf.is_file() and tmp_pdf.stat().st_size > 100 and tmp_pdf.read_bytes().startswith(b"%PDF-"):
            pdf_out.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(tmp_pdf, pdf_out)
            report["pdf_path"], report["pdf_sha256"] = str(pdf_out), sha256_file(pdf_out)
        elif pdf_out.is_file() and pdf_out.read_bytes().startswith(b"%PDF-"):
            report["pdf_path"], report["pdf_sha256"] = str(pdf_out), sha256_file(pdf_out)
            report["warnings"].append("Renderer unavailable; verified pre-existing PDF on disk (verify freshness).")
        else:
            report["status"] = "renderer_unavailable"
            report["warnings"].append("No Office renderer produced a valid PDF; keep honest partial status.")
            return report

    previews_dir.mkdir(parents=True, exist_ok=True)
    pdf_pages, fonts, garbled_pages, pngs = 0, set(), [], []
    try:
        try:
            import pymupdf as fitz  # type: ignore
        except ImportError:
            import fitz  # type: ignore
        with fitz.open(pdf_out) as doc:
            pdf_pages = len(doc)
            for i, pg in enumerate(doc, 1):
                out_png = previews_dir / f"slide-{i:02d}.png"
                pg.get_pixmap(matrix=fitz.Matrix(1.5, 1.5), alpha=False).save(str(out_png))
                pngs.append(str(out_png))
                fonts.update(f[3] for f in pg.get_fonts() if len(f) > 3 and f[3])
                if "\ufffd" in (pg.get_text("text") or ""):
                    garbled_pages.append(i)
    except ImportError:
        if shutil.which("pdftoppm"):
            subprocess.run(["pdftoppm", "-r", "150", "-png", str(pdf_out), str(previews_dir / "slide")], check=True, timeout=120)
            pngs = [str(p) for p in sorted(previews_dir.glob("slide-*.png"))]
            pdf_pages = len(pngs)

    report.update(pdf_pages=pdf_pages, png_paths=pngs, pdf_fonts=sorted(fonts))
    if garbled_pages:
        report["warnings"].append(f"Replacement glyph U+FFFD detected on PDF pages {garbled_pages}")
    if expected_slides is not None and pdf_pages != expected_slides:
        report["errors"].append(f"PDF page count ({pdf_pages}) != visible PPTX slides ({expected_slides})")
        report["status"] = "page_count_mismatch"
    else:
        report["status"] = "rendered_ok" if pngs else "pdf_only"

    if pngs:
        try:
            from PIL import Image  # type: ignore
            thumbs = []
            for p in pngs[:12]:
                with Image.open(p) as im:
                    ic = im.convert("RGB")
                    ic.thumbnail((480, 270))
                    thumbs.append(ic)
            if thumbs:
                cols = min(3, len(thumbs))
                rows = (len(thumbs) + cols - 1) // cols
                tw, th = max(t.width for t in thumbs), max(t.height for t in thumbs)
                sheet = Image.new("RGB", (cols * tw + 16, rows * th + 16), (245, 247, 250))
                for idx, ic in enumerate(thumbs):
                    sheet.paste(ic, ((idx % cols) * tw + 8, (idx // cols) * th + 8))
                cs_path = work_dir / "contact.jpg"
                sheet.save(cs_path, quality=85)
                report["contact_sheet"] = str(cs_path)
        except Exception:
            pass
    return report
