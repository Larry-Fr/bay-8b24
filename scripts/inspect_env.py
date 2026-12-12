#!/usr/bin/env python3
"""透视目标模板、旧演示稿、系统字体与论文材料，输出 env_profile.json 与 paper_text.txt。"""
from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import subprocess
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

try:
    from pptx import Presentation
    from pptx.util import Emu
    HAS_PPTX = True
except ImportError:
    HAS_PPTX = False

try:
    from PIL import Image
    import io
    HAS_PIL = True
except ImportError:
    HAS_PIL = False

FIG_PAT = re.compile(r"\b(?:Fig(?:ure)?s?|FIGs?)\.?\s*([SA]?\d+(?:\.\d+)?[a-z]?)", re.I)
TAB_PAT = re.compile(r"\b(?:Tab(?:le)?s?)\.?\s*([SA]?\d+(?:\.\d+)?[a-z]?)", re.I)


def dump_json(path: Path, data: dict) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def collect_paths(obj, found: list[str]) -> None:
    if isinstance(obj, str) and len(obj) < 400:
        found.append(obj)
    elif isinstance(obj, dict):
        for v in obj.values():
            collect_paths(v, found)
    elif isinstance(obj, list):
        for v in obj:
            collect_paths(v, found)


def resolve_candidate(raw: str, base_dir: Path) -> Path | None:
    for p in (Path(raw), base_dir / raw, Path("/input") / raw):
        if p.is_file():
            return p.resolve()
    return None


def auto_detect_inputs(case_path: Path | None) -> dict:
    info = {"case_id": None, "max_slides": None, "template": None,
            "starting_deck": None, "paper_pdf": None, "paper_text": None, "raw": {}}
    if not case_path or not case_path.is_file():
        return info
    case = json.loads(case_path.read_text(encoding="utf-8"))
    info["raw"] = case
    info["case_id"] = case.get("case_id") or case.get("id")
    info["max_slides"] = case.get("max_slides") or (case.get("constraints") or {}).get("max_slides")
    base = case_path.parent
    cands: list[str] = []
    collect_paths(case, cands)
    for k in ("template", "template_path", "target_template"):
        val = case.get(k)
        if isinstance(val, str) and (p := resolve_candidate(val, base)):
            info["template"] = str(p)
    for k in ("starting_deck", "source_deck", "input_pptx", "deck_path"):
        val = case.get(k)
        if isinstance(val, str) and (p := resolve_candidate(val, base)):
            info["starting_deck"] = str(p)
    for raw in cands:
        p = resolve_candidate(raw, base)
        if not p:
            continue
        low = p.name.lower()
        if p.suffix.lower() == ".pptx":
            if ("template" in low or "master" in low) and not info["template"]:
                info["template"] = str(p)
            elif not info["starting_deck"] and str(p) != info["template"]:
                info["starting_deck"] = str(p)
        elif p.suffix.lower() == ".pdf" and not info["paper_pdf"]:
            info["paper_pdf"] = str(p)
        elif p.suffix.lower() in (".txt", ".md") and "task" not in low and not info["paper_text"]:
            info["paper_text"] = str(p)
    return info


def parse_theme(pptx_path: Path) -> dict:
    theme = {"major_latin": None, "major_ea": None, "minor_latin": None, "minor_ea": None, "colors": {}}
    try:
        with zipfile.ZipFile(pptx_path, "r") as zf:
            names = [n for n in zf.namelist() if n.startswith("ppt/theme/theme") and n.endswith(".xml")]
            if not names:
                return theme
            root = ET.fromstring(zf.read(sorted(names)[0]))
            ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
            for tag, prefix in (("majorFont", "major"), ("minorFont", "minor")):
                el = root.find(f".//a:{tag}", ns)
                if el is not None:
                    lat = el.find("a:latin", ns)
                    ea = el.find("a:ea", ns)
                    theme[f"{prefix}_latin"] = lat.attrib.get("typeface") if lat is not None else None
                    theme[f"{prefix}_ea"] = ea.attrib.get("typeface") if ea is not None else None
            clr = root.find(".//a:clrScheme", ns)
            if clr is not None:
                for child in clr:
                    tag_name = child.tag.split("}")[-1]
                    srgb = child.find(".//a:srgbClr", ns)
                    if srgb is not None:
                        theme["colors"][tag_name] = "#" + srgb.attrib.get("val", "")
    except Exception:
        pass
    return theme


def inspect_template(tpl_path: Path) -> dict:
    if not HAS_PPTX:
        return {"path": str(tpl_path), "error": "python-pptx_missing"}
    prs = Presentation(str(tpl_path))
    w_pt, h_pt = round(Emu(prs.slide_width).pt, 1), round(Emu(prs.slide_height).pt, 1)
    layouts = []
    for idx, lay in enumerate(prs.slide_layouts):
        phs = []
        for ph in lay.placeholders:
            ph_type = str(ph.placeholder_format.type).split(".")[-1].split(" ")[0]
            phs.append({
                "idx": ph.placeholder_format.idx, "type": ph_type, "name": ph.name,
                "left_pt": round(Emu(ph.left).pt, 1), "top_pt": round(Emu(ph.top).pt, 1),
                "width_pt": round(Emu(ph.width).pt, 1), "height_pt": round(Emu(ph.height).pt, 1),
            })
        layouts.append({"index": idx, "name": lay.name, "master": lay.slide_master.name or "Master-0", "placeholders": phs})
    masters = [m.name or f"Master-{i}" for i, m in enumerate(prs.slide_masters)]
    return {
        "path": str(tpl_path), "width_pt": w_pt, "height_pt": h_pt,
        "aspect_ratio": round(w_pt / max(h_pt, 1.0), 3),
        "masters": masters, "theme": parse_theme(tpl_path), "layouts": layouts,
        "sample_slide_count": len(prs.slides),
    }


def inspect_starting_deck(deck_path: Path, media_dir: Path) -> dict:
    if not HAS_PPTX:
        return {"path": str(deck_path), "error": "python-pptx_missing"}
    media_dir.mkdir(parents=True, exist_ok=True)
    prs = Presentation(str(deck_path))
    slides = []
    img_counter = 0
    for s_idx, slide in enumerate(prs.slides, start=1):
        texts, imgs = [], []
        for sh in slide.shapes:
            if sh.has_text_frame:
                txt = "\n".join(p.text.strip() for p in sh.text_frame.paragraphs if p.text.strip())
                if txt:
                    role = "title" if (sh.is_placeholder and "TITLE" in str(sh.placeholder_format.type)) else "body"
                    texts.append({"role": role, "name": sh.name, "text": txt})
            if sh.shape_type == 13:  # PICTURE
                img_counter += 1
                ext = sh.image.ext or "png"
                out_img = media_dir / f"deck_s{s_idx:02d}_img{img_counter:02d}.{ext}"
                out_img.write_bytes(sh.image.blob)
                px_w, px_h = sh.image.size if hasattr(sh.image, "size") else (0, 0)
                if (px_w == 0 or px_h == 0) and HAS_PIL:
                    with Image.open(io.BytesIO(sh.image.blob)) as im:
                        px_w, px_h = im.size
                imgs.append({"path": str(out_img), "px_width": px_w, "px_height": px_h,
                             "aspect_ratio": round(px_w / max(px_h, 1), 3)})
        notes = ""
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
            notes = slide.notes_slide.notes_text_frame.text.strip()
        slides.append({
            "index": s_idx, "layout": slide.slide_layout.name,
            "master": slide.slide_layout.slide_master.name or "Master-0",
            "texts": texts, "images": imgs, "notes": notes,
        })
    return {"path": str(deck_path), "slide_count": len(prs.slides), "slides": slides}


def probe_fonts(candidates: list[str]) -> dict:
    fc = shutil.which("fc-match")
    if not fc:
        return {"fc_match_available": False, "results": {}}
    results = {}
    for font in dict.fromkeys(f for f in candidates if f and not f.startswith("+")):
        try:
            out = subprocess.check_output([fc, "-f", "%{family}", font], text=True, timeout=5).strip()
            matched = out.split(",")[0].strip() if out else ""
            results[font] = {"matched": matched, "substituted": matched.lower() != font.lower()}
        except Exception:
            results[font] = {"matched": None, "substituted": True}
    return {"fc_match_available": True, "results": results}


def extract_paper(pdf_path: Path | None, text_path: Path | None, out_txt: Path) -> dict:
    meta = {"source": None, "page_count": None, "ocr_recommended": False, "paper_refs": {"figures": [], "tables": []}}
    text = ""
    if pdf_path and pdf_path.is_file():
        meta["source"] = str(pdf_path)
        if shutil.which("pdfinfo"):
            try:
                info = subprocess.check_output(["pdfinfo", str(pdf_path)], text=True, timeout=10)
                if m := re.search(r"Pages:\s*(\d+)", info):
                    meta["page_count"] = int(m.group(1))
            except Exception:
                pass
        if shutil.which("pdftotext"):
            try:
                text = subprocess.check_output(["pdftotext", str(pdf_path), "-"], text=True, timeout=20)
            except Exception:
                text = ""
        if not text:
            try:
                from pypdf import PdfReader
                reader = PdfReader(str(pdf_path))
                meta["page_count"] = meta["page_count"] or len(reader.pages)
                text = "\n\n".join(p.extract_text() or "" for p in reader.pages)
            except Exception:
                pass
        if meta["page_count"] and len(text.strip()) / max(meta["page_count"], 1) < 80:
            meta["ocr_recommended"] = True
    elif text_path and text_path.is_file():
        meta["source"] = str(text_path)
        text = text_path.read_text(encoding="utf-8", errors="ignore")
    out_txt.write_text(text, encoding="utf-8")
    figs = sorted({f"Fig. {m.group(1)}" for m in FIG_PAT.finditer(text)})
    tabs = sorted({f"Table {m.group(1)}" for m in TAB_PAT.finditer(text)})
    meta["paper_refs"] = {"figures": figs, "tables": tabs}
    return meta


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--case-json", type=Path)
    ap.add_argument("--template", type=Path)
    ap.add_argument("--starting-deck", type=Path)
    ap.add_argument("--paper-pdf", type=Path)
    ap.add_argument("--paper-text", type=Path)
    ap.add_argument("--out-dir", type=Path, default=Path("/app/work"))
    args = ap.parse_args()
    args.out_dir.mkdir(parents=True, exist_ok=True)
    detected = auto_detect_inputs(args.case_json)
    tpl_p = args.template or (Path(detected["template"]) if detected["template"] else None)
    deck_p = args.starting_deck or (Path(detected["starting_deck"]) if detected["starting_deck"] else None)
    pdf_p = args.paper_pdf or (Path(detected["paper_pdf"]) if detected["paper_pdf"] else None)
    txt_p = args.paper_text or (Path(detected["paper_text"]) if detected["paper_text"] else None)

    tpl_info = inspect_template(tpl_p) if tpl_p and tpl_p.is_file() else None
    deck_info = inspect_starting_deck(deck_p, args.out_dir / "extracted_media") if deck_p and deck_p.is_file() else None
    paper_info = extract_paper(pdf_p, txt_p, args.out_dir / "paper_text.txt")

    cand_fonts = ["Noto Sans CJK SC", "DejaVu Sans", "Liberation Sans"]
    if tpl_info and "theme" in tpl_info:
        cand_fonts.extend([tpl_info["theme"].get("major_latin"), tpl_info["theme"].get("major_ea"),
                           tpl_info["theme"].get("minor_latin"), tpl_info["theme"].get("minor_ea")])
    profile = {
        "case_id": detected["case_id"], "max_slides": detected["max_slides"],
        "template": tpl_info, "starting_deck": deck_info,
        "fonts": probe_fonts(cand_fonts), "paper": paper_info,
        "paper_text_path": str(args.out_dir / "paper_text.txt"),
    }
    dump_json(args.out_dir / "env_profile.json", profile)
    print(json.dumps({"status": "ok", "template_layouts": len((tpl_info or {}).get("layouts", [])),
                      "starting_slides": (deck_info or {}).get("slide_count", 0),
                      "paper_figs": len(paper_info["paper_refs"]["figures"])}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
