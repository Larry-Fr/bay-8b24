#!/usr/bin/env python3
"""将 slide_spec.json 真实套入目标模板生成可编辑 slides.pptx，并导出 PDF/PNG 预览。"""
from __future__ import annotations

import argparse
import json
import os
import shutil
import subprocess
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

TITLE_TYPES = {PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE}
BODY_TYPES = {PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT}


def set_fonts(run, latin: str, ea: str) -> None:
    if latin:
        run.font.name = latin
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:ea",):
        for el in rPr.findall(qn(tag)):
            rPr.remove(el)
    if ea:
        rPr.append(rPr.makeelement(qn("a:ea"), {"typeface": ea}))


def clear_sample_slides(prs: Presentation) -> None:
    sldIdLst = prs.slides._sldIdLst
    for sldId in list(sldIdLst):
        rId = sldId.rId
        prs.part.drop_rel(rId)
        sldIdLst.remove(sldId)


def find_placeholder(slide, types: set, skip_indices: set[int] | None = None):
    skip = skip_indices or set()
    for ph in slide.placeholders:
        if ph.placeholder_format.idx in skip:
            continue
        if ph.placeholder_format.type in types:
            return ph
    return None


def write_paragraphs(tf, lines: list[tuple[str, float, bool]], latin: str, ea: str) -> None:
    tf.clear()
    tf.word_wrap = True
    for i, (text, size_pt, bold) in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(6)
        run = p.add_run()
        run.text = text
        run.font.size = Pt(size_pt)
        run.font.bold = bold
        set_fonts(run, latin, ea)


def estimate_overflow(shape, text: str, font_pt: float) -> dict | None:
    try:
        tf = shape.text_frame
        w_pt = max(Emu(shape.width - tf.margin_left - tf.margin_right).pt, 20.0)
        h_pt = max(Emu(shape.height - tf.margin_top - tf.margin_bottom).pt, 20.0)
    except Exception:
        return None
    est_lines = 0
    for para in text.splitlines():
        units = sum(1.0 if ord(c) > 0x2E80 else 0.56 for c in para)
        est_lines += max(1, int(units / max(1.0, w_pt / font_pt)) + 1)
    est_h = est_lines * font_pt * 1.25
    if est_h > h_pt:
        return {"shape": shape.name, "est_height_pt": round(est_h, 1), "avail_height_pt": round(h_pt, 1)}
    return None


def place_picture_fit(slide, img_path: Path, box: tuple[int, int, int, int], caption: str, latin: str, ea: str) -> dict:
    bx, by, bw, bh = box
    cap_h = Inches(0.32) if caption else 0
    avail_h = max(bh - cap_h, Inches(0.8))
    with Image.open(img_path) as im:
        pw, ph = im.size
    ratio = pw / max(ph, 1)
    if bw / max(avail_h, 1) > ratio:
        draw_h = avail_h
        draw_w = int(draw_h * ratio)
    else:
        draw_w = bw
        draw_h = int(draw_w / max(ratio, 0.01))
    left = bx + (bw - draw_w) // 2
    top = by + (avail_h - draw_h) // 2
    slide.shapes.add_picture(str(img_path), left, top, width=draw_w, height=draw_h)
    if caption:
        tb = slide.shapes.add_textbox(bx, top + draw_h + Inches(0.04), bw, cap_h)
        write_paragraphs(tb.text_frame, [(caption, 11.5, False)], latin, ea)
    return {"px_size": [pw, ph], "box_pt": [round(Emu(left).pt, 1), round(Emu(top).pt, 1),
                                            round(Emu(draw_w).pt, 1), round(Emu(draw_h).pt, 1)]}


def has_footer_or_num(slide) -> bool:
    for ph in slide.placeholders:
        if ph.placeholder_format.type in (PP_PLACEHOLDER.SLIDE_NUMBER, PP_PLACEHOLDER.FOOTER):
            return True
    return False


def render_preview(pptx_path: Path, out_dir: Path) -> dict:
    info = {"render_available": False, "pdf_preview": None, "png_previews": [], "pdf_pages": 0, "pdf_texts": []}
    soffice = shutil.which("soffice")
    if not soffice:
        return info
    prev_dir = out_dir / "preview"
    prev_dir.mkdir(parents=True, exist_ok=True)
    try:
        subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", str(prev_dir), str(pptx_path)],
                       check=True, timeout=120, stdout=subprocess.PIPE, stderr=subprocess.PIPE)
        pdf_path = prev_dir / (pptx_path.stem + ".pdf")
        if pdf_path.is_file():
            target_pdf = prev_dir / "preview.pdf"
            if pdf_path != target_pdf:
                pdf_path.replace(target_pdf)
            info["render_available"] = True
            info["pdf_preview"] = "preview/preview.pdf"
            if shutil.which("pdftoppm"):
                subprocess.run(["pdftoppm", "-png", "-r", "150", str(target_pdf), str(prev_dir / "slide")],
                               check=True, timeout=120, stdout=subprocess.PIPE, stderr=subprocess.PIPE)
                info["png_previews"] = [f"preview/{p.name}" for p in sorted(prev_dir.glob("slide-*.png"))]
            try:
                from pypdf import PdfReader
                reader = PdfReader(str(target_pdf))
                info["pdf_pages"] = len(reader.pages)
                info["pdf_texts"] = [p.extract_text() or "" for p in reader.pages]
            except Exception:
                pass
    except Exception as exc:
        info["render_error"] = str(exc)
    return info


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--spec", type=Path, required=True)
    ap.add_argument("--template", type=Path)
    ap.add_argument("--out-dir", type=Path, default=Path("/app/output"))
    ap.add_argument("--cjk-font", default="Noto Sans CJK SC")
    ap.add_argument("--latin-font", default="DejaVu Sans")
    ap.add_argument("--max-slides", type=int)
    ap.add_argument("--no-render", action="store_true")
    args = ap.parse_args()

    spec = json.loads(args.spec.read_text(encoding="utf-8"))
    args.out_dir.mkdir(parents=True, exist_ok=True)
    use_tpl = bool(args.template and args.template.is_file())
    if use_tpl:
        prs = Presentation(str(args.template))
        clear_sample_slides(prs)
        template_mode = "template_inherited"
    else:
        prs = Presentation()
        prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
        template_mode = "fallback_blank"

    sw, sh = prs.slide_width, prs.slide_height
    slides_spec = spec.get("slides", [])
    if args.max_slides and len(slides_spec) > args.max_slides:
        slides_spec = slides_spec[: args.max_slides]

    meta = {"template_mode": template_mode, "template_path": str(args.template) if use_tpl else None,
            "slide_records": [], "placeholder_fallbacks": [], "overflow_hints": [], "missing_figures": []}

    for idx, item in enumerate(slides_spec, start=1):
        lay_idx = int(item.get("layout_index", 1 if idx > 1 else 0))
        if lay_idx < 0 or lay_idx >= len(prs.slide_layouts):
            lay_idx = min(1, len(prs.slide_layouts) - 1)
        slide = prs.slides.add_slide(prs.slide_layouts[lay_idx])
        role = item.get("role", "title" if idx == 1 else "content")

        t_ph = find_placeholder(slide, TITLE_TYPES)
        if t_ph:
            write_paragraphs(t_ph.text_frame, [(item.get("title", ""), 30.0 if role == "title" else 24.0, True)],
                             args.latin_font, args.cjk_font)
        else:
            tb = slide.shapes.add_textbox(int(sw * 0.06), int(sh * 0.06), int(sw * 0.88), int(sh * 0.12))
            write_paragraphs(tb.text_frame, [(item.get("title", ""), 24.0, True)], args.latin_font, args.cjk_font)
            meta["placeholder_fallbacks"].append({"slide": idx, "missing": "title"})

        figs = [f for f in item.get("figures", []) if f.get("path")]
        valid_figs = [f for f in figs if Path(f["path"]).is_file()]
        has_valid_fig = bool(valid_figs)
        layout_mode = valid_figs[0].get("placement", "side") if valid_figs else None
        lines: list[tuple[str, float, bool]] = []
        if role == "title" and item.get("subtitle"):
            lines.append((item["subtitle"], 18.0, False))
        elif item.get("claim"):
            lines.append((item["claim"], 16.0, True))
        for b in item.get("bullets", []):
            lines.append((f"• {b}", 14.5, False))

        body_target = find_placeholder(slide, {PP_PLACEHOLDER.SUBTITLE} if role == "title" else BODY_TYPES)
        if lines:
            if body_target:
                # 先读出继承几何再整体写回：python-pptx 只改 left/width 会把 top/height 清零塌缩
                b_left, b_top, b_w, b_h = body_target.left, body_target.top, body_target.width, body_target.height
                if layout_mode == "side":
                    body_target.left, body_target.top = int(sw * 0.06), b_top
                    body_target.width, body_target.height = int(sw * 0.44), b_h
                elif layout_mode == "full":
                    body_target.left, body_target.top, body_target.width = b_left, b_top, b_w
                    body_target.height = max(int(sh * 0.34) - b_top, int(Inches(0.8)))
                write_paragraphs(body_target.text_frame, lines, args.latin_font, args.cjk_font)
                if ov := estimate_overflow(body_target, "\n".join(x[0] for x in lines), 15.0):
                    meta["overflow_hints"].append({"slide": idx, **ov})
            else:
                bx, bw = int(sw * 0.06), int(sw * (0.44 if layout_mode == "side" else 0.88))
                bh = int(sh * (0.12 if layout_mode == "full" else 0.65))
                tb = slide.shapes.add_textbox(bx, int(sh * 0.22), bw, bh)
                write_paragraphs(tb.text_frame, lines, args.latin_font, args.cjk_font)
                meta["placeholder_fallbacks"].append({"slide": idx, "missing": "body"})

        for f in figs:
            if not Path(f["path"]).is_file():
                meta["missing_figures"].append({"slide": idx, "path": f["path"], "paper_ref": f.get("paper_ref")})
        if valid_figs:
            pic_ph = find_placeholder(slide, {PP_PLACEHOLDER.PICTURE})
            if pic_ph:
                rx, ry, rw, rh = pic_ph.left, pic_ph.top, pic_ph.width, pic_ph.height
                pic_ph._element.getparent().remove(pic_ph._element)
            elif layout_mode == "full":
                rx, ry, rw, rh = int(sw * 0.08), int(sh * 0.36), int(sw * 0.84), int(sh * 0.54)
            else:
                rx, ry, rw, rh = int(sw * 0.53), int(sh * 0.21), int(sw * 0.41), int(sh * 0.66)
            n, gap = len(valid_figs), int(Inches(0.12))
            for k, f in enumerate(valid_figs):  # 同页多图均分区域：side 上下堆叠，full 左右并排
                if layout_mode == "full":
                    cw = (rw - gap * (n - 1)) // n
                    box = (rx + k * (cw + gap), ry, cw, rh)
                else:
                    ch = (rh - gap * (n - 1)) // n
                    box = (rx, ry + k * (ch + gap), rw, ch)
                place_picture_fit(slide, Path(f["path"]), box, f.get("caption", ""), args.latin_font, args.cjk_font)

        if idx > 1 and not has_footer_or_num(slide):
            ft = slide.shapes.add_textbox(int(sw * 0.84), int(sh * 0.92), int(sw * 0.1), int(sh * 0.05))
            write_paragraphs(ft.text_frame, [(f"{idx}/{len(slides_spec)}", 11.0, False)], args.latin_font, args.cjk_font)

        if item.get("notes"):
            slide.notes_slide.notes_text_frame.text = item["notes"]

        meta["slide_records"].append({
            "index": idx, "layout_index": lay_idx, "layout_name": slide.slide_layout.name,
            "master_name": slide.slide_layout.slide_master.name or "Master-0", "role": role,
        })

    out_pptx = args.out_dir / "slides.pptx"
    prs.save(str(out_pptx))
    meta["render"] = {"render_available": False, "pdf_preview": None, "png_previews": []} if args.no_render else render_preview(out_pptx, args.out_dir)
    (args.out_dir / "build_meta.json").write_text(json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({"status": "ok", "slides": len(prs.slides), "render": meta["render"]["render_available"]}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
