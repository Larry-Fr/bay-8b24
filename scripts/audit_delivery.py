#!/usr/bin/env python3
"""分级硬审计 + 批量一致性检查 + 机械生成 result.json / evidence_map.json / adaptation_report.json。"""
from __future__ import annotations

import argparse
import hashlib
import io
import json
import re
import unicodedata
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.util import Emu

FIG_PAT = re.compile(r"\b(?:Fig(?:ure)?s?|FIGs?)\.?\s*([SA]?\d+(?:\.\d+)?[a-z]?)", re.I)
TAB_PAT = re.compile(r"\b(?:Tab(?:le)?s?)\.?\s*([SA]?\d+(?:\.\d+)?[a-z]?)", re.I)


def norm_text(s: str) -> str:
    s = unicodedata.normalize("NFKC", s or "").replace("\u00ad", "").replace("\u00a0", " ")
    s = re.sub(r"(\w)-\s*\n\s*(\w)", r"\1\2", s)
    return re.sub(r"\s+", " ", s).strip().lower()


def compact(s: str) -> str:
    """剥离全部空白/标点/连字符：消除中文自动折行、字间空格与 `fine-\\ntuning` 断词差异。"""
    return re.sub(r"[\W_]+", "", norm_text(s))


def read_json(p: Path | None, default: dict) -> dict:
    if p and p.is_file():
        return json.loads(p.read_text(encoding="utf-8"))
    return default


def dump_json(p: Path, data: dict) -> None:
    p.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def extract_contract_keys(case_data: dict) -> list[str]:
    oc = case_data.get("output_contract") or case_data.get("result_schema") or case_data.get("expected_output") or case_data.get("contract")
    if isinstance(oc, list):
        return [f["name"] if isinstance(f, dict) else str(f) for f in oc if f]
    if not isinstance(oc, dict):
        return []
    if isinstance(oc.get("properties"), dict) or isinstance(oc.get("required"), list):  # JSON Schema
        return list(dict.fromkeys([*(oc.get("required") or []), *(oc.get("properties") or {}).keys()]))
    fields = oc.get("fields")
    if isinstance(fields, list):
        return [f["name"] if isinstance(f, dict) else str(f) for f in fields if (f.get("name") if isinstance(f, dict) else f)]
    if isinstance(fields, dict):
        return list(fields.keys())
    return list(oc.keys())


def overlap_ratio(a: tuple[float, float, float, float], b: tuple[float, float, float, float]) -> float:
    ax1, ay1, aw, ah = a
    bx1, by1, bw, bh = b
    ix = max(0.0, min(ax1 + aw, bx1 + bw) - max(ax1, bx1))
    iy = max(0.0, min(ay1 + ah, by1 + bh) - max(ay1, by1))
    inter = ix * iy
    min_area = min(aw * ah, bw * bh)
    return inter / min_area if min_area > 0 else 0.0


def audit_pptx(pptx_path: Path, spec: dict, build_meta: dict, env: dict, max_slides: int | None) -> tuple[list[dict], list[dict], dict]:
    errors, warnings = [], []
    if not pptx_path.is_file():
        return [{"code": "MISSING_PPTX", "msg": f"找不到 {pptx_path}"}], [], {}
    try:
        prs = Presentation(str(pptx_path))
    except Exception as exc:
        return [{"code": "CORRUPT_PPTX", "msg": str(exc)}], [], {}

    n_slides = len(prs.slides)
    if n_slides == 0:
        errors.append({"code": "EMPTY_DECK", "msg": "幻灯片页数为 0"})
    if max_slides and n_slides > max_slides:
        errors.append({"code": "MAX_SLIDES_EXCEEDED", "msg": f"实际 {n_slides} 页超过上限 {max_slides}"})

    tpl_info = env.get("template") or {}
    tpl_masters = set(tpl_info.get("masters") or [])
    tpl_layouts = {l["name"] for l in (tpl_info.get("layouts") or [])}
    sw_pt, sh_pt = Emu(prs.slide_width).pt, Emu(prs.slide_height).pt

    title_xs, title_ys, body_sizes = [], [], []
    slide_reports, all_pptx_texts = [], []

    for s_idx, slide in enumerate(prs.slides, start=1):
        master_name = slide.slide_layout.slide_master.name or "Master-0"
        lay_name = slide.slide_layout.name
        if tpl_masters and master_name not in tpl_masters and lay_name not in tpl_layouts:
            errors.append({"code": "MASTER_MISMATCH", "slide": s_idx, "msg": f"母版 {master_name}/{lay_name} 非目标模板"})

        txt_boxes, pic_boxes, slide_text_parts = [], [], []
        for sh in slide.shapes:
            box = (Emu(sh.left).pt, Emu(sh.top).pt, Emu(sh.width).pt, Emu(sh.height).pt)
            if box[0] < -3.0 or box[1] < -3.0 or (box[0] + box[2]) > sw_pt + 3.0 or (box[1] + box[3]) > sh_pt + 3.0:
                errors.append({"code": "OUT_OF_BOUNDS", "slide": s_idx, "shape": sh.name, "msg": "元素越出画布边界 > 3pt"})

            if sh.shape_type == 13:  # PICTURE
                pic_boxes.append((sh.name, box))
                with Image.open(io.BytesIO(sh.image.blob)) as im:
                    pw, ph = im.size
                nat_r = pw / max(ph, 1)
                act_r = box[2] / max(box[3], 1e-6)
                distortion = abs(act_r - nat_r) / max(nat_r, 1e-6)
                if distortion > 0.03:
                    errors.append({"code": "IMAGE_DISTORTION", "slide": s_idx, "shape": sh.name,
                                   "msg": f"图片纵横比失真 {distortion*100:.1f}% (>3%)"})
            elif sh.has_text_frame:
                txt = "\n".join(p.text.strip() for p in sh.text_frame.paragraphs if p.text.strip())
                if not txt:
                    continue
                slide_text_parts.append(txt)
                is_footer = (box[1] > sh_pt * 0.88) or (sh.is_placeholder and sh.placeholder_format.type in (PP_PLACEHOLDER.SLIDE_NUMBER, PP_PLACEHOLDER.FOOTER))
                is_title = sh.is_placeholder and sh.placeholder_format.type in (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE)
                if is_title and s_idx > 1:
                    title_xs.append(round(box[0], 1))
                    title_ys.append(round(box[1], 1))
                if not is_footer:
                    txt_boxes.append((sh.name, box))
                    for p in sh.text_frame.paragraphs:
                        for r in p.runs:
                            if r.font.size is not None:
                                pt_val = r.font.size.pt
                                is_caption = box[3] < 40 and pt_val >= 10.5
                                if not is_caption:
                                    body_sizes.append(pt_val)
                                    if pt_val < 12.0:
                                        errors.append({"code": "TINY_FONT", "slide": s_idx, "msg": f"字号 {pt_val}pt < 12pt 不可读"})
                                    elif pt_val < 14.0 and not is_title:
                                        warnings.append({"code": "SMALL_BODY_FONT", "slide": s_idx, "msg": f"正文字号 {pt_val}pt < 14pt"})

        for t_name, t_box in txt_boxes:
            for p_name, p_box in pic_boxes:
                ov = overlap_ratio(t_box, p_box)
                if ov > 0.25:
                    errors.append({"code": "TEXT_IMAGE_OVERLAP", "slide": s_idx,
                                   "msg": f"文本 {t_name} 与图片 {p_name} 重叠 {ov*100:.0f}% (>25%)"})
        all_pptx_texts.append("\n".join(slide_text_parts))
        slide_reports.append({"slide": s_idx, "master": master_name, "layout": lay_name, "has_notes": bool(slide.has_notes_slide and slide.notes_slide.notes_text_frame.text.strip())})

    for mf in build_meta.get("missing_figures", []):
        errors.append({"code": "MISSING_FIGURE", "slide": mf["slide"], "msg": f"图片文件缺失: {mf['path']}"})
    for fb in build_meta.get("placeholder_fallbacks", []):
        warnings.append({"code": "PLACEHOLDER_FALLBACK", "slide": fb["slide"], "msg": f"缺少占位符 {fb['missing']} 已降级容器"})
    for oh in build_meta.get("overflow_hints", []):
        warnings.append({"code": "OVERFLOW_HINT", "slide": oh["slide"], "msg": f"估算文本高度 {oh['est_height_pt']}pt > {oh['avail_height_pt']}pt"})

    x_spread = round(max(title_xs) - min(title_xs), 1) if len(title_xs) > 1 else 0.0
    y_spread = round(max(title_ys) - min(title_ys), 1) if len(title_ys) > 1 else 0.0
    if x_spread > 5.0 or y_spread > 5.0:
        warnings.append({"code": "TITLE_POS_DRIFT", "msg": f"内容页标题坐标极差 X={x_spread}pt, Y={y_spread}pt (>5pt)"})

    paper_refs = ((env.get("paper") or {}).get("paper_refs") or {})
    known_figs = set(paper_refs.get("figures") or [])
    known_tabs = set(paper_refs.get("tables") or [])
    if known_figs or known_tabs:
        for idx, s in enumerate(spec.get("slides", []), start=1):
            blob = " ".join([s.get("claim", ""), *s.get("bullets", []), s.get("notes", "")])
            for m in FIG_PAT.finditer(blob):
                ref = f"Fig. {m.group(1)}"
                if ref not in known_figs and re.sub(r"[a-z]$", "", ref) not in known_figs:
                    errors.append({"code": "UNKNOWN_FIG_REF", "slide": idx, "msg": f"引用了源材料不存在的 {ref}"})
            for m in TAB_PAT.finditer(blob):
                ref = f"Table {m.group(1)}"
                if ref not in known_tabs and re.sub(r"[a-z]$", "", ref) not in known_tabs:
                    errors.append({"code": "UNKNOWN_TABLE_REF", "slide": idx, "msg": f"引用了源材料不存在的 {ref}"})

    render = build_meta.get("render") or {}
    if render.get("render_available"):
        if render.get("pdf_pages") != n_slides:
            errors.append({"code": "RENDER_PAGE_MISMATCH", "msg": f"PPTX {n_slides}页 vs PDF {render.get('pdf_pages')}页"})
        # 按段落去空白后做 8 字符滑窗比对：正常折行不误判，真实截断/丢字仍拦截
        pdf_blob = compact(" ".join(render.get("pdf_texts") or []))
        grams = [u[i:i + 8] for u in map(compact, "\n".join(all_pptx_texts).splitlines()) if len(u) >= 4
                 for i in range(0, max(1, len(u) - 7), 4)]
        if grams:
            miss_ratio = sum(1 for g in grams if g not in pdf_blob) / len(grams)
            if miss_ratio > 0.25:
                errors.append({"code": "RENDER_TEXT_LOSS", "msg": f"PDF 渲染丢失 {miss_ratio*100:.0f}% 词元"})
    else:
        warnings.append({"code": "NO_RENDER_PREVIEW", "msg": "环境无 soffice，未执行 PDF/PNG 渲染校验"})

    stats = {
        "slide_count": n_slides, "title_x_spread_pt": x_spread, "title_y_spread_pt": y_spread,
        "min_font_pt": min(body_sizes) if body_sizes else None, "slides": slide_reports,
    }
    return errors, warnings, stats


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--spec", type=Path, required=True)
    ap.add_argument("--pptx", type=Path, required=True)
    ap.add_argument("--build-meta", type=Path, required=True)
    ap.add_argument("--env-profile", type=Path)
    ap.add_argument("--case-json", type=Path)
    ap.add_argument("--out-dir", type=Path, default=Path("/app/output"))
    args = ap.parse_args()

    args.out_dir.mkdir(parents=True, exist_ok=True)
    spec = read_json(args.spec, {})
    build_meta = read_json(args.build_meta, {})
    env = read_json(args.env_profile, {})
    case_data = read_json(args.case_json, {})
    max_slides = case_data.get("max_slides") or env.get("max_slides")

    errors, warnings, stats = audit_pptx(args.pptx, spec, build_meta, env, max_slides)

    p_txt_path = Path(env["paper_text_path"]) if env.get("paper_text_path") else None
    norm_paper = norm_text(p_txt_path.read_text(encoding="utf-8", errors="ignore")) if p_txt_path and p_txt_path.is_file() else ""
    compact_paper = compact(norm_paper)
    ev_entries = []
    for i, s in enumerate(spec.get("slides", []), start=1):
        ev = s.get("evidence") or {}
        anchor = ev.get("verbatim_anchor") or ""
        hit = bool(anchor) and (norm_text(anchor) in norm_paper or (len(compact(anchor)) >= 6 and compact(anchor) in compact_paper))
        anchor_status = "not_applicable" if not norm_paper else ("verified" if hit else "unverified")
        ev_entries.append({"slide": i, "title": s.get("title"), "claim": s.get("claim"),
                           "figure_refs": ev.get("figure_refs", []), "table_refs": ev.get("table_refs", []),
                           "page_numbers": ev.get("page_numbers", []), "verbatim_anchor": anchor, "anchor_status": anchor_status})
    ev_map = {"schema_version": "1.0", "entries": ev_entries}
    dump_json(args.out_dir / "evidence_map.json", ev_map)

    report = {"errors": errors, "warnings": warnings, "consistency": stats,
              "template_mode": build_meta.get("template_mode"), "fonts": env.get("fonts", {})}
    dump_json(args.out_dir / "adaptation_report.json", report)

    render = build_meta.get("render") or {}
    has_uncertainty = bool(spec.get("uncertainty"))
    status = "failed" if errors else ("success" if render.get("render_available") and not has_uncertainty else "partial")
    limits = [w["msg"] for w in warnings if w["code"] in ("NO_RENDER_PREVIEW", "PLACEHOLDER_FALLBACK")]

    result = {
        "case_id": case_data.get("case_id") or env.get("case_id") or "unknown",
        "status": status,
        "status_detail": f"审计完成: {len(errors)} ERROR, {len(warnings)} WARN。",
        "deck": {"title": spec.get("deck_title"), "audience": spec.get("audience"),
                 "time_minutes": spec.get("time_minutes"), "slide_count_actual": stats.get("slide_count", 0),
                 "slides": spec.get("slides", [])},
        "evidence_map": ev_map,
        "deliverables": {
            "pptx": "slides.pptx", "pdf_preview": render.get("pdf_preview"),
            "png_previews": render.get("png_previews", []),
            "evidence_map": "evidence_map.json", "adaptation_report": "adaptation_report.json",
        },
        "template": {"mode": build_meta.get("template_mode"), "path": build_meta.get("template_path")},
        "rendering": {"checked": bool(render.get("render_available") and not errors), **render},
        "sources": [x for x in [((env.get("paper") or {}).get("source")), build_meta.get("template_path"), str(args.spec)] if x],
        "uncertainty": spec.get("uncertainty", []),
        "change_records": [{"step": "adapt_and_audit", "template_mode": build_meta.get("template_mode"),
                            "errors": len(errors), "warnings": len(warnings)}],
        "limits": limits,
    }
    derived = {"deck_title": spec.get("deck_title"), "title": spec.get("deck_title"), "slides": spec.get("slides", []),
               "slide_count": stats.get("slide_count", 0), "pptx_path": "slides.pptx", "pptx": "slides.pptx",
               "pdf_preview": render.get("pdf_preview"), "png_previews": render.get("png_previews", []),
               "adaptation_report": report, "change_log": result["change_records"]}
    contract_notes = []
    for key in extract_contract_keys(case_data):
        if key in result:
            continue
        if key in derived:
            result[key] = derived[key]
        else:
            result[key] = None
            contract_notes.append(f"{key}: 无法从运行产物机械派生，已置 null")
    if contract_notes:
        result["_contract_note"] = contract_notes
    dump_json(args.out_dir / "result.json", result)

    print(json.dumps({"error_count": len(errors), "warning_count": len(warnings), "status": status, "errors": errors[:5]}, ensure_ascii=False))
    return 1 if errors else 0


if __name__ == "__main__":
    raise SystemExit(main())
