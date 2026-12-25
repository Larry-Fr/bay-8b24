#!/usr/bin/env python3
"""Native python-pptx authoring toolkit with OOXML safety, theme polarity, and evidence recording."""
from __future__ import annotations

import copy
import re
import tempfile
from pathlib import Path
from typing import Any

from ooxml_inspect import EMU_PER_PT, inspect_pptx, normalize_template

try:
    from pptx import Presentation
    from pptx.chart.data import CategoryChartData
    from pptx.dml.color import RGBColor
    from pptx.enum.chart import XL_CHART_TYPE
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    from pptx.enum.text import PP_ALIGN
    from pptx.oxml.ns import qn
    from pptx.util import Pt
except ImportError as _exc:  # pragma: no cover
    Presentation = None  # type: ignore
    _PPTX_ERR = _exc

ALIGN_MAP = {"left": 1, "center": 2, "right": 3, "justify": 4}
CHART_KINDS = {"COLUMN_CLUSTERED": 51, "BAR_CLUSTERED": 57, "LINE": 4, "LINE_MARKERS": 65, "PIE": 5}
ROLE_TYPES = {
    "title": {"TITLE", "CENTER_TITLE"}, "subtitle": {"SUBTITLE"},
    "body": {"BODY", "OBJECT"}, "figure": {"PICTURE", "OBJECT"},
    "table": {"TABLE", "OBJECT"}, "chart": {"CHART", "OBJECT"},
}
PROTECTED_TEXT = re.compile(r"(?i)(confidential|copyright|©|all rights reserved|university|college|institute|大学|学院|实验室)")


def _rgb(hex6: str) -> Any:
    h = re.sub(r"[^0-9A-Fa-f]", "", hex6 or "183B57")
    h = h if len(h) == 6 else "183B57"
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def _set_alt_text(shape: Any, alt: str) -> None:
    if alt:
        cnv = shape._element.find(".//" + qn("p:cNvPr"))
        if cnv is not None:
            cnv.set("descr", alt)


def _set_dual_fonts(run: Any, latin: str | None, ea: str | None) -> None:
    rpr = run._r.get_or_add_rPr()
    for tag, face in (("a:latin", latin), ("a:ea", ea)):
        if not face:
            continue
        if tag == "a:latin":
            run.font.name = face
        el = rpr.find(qn(tag))
        if el is None:
            el = rpr.makeelement(qn(tag))
            rpr.append(el)
        el.set("typeface", face)


def by_id(slide: Any, shape_id: int) -> Any:
    for sh in slide.shapes:
        if sh.shape_id == shape_id:
            return sh
    raise KeyError(f"Shape id {shape_id} not found on slide")


def frame(shape: Any) -> tuple[float, float, float, float]:
    """Read effective (left, top, width, height) in pt, falling back to layout placeholder geometry."""
    vals = [shape.left, shape.top, shape.width, shape.height]
    if any(v is None for v in vals) and getattr(shape, "is_placeholder", False):
        try:
            lph = shape.part.slide.slide_layout.placeholders[shape.placeholder_format.idx]
            vals = [v if v is not None else lv for v, lv in zip(vals, (lph.left, lph.top, lph.width, lph.height))]
        except Exception:
            pass
    return tuple(round((v or 0) / EMU_PER_PT, 2) for v in vals)  # type: ignore


def move(shape: Any, box: tuple[float, float, float, float]) -> None:
    """Atomically write all 4 coordinates (pt) to prevent python-pptx top/height zeroing."""
    x, y, w, h = box
    shape.left, shape.top, shape.width, shape.height = Pt(x), Pt(y), Pt(max(w, 1.0)), Pt(max(h, 1.0))


def put(
    shape: Any, words: str | list[str], size: float | None = None, color: str | None = None,
    bold: bool | None = None, latin: str | None = None, ea: str | None = None,
    box: tuple[float, float, float, float] | None = None, align: str | None = None,
) -> Any:
    """Replace text while preserving inherited first-paragraph/run formatting and 4-coord geometry."""
    if box is not None:
        move(shape, box)
    tf = shape.text_frame
    tf.word_wrap = True
    lines = (words if isinstance(words, list) else str(words).splitlines()) or [""]
    r0 = tf.paragraphs[0].runs[0]._r.find(qn("a:rPr")) if (tf.paragraphs and tf.paragraphs[0].runs) else None
    base_rpr = copy.deepcopy(r0) if r0 is not None else None
    p0 = tf.paragraphs[0]._p.find(qn("a:pPr")) if tf.paragraphs else None
    base_ppr = copy.deepcopy(p0) if p0 is not None else None

    tf.clear()
    is_ph = getattr(shape, "is_placeholder", False)
    for i, raw in enumerate(lines):
        line = re.sub(r"^\s*[•·▪◦]\s+", "", raw) if is_ph else raw
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        if base_ppr is not None and p._p.find(qn("a:pPr")) is None:
            p._p.insert(0, copy.deepcopy(base_ppr))
        if align and align.lower() in ALIGN_MAP:
            p.alignment = PP_ALIGN(ALIGN_MAP[align.lower()])
        run = p.add_run()
        run.text = line
        if base_rpr is not None:
            old = run._r.find(qn("a:rPr"))
            if old is not None:
                run._r.remove(old)
            run._r.insert(0, copy.deepcopy(base_rpr))
        if size is not None:
            run.font.size = Pt(size)
        if color is not None:
            run.font.color.rgb = _rgb(color)
        if bold is not None:
            run.font.bold = bold
        if latin or ea:
            _set_dual_fonts(run, latin, ea)
    return shape


def text(slide: Any, box: tuple[float, float, float, float], words: str | list[str], **style: Any) -> Any:
    x, y, w, h = box
    tb = slide.shapes.add_textbox(Pt(x), Pt(y), Pt(w), Pt(h))
    tf = tb.text_frame
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Pt(2)
    return put(tb, words, **style)


def _target_box(target: Any) -> tuple[float, float, float, float]:
    if isinstance(target, (tuple, list)) and len(target) == 4:
        return tuple(float(v) for v in target)  # type: ignore
    box = frame(target)
    if getattr(target, "has_text_frame", False):
        target.text_frame.clear()
    return box


def picture(slide: Any, source: str | Path, target: Any, alt: str = "") -> Any:
    """Aspect-ratio-locked contain-fit into an empty placeholder or (x,y,w,h) pt box."""
    from PIL import Image  # type: ignore
    src = Path(source)
    if not src.is_file():
        raise FileNotFoundError(f"Figure image not found: {src}")
    with Image.open(src) as im:
        iw, ih = im.size
    x, y, w, h = _target_box(target)
    scale = min(w / max(iw, 1), h / max(ih, 1))
    ww, hh = iw * scale, ih * scale
    pic = slide.shapes.add_picture(str(src), Pt(x + (w - ww) / 2), Pt(y + (h - hh) / 2), Pt(ww), Pt(hh))
    _set_alt_text(pic, alt or src.stem)
    return pic


def table(
    slide: Any, grid: list[list[Any]], target: Any, widths: list[float] | None = None,
    size: float = 13.5, head: str | None = None, ink: str | None = None, tint: str | None = None,
    dark_mode: bool = False, ea: str | None = None, latin: str | None = None, alt: str = "",
) -> Any:
    """Create a native editable PowerPoint table with theme-polarity-safe contrast."""
    if not grid or not grid[0]:
        raise ValueError("Table grid must be non-empty")
    nrows, ncols = len(grid), max(len(r) for r in grid)
    x, y, w, h = _target_box(target)
    gf = slide.shapes.add_table(nrows, ncols, Pt(x), Pt(y), Pt(w), Pt(h))
    _set_alt_text(gf, alt or f"Table {nrows}x{ncols}")
    tbl = gf.table
    weights = widths if widths and len(widths) == ncols else [1.0] * ncols
    total_w = sum(weights) or float(ncols)
    for ci, wt in enumerate(weights):
        tbl.columns[ci].width = Pt(w * wt / total_w)

    head_bg = head or ("3B82F6" if dark_mode else "2B5B84")
    body_fg = ink or ("F1F5F9" if dark_mode else "142A3B")
    even_bg = tint or ("1E293B" if dark_mode else "EEF4F8")
    odd_bg = "0F172A" if dark_mode else "FFFFFF"
    for ri, row in enumerate(grid):
        for ci in range(ncols):
            cell = tbl.cell(ri, ci)
            cell.fill.solid()
            cell.fill.fore_color.rgb = _rgb(head_bg if ri == 0 else (even_bg if ri % 2 == 1 else odd_bg))
            put(cell, str(row[ci]) if ci < len(row) else "", size=size, color=("FFFFFF" if ri == 0 else body_fg), bold=(ri == 0), latin=latin, ea=ea)
    return tbl


def chart(
    slide: Any, kind: str, categories: list[str], series: dict[str, list[float]],
    target: Any, title: str | None = None, alt: str = "",
) -> Any:
    """Insert a native editable chart with embedded Excel workbook."""
    data = CategoryChartData()
    data.categories = categories
    for sname, svals in series.items():
        data.add_series(sname, svals)
    ctype = XL_CHART_TYPE(CHART_KINDS.get(kind.upper(), 51))
    if isinstance(target, (tuple, list)) and len(target) == 4:
        x, y, w, h = (float(v) for v in target)
        gf = slide.shapes.add_chart(ctype, Pt(x), Pt(y), Pt(w), Pt(h), data)
    elif getattr(target, "is_placeholder", False) and hasattr(target, "insert_chart"):
        gf = target.insert_chart(ctype, data)
    else:
        x, y, w, h = frame(target)
        gf = slide.shapes.add_chart(ctype, Pt(x), Pt(y), Pt(w), Pt(h), data)
    _set_alt_text(gf, alt or title or "Chart")
    ch = gf.chart
    if title:
        ch.has_title = True
        ch.chart_title.text_frame.text = title
    ch.has_legend = len(series) > 1
    return ch


def carry(slide: Any, src_shape: Any, box: tuple[float, float, float, float]) -> Any:
    """Migrate a native table, picture, or standalone shape/group from a starting deck."""
    if src_shape.has_table:
        return table(slide, [[c.text for c in r.cells] for r in src_shape.table.rows], box)
    if src_shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
        with tempfile.NamedTemporaryFile(suffix=f".{src_shape.image.ext or 'png'}", delete=False) as tf:
            tf.write(src_shape.image.blob)
            tmp = Path(tf.name)
        try:
            return picture(slide, tmp, box, alt=src_shape.name)
        finally:
            tmp.unlink(missing_ok=True)
    el = copy.deepcopy(src_shape._element)
    max_id = max((s.shape_id for s in slide.shapes), default=1)
    for cnv in el.iter(qn("p:cNvPr")):
        max_id += 1
        cnv.set("id", str(max_id))
    slide.shapes._spTree.append(el)
    move(slide.shapes[-1], box)
    return slide.shapes[-1]


def record(
    result: dict[str, Any], slide: Any, number: int, talk: str, claim: str, source_loc: str, change: str,
    seconds: int | None = None, transition: str = "", conditions: str = "", kind: str = "measured",
    quote: str = "", checks: list[dict[str, Any]] | None = None, uncertainty: str = "",
) -> None:
    """Write speaker notes, evidence_map, and change_records consistently in one call."""
    parts = [talk.strip()]
    if transition.strip():
        parts.append(f"[Transition] {transition.strip()}")
    if seconds is not None:
        parts.append(f"[Pacing] ~{seconds}s")
    slide.notes_slide.notes_text_frame.text = "\n".join(p for p in parts if p)
    ev: dict[str, Any] = {"slide": number, "claim": claim, "source_loc": source_loc, "kind": kind}
    for k, v in (("conditions", conditions), ("quote", quote), ("seconds", seconds), ("checks", checks), ("uncertainty", uncertainty)):
        if v not in (None, "", []):
            ev[k] = v
    result.setdefault("evidence_map", []).append(ev)
    result.setdefault("change_records", []).append({"slide": number, "change": change})


class DeckBook:
    """Template-faithful slide container supporting new-from-template and in-place modes."""

    def __init__(self, template_path: str | Path, mode: str = "new", work_dir: str | Path | None = None) -> None:
        if Presentation is None:
            raise RuntimeError(f"python-pptx is required for DeckBook authoring: {_PPTX_ERR}")
        src = Path(template_path)
        norm = normalize_template(src, Path(work_dir) if work_dir else src.parent)
        self.meta = inspect_pptx(norm)
        m0 = self.meta["masters"][0] if self.meta["masters"] else {}
        self.dark_mode = bool(m0.get("bg_dark_hint") or any(t.get("polarity") == "dark" for t in m0.get("themes", [])))
        self.mode = mode
        self._sample_prs = Presentation(str(norm))
        self.prs = Presentation(str(norm))
        self.review: list[str] = []
        if mode == "new":
            sld_ids = self.prs.slides._sldIdLst
            for ref in list(sld_ids):
                self.prs.part.drop_rel(ref.rId)
                sld_ids.remove(ref)

    def add(self, master_idx: int = 0, layout_idx: int = 0) -> Any:
        return self.prs.slides.add_slide(self.prs.slide_masters[master_idx].slide_layouts[layout_idx])

    def page(self, sample_no: int = 1, auto: bool = True, keep: list[int] | None = None, number: int | None = None) -> Any:
        """Create a slide inheriting sample_no's exact master/layout and optional edge furniture."""
        samples = self.meta["slides"]
        if not samples or not (1 <= sample_no <= len(samples)):
            return self.add(0, 0)
        smeta = samples[sample_no - 1]
        mi, li = max(smeta["master_index"], 0), max(smeta["layout_index"], 0)
        slide = self.add(mi, li)
        lmeta = next((l for l in self.meta["layouts"] if l["master_index"] == mi and l["layout_index"] == li), {})
        has_dyn = bool(lmeta.get("has_dynamic_slidenum"))
        keep_ids = set(keep) if keep is not None else (set(smeta["furniture_ids"]) if auto else set())
        folio_ids = set(smeta["folio_ids"])
        if keep_ids:
            for sh in self._sample_prs.slides[sample_no - 1].shapes:
                if sh.shape_id not in keep_ids or getattr(sh, "is_placeholder", False):
                    continue
                if sh.shape_id in folio_ids and has_dyn:
                    continue
                if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                    carry(slide, sh, frame(sh))
                elif sh.has_text_frame:
                    txt = sh.text.strip()
                    if sh.shape_id in folio_ids and number is not None and not PROTECTED_TEXT.search(txt):
                        slide.shapes._spTree.append(copy.deepcopy(sh._element))
                        put(slide.shapes[-1], f"{number:02d}" if len(txt) >= 2 else str(number))
                    elif sh.shape_id not in folio_ids:
                        slide.shapes._spTree.append(copy.deepcopy(sh._element))
        return slide

    def slot(self, slide: Any, role: str) -> Any | None:
        want = ROLE_TYPES.get(role.lower(), {"BODY", "OBJECT"})
        for ph in slide.placeholders:
            ptype = str(ph.placeholder_format.type).split(".")[-1].split(" ")[0]
            if ptype in want and not (ph.has_text_frame and ph.text.strip()):
                return ph
        self.review.append(f"No empty placeholder for role={role} on layout={slide.slide_layout.name}")
        return None

    def region(self, slide: Any, role: str = "figure") -> tuple[float, float, float, float]:
        """Compute safe non-overlapping content box (pt) below title and occupied shapes."""
        sw, sh = self.meta["size_pt"]
        mx, top_y, bot_y = round(sw * 0.055, 1), round(sh * 0.19, 1), round(sh * 0.90, 1)
        occ = []
        for s in slide.shapes:
            if s.has_text_frame and not s.text.strip():
                continue
            bx, by, bw, bh = frame(s)
            if bw <= 1 or bh <= 1:
                continue
            if by < sh * 0.22 and by + bh < sh * 0.35:
                top_y = max(top_y, by + bh + 10.0)
            elif by < sh * 0.85:
                occ.append((bx, by, bw, bh))
        if not occ:
            return (mx, top_y, sw - 2 * mx, max(bot_y - top_y, 80.0))
        max_r = max(x + w for x, _, w, _ in occ)
        max_b = max(y + h for _, y, _, h in occ)
        if max_r < sw * 0.58:
            rx = max_r + 14.0
            return (rx, top_y, max(sw - mx - rx, 120.0), max(bot_y - top_y, 100.0))
        ry = min(max_b + 12.0, bot_y - 90.0)
        return (mx, ry, sw - 2 * mx, max(bot_y - ry, 90.0))

    def capacity(self, shape: Any, pt: float = 16.0) -> dict[str, Any]:
        _, _, w, h = frame(shape)
        txt = shape.text if getattr(shape, "has_text_frame", False) else ""
        lines = sum(
            max(1, int(sum(pt * (1.0 if ord(ch) > 127 else 0.56) for ch in para) / max(w - 12.0, pt)) + 1)
            for para in (txt.splitlines() or [""])
        )
        max_lines = max(1, int((h - 8.0) / max(pt * 1.32, 1.0)))
        return {"lines": lines, "max_lines": max_lines, "review": lines > max_lines, "box_pt": [w, h]}

    def clean_empty_placeholders(self) -> int:
        removed = 0
        for slide in self.prs.slides:
            for ph in list(slide.placeholders):
                ptype = str(ph.placeholder_format.type).split(".")[-1].split(" ")[0]
                if ptype not in ("FOOTER", "DATE", "SLIDE_NUMBER") and ph.has_text_frame and not ph.text.strip():
                    if ph._element.getparent() is not None:
                        ph._element.getparent().remove(ph._element)
                        removed += 1
        return removed
