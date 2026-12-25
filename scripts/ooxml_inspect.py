#!/usr/bin/env python3
"""Pure-stdlib OOXML inspection for PPTX/POTX/POTM templates and starting decks."""
from __future__ import annotations

import hashlib
import io
import posixpath
import re
import zipfile
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET

EMU_PER_PT = 12700.0
NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
    "x": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
}
PH_TYPES = {
    "title": "TITLE", "ctrTitle": "CENTER_TITLE", "subTitle": "SUBTITLE", "body": "BODY",
    "obj": "OBJECT", "pic": "PICTURE", "tbl": "TABLE", "chart": "CHART",
    "ftr": "FOOTER", "dt": "DATE", "sldNum": "SLIDE_NUMBER",
}


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def sha256_file(path: Path) -> str:
    return sha256_bytes(path.read_bytes())


def canonical_xml_hash(data: bytes) -> str:
    try:
        root = ET.fromstring(data)
        for el in root.iter():
            if el.text is not None and not el.text.strip():
                el.text = ""
            if el.tail is not None and not el.tail.strip():
                el.tail = ""
        return sha256_bytes(ET.tostring(root, encoding="utf-8"))
    except ET.ParseError:
        return sha256_bytes(data)


def normalize_template(src: Path, work_dir: Path) -> Path:
    """Convert .potx/.potm into a clean working .pptx copy without mutating src."""
    ext = src.suffix.lower()
    if ext == ".pptx":
        return src
    work_dir.mkdir(parents=True, exist_ok=True)
    dst = work_dir / f"{src.stem}_normalized.pptx"
    with zipfile.ZipFile(src, "r") as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            if ext == ".potm" and info.filename.lower().endswith("vbaproject.bin"):
                continue
            raw = zin.read(info.filename)
            if info.filename == "[Content_Types].xml":
                txt = raw.decode("utf-8", errors="replace")
                for old in (
                    "presentationml.template.main+xml",
                    "presentationml.template.macroEnabled.main+xml",
                    "presentationml.presentation.macroEnabled.main+xml",
                ):
                    txt = txt.replace(old, "presentationml.presentation.main+xml")
                raw = txt.encode("utf-8")
            zout.writestr(info, raw)
    return dst


def _read_rels(zf: zipfile.ZipFile, part: str) -> dict[str, dict[str, Any]]:
    d, f = posixpath.split(part)
    rp = posixpath.join(d, "_rels", f"{f}.rels") if d else f"_rels/{f}.rels"
    if rp not in zf.namelist():
        return {}
    out: dict[str, dict[str, Any]] = {}
    base = posixpath.dirname(part)
    for rel in ET.fromstring(zf.read(rp)).findall("rel:Relationship", NS):
        mode = rel.attrib.get("TargetMode", "")
        target = rel.attrib.get("Target", "")
        resolved = target if mode == "External" else posixpath.normpath(posixpath.join(base, target)).lstrip("/")
        out[rel.attrib.get("Id", "")] = {"type": rel.attrib.get("Type", ""), "target": resolved, "external": mode == "External"}
    return out


def _xfrm_pt(el: ET.Element | None) -> list[float] | None:
    if el is None:
        return None
    xfrm = el.find(".//a:xfrm", NS)
    if xfrm is None:
        return None
    off, ext = xfrm.find("a:off", NS), xfrm.find("a:ext", NS)
    if off is None or ext is None:
        return None
    try:
        vals = [int(off.attrib["x"]), int(off.attrib["y"]), int(ext.attrib["cx"]), int(ext.attrib["cy"])]
        return [round(v / EMU_PER_PT, 1) for v in vals]
    except (KeyError, ValueError):
        return None


def _text_of(el: ET.Element) -> str:
    return "\n".join("".join(t.text or "" for t in p.findall(".//a:t", NS)) for p in el.findall(".//a:p", NS)).strip()


def _luminance(hex6: str) -> float:
    h = re.sub(r"[^0-9A-Fa-f]", "", hex6 or "")
    if len(h) != 6:
        return 1.0
    r, g, b = (int(h[i:i + 2], 16) / 255.0 for i in (0, 2, 4))
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def _parse_theme(zf: zipfile.ZipFile, theme_part: str) -> dict[str, Any]:
    if theme_part not in zf.namelist():
        return {"part": theme_part, "hash": None, "fonts": {}, "colors": {}, "polarity": "light"}
    raw = zf.read(theme_part)
    root = ET.fromstring(raw)
    fonts: dict[str, str] = {}
    fs = root.find(".//a:fontScheme", NS)
    if fs is not None:
        for role, tag in (("major", "majorFont"), ("minor", "minorFont")):
            node = fs.find(f"a:{tag}", NS)
            if node is not None:
                for sc in ("latin", "ea"):
                    sn = node.find(f"a:{sc}", NS)
                    if sn is not None and sn.attrib.get("typeface"):
                        fonts[f"{role}_{sc}"] = sn.attrib["typeface"]
    colors: dict[str, str] = {}
    cs = root.find(".//a:clrScheme", NS)
    if cs is not None:
        for key in ("dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6"):
            cn = cs.find(f"a:{key}", NS)
            if cn is None:
                continue
            srgb, sys_c = cn.find("a:srgbClr", NS), cn.find("a:sysClr", NS)
            if srgb is not None and srgb.attrib.get("val"):
                colors[key] = srgb.attrib["val"].upper()
            elif sys_c is not None and sys_c.attrib.get("lastClr"):
                colors[key] = sys_c.attrib["lastClr"].upper()
    polarity = "dark" if _luminance(colors.get("lt1", "FFFFFF")) < 0.35 else "light"
    return {"part": theme_part, "hash": canonical_xml_hash(raw), "fonts": fonts, "colors": colors, "polarity": polarity}


def _extract_placeholders(root: ET.Element) -> list[dict[str, Any]]:
    slots = []
    for sp in root.findall(".//p:spTree/*", NS):
        ph = sp.find(".//p:nvPr/p:ph", NS)
        if ph is None:
            continue
        nv = sp.find(".//p:cNvPr", NS)
        raw_t = ph.attrib.get("type", "body")
        slots.append({
            "idx": int(ph.attrib.get("idx", "0")),
            "type": PH_TYPES.get(raw_t, raw_t.upper()),
            "name": nv.attrib.get("name", "") if nv is not None else "",
            "box_pt": _xfrm_pt(sp),
            "has_dynamic_slidenum": any(f.attrib.get("type") == "slidenum" for f in sp.findall(".//a:fld", NS)),
        })
    return slots


def _read_embedded_xlsx(zf: zipfile.ZipFile, xlsx_part: str) -> dict[str, Any]:
    if xlsx_part not in zf.namelist():
        return {"part": xlsx_part, "error": "missing"}
    raw = zf.read(xlsx_part)
    info: dict[str, Any] = {"part": xlsx_part, "sha256": sha256_bytes(raw), "rows": []}
    try:
        with zipfile.ZipFile(io.BytesIO(raw)) as xz:
            shared: list[str] = []
            if "xl/sharedStrings.xml" in xz.namelist():
                sr = ET.fromstring(xz.read("xl/sharedStrings.xml"))
                shared = ["".join(t.text or "" for t in si.findall(".//x:t", NS)) for si in sr.findall("x:si", NS)]
            sheets = sorted(n for n in xz.namelist() if re.match(r"xl/worksheets/sheet\d+\.xml$", n))
            if sheets:
                sh = ET.fromstring(xz.read(sheets[0]))
                for row in sh.findall(".//x:sheetData/x:row", NS)[:40]:
                    vals = []
                    for c in row.findall("x:c", NS):
                        ct, v, is_el = c.attrib.get("t", ""), c.find("x:v", NS), c.find("x:is", NS)
                        if ct == "s" and v is not None and v.text is not None:
                            i = int(v.text)
                            vals.append(shared[i] if 0 <= i < len(shared) else v.text)
                        elif ct == "inlineStr" and is_el is not None:
                            vals.append("".join(t.text or "" for t in is_el.findall(".//x:t", NS)))
                        else:
                            vals.append(v.text if v is not None and v.text is not None else "")
                    info["rows"].append(vals)
    except Exception as exc:
        info["error"] = str(exc)
    return info


def _parse_chart(zf: zipfile.ZipFile, chart_part: str) -> dict[str, Any]:
    if chart_part not in zf.namelist():
        return {"part": chart_part, "error": "missing"}
    root = ET.fromstring(zf.read(chart_part))
    series_out = []
    for ser in root.findall(".//c:ser", NS):
        nf = ser.find(".//c:val//c:formatCode", NS)
        series_out.append({
            "name": "".join(t.text or "" for t in ser.findall(".//c:tx//c:v", NS)).strip(),
            "categories": [pt.text or "" for pt in ser.findall(".//c:cat//c:pt/c:v", NS)],
            "values": [pt.text or "" for pt in ser.findall(".//c:val//c:pt/c:v", NS)],
            "format_code": nf.text if nf is not None and nf.text else "",
        })
    axis_fmts = [a.attrib.get("formatCode", "") for a in root.findall(".//c:valAx/c:numFmt", NS)]
    rels = _read_rels(zf, chart_part)
    wb = next((_read_embedded_xlsx(zf, r["target"]) for r in rels.values() if not r["external"] and r["target"].lower().endswith(".xlsx")), None)
    return {"part": chart_part, "series": series_out, "axis_num_fmts": axis_fmts, "workbook": wb}


def inspect_pptx(path: Path, extract_media_dir: Path | None = None) -> dict[str, Any]:
    """Deep pure-stdlib inspection of a PPTX/POTX/POTM file."""
    with zipfile.ZipFile(path, "r") as zf:
        if zf.testzip() is not None or "ppt/presentation.xml" not in zf.namelist():
            raise ValueError(f"Invalid OOXML presentation: {path}")
        pres = ET.fromstring(zf.read("ppt/presentation.xml"))
        pres_rels = _read_rels(zf, "ppt/presentation.xml")
        sz = pres.find("p:sldSz", NS)
        w_emu = int(sz.attrib.get("cx", 12192000)) if sz is not None else 12192000
        h_emu = int(sz.attrib.get("cy", 6858000)) if sz is not None else 6858000
        w_pt, h_pt = round(w_emu / EMU_PER_PT, 1), round(h_emu / EMU_PER_PT, 1)

        masters_out: list[dict[str, Any]] = []
        layouts_out: list[dict[str, Any]] = []
        layout_lookup: dict[str, dict[str, Any]] = {}

        for mi, mid in enumerate(pres.findall("p:sldMasterIdLst/p:sldMasterId", NS)):
            mpart = pres_rels.get(mid.attrib.get(f"{{{NS['r']}}}id", ""), {}).get("target", "")
            if not mpart or mpart not in zf.namelist():
                continue
            mraw = zf.read(mpart)
            mroot, mrels, mhash = ET.fromstring(mraw), _read_rels(zf, mpart), canonical_xml_hash(mraw)
            m_bg_dark = any(
                s.attrib.get("val", "").upper() in ("000000", "0D1B2A", "102030", "111827")
                for s in mroot.findall("p:cSld/p:bg//a:srgbClr", NS)
            )
            themes = [_parse_theme(zf, r["target"]) for r in mrels.values() if not r["external"] and r["type"].endswith("/theme")]
            m_has_sn = any(f.attrib.get("type") == "slidenum" for f in mroot.findall(".//a:fld", NS))
            masters_out.append({
                "master_index": mi, "part": mpart, "hash": mhash, "themes": themes,
                "has_dynamic_slidenum": m_has_sn, "bg_dark_hint": m_bg_dark, "placeholders": _extract_placeholders(mroot),
            })
            for li, lid in enumerate(mroot.findall("p:sldLayoutIdLst/p:sldLayoutId", NS)):
                lpart = mrels.get(lid.attrib.get(f"{{{NS['r']}}}id", ""), {}).get("target", "")
                if not lpart or lpart not in zf.namelist():
                    continue
                lraw = zf.read(lpart)
                lroot = ET.fromstring(lraw)
                csld = lroot.find("p:cSld", NS)
                lslots = _extract_placeholders(lroot)
                linfo = {
                    "master_index": mi, "layout_index": li, "part": lpart,
                    "name": csld.attrib.get("name", f"Layout {li}") if csld is not None else f"Layout {li}",
                    "layout_hash": canonical_xml_hash(lraw), "master_hash": mhash,
                    "theme_hashes": [t["hash"] for t in themes if t.get("hash")],
                    "has_dynamic_slidenum": m_has_sn or any(s["has_dynamic_slidenum"] for s in lslots),
                    "placeholders": lslots,
                }
                layouts_out.append(linfo)
                layout_lookup[lpart] = linfo

        slides_out: list[dict[str, Any]] = []
        for si, sid_el in enumerate(pres.findall("p:sldIdLst/p:sldId", NS), 1):
            spart = pres_rels.get(sid_el.attrib.get(f"{{{NS['r']}}}id", ""), {}).get("target", "")
            if not spart or spart not in zf.namelist():
                continue
            sroot, srels = ET.fromstring(zf.read(spart)), _read_rels(zf, spart)
            lpart = next((r["target"] for r in srels.values() if not r["external"] and r["type"].endswith("/slideLayout")), "")
            lmeta = layout_lookup.get(lpart, {"master_index": -1, "layout_index": -1, "name": "UNKNOWN", "layout_hash": None, "master_hash": None, "theme_hashes": []})
            npart = next((r["target"] for r in srels.values() if not r["external"] and r["type"].endswith("/notesSlide")), "")
            notes_text = _text_of(ET.fromstring(zf.read(npart))) if npart and npart in zf.namelist() else ""

            shapes, tables, charts, furniture_ids, folio_ids = [], [], [], [], []
            sptree = sroot.find("p:cSld/p:spTree", NS)
            for child in (list(sptree) if sptree is not None else []):
                tag = child.tag.split("}")[-1]
                if tag in ("nvGrpSpPr", "grpSpPr"):
                    continue
                cnv = child.find(".//p:cNvPr", NS)
                sh_id = int(cnv.attrib.get("id", "0")) if cnv is not None else 0
                ph, box, txt = child.find(".//p:nvPr/p:ph", NS), _xfrm_pt(child), _text_of(child)
                srec: dict[str, Any] = {"shape_id": sh_id, "name": cnv.attrib.get("name", "") if cnv is not None else "", "tag": tag, "box_pt": box}
                if ph is not None:
                    srec["ph_idx"] = int(ph.attrib.get("idx", "0"))
                    srec["ph_type"] = PH_TYPES.get(ph.attrib.get("type", "body"), ph.attrib.get("type", "body").upper())
                if txt:
                    srec["text"] = txt
                if tag == "pic":
                    blip = child.find(".//a:blip", NS)
                    ip = srels.get(blip.attrib.get(f"{{{NS['r']}}}embed", "") if blip is not None else "", {}).get("target", "")
                    if ip and ip in zf.namelist():
                        iblob = zf.read(ip)
                        srec["image_part"], srec["image_sha256"] = ip, sha256_bytes(iblob)
                        if extract_media_dir is not None:
                            extract_media_dir.mkdir(parents=True, exist_ok=True)
                            out_img = extract_media_dir / f"s{si:02d}_id{sh_id}{Path(ip).suffix or '.bin'}"
                            out_img.write_bytes(iblob)
                            srec["extracted_asset"] = str(out_img)
                if tag == "graphicFrame":
                    tbl = child.find(".//a:tbl", NS)
                    if tbl is not None:
                        grid = [[_text_of(tc) for tc in tr.findall("a:tc", NS)] for tr in tbl.findall("a:tr", NS)]
                        srec["table_rows"], srec["table_cols"] = len(grid), max((len(r) for r in grid), default=0)
                        tables.append(grid)
                    ch = child.find(".//c:chart", NS)
                    if ch is not None:
                        cp = srels.get(ch.attrib.get(f"{{{NS['r']}}}id", ""), {}).get("target", "")
                        if cp:
                            cdata = _parse_chart(zf, cp)
                            srec["chart"] = cdata
                            charts.append(cdata)
                if ph is None and box and len(box) == 4:
                    x, y, bw, bh = box
                    near_edge = (y <= h_pt * 0.14) or (y + bh >= h_pt * 0.84) or (bw * bh <= w_pt * h_pt * 0.04)
                    if near_edge:
                        furniture_ids.append(sh_id)
                        if txt and re.fullmatch(r"\d{1,3}", txt.strip()):
                            folio_ids.append(sh_id)
                shapes.append(srec)

            slides_out.append({
                "page": si, "slide_id": int(sid_el.attrib.get("id", "0")), "part": spart,
                "hidden": sroot.attrib.get("show") == "0", "layout_name": lmeta["name"],
                "master_index": lmeta["master_index"], "layout_index": lmeta["layout_index"],
                "layout_hash": lmeta["layout_hash"], "master_hash": lmeta["master_hash"],
                "theme_hashes": lmeta["theme_hashes"], "notes": notes_text, "shapes": shapes,
                "tables": tables, "charts": charts, "furniture_ids": furniture_ids, "folio_ids": folio_ids,
            })

    return {
        "file": str(path), "sha256": sha256_file(path), "size_emu": [w_emu, h_emu], "size_pt": [w_pt, h_pt],
        "aspect_ratio": round(w_emu / max(h_emu, 1), 4), "masters": masters_out, "layouts": layouts_out,
        "slides": slides_out, "visible_slide_count": sum(1 for s in slides_out if not s["hidden"]),
        "total_slide_count": len(slides_out),
    }


def route_mode(template_info: dict[str, Any] | None, starting_info: dict[str, Any] | None) -> dict[str, Any]:
    """Recommend new / inplace / migrate_rebuild by comparing size and master/layout hashes."""
    if not starting_info:
        return {"mode": "new", "reason": "No starting deck provided; author directly from target template layouts."}
    if not template_info:
        return {"mode": "inplace", "reason": "No separate target template provided; normalize starting deck in place."}
    same_size = template_info["size_emu"] == starting_info["size_emu"]
    t_masters = {m["hash"] for m in template_info["masters"]}
    t_layouts = {l["layout_hash"] for l in template_info["layouts"]}
    s_slides = [s for s in starting_info["slides"] if not s["hidden"]]
    m_hit = sum(1 for s in s_slides if s.get("master_hash") in t_masters)
    l_hit = sum(1 for s in s_slides if s.get("layout_hash") in t_layouts)
    if same_size and s_slides and m_hit == len(s_slides) and l_hit == len(s_slides):
        return {"mode": "inplace", "reason": f"All {len(s_slides)} visible slides match target size, master and layout hashes."}
    return {"mode": "migrate_rebuild", "reason": f"Size={same_size}, master={m_hit}/{len(s_slides)}, layout={l_hit}/{len(s_slides)}; rebuild on target template."}
