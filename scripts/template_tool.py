#!/usr/bin/env python3
"""学术 PPT 模板适配探底与分级渲染审计微工具（100% Python 标准库，零外部依赖）。"""
from __future__ import annotations

import argparse, hashlib, json, posixpath, re, shutil, struct, subprocess, sys, tempfile, zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

NS = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main", "p": "http://schemas.openxmlformats.org/presentationml/2006/main", "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}
CORE_KEYS = ("case_id", "status", "deck", "template", "evidence_map", "rendering", "change_records", "sources", "uncertainty", "limits")
NUM_UNIT_RE = re.compile(r"(?<![\d.])\d+(?:\.\d+)?\s*(?:%|℃|°C|×|(?:ms|mW|mV|W|s|Hz|nm|LMH|MPa|K|KB|MB|GB|BLEU|F1)\b)")
REF_RE = re.compile(r"(?:\b(?:Fig\.?|Figure|Table|Tab\.)\s*[A-Za-z]?\d+(?:\.\d+)?[a-zA-Z]?|(?:图|表)\s*[A-Za-z]?\d+(?:\.\d+)?[a-zA-Z]?)")


def _norm(base: str, tgt: str) -> str:
    return posixpath.normpath(posixpath.join(base, tgt)).lstrip("/")


def _pt(v: str | None) -> float | None:
    return round(int(v) / 12700.0, 1) if v and v.lstrip("-").isdigit() else None


def _fonts(root: ET.Element, out: set[str]) -> None:
    for el in root.findall(".//a:latin", NS) + root.findall(".//a:ea", NS):
        tf = el.attrib.get("typeface", "")
        if tf and not tf.startswith("+"):
            out.add(tf)


def _img_size(b: bytes) -> tuple[int, int] | None:
    if len(b) >= 24 and b[:8] == b"\x89PNG\r\n\x1a\n":
        return struct.unpack(">II", b[16:24])
    if len(b) >= 4 and b[:2] == b"\xff\xd8":
        i = 2
        while i + 9 < len(b) and b[i] == 0xFF:
            m = b[i + 1]
            if m in (0xC0, 0xC1, 0xC2):
                h, w = struct.unpack(">HH", b[i + 5:i + 9]); return (w, h)
            seg = struct.unpack(">H", b[i + 2:i + 4])[0]
            if seg < 2: break
            i += 2 + seg
    return None


def _rels(zf: zipfile.ZipFile, names: list[str], rp: str, base: str) -> dict[str, tuple[str, str]]:
    if rp not in names: return {}
    return {e.attrib.get("Id", ""): (e.attrib.get("Type", "").lower(), _norm(base, e.attrib.get("Target", ""))) for e in ET.fromstring(zf.read(rp)) if e.get("TargetMode") != "External"}


def _ordered_slides(zf: zipfile.ZipFile, names: list[str]) -> list[str]:
    if "ppt/presentation.xml" in names and "ppt/_rels/presentation.xml.rels" in names:
        rm = _rels(zf, names, "ppt/_rels/presentation.xml.rels", "ppt")
        ids = [s.attrib.get(f"{{{NS['r']}}}id", "") for s in ET.fromstring(zf.read("ppt/presentation.xml")).findall(".//p:sldIdLst/p:sldId", NS)]
        return [rm[i][1] for i in ids]
    return sorted([n for n in names if re.match(r"^ppt/slides/slide\d+\.xml$", n)], key=lambda s: int(re.search(r"(\d+)", s).group(1)))


def extract_contract_keys(case_data: dict) -> list[str]:
    for key in ("output_contract", "result_schema", "expected_output", "contract"):
        obj = case_data.get(key)
        if isinstance(obj, list):
            return [f["name"] if isinstance(f, dict) and "name" in f else str(f) for f in obj if f]
        if isinstance(obj, dict):
            f = obj.get("fields")
            if isinstance(f, list): return [x["name"] if isinstance(x, dict) and "name" in x else str(x) for x in f if x]
            if isinstance(f, dict): return list(f.keys())
            if any(k in obj for k in ("properties","required","allOf","oneOf","anyOf","$schema","additionalProperties")):
                keys = list(obj.get("required") or [])
                for branch in obj.get("allOf", []):
                    keys.extend(extract_contract_keys({"contract":branch}))
                return list(dict.fromkeys(keys))
            return [k for k in obj.keys() if k not in ("description", "version", "type")]
    return []


def _signature(root):
    # Compare parsed content across ZIP repacks, independent of namespace prefixes.
    h = hashlib.sha256()
    for node in root.iter():
        attrs=sorted((k,v) for k,v in node.items() if not k.startswith("{"+NS["r"]+"}"))
        h.update(repr((node.tag,attrs,(node.text or "").strip(),len(node))).encode())
    return h.hexdigest()[:24]


def _links(z, names, part):
    base, name = posixpath.split(part)
    return _rels(z, names, f"{base}/_rels/{name}.rels", base)


def _ordered_parts(root, tag, links, kind):
    for node in root.findall(tag, NS):
        rel, part = links.get(node.get("{%s}id" % NS["r"]), ("", ""))
        yield part if rel.endswith("/" + kind) else ""


def _rect(sp):
    values = {}
    for child, keys in (("off", ("x","y")), ("ext", ("cx","cy"))):
        el = sp.find("p:spPr/a:xfrm/a:" + child, NS)
        if el is not None:
            for key in keys:
                v = _pt(el.get(key))
                if v is not None:
                    values[dict(x="left_pt",y="top_pt",cx="width_pt",cy="height_pt")[key]] = v
    return values


def _placeholders(root, parent=None):
    for sp in root.findall("p:cSld/p:spTree/p:sp", NS):
        ph = sp.find("p:nvSpPr/p:nvPr/p:ph", NS)
        if ph is None: continue
        kind = ph.get("type","obj")
        base = {"ctrTitle":"title","subTitle":"body","obj":"body","pic":"body",
                "tbl":"body","chart":"body","dgm":"body","media":"body"}.get(kind,kind)
        parent_ph = (parent or {}).get(base,{})
        coords = {k:parent_ph.get(k) for k in ("left_pt","top_pt","width_pt","height_pt")}
        yield {"idx":ph.get("idx","0"), "type":kind, **coords, **_rect(sp)}


def _design_key(master, layout, theme, item):
    # Office rewrites IDs and extensions. Only relax XML equality for simple templates.
    colors = theme.find(".//a:clrScheme", NS)
    if colors is None: return None
    parts = [item["master"], item["name"], item["theme_fonts"], _signature(colors),
             list(_placeholders(master)), item["placeholders"]]
    for root in (master,layout):
        tree = root.find("p:cSld/p:spTree",NS)
        if tree is None: return None
        transform=tree.find("p:grpSpPr/a:xfrm",NS)
        parts.append(_signature(transform) if transform is not None else None)
        for shape in tree:
            if shape.tag.split("}")[-1] in ("nvGrpSpPr","grpSpPr","extLst"): continue
            if shape.find("p:nvSpPr/p:nvPr/p:ph",NS) is None: return None
        for path in ("p:cSld/p:bg","p:clrMap","p:clrMapOvr"):
            node=root.find(path,NS)
            parts.append(_signature(node) if node is not None else None)
    return hashlib.sha256(json.dumps(parts,sort_keys=True).encode()).hexdigest()[:24]


def _layouts(z, names, info, fonts):
    pres = ET.fromstring(z.read("ppt/presentation.xml"))
    masters = _ordered_parts(pres,"p:sldMasterIdLst/p:sldMasterId",_links(z,names,"ppt/presentation.xml"),"slidemaster")
    result = {}
    for mi, mp in enumerate(masters):
        if mp not in names: continue
        mr = ET.fromstring(z.read(mp))
        _fonts(mr,fonts)
        master = mr.find("p:cSld",NS).get("name") or Path(mp).stem
        info["masters"].append(master)
        links = _links(z,names,mp)
        theme = next((t for k,t in links.values() if k.endswith("/theme") and t in names),None)
        tr = ET.fromstring(z.read(theme)) if theme else ET.Element("unknown")
        _fonts(tr,fonts)
        theme_fonts = {}
        for role in ("major","minor"):
            fam = tr.find(".//a:fontScheme/a:"+role+"Font",NS)
            if fam is not None:
                theme_fonts[role] = {el.get("script") or el.tag.split("}")[-1]:el.get("typeface")
                                     for el in fam if el.get("typeface") and el.get("script") in (None,"Hans","Hant","Jpan","Hang")}
        parent = {p["type"]:p for p in _placeholders(mr)}
        for li, lp in enumerate(_ordered_parts(mr,"p:sldLayoutIdLst/p:sldLayoutId",links,"slidelayout")):
            if lp not in names: continue
            if not any(k.endswith("/slidemaster") and t==mp for k,t in _links(z,names,lp).values()): continue
            lr = ET.fromstring(z.read(lp))
            _fonts(lr,fonts)
            item = dict(index=len(info["layouts"]),master_index=mi,layout_index=li,part=lp,master_part=mp,
                        name=lr.find("p:cSld",NS).get("name") or Path(lp).stem, master=master,
                        master_key=_signature(mr),layout_key=_signature(lr),theme_key=_signature(tr),
                        theme_fonts=theme_fonts,placeholders=list(_placeholders(lr,parent)))
            item["design_key"]=_design_key(mr,lr,tr,item)
            result[lp]=item
            info["layouts"].append(item)
    return result


def _crop(pic):
    rect = pic.find("p:blipFill/a:srcRect",NS)
    def fraction(k):
        val = rect.get(k,"0") if rect is not None else "0"
        return float(val[:-1])/100 if val.endswith("%") else float(val)/100000
    return 1-fraction("l")-fraction("r"), 1-fraction("t")-fraction("b")


def inspect_pptx(pptx_path: Path, assets: Path | None = None) -> dict:
    info = {"valid": False, "path": str(pptx_path), "slide_count": 0, "visible_slide_count": 0, "width_pt": None, "height_pt": None, "masters": [], "layouts": [], "fonts": [], "slides": [], "distortions": []}
    if not pptx_path.is_file(): return info
    try:
        with zipfile.ZipFile(pptx_path, "r") as zf:
            names, fonts = set(zf.namelist()), set()
            if "ppt/presentation.xml" in names:
                sz = ET.fromstring(zf.read("ppt/presentation.xml")).find(".//p:sldSz", NS)
                if sz is not None: info["width_pt"], info["height_pt"] = _pt(sz.attrib.get("cx")), _pt(sz.attrib.get("cy"))
            lmeta = _layouts(zf,names,info,fonts)
            sfiles = _ordered_slides(zf, names)
            for idx, sf in enumerate(sfiles, start=1):
                sr = ET.fromstring(zf.read(sf)); _fonts(sr, fonts)
                srels = _rels(zf, names, f"ppt/slides/_rels/{Path(sf).name}.rels", "ppt/slides")
                lp = next((t for tp, t in srels.values() if "slidelayout" in tp), "")
                np = next((t for tp, t in srels.values() if "notesslide" in tp), "")
                paras = [t for t in ("".join(x.text or "" for x in p.findall(".//a:t", NS)).strip() for p in sr.findall(".//a:p", NS)) if t]
                layout = lmeta.get(lp,{})
                inherited = {p["idx"]:p for p in layout.get("placeholders",[])}
                title_y, title, used = None, "", []
                for sp in sr.findall(".//p:sp",NS):
                    ph = sp.find("p:nvSpPr/p:nvPr/p:ph",NS)
                    if ph is None: continue
                    key = ph.get("idx","0")
                    used.append(key)
                    base = inherited.get(key,{})
                    if ph.get("type",base.get("type")) in ("title","ctrTitle"):
                        title_y = _rect(sp).get("top_pt",base.get("top_pt"))
                        title = "".join(t.text or "" for t in sp.findall(".//a:t",NS))
                tables = [[["\n".join("".join(t.text or "" for t in p.findall(".//a:t",NS)) for p in cell.findall(".//a:p",NS))
                            for cell in row.findall("a:tc",NS)] for row in tbl.findall("a:tr",NS)] for tbl in sr.findall(".//a:tbl",NS)]
                media, images, missing_images = [], [], []
                charts = [t for kind,t in srels.values() if kind.endswith("/chart") and t in names]
                for pic in sr.findall(".//p:pic", NS):
                    bl, ex = pic.find(".//a:blip", NS), pic.find(".//a:xfrm/a:ext", NS)
                    rid = bl.get("{%s}embed" % NS["r"]) if bl is not None else None
                    mf = srels.get(rid, ("", ""))[1]
                    if rid and mf not in names:
                        missing_images.append(mf or rid)
                    if mf and mf in names:
                        media.append(Path(mf).name)
                        raw = zf.read(mf)
                        digest = hashlib.sha256(raw).hexdigest()
                        asset = dict(part=mf,sha256=digest)
                        if assets:
                            assets.mkdir(parents=True,exist_ok=True)
                            ext = Path(mf).suffix.lower()
                            dest = assets / (digest + (ext if re.fullmatch(r"\.[a-z0-9]{1,8}",ext) else ".bin"))
                            dest.write_bytes(raw)
                            asset["path"] = str(dest)
                        images.append(asset)
                        if ex is not None:
                            cw, ch, psz = _pt(ex.attrib.get("cx")), _pt(ex.attrib.get("cy")), _img_size(raw)
                            fx, fy = _crop(pic)
                            if psz and min(fx,fy)>0: psz = (psz[0]*fx,psz[1]*fy)
                            if psz and cw and ch and min(psz)>0 and ch>0 and min(fx,fy)>0:
                                dist = abs((cw / ch) - (psz[0] / psz[1])) / (psz[0] / psz[1])
                                if dist > 0.05: info["distortions"].append({"slide": idx, "media": Path(mf).name, "distortion_pct": round(dist * 100, 1)})
                notes = " ".join("".join(x.text or "" for x in p.findall(".//a:t", NS)).strip() for p in ET.fromstring(zf.read(np)).findall(".//a:p", NS)).strip() if np and np in names else ""
                joined = "\n".join(paras)
                info["slides"].append({
                    "index": idx, "hidden": sr.get("show") in ("0","false","off"), "layout": lmeta.get(lp, {}).get("name", ""), "master": lmeta.get(lp, {}).get("master", ""),
                    "part":sf,"layout_part":lp,"placeholder_ids":used,"text":joined,"images":images,"tables":tables, "notes":notes,
                    "charts":charts,"missing_images":missing_images,
                    "title": title or (paras[0] if paras else ""), "title_y_pt": title_y, "para_count": len(paras), "char_count": len(joined),
                    "table_count": len(sr.findall(".//a:tbl", NS)), "media": media, "has_notes": bool(notes),
                    "text_sha256": hashlib.sha256(re.sub(r"\s+", " ", joined).strip().encode("utf-8")).hexdigest()[:16],
                    "preview": joined[:220], "numbers": NUM_UNIT_RE.findall(joined),
                })
            info.update({"valid": len(sfiles) > 0, "slide_count": len(sfiles), "visible_slide_count": sum(1 for s in info["slides"] if not s["hidden"]), "fonts": sorted(fonts)})
    except Exception as exc:
        info["error"] = str(exc)
    return info


def extract_pdf(pdf_path: Path) -> tuple[str, int]:
    if shutil.which("pdftotext"):
        p = subprocess.run(["pdftotext", str(pdf_path), "-"], capture_output=True, text=True, errors="ignore")
        if p.returncode == 0 and p.stdout.strip():
            pages = max(1, p.stdout.rstrip("\x0c\r\n ").count("\x0c") + 1)
            if shutil.which("pdfinfo"):
                m = re.search(r"^Pages:\s*(\d+)", subprocess.run(["pdfinfo", str(pdf_path)], capture_output=True, text=True, errors="ignore").stdout, re.M)
                if m: pages = int(m.group(1))
            return p.stdout, pages
    for mod in ("pypdf", "pdfplumber"):
        try:
            if mod == "pypdf":
                import pypdf; r = pypdf.PdfReader(str(pdf_path)); return "\n".join(pg.extract_text() or "" for pg in r.pages), len(r.pages)
            import pdfplumber
            with pdfplumber.open(str(pdf_path)) as pdf: return "\n".join(pg.extract_text() or "" for pg in pdf.pages), len(pdf.pages)
        except Exception: pass
    return "", max(1, len(re.findall(r"/Type\s*/Page\b", pdf_path.read_bytes().decode("latin1", errors="ignore"))))


def missing_fonts(fonts: list[str]) -> list[str]:
    if not fonts: return []
    if shutil.which("fc-list"):
        avail = {ln.strip().lower() for ln in subprocess.run(["fc-list", ":", "family"], capture_output=True, text=True, errors="ignore").stdout.splitlines() if ln.strip()}
        return [f for f in fonts if not any(f.lower() in a for a in avail)]
    return []


def _resolve_pptx(in_dir: Path, case: dict) -> tuple[Path | None, Path | None, list[str]]:
    all_p = [p for p in sorted(in_dir.rglob("*.pptx")) if not any(x.startswith(".") for x in p.relative_to(in_dir).parts)]
    def pick(keys: tuple[str, ...]) -> Path | None:
        st = [case]
        while st:
            cur = st.pop()
            if isinstance(cur, dict):
                for k, v in cur.items():
                    if k.lower() in keys and isinstance(v, str) and v.strip():
                        c = Path(v) if Path(v).is_absolute() else (in_dir / v)
                        if v.startswith("/input/"): c=in_dir/v[7:]
                        if c.suffix.lower()==".pptx" and c.resolve().is_relative_to(in_dir.resolve()): return c
                    elif k not in ("outputs","output_contract","result_schema","expected_output","contract") and isinstance(v, (dict, list)): st.append(v)
            elif isinstance(cur, list): st.extend(x for x in cur if isinstance(x, (dict, list)))
        return None
    tpl = pick(("template", "template_path", "target_template", "template_pptx", "master_template", "style_pptx"))
    start = pick(("starting_deck", "source_deck", "initial_deck", "draft_pptx", "input_pptx"))
    tpl = tpl or next((p for p in all_p if p != start and any(w in p.name.lower() for w in ("template", "master", "theme", "style"))), None)
    start = start or next((p for p in all_p if p != tpl and any(w in p.name.lower() for w in ("starting", "draft", "source", "old", "deck"))), None)
    rem = [p for p in all_p if p not in (tpl, start)]
    if not tpl and len(rem) == 1: tpl = rem[0]
    elif not tpl and len(rem) >= 2:
        rem.sort(key=lambda p: inspect_pptx(p)["slide_count"]); tpl, start = rem[0], start or rem[-1]
    return tpl, start, [p.relative_to(in_dir).as_posix() for p in all_p]


def gather_sources(in_dir: Path) -> tuple[str, list[dict], list[str]]:
    texts, items, imgs = [], [], []
    for p in sorted(in_dir.rglob("*")):
        if not p.is_file() or any(x.startswith(".") for x in p.relative_to(in_dir).parts): continue
        rel, ext = p.relative_to(in_dir).as_posix(), p.suffix.lower()
        if ext in (".png", ".jpg", ".jpeg"): imgs.append(rel); continue
        if ext == ".pdf": txt, pages = extract_pdf(p)
        elif ext in (".txt", ".md") and p.name.lower() != "task.md": txt, pages = p.read_text(encoding="utf-8", errors="ignore"), 1
        else: continue
        texts.append(txt)
        it = {"file": rel, "pages": pages, "char_count": len(txt.strip()), "refs": sorted(set(REF_RE.findall(txt))), "numbers": sorted(set(NUM_UNIT_RE.findall(txt)))[:25]}
        if ext == ".pdf" and it["char_count"] < 50: it["scanned_or_empty"] = True
        items.append(it)
    return "\n".join(texts), items, imgs


def _max_slides(case: dict) -> int | None:
    raw = case.get("max_slides")
    if raw is None and isinstance(case.get("constraints"), dict): raw = case["constraints"].get("max_slides")
    try: return int(raw) if raw is not None else None
    except (TypeError, ValueError): return None


def cmd_inspect(args: argparse.Namespace) -> int:
    in_dir, work_dir = Path(args.input), Path(args.work); work_dir.mkdir(parents=True, exist_ok=True)
    case = json.loads((in_dir / "case.json").read_text(encoding="utf-8-sig")) if (in_dir / "case.json").is_file() else {}
    tpl, start, all_p = _resolve_pptx(in_dir, case)
    _, src_items, imgs = gather_sources(in_dir)
    ti, si = (inspect_pptx(tpl) if tpl else None), (inspect_pptx(start, work_dir/"media") if start else None)
    mf = missing_fonts(sorted(set((ti["fonts"] if ti else []) + (si["fonts"] if si else []))))
    rep = {"case_id": case.get("case_id", ""), "max_slides": _max_slides(case), "required_contract_keys": extract_contract_keys(case),
           "output_paths": output_paths(case), "audience":case.get("audience"), "time_minutes":case.get("time_minutes"), "font_inventory_checked":bool(shutil.which("fc-list")),
           "all_pptx": all_p, "available_images": imgs, "sources": src_items, "template_info": ti, "starting_deck_baseline": si, "missing_fonts": mf}
    (work_dir / "inspect_report.json").write_text(json.dumps(rep, ensure_ascii=False, indent=2), encoding="utf-8")
    brief={k:v for k,v in rep.items() if k not in ("template_info","starting_deck_baseline")}
    brief.update(template=str(tpl) if tpl else None,starting_deck=str(start) if start else None,
                 layouts=[[l["master_index"],l["layout_index"],l["name"],[p["type"] for p in l["placeholders"]]]
                          for l in (ti or {}).get("layouts",[])],slides=[])
    for slide in (si or {}).get("slides",[]):
        row={k:slide[k] for k in ("index","hidden","text","notes","tables","charts","missing_images")}
        row["images"]=[im["path"] for im in slide["images"]]
        brief["slides"].append(row)
    for role,data in (("template",ti),("starting_deck",si)):
        if data and not data["layouts"]: brief[role+"_issue"]=data.get("error","无法读取版式")
    (work_dir/"author.json").write_text(json.dumps(brief,ensure_ascii=False,separators=(",",":")),encoding="utf-8")
    print(json.dumps({"case_id": rep["case_id"], "template": tpl.name if tpl else None, "starting_deck": start.name if start else None, "sources": len(src_items), "missing_fonts": mf}, ensure_ascii=False))
    return 0


def output_paths(case):
    paths = {"pptx":"slides.pptx","json":"result.json"}
    for obj in (case,case.get("output_paths"),case.get("outputs"),case.get("deliverables"),case.get("output_contract")):
        if not isinstance(obj,dict): continue
        for ext, keys in (("pptx",("pptx_path","slides_pptx","pptx_filename","output_pptx","output_filename","pptx")),
                          ("json",("result_path","result_json","result_filename","json_path"))):
            for k in keys:
                v = obj.get(k)
                if isinstance(v,str) and v.lower().endswith("."+ext):
                    paths[ext]=v.removeprefix("/app/output/")
                    break
    return paths


def _inside(out, value):
    if not isinstance(value,str): return None
    path = (out/value.removeprefix("/app/output/")).resolve()
    return path if path.is_relative_to(out.resolve()) else None


def _check_template(ti, pi, errors, warns):
    if not ti["layouts"]:
        errors.append("无法解析目标模板版式关系")
        return
    if (ti["width_pt"],ti["height_pt"]) != (pi["width_pt"],pi["height_pt"]):
        warns.append("页面尺寸与模板不同，核对宽高比")
    def key(item): return tuple(item[k] for k in ("master_key","layout_key","theme_key"))
    keys = {key(l) for l in ti["layouts"]}
    designs = {l["design_key"] for l in ti["layouts"] if l.get("design_key")}
    review = []
    actual = {l["part"]:l for l in pi["layouts"]}
    for slide in pi["slides"]:
        item = actual.get(slide["layout_part"])
        prefix = f"Slide {slide['index']} ({slide['layout_part']})"
        if not item:
            errors.append(prefix+" 版式或母版关系缺失")
            continue
        if key(item) not in keys:
            if item.get("design_key") in designs:
                review.append(slide["index"])
            else:
                errors.append(prefix+" 母版/版式/主题内容与模板不符，检查是否改写模板")
        allowed = {p["idx"] for p in item["placeholders"]}
        if any(p["type"] not in ("dt","ftr","sldNum","hdr") for p in item["placeholders"]) and not allowed.intersection(slide["placeholder_ids"]):
            warns.append(prefix+" 未使用版式占位符，核对替代原因")
    if review:
        warns.append(f"第 {review} 页 XML 有变化，核心版式与主题匹配，复核实际导出字体与样式")


def _migration(old, pi, warns, changes=None):
    visible = [s for s in pi["slides"] if not s["hidden"]]
    text = "\n".join(s["text"] for s in visible)
    hashes = {im["sha256"] for s in visible for im in s["images"]}
    current = [v["index"] for v in visible]
    mapped = {str(c["old_slide"]) for c in changes if isinstance(c,dict) and "old_slide" in c
              and c.get("slide") in current} if isinstance(changes,list) else set()
    for s in old["slides"]:
        if s["hidden"]: continue
        gaps = [Path(im["part"]).name for im in s["images"] if im["sha256"] not in hashes]
        gaps.extend(s["missing_images"])
        if s["charts"] and not any(v["charts"] for v in visible): gaps.append("无原生图表，核对是否改作表格或图片")
        gaps.extend(n for n in s["numbers"] if n not in text)
        if str(s["index"]) not in mapped and s["title"] and s["title"] not in text: gaps.append("标题已变或页面缺失")
        if s["tables"] and not any(v["tables"] for v in visible): gaps.append("无原生表格")
        if gaps: warns.append(f"旧稿 {s['index']} 核对改写、重编码或遗漏: "+", ".join(dict.fromkeys(gaps)))


def _render(deck, out, work, visible):
    result = dict(renderer_ok=False,pdf_file=None,png_files=[],pdf_pages=0,png_count=0)
    office = shutil.which("soffice") or shutil.which("libreoffice")
    poppler = shutil.which("pdftoppm")
    if not office or not poppler:
        result["issue"]="缺少 LibreOffice 或 pdftoppm"
        return result
    try:
        with tempfile.TemporaryDirectory(dir=work) as tmp:
            stage=Path(tmp).resolve()
            subprocess.run([office,"-env:UserInstallation="+(stage/"profile").as_uri(),"--headless","--convert-to","pdf",
                            "--outdir",str(stage),str(deck.resolve())],capture_output=True,timeout=100,check=True)
            pdf=stage/(deck.stem+".pdf")
            if not pdf.is_file(): raise ValueError("未生成 PDF")
            if shutil.which("pdfinfo"):
                data=subprocess.run(["pdfinfo",str(pdf)],capture_output=True,timeout=20,check=True).stdout
                count=re.search(rb"(?m)^Pages:\s*(\d+)",data)
                pages=int(count[1]) if count else 0
            else: pages=extract_pdf(pdf)[1]
            subprocess.run([poppler,"-png","-r","150",str(pdf),str(stage/"slide")],capture_output=True,timeout=100,check=True)
            files=sorted(stage.glob("slide-*.png"),key=lambda p:int(p.stem.split("-")[-1]))
            result.update(pdf_pages=pages,png_count=len(files))
            if not visible or pages!=visible or len(files)!=visible: raise ValueError("预览页数不一致")
            for i,path in enumerate(files,1):
                if int(path.stem.split("-")[-1])!=i or not _img_size(path.read_bytes()[:24]):
                    raise ValueError(f"PNG {i} 无效")
            prev=out/"preview"
            prev.mkdir(exist_ok=True)
            for old in prev.glob("slide-*.png"):
                if re.fullmatch(r"slide-\d+\.png",old.name): old.unlink()
            shutil.copyfile(pdf,prev/"preview.pdf")
            for i,path in enumerate(files,1):
                name=f"slide-{i:02d}.png"
                shutil.copyfile(path,prev/name)
                result["png_files"].append(name)
            result.update(renderer_ok=True,pdf_file="preview.pdf")
    except (OSError,ValueError,subprocess.SubprocessError) as exc:
        result["issue"]=str(exc)
    return result


def _preview_key(deck,out,count):
    paths=[deck,out/"preview/preview.pdf"]+[out/f"preview/slide-{i:02d}.png" for i in range(1,count+1)]
    return [hashlib.sha256(p.read_bytes()).hexdigest() for p in paths]


def _preview(deck,out,work,count,reuse):
    cache=work/"render_manifest.json"
    if reuse:
        try:
            saved=json.loads(cache.read_text(encoding="utf-8"))
            if saved["hashes"]==_preview_key(deck,out,count):
                return saved["render"]
        except (OSError,ValueError,KeyError,TypeError): pass
        return dict(renderer_ok=False,png_files=[],issue="稿件或预览有变，去掉 --reuse-preview 重新导出")
    cache.unlink(missing_ok=True)
    render=_render(deck,out,work,count)
    if render["renderer_ok"]:
        cache.write_text(json.dumps(dict(hashes=_preview_key(deck,out,count),render=render)),encoding="utf-8")
    return render


def _claims(res,render,out,vis,errors,custom=False):
    if res.get("status")!="success": return
    if not render["renderer_ok"]: errors.append("status=success 但未完成三方一致预览")
    rnd=res.get("rendering",{})
    if custom and not isinstance(rnd,dict): return
    if not isinstance(rnd,dict):
        errors.append("rendering 应为对象")
        return
    if not custom and "rendering" in res and not {"pdf_path","png_paths","page_counts"}.issubset(rnd): errors.append("rendering 缺少路径或页数")
    if "pdf_path" in rnd and _inside(out,rnd["pdf_path"])!=(out/"preview/preview.pdf").resolve():
        errors.append("PDF 声明与本次导出不符")
    if "png_paths" in rnd:
        paths=rnd["png_paths"]
        if not isinstance(paths,list) or [_inside(out,p) for p in paths]!=[(out/"preview"/p).resolve() for p in render["png_files"]]:
            errors.append("PNG 声明与本次导出不符")
    counts=rnd.get("page_counts",{})
    if not isinstance(counts,dict) or ("page_counts" in rnd and any(counts.get(k)!=vis for k in ("pptx","pdf","png") if k in counts or not custom)):
        errors.append("声明页数与可见页数不符")


def cmd_audit(args: argparse.Namespace) -> int:
    in_dir, out_dir, work_dir = Path(args.input), Path(args.output), Path(args.work); work_dir.mkdir(parents=True, exist_ok=True)
    case = json.loads((in_dir / "case.json").read_text(encoding="utf-8-sig")) if (in_dir / "case.json").is_file() else {}
    errors, warns, res = [], [], {}
    names = output_paths(case)
    res_p, pptx_p = (_inside(out_dir,names[k]) for k in ("json","pptx"))
    if not res_p or not res_p.is_file(): errors.append("缺少结果文件 "+names["json"])
    else:
        try:
            obj=json.loads(res_p.read_text(encoding="utf-8-sig"))
            if not isinstance(obj,dict): raise ValueError("需要对象")
            res=obj
        except (OSError, ValueError) as exc: errors.append(f"结果 JSON 无效: {exc}")
    if case.get("case_id") and res.get("case_id") != case["case_id"]: errors.append("case_id 不匹配")
    if res.get("status") not in ("success","partial","failed"): errors.append("非法 status")
    required=extract_contract_keys(case)
    schema=next((case[k] for k in ("output_contract","result_schema","expected_output","contract") if k in case),{})
    custom=isinstance(schema,dict) and any(k in schema for k in ("properties","required","oneOf","anyOf","allOf","additionalProperties"))
    defaults=("case_id","status") if custom else CORE_KEYS
    if custom and schema.get("additionalProperties") is False and isinstance(schema.get("properties"),dict) and not schema.get("patternProperties"):
        errors.extend("封闭契约不接受: "+k for k in res if k not in schema["properties"])
    errors.extend("缺少必填键: "+k for k in dict.fromkeys([*defaults,*required]) if k not in res)
    if not pptx_p:
        errors.append("PPTX 路径越出输出目录")
        pptx_p=out_dir
    pi = inspect_pptx(pptx_p)
    if not pi["valid"]: errors.append(f"PPTX 无效或无法打开: {pptx_p.name}")
    ms = _max_slides(case)
    if ms and pi["visible_slide_count"] > ms: errors.append(f"页数超限: {pi['visible_slide_count']} > max_slides={ms}")
    tpl, start, _ = _resolve_pptx(in_dir,case)
    if tpl and pi["valid"]: _check_template(inspect_pptx(tpl),pi,errors,warns)
    elif not tpl: warns.append("没有可核对的目标模板")
    old=inspect_pptx(start) if start else None
    if old and not old["valid"]: errors.append("指定旧稿缺失或无效")
    elif old: _migration(old,pi,warns,res.get("change_records"))
    errors.extend(f"Slide {d['slide']} 图片 {d['media']} 纵横比失真 {d['distortion_pct']}% (>5%)" for d in pi.get("distortions", []))

    vis=pi["visible_slide_count"]
    render=_preview(pptx_p,out_dir,work_dir,vis,getattr(args,"reuse_preview",False)) if pi["valid"] else dict(renderer_ok=False,png_files=[],issue="PPTX 无效")
    _claims(res,render,out_dir,vis,errors,custom)
    if render.get("issue"): warns.append(render["issue"])
    if mf := missing_fonts(pi["fonts"]): warns.append(f"系统可能缺失字体: {mf}")
    src_text, _, _ = gather_sources(in_dir)
    if old: src_text += "\n".join(s["text"] for s in old["slides"])
    rows={}
    for s in pi["slides"]:
        if s["missing_images"]:
            errors.append(f"Slide {s['index']} 图片关系失效: {s['missing_images']}")
        if s["hidden"]: continue
        if s["title_y_pt"] is not None:
            first=rows.setdefault(s["layout_part"],s)
            if abs(first["title_y_pt"]-s["title_y_pt"])>12:
                warns.append(f"Slide {s['index']} 与同版式第 {first['index']} 页标题高度不同")
        if s["index"] > 1 and not s["has_notes"]: warns.append(f"Slide {s['index']} 缺少演讲备注")
        warns.extend(f"Slide {s['index']} 数值 '{n}' 未在源文本字面复现" for n in s["numbers"] if src_text and n not in src_text)

    warns=list(dict.fromkeys(warns))
    rep = {"errors": errors, "warnings": warns, "pptx": pi, "render":render}
    (work_dir / "audit_report.json").write_text(json.dumps(rep, ensure_ascii=False, indent=2), encoding="utf-8")
    print("".join(f"[ERROR] {e}\n" for e in errors) + "".join(f"[WARN] {w}\n" for w in warns[:6]) + f"AUDIT RESULT: {len(errors)} errors, {len(warns)} warnings")
    return 1 if errors else 0


def main() -> int:
    ap = argparse.ArgumentParser(description="Academic PPT template inspect & audit tool")
    sub = ap.add_subparsers(dest="cmd", required=True)
    for name in ("inspect", "audit"):
        sp = sub.add_parser(name); sp.add_argument("--input", required=True); sp.add_argument("--work", required=True)
        if name == "audit":
            sp.add_argument("--output", required=True)
            sp.add_argument("--reuse-preview",action="store_true")
    args = ap.parse_args()
    return cmd_inspect(args) if args.cmd == "inspect" else cmd_audit(args)


if __name__ == "__main__":
    raise SystemExit(main())
