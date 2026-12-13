#!/usr/bin/env python3
"""学术 PPT 模板适配探底与分级渲染审计微工具（100% Python 标准库，零外部依赖）。"""
from __future__ import annotations

import argparse, hashlib, json, posixpath, re, shutil, struct, subprocess, sys, zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

NS = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main", "p": "http://schemas.openxmlformats.org/presentationml/2006/main", "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}
CORE_KEYS = ("case_id", "status", "deck", "template", "evidence_map", "rendering", "change_records", "sources", "uncertainty", "limits")
COMMON_FONTS = {"arial", "calibri", "cambria", "times new roman", "helvetica", "simsun", "simhei", "microsoft yahei", "noto sans", "noto sans cjk sc", "dejavu sans", "liberation sans"}
NUM_UNIT_RE = re.compile(r"(?<![\d.])\d+(?:\.\d+)?\s*(?:%|℃|°C|×|(?:ms|mW|mV|W|s|Hz|nm|LMH|MPa|K|KB|MB|GB|BLEU|F1)\b)")
REF_RE = re.compile(r"(?:\b(?:Fig\.?|Figure|Table|Tab\.)\s*[A-Za-z]?\d+(?:\.\d+)?[a-zA-Z]?|(?:图|表)\s*[A-Za-z]?\d+(?:\.\d+)?[a-zA-Z]?)")


def _norm(base: str, tgt: str) -> str:
    return posixpath.normpath(f"{base}/{tgt}").lstrip("/")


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
    return {e.attrib.get("Id", ""): (e.attrib.get("Type", "").lower(), _norm(base, e.attrib.get("Target", ""))) for e in ET.fromstring(zf.read(rp))}


def _ordered_slides(zf: zipfile.ZipFile, names: list[str]) -> list[str]:
    if "ppt/presentation.xml" in names and "ppt/_rels/presentation.xml.rels" in names:
        rm = _rels(zf, names, "ppt/_rels/presentation.xml.rels", "ppt")
        ids = [s.attrib.get(f"{{{NS['r']}}}id", "") for s in ET.fromstring(zf.read("ppt/presentation.xml")).findall(".//p:sldIdLst/p:sldId", NS)]
        ordered = [rm[i][1] for i in ids if i in rm and rm[i][1] in names]
        if ordered: return ordered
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
            if isinstance(obj.get("properties"), dict) or isinstance(obj.get("required"), list):
                return list(dict.fromkeys([*(obj.get("required") or []), *(obj.get("properties") or {}).keys()]))
            return [k for k in obj.keys() if k not in ("description", "version", "type")]
    return []


def inspect_pptx(pptx_path: Path) -> dict:
    info = {"valid": False, "path": str(pptx_path), "slide_count": 0, "visible_slide_count": 0, "width_pt": None, "height_pt": None, "masters": [], "layouts": [], "fonts": [], "slides": [], "distortions": []}
    if not pptx_path.is_file(): return info
    try:
        with zipfile.ZipFile(pptx_path, "r") as zf:
            names, fonts, mnames, lmeta = zf.namelist(), set(), {}, {}
            if "ppt/presentation.xml" in names:
                sz = ET.fromstring(zf.read("ppt/presentation.xml")).find(".//p:sldSz", NS)
                if sz is not None: info["width_pt"], info["height_pt"] = _pt(sz.attrib.get("cx")), _pt(sz.attrib.get("cy"))
            for mf in sorted(n for n in names if re.match(r"^ppt/slideMasters/slideMaster\d+\.xml$", n)):
                mr = ET.fromstring(zf.read(mf)); cs = mr.find("p:cSld", NS)
                mnames[mf] = (cs.attrib.get("name") if cs is not None else "") or Path(mf).stem; _fonts(mr, fonts)
            for tf in sorted(n for n in names if re.match(r"^ppt/theme/theme\d+\.xml$", n)): _fonts(ET.fromstring(zf.read(tf)), fonts)
            lfs = sorted((n for n in names if re.match(r"^ppt/slideLayouts/slideLayout\d+\.xml$", n)), key=lambda s: int(re.search(r"(\d+)", s).group(1)))
            for idx, lf in enumerate(lfs):
                lr = ET.fromstring(zf.read(lf)); cs = lr.find("p:cSld", NS); _fonts(lr, fonts)
                mp = next((t for tp, t in _rels(zf, names, f"ppt/slideLayouts/_rels/{Path(lf).name}.rels", "ppt/slideLayouts").values() if "slidemaster" in tp), "")
                phs = []
                for sp in lr.findall(".//p:sp", NS):
                    ph = sp.find(".//p:ph", NS)
                    if ph is None: continue
                    off, ext = sp.find(".//a:xfrm/a:off", NS), sp.find(".//a:xfrm/a:ext", NS)
                    phs.append({"idx": ph.attrib.get("idx", "0"), "type": ph.attrib.get("type", "body"),
                                "left_pt": _pt(off.attrib.get("x") if off is not None else None), "top_pt": _pt(off.attrib.get("y") if off is not None else None),
                                "width_pt": _pt(ext.attrib.get("cx") if ext is not None else None), "height_pt": _pt(ext.attrib.get("cy") if ext is not None else None)})
                lm = {"index": idx, "name": (cs.attrib.get("name") if cs is not None else "") or Path(lf).stem, "master": mnames.get(mp, Path(mp).stem if mp else ""), "placeholders": phs}
                lmeta[lf] = lm; info["layouts"].append(lm)
            sfiles = _ordered_slides(zf, names)
            for idx, sf in enumerate(sfiles, start=1):
                sr = ET.fromstring(zf.read(sf)); _fonts(sr, fonts)
                srels = _rels(zf, names, f"ppt/slides/_rels/{Path(sf).name}.rels", "ppt/slides")
                lp = next((t for tp, t in srels.values() if "slidelayout" in tp), "")
                np = next((t for tp, t in srels.values() if "notesslide" in tp), "")
                paras = [t for t in ("".join(x.text or "" for x in p.findall(".//a:t", NS)).strip() for p in sr.findall(".//a:p", NS)) if t]
                title_y = next((_pt((sp.find(".//a:xfrm/a:off", NS) or ET.Element("x")).attrib.get("y"))
                                for sp in sr.findall(".//p:sp", NS) if (ph := sp.find(".//p:ph", NS)) is not None and ph.attrib.get("type", "") in ("title", "ctrTitle")), None)
                media = []
                for pic in sr.findall(".//p:pic", NS):
                    bl, ex = pic.find(".//a:blip", NS), pic.find(".//a:xfrm/a:ext", NS)
                    mf = srels.get(bl.attrib.get(f"{{{NS['r']}}}embed", "") if bl is not None else "", ("", ""))[1]
                    if mf and mf in names:
                        media.append(Path(mf).name)
                        if ex is not None:
                            cw, ch, psz = _pt(ex.attrib.get("cx")), _pt(ex.attrib.get("cy")), _img_size(zf.read(mf))
                            if psz and cw and ch and psz[1] > 0 and ch > 0:
                                dist = abs((cw / ch) - (psz[0] / psz[1])) / (psz[0] / psz[1])
                                if dist > 0.05: info["distortions"].append({"slide": idx, "media": Path(mf).name, "distortion_pct": round(dist * 100, 1)})
                notes = " ".join("".join(x.text or "" for x in p.findall(".//a:t", NS)).strip() for p in ET.fromstring(zf.read(np)).findall(".//a:p", NS)).strip() if np and np in names else ""
                joined = "\n".join(paras)
                info["slides"].append({
                    "index": idx, "hidden": sr.attrib.get("show") == "0", "layout": lmeta.get(lp, {}).get("name", ""), "master": lmeta.get(lp, {}).get("master", ""),
                    "title": paras[0] if paras else "", "title_y_pt": title_y, "para_count": len(paras), "char_count": len(joined),
                    "table_count": len(sr.findall(".//a:tbl", NS)), "media": media, "has_notes": bool(notes),
                    "text_sha256": hashlib.sha256(re.sub(r"\s+", " ", joined).strip().encode("utf-8")).hexdigest()[:16],
                    "preview": joined[:220], "numbers": NUM_UNIT_RE.findall(joined),
                })
            info.update({"valid": len(sfiles) > 0, "slide_count": len(sfiles), "visible_slide_count": sum(1 for s in info["slides"] if not s["hidden"]), "masters": sorted(set(mnames.values())), "fonts": sorted(fonts)})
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
    return [f for f in fonts if f.lower() not in COMMON_FONTS]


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
                        if c.is_file(): return c
                    elif isinstance(v, (dict, list)): st.append(v)
            elif isinstance(cur, list): st.extend(x for x in cur if isinstance(x, (dict, list)))
        return None
    tpl = pick(("template", "template_path", "target_template", "template_pptx", "master_template", "style_pptx"))
    start = pick(("starting_deck", "source_deck", "initial_deck", "draft_pptx", "input_pptx"))
    tpl = tpl or next((p for p in all_p if p != start and any(w in p.name.lower() for w in ("template", "master", "theme", "style"))), None)
    start = start or next((p for p in all_p if p != tpl and any(w in p.name.lower() for w in ("starting", "draft", "source", "old", "deck"))), None)
    rem = [p for p in all_p if p not in (tpl, start)]
    if not tpl and len(rem) == 1 and not start: tpl = rem[0]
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
    ti, si = (inspect_pptx(tpl) if tpl else None), (inspect_pptx(start) if start else None)
    mf = missing_fonts(sorted(set((ti["fonts"] if ti else []) + (si["fonts"] if si else []))))
    rep = {"case_id": case.get("case_id", ""), "max_slides": _max_slides(case), "required_contract_keys": extract_contract_keys(case),
           "all_pptx": all_p, "available_images": imgs, "sources": src_items, "template_info": ti, "starting_deck_baseline": si, "missing_fonts": mf}
    (work_dir / "inspect_report.json").write_text(json.dumps(rep, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({"case_id": rep["case_id"], "template": tpl.name if tpl else None, "starting_deck": start.name if start else None, "sources": len(src_items), "missing_fonts": mf}, ensure_ascii=False))
    return 0


def cmd_audit(args: argparse.Namespace) -> int:
    in_dir, out_dir, work_dir = Path(args.input), Path(args.output), Path(args.work); work_dir.mkdir(parents=True, exist_ok=True)
    case = json.loads((in_dir / "case.json").read_text(encoding="utf-8-sig")) if (in_dir / "case.json").is_file() else {}
    errors, warns, res_p, res = [], [], out_dir / "result.json", {}
    if not res_p.is_file(): errors.append("缺少 /app/output/result.json")
    else:
        try: res = json.loads(res_p.read_text(encoding="utf-8-sig"))
        except Exception as exc: errors.append(f"result.json 非合法 JSON: {exc}")
    if res:
        if case.get("case_id") and res.get("case_id") != case["case_id"]: errors.append(f"case_id 不匹配: 期望 {case['case_id']}, 实际 {res.get('case_id')}")
        if res.get("status") not in ("success", "partial", "failed"): errors.append(f"非法 status: {res.get('status')}")
        errors.extend(f"result.json 缺少必填键: {k}" for k in list(CORE_KEYS) + extract_contract_keys(case) if k not in res)
    pptx_p = out_dir / "slides.pptx"
    if not pptx_p.is_file(): pptx_p = next(iter(sorted(out_dir.glob("*.pptx"))), pptx_p)
    pi = inspect_pptx(pptx_p)
    if not pi["valid"]: errors.append(f"PPTX 无效或无法打开: {pptx_p.name}")
    ms = _max_slides(case)
    if ms and pi["visible_slide_count"] > ms: errors.append(f"页数超限: {pi['visible_slide_count']} > max_slides={ms}")
    tpl, _, _ = _resolve_pptx(in_dir, case)
    if tpl and pi["valid"]:
        ti = inspect_pptx(tpl); tm, tl = set(ti["masters"]), {l["name"] for l in ti["layouts"]}
        if tm and not any((s["master"] in tm or s["layout"] in tl) for s in pi["slides"]):
            errors.append(f"未检测到目标模板母版继承 (期望 {sorted(tm)}, 实际 {pi['masters']})")
    errors.extend(f"Slide {d['slide']} 图片 {d['media']} 纵横比失真 {d['distortion_pct']}% (>5%)" for d in pi.get("distortions", []))

    prev_dir = out_dir / "preview"; prev_dir.mkdir(parents=True, exist_ok=True)
    soffice, pdftoppm = shutil.which("soffice") or shutil.which("libreoffice"), shutil.which("pdftoppm")
    pdf_pages, png_cnt, rnd_ok, pdf_out, pngs_out = 0, 0, False, None, []
    if pi["valid"] and soffice and pdftoppm:
        for old in prev_dir.glob("slide-*.png"): old.unlink(missing_ok=True)
        p1 = subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", str(prev_dir), str(pptx_p)], capture_output=True, text=True)
        raw_pdf, pdf_f = prev_dir / f"{pptx_p.stem}.pdf", prev_dir / "preview.pdf"
        if p1.returncode == 0 and raw_pdf.is_file():
            if raw_pdf != pdf_f: raw_pdf.replace(pdf_f)
            pdf_out = pdf_f.name
            p2 = subprocess.run([pdftoppm, "-png", "-r", "150", str(pdf_f), str(prev_dir / "slide")], capture_output=True, text=True)
            for pg in list(prev_dir.glob("slide-*.png")):
                if (m := re.match(r"^slide-(\d+)\.png$", pg.name)) and len(m.group(1)) < 2: pg.replace(prev_dir / f"slide-{int(m.group(1)):02d}.png")
            pngs = sorted(prev_dir.glob("slide-*.png"), key=lambda p: int(re.search(r"(\d+)", p.stem).group(1)))
            _, pdf_pages = extract_pdf(pdf_f); pngs_out, png_cnt = [p.name for p in pngs], len(pngs); rnd_ok = p2.returncode == 0 and png_cnt > 0
    vis = pi.get("visible_slide_count", pi["slide_count"])
    if res.get("status") == "success":
        if not rnd_ok or pdf_pages != vis or png_cnt != vis: errors.append(f"status=success 但缺三方一致预览 (pptx={vis}, pdf={pdf_pages}, png={png_cnt})")
        rnd = res.get("rendering") if isinstance(res.get("rendering"), dict) else {}
        for dp in ([rnd.get("pdf_path")] if rnd.get("pdf_path") else []) + (rnd.get("png_paths") or []):
            rel = dp[len("/app/output/"):] if isinstance(dp, str) and dp.startswith("/app/output/") else dp
            if isinstance(rel, str) and not (Path(rel) if Path(rel).is_absolute() else (out_dir / rel)).is_file(): errors.append(f"声明的预览文件不存在: {dp}")
    elif not rnd_ok: warns.append("当前环境无 LibreOffice/pdftoppm，未生成真实 PDF/PNG 预览（需诚实标 partial）")
    if mf := missing_fonts(pi["fonts"]): warns.append(f"系统可能缺失字体: {mf}")
    src_text, _, _ = gather_sources(in_dir)
    ty = [s["title_y_pt"] for s in pi["slides"][1:] if s.get("title_y_pt") is not None]
    if len(ty) > 1 and max(ty) - min(ty) > 12.0: warns.append(f"内容页标题 Y 坐标波动 {round(max(ty)-min(ty),1)}pt (>12pt)")
    for s in pi["slides"]:
        if s["char_count"] > 900 or s["para_count"] > 10: warns.append(f"Slide {s['index']} 文本偏密 ({s['char_count']}字/{s['para_count']}段)")
        if s["index"] > 1 and not s["has_notes"]: warns.append(f"Slide {s['index']} 缺少演讲备注")
        warns.extend(f"Slide {s['index']} 数值 '{n}' 未在源文本字面复现" for n in s["numbers"] if src_text and n not in src_text)

    rep = {"errors": errors, "warnings": warns, "pptx": pi, "render": {"renderer_ok": rnd_ok, "pdf_file": pdf_out, "png_files": pngs_out, "pdf_pages": pdf_pages, "png_count": png_cnt}}
    (work_dir / "audit_report.json").write_text(json.dumps(rep, ensure_ascii=False, indent=2), encoding="utf-8")
    print("".join(f"[ERROR] {e}\n" for e in errors) + "".join(f"[WARN] {w}\n" for w in warns) + f"AUDIT RESULT: {len(errors)} errors, {len(warns)} warnings")
    return 1 if errors else 0


def main() -> int:
    ap = argparse.ArgumentParser(description="Academic PPT template inspect & audit tool")
    sub = ap.add_subparsers(dest="cmd", required=True)
    for name in ("inspect", "audit"):
        sp = sub.add_parser(name); sp.add_argument("--input", required=True); sp.add_argument("--work", required=True)
        if name == "audit": sp.add_argument("--output", required=True)
    args = ap.parse_args()
    return cmd_inspect(args) if args.cmd == "inspect" else cmd_audit(args)


if __name__ == "__main__":
    raise SystemExit(main())
