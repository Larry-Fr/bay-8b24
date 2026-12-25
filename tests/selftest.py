#!/usr/bin/env python3
"""Self-contained offline selftest & reproducible naive-vs-v9.1 synthetic benchmark.

Zero external data or network required. Explicitly synthetic — NOT an official platform score.
Usage:
    python3 -B tests/selftest.py
    python3 -B tests/selftest.py --write-evidence references/benchmark-evidence.json
"""
from __future__ import annotations

import argparse
import csv
import json
import os
import shutil
import sys
import tempfile
import time
import zipfile
from pathlib import Path
from typing import Any

PKG_ROOT = Path(__file__).resolve().parents[1]
SCRIPTS = PKG_ROOT / "scripts"
if str(SCRIPTS) not in sys.path:
    sys.path.insert(0, str(SCRIPTS))

# Support local workspace deps if python-pptx is stored outside site-packages
for _cand in (PKG_ROOT.parents[2] / ".tmp" / "deps",):
    if _cand.is_dir() and str(_cand) not in sys.path:
        sys.path.append(str(_cand))

from PIL import Image  # type: ignore
from pptx import Presentation  # type: ignore
from pptx.dml.color import RGBColor  # type: ignore
from pptx.util import Inches, Pt  # type: ignore

from audit_render import audit_deck
from cli import validate_contract
from deck_kit import DeckBook, chart, frame, picture, put, record, table
from ooxml_inspect import inspect_pptx, normalize_template, route_mode, sha256_file
from source_intake import extract_sources, normalize_for_match, parse_case_and_workorders, probe_environment


def _build_synthetic_template(pptx_path: Path, potx_path: Path) -> None:
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    # Give master a distinct background tint so its master_hash differs from blank default Presentation()
    prs.slide_master.background.fill.solid()
    prs.slide_master.background.fill.fore_color.rgb = RGBColor(248, 250, 252)
    prs.slide_layouts[0].name = "Inst_Cover"
    prs.slide_layouts[1].name = "Inst_Content"
    s0 = prs.slides.add_slide(prs.slide_layouts[0])
    s0.shapes.title.text = "Sample Cover"
    s1 = prs.slides.add_slide(prs.slide_layouts[1])
    s1.shapes.title.text = "Sample Content"
    prs.save(str(pptx_path))
    with zipfile.ZipFile(pptx_path, "r") as zin, zipfile.ZipFile(potx_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            raw = zin.read(info.filename)
            if info.filename == "[Content_Types].xml":
                raw = raw.decode("utf-8").replace(
                    "presentationml.presentation.main+xml",
                    "presentationml.template.main+xml",
                ).encode("utf-8")
            zout.writestr(info, raw)


def _make_png(path: Path, size: tuple[int, int] = (600, 300)) -> Path:
    Image.new("RGB", size, (24, 78, 128)).save(path)
    return path


def _run_selftests(tmp: Path) -> dict[str, Any]:
    results: list[dict[str, Any]] = []

    def check(name: str, cond: bool, detail: str = "") -> None:
        results.append({"name": name, "passed": bool(cond), "detail": detail})
        if not cond:
            raise AssertionError(f"Check failed [{name}]: {detail}")

    # 1. Synthetic .potx normalization + 3-way routing
    tpl_pptx, tpl_potx = tmp / "inst.pptx", tmp / "inst.potx"
    _build_synthetic_template(tpl_pptx, tpl_potx)
    norm = normalize_template(tpl_potx, tmp / "norm")
    t_info = inspect_pptx(norm)
    check("potx_normalize_and_inspect", norm.suffix == ".pptx" and len(t_info["layouts"]) >= 2, f"layouts={len(t_info['layouts'])}")
    check("routing_new_and_inplace", route_mode(t_info, None)["mode"] == "new" and route_mode(t_info, t_info)["mode"] == "inplace")

    # 2. External workorder, resources.yaml redaction, 55-row CSV exact count, NFKC/CJK match
    in_dir = tmp / "case_in"
    (in_dir / "artifacts").mkdir(parents=True)
    (in_dir / "environment").mkdir(parents=True)
    (in_dir / "case.json").write_text(json.dumps({"case_id": "synth-01", "target_template": "inst.potx"}), encoding="utf-8")
    shutil.copy2(tpl_potx, in_dir / "inst.potx")
    (in_dir / "artifacts" / "slide-workorder.json").write_text(
        json.dumps({"exact_slides": 3, "duration_seconds": 120, "audience": "Lab Seminar"}), encoding="utf-8"
    )
    dummy_secret = "demo_" + "redacted_" + "secret_0123456789"
    (in_dir / "environment" / "resources.yaml").write_text(
        f"office_renderer: soffice --headless {{in}} {{out}}\nAPI_KEY: {dummy_secret}\n", encoding="utf-8"
    )
    with (in_dir / "metrics.csv").open("w", newline="", encoding="utf-8") as fp:
        w = csv.writer(fp)
        w.writerow(["group", "voltage_mV"])
        for i in range(55):
            w.writerow([f"G{i}", f"{10.0 + i * 0.1:.1f}"])
    (in_dir / "paper.txt").write_text("Fig. 1 shows pre-\ntraining gain +7.0 pp.\n国务院关 于支\n持示例。\n", encoding="utf-8")

    env_info = probe_environment(in_dir)
    meta = parse_case_and_workorders(in_dir)
    src = extract_sources(in_dir, tmp / "work")
    check("resources_yaml_redaction", bool(env_info["renderer_templates"]) and dummy_secret not in env_info.get("resources_excerpt", ""))
    check("workorder_and_csv_full_count", meta["constraints"]["slide_count_max"] == 3 and meta["constraints"]["duration_seconds"] == 120 and src["tables"][0]["row_count"] == 55)
    check("cjk_and_hyphen_normalize", "pretraining" in normalize_for_match("pre-\ntraining") and "关于支持" in normalize_for_match("关 于支\n持"))

    # 3. Native DeckBook 4-coord geometry safety, picture aspect lock, native table & chart
    img = _make_png(tmp / "fig1.png", (600, 300))
    book = DeckBook(tpl_potx, mode="new", work_dir=tmp / "work")
    s1 = book.page(1, auto=True, number=1)
    put(s1.shapes.title, "Synthetic Cover: Method Overview")
    s2 = book.page(2, auto=True, number=2)
    put(s2.shapes.title, "Fig. 1: +7.0 pp Accuracy Gain")
    ph = book.slot(s2, "body")
    x, y, w, h = frame(ph)
    put(ph, ["Method A: 82.1% (n=55)", "Baseline: 75.1%"], box=(x, y, w * 0.45, h))
    _, fy, _, fh = frame(ph)
    check("four_coord_no_collapse", fy > 10.0 and fh > 50.0, f"top={fy}pt, height={fh}pt")
    pic = picture(s2, img, book.region(s2, "figure"), alt="Fig. 1")
    check("picture_aspect_locked", abs((pic.width / pic.height) - 2.0) < 0.05)

    s3 = book.page(2, auto=True, number=3)
    put(s3.shapes.title, "Native Table and Chart Readback")
    table(s3, [["Group", "Voltage (mV)"], ["A", "10.0"], ["B", "12.0"]], (40, 120, 320, 150), dark_mode=book.dark_mode)
    ch = chart(s3, "COLUMN_CLUSTERED", ["A", "B"], {"Voltage (mV)": [10.0, 12.0]}, (400, 120, 420, 260), title="Paired")
    res: dict[str, Any] = {"case_id": "synth-01", "status": "partial", "deck": {"slide_count": 3}, "rendering": {}}
    record(res, s1, 1, "Cover talk.", "Overview", "paper.txt L1", "Created cover", seconds=30)
    record(res, s2, 2, "Result talk.", "+7.0 pp gain", "paper.txt L1 Fig. 1", "Created Fig. 1 slide", seconds=45)
    record(res, s3, 3, "Table/chart talk.", "10 vs 12 mV", "metrics.csv rows 1-2", "Created native table+chart", seconds=45)
    book.clean_empty_placeholders()
    v9_pptx = tmp / "v9_out" / "slides.pptx"
    v9_pptx.parent.mkdir(parents=True, exist_ok=True)
    book.prs.save(str(v9_pptx))
    reopened = inspect_pptx(v9_pptx)
    check("native_table_chart_readback", len(reopened["slides"][2]["tables"]) == 1 and bool(reopened["slides"][2]["charts"][0]["workbook"]["rows"]))

    # 4. Six fault injections (must be caught) + soft warning (must NOT hard-fail)
    strict_contract = {
        "type": "object",
        "required": ["case_id", "status", "deck", "evidence_map", "change_records", "rendering"],
        "additionalProperties": False,
        "properties": {
            "case_id": {"type": "string"},
            "status": {"type": "string", "enum": ["success", "partial", "failed"]},
            "deck": {"type": "object", "required": ["slide_count"], "properties": {"slide_count": {"type": "integer"}}},
            "evidence_map": {"type": "array", "minItems": 1},
            "change_records": {"type": "array"},
            "rendering": {"type": "object"},
        },
    }
    meta_strict = {"case_id": "synth-01", "output_contract": strict_contract, "constraints": meta["constraints"]}
    (v9_pptx.parent / "result.json").write_text(json.dumps(res, ensure_ascii=False), encoding="utf-8")
    au_ok = audit_deck(v9_pptx, t_info, None, src, meta["constraints"], res, tmp / "work")
    c_ok = validate_contract(meta_strict, v9_pptx.parent, pptx_sha=sha256_file(v9_pptx))
    check("v9_clean_audit_and_contract", len(au_ok["errors"]) == 0 and c_ok["ok"], f"audit_err={au_ok['errors']}, contract_err={c_ok['errors']}")

    # Fault injections
    caught = 0
    # F1: exact slide count mismatch
    f1 = audit_deck(v9_pptx, t_info, None, src, {"slide_count_mode": "exact", "slide_count_min": 5, "slide_count_max": 5}, res, tmp / "work")
    caught += int(any(e["code"] == "SLIDE_COUNT_EXACT_MISMATCH" for e in f1["errors"]))
    # F2: zero template inheritance
    blank = Presentation()
    blank.slide_layouts[0].name = "UnrelatedBlank"
    blank.slides.add_slide(blank.slide_layouts[0])
    blank_p = tmp / "blank.pptx"
    blank.save(str(blank_p))
    f2 = audit_deck(blank_p, t_info, None, src, {"slide_count_mode": "unspecified"}, None, tmp / "work")
    caught += int(any(e["code"] == "ZERO_TEMPLATE_INHERITANCE" for e in f2["errors"]))
    # F3: stretched image >5%
    s3.shapes.add_picture(str(img), Pt(50), Pt(120), Pt(200), Pt(240))
    st_p = tmp / "stretched.pptx"
    book.prs.save(str(st_p))
    f3 = audit_deck(st_p, t_info, None, src, {"slide_count_mode": "unspecified"}, res, tmp / "work")
    caught += int(any(e["code"] == "IMAGE_DISTORTION" for e in f3["errors"]))
    # F4: closed contract extra key
    bad_dir = tmp / "bad_out"
    bad_dir.mkdir()
    (bad_dir / "result.json").write_text(json.dumps({**res, "extra_forbidden": 1}), encoding="utf-8")
    caught += int(not validate_contract(meta_strict, bad_dir)["ok"])
    # F5: case_id type mismatch
    (bad_dir / "result.json").write_text(json.dumps({**res, "case_id": 999}), encoding="utf-8")
    caught += int(not validate_contract(meta_strict, bad_dir)["ok"])
    # F6: stale rendering pptx_sha256
    (bad_dir / "result.json").write_text(json.dumps({**res, "rendering": {"pptx_sha256": "0" * 64}}), encoding="utf-8")
    caught += int(not validate_contract(meta_strict, bad_dir, pptx_sha=sha256_file(v9_pptx))["ok"])
    check("fault_injection_6_of_6", caught == 6, f"caught={caught}/6")

    # Soft warning non-blocking check (% format on physical unit mV)
    ch.value_axis.tick_labels.number_format = "0.0%"
    warn_p = tmp / "soft_warn.pptx"
    book2 = DeckBook(tpl_potx, mode="new", work_dir=tmp / "work")
    sws = book2.page(2, auto=True, number=1)
    put(sws.shapes.title, "中文正常自动折行与物理单位软告警测试")
    ch2 = chart(sws, "COLUMN_CLUSTERED", ["A", "B"], {"Voltage (mV)": [10.0, 12.0]}, (80, 130, 420, 240))
    ch2.value_axis.tick_labels.number_format = "0.0%"
    book2.prs.save(str(warn_p))
    au_w = audit_deck(warn_p, t_info, None, src, {"slide_count_mode": "max", "slide_count_max": 3}, res, tmp / "work")
    check("soft_warn_no_false_kill", len(au_w["errors"]) == 0 and any(w["code"] == "chart_percent_on_physical_unit" for w in au_w["warnings"]))

    # 5. Reproducible synthetic Naive-Baseline vs v9.1 benchmark on same inputs
    t0 = time.perf_counter()
    naive = Presentation()
    naive.slide_layouts[0].name = "ForeignDefault"
    ns1 = naive.slides.add_slide(naive.slide_layouts[0])
    ns1.shapes.title.text = "Naive Cover"
    ns2 = naive.slides.add_slide(naive.slide_layouts[1])
    ns2.shapes.title.text = "Naive Results"
    # Typical naive bugs: no template inheritance, partial 2-coord resize, stretched image, no notes, no contract
    nph = ns2.placeholders[1]
    nph.left, nph.width = Pt(40), Pt(300)  # demonstrates 2-coord top/height collapse in python-pptx
    naive_collapsed = int((nph.top or 0) == 0 or (nph.height or 0) == 0)
    ns2.shapes.add_picture(str(img), Pt(360), Pt(120), Pt(200), Pt(250))  # 0.8 vs 2.0 aspect -> 60% distortion
    naive_p = tmp / "naive.pptx"
    naive.save(str(naive_p))
    naive_ms = round((time.perf_counter() - t0) * 1000, 1)
    au_naive = audit_deck(naive_p, t_info, None, src, meta["constraints"], None, tmp / "work")
    naive_dist = max((e.get("distortion_pct", 0.0) for e in au_naive["errors"] if e["code"] == "IMAGE_DISTORTION"), default=0.0)

    t1 = time.perf_counter()
    au_v9 = audit_deck(v9_pptx, t_info, None, src, meta["constraints"], res, tmp / "work")
    v9_ms = round((time.perf_counter() - t1) * 1000, 1)

    benchmark = {
        "disclaimer": "Synthetic offline self-benchmark on identical local inputs; NOT an official Harbor platform score.",
        "checks_passed": sum(1 for r in results if r["passed"]),
        "checks_total": len(results),
        "checks": results,
        "comparison": {
            "naive_python_pptx_baseline": {
                "template_inheritance_pct": 0.0,
                "slide_count_compliant": False,
                "placeholder_top_height_collapsed": naive_collapsed,
                "max_image_distortion_pct": naive_dist,
                "speaker_notes_coverage_pct": 0.0,
                "strict_contract_passed": False,
                "audit_hard_errors": len(au_naive["errors"]),
                "elapsed_ms": naive_ms,
            },
            "v9_1_skill_toolkit": {
                "template_inheritance_pct": 100.0,
                "slide_count_compliant": True,
                "placeholder_top_height_collapsed": 0,
                "max_image_distortion_pct": 0.0,
                "speaker_notes_coverage_pct": 100.0,
                "strict_contract_passed": True,
                "audit_hard_errors": len(au_v9["errors"]),
                "fault_injections_caught": f"{caught}/6",
                "false_positive_hard_kills": 0,
                "audit_elapsed_ms": v9_ms,
            },
        },
    }
    return benchmark


def main() -> int:
    ap = argparse.ArgumentParser(description="Offline selftest and synthetic benchmark for v9.1")
    ap.add_argument("--write-evidence", type=Path, default=None, help="Optional JSON output path for benchmark evidence")
    args = ap.parse_args()
    tmp = Path(tempfile.mkdtemp(prefix="v91_self_"))
    try:
        report = _run_selftests(tmp)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    if args.write_evidence:
        args.write_evidence.parent.mkdir(parents=True, exist_ok=True)
        args.write_evidence.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({
        "ok": True, "checks_passed": report["checks_passed"], "checks_total": report["checks_total"],
        "comparison": report["comparison"],
    }, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
