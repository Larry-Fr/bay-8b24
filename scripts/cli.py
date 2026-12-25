#!/usr/bin/env python3
"""Unified CLI for academic-ppt-template-adapter: inspect, crop-pdf, audit, check-contract."""
from __future__ import annotations

import argparse
import html
import json
import sys
import zipfile
from pathlib import Path
from typing import Any

from audit_render import audit_deck, render_and_verify
from ooxml_inspect import inspect_pptx, normalize_template, route_mode, sha256_file
from source_intake import crop_pdf_region, extract_sources, parse_case_and_workorders, probe_environment, read_json


def _write_json(path: Path, data: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def _fits_type(expected: str, value: Any) -> bool:
    return {
        "string": isinstance(value, str),
        "object": isinstance(value, dict),
        "array": isinstance(value, list),
        "boolean": isinstance(value, bool),
        "null": value is None,
        "number": isinstance(value, (int, float)) and not isinstance(value, bool),
        "integer": (isinstance(value, int) and not isinstance(value, bool))
        or (isinstance(value, float) and value.is_integer()),
    }.get(expected, True)


def _walk_schema(spec: Any, value: Any, path: str, errors: list[str], warnings: list[str]) -> None:
    if not isinstance(spec, dict):
        return
    ts = spec.get("type")
    if isinstance(ts, str):
        ts = [ts]
    if isinstance(ts, list) and ts and all(isinstance(t, str) for t in ts):
        if not any(_fits_type(t, value) for t in ts):
            errors.append(f"{path}: expected type {ts}, got {type(value).__name__}")
            return
    if isinstance(spec.get("enum"), list) and value not in spec["enum"]:
        errors.append(f"{path}: value {value!r} not in enum {spec['enum']}")
    if any(k in spec for k in ("$ref", "anyOf", "oneOf", "allOf", "if", "not")):
        warnings.append(f"{path}: contains advanced JSON Schema combinator; verify manually.")
    if isinstance(value, list):
        if isinstance(spec.get("minItems"), int) and len(value) < spec["minItems"]:
            errors.append(f"{path}: array length {len(value)} < minItems {spec['minItems']}")
        if "items" in spec:
            for i, elem in enumerate(value):
                _walk_schema(spec["items"], elem, f"{path}[{i}]", errors, warnings)
        return
    if not isinstance(value, dict):
        return
    req = spec.get("required") or spec.get("required_fields") or []
    if isinstance(req, list):
        for key in req:
            if isinstance(key, str) and key not in value:
                errors.append(f"{path}.{key}: missing required field")
    props = spec.get("properties")
    if isinstance(props, dict):
        for k, sub in props.items():
            if k in value:
                _walk_schema(sub, value[k], f"{path}.{k}", errors, warnings)
        if spec.get("additionalProperties") is False and not spec.get("patternProperties"):
            for extra in sorted(set(value.keys()) - set(props.keys())):
                errors.append(f"{path}.{extra}: undeclared key forbidden by additionalProperties=false")


def validate_contract(
    case_meta: dict[str, Any],
    output_dir: Path,
    extra_files: list[str] | None = None,
    pptx_sha: str | None = None,
) -> dict[str, Any]:
    """Recursively validate result.json, case_id value/type, deliverables, and render freshness."""
    errors: list[str] = []
    warnings: list[str] = []
    res_path = output_dir / "result.json"
    if not res_path.is_file():
        return {"ok": False, "errors": ["result.json is missing"], "warnings": []}
    try:
        data = read_json(res_path)
    except Exception as exc:
        return {"ok": False, "errors": [f"result.json is invalid JSON: {exc}"], "warnings": []}
    if not isinstance(data, dict):
        return {"ok": False, "errors": ["result.json root must be a JSON object"], "warnings": []}

    cid = case_meta.get("case_id")
    if cid is not None:
        if "case_id" not in data or type(data["case_id"]) is not type(cid) or data["case_id"] != cid:
            errors.append(f"case_id mismatch: expected {cid!r} ({type(cid).__name__}), got {data.get('case_id')!r}")

    contract = case_meta.get("output_contract")
    if isinstance(contract, dict):
        if any(k in contract for k in ("required", "required_fields", "properties", "type")):
            _walk_schema(contract, data, "$", errors, warnings)
        elif "fields" in contract:
            flds = contract["fields"]
            if isinstance(flds, list):
                for item in flds:
                    name = item if isinstance(item, str) else (item.get("name") if isinstance(item, dict) else None)
                    if name and name not in data:
                        errors.append(f"$.{name}: missing required contract field")
            elif isinstance(flds, dict):
                for name in flds:
                    if name not in data:
                        errors.append(f"$.{name}: missing required contract field")
        else:
            for k in contract:
                if k not in data:
                    errors.append(f"$.{k}: missing contract key")
    elif isinstance(contract, list):
        for k in contract:
            if isinstance(k, str) and k not in data:
                errors.append(f"$.{k}: missing required contract field")

    # Verify required deliverables exist, non-empty, inside output_dir, and structurally valid
    req_files = list(case_meta.get("constraints", {}).get("required_files") or [])
    if extra_files:
        req_files.extend(extra_files)
    observed: dict[str, int] = {}
    out_root = output_dir.resolve()
    for rel in dict.fromkeys(req_files):
        clean_rel = rel[len("/app/output/"):] if rel.startswith("/app/output/") else rel.lstrip("/")
        p = (out_root / clean_rel).resolve()
        if not p.is_relative_to(out_root) or not p.is_file() or p.stat().st_size == 0:
            errors.append(f"Required deliverable missing/empty/outside output: {rel}")
            continue
        if p.suffix.lower() == ".pptx":
            try:
                with zipfile.ZipFile(p, "r") as zf:
                    if zf.testzip() is not None or "ppt/presentation.xml" not in zf.namelist():
                        errors.append(f"Corrupt PPTX archive: {rel}")
            except Exception as exc:
                errors.append(f"Unopenable PPTX {rel}: {exc}")
        elif p.suffix.lower() == ".json":
            try:
                read_json(p)
            except Exception as exc:
                errors.append(f"Invalid JSON deliverable {rel}: {exc}")
        observed[rel] = p.stat().st_size

    # Verify render sha256 freshness when result claims success
    ren = data.get("rendering")
    if isinstance(ren, dict) and pptx_sha and ren.get("pptx_sha256") and ren["pptx_sha256"] != pptx_sha:
        errors.append("Stale rendering metadata: rendering.pptx_sha256 does not match current PPTX on disk.")

    return {"ok": not errors, "errors": errors, "warnings": warnings, "files": observed}


def _resolve_output_targets(case_meta: dict[str, Any], output_dir: Path, result_data: dict[str, Any] | None) -> tuple[Path, Path, Path]:
    op = case_meta.get("constraints", {}).get("output_paths") or {}
    deck_block = (result_data or {}).get("deck") if isinstance(result_data, dict) else {}
    ren_block = (result_data or {}).get("rendering") if isinstance(result_data, dict) else {}

    def _pick(raw: Any, default: str) -> Path:
        s = str(raw).strip() if isinstance(raw, str) and raw.strip() else default
        if s.startswith("/app/output/"):
            s = s[len("/app/output/"):]
        return (output_dir / s).resolve()

    pptx_p = _pick(op.get("pptx") or (deck_block or {}).get("pptx_path"), "slides.pptx")
    if not pptx_p.is_file():
        found = sorted(output_dir.glob("*.pptx"))
        if found:
            pptx_p = found[0]
    pdf_p = _pick(op.get("pdf") or (ren_block or {}).get("pdf_path"), "preview/preview.pdf")
    prev_dir = pdf_p.parent if pdf_p.parent != output_dir else (output_dir / "preview")
    return pptx_p, pdf_p, prev_dir


def _write_review_html(output_dir: Path, result_data: dict[str, Any], render_rep: dict[str, Any]) -> Path:
    ev_by_slide = {e.get("slide"): e for e in (result_data.get("evidence_map") or []) if isinstance(e, dict)}
    ch_by_slide = {c.get("slide"): c for c in (result_data.get("change_records") or []) if isinstance(c, dict)}
    rows = []
    for i, png in enumerate(render_rep.get("png_paths") or [], 1):
        rel = Path(png).relative_to(output_dir).as_posix() if Path(png).is_relative_to(output_dir) else png
        ev = ev_by_slide.get(i, {})
        ch = ch_by_slide.get(i, {})
        rows.append(
            f"<section style='border:1px solid #d0d7de;padding:12px;margin:12px 0;border-radius:8px'>"
            f"<h3>Slide {i}: {html.escape(str(ev.get('claim', '')))}</h3>"
            f"<img src='{html.escape(rel)}' style='max-width:720px;border:1px solid #ccc'><br>"
            f"<p><b>Source:</b> {html.escape(str(ev.get('source_loc', '')))} | "
            f"<b>Conditions:</b> {html.escape(str(ev.get('conditions', '')))}<br>"
            f"<b>Change:</b> {html.escape(str(ch.get('change', '')))}</p></section>"
        )
    out = output_dir / "review.html"
    out.write_text(f"<!doctype html><meta charset='utf-8'><title>Deck Review</title><body>{''.join(rows)}</body>", encoding="utf-8")
    return out


def cmd_inspect(args: argparse.Namespace, quiet: bool = False) -> int:
    in_dir, work_dir = Path(args.input).resolve(), Path(args.work).resolve()
    work_dir.mkdir(parents=True, exist_ok=True)
    env_info = probe_environment(in_dir)
    case_meta = parse_case_and_workorders(in_dir)
    sources = extract_sources(in_dir, work_dir)

    tpl_info = None
    if case_meta["target_template"]:
        norm_tpl = normalize_template(Path(case_meta["target_template"]), work_dir)
        tpl_info = inspect_pptx(norm_tpl)
        tpl_info["normalized_path"] = str(norm_tpl)

    start_info = None
    if case_meta["starting_deck"]:
        start_info = inspect_pptx(Path(case_meta["starting_deck"]), extract_media_dir=work_dir / "starting_assets")

    routing = route_mode(tpl_info, start_info)
    report = {
        "environment": env_info, "case_meta": case_meta, "routing": routing,
        "template_info": tpl_info, "starting_deck_info": start_info, "sources": sources,
    }
    _write_json(work_dir / "inspect_report.json", report)

    brief = {
        "case_id": case_meta["case_id"], "routing": routing,
        "constraints": case_meta["constraints"],
        "template_file": tpl_info["normalized_path"] if tpl_info else None,
        "template_size_pt": tpl_info["size_pt"] if tpl_info else None,
        "template_polarity": tpl_info["masters"][0]["themes"][0]["polarity"] if (tpl_info and tpl_info["masters"] and tpl_info["masters"][0]["themes"]) else None,
        "layouts": [
            {"master": l["master_index"], "layout": l["layout_index"], "name": l["name"],
             "slots": [(p["idx"], p["type"]) for p in l["placeholders"]]}
            for l in (tpl_info["layouts"] if tpl_info else [])
        ],
        "starting_deck_slides": start_info["total_slide_count"] if start_info else 0,
        "pdfs": sources["pdfs"], "tables": [{k: v for k, v in t.items() if k != "preview_rows"} for t in sources["tables"]],
        "captions_count": len(sources["captions"]),
    }
    if not quiet:
        print(json.dumps(brief, ensure_ascii=False, indent=2))
    return 0


def cmd_audit(args: argparse.Namespace) -> int:
    in_dir, work_dir, out_dir = Path(args.input).resolve(), Path(args.work).resolve(), Path(args.output).resolve()
    work_dir.mkdir(parents=True, exist_ok=True)
    insp_path = work_dir / "inspect_report.json"
    if insp_path.is_file():
        insp = read_json(insp_path)
    else:
        cmd_inspect(argparse.Namespace(input=str(in_dir), work=str(work_dir)), quiet=True)
        insp = read_json(insp_path)

    case_meta = insp["case_meta"]
    res_path = out_dir / "result.json"
    result_data = read_json(res_path) if res_path.is_file() else None
    pptx_p, pdf_p, prev_dir = _resolve_output_targets(case_meta, out_dir, result_data)
    if args.pptx:
        pptx_p = Path(args.pptx).resolve()

    if not pptx_p.is_file():
        rep = {"ok": False, "errors": [{"code": "MISSING_PPTX", "msg": f"PPTX not found: {pptx_p}"}], "warnings": []}
        _write_json(work_dir / "audit_report.json", rep)
        print(json.dumps(rep, ensure_ascii=False, indent=2))
        return 1

    audit_rep = audit_deck(
        pptx_p, insp.get("template_info"), insp.get("starting_deck_info"),
        insp.get("sources"), case_meta["constraints"], result_data, work_dir,
    )
    render_rep = render_and_verify(
        pptx_p, pdf_p, prev_dir, work_dir,
        renderer_cmd=args.renderer_cmd,
        resources_templates=insp.get("environment", {}).get("renderer_templates"),
        expected_slides=audit_rep["visible_slides"],
    )
    for rerr in render_rep.get("errors", []):
        audit_rep["errors"].append({"code": "RENDER_ERROR", "msg": rerr})

    if args.sync and isinstance(result_data, dict):
        rel_pdf = Path(render_rep["pdf_path"]).relative_to(out_dir).as_posix() if render_rep.get("pdf_path") and Path(render_rep["pdf_path"]).is_relative_to(out_dir) else render_rep.get("pdf_path")
        rel_pngs = [Path(p).relative_to(out_dir).as_posix() if Path(p).is_relative_to(out_dir) else p for p in render_rep.get("png_paths", [])]
        ren_obj = result_data.setdefault("rendering", {}) if isinstance(result_data.get("rendering"), (dict, type(None))) else None
        if isinstance(ren_obj, dict):
            ren_obj.update({
                "pptx_sha256": audit_rep["pptx_sha256"], "pdf_path": rel_pdf,
                "pdf_sha256": render_rep.get("pdf_sha256"), "png_paths": rel_pngs,
                "pdf_pages": render_rep.get("pdf_pages", 0), "pdf_fonts": render_rep.get("pdf_fonts", []),
                "status": render_rep["status"], "page_checks": audit_rep["page_checks"],
            })
            _write_json(res_path, result_data)

    contract_rep = validate_contract(case_meta, out_dir, pptx_sha=audit_rep["pptx_sha256"]) if res_path.is_file() else {"ok": True, "errors": [], "warnings": ["result.json not yet written"]}
    for cerr in contract_rep["errors"]:
        audit_rep["errors"].append({"code": "CONTRACT_ERROR", "msg": cerr})
    if isinstance(result_data, dict) and result_data.get("status") == "success" and render_rep["status"] != "rendered_ok":
        audit_rep["errors"].append({"code": "SUCCESS_WITHOUT_VALID_RENDER", "msg": f"status=success requires rendered_ok, got {render_rep['status']}"})

    if args.review and isinstance(result_data, dict):
        _write_review_html(out_dir, result_data, render_rep)

    full = {"ok": not audit_rep["errors"], "audit": audit_rep, "render": render_rep, "contract": contract_rep}
    _write_json(work_dir / "audit_report.json", full)
    print(json.dumps({
        "ok": full["ok"], "visible_slides": audit_rep["visible_slides"],
        "render_status": render_rep["status"], "error_count": len(audit_rep["errors"]),
        "warning_count": len(audit_rep["warnings"]) + len(render_rep["warnings"]),
        "errors": audit_rep["errors"], "warnings": (audit_rep["warnings"] + [{"code": "RENDER_WARN", "msg": w} for w in render_rep["warnings"]])[:20],
    }, ensure_ascii=False, indent=2))
    return 0 if full["ok"] else 1


def main() -> int:
    ap = argparse.ArgumentParser(description="Academic PPT template adapter CLI")
    sub = ap.add_subparsers(dest="cmd", required=True)

    p_in = sub.add_parser("inspect")
    p_in.add_argument("--input", required=True)
    p_in.add_argument("--work", required=True)

    p_cp = sub.add_parser("crop-pdf")
    p_cp.add_argument("--pdf", required=True)
    p_cp.add_argument("--page", type=int, required=True)
    p_cp.add_argument("--bbox", required=True, help="x0,y0,x1,y1 in 0..1")
    p_cp.add_argument("--dpi", type=int, default=220)
    p_cp.add_argument("--out", required=True)

    p_au = sub.add_parser("audit")
    p_au.add_argument("--input", required=True)
    p_au.add_argument("--work", required=True)
    p_au.add_argument("--output", required=True)
    p_au.add_argument("--pptx", default=None)
    p_au.add_argument("--renderer-cmd", default=None)
    p_au.add_argument("--sync", action="store_true")
    p_au.add_argument("--review", action="store_true")

    p_cc = sub.add_parser("check-contract")
    p_cc.add_argument("--input", required=True)
    p_cc.add_argument("--output", required=True)
    p_cc.add_argument("files", nargs="*")

    args = ap.parse_args()
    if args.cmd == "inspect":
        return cmd_inspect(args)
    if args.cmd == "crop-pdf":
        vals = tuple(float(x) for x in args.bbox.split(","))
        print(json.dumps(crop_pdf_region(Path(args.pdf), args.page, vals, args.dpi, Path(args.out)), ensure_ascii=False))
        return 0
    if args.cmd == "audit":
        return cmd_audit(args)
    case_meta = parse_case_and_workorders(Path(args.input).resolve())
    rep = validate_contract(case_meta, Path(args.output).resolve(), extra_files=args.files)
    print(json.dumps(rep, ensure_ascii=False, indent=2))
    return 0 if rep["ok"] else 1


if __name__ == "__main__":
    sys.exit(main())
