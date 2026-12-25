#!/usr/bin/env python3
"""轻量离线自测脚本：覆盖 inspect、native 适配、契约校验、证据定位与缺渲染器降级。"""
from __future__ import annotations

import json
import subprocess
import sys
import tempfile
from pathlib import Path
from unittest import mock

from PIL import Image
from pptx import Presentation
from pptx.util import Inches

ROOT = Path(__file__).resolve().parents[1]
SCRIPTS = ROOT / "scripts"
sys.path.insert(0, str(SCRIPTS))

import evidence  # noqa: E402
import native  # noqa: E402
import template_tool  # noqa: E402


def _make_sample_inputs(base: Path) -> tuple[Path, Path, Path]:
    tpl = base / "dept_template.pptx"
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    s0 = prs.slides.add_slide(prs.slide_layouts[0])
    s0.shapes.title.text = "样板封面"
    s1 = prs.slides.add_slide(prs.slide_layouts[1])
    s1.shapes.title.text = "样板正文"
    s1.placeholders[1].text = "样板要点"
    prs.save(str(tpl))

    fig = base / "fig1.png"
    Image.new("RGB", (600, 400), (60, 120, 190)).save(str(fig))

    paper = base / "paper.txt"
    paper.write_text(
        "Table 1 Summary\n"
        "Model    Flux (LMH)   Rejection (%)\n"
        "DCM-2    48.6         99.3\n"
        "Control  31.2         98.1\n",
        encoding="utf-8",
    )
    case = {
        "case_id": "selftest-001",
        "template": "dept_template.pptx",
        "paper_text": "paper.txt",
        "max_slides": 4,
        "output_contract": {
            "type": "object",
            "required": ["case_id", "status", "deck", "template", "evidence_map", "sources", "rendering", "uncertainty", "limits"],
            "properties": {"case_id": {"type": "string"}, "status": {"type": "string"}},
        },
    }
    (base / "case.json").write_text(json.dumps(case, ensure_ascii=False, indent=2), encoding="utf-8")
    return tpl, fig, paper


def run_selftest() -> None:
    with tempfile.TemporaryDirectory() as td:
        tmp = Path(td)
        in_dir, work_dir, out_dir = tmp / "in", tmp / "work", tmp / "out"
        in_dir.mkdir(); work_dir.mkdir(); out_dir.mkdir()
        tpl, fig, _ = _make_sample_inputs(in_dir)

        # 1. inspect CLI
        p1 = subprocess.run([sys.executable, "-B", str(SCRIPTS / "template_tool.py"),
                             "inspect", "--input", str(in_dir), "--work", str(work_dir)],
                            capture_output=True, text=True, encoding="utf-8")
        assert p1.returncode == 0, p1.stderr
        insp = json.loads((work_dir / "inspect_report.json").read_text(encoding="utf-8-sig"))
        assert insp["case_id"] == "selftest-001" and insp["template_info"]["valid"]

        # 2. native 适配构建 + 证据定位校验
        book = native.Book(str(tpl))
        s = book.page(2, auto=True, number=1)
        native.put(s.shapes.title, "核心通量对比")
        ph = book.slot(s, "body")
        if ph is not None:
            x, y, w, h = native.frame(ph)
            native.put(ph, "DCM-2 水通量 48.6 LMH（对照组 31.2 LMH）。", box=(x, y, w * 0.48, h * 0.4))
        native.picture(s, str(fig), book.region(s, "figure"))
        result = {
            "case_id": "selftest-001", "status": "partial", "deck": {"pptx_path": "slides.pptx"},
            "template": {"source": "dept_template.pptx"}, "sources": ["paper.txt", "dept_template.pptx"],
            "rendering": {}, "uncertainty": [{"item": "p-value", "reason": "原文未报告"}],
            "limits": ["无 LibreOffice 时诚实降级为 partial"],
        }
        native.record(result, s, 1, "第 1 页对照 Table 1 说明 DCM-2 优势。", "DCM-2 通量 48.6 LMH",
                      "paper.txt Table 1", "迁入正文样页",
                      checks=[{"file": "paper.txt", "page": 1, "ref": "Table 1", "row": "DCM-2", "column": "Flux", "value": "48.6", "unit": "LMH"}])
        book.prs.save(str(out_dir / "slides.pptx"))
        (out_dir / "result.json").write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")

        # 3. 契约校验 + 缺渲染器降级路径（mock render 不可用）
        keys = evidence.extract_contract_keys(json.loads((in_dir / "case.json").read_text(encoding="utf-8")))
        assert "case_id" in keys and "type" not in keys
        with mock.patch.object(template_tool, "render", side_effect=RuntimeError("Need LibreOffice and pdftoppm")), \
             mock.patch.object(sys, "argv", ["template_tool.py", "audit", "--input", str(in_dir), "--work", str(work_dir), "--output", str(out_dir), "--sync"]):
            rc = template_tool.main()
        assert rc == 0, f"缺渲染器 partial 降级应返回 rc=0，实际 {rc}"
        rep = json.loads((work_dir / "audit_report.json").read_text(encoding="utf-8-sig"))
        assert rep["errors"] == [] and any("未完成本轮导出" in w or "LibreOffice" in w for w in rep["warnings"])
    print("SELFTEST_PASSED: inspect + native + contract + fallback_partial OK")


if __name__ == "__main__":
    run_selftest()
