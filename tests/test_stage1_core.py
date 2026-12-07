#!/usr/bin/env python3
"""Stage 1 core tests: portability hygiene, CLI dispatch, build, fill, dual-track SVG, and verify gates."""

from __future__ import annotations

import json
import os
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = REPO_ROOT / "scripts"
NWP_BIN = SCRIPTS_DIR / "nwp"

sys.path.insert(0, str(SCRIPTS_DIR))
from ooxml_utils import W_NS, parse_xml, qn, serialize_xml  # noqa: E402
from verify_docx import verify_docx  # noqa: E402


class TestPortabilityHygiene(unittest.TestCase):
    def test_no_personal_paths_in_repo(self) -> None:
        """Ensure zero hardcoded user-specific home paths exist in tracked repository files."""
        skip_dirs = {".git", ".venv", "__pycache__", "_word_stage"}
        forbidden_tokens = ("/Users/", "native-word-pipeline")
        offenders: list[str] = []
        for path in REPO_ROOT.rglob("*"):
            if any(part in skip_dirs for part in path.parts) or not path.is_file():
                continue
            if path.suffix.lower() in {".png", ".jpg", ".pdf", ".docx", ".pyc"}:
                continue
            if path.resolve() == Path(__file__).resolve():
                continue
            text = path.read_text(encoding="utf-8", errors="ignore")
            for tok in forbidden_tokens:
                if tok in text:
                    offenders.append(f"{path.relative_to(REPO_ROOT)} contains {tok!r}")
        self.assertEqual(offenders, [], f"Personal/legacy path leakage detected: {offenders}")

    def test_nwp_doctor_and_themes(self) -> None:
        res_doc = subprocess.run([str(NWP_BIN), "doctor", "--json"], capture_output=True, text=True, check=True)
        info = json.loads(res_doc.stdout)
        self.assertEqual(info["resources"]["theme_count"], 6)
        self.assertTrue(info["resources"]["semantic_lua"])
        self.assertTrue(info["resources"]["word_applescript"])
        self.assertEqual(info["word_stage"]["mode"], "skill_local_stage")
        self.assertEqual(Path(info["word_stage"]["dir"]).resolve(), (REPO_ROOT / "_word_stage").resolve())

        res_th = subprocess.run([str(NWP_BIN), "themes", "--json"], capture_output=True, text=True, check=True)
        themes = json.loads(res_th.stdout)
        names = {t["name"] for t in themes}
        self.assertIn("journal_pro", names)
        self.assertEqual(len(themes), 6)


class TestBuildFillVerify(unittest.TestCase):
    def test_build_pandoc_with_cover_and_svg_dual_track(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tdir = Path(tmp)
            figs = tdir / "figs"
            figs.mkdir()

            # Create minimal valid SVG + paired 1x1 PNG
            svg_path = figs / "sample.svg"
            svg_path.write_text(
                '<svg xmlns="http://www.w3.org/2000/svg" width="120" height="60">'
                '<rect width="120" height="60" fill="#1F2937"/></svg>',
                encoding="utf-8",
            )
            from PIL import Image

            Image.new("RGB", (120, 60), color=(31, 41, 55)).save(figs / "sample.png")

            md_path = tdir / "doc.md"
            md_path.write_text(
                "# 测试标题\n\n"
                "| 项目 | 内容 |\n|---|---|\n| 版本 | v3.0<br>Test |\n\n"
                "> **摘要**：含行内公式 $\\mathcal{O}(n \\log n)$。\n\n"
                "## 一、实验结果\n\n"
                "| 方法 | 延迟 (ms) |\n|---|---:|\n| Ours | 3.2 |\n\n"
                ": 表 1 核心对比（测试条件：本地离线自动化测试环境验证表底注拆分逻辑）\n\n"
                "::: {.callout title=\"提示\"}\n核心结论。\n:::\n\n"
                "![图 1 双轨图](figs/sample.svg)\n",
                encoding="utf-8",
            )
            out_docx = tdir / "out.docx"
            subprocess.run(
                [
                    str(NWP_BIN),
                    "build",
                    str(md_path),
                    "--compiler",
                    "pandoc",
                    "--theme",
                    "journal_pro",
                    "--subtitle",
                    "Unit Test Subtitle",
                    "--header-left",
                    "Left",
                    "--header-right",
                    "Right",
                    "--cover-json",
                    str(REPO_ROOT / "examples/cover_sample.json"),
                    "--out",
                    str(out_docx),
                ],
                check=True,
                capture_output=True,
                text=True,
            )

            report = verify_docx(out_docx, expect_svg=1)
            self.assertTrue(report["ok"], f"verify failed: {report}")
            self.assertEqual(report["metrics"]["sections"], 3)
            self.assertEqual(report["metrics"]["svg_blips"], 1)

            # Confirm dirty field regression detector triggers if w:dirty="true" is injected
            dirty_docx = tdir / "dirty.docx"
            with zipfile.ZipFile(out_docx, "r") as zin, zipfile.ZipFile(dirty_docx, "w") as zout:
                for item in zin.infolist():
                    data = zin.read(item.filename)
                    if item.filename == "word/document.xml":
                        root, ns = parse_xml(data)
                        fld = root.find(f".//{{{W_NS}}}fldChar")
                        self.assertIsNotNone(fld)
                        fld.set(qn("w:dirty"), "true")
                        data = serialize_xml(root, ns)
                    zout.writestr(item, data)
            bad_report = verify_docx(dirty_docx)
            self.assertFalse(bad_report["ok"])
            failed_names = {c["name"] for c in bad_report["checks"] if not c["ok"]}
            self.assertIn("no_dirty_fields", failed_names)

    def test_fill_docxtpl_form(self) -> None:
        from docx import Document

        with tempfile.TemporaryDirectory() as tmp:
            tdir = Path(tmp)
            tpl = tdir / "tpl.docx"
            doc = Document()
            doc.add_heading("审批表：{{ title }}", level=1)
            doc.add_paragraph("申请人：{{ applicant }}")
            doc.save(tpl)

            data_json = tdir / "data.json"
            data_json.write_text(json.dumps({"title": "开题申请", "applicant": "测试员"}), encoding="utf-8")
            out_docx = tdir / "filled.docx"

            subprocess.run(
                [str(NWP_BIN), "fill", "--template", str(tpl), "--data", str(data_json), "--out", str(out_docx)],
                check=True,
                capture_output=True,
                text=True,
            )
            report = verify_docx(out_docx)
            self.assertTrue(report["ok"], report)
            filled_doc = Document(out_docx)
            full_text = "\n".join(p.text for p in filled_doc.paragraphs)
            self.assertIn("开题申请", full_text)
            self.assertIn("测试员", full_text)


if __name__ == "__main__":
    unittest.main()
