#!/usr/bin/env python3
"""Stage 2 tests: style_spec parsers, --style-override / --set, Markdown directives, inspect & patch."""

from __future__ import annotations

import json
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
import xml.etree.ElementTree as ET

REPO_ROOT = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = REPO_ROOT / "scripts"
NWP_BIN = SCRIPTS_DIR / "nwp"

sys.path.insert(0, str(SCRIPTS_DIR))
from doc_inspect import inspect_docx  # noqa: E402
from doc_patch import patch_docx  # noqa: E402
from ooxml_utils import NS, W_NS, parse_xml, qn  # noqa: E402
from style_spec import (  # noqa: E402
    apply_style_overrides,
    parse_color,
    parse_first_line_chars,
    parse_font_size_half_pt,
    parse_length_dxa,
    parse_line_spacing,
    parse_set_assignments,
)
from verify_docx import verify_docx  # noqa: E402


class TestStyleSpecParsers(unittest.TestCase):
    def test_units_and_chinese_sizes(self) -> None:
        self.assertEqual(parse_font_size_half_pt("小四"), 24)
        self.assertEqual(parse_font_size_half_pt("五号"), 21)
        self.assertEqual(parse_font_size_half_pt("三号"), 32)
        self.assertEqual(parse_font_size_half_pt("10.5pt"), 21)
        self.assertEqual(parse_length_dxa("2.54cm"), 1440)
        self.assertEqual(parse_length_dxa("1in"), 1440)
        self.assertEqual(parse_length_dxa("12pt"), 240)
        self.assertEqual(parse_line_spacing("1.5x"), (360, "auto"))
        self.assertEqual(parse_line_spacing("exact:22pt"), (440, "exact"))
        self.assertEqual(parse_line_spacing("固定值20磅"), (400, "exact"))
        self.assertEqual(parse_line_spacing("atLeast:20pt"), (400, "atLeast"))
        self.assertEqual(parse_color("#b91c1c"), "B91C1C")
        self.assertEqual(parse_color("navy"), "1E3A5F")
        self.assertEqual(parse_first_line_chars(2), 200)
        self.assertEqual(parse_first_line_chars("2字符"), 200)

    def test_set_assignments_and_merge(self) -> None:
        base = json.loads((REPO_ROOT / "resources/themes/journal_pro.json").read_text(encoding="utf-8"))
        parsed = parse_set_assignments(
            [
                "body.font_cjk=FangSong",
                "body.size=小四",
                "body.line_spacing=exact:22pt",
                "page.margin_left=3.18cm",
                "headings.h2.align=center",
                "headings.h2.page_break_before=true",
                "table.style=grid",
                "header_footer.footer_style=plain_number",
                "header_footer.footer_align=right",
            ]
        )
        merged = apply_style_overrides(base, parsed)
        self.assertEqual(merged["fonts"]["cjk_body"], "FangSong")
        self.assertEqual(merged["sizes_half_pt"]["body"], 24)
        self.assertEqual(merged["typography"]["body_line"], 440)
        self.assertEqual(merged["typography"]["body_line_rule"], "exact")
        self.assertEqual(merged["page"]["margin_left_dxa"], 1803)
        self.assertEqual(merged["headings"]["h2"]["align"], "center")
        self.assertTrue(merged["headings"]["h2"]["page_break_before"])
        self.assertEqual(merged["typography"]["table_style"], "grid")
        self.assertEqual(merged["typography"]["footer_style"], "plain_number")
        self.assertEqual(merged["header_footer"]["footer_align"], "right")


class TestDirectivesInspectPatch(unittest.TestCase):
    def test_overrides_directives_and_surgical_patch_loop(self) -> None:
        from PIL import Image

        with tempfile.TemporaryDirectory() as tmp:
            tdir = Path(tmp)
            figs = tdir / "figs"
            figs.mkdir()
            (figs / "diagram.svg").write_text(
                '<svg xmlns="http://www.w3.org/2000/svg" width="200" height="100">'
                '<rect width="200" height="100" fill="#2B4C7E"/></svg>',
                encoding="utf-8",
            )
            Image.new("RGB", (200, 100), color=(43, 76, 126)).save(figs / "diagram.png")

            md = tdir / "rich.md"
            md.write_text(
                "# 精细排版与外科微调测试\n\n"
                "这是一段包含 [红色加粗重点]{color=\"#B91C1C\" bold=\"true\" size=\"11pt\"} 的正文。\n\n"
                "::: {.table style=\"grid\" widths=\"20,50,30\" header-bg=\"#F3F4F6\"}\n"
                "| 编号 | 说明 | 数值 |\n|---|---|---:|\n| A1 | 核心测试项 | 99.5 |\n"
                ":::\n\n"
                "::: {.pagebreak}\n:::\n\n"
                "## 一、横向宽页测试\n\n"
                "::: {.landscape}\n"
                "这是横向页面里的宽表格区域。\n\n"
                "![图 1 测试图](figs/diagram.svg)\n"
                ":::\n\n"
                "## 二、落款测试\n\n"
                "::: {.signature}\n"
                "测试单位\n\n"
                "日期：2026 年 12 月\n"
                ":::\n",
                encoding="utf-8",
            )

            out_docx = tdir / "rich.docx"
            subprocess.run(
                [
                    str(NWP_BIN),
                    "build",
                    str(md),
                    "--compiler",
                    "pandoc",
                    "--style-override",
                    str(REPO_ROOT / "examples/style_override_sample.json"),
                    "--set",
                    "header_footer.header_even_left=偶数页眉",
                    "--set",
                    "headings.h2.page_break_before=false",
                    "--out",
                    str(out_docx),
                ],
                check=True,
                capture_output=True,
                text=True,
            )

            # 1. Verify clean package (zero @@NWP_ sentinels, 1 SVG blip)
            rep = verify_docx(out_docx, expect_svg=1)
            self.assertTrue(rep["ok"], rep)

            # 2. Verify styles.xml & settings.xml honored exact line spacing, 小四, odd/even headers
            with zipfile.ZipFile(out_docx, "r") as zf:
                styles_xml = zf.read("word/styles.xml").decode("utf-8")
                settings_xml = zf.read("word/settings.xml").decode("utf-8")
                doc_xml = zf.read("word/document.xml").decode("utf-8")
                self.assertIn('w:line="440"', styles_xml)
                self.assertIn('w:lineRule="exact"', styles_xml)
                self.assertIn("evenAndOddHeaders", settings_xml)
                self.assertIn("word/header2.xml", zf.namelist())
                self.assertIn('w:orient="landscape"', doc_xml)
                self.assertIn('w:color w:val="B91C1C"', doc_xml)
                self.assertIn('w:type="page"', doc_xml)

            # 3. Inspect structure
            info = inspect_docx(out_docx)
            self.assertGreaterEqual(info["counts"]["sections"], 3)
            self.assertEqual(info["counts"]["tables"], 1)
            self.assertEqual(info["counts"]["images"], 1)
            self.assertTrue(info["images"][0]["has_svg_blip"])
            # Table widths roughly 20/50/30
            pcts = info["tables"][0]["col_widths_pct"]
            self.assertAlmostEqual(pcts[0], 20.0, delta=1.5)
            self.assertAlmostEqual(pcts[1], 50.0, delta=1.5)
            self.assertAlmostEqual(pcts[2], 30.0, delta=1.5)
            orig_w_cm = info["images"][0]["width_cm"]

            # 4. Surgical patch via CLI
            patched_docx = tdir / "patched.docx"
            ops = [
                {"op": "insert_page_break", "target": {"heading": "二、落款测试"}, "position": "before"},
                {"op": "replace_text", "find": "测试单位", "replace": "开源出版实验室"},
                {"op": "resize_image", "target": {"image": 0}, "width": "8cm"},
                {
                    "op": "style_table",
                    "target": {"table": 0},
                    "widths": [15, 65, 20],
                    "cells": [{"row": 1, "col": 2, "bg": "#FEF3C7", "bold": True, "text": "100.0"}],
                },
                {"op": "style_paragraph", "target": {"match": "日期："}, "color": "#1E3A5F", "bold": True},
                {"op": "set_header_footer", "part": "header", "text": "修订版页眉"},
            ]
            ops_file = tdir / "ops.json"
            ops_file.write_text(json.dumps(ops, ensure_ascii=False), encoding="utf-8")

            subprocess.run(
                [str(NWP_BIN), "patch", str(out_docx), "--ops", str(ops_file), "--out", str(patched_docx)],
                check=True,
                capture_output=True,
                text=True,
            )

            rep2 = verify_docx(patched_docx, expect_svg=1)
            self.assertTrue(rep2["ok"], rep2)

            info2 = inspect_docx(patched_docx)
            self.assertAlmostEqual(info2["images"][0]["width_cm"], 8.0, delta=0.1)
            self.assertNotEqual(orig_w_cm, info2["images"][0]["width_cm"])
            self.assertAlmostEqual(info2["tables"][0]["col_widths_pct"][1], 65.0, delta=1.5)
            all_text = "\n".join(p["text"] for p in info2["paragraphs"])
            self.assertIn("开源出版实验室", all_text)

            with zipfile.ZipFile(patched_docx, "r") as zf:
                self.assertIn("修订版页眉", zf.read("word/header1.xml").decode("utf-8"))
                doc2 = zf.read("word/document.xml").decode("utf-8")
                self.assertIn("FEF3C7", doc2)
                self.assertIn("100.0", doc2)


if __name__ == "__main__":
    unittest.main()
