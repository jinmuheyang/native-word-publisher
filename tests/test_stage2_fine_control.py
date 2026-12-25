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
NWP_BIN = SCRIPTS_DIR / ("nwp.cmd" if sys.platform == "win32" else "nwp")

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
        base = json.loads((REPO_ROOT / "resources/themes/business.json").read_text(encoding="utf-8"))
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

    def test_unknown_override_key_fails_fast_with_hint(self) -> None:
        base = json.loads((REPO_ROOT / "resources/themes/business.json").read_text(encoding="utf-8"))
        with self.assertRaisesRegex(ValueError, r"body\.font_cn.*body\.font_cjk"):
            apply_style_overrides(base, parse_set_assignments(["body.font_cn=FangSong"]))
        with self.assertRaisesRegex(ValueError, r"page\.margin.*page\.margins"):
            apply_style_overrides(base, {"page": {"margin": "2.54cm"}})
        with self.assertRaisesRegex(ValueError, r"headings\.h1\.space_top"):
            apply_style_overrides(base, {"headings": {"h1": {"space_top": "12pt"}}})
        with self.assertRaisesRegex(ValueError, r"tables.*table"):
            apply_style_overrides(base, {"tables": {"style": "grid"}})
        # Bundled theme files with metadata keys remain valid when passed to --style-override
        for theme_file in (REPO_ROOT / "resources/themes").glob("*.json"):
            theme_dict = json.loads(theme_file.read_text(encoding="utf-8"))
            merged = apply_style_overrides(base, theme_dict)
            self.assertIn("fonts", merged)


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
                encoding="utf-8",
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
                encoding="utf-8",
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

    def test_patch_cross_run_preserves_unaffected_runs_dry_run_and_merged_table(self) -> None:
        from docx import Document

        with tempfile.TemporaryDirectory() as tmp:
            tdir = Path(tmp)
            src = tdir / "mixed_runs.docx"
            doc = Document()
            p = doc.add_paragraph()
            r0 = p.add_run("注意：")
            r0.bold = True
            p.add_run("项目名")
            p.add_run("称占位")
            p.add_run("（尾注）").italic = True

            tbl = doc.add_table(rows=2, cols=3)
            tbl.cell(0, 0).merge(tbl.cell(0, 2)).text = "合并表头"
            tbl.cell(1, 0).text = "A"
            tbl.cell(1, 1).text = "B"
            tbl.cell(1, 2).text = "C"
            doc.save(src)

            # Dry-run must preview without writing any output file
            dry_target = tdir / "should_not_exist.docx"
            res_dry = subprocess.run(
                [
                    str(NWP_BIN),
                    "patch",
                    str(src),
                    "--dry-run",
                    "--op",
                    json.dumps({"op": "replace_text", "find": "项目名称占位", "replace": "原生出版引擎"}),
                    "--out",
                    str(dry_target),
                ],
                check=True,
                capture_output=True,
                text=True,
                encoding="utf-8",
            )
            self.assertIn("Replaced 1 occurrence(s)", res_dry.stdout)
            self.assertFalse(dry_target.exists())

            # Real patch: replace across split runs + resize merged-cell table widths
            out_docx = tdir / "patched_mixed.docx"
            patch_docx(
                src,
                [
                    {"op": "replace_text", "find": "项目名称占位", "replace": "原生出版引擎"},
                    {"op": "style_table", "target": {"table": 0}, "widths": [20, 50, 30]},
                ],
                out_docx,
            )
            self.assertTrue(verify_docx(out_docx)["ok"])

            patched = Document(out_docx)
            runs = patched.paragraphs[0].runs
            self.assertEqual(patched.paragraphs[0].text, "注意：原生出版引擎（尾注）")
            self.assertTrue(runs[0].bold)
            self.assertEqual(runs[0].text, "注意：")
            self.assertFalse(bool(runs[1].bold))
            self.assertTrue(runs[3].italic)
            self.assertEqual(runs[3].text, "（尾注）")

            info = inspect_docx(out_docx)
            self.assertAlmostEqual(info["tables"][0]["col_widths_pct"][1], 50.0, delta=1.5)

    def test_patch_boundaries_hyperlink_and_grid_before(self) -> None:
        from docx import Document
        from ooxml_utils import make_el, serialize_xml

        with tempfile.TemporaryDirectory() as tmp:
            tdir = Path(tmp)
            raw = tdir / "raw.docx"
            doc = Document()
            doc.add_paragraph("")
            tbl = doc.add_table(rows=2, cols=3)
            for i in range(3):
                tbl.cell(0, i).text = f"H{i}"
            doc.save(raw)

            crafted = tdir / "crafted.docx"
            with zipfile.ZipFile(raw, "r") as zin, zipfile.ZipFile(crafted, "w") as zout:
                for item in zin.infolist():
                    data = zin.read(item.filename)
                    if item.filename == "word/document.xml":
                        root, ns = parse_xml(data)
                        body = root.find("w:body", NS)
                        p0 = body.find("w:p", NS)
                        # Build: [run "a"] [hyperlink "link"] [run "b"]
                        r1 = make_el("w:r")
                        r1.append(make_el("w:t", {}, "a"))
                        hl = make_el("w:hyperlink")
                        r_hl = make_el("w:r")
                        r_hl.append(make_el("w:t", {}, "link"))
                        hl.append(r_hl)
                        r2 = make_el("w:r")
                        r2.append(make_el("w:t", {}, "b"))
                        for node in (r1, hl, r2):
                            p0.append(node)

                        # Second table row: gridBefore=1 + 2 cells occupying cols 2 and 3
                        tbl_el = body.find("w:tbl", NS)
                        tr1 = tbl_el.findall("w:tr", NS)[1]
                        tr1.remove(tr1.findall("w:tc", NS)[0])
                        trpr = make_el("w:trPr")
                        trpr.append(make_el("w:gridBefore", {"w:val": "1"}))
                        tr1.insert(0, trpr)
                        data = serialize_xml(root, ns)
                    zout.writestr(item, data)

            out_docx = tdir / "patched.docx"
            logs = patch_docx(
                crafted,
                [
                    {"op": "replace_text", "find": "ab", "replace": "X"},
                    {"op": "replace_text", "find": "link", "replace": "docs"},
                    {"op": "replace_text", "target": {"para": 0}, "find": "^", "replace": "*", "regex": True},
                    {"op": "replace_text", "target": {"para": 0}, "find": "$", "replace": "!", "regex": True},
                    {"op": "style_table", "target": {"table": 0}, "widths": ["1cm", "2cm", "3cm"]},
                ],
                out_docx,
            )
            self.assertIn("Replaced 0 occurrence(s) of 'ab'", logs[0])
            self.assertIn("Replaced 1 occurrence(s) of 'link'", logs[1])
            self.assertIn("Replaced 1 occurrence(s) of '^'", logs[2])
            self.assertIn("Replaced 1 occurrence(s) of '$'", logs[3])
            with zipfile.ZipFile(out_docx, "r") as zf:
                root2, _ = parse_xml(zf.read("word/document.xml"))
                body2 = root2.find("w:body", NS)
                self.assertEqual("".join(body2.find("w:p", NS).itertext()), "*adocsb!")
                tr1 = body2.find("w:tbl", NS).findall("w:tr", NS)[1]
                tc_ws = [int(tc.find("./w:tcPr/w:tcW", NS).get(qn("w:w"))) for tc in tr1.findall("w:tc", NS)]
                # Columns 2 (2cm ≈ 1134 dxa) and 3 (3cm ≈ 1701 dxa), NOT shifted left to 1cm/2cm
                self.assertAlmostEqual(tc_ws[0], 1134, delta=5)
                self.assertAlmostEqual(tc_ws[1], 1701, delta=5)

            # Rejected cross-boundary match must NOT consume overlapping valid match inside hyperlink ("a" + hl("aa"))
            overlap_src = tdir / "overlap.docx"
            with zipfile.ZipFile(raw, "r") as zin, zipfile.ZipFile(overlap_src, "w") as zout:
                for item in zin.infolist():
                    data = zin.read(item.filename)
                    if item.filename == "word/document.xml":
                        root, ns = parse_xml(data)
                        p0 = root.find(".//w:body/w:p", NS)
                        ra = make_el("w:r")
                        ra.append(make_el("w:t", {}, "a"))
                        hl = make_el("w:hyperlink")
                        rhl = make_el("w:r")
                        rhl.append(make_el("w:t", {}, "aa"))
                        hl.append(rhl)
                        p0.append(ra)
                        p0.append(hl)
                        data = serialize_xml(root, ns)
                    zout.writestr(item, data)
            overlap_out = tdir / "overlap_out.docx"
            ov_logs = patch_docx(overlap_src, [{"op": "replace_text", "find": "aa", "replace": "ZZ"}], overlap_out)
            self.assertIn("Replaced 1 occurrence(s) of 'aa'", ov_logs[0])
            with zipfile.ZipFile(overlap_out, "r") as zf:
                r_ov, _ = parse_xml(zf.read("word/document.xml"))
                self.assertEqual("".join(r_ov.find(".//w:body/w:p", NS).itertext()), "aZZ")

            # Same-start alternatives (`ab|a` across hyperlink and `^|a` on plain run) match Python re.subn semantics
            alt_out = tdir / "alt_out.docx"
            alt_logs = patch_docx(
                overlap_src,
                [{"op": "replace_text", "target": {"para": 0}, "find": "aa|a", "replace": "X", "regex": True}],
                alt_out,
            )
            self.assertIn("Replaced 2 occurrence(s)", alt_logs[0])
            with zipfile.ZipFile(alt_out, "r") as zf:
                r_alt, _ = parse_xml(zf.read("word/document.xml"))
                self.assertEqual("".join(r_alt.find(".//w:body/w:p", NS).itertext()), "XX")

            plain_a = tdir / "plain_a.docx"
            da = Document()
            da.add_paragraph("a")
            da.save(plain_a)
            plain_a_out = tdir / "plain_a_out.docx"
            pa_logs = patch_docx(
                plain_a,
                [{"op": "replace_text", "target": {"para": 0}, "find": "^|a", "replace": "X", "regex": True}],
                plain_a_out,
            )
            self.assertIn("Replaced 2 occurrence(s)", pa_logs[0])
            self.assertEqual(Document(plain_a_out).paragraphs[0].text, "XX")

    def test_inspect_audit_detects_ooxml_pitfalls(self) -> None:
        from docx import Document
        from ooxml_utils import make_el, serialize_xml

        with tempfile.TemporaryDirectory() as tmp:
            tdir = Path(tmp)
            raw = tdir / "raw.docx"
            doc = Document()
            doc.add_heading("标题一", level=1)
            doc.add_paragraph("正文段落。")
            doc.add_paragraph("缺失样式段落")
            doc.save(raw)

            audited = tdir / "pitfalls.docx"
            with zipfile.ZipFile(raw, "r") as zin, zipfile.ZipFile(audited, "w") as zout:
                for item in zin.infolist():
                    data = zin.read(item.filename)
                    if item.filename == "word/document.xml":
                        root, ns = parse_xml(data)
                        body = root.find("w:body", NS)
                        paras = body.findall("w:p", NS)
                        # 1. Heading direct first-line indent
                        p0_ppr = paras[0].find("w:pPr", NS)
                        p0_ppr.append(make_el("w:ind", {"w:firstLineChars": "200"}))
                        # 2. Mixed firstLineChars + physical firstLine
                        p1_ppr = make_el("w:pPr")
                        p1_ppr.append(make_el("w:ind", {"w:firstLineChars": "200", "w:firstLine": "420"}))
                        paras[1].insert(0, p1_ppr)
                        # 3. Fragmented + dirty REF field in paragraph 1
                        for node in (
                            make_el("w:r"),
                            make_el("w:r"),
                            make_el("w:r"),
                            make_el("w:r"),
                            make_el("w:r"),
                            make_el("w:r"),
                        ):
                            paras[1].append(node)
                        r_list = paras[1].findall("w:r", NS)[-6:]
                        r_list[0].append(make_el("w:fldChar", {"w:fldCharType": "begin", "w:dirty": "true"}))
                        r_list[1].append(make_el("w:instrText", {}, " REF _Ref123 \\h "))
                        r_list[2].append(make_el("w:fldChar", {"w:fldCharType": "separate"}))
                        r_list[3].append(make_el("w:t", {}, "图 "))
                        r_list[4].append(make_el("w:t", {}, "1"))
                        r_list[5].append(make_el("w:fldChar", {"w:fldCharType": "end"}))
                        # 4. Unreferenced styleId in paragraph 2
                        p2_ppr = make_el("w:pPr")
                        p2_ppr.append(make_el("w:pStyle", {"w:val": "GhostStyle999"}))
                        paras[2].insert(0, p2_ppr)
                        data = serialize_xml(root, ns)
                    zout.writestr(item, data)

            res = subprocess.run(
                [str(NWP_BIN), "inspect", str(audited), "--audit", "--json"],
                check=True,
                capture_output=True,
                text=True,
                encoding="utf-8",
            )
            info = json.loads(res.stdout)
            self.assertIn("audit", info)
            self.assertFalse(info["audit"]["ok"])
            codes = {f["code"] for f in info["audit"]["findings"]}
            self.assertTrue(
                {
                    "heading_direct_indent",
                    "mixed_first_line_indent",
                    "dirty_field",
                    "fragmented_ref_field",
                    "unreferenced_style_id",
                }.issubset(codes),
                codes,
            )

            # Verify nested TOC error, table/hyperlink REF error, outlineLvl=9 body text, and non-failing multi-run REF
            edge_docx = tdir / "audit_edges.docx"
            doc_edge = Document()
            doc_edge.add_paragraph("正文带九级大纲")
            tbl_e = doc_edge.add_table(rows=1, cols=1)
            tbl_e.cell(0, 0).text = ""
            doc_edge.save(edge_docx)

            edge_clean = tdir / "edge_clean.docx"
            with zipfile.ZipFile(edge_docx, "r") as zin, zipfile.ZipFile(edge_clean, "w") as zout:
                for item in zin.infolist():
                    data = zin.read(item.filename)
                    if item.filename == "word/styles.xml":
                        s_root, s_ns = parse_xml(data)
                        st = make_el("w:style", {"w:type": "paragraph", "w:styleId": "BodyLvl9"})
                        st.append(make_el("w:name", {"w:val": "BodyLvl9"}))
                        sppr = make_el("w:pPr")
                        sppr.append(make_el("w:outlineLvl", {"w:val": "9"}))
                        st.append(sppr)
                        s_root.append(st)
                        data = serialize_xml(s_root, s_ns)
                    elif item.filename == "word/document.xml":
                        root, ns = parse_xml(data)
                        body = root.find("w:body", NS)
                        p0 = body.find("w:p", NS)
                        ppr = make_el("w:pPr")
                        ppr.append(make_el("w:pStyle", {"w:val": "BodyLvl9"}))
                        ppr.append(make_el("w:ind", {"w:firstLineChars": "200"}))
                        p0.insert(0, ppr)
                        # Valid styled 2-run REF should be warning-only (audit.ok remains True)
                        for tag, val in (
                            ("begin", None),
                            ("instr", " REF _Sec1 \\h "),
                            ("separate", None),
                            ("t", "Section "),
                            ("t", "1"),
                            ("end", None),
                        ):
                            r = make_el("w:r")
                            if tag in ("begin", "separate", "end"):
                                r.append(make_el("w:fldChar", {"w:fldCharType": tag}))
                            elif tag == "instr":
                                r.append(make_el("w:instrText", {}, val))
                            else:
                                r.append(make_el("w:t", {}, val))
                            p0.append(r)
                        data = serialize_xml(root, ns)
                    zout.writestr(item, data)

            clean_aud = inspect_docx(edge_clean, audit=True)["audit"]
            self.assertTrue(clean_aud["ok"], clean_aud)
            self.assertEqual(clean_aud["warnings"], 1)
            self.assertNotIn("heading_direct_indent", {f["code"] for f in clean_aud["findings"]})

            # Inject nested TOC->PAGE + unresolved error inside table cell
            edge_broken = tdir / "edge_broken.docx"
            with zipfile.ZipFile(edge_clean, "r") as zin, zipfile.ZipFile(edge_broken, "w") as zout:
                for item in zin.infolist():
                    data = zin.read(item.filename)
                    if item.filename == "word/document.xml":
                        root, ns = parse_xml(data)
                        tc_p = root.find(".//w:tbl//w:tc/w:p", NS)
                        seq = [
                            ("begin", None),
                            ("instr", ' TOC \\o "1-3" '),
                            ("separate", None),
                            ("begin", None),
                            ("instr", " PAGE "),
                            ("separate", None),
                            ("t", "1"),
                            ("end", None),
                            ("t", "Error! Reference source not found."),
                            ("end", None),
                        ]
                        for tag, val in seq:
                            r = make_el("w:r")
                            if tag in ("begin", "separate", "end"):
                                r.append(make_el("w:fldChar", {"w:fldCharType": tag}))
                            elif tag == "instr":
                                r.append(make_el("w:instrText", {}, val))
                            else:
                                r.append(make_el("w:t", {}, val))
                            tc_p.append(r)
                        data = serialize_xml(root, ns)
                    zout.writestr(item, data)

            broken_aud = inspect_docx(edge_broken, audit=True)["audit"]
            self.assertFalse(broken_aud["ok"], broken_aud)
            self.assertIn("broken_ref_field", {f["code"] for f in broken_aud["findings"]})

            # Verify direct paragraph outlineLvl=9 demotes Heading1, plus fldSimple & PAGEREF Bookmark-not-defined
            edge_more = tdir / "edge_more.docx"
            with zipfile.ZipFile(edge_clean, "r") as zin, zipfile.ZipFile(edge_more, "w") as zout:
                for item in zin.infolist():
                    data = zin.read(item.filename)
                    if item.filename == "word/document.xml":
                        root, ns = parse_xml(data)
                        body = root.find("w:body", NS)
                        # Demoted Heading1 with direct outlineLvl=9 and indent must NOT trigger heading_direct_indent
                        p_demoted = make_el("w:p")
                        dppr = make_el("w:pPr")
                        dppr.append(make_el("w:pStyle", {"w:val": "Heading1"}))
                        dppr.append(make_el("w:ind", {"w:firstLine": "420"}))
                        dppr.append(make_el("w:outlineLvl", {"w:val": "9"}))
                        p_demoted.append(dppr)
                        r_d = make_el("w:r")
                        r_d.append(make_el("w:t", {}, "降级正文"))
                        p_demoted.append(r_d)
                        body.insert(0, p_demoted)

                        # Broken w:fldSimple REF + PAGEREF Bookmark not defined
                        p_err = make_el("w:p")
                        fs = make_el("w:fldSimple", {"w:instr": " REF ghost "})
                        r_fs = make_el("w:r")
                        r_fs.append(make_el("w:t", {}, "Error! Reference source not found."))
                        fs.append(r_fs)
                        p_err.append(fs)
                        for tag, val in (
                            ("begin", None),
                            ("instr", " PAGEREF ghost "),
                            ("separate", None),
                            ("t", "Error! Bookmark not defined."),
                            ("end", None),
                        ):
                            r = make_el("w:r")
                            if tag in ("begin", "separate", "end"):
                                r.append(make_el("w:fldChar", {"w:fldCharType": tag}))
                            elif tag == "instr":
                                r.append(make_el("w:instrText", {}, val))
                            else:
                                r.append(make_el("w:t", {}, val))
                            p_err.append(r)
                        body.insert(1, p_err)
                        data = serialize_xml(root, ns)
                    zout.writestr(item, data)

            more_aud = inspect_docx(edge_more, audit=True)["audit"]
            self.assertFalse(more_aud["ok"])
            more_codes = [f["code"] for f in more_aud["findings"]]
            self.assertNotIn("heading_direct_indent", more_codes)
            self.assertEqual(more_codes.count("broken_ref_field"), 2)

            # Broken simple REF inside word/footnotes.xml must also be detected
            fn_err_docx = tdir / "fn_err.docx"
            fn_xml = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                '<w:footnote w:id="1"><w:p>'
                '<w:fldSimple w:instr=" REF ghost_fn "><w:r><w:t>Error! Reference source not found.</w:t></w:r></w:fldSimple>'
                "</w:p></w:footnote></w:footnotes>"
            ).encode("utf-8")
            with zipfile.ZipFile(edge_clean, "r") as zin, zipfile.ZipFile(fn_err_docx, "w") as zout:
                for item in zin.infolist():
                    zout.writestr(item, zin.read(item.filename))
                zout.writestr("word/footnotes.xml", fn_xml)
            fn_aud = inspect_docx(fn_err_docx, audit=True)["audit"]
            self.assertFalse(fn_aud["ok"])
            self.assertTrue(
                any(f["code"] == "broken_ref_field" and "footnotes.xml" in f["location"] for f in fn_aud["findings"])
            )


if __name__ == "__main__":
    unittest.main()
