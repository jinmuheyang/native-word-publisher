#!/usr/bin/env python3
"""Stage 3 tests: nwp analyze (4 types), extract-template, --from-template (.dotx + frontmatter), fill-form, and PDF reference."""

from __future__ import annotations

import json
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
from nwp_paths import find_poppler_tool, find_soffice  # noqa: E402
from ooxml_utils import (  # noqa: E402
    CT_NS,
    NS,
    PPR_ORDER,
    SECTPR_ORDER,
    W_NS,
    get_or_create,
    make_el,
    parse_xml,
    qn,
    serialize_xml,
    sort_children,
)
from template_analyzer import analyze_template  # noqa: E402
from verify_docx import verify_docx  # noqa: E402


def _build_synthetic_thesis_dotx(out_dotx: Path) -> None:
    """Create a realistic Chinese university .dotx template with cover section, custom Chinese styles, and auto-numbered H1."""
    from docx import Document

    base_docx = out_dotx.with_suffix(".tmp.docx")
    doc = Document()
    # Cover section paragraphs
    doc.add_paragraph("模拟高校 · 软件学院")
    doc.add_paragraph("论文题目：论文题目占位")
    doc.add_paragraph("作者姓名：作者占位")
    # Body paragraphs (will be split into Section 2 below)
    doc.add_paragraph("第一章 示例绪论")
    doc.add_paragraph("这是一段用于验证模板样式识别与正文排版的示例正文内容，长度超过二十五个字符以便识别。")
    doc.save(base_docx)

    with zipfile.ZipFile(base_docx, "r") as zin, zipfile.ZipFile(out_dotx, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "[Content_Types].xml":
                ct_root, ct_ns = parse_xml(data)
                for el in ct_root:
                    if el.tag == f"{{{CT_NS}}}Override" and el.get("PartName") == "/word/document.xml":
                        el.set(
                            "ContentType",
                            "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml",
                        )
                data = serialize_xml(ct_root, ct_ns)
            elif item.filename == "word/styles.xml":
                s_root, s_ns = parse_xml(data)
                # Add custom Chinese body style `BodyCustom` named `论文正文`
                st_body = make_el("w:style", {"w:type": "paragraph", "w:customStyle": "1", "w:styleId": "BodyCustom"})
                st_body.append(make_el("w:name", {"w:val": "论文正文"}))
                bppr = make_el("w:pPr")
                bppr.append(make_el("w:spacing", {"w:line": "440", "w:lineRule": "exact"}))
                bppr.append(make_el("w:ind", {"w:firstLineChars": "200"}))
                st_body.append(bppr)
                brpr = make_el("w:rPr")
                brpr.append(make_el("w:rFonts", {"w:ascii": "Times New Roman", "w:hAnsi": "Times New Roman", "w:eastAsia": "FangSong"}))
                brpr.append(make_el("w:sz", {"w:val": "24"}))
                brpr.append(make_el("w:szCs", {"w:val": "24"}))
                st_body.append(brpr)
                s_root.append(st_body)

                # Add custom Chinese heading style `H1Custom` named `一级标题` with outlineLvl=0 + numPr
                st_h1 = make_el("w:style", {"w:type": "paragraph", "w:customStyle": "1", "w:styleId": "H1Custom"})
                st_h1.append(make_el("w:name", {"w:val": "一级标题"}))
                hppr = make_el("w:pPr")
                hppr.append(make_el("w:numPr"))
                hppr.append(make_el("w:jc", {"w:val": "center"}))
                hppr.append(make_el("w:outlineLvl", {"w:val": "0"}))
                st_h1.append(hppr)
                hrpr = make_el("w:rPr")
                hrpr.append(make_el("w:rFonts", {"w:ascii": "Times New Roman", "w:hAnsi": "Times New Roman", "w:eastAsia": "SimHei"}))
                hrpr.append(make_el("w:b"))
                hrpr.append(make_el("w:sz", {"w:val": "32"}))
                hrpr.append(make_el("w:szCs", {"w:val": "32"}))
                st_h1.append(hrpr)
                s_root.append(st_h1)
                data = serialize_xml(s_root, s_ns)

            elif item.filename == "word/document.xml":
                d_root, d_ns = parse_xml(data)
                body = d_root.find("w:body", NS)
                paras = body.findall("w:p", NS)
                # Insert section break after cover paragraph 2 (3rd paragraph)
                sb_p = make_el("w:p")
                sb_ppr = make_el("w:pPr")
                cov_sect = make_el("w:sectPr")
                cov_sect.append(make_el("w:type", {"w:val": "nextPage"}))
                cov_sect.append(make_el("w:pgSz", {"w:w": "11906", "w:h": "16838"}))
                cov_sect.append(
                    make_el(
                        "w:pgMar",
                        {"w:top": "1440", "w:bottom": "1440", "w:left": "1701", "w:right": "1701", "w:header": "851", "w:footer": "992", "w:gutter": "0"},
                    )
                )
                sort_children(cov_sect, SECTPR_ORDER)
                sb_ppr.append(cov_sect)
                sb_p.append(sb_ppr)
                body.insert(3, sb_p)

                # Assign H1Custom & BodyCustom to sample body paragraphs
                h_ppr = get_or_create(paras[3], "w:pPr", insert_first=True)
                h_ppr.append(make_el("w:pStyle", {"w:val": "H1Custom"}))
                sort_children(h_ppr, PPR_ORDER)
                b_ppr = get_or_create(paras[4], "w:pPr", insert_first=True)
                b_ppr.append(make_el("w:pStyle", {"w:val": "BodyCustom"}))
                sort_children(b_ppr, PPR_ORDER)

                # Set body section margins (3.0cm left/right = 1701 dxa)
                body_sect = body.find("w:sectPr", NS)
                if body_sect is None:
                    body_sect = make_el("w:sectPr")
                    body.append(body_sect)
                pg_mar = get_or_create(body_sect, "w:pgMar")
                pg_mar.set(qn("w:top"), "1440")
                pg_mar.set(qn("w:bottom"), "1440")
                pg_mar.set(qn("w:left"), "1701")
                pg_mar.set(qn("w:right"), "1701")
                sort_children(body_sect, SECTPR_ORDER)
                data = serialize_xml(d_root, d_ns)

            zout.writestr(item, data)
    base_docx.unlink(missing_ok=True)


def _build_synthetic_blank_form(out_docx: Path) -> None:
    """Create an institutional blank approval form WITHOUT Jinja2 tags (merged cells + narrative box + checkboxes)."""
    from docx import Document

    doc = Document()
    doc.add_paragraph("硕士学位论文开题审批表")
    tbl = doc.add_table(rows=4, cols=4)
    tbl.style = "Table Grid"
    # Row 0: 姓名 | [blank] | 学号 | [blank]
    tbl.cell(0, 0).text = "姓名"
    tbl.cell(0, 1).text = ""
    tbl.cell(0, 2).text = "学号"
    tbl.cell(0, 3).text = "（待填）"
    # Row 1: 研究方向 | [merged 3 cols blank]
    tbl.cell(1, 0).text = "研究方向"
    m1 = tbl.cell(1, 1).merge(tbl.cell(1, 3))
    m1.text = ""
    # Row 2: 学位类型 | [merged 3 cols checkboxes]
    tbl.cell(2, 0).text = "学位类型"
    m2 = tbl.cell(2, 1).merge(tbl.cell(2, 3))
    m2.text = "☐ 专业学位    ☐ 学术学位"
    # Row 3: [merged 4 cols narrative box]
    m3 = tbl.cell(3, 0).merge(tbl.cell(3, 3))
    m3.text = "指导教师意见："
    m3.add_paragraph("")

    doc.add_paragraph("填表日期：________")
    doc.save(out_docx)


class TestStage3Templates(unittest.TestCase):
    def test_dotx_analyze_extract_and_from_template_build(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tdir = Path(tmp)
            tpl_dotx = tdir / "university_thesis.dotx"
            _build_synthetic_thesis_dotx(tpl_dotx)

            # 1. Analyze classifies as style_and_shell_template and maps Chinese styles
            res_an = subprocess.run(
                [str(NWP_BIN), "analyze", str(tpl_dotx), "--json"],
                check=True,
                capture_output=True,
                text=True,
            )
            info = json.loads(res_an.stdout)
            self.assertEqual(info["kind"], "style_and_shell_template")
            self.assertTrue(info["has_frontmatter"])
            self.assertEqual(info["style_map"].get("body"), "BodyCustom")
            self.assertEqual(info["style_map"].get("h1"), "H1Custom")
            self.assertIn("h1", info["auto_numbered_headings"])

            # 2. Extract reusable template pack
            pack_dir = tdir / "tpl_pack"
            subprocess.run(
                [str(NWP_BIN), "extract-template", str(tpl_dotx), "--out-dir", str(pack_dir)],
                check=True,
                capture_output=True,
                text=True,
            )
            self.assertTrue((pack_dir / "template_profile.json").exists())
            self.assertTrue((pack_dir / "reference_base.docx").exists())

            # 3. Build Markdown using --from-template + --keep-frontmatter + --strip-md-heading-nums + --set
            md = tdir / "thesis.md"
            md.write_text(
                "# 第一章 绪论\n\n"
                "本文研究面向复杂文档的模板驱动排版引擎。\n\n"
                "# 第二章 系统设计\n\n"
                "核心公式为 $E = mc^2$。\n",
                encoding="utf-8",
            )
            fm_map = tdir / "fm.json"
            fm_map.write_text(
                json.dumps({"论文题目占位": "模板驱动原生排版系统研究", "作者占位": "李明"}, ensure_ascii=False),
                encoding="utf-8",
            )
            out_docx = tdir / "thesis_out.docx"
            subprocess.run(
                [
                    str(NWP_BIN),
                    "build",
                    str(md),
                    "--compiler",
                    "pandoc",
                    "--from-template",
                    str(pack_dir),
                    "--keep-frontmatter",
                    "--frontmatter-map",
                    str(fm_map),
                    "--strip-md-heading-nums",
                    "--set",
                    "page.margin_top=2.8cm",
                    "--out",
                    str(out_docx),
                ],
                check=True,
                capture_output=True,
                text=True,
            )

            rep = verify_docx(out_docx)
            self.assertTrue(rep["ok"], rep)
            self.assertEqual(rep["metrics"]["sections"], 2)

            with zipfile.ZipFile(out_docx, "r") as zf:
                ct = zf.read("[Content_Types].xml").decode("utf-8")
                self.assertIn("wordprocessingml.document.main+xml", ct)
                self.assertNotIn("wordprocessingml.template.main+xml", ct)

                doc_xml = zf.read("word/document.xml").decode("utf-8")
                self.assertIn("模板驱动原生排版系统研究", doc_xml)
                self.assertIn("李明", doc_xml)
                self.assertIn('w:val="H1Custom"', doc_xml)
                self.assertIn('w:val="BodyCustom"', doc_xml)
                # Manual heading numbering stripped to prevent duplicate numbering
                self.assertNotIn("第一章 绪论", doc_xml)
                self.assertIn("绪论", doc_xml)
                # Explicit override margin_top=2.8cm (~1587 dxa) honored
                self.assertIn('w:top="1587"', doc_xml)

    def test_blank_form_analyze_and_zero_tag_fill_form(self) -> None:
        from docx import Document

        with tempfile.TemporaryDirectory() as tmp:
            tdir = Path(tmp)
            blank_form = tdir / "approval_form.docx"
            _build_synthetic_blank_form(blank_form)

            res_an = subprocess.run(
                [str(NWP_BIN), "analyze", str(blank_form), "--json"],
                check=True,
                capture_output=True,
                text=True,
            )
            info = json.loads(res_an.stdout)
            self.assertEqual(info["kind"], "fixed_form")
            labels = {s["label"] for s in info["form_slots"]["slots"]}
            self.assertTrue({"姓名", "学号", "研究方向", "指导教师意见", "填表日期"}.issubset(labels), labels)

            fill_json = tdir / "fill.json"
            fill_json.write_text(
                json.dumps(
                    {
                        "by_label": {
                            "姓名": "王芳",
                            "学号": "M202600123",
                            "研究方向": "图神经网络与知识推理",
                            "指导教师意见": ["同意开题。", "建议补充消融实验分析。"],
                            "填表日期": "2026 年 12 月 7 日",
                        },
                        "checkboxes": {"专业学位": True, "学术学位": False},
                    },
                    ensure_ascii=False,
                ),
                encoding="utf-8",
            )
            out_form = tdir / "approval_filled.docx"
            subprocess.run(
                [str(NWP_BIN), "fill-form", str(blank_form), "--data", str(fill_json), "--out", str(out_form)],
                check=True,
                capture_output=True,
                text=True,
            )

            rep = verify_docx(out_form)
            self.assertTrue(rep["ok"], rep)

            filled = Document(out_form)
            tbl = filled.tables[0]
            self.assertEqual(tbl.cell(0, 1).text.strip(), "王芳")
            self.assertEqual(tbl.cell(0, 3).text.strip(), "M202600123")
            self.assertEqual(tbl.cell(1, 1).text.strip(), "图神经网络与知识推理")
            self.assertIn("☑ 专业学位", tbl.cell(2, 1).text)
            self.assertIn("☐ 学术学位", tbl.cell(2, 1).text)
            self.assertIn("指导教师意见：", tbl.cell(3, 0).text)
            self.assertIn("同意开题。", tbl.cell(3, 0).text)
            self.assertIn("建议补充消融实验分析。", tbl.cell(3, 0).text)
            self.assertIn("2026 年 12 月 7 日", "\n".join(p.text for p in filled.paragraphs))

            # Merged cell spans preserved intact
            with zipfile.ZipFile(out_form, "r") as zf:
                doc_xml = zf.read("word/document.xml").decode("utf-8")
                self.assertIn('w:gridSpan w:val="3"', doc_xml)
                self.assertIn('w:gridSpan w:val="4"', doc_xml)

    def test_docxtpl_variable_detection(self) -> None:
        from docx import Document

        with tempfile.TemporaryDirectory() as tmp:
            tpl = Path(tmp) / "jinja.docx"
            doc = Document()
            doc.add_paragraph("项目：{{ project_name }}")
            doc.add_paragraph("{%p if has_grant %}编号：{{ grant_id }}{%p endif %}")
            doc.save(tpl)

            info = analyze_template(tpl)
            self.assertEqual(info["kind"], "docxtpl_template")
            self.assertEqual(set(info["docxtpl"]["variables"]), {"project_name", "grant_id"})

    @unittest.skipUnless(find_poppler_tool("pdfinfo") and find_soffice(), "Requires poppler and LibreOffice")
    def test_pdf_style_reference_analysis(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tdir = Path(tmp)
            md = tdir / "ref.md"
            md.write_text("# 样本报告标题\n\n## 一、引言\n\n这是一段用于生成 PDF 样式参考样本的中文正文。\n", encoding="utf-8")
            ref_docx = tdir / "ref.docx"
            ref_pdf = tdir / "ref.pdf"
            subprocess.run(
                [
                    str(NWP_BIN),
                    "build",
                    str(md),
                    "--compiler",
                    "pandoc",
                    "--out",
                    str(ref_docx),
                    "--pdf",
                    str(ref_pdf),
                    "--pdf-engine",
                    "libreoffice",
                ],
                check=True,
                capture_output=True,
                text=True,
            )

            ov_out = tdir / "suggested_override.json"
            res = subprocess.run(
                [str(NWP_BIN), "analyze", str(ref_pdf), "--emit-override", str(ov_out), "--json"],
                check=True,
                capture_output=True,
                text=True,
            )
            info = json.loads(res.stdout)
            self.assertEqual(info["kind"], "pdf_reference")
            self.assertEqual(info["page"]["preset"], "A4")
            self.assertTrue(ov_out.exists())
            self.assertGreater(len(info["fonts"]), 0)

            # Confirm emitted style override builds cleanly
            rebuilt = tdir / "rebuilt_from_pdf.docx"
            subprocess.run(
                [
                    str(NWP_BIN),
                    "build",
                    str(md),
                    "--compiler",
                    "pandoc",
                    "--style-override",
                    str(ov_out),
                    "--out",
                    str(rebuilt),
                ],
                check=True,
                capture_output=True,
                text=True,
            )
            self.assertTrue(verify_docx(rebuilt)["ok"])


if __name__ == "__main__":
    unittest.main()
