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
NWP_BIN = SCRIPTS_DIR / ("nwp.cmd" if sys.platform == "win32" else "nwp")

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
    # Row 3: [merged 4 cols narrative box with bold prompt label]
    m3 = tbl.cell(3, 0).merge(tbl.cell(3, 3))
    m3.paragraphs[0].clear()
    m3.paragraphs[0].add_run("指导教师意见：").bold = True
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
                encoding="utf-8",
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
                encoding="utf-8",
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
                encoding="utf-8",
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
                encoding="utf-8",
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
                encoding="utf-8",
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
            # Label stays bold while appended narrative paragraphs explicitly disable bold (<w:b w:val="0"/>)
            self.assertTrue(tbl.cell(3, 0).paragraphs[0].runs[0].bold)
            self.assertIs(tbl.cell(3, 0).paragraphs[1].runs[0].bold, False)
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
                encoding="utf-8",
            )

            ov_out = tdir / "suggested_override.json"
            res = subprocess.run(
                [str(NWP_BIN), "analyze", str(ref_pdf), "--emit-override", str(ov_out), "--json"],
                check=True,
                capture_output=True,
                text=True,
                encoding="utf-8",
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
                encoding="utf-8",
            )
            self.assertTrue(verify_docx(rebuilt)["ok"])

    def test_frontmatter_header_logo_and_template_overrides(self) -> None:
        from io import BytesIO
        import xml.etree.ElementTree as ET
        from PIL import Image
        from ooxml_utils import R_NS, REL_NS

        with tempfile.TemporaryDirectory() as tmp:
            tdir = Path(tmp)
            base_dotx = tdir / "base.dotx"
            _build_synthetic_thesis_dotx(base_dotx)

            # Attach a front-matter-only header1.xml with a nested media logo image
            logo_buf = BytesIO()
            Image.new("RGB", (60, 20), color=(27, 54, 93)).save(logo_buf, format="PNG")
            logo_bytes = logo_buf.getvalue()

            hdr_xml = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                '<w:p><w:r><w:t>封面校徽页眉</w:t></w:r></w:p>'
                "</w:hdr>"
            ).encode("utf-8")
            hdr_rels = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rIdLogo1" '
                'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" '
                'Target="media/fm_logo.png"/>'
                '<Relationship Id="rIdDocBm" '
                'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" '
                'Target="document.xml#Cover"/>'
                '<Relationship Id="rIdSelfBm" '
                'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" '
                'Target="header_cov.xml#HdrTop"/>'
                "</Relationships>"
            ).encode("utf-8")

            logo_dotx = tdir / "with_logo.dotx"
            with zipfile.ZipFile(base_dotx, "r") as zin, zipfile.ZipFile(logo_dotx, "w", zipfile.ZIP_DEFLATED) as zout:
                for item in zin.infolist():
                    data = zin.read(item.filename)
                    if item.filename == "word/document.xml":
                        d_root, d_ns = parse_xml(data)
                        cov_sect = d_root.find(".//w:p/w:pPr/w:sectPr", NS)
                        self.assertIsNotNone(cov_sect)
                        cov_sect.insert(0, make_el("w:headerReference", {"w:type": "default", "r:id": "rIdCovHdr"}))
                        sort_children(cov_sect, SECTPR_ORDER)
                        data = serialize_xml(d_root, d_ns)
                    elif item.filename == "word/_rels/document.xml.rels":
                        r_root, r_ns = parse_xml(data)
                        rel = ET.Element(f"{{{REL_NS}}}Relationship")
                        rel.set("Id", "rIdCovHdr")
                        rel.set("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header")
                        rel.set("Target", "header_cov.xml")
                        r_root.append(rel)
                        data = serialize_xml(r_root, r_ns)
                    elif item.filename == "[Content_Types].xml":
                        ct_root, ct_ns = parse_xml(data)
                        ov = ET.Element(f"{{{CT_NS}}}Override")
                        ov.set("PartName", "/word/header_cov.xml")
                        ov.set("ContentType", "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml")
                        ct_root.append(ov)
                        df = ET.Element(f"{{{CT_NS}}}Default")
                        df.set("Extension", "png")
                        df.set("ContentType", "image/png")
                        ct_root.append(df)
                        data = serialize_xml(ct_root, ct_ns)
                    zout.writestr(item, data)
                zout.writestr("word/header_cov.xml", hdr_xml)
                zout.writestr("word/_rels/header_cov.xml.rels", hdr_rels)
                zout.writestr("word/media/fm_logo.png", logo_bytes)

            md = tdir / "body.md"
            md.write_text("# 绪论\n\n正文内容用于验证嵌套校徽与模板局部覆写。\n", encoding="utf-8")
            out_docx = tdir / "out_logo.docx"
            subprocess.run(
                [
                    str(NWP_BIN),
                    "build",
                    str(md),
                    "--compiler",
                    "pandoc",
                    "--from-template",
                    str(logo_dotx),
                    "--keep-frontmatter",
                    "--set",
                    "body.first_line_indent=0.74cm",
                    "--set",
                    "headings.color=#1E3A5F",
                    "--out",
                    str(out_docx),
                ],
                check=True,
                capture_output=True,
                text=True,
                encoding="utf-8",
            )

            rep = verify_docx(out_docx)
            self.assertTrue(rep["ok"], rep)
            with zipfile.ZipFile(out_docx, "r") as zf:
                names = set(zf.namelist())
                self.assertIn("word/media/fm_logo.png", names)
                styles_xml = zf.read("word/styles.xml").decode("utf-8")
                # Physical first_line_indent emits w:firstLine without conflicting w:firstLineChars="0"
                self.assertIn('w:firstLine="420"', styles_xml)
                self.assertNotIn('w:firstLine="420" w:firstLineChars="0"', styles_xml)
                self.assertIn('w:color w:val="1E3A5F"', styles_xml)

            # Verify identical header XML with colliding logo payload + occupied _fm2 candidate + transitive chart deps
            from template_extractor import splice_frontmatter_from_template

            body_collide = tdir / "body_collide.docx"
            body_logo_buf = BytesIO()
            Image.new("RGB", (60, 20), color=(200, 30, 30)).save(body_logo_buf, format="PNG")
            body_logo_bytes = body_logo_buf.getvalue()
            other_logo_buf = BytesIO()
            Image.new("RGB", (20, 20), color=(10, 180, 10)).save(other_logo_buf, format="PNG")
            other_logo_bytes = other_logo_buf.getvalue()

            with zipfile.ZipFile(out_docx, "r") as zin, zipfile.ZipFile(body_collide, "w", zipfile.ZIP_DEFLATED) as zout:
                for item in zin.infolist():
                    if item.filename == "word/media/fm_logo.png":
                        zout.writestr(item, body_logo_bytes)
                    else:
                        zout.writestr(item, zin.read(item.filename))
                # Pre-occupy potential _fm1.._fm4 collision names with unrelated bytes
                for k in range(1, 5):
                    zout.writestr(f"word/media/fm_logo_fm{k}.png", other_logo_bytes)

            spliced_out = tdir / "spliced_collision_safe.docx"
            splice_frontmatter_from_template(logo_dotx, body_collide, spliced_out)
            self.assertTrue(verify_docx(spliced_out)["ok"])
            with zipfile.ZipFile(spliced_out, "r") as zf:
                # Original body logo preserved AND template's distinct logo copied under a fresh collision-free name
                self.assertEqual(zf.read("word/media/fm_logo.png"), body_logo_bytes)
                fm_logo_copies = [
                    n for n in zf.namelist() if n.startswith("word/media/fm_logo_fm") and zf.read(n) == logo_bytes
                ]
                self.assertEqual(len(fm_logo_copies), 1, zf.namelist())
                # Header bookmark link to document.xml#Cover must NEVER copy discarded template document.xml
                self.assertFalse(any(n.startswith("word/document_fm") for n in zf.namelist()), zf.namelist())
                for m in zf.namelist():
                    if m.endswith(".xml"):
                        self.assertNotIn("示例绪论", zf.read(m).decode("utf-8", errors="ignore"))
                # Renamed front-matter header's self-link must target its own renamed filename, not original header_cov.xml
                renamed_hdr_rels = sorted(
                    n for n in zf.namelist() if n.startswith("word/_rels/header_cov_fm") and n.endswith(".rels")
                )
                self.assertGreaterEqual(len(renamed_hdr_rels), 1, zf.namelist())
                latest_hdr_rels = renamed_hdr_rels[-1]
                renamed_hdr_name = latest_hdr_rels.split("/")[-1].removesuffix(".rels")
                self.assertIn(f'Target="{renamed_hdr_name}#HdrTop"', zf.read(latest_hdr_rels).decode("utf-8"))

            # Template whose body style is Normal (even with a distinct stale 22pt/left-indented BodyText)
            # must apply ONLY the requested indent delta on top of Normal without leaking stale BodyText formatting.
            from docx import Document

            normal_raw = tdir / "normal_raw.docx"
            ndoc = Document()
            ndoc.add_paragraph("这是一段仅使用默认 Normal 样式的较长示例正文段落用于测试缩进覆写。")
            ndoc.save(normal_raw)
            normal_tpl = tdir / "normal_only.docx"
            with zipfile.ZipFile(normal_raw, "r") as zin, zipfile.ZipFile(normal_tpl, "w") as zout:
                for item in zin.infolist():
                    data = zin.read(item.filename)
                    if item.filename == "word/styles.xml":
                        sr, sns = parse_xml(data)
                        bt = sr.find("./w:style[@w:styleId='BodyText']", NS)
                        if bt is not None:
                            sr.remove(bt)
                        stale_bt = make_el("w:style", {"w:type": "paragraph", "w:styleId": "BodyText"})
                        stale_bt.append(make_el("w:name", {"w:val": "Body Text"}))
                        sppr = make_el("w:pPr")
                        sppr.append(make_el("w:ind", {"w:left": "720"}))
                        stale_bt.append(sppr)
                        srpr = make_el("w:rPr")
                        srpr.append(make_el("w:sz", {"w:val": "44"}))
                        stale_bt.append(srpr)
                        sr.append(stale_bt)
                        # Pre-occupy `NwpBodyIndented` in template so allocator must pick a fresh styleId
                        pre_nwp = make_el("w:style", {"w:type": "paragraph", "w:styleId": "NwpBodyIndented"})
                        pre_nwp.append(make_el("w:name", {"w:val": "NwpBodyIndented"}))
                        pre_rpr = make_el("w:rPr")
                        pre_rpr.append(make_el("w:b"))
                        pre_nwp.append(pre_rpr)
                        sr.append(pre_nwp)
                        data = serialize_xml(sr, sns)
                    zout.writestr(item, data)

            normal_out = tdir / "normal_indented.docx"
            subprocess.run(
                [
                    str(NWP_BIN),
                    "build",
                    str(md),
                    "--compiler",
                    "pandoc",
                    "--from-template",
                    str(normal_tpl),
                    "--set",
                    "body.first_line_indent=0.74cm",
                    "--out",
                    str(normal_out),
                ],
                check=True,
                capture_output=True,
                text=True,
                encoding="utf-8",
            )
            self.assertTrue(verify_docx(normal_out)["ok"])
            with zipfile.ZipFile(normal_out, "r") as zf:
                s_root, _ = parse_xml(zf.read("word/styles.xml"))
                d_xml = zf.read("word/document.xml").decode("utf-8")
                # Allocator picked NwpBodyIndented2 without overwriting pre-existing NwpBodyIndented or BodyText!
                nwp_bt = s_root.find("./w:style[@w:styleId='NwpBodyIndented2']", NS)
                self.assertIsNotNone(nwp_bt)
                nwp_xml = ET.tostring(nwp_bt, encoding="unicode")
                self.assertIn('firstLine="420"', nwp_xml)
                self.assertNotIn('left="720"', nwp_xml)
                self.assertNotIn('val="44"', nwp_xml)
                self.assertIn('w:val="NwpBodyIndented2"', d_xml)
                orig_bt = s_root.find("./w:style[@w:styleId='BodyText']", NS)
                if orig_bt is not None:
                    orig_bt_xml = ET.tostring(orig_bt, encoding="unicode")
                    self.assertIn('left="720"', orig_bt_xml)
                    self.assertIn('val="44"', orig_bt_xml)


if __name__ == "__main__":
    unittest.main()
