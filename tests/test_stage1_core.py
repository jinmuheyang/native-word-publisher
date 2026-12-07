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

    def test_verify_catches_dangling_header_rels(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tdir = Path(tmp)
            md = tdir / "doc.md"
            md.write_text("# 标题\n\n正文段落。\n", encoding="utf-8")
            out_docx = tdir / "out.docx"
            subprocess.run(
                [
                    str(NWP_BIN),
                    "build",
                    str(md),
                    "--compiler",
                    "pandoc",
                    "--header-left",
                    "Header",
                    "--out",
                    str(out_docx),
                ],
                check=True,
                capture_output=True,
                text=True,
            )
            self.assertTrue(verify_docx(out_docx)["ok"])

            broken_docx = tdir / "broken_hdr.docx"
            dangling_rels = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId99" '
                'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" '
                'Target="media/missing_logo.png"/>'
                "</Relationships>"
            ).encode("utf-8")
            with zipfile.ZipFile(out_docx, "r") as zin, zipfile.ZipFile(broken_docx, "w") as zout:
                for item in zin.infolist():
                    zout.writestr(item, zin.read(item.filename))
                zout.writestr("word/_rels/header1.xml.rels", dangling_rels)

            bad = verify_docx(broken_docx)
            self.assertFalse(bad["ok"])
            failed = {c["name"]: c["detail"] for c in bad["checks"] if not c["ok"]}
            self.assertIn("rels_targets_exist", failed)
            self.assertIn("missing_logo.png", failed["rels_targets_exist"])

            # Valid bookmark fragment refs in header rels must pass, while nested chart rels dangling target fails
            frag_docx = tdir / "frag_hdr.docx"
            frag_rels = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rIdBm1" '
                'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" '
                'Target="document.xml#Sec1"/>'
                '<Relationship Id="rIdBm2" '
                'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" '
                'Target="#LocalBookmark"/>'
                "</Relationships>"
            ).encode("utf-8")
            with zipfile.ZipFile(out_docx, "r") as zin, zipfile.ZipFile(frag_docx, "w") as zout:
                for item in zin.infolist():
                    zout.writestr(item, zin.read(item.filename))
                zout.writestr("word/_rels/header1.xml.rels", frag_rels)
            self.assertTrue(verify_docx(frag_docx)["ok"])

            nested_bad = tdir / "nested_chart_bad.docx"
            chart_rels = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rIdWb1" '
                'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package" '
                'Target="../embeddings/missing_book.xlsx"/>'
                "</Relationships>"
            ).encode("utf-8")
            with zipfile.ZipFile(out_docx, "r") as zin, zipfile.ZipFile(nested_bad, "w") as zout:
                for item in zin.infolist():
                    zout.writestr(item, zin.read(item.filename))
                zout.writestr("word/charts/chart1.xml", b"<c:chartSpace xmlns:c='http://schemas.openxmlformats.org/drawingml/2006/chart'/>")
                zout.writestr("word/charts/_rels/chart1.xml.rels", chart_rels)
            nested_rep = verify_docx(nested_bad)
            self.assertFalse(nested_rep["ok"])
            self.assertIn("missing_book.xlsx", {c["name"]: c["detail"] for c in nested_rep["checks"]}["rels_targets_exist"])

    def test_missing_local_image_fails_fast_while_code_fence_ignored(self) -> None:
        from PIL import Image

        with tempfile.TemporaryDirectory() as tmp:
            tdir = Path(tmp)
            figs = tdir / "figs"
            figs.mkdir()
            Image.new("RGB", (40, 20), color=(30, 58, 95)).save(figs / "my chart.png")

            # Inline code span (single + multiline), 4-backtick nested fence, indented code, blockquoted fence,
            # inline code inside image alt text, parentheses in filename, and angle-bracketed path with spaces
            Image.new("RGB", (40, 20), color=(180, 40, 40)).save(figs / "plot(v2).png")
            (figs / "second.svg").write_text(
                '<svg xmlns="http://www.w3.org/2000/svg" width="40" height="20">'
                '<rect width="40" height="20" fill="#0F766E"/></svg>',
                encoding="utf-8",
            )
            Image.new("RGB", (40, 20), color=(15, 118, 110)).save(figs / "second.png")

            ok_md = tdir / "ok.md"
            ok_md.write_text(
                "# 文档\n\n"
                "行内代码示例：`![示例](does_not_exist.png)` 与多行行内代码：\n"
                "`跨行\n![多行代码内](multiline_missing.png)`。\n\n"
                "    ![四空格缩进代码块](indented_missing.png)\n\n"
                "> ```markdown\n"
                "> ![引用内围栏](quoted_fence_missing.png)\n"
                "> ```\n\n"
                "````markdown\n"
                "```\n"
                "![四反引号围栏内](missing_in_4ticks.png)\n"
                "```\n"
                "````\n\n"
                "![Use `N` in alt](figs/plot(v2).png)\n\n"
                "![含空格路径](<figs/my chart.png>)\n\n"
                "![第二张双轨图](figs/second.svg)\n",
                encoding="utf-8",
            )
            ok_out = tdir / "ok.docx"
            subprocess.run(
                [str(NWP_BIN), "build", str(ok_md), "--compiler", "pandoc", "--out", str(ok_out)],
                check=True,
                capture_output=True,
                text=True,
            )
            ok_rep = verify_docx(ok_out, expect_svg=1)
            self.assertTrue(ok_rep["ok"], ok_rep)
            # Verify SVG attached ONLY to drawing index 2 (third image), NOT shifted onto drawing 0!
            with zipfile.ZipFile(ok_out, "r") as zf:
                root, _ = parse_xml(zf.read("word/document.xml"))
                drawings = root.findall(".//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}drawing")
                self.assertEqual(len(drawings), 3)
                asvg_tag = ".//{http://schemas.microsoft.com/office/drawing/2016/SVG/main}svgBlip"
                self.assertIsNone(drawings[0].find(asvg_tag))
                self.assertIsNone(drawings[1].find(asvg_tag))
                self.assertIsNotNone(drawings[2].find(asvg_tag))

            # Verify footnote SVG + raster-only title with IDENTICAL PNG bytes + literal '%20' file URI + zero path leak
            (figs / "fn_fig.svg").write_text(
                '<svg xmlns="http://www.w3.org/2000/svg" width="30" height="30">'
                '<circle cx="15" cy="15" r="12" fill="#B91C1C"/></svg>',
                encoding="utf-8",
            )
            Image.new("RGB", (30, 30), color=(185, 28, 28)).save(figs / "fn_fig.png")
            # Copy exact same PNG bytes to a raster-only image with literal '%20' in filename
            lit_pct_png = figs / "figure%20A.png"
            lit_pct_png.write_bytes((figs / "fn_fig.png").read_bytes())
            file_uri = lit_pct_png.resolve().as_uri()

            fn_md = tdir / "footnote_and_uri.md"
            fn_md.write_text(
                f"---\ntitle: \"标题含图 ![徽标]({file_uri})\"\n---\n\n"
                "正文带脚注[^fn1]。\n\n"
                "[^fn1]: 脚注附图 ![脚注矢量](figs/fn_fig.svg)\n\n"
                "![正文非矢量](<figs/my chart.png>)\n\n"
                "![正文矢量](figs/second.svg)\n",
                encoding="utf-8",
            )
            fn_out = tdir / "footnote_out.docx"
            subprocess.run(
                [str(NWP_BIN), "build", str(fn_md), "--compiler", "pandoc", "--out", str(fn_out)],
                check=True,
                capture_output=True,
                text=True,
            )
            fn_rep = verify_docx(fn_out, expect_svg=2)
            self.assertTrue(fn_rep["ok"], fn_rep)
            with zipfile.ZipFile(fn_out, "r") as zf:
                # Footnote holds fn_fig SVG; raster-only title image (identical raw bytes!) must NOT receive SVG;
                # zero absolute local filesystem paths may leak inside packaged media!
                fn_root, _ = parse_xml(zf.read("word/footnotes.xml"))
                asvg_tag = ".//{http://schemas.microsoft.com/office/drawing/2016/SVG/main}svgBlip"
                self.assertEqual(len(fn_root.findall(asvg_tag)), 1)
                doc_root, _ = parse_xml(zf.read("word/document.xml"))
                doc_drws = doc_root.findall(".//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}drawing")
                self.assertEqual(len(doc_drws), 3)
                self.assertIsNone(doc_drws[0].find(asvg_tag))
                self.assertIsNone(doc_drws[1].find(asvg_tag))
                self.assertIsNotNone(doc_drws[2].find(asvg_tag))
                for m in zf.namelist():
                    if m.startswith("word/media/"):
                        self.assertNotIn(str(tdir).encode("utf-8"), zf.read(m))

            # Verify header SVG logo + shared SVG reuse (--expect-svg counts blips) + bad SVG content type rejection
            hdr_svg_docx = tdir / "hdr_svg.docx"
            with zipfile.ZipFile(ok_out, "r") as zin, zipfile.ZipFile(hdr_svg_docx, "w") as zout:
                for item in zin.infolist():
                    zout.writestr(item, zin.read(item.filename))
                zout.writestr("word/media/hdr_logo.svg", b'<svg xmlns="http://www.w3.org/2000/svg"/>')
                zout.writestr("word/media/hdr_logo.png", (figs / "second.png").read_bytes())
                zout.writestr(
                    "word/header9.xml",
                    (
                        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                        '<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
                        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
                        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                        'xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main">'
                        '<w:p><w:r><w:drawing><a:blip r:embed="rIdPng">'
                        '<a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}">'
                        '<asvg:svgBlip r:embed="rIdSvg"/></a:ext></a:extLst>'
                        "</a:blip></w:drawing></w:r>"
                        '<w:r><w:drawing><a:blip r:embed="rIdPng">'
                        '<a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}">'
                        '<asvg:svgBlip r:embed="rIdSvg"/></a:ext></a:extLst>'
                        "</a:blip></w:drawing></w:r></w:p></w:hdr>"
                    ).encode("utf-8"),
                )
                zout.writestr(
                    "word/_rels/header9.xml.rels",
                    (
                        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                        '<Relationship Id="rIdPng" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/hdr_logo.png"/>'
                        '<Relationship Id="rIdSvg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/hdr_logo.svg"/>'
                        "</Relationships>"
                    ).encode("utf-8"),
                )
            # 1 body SVG blip + 2 header blips sharing 1 hdr_logo.svg = 3 total blips across 2 media files
            hdr_rep = verify_docx(hdr_svg_docx, expect_svg=3)
            self.assertTrue(hdr_rep["ok"], hdr_rep)

            # Wrong SVG ContentType override ("text/plain") must fail svg_dual_track_consistent
            bad_ct_docx = tdir / "bad_svg_ct.docx"
            with zipfile.ZipFile(hdr_svg_docx, "r") as zin, zipfile.ZipFile(bad_ct_docx, "w") as zout:
                for item in zin.infolist():
                    data = zin.read(item.filename)
                    if item.filename == "[Content_Types].xml":
                        text_ct = data.decode("utf-8").replace(
                            "</Types>",
                            '<Override PartName="/word/media/hdr_logo.svg" ContentType="text/plain"/></Types>',
                        )
                        data = text_ct.encode("utf-8")
                    zout.writestr(item, data)
            bad_ct_rep = verify_docx(bad_ct_docx)
            self.assertFalse(bad_ct_rep["ok"])
            self.assertIn("svg_dual_track_consistent", {c["name"] for c in bad_ct_rep["checks"] if not c["ok"]})

            # External r:embed SVG relationship must be rejected and NOT counted toward --expect-svg
            ext_svg_docx = tdir / "ext_svg.docx"
            with zipfile.ZipFile(hdr_svg_docx, "r") as zin, zipfile.ZipFile(ext_svg_docx, "w") as zout:
                for item in zin.infolist():
                    data = zin.read(item.filename)
                    if item.filename == "word/_rels/header9.xml.rels":
                        data = (
                            data.decode("utf-8")
                            .replace('Target="media/hdr_logo.svg"', 'Target="https://example.com/logo.svg" TargetMode="External"')
                            .encode("utf-8")
                        )
                    zout.writestr(item, data)
            ext_rep = verify_docx(ext_svg_docx, expect_svg=3)
            self.assertFalse(ext_rep["ok"])
            self.assertEqual(ext_rep["metrics"]["svg_blips"], 1)

            # Missing local image in angle brackets with spaces must fail fast
            bad_space_md = tdir / "bad_space.md"
            bad_space_md.write_text("# 文档\n\n![坏图](<figs/missing chart.png>)\n", encoding="utf-8")
            res_space = subprocess.run(
                [str(NWP_BIN), "build", str(bad_space_md), "--compiler", "pandoc", "--out", str(tdir / "bs.docx")],
                capture_output=True,
                text=True,
            )
            self.assertNotEqual(res_space.returncode, 0)
            self.assertIn("missing chart.png", res_space.stderr)

            # Indented fake fence must not swallow a subsequent real missing image
            bad_md = tdir / "bad.md"
            bad_md.write_text("# 文档\n\n    ```\n\n![坏图](figs/missing_chart.png)\n", encoding="utf-8")
            bad_out = tdir / "bad.docx"
            res = subprocess.run(
                [str(NWP_BIN), "build", str(bad_md), "--compiler", "pandoc", "--out", str(bad_out)],
                capture_output=True,
                text=True,
            )
            self.assertNotEqual(res.returncode, 0)
            self.assertIn("missing_chart.png", res.stderr)


if __name__ == "__main__":
    unittest.main()
