#!/usr/bin/env python3
"""docxtpl template renderer + Cover/TOC shell assembler for long academic reports and theses.

Two capabilities:
  1. `fill_template`: Render any fixed-structure Word .docx template with Jinja2 variables/loops (`docxtpl`).
  2. `prepend_cover_toc_shell`: Prepend a clean Cover Page (Section 1, no header/footer) and optional
     auto-updating Table of Contents Page (Section 2, Roman page numbers i, ii) ahead of a
     compiled body .docx (Section 3, Arabic page numbers restarting at 1 + dynamic STYLEREF header).
"""

from __future__ import annotations

import json
import zipfile
from pathlib import Path
from typing import Dict, Optional
import xml.etree.ElementTree as ET

from ooxml_utils import (
    CT_NS,
    NS,
    PPR_ORDER,
    REL_NS,
    SECTPR_ORDER,
    W_NS,
    get_or_create,
    make_el,
    parse_xml,
    qn,
    remove_children,
    serialize_xml,
    set_border_side,
    set_rpr,
    sort_children,
)


def fill_template(template_docx: Path, context_json: Path, out_docx: Path) -> Path:
    """Render a Jinja2-templated .docx using docxtpl (fixed forms, covers, applications)."""
    from docxtpl import DocxTemplate  # Installed in .venv

    ctx = json.loads(context_json.read_text(encoding="utf-8"))
    doc = DocxTemplate(str(template_docx))
    doc.render(ctx)
    out_docx.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_docx))
    return out_docx


def _make_text_para(
    text: str,
    latin_font: str,
    cjk_font: str,
    sz: int,
    color: str,
    bold: bool = False,
    italic: bool = False,
    jc: str = "center",
    before: int = 0,
    after: int = 80,
    line: int = 260,
    char_spacing: Optional[int] = None,
) -> ET.Element:
    p = make_el("w:p")
    ppr = make_el("w:pPr")
    ppr.append(make_el("w:spacing", {"w:before": str(before), "w:after": str(after), "w:line": str(line), "w:lineRule": "auto"}))
    ppr.append(make_el("w:ind", {"w:firstLineChars": "0", "w:firstLine": "0"}))
    ppr.append(make_el("w:jc", {"w:val": jc}))
    sort_children(ppr, PPR_ORDER)
    p.append(ppr)

    r = make_el("w:r")
    rpr = make_el("w:rPr")
    set_rpr(
        rpr,
        latin_font=latin_font,
        cjk_font=cjk_font,
        sz=sz,
        color=color,
        bold=bold,
        italic=italic,
        char_spacing=char_spacing,
    )
    r.append(rpr)
    r.append(make_el("w:t", {"xml:space": "preserve"}, text))
    p.append(r)
    return p


def _make_section_break_para(sect_pr: ET.Element) -> ET.Element:
    p = make_el("w:p")
    ppr = make_el("w:pPr")
    ppr.append(make_el("w:spacing", {"w:before": "0", "w:after": "0", "w:line": "20", "w:lineRule": "exact"}))
    ppr.append(sect_pr)
    sort_children(ppr, PPR_ORDER)
    p.append(ppr)
    return p


def prepend_cover_and_toc(
    body_docx: Path,
    theme: dict,
    cover_meta: Dict[str, str],
    out_docx: Path,
    include_toc: bool = True,
) -> Path:
    """Prepend a minimalist Top-Journal Cover Page (Sec 1) + Auto-TOC Page (Sec 2) before body (Sec 3)."""
    f = theme["fonts"]
    c = theme["colors"]
    pg = theme["page"]
    content_w = pg["width_dxa"] - pg["margin_left_dxa"] - pg["margin_right_dxa"]

    with zipfile.ZipFile(body_docx, "r") as zin:
        doc_root, doc_ns = parse_xml(zin.read("word/document.xml"))
        body = doc_root.find("w:body", NS)
        if body is None:
            raise ValueError("Invalid docx: missing w:body")

        body_sect = body.find("w:sectPr", NS)
        # Ensure body section restarts Arabic page numbering at 1
        if body_sect is not None:
            remove_children(body_sect, ["w:pgNumType", "w:titlePg"])
            body_sect.append(make_el("w:pgNumType", {"w:fmt": "decimal", "w:start": "1"}))
            sort_children(body_sect, SECTPR_ORDER)

        cover_nodes = []
        # Top institution / document category line
        if cover_meta.get("institution"):
            cover_nodes.append(
                _make_text_para(
                    cover_meta["institution"],
                    f["latin_heading"],
                    f["cjk_heading"],
                    sz=24,
                    color=c["subtle_text"],
                    bold=False,
                    jc="center",
                    before=900,
                    after=120,
                    char_spacing=40,
                )
            )
        if cover_meta.get("doc_type"):
            cover_nodes.append(
                _make_text_para(
                    cover_meta["doc_type"],
                    f["latin_heading"],
                    f["cjk_heading"],
                    sz=32,
                    color=c["heading"],
                    bold=True,
                    jc="center",
                    before=200,
                    after=700,
                    char_spacing=60,
                )
            )
        # Main Chinese Title
        cover_nodes.append(
            _make_text_para(
                cover_meta.get("title", ""),
                f["latin_heading"],
                f["cjk_heading"],
                sz=44,
                color=c["heading"],
                bold=True,
                jc="center",
                before=400,
                after=180,
                line=320,
            )
        )
        # English Subtitle
        if cover_meta.get("subtitle"):
            cover_nodes.append(
                _make_text_para(
                    cover_meta["subtitle"],
                    f["latin_body"],
                    f["cjk_body"],
                    sz=22,
                    color=c["muted"],
                    italic=True,
                    jc="center",
                    before=0,
                    after=1800,
                    line=300,
                )
            )
        # Clean centered metadata lines at lower third of cover
        for k, v in cover_meta.get("fields", []):
            cover_nodes.append(
                _make_text_para(
                    f"{k}：{v}",
                    f["latin_body"],
                    f["cjk_body"],
                    sz=22,
                    color=c["ink"],
                    jc="center",
                    before=0,
                    after=120,
                    line=320,
                )
            )
        if cover_meta.get("date"):
            cover_nodes.append(
                _make_text_para(
                    cover_meta["date"],
                    f["latin_body"],
                    f["cjk_body"],
                    sz=22,
                    color=c["subtle_text"],
                    jc="center",
                    before=1100,
                    after=0,
                )
            )

        # Cover section break (no header/footer)
        cover_sect = make_el("w:sectPr")
        cover_sect.append(make_el("w:type", {"w:val": "nextPage"}))
        cover_sect.append(make_el("w:pgSz", {"w:w": str(pg["width_dxa"]), "w:h": str(pg["height_dxa"])}))
        cover_sect.append(
            make_el(
                "w:pgMar",
                {
                    "w:top": str(pg["margin_top_dxa"]),
                    "w:bottom": str(pg["margin_bottom_dxa"]),
                    "w:left": str(pg["margin_left_dxa"]),
                    "w:right": str(pg["margin_right_dxa"]),
                    "w:header": str(pg["header_dxa"]),
                    "w:footer": str(pg["footer_dxa"]),
                    "w:gutter": "0",
                },
            )
        )
        sort_children(cover_sect, SECTPR_ORDER)
        cover_nodes.append(_make_section_break_para(cover_sect))

        if include_toc:
            cover_nodes.append(
                _make_text_para(
                    "目  录",
                    f["latin_heading"],
                    f["cjk_heading"],
                    sz=32,
                    color=c["heading"],
                    bold=True,
                    jc="center",
                    before=80,
                    after=260,
                    char_spacing=40,
                )
            )
            # Native Word auto-updating TOC field (levels 1-3, clickable hyperlinks)
            toc_p = make_el("w:p")
            tppr = make_el("w:pPr")
            tppr.append(make_el("w:spacing", {"w:before": "0", "w:after": "120", "w:line": "320", "w:lineRule": "auto"}))
            toc_p.append(tppr)
            for elem in (
                make_el("w:r"),
            ):
                pass
            r1 = make_el("w:r")
            r1.append(make_el("w:fldChar", {"w:fldCharType": "begin"}))
            r2 = make_el("w:r")
            r2.append(make_el("w:instrText", {"xml:space": "preserve"}, ' TOC \\o "1-3" \\h \\z \\u '))
            r3 = make_el("w:r")
            r3.append(make_el("w:fldChar", {"w:fldCharType": "separate"}))
            r4 = make_el("w:r")
            r4.append(make_el("w:t", {"xml:space": "preserve"}, "（打开 Word 后自动刷新目录）"))
            r5 = make_el("w:r")
            r5.append(make_el("w:fldChar", {"w:fldCharType": "end"}))
            for rn in (r1, r2, r3, r4, r5):
                toc_p.append(rn)
            cover_nodes.append(toc_p)

            toc_sect = make_el("w:sectPr")
            toc_sect.append(make_el("w:type", {"w:val": "nextPage"}))
            toc_sect.append(make_el("w:pgSz", {"w:w": str(pg["width_dxa"]), "w:h": str(pg["height_dxa"])}))
            toc_sect.append(
                make_el(
                    "w:pgMar",
                    {
                        "w:top": str(pg["margin_top_dxa"]),
                        "w:bottom": str(pg["margin_bottom_dxa"]),
                        "w:left": str(pg["margin_left_dxa"]),
                        "w:right": str(pg["margin_right_dxa"]),
                        "w:header": str(pg["header_dxa"]),
                        "w:footer": str(pg["footer_dxa"]),
                        "w:gutter": "0",
                    },
                )
            )
            toc_sect.append(make_el("w:pgNumType", {"w:fmt": "lowerRoman", "w:start": "1"}))
            sort_children(toc_sect, SECTPR_ORDER)
            cover_nodes.append(_make_section_break_para(toc_sect))

        for offset, node in enumerate(cover_nodes):
            body.insert(offset, node)

        new_doc_bytes = serialize_xml(doc_root, doc_ns)

        out_docx.parent.mkdir(parents=True, exist_ok=True)
        with zipfile.ZipFile(out_docx, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename == "word/document.xml":
                    zout.writestr(item, new_doc_bytes)
                else:
                    zout.writestr(item, zin.read(item.filename))

    return out_docx


if __name__ == "__main__":
    import argparse

    ap = argparse.ArgumentParser(description="docxtpl fixed-template filler & Cover/TOC shell assembler.")
    sub = ap.add_subparsers(dest="cmd", required=True)

    p_fill = sub.add_parser("fill", help="Render a docxtpl Jinja2 .docx template from JSON data.")
    p_fill.add_argument("template", type=Path)
    p_fill.add_argument("data_json", type=Path)
    p_fill.add_argument("--out", type=Path, required=True)

    p_shell = sub.add_parser("add-cover", help="Prepend a Cover Page + Auto-TOC section before a compiled .docx.")
    p_shell.add_argument("body_docx", type=Path)
    p_shell.add_argument("theme_json", type=Path)
    p_shell.add_argument("cover_json", type=Path)
    p_shell.add_argument("--out", type=Path, required=True)
    p_shell.add_argument("--no-toc", action="store_true")

    args = ap.parse_args()
    if args.cmd == "fill":
        fill_template(args.template, args.data_json, args.out)
        print(f"[OK] Rendered template: {args.out}")
    elif args.cmd == "add-cover":
        theme = json.loads(args.theme_json.read_text(encoding="utf-8"))
        cover_meta = json.loads(args.cover_json.read_text(encoding="utf-8"))
        prepend_cover_and_toc(args.body_docx, theme, cover_meta, args.out, include_toc=not args.no_toc)
        print(f"[OK] Assembled Cover/TOC shell: {args.out}")
