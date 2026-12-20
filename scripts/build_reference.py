#!/usr/bin/env python3
"""Build a high-craft native Word reference.docx directly from Pandoc's default template and a theme/style spec."""

from __future__ import annotations

import json
import subprocess
import tempfile
import zipfile
from pathlib import Path
import xml.etree.ElementTree as ET

from nwp_paths import find_pandoc_cmd
from ooxml_utils import (
    CT_NS,
    NS,
    PPR_ORDER,
    REL_NS,
    SECTPR_ORDER,
    SETTINGS_ORDER,
    STYLE_ORDER,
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


def _xml_escape(s: str) -> str:
    return (
        s.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


def _effective_page_dims(pg: dict) -> tuple[int, int, str]:
    w = int(pg["width_dxa"])
    h = int(pg["height_dxa"])
    ori = str(pg.get("orientation", "portrait")).lower()
    if ori == "landscape" and w < h:
        w, h = h, w
    elif ori == "portrait" and w > h:
        w, h = h, w
    return w, h, ori


def _build_header_xml(
    theme: dict,
    content_w: int,
    *,
    left_raw: str | None = None,
    center_raw: str | None = None,
    right_raw: str | None = None,
) -> bytes:
    f = theme["fonts"]
    c = theme["colors"]
    sz = theme["sizes_half_pt"]["header_footer"]
    t = theme["typography"]
    hf = theme.get("header_footer", {})

    left_txt = _xml_escape(t.get("header_left", "") if left_raw is None else left_raw)
    center_txt = _xml_escape(hf.get("header_center", "") if center_raw is None else center_raw)
    right_txt = _xml_escape(t.get("header_right", "") if right_raw is None else right_raw)

    if not left_txt and not center_txt and not right_txt:
        return (
            f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            f'<w:hdr xmlns:w="{W_NS}"><w:p/></w:hdr>\n'
        ).encode("utf-8")

    rule_color = c["header_rule"]
    muted = c["muted"]
    no_rule = bool(hf.get("header_rule_none", False))
    pbdr_xml = (
        ""
        if no_rule
        else f'      <w:pBdr><w:bottom w:val="single" w:sz="4" w:space="4" w:color="{rule_color}"/></w:pBdr>\n'
    )

    if center_txt and not left_txt and not right_txt:
        runs_xml = (
            f'    <w:r><w:rPr><w:rFonts w:ascii="{f["latin_body"]}" w:hAnsi="{f["latin_body"]}" '
            f'w:cs="{f["latin_body"]}" w:eastAsia="{f["cjk_body"]}"/>'
            f'<w:color w:val="{muted}"/><w:sz w:val="{sz}"/><w:szCs w:val="{sz}"/></w:rPr>'
            f'<w:t xml:space="preserve">{center_txt}</w:t></w:r>'
        )
        tabs_xml = ""
        jc_xml = '      <w:jc w:val="center"/>\n'
    elif center_txt:
        mid = content_w // 2
        tabs_xml = (
            f'      <w:tabs><w:tab w:val="center" w:pos="{mid}"/>'
            f'<w:tab w:val="right" w:pos="{content_w}"/></w:tabs>\n'
        )
        jc_xml = ""
        rpr_m = (
            f'<w:rPr><w:rFonts w:ascii="{f["latin_body"]}" w:hAnsi="{f["latin_body"]}" '
            f'w:cs="{f["latin_body"]}" w:eastAsia="{f["cjk_body"]}"/>'
            f'<w:color w:val="{muted}"/><w:sz w:val="{sz}"/><w:szCs w:val="{sz}"/></w:rPr>'
        )
        rpr_r = (
            f'<w:rPr><w:rFonts w:ascii="{f["latin_body"]}" w:hAnsi="{f["latin_body"]}" '
            f'w:cs="{f["latin_body"]}" w:eastAsia="{f["cjk_body"]}"/>'
            f'<w:color w:val="{c["accent_soft"]}"/><w:sz w:val="{sz}"/><w:szCs w:val="{sz}"/></w:rPr>'
        )
        runs_xml = (
            f'    <w:r>{rpr_m}<w:t xml:space="preserve">{left_txt}</w:t></w:r>'
            f'    <w:r><w:tab/></w:r>'
            f'    <w:r>{rpr_m}<w:t xml:space="preserve">{center_txt}</w:t></w:r>'
            f'    <w:r><w:tab/></w:r>'
            f'    <w:r>{rpr_r}<w:t xml:space="preserve">{right_txt}</w:t></w:r>'
        )
    else:
        tabs_xml = f'      <w:tabs><w:tab w:val="right" w:pos="{content_w}"/></w:tabs>\n'
        jc_xml = ""
        runs_xml = (
            f'    <w:r><w:rPr><w:rFonts w:ascii="{f["latin_body"]}" w:hAnsi="{f["latin_body"]}" '
            f'w:cs="{f["latin_body"]}" w:eastAsia="{f["cjk_body"]}"/>'
            f'<w:color w:val="{muted}"/><w:sz w:val="{sz}"/><w:szCs w:val="{sz}"/></w:rPr>'
            f'<w:t xml:space="preserve">{left_txt}</w:t></w:r>\n'
            f'    <w:r><w:tab/></w:r>\n'
            f'    <w:r><w:rPr><w:rFonts w:ascii="{f["latin_body"]}" w:hAnsi="{f["latin_body"]}" '
            f'w:cs="{f["latin_body"]}" w:eastAsia="{f["cjk_body"]}"/>'
            f'<w:color w:val="{c["accent_soft"]}"/><w:sz w:val="{sz}"/><w:szCs w:val="{sz}"/></w:rPr>'
            f'<w:t xml:space="preserve">{right_txt}</w:t></w:r>'
        )

    xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="{W_NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:p>
    <w:pPr>
{pbdr_xml}{tabs_xml}      <w:spacing w:before="0" w:after="60" w:line="240" w:lineRule="auto"/>
{jc_xml}    </w:pPr>
{runs_xml}
  </w:p>
</w:hdr>
"""
    return xml.encode("utf-8")


def _build_footer_xml(theme: dict) -> bytes:
    f = theme["fonts"]
    c = theme["colors"]
    sz = theme["sizes_half_pt"]["header_footer"]
    muted = c["muted"]
    style = theme["typography"].get("footer_style", "page_of_total")
    hf = theme.get("header_footer", {})
    jc_val = hf.get("footer_align", "center")

    if style == "none":
        return (
            f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            f'<w:ftr xmlns:w="{W_NS}"><w:p/></w:ftr>\n'
        ).encode("utf-8")

    rpr_xml = (
        f'<w:rPr>'
        f'<w:rFonts w:ascii="{f["latin_body"]}" w:hAnsi="{f["latin_body"]}" '
        f'w:cs="{f["latin_body"]}" w:eastAsia="{f["cjk_body"]}"/>'
        f'<w:color w:val="{muted}"/>'
        f'<w:sz w:val="{sz}"/><w:szCs w:val="{sz}"/>'
        f'</w:rPr>'
    )

    def field_xml(instr: str) -> str:
        return (
            f'<w:r>{rpr_xml}<w:fldChar w:fldCharType="begin"/></w:r>'
            f'<w:r>{rpr_xml}<w:instrText xml:space="preserve"> {instr} </w:instrText></w:r>'
            f'<w:r>{rpr_xml}<w:fldChar w:fldCharType="separate"/></w:r>'
            f'<w:r>{rpr_xml}<w:t>1</w:t></w:r>'
            f'<w:r>{rpr_xml}<w:fldChar w:fldCharType="end"/></w:r>'
        )

    if style == "dash_number":
        inner = (
            f'<w:r>{rpr_xml}<w:t xml:space="preserve">— </w:t></w:r>'
            f'{field_xml("PAGE")}'
            f'<w:r>{rpr_xml}<w:t xml:space="preserve"> / </w:t></w:r>'
            f'{field_xml("NUMPAGES")}'
            f'<w:r>{rpr_xml}<w:t xml:space="preserve"> —</w:t></w:r>'
        )
    elif style == "gov_dash_page":
        # GB/T 9704 official document page number: "— 1 —" in crisp black/ink
        gov_rpr = (
            f'<w:rPr>'
            f'<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" '
            f'w:cs="Times New Roman" w:eastAsia="SimSun"/>'
            f'<w:color w:val="{c["ink"]}"/>'
            f'<w:sz w:val="{sz}"/><w:szCs w:val="{sz}"/>'
            f'</w:rPr>'
        )
        gov_page = (
            f'<w:r>{gov_rpr}<w:fldChar w:fldCharType="begin"/></w:r>'
            f'<w:r>{gov_rpr}<w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>'
            f'<w:r>{gov_rpr}<w:fldChar w:fldCharType="separate"/></w:r>'
            f'<w:r>{gov_rpr}<w:t>1</w:t></w:r>'
            f'<w:r>{gov_rpr}<w:fldChar w:fldCharType="end"/></w:r>'
        )
        inner = (
            f'<w:r>{gov_rpr}<w:t xml:space="preserve">— </w:t></w:r>'
            f'{gov_page}'
            f'<w:r>{gov_rpr}<w:t xml:space="preserve"> —</w:t></w:r>'
        )
    elif style == "plain_number":
        inner = field_xml("PAGE")
    else:
        inner = (
            f'<w:r>{rpr_xml}<w:t xml:space="preserve">第 </w:t></w:r>'
            f'{field_xml("PAGE")}'
            f'<w:r>{rpr_xml}<w:t xml:space="preserve"> 页  /  共 </w:t></w:r>'
            f'{field_xml("NUMPAGES")}'
            f'<w:r>{rpr_xml}<w:t xml:space="preserve"> 页</w:t></w:r>'
        )

    xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="{W_NS}">
  <w:p>
    <w:pPr>
      <w:spacing w:before="40" w:after="0" w:line="240" w:lineRule="auto"/>
      <w:jc w:val="{jc_val}"/>
    </w:pPr>
    {inner}
  </w:p>
</w:ftr>
"""
    return xml.encode("utf-8")


def _update_theme_xml(xml_bytes: bytes, theme: dict) -> bytes:
    root, declared = parse_xml(xml_bytes)
    c = theme["colors"]
    f = theme["fonts"]
    a_ns = "http://schemas.openxmlformats.org/drawingml/2006/main"

    clr = root.find(f".//{{{a_ns}}}clrScheme")
    if clr is not None:
        mapping = {
            "dk2": c["heading"],
            "accent1": c["accent"],
            "accent2": c["accent_soft"],
            "hlink": c["accent"],
        }
        for tag, hexval in mapping.items():
            node = clr.find(f"{{{a_ns}}}{tag}")
            if node is not None:
                srgb = node.find(f"{{{a_ns}}}srgbClr")
                if srgb is not None:
                    srgb.set("val", hexval)

    for grp, lat_key, cjk_key in (
        ("majorFont", "latin_heading", "cjk_heading"),
        ("minorFont", "latin_body", "cjk_body"),
    ):
        g = root.find(f".//{{{a_ns}}}{grp}")
        if g is not None:
            lat = g.find(f"{{{a_ns}}}latin")
            if lat is not None:
                lat.set("typeface", f[lat_key])
            for font_el in g.findall(f"{{{a_ns}}}font"):
                if font_el.get("script") == "Hans":
                    font_el.set("typeface", f[cjk_key])

    return serialize_xml(root, declared)


def _update_settings_xml(xml_bytes: bytes, theme: dict) -> bytes:
    root, declared = parse_xml(xml_bytes)
    csc = get_or_create(root, "w:characterSpacingControl")
    csc.set(qn("w:val"), "compressPunctuation")

    remove_children(root, ["w:updateFields"])

    if theme.get("page", {}).get("odd_even_headers"):
        get_or_create(root, "w:evenAndOddHeaders")
    else:
        remove_children(root, ["w:evenAndOddHeaders"])

    tfl = get_or_create(root, "w:themeFontLang")
    tfl.set(qn("w:val"), "en-US")
    tfl.set(qn("w:eastAsia"), "zh-CN")

    mpr = root.find(qn("m:mathPr"))
    if mpr is not None:
        mf = mpr.find(qn("m:mathFont"))
        if mf is not None:
            mf.set(qn("m:val"), theme["fonts"]["math"])

    sort_children(root, SETTINGS_ORDER)
    return serialize_xml(root, declared)


def _style_by_id(root: ET.Element, sid: str) -> ET.Element | None:
    for s in root.findall("w:style", NS):
        if s.get(qn("w:styleId")) == sid:
            return s
    return None


def _configure_para_style(
    style_el: ET.Element,
    latin_font: str,
    cjk_font: str,
    sz: int,
    color: str,
    line: int,
    before: int = 0,
    after: int = 80,
    bold: bool | None = False,
    italic: bool | None = False,
    jc: str = "both",
    first_line_chars: int = 0,
    first_line_dxa: int = 0,
    keep_next: bool = False,
    keep_lines: bool = False,
    page_break_before: bool = False,
    line_rule: str = "auto",
    cjk_polish: bool = True,
) -> None:
    ppr = get_or_create(style_el, "w:pPr")
    remove_children(
        ppr,
        ["w:pBdr", "w:shd", "w:ind", "w:spacing", "w:jc", "w:keepNext", "w:keepLines", "w:pageBreakBefore"],
    )
    if keep_next:
        ppr.append(make_el("w:keepNext"))
    if keep_lines:
        ppr.append(make_el("w:keepLines"))
    if page_break_before:
        ppr.append(make_el("w:pageBreakBefore"))
    if cjk_polish:
        get_or_create(ppr, "w:kinsoku")
        get_or_create(ppr, "w:autoSpaceDE")
        get_or_create(ppr, "w:autoSpaceDN")
    ppr.append(
        make_el(
            "w:spacing",
            {"w:before": str(before), "w:after": str(after), "w:line": str(line), "w:lineRule": line_rule},
        )
    )
    if first_line_dxa > 0:
        ppr.append(make_el("w:ind", {"w:firstLine": str(first_line_dxa)}))
    elif first_line_chars > 0:
        ppr.append(make_el("w:ind", {"w:firstLineChars": str(first_line_chars)}))
    else:
        ppr.append(make_el("w:ind", {"w:firstLineChars": "0", "w:firstLine": "0"}))
    ppr.append(make_el("w:jc", {"w:val": jc}))
    sort_children(ppr, PPR_ORDER)

    rpr = get_or_create(style_el, "w:rPr")
    set_rpr(rpr, latin_font=latin_font, cjk_font=cjk_font, sz=sz, color=color, bold=bold, italic=italic)
    sort_children(style_el, STYLE_ORDER)


def _apply_heading_border(style_el: ET.Element, style_kind: str, c: dict) -> None:
    ppr = get_or_create(style_el, "w:pPr")
    if style_kind == "left_bar":
        pbdr = get_or_create(ppr, "w:pBdr")
        set_border_side(pbdr, "left", val="single", sz=24, color=c["accent"], space=8)
        sort_children(ppr, PPR_ORDER)
    elif style_kind in ("bottom_rule", "subtle_rule", "modern_two_tone", "editorial_two_tone"):
        pbdr = get_or_create(ppr, "w:pBdr")
        set_border_side(pbdr, "bottom", val="single", sz=4, color=c["table_rule_light"], space=5)
        sort_children(ppr, PPR_ORDER)


def _update_styles_xml(xml_bytes: bytes, theme: dict) -> bytes:
    root, declared = parse_xml(xml_bytes)
    f = theme["fonts"]
    c = theme["colors"]
    sz = theme["sizes_half_pt"]
    t = theme["typography"]
    h_cfg = theme.get("headings", {})

    body_line_rule = t.get("body_line_rule", "auto")
    body_before = int(t.get("body_before", 0))
    body_align = t.get("body_align", "both")
    body_indent_dxa = int(t.get("first_line_indent_dxa", 0))

    # 1. Sync docDefaults to body font size so OMML math never balloons
    dd = get_or_create(root, "w:docDefaults", insert_first=True)
    rpr_def = get_or_create(dd, "w:rPrDefault")
    rpr_d = get_or_create(rpr_def, "w:rPr")
    set_rpr(rpr_d, latin_font=f["latin_body"], cjk_font=f["cjk_body"], sz=sz["body"], color=c["ink"])
    lang = get_or_create(rpr_d, "w:lang")
    lang.set(qn("w:val"), "en-US")
    lang.set(qn("w:eastAsia"), "zh-CN")

    ppr_def = get_or_create(dd, "w:pPrDefault")
    ppr_d = get_or_create(ppr_def, "w:pPr")
    remove_children(ppr_d, ["w:spacing"])
    ppr_d.append(
        make_el(
            "w:spacing",
            {
                "w:before": str(body_before),
                "w:after": str(t["body_after"]),
                "w:line": str(t["body_line"]),
                "w:lineRule": body_line_rule,
            },
        )
    )

    # 2. Normal / BodyText / FirstParagraph / Compact / BlockText
    for sid, indent_ch, indent_dxa in (
        ("Normal", 0, 0),
        ("BodyText", t["first_line_chars"], body_indent_dxa),
        ("FirstParagraph", t["first_line_chars"], body_indent_dxa),
    ):
        st = _style_by_id(root, sid)
        if st is not None:
            _configure_para_style(
                st,
                latin_font=f["latin_body"],
                cjk_font=f["cjk_body"],
                sz=sz["body"],
                color=c["ink"],
                line=t["body_line"],
                before=body_before,
                after=t["body_after"],
                jc=body_align,
                first_line_chars=indent_ch,
                first_line_dxa=indent_dxa,
                line_rule=body_line_rule,
            )

    st_compact = _style_by_id(root, "Compact")
    if st_compact is not None:
        _configure_para_style(
            st_compact,
            latin_font=f["latin_body"],
            cjk_font=f["cjk_body"],
            sz=sz["list"],
            color=c["ink"],
            line=t["list_line"],
            before=20,
            after=t["list_after"],
            jc=body_align,
            first_line_chars=0,
        )

    st_block = _style_by_id(root, "BlockText")
    if st_block is not None:
        _configure_para_style(
            st_block,
            latin_font=f["latin_callout"],
            cjk_font=f["cjk_callout"],
            sz=sz["callout"],
            color=c["ink"],
            line=t["callout_line"],
            before=0,
            after=t["callout_after"],
            jc="both",
            first_line_chars=0,
        )

    # 3. Headings 1..4 with full independent overrides
    h1_default_jc = (
        "left"
        if t["masthead_style"] in ("modern_left", "editorial_left", "business_bar", "briefing_compact")
        else "center"
    )
    heading_specs = [
        ("Heading1", "h1", sz["title"], c["heading"], 260, 0, 80, h1_default_jc, "plain"),
        ("Heading2", "h2", sz["h2"], c["heading"], 250, t["h2_before"], t["h2_after"], "left", t["h2_style"]),
        ("Heading3", "h3", sz["h3"], c["accent"], 250, 180, 80, "left", "plain"),
        ("Heading4", "h4", sz.get("h4", sz["body"]), c["accent_soft"], 250, 140, 60, "left", "plain"),
    ]
    for style_id, key, def_sz, def_col, def_line, def_bef, def_aft, def_jc, def_style in heading_specs:
        st = _style_by_id(root, style_id)
        if st is None:
            continue
        ov = h_cfg.get(key, {})
        _configure_para_style(
            st,
            latin_font=ov.get("font_latin", f["latin_heading"]),
            cjk_font=ov.get("font_cjk", f["cjk_heading"]),
            sz=ov.get("size", def_sz),
            color=ov.get("color", def_col),
            line=ov.get("line", def_line),
            before=ov.get("before", def_bef),
            after=ov.get("after", def_aft),
            bold=ov.get("bold", True),
            italic=ov.get("italic", False),
            jc=ov.get("align", def_jc),
            first_line_chars=int(ov.get("first_line_chars", 0)),
            keep_next=True,
            keep_lines=True,
            page_break_before=bool(ov.get("page_break_before", False)),
            line_rule=ov.get("line_rule", "auto"),
            cjk_polish=False,
        )
        _apply_heading_border(st, ov.get("style", def_style), c)

    # 4. Captions & Figures
    caption_all_bold = not t.get("threeparttable", False)
    st_tcap = _style_by_id(root, "TableCaption")
    if st_tcap is not None:
        _configure_para_style(
            st_tcap,
            latin_font=f["latin_heading"],
            cjk_font=f["cjk_heading"],
            sz=sz["caption"],
            color=c["heading"],
            line=270,
            before=180,
            after=75,
            bold=caption_all_bold,
            italic=False,
            jc="center",
            keep_next=True,
            keep_lines=True,
            cjk_polish=True,
        )

    st_icap = _style_by_id(root, "ImageCaption")
    if st_icap is not None:
        _configure_para_style(
            st_icap,
            latin_font=f["latin_heading"],
            cjk_font=f["cjk_heading"],
            sz=sz["caption"],
            color=c["subtle_text"],
            line=270,
            before=70,
            after=175,
            bold=caption_all_bold,
            italic=False,
            jc="center",
            keep_next=False,
            keep_lines=True,
            cjk_polish=True,
        )

    st_fig = _style_by_id(root, "CaptionedFigure")
    if st_fig is not None:
        _configure_para_style(
            st_fig,
            latin_font=f["latin_body"],
            cjk_font=f["cjk_body"],
            sz=sz["caption"],
            color=c["muted"],
            line=240,
            before=165,
            after=30,
            bold=False,
            italic=False,
            jc="center",
            keep_next=True,
            keep_lines=True,
            cjk_polish=False,
        )

    # 5. Inline code (VerbatimChar) & fenced code blocks (SourceCode)
    st_verb = _style_by_id(root, "VerbatimChar")
    if st_verb is not None:
        rpr = get_or_create(st_verb, "w:rPr")
        set_rpr(
            rpr,
            latin_font=f["code_latin"],
            cjk_font=f["code_cjk"],
            sz=sz["code"],
            color=c["code_text"],
            shading=c["code_bg"] if t.get("code_pill") else None,
        )

    st_src = _style_by_id(root, "SourceCode")
    if st_src is None:
        st_src = make_el("w:style", {"w:type": "paragraph", "w:customStyle": "1", "w:styleId": "SourceCode"})
        st_src.append(make_el("w:name", {"w:val": "Source Code"}))
        st_src.append(make_el("w:basedOn", {"w:val": "Normal"}))
        root.append(st_src)
    _configure_para_style(
        st_src,
        latin_font=f["code_latin"],
        cjk_font=f["code_cjk"],
        sz=sz["code"],
        color=c["ink"],
        line=260,
        before=0,
        after=0,
        jc="left",
        first_line_chars=0,
        keep_lines=True,
        cjk_polish=False,
    )
    src_ppr = get_or_create(st_src, "w:pPr")
    src_ind = get_or_create(src_ppr, "w:ind")
    src_ind.attrib.clear()
    src_ind.set(qn("w:left"), "160")
    src_ind.set(qn("w:right"), "120")
    src_ind.set(qn("w:firstLineChars"), "0")
    src_ind.set(qn("w:firstLine"), "0")
    src_bdr = get_or_create(src_ppr, "w:pBdr")
    set_border_side(src_bdr, "left", val="single", sz=12, color=c["header_rule"], space=8)
    remove_children(src_ppr, ["w:shd"])
    if c["code_bg"].upper() != "FFFFFF":
        src_ppr.append(make_el("w:shd", {"w:val": "clear", "w:color": "auto", "w:fill": c["code_bg"]}))
    sort_children(src_ppr, PPR_ORDER)
    sort_children(st_src, STYLE_ORDER)

    return serialize_xml(root, declared)


def build_reference_docx(theme_path: Path, out_path: Path) -> Path:
    theme = json.loads(theme_path.read_text(encoding="utf-8"))
    pg = theme["page"]
    page_w, page_h, orientation = _effective_page_dims(pg)
    content_w = page_w - int(pg["margin_left_dxa"]) - int(pg["margin_right_dxa"])
    odd_even = bool(pg.get("odd_even_headers", False))
    diff_first = bool(pg.get("different_first_page", True))
    hf = theme.get("header_footer", {})

    with tempfile.TemporaryDirectory() as tmpdir:
        base_docx = Path(tmpdir) / "base.docx"
        raw = subprocess.check_output([*find_pandoc_cmd(), "--print-default-data-file", "reference.docx"])
        base_docx.write_bytes(raw)

        with zipfile.ZipFile(base_docx, "r") as zin, zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename == "word/theme/theme1.xml":
                    data = _update_theme_xml(data, theme)
                elif item.filename == "word/settings.xml":
                    data = _update_settings_xml(data, theme)
                elif item.filename == "word/styles.xml":
                    data = _update_styles_xml(data, theme)
                elif item.filename == "word/webSettings.xml":
                    ws_root, ws_ns = parse_xml(data)
                    data = serialize_xml(ws_root, ws_ns)
                elif item.filename == "[Content_Types].xml":
                    root, declared = parse_xml(data)
                    existing = {el.get("PartName") for el in root}
                    extra_parts = [
                        ("/word/header1.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"),
                        ("/word/footer1.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"),
                        ("/word/footer2.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"),
                    ]
                    if odd_even:
                        extra_parts.append(
                            ("/word/header2.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml")
                        )
                    for part, ctype in extra_parts:
                        if part not in existing:
                            ov = ET.Element(f"{{{CT_NS}}}Override")
                            ov.set("PartName", part)
                            ov.set("ContentType", ctype)
                            root.append(ov)
                    data = serialize_xml(root, declared)
                elif item.filename == "word/_rels/document.xml.rels":
                    root, declared = parse_xml(data)
                    existing_ids = {el.get("Id") for el in root}
                    rels_to_add = [
                        ("rId900", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header", "header1.xml"),
                        ("rId901", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer", "footer1.xml"),
                        ("rId902", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer", "footer2.xml"),
                    ]
                    if odd_even:
                        rels_to_add.append(
                            ("rId903", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header", "header2.xml")
                        )
                    for rid, rtype, target in rels_to_add:
                        if rid not in existing_ids:
                            rel = ET.Element(f"{{{REL_NS}}}Relationship")
                            rel.set("Id", rid)
                            rel.set("Type", rtype)
                            rel.set("Target", target)
                            root.append(rel)
                    data = serialize_xml(root, declared)
                elif item.filename == "word/document.xml":
                    root, declared = parse_xml(data)
                    body = root.find("w:body", NS)
                    if body is not None:
                        sect = body.find("w:sectPr", NS)
                        if sect is None:
                            sect = make_el("w:sectPr")
                            body.append(sect)
                        remove_children(
                            sect,
                            ["w:headerReference", "w:footerReference", "w:pgSz", "w:pgMar", "w:titlePg"],
                        )
                        sect.append(make_el("w:headerReference", {"w:type": "default", "r:id": "rId900"}))
                        if odd_even:
                            sect.append(make_el("w:headerReference", {"w:type": "even", "r:id": "rId903"}))
                        sect.append(make_el("w:footerReference", {"w:type": "default", "r:id": "rId901"}))
                        if diff_first:
                            sect.append(make_el("w:footerReference", {"w:type": "first", "r:id": "rId902"}))
                        pgsz_attr = {"w:w": str(page_w), "w:h": str(page_h)}
                        if orientation == "landscape":
                            pgsz_attr["w:orient"] = "landscape"
                        sect.append(make_el("w:pgSz", pgsz_attr))
                        sect.append(
                            make_el(
                                "w:pgMar",
                                {
                                    "w:top": str(pg["margin_top_dxa"]),
                                    "w:bottom": str(pg["margin_bottom_dxa"]),
                                    "w:left": str(pg["margin_left_dxa"]),
                                    "w:right": str(pg["margin_right_dxa"]),
                                    "w:header": str(pg["header_dxa"]),
                                    "w:footer": str(pg["footer_dxa"]),
                                    "w:gutter": str(pg.get("gutter_dxa", 0)),
                                },
                            )
                        )
                        if diff_first:
                            sect.append(make_el("w:titlePg"))
                        sort_children(sect, SECTPR_ORDER)
                    data = serialize_xml(root, declared)

                zout.writestr(item, data)

            zout.writestr("word/header1.xml", _build_header_xml(theme, content_w))
            if odd_even:
                zout.writestr(
                    "word/header2.xml",
                    _build_header_xml(
                        theme,
                        content_w,
                        left_raw=hf.get("header_even_left", ""),
                        center_raw=hf.get("header_even_center", ""),
                        right_raw=hf.get("header_even_right", ""),
                    ),
                )
            zout.writestr("word/footer1.xml", _build_footer_xml(theme))
            zout.writestr("word/footer2.xml", _build_footer_xml(theme))

    return out_path


if __name__ == "__main__":
    import argparse

    ap = argparse.ArgumentParser()
    ap.add_argument("theme", type=Path)
    ap.add_argument("out", type=Path)
    args = ap.parse_args()
    build_reference_docx(args.theme, args.out)
    print(f"Built reference: {args.out}")
