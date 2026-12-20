#!/usr/bin/env python3
"""High-craft OOXML post-processor for native Word (.docx) documents.

Supports both modern technical briefings and publication-grade academic book/journal styles:
  1. Seamless 1x1 native container tables for callouts/abstracts (incl. LaTeX inset abstract).
  2. Context-aware OMML math font & size normalization (kills inline math line-height jumps).
  3. Editorial mastheads & borderless colophon metadata blocks (kills "form table" feel).
  4. Authentic threeparttable support: crisp top title (bold "表 X" + regular title) + bottom 8pt table note.
  5. Tufte-style symmetrical wide bleed for dense wide tables (>=6 cols) and full-width figures.
  6. Smart proportional table column layout, booktabs styling, dense sub-line formatting, and header keepNext.
  7. Crisp editorial list indentation & accent bullets/numbers + CJK kinsoku/autoSpace polish.
"""

from __future__ import annotations

import copy
import json
import re
import zipfile
from pathlib import Path
from typing import Dict, List, Optional, Set, Tuple
import xml.etree.ElementTree as ET

from ooxml_utils import (
    A_NS,
    LVL_ORDER,
    M_NS,
    NS,
    PPR_ORDER,
    RPR_ORDER,
    SECTPR_ORDER,
    SETTINGS_ORDER,
    STYLE_ORDER,
    TBLPR_ORDER,
    TCPR_ORDER,
    TRPR_ORDER,
    W_NS,
    WP_NS,
    ensure_content_types_complete,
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
from style_spec import parse_bool, parse_color, parse_font_size_half_pt, parse_length_dxa

EMU_PER_DXA = 635  # 1 pt = 20 dxa = 12700 EMU -> 1 dxa = 635 EMU
CALLOUT_BEGIN_RE = re.compile(r"^@@CALLOUT_BEGIN:([^@]*)@@$")
CALLOUT_END_TOKEN = "@@CALLOUT_END@@"
NWP_PAGEBREAK_TOKEN = "@@NWP_PAGEBREAK@@"
NWP_LANDSCAPE_BEGIN = "@@NWP_LANDSCAPE_BEGIN@@"
NWP_LANDSCAPE_END = "@@NWP_LANDSCAPE_END@@"
NWP_BLOCK_BEGIN_RE = re.compile(r"^@@NWP_BLOCK_BEGIN:([^@]*)@@$")
NWP_BLOCK_END = "@@NWP_BLOCK_END@@"
NWP_TABLE_BEGIN_RE = re.compile(r"^@@NWP_TABLE_BEGIN:([^@]*)@@$")
NWP_TABLE_END = "@@NWP_TABLE_END@@"
NWP_META_BEGIN = "@@NWP_META_BEGIN@@"
NWP_META_END = "@@NWP_META_END@@"
NWP_SPAN_BEGIN_RE = re.compile(r"@@NWP_SPAN_BEGIN:([^@]*)@@")
NWP_SPAN_END = "@@NWP_SPAN_END@@"


def _parse_kv_spec(raw: str) -> Dict[str, str]:
    out: Dict[str, str] = {}
    for item in raw.split(";"):
        if "=" in item:
            k, v = item.split("=", 1)
            k = k.strip()
            if k:
                out[k] = v.strip()
    return out


def _make_pagebreak_para() -> ET.Element:
    p = make_el("w:p")
    ppr = make_el("w:pPr")
    ppr.append(make_el("w:spacing", {"w:before": "0", "w:after": "0", "w:line": "20", "w:lineRule": "exact"}))
    p.append(ppr)
    r = make_el("w:r")
    r.append(make_el("w:br", {"w:type": "page"}))
    p.append(r)
    return p


def _make_section_break_para_from_body(body: ET.Element, theme: dict, *, landscape: bool) -> ET.Element:
    """Create a section break paragraph cloning base headers/footers and flipping orientation when requested."""
    pg = theme["page"]
    w = int(pg["width_dxa"])
    h = int(pg["height_dxa"])
    if landscape and w < h:
        w, h = h, w
    elif not landscape and w > h:
        w, h = h, w

    base_sect = body.find("w:sectPr", NS)
    sect = copy.deepcopy(base_sect) if base_sect is not None else make_el("w:sectPr")
    remove_children(sect, ["w:type", "w:pgSz", "w:pgMar"])
    sect.append(make_el("w:type", {"w:val": "nextPage"}))
    pgsz_attr = {"w:w": str(w), "w:h": str(h)}
    if landscape:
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
    sort_children(sect, SECTPR_ORDER)

    p = make_el("w:p")
    ppr = make_el("w:pPr")
    ppr.append(make_el("w:spacing", {"w:before": "0", "w:after": "0", "w:line": "20", "w:lineRule": "exact"}))
    ppr.append(sect)
    sort_children(ppr, PPR_ORDER)
    p.append(ppr)
    return p


def _apply_span_directives_in_para(p: ET.Element) -> None:
    """Process inline @@NWP_SPAN_BEGIN:k=v@@...@@NWP_SPAN_END@@ markers across runs in a paragraph."""
    full_text = "".join(p.itertext())
    if "@@NWP_SPAN_" not in full_text:
        return

    token_re = re.compile(r"(@@NWP_SPAN_BEGIN:[^@]*@@|@@NWP_SPAN_END@@)")
    # Split any run whose <w:t> contains both sentinel and normal text into separate runs
    new_children: List[ET.Element] = []
    for child in list(p):
        if child.tag != qn("w:r"):
            new_children.append(child)
            continue
        t_els = child.findall("w:t", NS)
        if len(t_els) != 1 or not t_els[0].text or "@@NWP_SPAN_" not in t_els[0].text:
            new_children.append(child)
            continue
        parts = token_re.split(t_els[0].text)
        base_rpr = child.find("w:rPr", NS)
        for seg in parts:
            if not seg:
                continue
            nr = make_el("w:r")
            if base_rpr is not None:
                nr.append(copy.deepcopy(base_rpr))
            nr.append(make_el("w:t", {"xml:space": "preserve"}, seg))
            new_children.append(nr)

    for ch in list(p):
        p.remove(ch)

    active_stack: List[Dict[str, str]] = []
    for ch in new_children:
        if ch.tag == qn("w:r"):
            txt = "".join(t.text or "" for t in ch.findall("w:t", NS))
            m_beg = NWP_SPAN_BEGIN_RE.fullmatch(txt)
            if m_beg:
                active_stack.append(_parse_kv_spec(m_beg.group(1)))
                continue
            if txt == NWP_SPAN_END:
                if active_stack:
                    active_stack.pop()
                continue
            if active_stack:
                merged: Dict[str, str] = {}
                for layer in active_stack:
                    merged.update(layer)
                rpr = get_or_create(ch, "w:rPr", insert_first=True)
                font_all = merged.get("font")
                set_rpr(
                    rpr,
                    latin_font=merged.get("font-latin") or font_all,
                    cjk_font=merged.get("font-cjk") or font_all,
                    sz=parse_font_size_half_pt(merged["size"]) if "size" in merged else None,
                    color=parse_color(merged["color"]) if "color" in merged else None,
                    bold=parse_bool(merged["bold"]) if "bold" in merged else None,
                    italic=parse_bool(merged["italic"]) if "italic" in merged else None,
                    shading=parse_color(merged["bg"]) if "bg" in merged else None,
                )
        p.append(ch)


def _process_block_list(
    children: List[ET.Element],
    body: ET.Element,
    theme: dict,
    table_overrides: Dict[ET.Element, Dict[str, str]],
    directive_paras: Set[ET.Element],
    landscape_tables: Set[ET.Element],
    meta_marked_tables: Set[ET.Element],
    in_landscape: bool = False,
) -> List[ET.Element]:
    """Recursively process block-level layout directives so nested Divs (e.g. .table inside .landscape) work cleanly."""
    out: List[ET.Element] = []
    i = 0
    n = len(children)

    while i < n:
        el = children[i]
        if el.tag == qn("w:p"):
            txt = _p_text(el)
            if txt == NWP_PAGEBREAK_TOKEN:
                out.append(_make_pagebreak_para())
                i += 1
                continue

            if txt == NWP_LANDSCAPE_BEGIN:
                j = i + 1
                depth = 1
                inner: List[ET.Element] = []
                while j < n:
                    if children[j].tag == qn("w:p"):
                        t_j = _p_text(children[j])
                        if t_j == NWP_LANDSCAPE_BEGIN:
                            depth += 1
                        elif t_j == NWP_LANDSCAPE_END:
                            depth -= 1
                            if depth == 0:
                                break
                    inner.append(children[j])
                    j += 1
                processed_inner = _process_block_list(
                    inner,
                    body,
                    theme,
                    table_overrides,
                    directive_paras,
                    landscape_tables,
                    meta_marked_tables,
                    in_landscape=True,
                )
                for node in processed_inner:
                    if node.tag == qn("w:tbl"):
                        landscape_tables.add(node)
                out.append(_make_section_break_para_from_body(body, theme, landscape=False))
                out.extend(processed_inner)
                out.append(_make_section_break_para_from_body(body, theme, landscape=True))
                i = j + 1
                continue

            m_blk = NWP_BLOCK_BEGIN_RE.match(txt)
            if m_blk:
                spec = _parse_kv_spec(m_blk.group(1))
                j = i + 1
                depth = 1
                inner = []
                while j < n:
                    if children[j].tag == qn("w:p"):
                        t_j = _p_text(children[j])
                        if NWP_BLOCK_BEGIN_RE.match(t_j):
                            depth += 1
                        elif t_j == NWP_BLOCK_END:
                            depth -= 1
                            if depth == 0:
                                break
                    inner.append(children[j])
                    j += 1
                processed_inner = _process_block_list(
                    inner,
                    body,
                    theme,
                    table_overrides,
                    directive_paras,
                    landscape_tables,
                    meta_marked_tables,
                    in_landscape=in_landscape,
                )
                paras_in = [x for x in processed_inner if x.tag == qn("w:p")]
                for idx_p, p_el in enumerate(paras_in):
                    ppr = get_or_create(p_el, "w:pPr", insert_first=True)
                    if "align" in spec:
                        remove_children(ppr, ["w:jc"])
                        ppr.append(make_el("w:jc", {"w:val": spec["align"]}))
                    if "indent" in spec:
                        remove_children(ppr, ["w:ind"])
                        if spec["indent"] == "0":
                            ppr.append(make_el("w:ind", {"w:firstLineChars": "0", "w:firstLine": "0"}))
                        else:
                            ppr.append(make_el("w:ind", {"w:firstLine": str(parse_length_dxa(spec["indent"]))}))
                    if "before" in spec and idx_p == 0:
                        sp = get_or_create(ppr, "w:spacing")
                        sp.set(qn("w:before"), str(parse_length_dxa(spec["before"])))
                    if "after" in spec and idx_p == len(paras_in) - 1:
                        sp = get_or_create(ppr, "w:spacing")
                        sp.set(qn("w:after"), str(parse_length_dxa(spec["after"])))
                    if spec.get("keep_together") == "1":
                        get_or_create(ppr, "w:keepLines")
                        if idx_p < len(paras_in) - 1:
                            get_or_create(ppr, "w:keepNext")
                    sort_children(ppr, PPR_ORDER)
                    directive_paras.add(p_el)
                out.extend(processed_inner)
                i = j + 1
                continue

            if txt == NWP_META_BEGIN:
                j = i + 1
                depth = 1
                inner = []
                while j < n:
                    if children[j].tag == qn("w:p"):
                        t_j = _p_text(children[j])
                        if t_j == NWP_META_BEGIN:
                            depth += 1
                        elif t_j == NWP_META_END:
                            depth -= 1
                            if depth == 0:
                                break
                    inner.append(children[j])
                    j += 1
                processed_inner = _process_block_list(
                    inner,
                    body,
                    theme,
                    table_overrides,
                    directive_paras,
                    landscape_tables,
                    meta_marked_tables,
                    in_landscape=in_landscape,
                )
                for node in processed_inner:
                    if node.tag == qn("w:tbl"):
                        meta_marked_tables.add(node)
                out.extend(processed_inner)
                i = j + 1
                continue

            m_tbl = NWP_TABLE_BEGIN_RE.match(txt)
            if m_tbl:
                spec = _parse_kv_spec(m_tbl.group(1))
                j = i + 1
                depth = 1
                inner = []
                while j < n:
                    if children[j].tag == qn("w:p"):
                        t_j = _p_text(children[j])
                        if NWP_TABLE_BEGIN_RE.match(t_j):
                            depth += 1
                        elif t_j == NWP_TABLE_END:
                            depth -= 1
                            if depth == 0:
                                break
                    inner.append(children[j])
                    j += 1
                processed_inner = _process_block_list(
                    inner,
                    body,
                    theme,
                    table_overrides,
                    directive_paras,
                    landscape_tables,
                    meta_marked_tables,
                    in_landscape=in_landscape,
                )
                for node in processed_inner:
                    if node.tag == qn("w:tbl"):
                        table_overrides[node] = spec
                        if in_landscape:
                            landscape_tables.add(node)
                out.extend(processed_inner)
                i = j + 1
                continue

        if in_landscape and el.tag == qn("w:tbl"):
            landscape_tables.add(el)
        out.append(el)
        i += 1
    return out


def _process_layout_directives(
    body: ET.Element, theme: dict
) -> Tuple[Dict[ET.Element, Dict[str, str]], Set[ET.Element], Set[ET.Element], Set[ET.Element]]:
    """Process pagebreak, landscape, block alignment/keep-together, meta/table directives, and inline spans.

    Returns (table_overrides, directive_styled_paras, landscape_tables, meta_marked_tables).
    """
    table_overrides: Dict[ET.Element, Dict[str, str]] = {}
    directive_paras: Set[ET.Element] = set()
    landscape_tables: Set[ET.Element] = set()
    meta_marked_tables: Set[ET.Element] = set()

    # 1. Inline spans across entire body (including inside tables)
    for p in body.findall(".//w:p", NS):
        _apply_span_directives_in_para(p)

    # 2. Recursively process block-level directives in body
    out = _process_block_list(
        list(body), body, theme, table_overrides, directive_paras, landscape_tables, meta_marked_tables
    )

    for ch in list(body):
        body.remove(ch)
    for el in out:
        body.append(el)

    return table_overrides, directive_paras, landscape_tables, meta_marked_tables


def _p_text(p: ET.Element) -> str:
    return "".join(p.itertext()).strip()


def _p_style(p: ET.Element) -> Optional[str]:
    ps = p.find("./w:pPr/w:pStyle", NS)
    return ps.get(qn("w:val")) if ps is not None else None


def _visual_width(text: str) -> float:
    """Approximate visual display width in half-em units (ASCII=1.0, CJK=1.95)."""
    w = 0.0
    for ch in text:
        code = ord(ch)
        if code > 0x2E80 or ch in "（）：，。、；“”‘’—–·｜×†‡":
            w += 1.95
        else:
            w += 1.0
    return w


def _make_spacer_para(height_dxa: int = 120) -> ET.Element:
    p = make_el("w:p")
    ppr = make_el("w:pPr")
    ppr.append(
        make_el(
            "w:spacing",
            {"w:before": "0", "w:after": "0", "w:line": str(height_dxa), "w:lineRule": "exact"},
        )
    )
    p.append(ppr)
    return p


def _polish_numbering(xml_bytes: bytes, theme: dict) -> bytes:
    root, declared = parse_xml(xml_bytes)
    f = theme["fonts"]
    c = theme["colors"]
    sz = theme["sizes_half_pt"]["list"]
    accent = c["accent"]

    bullet_glyphs = ["•", "◦", "–"]
    level_indents = [
        (400, 260),
        (720, 240),
        (1020, 240),
        (1320, 240),
    ]

    for ab in root.findall("w:abstractNum", NS):
        for lvl in ab.findall("w:lvl", NS):
            ilvl_str = lvl.get(qn("w:ilvl"), "0")
            try:
                ilvl = int(ilvl_str)
            except ValueError:
                ilvl = 0

            num_fmt_el = lvl.find("w:numFmt", NS)
            num_fmt = num_fmt_el.get(qn("w:val")) if num_fmt_el is not None else ""
            lvl_txt_el = lvl.find("w:lvlText", NS)
            lvl_txt = lvl_txt_el.get(qn("w:val"), "") if lvl_txt_el is not None else ""

            if ilvl < len(level_indents):
                left, hanging = level_indents[ilvl]
                ppr = get_or_create(lvl, "w:pPr")
                ind = get_or_create(ppr, "w:ind")
                ind.attrib.clear()
                ind.set(qn("w:left"), str(left))
                ind.set(qn("w:hanging"), str(hanging))
                ind.set(qn("w:firstLineChars"), "0")
                sort_children(ppr, PPR_ORDER)

            if num_fmt == "bullet" and lvl_txt.strip() != "":
                glyph = bullet_glyphs[min(ilvl, len(bullet_glyphs) - 1)]
                if lvl_txt_el is not None:
                    lvl_txt_el.set(qn("w:val"), glyph)
                rpr = get_or_create(lvl, "w:rPr")
                set_rpr(
                    rpr,
                    latin_font=f["latin_body"],
                    cjk_font=f["cjk_body"],
                    sz=sz,
                    color=accent,
                    bold=(ilvl == 0),
                )
            elif num_fmt in ("decimal", "lowerLetter", "upperLetter", "lowerRoman", "upperRoman"):
                rpr = get_or_create(lvl, "w:rPr")
                set_rpr(
                    rpr,
                    latin_font=f["latin_body"],
                    cjk_font=f["cjk_body"],
                    sz=sz,
                    color=accent,
                    bold=True,
                )
            sort_children(lvl, LVL_ORDER)

    return serialize_xml(root, declared)


def _set_cell_margins(tcpr: ET.Element, top: int, bottom: int, left: int, right: int) -> None:
    remove_children(tcpr, ["w:tcMar"])
    mar = make_el("w:tcMar")
    for side, val in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        mar.append(make_el(f"w:{side}", {"w:w": str(val), "w:type": "dxa"}))
    tcpr.append(mar)


def _build_callout_table(
    inner_elements: List[ET.Element],
    theme: dict,
    content_w: int,
    title: str = "",
    is_first_callout: bool = False,
    kind: str = "quote",
) -> ET.Element:
    c = theme["colors"]
    f = theme["fonts"]
    sz = theme["sizes_half_pt"]
    t = theme["typography"]
    style = t.get("callout_style", "left_accent_fill")
    is_warning = kind == "warning"

    # Determine container width (LaTeX abstract & Oxbridge abstract use refined symmetrical inset)
    if not is_warning and style == "latex_abstract" and is_first_callout and kind in ("quote", "summary"):
        box_w = content_w - 520
    elif not is_warning and style == "oxbridge_ivory" and is_first_callout and kind in ("quote", "summary"):
        box_w = content_w - 220
    else:
        box_w = content_w

    tbl = make_el("w:tbl")
    tblpr = make_el("w:tblPr")
    tblpr.append(make_el("w:tblW", {"w:w": str(box_w), "w:type": "dxa"}))
    tblpr.append(make_el("w:jc", {"w:val": "center"}))
    tblpr.append(make_el("w:tblLayout", {"w:type": "fixed"}))

    tbdr = make_el("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        set_border_side(tbdr, side, val="none")
    tblpr.append(tbdr)
    sort_children(tblpr, TBLPR_ORDER)
    tbl.append(tblpr)

    tgrid = make_el("w:tblGrid")
    tgrid.append(make_el("w:gridCol", {"w:w": str(box_w)}))
    tbl.append(tgrid)

    tr = make_el("w:tr")
    trpr = make_el("w:trPr")
    para_count = sum(1 for el in inner_elements if el.tag == qn("w:p"))
    if para_count <= 7:
        trpr.append(make_el("w:cantSplit"))
    tr.append(trpr)

    tc = make_el("w:tc")
    tcpr = make_el("w:tcPr")
    tcpr.append(make_el("w:tcW", {"w:w": str(box_w), "w:type": "dxa"}))

    tcbdr = make_el("w:tcBorders")
    bg_fill: Optional[str] = c["callout_bg"]
    title_color = c["accent"]

    if is_warning:
        set_border_side(tcbdr, "top", val="none")
        set_border_side(tcbdr, "left", val="single", sz=18, color="B45309")
        set_border_side(tcbdr, "bottom", val="none")
        set_border_side(tcbdr, "right", val="none")
        bg_fill = "FFFBEB"
        title_color = "B45309"
        pad_tb, pad_l, pad_r = 140, 220, 190
    elif style == "latex_abstract":
        if is_first_callout and kind in ("quote", "summary"):
            # Pure LaTeX \begin{abstract} aesthetic: white bg, hairline top & bottom only!
            set_border_side(tcbdr, "top", val="single", sz=4, color="9CA3AF")
            set_border_side(tcbdr, "left", val="none")
            set_border_side(tcbdr, "bottom", val="single", sz=4, color="9CA3AF")
            set_border_side(tcbdr, "right", val="none")
            bg_fill = None
            pad_tb, pad_l, pad_r = 145, 110, 110
        else:
            # Clean academic framed review list: slender dark graphite left rule on crisp paper
            set_border_side(tcbdr, "top", val="none")
            set_border_side(tcbdr, "left", val="single", sz=12, color="4B5563")
            set_border_side(tcbdr, "bottom", val="none")
            set_border_side(tcbdr, "right", val="none")
            bg_fill = "FAFAFA"
            pad_tb, pad_l, pad_r = 105, 210, 165
    elif style == "oxbridge_ivory":
        set_border_side(tcbdr, "top", val="single", sz=4, color="D8CFC2")
        set_border_side(tcbdr, "left", val="single", sz=14, color=c["callout_border"])
        set_border_side(tcbdr, "bottom", val="single", sz=4, color="D8CFC2")
        set_border_side(tcbdr, "right", val="none")
        pad_tb, pad_l, pad_r = 150, 220, 195
    elif style == "editorial_clean":
        set_border_side(tcbdr, "top", val="none")
        set_border_side(tcbdr, "left", val="single", sz=16, color=c["callout_border"])
        set_border_side(tcbdr, "bottom", val="none")
        set_border_side(tcbdr, "right", val="none")
        pad_tb, pad_l, pad_r = 150, 230, 200
    elif style == "academic_frame":
        set_border_side(tcbdr, "top", val="single", sz=6, color=c["callout_border"])
        set_border_side(tcbdr, "left", val="single", sz=18, color=c["callout_border"])
        set_border_side(tcbdr, "bottom", val="single", sz=6, color=c["callout_border"])
        set_border_side(tcbdr, "right", val="none")
        pad_tb, pad_l, pad_r = 140, 210, 190
    else:
        set_border_side(tcbdr, "top", val="none")
        set_border_side(tcbdr, "left", val="single", sz=20, color=c["callout_border"])
        set_border_side(tcbdr, "bottom", val="none")
        set_border_side(tcbdr, "right", val="none")
        pad_tb, pad_l, pad_r = 140, 220, 195

    tcpr.append(tcbdr)
    if bg_fill and bg_fill.upper() != "FFFFFF":
        tcpr.append(make_el("w:shd", {"w:val": "clear", "w:color": "auto", "w:fill": bg_fill}))
    _set_cell_margins(tcpr, pad_tb, pad_tb, pad_l, pad_r)
    tcpr.append(make_el("w:vAlign", {"w:val": "center"}))
    sort_children(tcpr, TCPR_ORDER)
    tc.append(tcpr)

    if title:
        tp = make_el("w:p")
        tppr = make_el("w:pPr")
        tppr.append(make_el("w:keepNext"))
        tppr.append(make_el("w:spacing", {"w:before": "0", "w:after": "70", "w:line": "260", "w:lineRule": "auto"}))
        tp.append(tppr)
        trun = make_el("w:r")
        trpr_r = make_el("w:rPr")
        set_rpr(
            trpr_r,
            latin_font=f["latin_heading"],
            cjk_font=f["cjk_heading"],
            sz=sz["callout"],
            color=title_color,
            bold=True,
        )
        trun.append(trpr_r)
        trun.append(make_el("w:t", {"xml:space": "preserve"}, title))
        tp.append(trun)
        tc.append(tp)

    inner_paras = [el for el in inner_elements if el.tag == qn("w:p")]
    for idx, el in enumerate(inner_elements):
        if el.tag == qn("w:p"):
            ppr = get_or_create(el, "w:pPr", insert_first=True)
            remove_children(ppr, ["w:pBdr", "w:shd", "w:spacing"])
            has_num = ppr.find("w:numPr", NS) is not None
            if not has_num:
                remove_children(ppr, ["w:ind"])
                ppr.append(
                    make_el(
                        "w:ind",
                        {"w:firstLineChars": "0", "w:firstLine": "0", "w:left": "0", "w:right": "0"},
                    )
                )
            else:
                ilvl_el = ppr.find("./w:numPr/w:ilvl", NS)
                ilvl = int(ilvl_el.get(qn("w:val"), "0")) if ilvl_el is not None else 0
                remove_children(ppr, ["w:ind"])
                if ilvl == 0:
                    ppr.append(
                        make_el("w:ind", {"w:left": "340", "w:hanging": "240", "w:firstLineChars": "0"})
                    )
                else:
                    ppr.append(
                        make_el("w:ind", {"w:left": "640", "w:hanging": "220", "w:firstLineChars": "0"})
                    )

            is_last = el is inner_paras[-1]
            if not is_last and len(inner_paras) <= 7:
                get_or_create(ppr, "w:keepNext")
            ppr.append(
                make_el(
                    "w:spacing",
                    {
                        "w:before": "0" if idx == 0 else "32",
                        "w:after": "0" if is_last else str(t["callout_after"]),
                        "w:line": str(t["callout_line"]),
                        "w:lineRule": "auto",
                    },
                )
            )
            get_or_create(ppr, "w:kinsoku")
            get_or_create(ppr, "w:autoSpaceDE")
            get_or_create(ppr, "w:autoSpaceDN")
            jc = get_or_create(ppr, "w:jc")
            jc.set(qn("w:val"), "both")
            sort_children(ppr, PPR_ORDER)

            lead_used = False
            for r_i, run in enumerate(el.findall("w:r", NS)):
                rpr = get_or_create(run, "w:rPr", insert_first=True)
                rstyle = rpr.find("w:rStyle", NS)
                if rstyle is not None and rstyle.get(qn("w:val")) == "VerbatimChar":
                    continue
                is_bold = rpr.find("w:b", NS) is not None and rpr.find("w:b", NS).get(qn("w:val"), "1") != "0"
                if is_bold and not has_num and idx == 0 and not lead_used and r_i <= 1:
                    run_color = c["accent"]
                    lead_used = True
                elif is_bold:
                    run_color = c["heading"]
                else:
                    run_color = c["ink"]
                # Keep section-5 review list in body font for ultra-clean legibility if callout font is Kaiti
                use_cjk = f["cjk_callout"] if is_first_callout else f["cjk_body"]
                use_lat = f["latin_callout"] if is_first_callout else f["latin_body"]
                if style in ("academic_frame", "oxbridge_ivory") and not is_first_callout:
                    use_cjk = f["cjk_callout"]
                    use_lat = f["latin_callout"]
                set_rpr(
                    rpr,
                    latin_font=use_lat,
                    cjk_font=use_cjk,
                    sz=sz["callout"],
                    color=run_color,
                )
        tc.append(el)

    if not inner_paras:
        tc.append(make_el("w:p"))

    tr.append(tc)
    tbl.append(tr)
    return tbl


def _convert_callout_markers(body: ET.Element, theme: dict, content_w: int) -> Set[ET.Element]:
    callout_tables: Set[ET.Element] = set()
    children = list(body)
    new_children: List[ET.Element] = []

    callout_seen = 0
    i = 0
    while i < len(children):
        el = children[i]
        if el.tag == qn("w:p"):
            m = CALLOUT_BEGIN_RE.match(_p_text(el))
            if m:
                meta = m.group(1)
                parts = meta.split(":", 1)
                kind = parts[0].strip().lower() if parts else "quote"
                title = parts[1].strip() if len(parts) > 1 else ""
                inner: List[ET.Element] = []
                i += 1
                while i < len(children):
                    cur = children[i]
                    if cur.tag == qn("w:p") and _p_text(cur) == CALLOUT_END_TOKEN:
                        i += 1
                        break
                    inner.append(cur)
                    i += 1
                tbl = _build_callout_table(
                    inner,
                    theme,
                    content_w,
                    title=title,
                    is_first_callout=(callout_seen == 0),
                    kind=kind,
                )
                callout_seen += 1
                callout_tables.add(tbl)
                if new_children and new_children[-1].tag == qn("w:tbl"):
                    new_children.append(_make_spacer_para(180))
                new_children.append(tbl)
                continue
        new_children.append(el)
        i += 1

    final_children: List[ET.Element] = []
    for el in new_children:
        if el.tag == qn("w:tbl") and final_children and final_children[-1].tag == qn("w:tbl"):
            final_children.append(_make_spacer_para(180))
        final_children.append(el)

    for c in list(body):
        body.remove(c)
    for c in final_children:
        body.append(c)

    return callout_tables


def _polish_masthead(body: ET.Element, theme: dict, content_w: int) -> None:
    f = theme["fonts"]
    c = theme["colors"]
    sz = theme["sizes_half_pt"]
    t = theme["typography"]
    style = t.get("masthead_style", "modern_left")

    children = list(body)
    h1_idx = None
    for idx, el in enumerate(children[:6]):
        if el.tag == qn("w:p") and _p_style(el) == "Heading1":
            h1_idx = idx
            break
    if h1_idx is None:
        return

    h1 = children[h1_idx]
    h1_ppr = get_or_create(h1, "w:pPr", insert_first=True)
    remove_children(h1_ppr, ["w:pBdr", "w:spacing", "w:jc", "w:ind"])

    if style in ("modern_left", "editorial_left", "business_bar", "briefing_compact"):
        kicker_txt = t.get("kicker_text", "")
        if kicker_txt:
            kp = make_el("w:p")
            kppr = make_el("w:pPr")
            kppr.append(make_el("w:keepNext"))
            kppr.append(make_el("w:spacing", {"w:before": "0", "w:after": "45", "w:line": "240", "w:lineRule": "auto"}))
            kppr.append(make_el("w:ind", {"w:firstLineChars": "0", "w:firstLine": "0"}))
            kppr.append(make_el("w:jc", {"w:val": "left"}))
            sort_children(kppr, PPR_ORDER)
            kp.append(kppr)
            kr = make_el("w:r")
            krpr = make_el("w:rPr")
            set_rpr(
                krpr,
                latin_font=f["latin_heading"],
                cjk_font=f["cjk_heading"],
                sz=sz["kicker"],
                color=c["accent"],
                bold=True,
                char_spacing=24 if style != "briefing_compact" else 16,
            )
            kr.append(krpr)
            kr.append(make_el("w:t", {"xml:space": "preserve"}, kicker_txt))
            kp.append(kr)
            body.insert(h1_idx, kp)
            h1_idx += 1

        sub_txt = t.get("subtitle_text", "")
        bar_sz = 8 if style == "briefing_compact" else (12 if style == "editorial_left" else 14)
        if sub_txt:
            h1_ppr.append(
                make_el(
                    "w:spacing",
                    {"w:before": "0", "w:after": "55", "w:line": "250", "w:lineRule": "auto"},
                )
            )
            h1_ppr.append(make_el("w:ind", {"w:firstLineChars": "0", "w:firstLine": "0"}))
            h1_ppr.append(make_el("w:jc", {"w:val": "left"}))
            sort_children(h1_ppr, PPR_ORDER)

            sp = make_el("w:p")
            sppr = make_el("w:pPr")
            sppr.append(make_el("w:keepNext"))
            sppr.append(
                make_el(
                    "w:spacing",
                    {
                        "w:before": "0",
                        "w:after": "120" if style == "briefing_compact" else "165",
                        "w:line": "240",
                        "w:lineRule": "auto",
                    },
                )
            )
            sppr.append(make_el("w:ind", {"w:firstLineChars": "0", "w:firstLine": "0"}))
            sppr.append(make_el("w:jc", {"w:val": "left"}))
            spbdr = make_el("w:pBdr")
            set_border_side(spbdr, "bottom", val="single", sz=bar_sz, color=c["accent"], space=8)
            sppr.append(spbdr)
            sort_children(sppr, PPR_ORDER)
            sp.append(sppr)
            sr = make_el("w:r")
            srpr = make_el("w:rPr")
            set_rpr(
                srpr,
                latin_font=f["latin_body"],
                cjk_font=f["cjk_body"],
                sz=sz["subtitle"],
                color=c["muted"],
                bold=False,
                italic=False,
            )
            sr.append(srpr)
            sr.append(make_el("w:t", {"xml:space": "preserve"}, sub_txt))
            sp.append(sr)
            body.insert(h1_idx + 1, sp)
        else:
            h1_ppr.append(
                make_el(
                    "w:spacing",
                    {
                        "w:before": "0",
                        "w:after": "115" if style == "briefing_compact" else "155",
                        "w:line": "250",
                        "w:lineRule": "auto",
                    },
                )
            )
            h1_ppr.append(make_el("w:ind", {"w:firstLineChars": "0", "w:firstLine": "0"}))
            h1_ppr.append(make_el("w:jc", {"w:val": "left"}))
            pbdr = make_el("w:pBdr")
            set_border_side(pbdr, "bottom", val="single", sz=bar_sz, color=c["accent"], space=8)
            h1_ppr.append(pbdr)
            sort_children(h1_ppr, PPR_ORDER)

    elif style == "gov_redhead":
        # GB/T 9704 official document masthead: optional centered red agency header (--kicker)
        # + optional doc issue number (--subtitle) + full-width red divider rule, then centered H1 title.
        kicker_txt = t.get("kicker_text", "")
        sub_txt = t.get("subtitle_text", "")
        if kicker_txt:
            kp = make_el("w:p")
            kppr = make_el("w:pPr")
            kppr.append(make_el("w:keepNext"))
            kppr.append(make_el("w:spacing", {"w:before": "0", "w:after": "140", "w:line": "260", "w:lineRule": "auto"}))
            kppr.append(make_el("w:ind", {"w:firstLineChars": "0", "w:firstLine": "0"}))
            kppr.append(make_el("w:jc", {"w:val": "center"}))
            sort_children(kppr, PPR_ORDER)
            kp.append(kppr)
            kr = make_el("w:r")
            krpr = make_el("w:rPr")
            set_rpr(
                krpr,
                latin_font=f["latin_heading"],
                cjk_font=f["cjk_heading"],
                sz=sz["kicker"],
                color=c["accent"],
                bold=True,
                char_spacing=60,
            )
            kr.append(krpr)
            kr.append(make_el("w:t", {"xml:space": "preserve"}, kicker_txt))
            kp.append(kr)
            body.insert(h1_idx, kp)
            h1_idx += 1

            if sub_txt:
                sp = make_el("w:p")
                sppr = make_el("w:pPr")
                sppr.append(make_el("w:keepNext"))
                sppr.append(make_el("w:spacing", {"w:before": "0", "w:after": "100", "w:line": "280", "w:lineRule": "auto"}))
                sppr.append(make_el("w:ind", {"w:firstLineChars": "0", "w:firstLine": "0"}))
                sppr.append(make_el("w:jc", {"w:val": "center"}))
                spbdr = make_el("w:pBdr")
                set_border_side(spbdr, "bottom", val="single", sz=18, color=c["accent"], space=10)
                sppr.append(spbdr)
                sort_children(sppr, PPR_ORDER)
                sp.append(sppr)
                sr = make_el("w:r")
                srpr = make_el("w:rPr")
                set_rpr(
                    srpr,
                    latin_font=f["latin_body"],
                    cjk_font=f["cjk_body"],
                    sz=sz["subtitle"],
                    color=c["ink"],
                    bold=False,
                    italic=False,
                )
                sr.append(srpr)
                sr.append(make_el("w:t", {"xml:space": "preserve"}, sub_txt))
                sp.append(sr)
                body.insert(h1_idx, sp)
                h1_idx += 1
            else:
                rp = make_el("w:p")
                rppr = make_el("w:pPr")
                rppr.append(make_el("w:keepNext"))
                rppr.append(make_el("w:spacing", {"w:before": "0", "w:after": "220", "w:line": "40", "w:lineRule": "exact"}))
                rppr.append(make_el("w:ind", {"w:firstLineChars": "0", "w:firstLine": "0"}))
                rpbdr = make_el("w:pBdr")
                set_border_side(rpbdr, "bottom", val="single", sz=18, color=c["accent"], space=1)
                rppr.append(rpbdr)
                sort_children(rppr, PPR_ORDER)
                rp.append(rppr)
                body.insert(h1_idx, rp)
                h1_idx += 1

        h1_ppr.append(
            make_el(
                "w:spacing",
                {
                    "w:before": "180" if kicker_txt else "0",
                    "w:after": "280",
                    "w:line": "560",
                    "w:lineRule": "exact",
                },
            )
        )
        h1_ppr.append(make_el("w:ind", {"w:firstLineChars": "0", "w:firstLine": "0"}))
        h1_ppr.append(make_el("w:jc", {"w:val": "center"}))
        sort_children(h1_ppr, PPR_ORDER)

        if not kicker_txt and sub_txt:
            sp = make_el("w:p")
            sppr = make_el("w:pPr")
            sppr.append(make_el("w:keepNext"))
            sppr.append(make_el("w:spacing", {"w:before": "0", "w:after": "200", "w:line": "440", "w:lineRule": "exact"}))
            sppr.append(make_el("w:ind", {"w:firstLineChars": "0", "w:firstLine": "0"}))
            sppr.append(make_el("w:jc", {"w:val": "center"}))
            sort_children(sppr, PPR_ORDER)
            sp.append(sppr)
            sr = make_el("w:r")
            srpr = make_el("w:rPr")
            set_rpr(
                srpr,
                latin_font=f["latin_body"],
                cjk_font=f["cjk_body"],
                sz=sz["subtitle"],
                color=c["ink"],
                bold=False,
                italic=False,
            )
            sr.append(srpr)
            sr.append(make_el("w:t", {"xml:space": "preserve"}, sub_txt))
            sp.append(sr)
            body.insert(h1_idx + 1, sp)

    elif style == "thesis_center":
        # Clean Chinese university thesis centered title without decorative colored rules
        h1_ppr.append(make_el("w:spacing", {"w:before": "100", "w:after": "180", "w:line": "300", "w:lineRule": "auto"}))
        h1_ppr.append(make_el("w:ind", {"w:firstLineChars": "0", "w:firstLine": "0"}))
        h1_ppr.append(make_el("w:jc", {"w:val": "center"}))
        sort_children(h1_ppr, PPR_ORDER)
        sub_txt = t.get("subtitle_text", "")
        if sub_txt:
            sp = make_el("w:p")
            sppr = make_el("w:pPr")
            sppr.append(make_el("w:keepNext"))
            sppr.append(make_el("w:spacing", {"w:before": "0", "w:after": "180", "w:line": "260", "w:lineRule": "auto"}))
            sppr.append(make_el("w:ind", {"w:firstLineChars": "0", "w:firstLine": "0"}))
            sppr.append(make_el("w:jc", {"w:val": "center"}))
            sort_children(sppr, PPR_ORDER)
            sp.append(sppr)
            sr = make_el("w:r")
            srpr = make_el("w:rPr")
            set_rpr(
                srpr,
                latin_font=f["latin_body"],
                cjk_font=f["cjk_body"],
                sz=sz["subtitle"],
                color=c["subtle_text"],
                bold=False,
                italic=False,
            )
            sr.append(srpr)
            sr.append(make_el("w:t", {"xml:space": "preserve"}, sub_txt))
            sp.append(sr)
            body.insert(h1_idx + 1, sp)

    elif style == "journal_center":
        # Pure LaTeX / top Chinese academic journal masthead — sculptural typography, zero clutter
        h1_ppr.append(make_el("w:spacing", {"w:before": "40", "w:after": "65", "w:line": "250", "w:lineRule": "auto"}))
        h1_ppr.append(make_el("w:ind", {"w:firstLineChars": "0", "w:firstLine": "0"}))
        h1_ppr.append(make_el("w:jc", {"w:val": "center"}))
        sort_children(h1_ppr, PPR_ORDER)
        for run in h1.findall("w:r", NS):
            rpr = get_or_create(run, "w:rPr", insert_first=True)
            set_rpr(rpr, char_spacing=12)

        sub_txt = t.get("subtitle_text", "")
        if sub_txt:
            sp = make_el("w:p")
            sppr = make_el("w:pPr")
            sppr.append(make_el("w:keepNext"))
            sppr.append(make_el("w:spacing", {"w:before": "0", "w:after": "165", "w:line": "240", "w:lineRule": "auto"}))
            sppr.append(make_el("w:ind", {"w:firstLineChars": "0", "w:firstLine": "0"}))
            sppr.append(make_el("w:jc", {"w:val": "center"}))
            sort_children(sppr, PPR_ORDER)
            sp.append(sppr)
            sr = make_el("w:r")
            srpr = make_el("w:rPr")
            set_rpr(
                srpr,
                latin_font=f["latin_body"],
                cjk_font=f["cjk_body"],
                sz=sz["subtitle"],
                color=c["muted"],
                bold=False,
                italic=True,
            )
            sr.append(srpr)
            sr.append(make_el("w:t", {"xml:space": "preserve"}, sub_txt))
            sp.append(sr)
            body.insert(h1_idx + 1, sp)

    elif style == "oxbridge_center":
        # Oxford / Princeton editorial monograph masthead with centered short burgundy ornament rule
        kicker_txt = t.get("kicker_text", "")
        if kicker_txt:
            kp = make_el("w:p")
            kppr = make_el("w:pPr")
            kppr.append(make_el("w:keepNext"))
            kppr.append(make_el("w:spacing", {"w:before": "0", "w:after": "55", "w:line": "240", "w:lineRule": "auto"}))
            kppr.append(make_el("w:ind", {"w:firstLineChars": "0", "w:firstLine": "0"}))
            kppr.append(make_el("w:jc", {"w:val": "center"}))
            kp.append(kppr)
            kr = make_el("w:r")
            krpr = make_el("w:rPr")
            set_rpr(
                krpr,
                latin_font=f["latin_body"],
                cjk_font=f["cjk_body"],
                sz=sz["kicker"],
                color=c["accent"],
                bold=True,
                char_spacing=32,
            )
            kr.append(krpr)
            kr.append(make_el("w:t", {"xml:space": "preserve"}, kicker_txt))
            kp.append(kr)
            body.insert(h1_idx, kp)
            h1_idx += 1

        h1_ppr.append(make_el("w:spacing", {"w:before": "0", "w:after": "55", "w:line": "250", "w:lineRule": "auto"}))
        h1_ppr.append(make_el("w:ind", {"w:firstLineChars": "0", "w:firstLine": "0"}))
        h1_ppr.append(make_el("w:jc", {"w:val": "center"}))
        sort_children(h1_ppr, PPR_ORDER)
        for run in h1.findall("w:r", NS):
            rpr = get_or_create(run, "w:rPr", insert_first=True)
            set_rpr(rpr, char_spacing=10)

        insert_pos = h1_idx + 1
        sub_txt = t.get("subtitle_text", "")
        if sub_txt:
            sp = make_el("w:p")
            sppr = make_el("w:pPr")
            sppr.append(make_el("w:keepNext"))
            sppr.append(make_el("w:spacing", {"w:before": "0", "w:after": "70", "w:line": "240", "w:lineRule": "auto"}))
            sppr.append(make_el("w:ind", {"w:firstLineChars": "0", "w:firstLine": "0"}))
            sppr.append(make_el("w:jc", {"w:val": "center"}))
            sort_children(sppr, PPR_ORDER)
            sp.append(sppr)
            sr = make_el("w:r")
            srpr = make_el("w:rPr")
            set_rpr(
                srpr,
                latin_font=f["latin_body"],
                cjk_font=f["cjk_body"],
                sz=sz["subtitle"],
                color=c["muted"],
                bold=False,
                italic=True,
            )
            sr.append(srpr)
            sr.append(make_el("w:t", {"xml:space": "preserve"}, sub_txt))
            sp.append(sr)
            body.insert(insert_pos, sp)
            insert_pos += 1

        # Short centered burgundy editorial divider (~3.6 cm wide)
        side_ind = max(2000, int((content_w - 2050) / 2))
        rp = make_el("w:p")
        rppr = make_el("w:pPr")
        rppr.append(make_el("w:keepNext"))
        pbdr = make_el("w:pBdr")
        set_border_side(pbdr, "bottom", val="single", sz=10, color=c["accent"], space=1)
        rppr.append(pbdr)
        rppr.append(
            make_el("w:spacing", {"w:before": "0", "w:after": "155", "w:line": "40", "w:lineRule": "exact"})
        )
        rppr.append(
            make_el("w:ind", {"w:left": str(side_ind), "w:right": str(side_ind), "w:firstLineChars": "0"})
        )
        sort_children(rppr, PPR_ORDER)
        rp.append(rppr)
        body.insert(insert_pos, rp)

    else:
        # Classic academic_center fallback
        h1_ppr.append(make_el("w:spacing", {"w:before": "0", "w:after": "55", "w:line": "250", "w:lineRule": "auto"}))
        h1_ppr.append(make_el("w:ind", {"w:firstLineChars": "0", "w:firstLine": "0"}))
        h1_ppr.append(make_el("w:jc", {"w:val": "center"}))
        sort_children(h1_ppr, PPR_ORDER)

        sub_txt = t.get("subtitle_text", "")
        if sub_txt:
            sp = make_el("w:p")
            sppr = make_el("w:pPr")
            sppr.append(make_el("w:keepNext"))
            sppr.append(make_el("w:spacing", {"w:before": "0", "w:after": "155", "w:line": "240", "w:lineRule": "auto"}))
            sppr.append(make_el("w:ind", {"w:firstLineChars": "0", "w:firstLine": "0"}))
            sppr.append(make_el("w:jc", {"w:val": "center"}))
            pbdr = make_el("w:pBdr")
            set_border_side(pbdr, "bottom", val="double", sz=4, color=c["accent"], space=8)
            sppr.append(pbdr)
            sort_children(sppr, PPR_ORDER)
            sp.append(sppr)
            sr = make_el("w:r")
            srpr = make_el("w:rPr")
            set_rpr(
                srpr,
                latin_font=f["latin_body"],
                cjk_font=f["cjk_body"],
                sz=sz["subtitle"],
                color=c["muted"],
                bold=False,
                italic=True,
            )
            sr.append(srpr)
            sr.append(make_el("w:t", {"xml:space": "preserve"}, sub_txt))
            sp.append(sr)
            body.insert(h1_idx + 1, sp)


def _is_meta_table(tbl: ET.Element) -> bool:
    rows = tbl.findall("w:tr", NS)
    if len(rows) < 2:
        return False
    first_cells = rows[0].findall("w:tc", NS)
    if len(first_cells) != 2:
        return False
    c0 = "".join(first_cells[0].itertext()).strip()
    c1 = "".join(first_cells[1].itertext()).strip()
    return (c0, c1) in {
        ("项目", "内容"),
        ("字段", "内容"),
        ("基本信息", "内容"),
        ("文档信息", "内容"),
        ("会议信息", "内容"),
        ("报告信息", "内容"),
        ("属性", "内容"),
        ("Item", "Value"),
        ("Field", "Value"),
        ("Key", "Value"),
        ("项目", "说明"),
    }


def _split_dense_parenthetical(cell: ET.Element, theme: dict) -> bool:
    """In dense wide tables (>=6 cols), neatly move trailing `（...）` onto a smaller muted sub-line."""
    paras = cell.findall("w:p", NS)
    if len(paras) != 1:
        return False
    p = paras[0]
    full_txt = "".join(p.itertext()).strip()
    if _visual_width(full_txt) < 12.5:
        return False

    f = theme["fonts"]
    c = theme["colors"]
    sz_main = theme["sizes_half_pt"]["dense_table"]
    sz_sub = theme["sizes_half_pt"]["dense_sub"]

    if cell.find(".//m:oMath", NS) is not None:
        children = list(p)
        for idx, ch in enumerate(children):
            if ch.tag == qn("w:r"):
                t_el = ch.find("w:t", NS)
                if t_el is not None and t_el.text and ("（" in t_el.text or "(" in t_el.text):
                    pos = t_el.text.find("（")
                    if pos < 0:
                        pos = t_el.text.find("(")
                    prefix = t_el.text[:pos].rstrip()
                    rest = t_el.text[pos:]
                    if prefix and idx < len(children) - 1:
                        t_el.text = prefix
                        t_el.set(qn("xml:space"), "preserve")
                        rpr = get_or_create(ch, "w:rPr", insert_first=True)
                        set_rpr(rpr, latin_font=f["latin_body"], cjk_font=f["cjk_body"], sz=sz_main, color=c["ink"])

                        r_br = make_el("w:r")
                        r_br.append(make_el("w:br"))
                        p.insert(idx + 1, r_br)

                        r_open = make_el("w:r")
                        r_open_pr = make_el("w:rPr")
                        set_rpr(
                            r_open_pr,
                            latin_font=f["latin_body"],
                            cjk_font=f["cjk_body"],
                            sz=sz_sub,
                            color=c["muted"],
                        )
                        r_open.append(r_open_pr)
                        r_open.append(make_el("w:t", {"xml:space": "preserve"}, rest))
                        p.insert(idx + 2, r_open)

                        for after_ch in list(p)[idx + 3 :]:
                            if after_ch.tag == qn("w:r"):
                                arpr = get_or_create(after_ch, "w:rPr", insert_first=True)
                                set_rpr(
                                    arpr,
                                    latin_font=f["latin_body"],
                                    cjk_font=f["cjk_body"],
                                    sz=sz_sub,
                                    color=c["muted"],
                                )
                        return True
        return False

    m = re.match(r"^(.+?)([（(][^（）()]{3,}[）)])$", full_txt)
    if not m:
        return False
    main_part = m.group(1).strip()
    sub_part = m.group(2).strip()

    has_bold = False
    for r in p.findall("w:r", NS):
        rpr = r.find("w:rPr", NS)
        if rpr is not None:
            b = rpr.find("w:b", NS)
            if b is not None and b.get(qn("w:val"), "1") != "0":
                has_bold = True
                break

    ppr = p.find("w:pPr", NS)
    for child in list(p):
        if child is not ppr:
            p.remove(child)

    r1 = make_el("w:r")
    r1pr = make_el("w:rPr")
    set_rpr(
        r1pr,
        latin_font=f["latin_body"],
        cjk_font=f["cjk_body"],
        sz=sz_main,
        color=c["heading"] if has_bold else c["ink"],
        bold=has_bold,
    )
    r1.append(r1pr)
    r1.append(make_el("w:t", {"xml:space": "preserve"}, main_part))
    p.append(r1)

    r_br = make_el("w:r")
    r_br.append(make_el("w:br"))
    p.append(r_br)

    r2 = make_el("w:r")
    r2pr = make_el("w:rPr")
    set_rpr(
        r2pr,
        latin_font=f["latin_body"],
        cjk_font=f["cjk_body"],
        sz=sz_sub,
        color=c["muted"],
        bold=False,
    )
    r2.append(r2pr)
    r2.append(make_el("w:t", {"xml:space": "preserve"}, sub_part))
    p.append(r2)
    return True


def _cell_max_line_width(cell: ET.Element) -> float:
    lines: List[str] = []
    for p in cell.findall("w:p", NS):
        buf: List[str] = []
        for node in p.iter():
            if node.tag == qn("w:br"):
                lines.append("".join(buf))
                buf = []
            elif node.tag in (qn("w:t"), qn("m:t")) and node.text:
                buf.append(node.text)
        lines.append("".join(buf))
    if not lines:
        return 4.0
    return max((_visual_width(line.strip()) for line in lines), default=4.0)


def _is_numeric_cell(text: str) -> bool:
    s = text.strip()
    if not s:
        return False
    s_clean = re.sub(r"[†‡*]", "", s)
    s_clean = re.sub(r"[（(][^）)]*[）)]", "", s_clean).strip()
    if not s_clean:
        return False
    return bool(re.match(r"^[+\-−]?\d[\d.,]*(\s*(%|×|ms|s|GiB|MiB|MB|GB|点|x))?$", s_clean))


def _compute_col_widths(
    rows: List[ET.Element], ncols: int, table_w: int, is_dense: bool, cell_sz: int
) -> List[int]:
    header_cells = rows[0].findall("w:tc", NS)
    data_rows = rows[1:] if len(rows) > 1 else rows
    unit_dxa = cell_sz * 5.8
    pad_dxa = 150 if is_dense else 230

    min_widths: List[int] = []
    ideal_widths: List[int] = []

    for col in range(ncols):
        hdr_txt = "".join(header_cells[col].itertext()).strip() if col < len(header_cells) else ""
        hdr_w = _visual_width(hdr_txt)
        data_widths = []
        for r in data_rows:
            tcs = r.findall("w:tc", NS)
            if col < len(tcs):
                data_widths.append(_cell_max_line_width(tcs[col]))
        mx = max(data_widths, default=4.0)
        p85 = sorted(data_widths)[min(len(data_widths) - 1, int(len(data_widths) * 0.85))] if data_widths else 4.0

        if mx <= 16.5 and not (ncols <= 3 and col == ncols - 1):
            hdr_floor = hdr_w + 0.6 if hdr_w <= 11.2 else min(hdr_w * 0.62, 14.5)
            needed_units = max(mx + 0.9, hdr_floor)
            if mx <= 3.5 and hdr_w <= 8.5:
                min_w = max(560, int(round(max(mx + 1.4, hdr_w * 0.68) * unit_dxa + pad_dxa)))
                ideal_w = min_w + 60
            else:
                min_w = int(round(needed_units * unit_dxa + pad_dxa))
                ideal_w = int(round(max(needed_units, hdr_w * 0.68) * unit_dxa + pad_dxa))
        else:
            if is_dense and col == 0:
                sub_unit = max(12, cell_sz - 2) * 5.6
                min_w = int(round(mx * sub_unit + pad_dxa + 60))
                ideal_w = min_w + 100
            else:
                min_w = int(round(max(12.0, hdr_w * 0.52) * unit_dxa + pad_dxa))
                ideal_w = int(round(max(hdr_w * 0.6, 0.55 * p85 + 0.45 * mx) * unit_dxa + pad_dxa))

        min_widths.append(min_w)
        ideal_widths.append(max(min_w, ideal_w))

    total_min = sum(min_widths)
    if total_min <= table_w:
        extra = table_w - total_min
        gaps = [max(1, ideal_widths[i] - min_widths[i]) for i in range(ncols)]
        total_gap = sum(gaps)
        widths = [min_widths[i] + int(round(extra * gaps[i] / total_gap)) for i in range(ncols)]
    else:
        widths = [max(440, int(round(table_w * min_widths[i] / total_min))) for i in range(ncols)]

    diff = table_w - sum(widths)
    widest_idx = max(range(ncols), key=lambda k: widths[k])
    widths[widest_idx] += diff
    return widths


def _style_meta_table(tbl: ET.Element, theme: dict, content_w: int) -> None:
    f = theme["fonts"]
    c = theme["colors"]
    sz = theme["sizes_half_pt"]
    t = theme["typography"]
    meta_style = t.get("meta_style", "default")
    is_modern = t["table_style"] in ("modern_tinted", "business_clean")

    rows = tbl.findall("w:tr", NS)
    if not rows:
        return
    # Strip synthetic 2-column header row ("项目 | 内容", etc.) or completely blank Markdown header row
    first_cells = rows[0].findall("w:tc", NS)
    if _is_meta_table(tbl) or (len(rows) >= 2 and all("".join(tc.itertext()).strip() == "" for tc in first_cells)):
        tbl.remove(rows[0])
        rows = tbl.findall("w:tr", NS)
    if not rows:
        return

    ncols = max(len(r.findall("w:tc", NS)) for r in rows)
    is_colophon = meta_style in ("colophon_minimal", "colophon_ivory", "colophon_editorial")
    is_card = meta_style in ("business_card", "briefing_strip")
    if ncols == 4:
        lbl_w = max(1400, int(content_w * 0.16))
        val_w = (content_w - 2 * lbl_w) // 2
        widths = [lbl_w, val_w, lbl_w, content_w - 2 * lbl_w - val_w]
    elif ncols == 2:
        col0_w = max(2200, int(content_w * (0.24 if is_card else 0.27)))
        widths = [col0_w, content_w - col0_w]
    else:
        eq = content_w // max(1, ncols)
        widths = [eq] * ncols
        widths[-1] += content_w - sum(widths)

    tblpr = get_or_create(tbl, "w:tblPr", insert_first=True)
    remove_children(tblpr, ["w:tblStyle", "w:tblW", "w:jc", "w:tblBorders", "w:tblLayout", "w:tblCellMar", "w:tblLook"])
    tblpr.append(make_el("w:tblW", {"w:w": str(content_w), "w:type": "dxa"}))
    tblpr.append(make_el("w:jc", {"w:val": "center"}))

    tbdr = make_el("w:tblBorders")
    if meta_style == "colophon_minimal":
        set_border_side(tbdr, "top", val="single", sz=4, color="CBD5E1")
        set_border_side(tbdr, "bottom", val="single", sz=4, color="CBD5E1")
        set_border_side(tbdr, "insideH", val="none")
    elif meta_style == "colophon_ivory":
        set_border_side(tbdr, "top", val="single", sz=6, color="D8CFC2")
        set_border_side(tbdr, "bottom", val="single", sz=6, color="D8CFC2")
        set_border_side(tbdr, "insideH", val="none")
    elif meta_style == "colophon_editorial":
        set_border_side(tbdr, "top", val="none")
        set_border_side(tbdr, "bottom", val="single", sz=4, color=c["table_rule_light"])
        set_border_side(tbdr, "insideH", val="single", sz=4, color=c["table_rule_light"])
    elif meta_style == "business_card":
        set_border_side(tbdr, "top", val="single", sz=4, color=c["table_rule_mid"])
        set_border_side(tbdr, "bottom", val="single", sz=4, color=c["table_rule_mid"])
        set_border_side(tbdr, "insideH", val="single", sz=4, color=c["table_rule_light"])
    elif meta_style == "briefing_strip":
        set_border_side(tbdr, "top", val="single", sz=4, color=c["table_rule_light"])
        set_border_side(tbdr, "bottom", val="single", sz=4, color=c["table_rule_light"])
        set_border_side(tbdr, "insideH", val="single", sz=4, color=c["table_rule_light"])
    else:
        set_border_side(tbdr, "top", val="single", sz=10 if is_modern else 12, color=c["table_rule_strong"])
        set_border_side(tbdr, "bottom", val="single", sz=10 if is_modern else 12, color=c["table_rule_strong"])
        set_border_side(tbdr, "insideH", val="single", sz=4, color=c["table_rule_light"])

    set_border_side(tbdr, "left", val="none")
    set_border_side(tbdr, "right", val="none")
    set_border_side(tbdr, "insideV", val="none")
    tblpr.append(tbdr)
    tblpr.append(make_el("w:tblLayout", {"w:type": "fixed"}))
    tblpr.append(
        make_el(
            "w:tblLook",
            {
                "w:val": "0000",
                "w:firstRow": "0",
                "w:lastRow": "0",
                "w:firstColumn": "0",
                "w:lastColumn": "0",
                "w:noHBand": "1",
                "w:noVBand": "1",
            },
        )
    )
    sort_children(tblpr, TBLPR_ORDER)

    remove_children(tbl, ["w:tblGrid"])
    tgrid = make_el("w:tblGrid")
    for w in widths:
        tgrid.append(make_el("w:gridCol", {"w:w": str(w)}))
    tbl.insert(1, tgrid)

    for r_idx, tr in enumerate(rows):
        is_first = r_idx == 0
        is_last = r_idx == len(rows) - 1
        trpr = get_or_create(tr, "w:trPr", insert_first=True)
        remove_children(trpr, ["w:tblHeader"])
        get_or_create(trpr, "w:cantSplit")
        sort_children(trpr, TRPR_ORDER)

        for c_idx, tc in enumerate(tr.findall("w:tc", NS)):
            is_label_col = (c_idx % 2 == 0) if ncols in (2, 4) else (c_idx == 0)
            tcpr = get_or_create(tc, "w:tcPr", insert_first=True)
            remove_children(tcpr, ["w:tcW", "w:tcBorders", "w:shd", "w:tcMar", "w:vAlign"])
            w_val = widths[c_idx] if c_idx < len(widths) else widths[-1]
            tcpr.append(make_el("w:tcW", {"w:w": str(w_val), "w:type": "dxa"}))

            if meta_style == "colophon_minimal":
                pass
            elif meta_style in ("colophon_ivory", "colophon_editorial"):
                tcpr.append(make_el("w:shd", {"w:val": "clear", "w:color": "auto", "w:fill": c["meta_bg"]}))
            elif is_card:
                fill_c = c["meta_label_bg"] if is_label_col else c["meta_bg"]
                if fill_c.upper() != "FFFFFF":
                    tcpr.append(make_el("w:shd", {"w:val": "clear", "w:color": "auto", "w:fill": fill_c}))
            else:
                if is_label_col and c["meta_label_bg"].upper() != "FFFFFF":
                    tcpr.append(make_el("w:shd", {"w:val": "clear", "w:color": "auto", "w:fill": c["meta_label_bg"]}))
                elif is_modern and c["meta_bg"].upper() != "FFFFFF":
                    tcpr.append(make_el("w:shd", {"w:val": "clear", "w:color": "auto", "w:fill": c["meta_bg"]}))

            if meta_style in ("colophon_minimal", "colophon_ivory"):
                top_m = 105 if is_first else 52
                bot_m = 105 if is_last else 52
                left_m = 80 if is_label_col else 150
                right_m = 110 if is_label_col else 80
                _set_cell_margins(tcpr, top_m, bot_m, left_m, right_m)
                tcpr.append(make_el("w:vAlign", {"w:val": "top"}))
            elif meta_style == "briefing_strip":
                _set_cell_margins(tcpr, 58, 58, 100, 100)
                tcpr.append(make_el("w:vAlign", {"w:val": "center"}))
            elif meta_style in ("colophon_editorial", "business_card"):
                _set_cell_margins(tcpr, 75, 75, 120, 110)
                tcpr.append(make_el("w:vAlign", {"w:val": "center"}))
            else:
                _set_cell_margins(tcpr, 92, 92, 130, 120)
                tcpr.append(make_el("w:vAlign", {"w:val": "center"}))
            sort_children(tcpr, TCPR_ORDER)

            label_jc = "right" if meta_style in ("colophon_minimal", "colophon_ivory") else "left"
            for p in tc.findall("w:p", NS):
                ppr = get_or_create(p, "w:pPr", insert_first=True)
                remove_children(ppr, ["w:spacing", "w:ind", "w:jc"])
                ppr.append(make_el("w:spacing", {"w:before": "0", "w:after": "0", "w:line": "285", "w:lineRule": "auto"}))
                ppr.append(make_el("w:ind", {"w:firstLineChars": "0", "w:firstLine": "0"}))
                ppr.append(make_el("w:jc", {"w:val": label_jc if is_label_col else "left"}))
                get_or_create(ppr, "w:kinsoku")
                get_or_create(ppr, "w:autoSpaceDE")
                get_or_create(ppr, "w:autoSpaceDN")
                sort_children(ppr, PPR_ORDER)

                for run in p.findall("w:r", NS):
                    rpr = get_or_create(run, "w:rPr", insert_first=True)
                    if is_label_col:
                        if meta_style in ("colophon_minimal", "colophon_ivory"):
                            set_rpr(
                                rpr,
                                latin_font=f["latin_body"],
                                cjk_font=f["cjk_body"],
                                sz=sz["meta_label"],
                                color=c["muted"],
                                bold=False,
                            )
                        else:
                            set_rpr(
                                rpr,
                                latin_font=f["latin_heading"],
                                cjk_font=f["cjk_heading"],
                                sz=sz["meta_label"],
                                color=c["subtle_text"] if is_modern or is_card or meta_style == "colophon_editorial" else c["heading"],
                                bold=True,
                            )
                    else:
                        highlight_title = r_idx == 0 and ncols == 2 and not is_card
                        title_color = c["heading"] if meta_style == "colophon_minimal" else c["accent"]
                        set_rpr(
                            rpr,
                            latin_font=f["latin_heading"] if highlight_title else f["latin_body"],
                            cjk_font=f["cjk_heading"] if highlight_title else f["cjk_body"],
                            sz=sz["meta_value"] + (2 if highlight_title and is_colophon else (1 if highlight_title else 0)),
                            color=title_color if highlight_title else c["ink"],
                            bold=True if highlight_title else None,
                        )


def _style_data_table(
    tbl: ET.Element,
    theme: dict,
    content_w: int,
    table_override: Optional[Dict[str, str]] = None,
) -> bool:
    """Style a data or schedule table. Returns True if treated as dense wide table (>=6 cols)."""
    rows = tbl.findall("w:tr", NS)
    if not rows:
        return False
    ncols = max(len(r.findall("w:tc", NS)) for r in rows)
    is_dense = ncols >= 6
    ov = table_override or {}

    f = theme["fonts"]
    c = theme["colors"]
    sz = theme["sizes_half_pt"]
    t = theme["typography"]
    tbl_cfg = theme.get("table", {})

    eff_style = ov.get("style", t.get("table_style", "booktabs")).lower()
    allow_bleed = parse_bool(ov["bleed"]) if "bleed" in ov else True
    bleed = theme["page"].get("wide_bleed_dxa", 0) if (is_dense and allow_bleed) else 0
    table_w = content_w + 2 * bleed

    is_modern = eff_style == "modern_tinted"
    is_business = eff_style == "business_clean"
    is_grid = eff_style == "grid"
    is_minimal = eff_style == "minimal_rows"
    cell_sz = sz["dense_table"] if is_dense else sz["table"]
    hdr_bg = parse_color(ov["header-bg"]) if "header-bg" in ov else c["table_header_bg"]
    hdr_bold = bool(tbl_cfg.get("header_bold", True))
    use_zebra = is_modern or is_business or bool(tbl_cfg.get("zebra", False))

    split_cells: Set[ET.Element] = set()
    if is_dense:
        for tr in rows[1:]:
            for tc in tr.findall("w:tc", NS):
                if _split_dense_parenthetical(tc, theme):
                    split_cells.add(tc)

    col_align: List[str] = []
    for col in range(ncols):
        pandoc_jc = None
        if len(rows) > 1:
            tcs = rows[1].findall("w:tc", NS)
            if col < len(tcs):
                jc_el = tcs[col].find("./w:p/w:pPr/w:jc", NS)
                if jc_el is not None:
                    pandoc_jc = jc_el.get(qn("w:val"))
        col_texts = []
        for r in rows[1:]:
            tcs = r.findall("w:tc", NS)
            if col < len(tcs):
                col_texts.append("".join(tcs[col].itertext()).strip())
        num_ratio = sum(1 for s in col_texts if _is_numeric_cell(s)) / max(1, len(col_texts))
        max_len = max((_visual_width(s) for s in col_texts), default=0)

        if max_len <= 4.5 and num_ratio >= 0.6:
            col_align.append("center")
        elif num_ratio >= 0.7 or pandoc_jc == "right":
            col_align.append("right")
        elif ncols <= 3 and col <= 1 and max_len <= 12.0:
            col_align.append("center")
        elif col == 1 and max_len <= 11.0 and ncols >= 4:
            col_align.append("center")
        else:
            col_align.append("left")

    if "widths" in ov:
        raw_parts = [float(x.strip().rstrip("%")) for x in ov["widths"].split(",") if x.strip()]
        if len(raw_parts) == ncols and sum(raw_parts) > 0:
            total_p = sum(raw_parts)
            widths = [max(400, int(round(table_w * (v / total_p)))) for v in raw_parts]
            widths[-1] += table_w - sum(widths)
        else:
            widths = _compute_col_widths(rows, ncols, table_w, is_dense=is_dense, cell_sz=cell_sz)
    else:
        widths = _compute_col_widths(rows, ncols, table_w, is_dense=is_dense, cell_sz=cell_sz)

    tblpr = get_or_create(tbl, "w:tblPr", insert_first=True)
    remove_children(tblpr, ["w:tblW", "w:jc", "w:tblBorders", "w:tblLayout", "w:tblCellMar", "w:tblLook", "w:tblInd"])
    tblpr.append(make_el("w:tblW", {"w:w": str(table_w), "w:type": "dxa"}))
    tblpr.append(make_el("w:jc", {"w:val": ov.get("align", "center")}))
    tbdr = make_el("w:tblBorders")
    if is_grid:
        bdr_c = c["table_rule_mid"]
        set_border_side(tbdr, "top", val="single", sz=6, color=c["table_rule_strong"])
        set_border_side(tbdr, "bottom", val="single", sz=6, color=c["table_rule_strong"])
        set_border_side(tbdr, "left", val="single", sz=4, color=bdr_c)
        set_border_side(tbdr, "right", val="single", sz=4, color=bdr_c)
        set_border_side(tbdr, "insideH", val="single", sz=4, color=c["table_rule_light"])
        set_border_side(tbdr, "insideV", val="single", sz=4, color=c["table_rule_light"])
    elif is_minimal:
        set_border_side(tbdr, "top", val="single", sz=4, color=c["table_rule_mid"])
        set_border_side(tbdr, "bottom", val="single", sz=4, color=c["table_rule_mid"])
        set_border_side(tbdr, "insideH", val="single", sz=4, color=c["table_rule_light"])
        set_border_side(tbdr, "left", val="none")
        set_border_side(tbdr, "right", val="none")
        set_border_side(tbdr, "insideV", val="none")
    else:
        set_border_side(tbdr, "top", val="single", sz=10 if eff_style == "booktabs" else 12, color=c["table_rule_strong"])
        set_border_side(tbdr, "bottom", val="single", sz=10 if eff_style == "booktabs" else 12, color=c["table_rule_strong"])
        set_border_side(tbdr, "insideH", val="single", sz=4, color=c["table_rule_light"])
        set_border_side(tbdr, "left", val="none")
        set_border_side(tbdr, "right", val="none")
        set_border_side(tbdr, "insideV", val="none")
    tblpr.append(tbdr)
    tblpr.append(make_el("w:tblLayout", {"w:type": "fixed"}))
    sort_children(tblpr, TBLPR_ORDER)

    remove_children(tbl, ["w:tblGrid"])
    tgrid = make_el("w:tblGrid")
    for w in widths:
        tgrid.append(make_el("w:gridCol", {"w:w": str(w)}))
    tbl.insert(1, tgrid)

    pad_tb = 90 if is_business else 78
    pad_lr = 115 if (is_business and not is_dense) else (68 if is_dense else 100)

    for r_idx, tr in enumerate(rows):
        is_hdr = r_idx == 0
        trpr = get_or_create(tr, "w:trPr", insert_first=True)
        get_or_create(trpr, "w:cantSplit")
        if is_hdr:
            get_or_create(trpr, "w:tblHeader")
        sort_children(trpr, TRPR_ORDER)

        for c_idx, tc in enumerate(tr.findall("w:tc", NS)):
            tcpr = get_or_create(tc, "w:tcPr", insert_first=True)
            remove_children(tcpr, ["w:tcW", "w:tcBorders", "w:shd", "w:tcMar", "w:vAlign"])
            w_val = widths[c_idx] if c_idx < len(widths) else 1000
            tcpr.append(make_el("w:tcW", {"w:w": str(w_val), "w:type": "dxa"}))

            if is_hdr:
                tcbdr = make_el("w:tcBorders")
                set_border_side(tcbdr, "bottom", val="single", sz=6, color=c["table_rule_mid"])
                tcpr.append(tcbdr)
                if hdr_bg.upper() != "FFFFFF":
                    tcpr.append(make_el("w:shd", {"w:val": "clear", "w:color": "auto", "w:fill": hdr_bg}))
            elif use_zebra and r_idx % 2 == 0 and c["table_zebra_bg"].upper() != "FFFFFF":
                tcpr.append(make_el("w:shd", {"w:val": "clear", "w:color": "auto", "w:fill": c["table_zebra_bg"]}))

            _set_cell_margins(tcpr, pad_tb + (22 if is_hdr else 0), pad_tb + (22 if is_hdr else 0), pad_lr, pad_lr)
            tcpr.append(make_el("w:vAlign", {"w:val": "center"}))
            sort_children(tcpr, TCPR_ORDER)

            align = col_align[c_idx] if c_idx < len(col_align) else "left"
            if is_hdr and align == "left" and ncols >= 5:
                hdr_align = "left"
            elif is_hdr:
                hdr_align = align if align in ("right", "center") else "left"
            else:
                hdr_align = align

            for p in tc.findall("w:p", NS):
                ppr = get_or_create(p, "w:pPr", insert_first=True)
                remove_children(ppr, ["w:spacing", "w:ind", "w:jc"])
                ppr.append(
                    make_el(
                        "w:spacing",
                        {
                            "w:before": "0",
                            "w:after": "0",
                            "w:line": "262" if is_dense else "270",
                            "w:lineRule": "auto",
                        },
                    )
                )
                ppr.append(make_el("w:ind", {"w:firstLineChars": "0", "w:firstLine": "0"}))
                ppr.append(make_el("w:jc", {"w:val": hdr_align}))
                if is_hdr:
                    get_or_create(ppr, "w:keepNext")
                get_or_create(ppr, "w:kinsoku")
                get_or_create(ppr, "w:autoSpaceDE")
                get_or_create(ppr, "w:autoSpaceDN")
                sort_children(ppr, PPR_ORDER)

                if tc in split_cells:
                    continue

                for run in p.findall("w:r", NS):
                    rpr = get_or_create(run, "w:rPr", insert_first=True)
                    rstyle = rpr.find("w:rStyle", NS)
                    if rstyle is not None and rstyle.get(qn("w:val")) == "VerbatimChar":
                        set_rpr(rpr, sz=max(14, cell_sz - 1))
                        continue
                    if is_hdr:
                        set_rpr(
                            rpr,
                            latin_font=f["latin_heading"],
                            cjk_font=f["cjk_heading"],
                            sz=cell_sz,
                            color=c["table_header_text"],
                            bold=hdr_bold,
                        )
                    else:
                        set_rpr(
                            rpr,
                            latin_font=f["latin_body"],
                            cjk_font=f["cjk_body"],
                            sz=cell_sz,
                            color=c["ink"],
                        )

    return is_dense


def _bold_caption_prefix(p: ET.Element, theme: dict, pattern: str) -> None:
    """Style caption so ONLY '表 X' / '图 X' is bold and caption text is crisp regular weight."""
    f = theme["fonts"]
    c = theme["colors"]
    sz_cap = theme["sizes_half_pt"]["caption"]
    runs = p.findall("w:r", NS)
    if not runs:
        return
    first_t = runs[0].find("w:t", NS)
    if first_t is None or not first_t.text:
        return
    m = re.match(pattern, first_t.text)
    if not m:
        return
    label, rest = m.group(1), m.group(2)
    first_t.text = label
    first_t.set(qn("xml:space"), "preserve")
    rpr0 = get_or_create(runs[0], "w:rPr", insert_first=True)
    set_rpr(
        rpr0,
        latin_font=f["latin_heading"],
        cjk_font=f["cjk_heading"],
        sz=sz_cap,
        color=c["heading"],
        bold=True,
    )
    if rest:
        r_rest = copy.deepcopy(runs[0])
        r_rest.find("w:t", NS).text = "  " + rest.lstrip()
        r_rest.find("w:t", NS).set(qn("xml:space"), "preserve")
        rpr_r = get_or_create(r_rest, "w:rPr", insert_first=True)
        set_rpr(
            rpr_r,
            latin_font=f["latin_heading"],
            cjk_font=f["cjk_heading"],
            sz=sz_cap,
            color=c["subtle_text"],
            bold=False,
        )
        p.insert(list(p).index(runs[0]) + 1, r_rest)
    # Ensure subsequent runs in the caption are regular weight
    start_idx = list(p).index(runs[0]) + (2 if rest else 1)
    for ch in list(p)[start_idx:]:
        if ch.tag == qn("w:r"):
            rpr_c = get_or_create(ch, "w:rPr", insert_first=True)
            set_rpr(
                rpr_c,
                latin_font=f["latin_heading"],
                cjk_font=f["cjk_heading"],
                sz=sz_cap,
                color=c["subtle_text"],
                bold=False,
            )


def _apply_threeparttable(
    body: ET.Element, theme: dict, dense_tables: Set[ET.Element]
) -> Set[ET.Element]:
    """Split long parenthetical conditions from TableCaption into authentic 8pt table footnotes below the table."""
    note_paras: Set[ET.Element] = set()
    if not theme["typography"].get("threeparttable", False):
        return note_paras

    f = theme["fonts"]
    c = theme["colors"]
    sz_note = theme["sizes_half_pt"].get("table_note", 16)
    bleed = theme["page"].get("wide_bleed_dxa", 0)

    children = list(body)
    inserts: List[Tuple[ET.Element, ET.Element]] = []  # (after_tbl, note_p)

    for idx, el in enumerate(children):
        if el.tag != qn("w:p"):
            continue
        st = _p_style(el)
        if st == "ImageCaption":
            _bold_caption_prefix(el, theme, r"^((?:图|Figure|Fig\.)\s*\d+(?:\.\d+)?[:：.]?)\s*(.*)$")
            continue
        if st != "TableCaption":
            continue

        # Locate the associated table right after this caption
        tbl = None
        for nxt in children[idx + 1 : idx + 3]:
            if nxt.tag == qn("w:tbl"):
                tbl = nxt
                break

        # Detect trailing parenthetical block in caption (e.g., "（RTX 4090，...）")
        # Find the first run containing "（" where the full caption ends with "）"
        full_txt = _p_text(el)
        if tbl is not None and full_txt.endswith("）") and "（" in full_txt:
            el_children = list(el)
            split_idx = None
            split_pos = None
            for ci, ch in enumerate(el_children):
                if ch.tag == qn("w:r"):
                    t_el = ch.find("w:t", NS)
                    if t_el is not None and t_el.text and "（" in t_el.text:
                        pos = t_el.text.find("（")
                        # Check remaining length >= 10 chars so tiny titles like "(A)" don't split
                        tail_preview = t_el.text[pos:] + "".join(
                            "".join(x.itertext()) for x in el_children[ci + 1 :]
                        )
                        if len(tail_preview.strip()) >= 12:
                            split_idx = ci
                            split_pos = pos
                            break

            if split_idx is not None and split_pos is not None:
                # Extract note elements
                split_run = el_children[split_idx]
                split_t = split_run.find("w:t", NS)
                before_txt = split_t.text[:split_pos].rstrip()
                after_txt = split_t.text[split_pos + 1 :]  # drop opening "（"

                moved_nodes: List[ET.Element] = []
                if after_txt:
                    nr = copy.deepcopy(split_run)
                    nr.find("w:t", NS).text = after_txt
                    nr.find("w:t", NS).set(qn("xml:space"), "preserve")
                    moved_nodes.append(nr)
                for tail_el in el_children[split_idx + 1 :]:
                    el.remove(tail_el)
                    moved_nodes.append(tail_el)

                if before_txt:
                    split_t.text = before_txt
                    split_t.set(qn("xml:space"), "preserve")
                else:
                    el.remove(split_run)

                # Strip trailing closing "）" from last moved text run
                for rev in reversed(moved_nodes):
                    if rev.tag == qn("w:r"):
                        rt = rev.find("w:t", NS)
                        if rt is not None and rt.text and rt.text.rstrip().endswith("）"):
                            rt.text = rt.text.rstrip()[:-1]
                            rt.set(qn("xml:space"), "preserve")
                            break

                # Build clean 8pt muted table footnote right below the table
                note_p = make_el("w:p")
                nppr = make_el("w:pPr")
                nppr.append(
                    make_el(
                        "w:spacing",
                        {"w:before": "55", "w:after": "140", "w:line": "265", "w:lineRule": "auto"},
                    )
                )
                neg = -bleed if tbl in dense_tables else 0
                nppr.append(
                    make_el(
                        "w:ind",
                        {
                            "w:left": str(neg),
                            "w:right": str(neg),
                            "w:firstLineChars": "0",
                            "w:firstLine": "0",
                        },
                    )
                )
                nppr.append(make_el("w:jc", {"w:val": "both"}))
                get_or_create(nppr, "w:kinsoku")
                get_or_create(nppr, "w:autoSpaceDE")
                get_or_create(nppr, "w:autoSpaceDN")
                sort_children(nppr, PPR_ORDER)
                note_p.append(nppr)

                # Leading "注：" label
                lbl_r = make_el("w:r")
                lbl_rpr = make_el("w:rPr")
                set_rpr(
                    lbl_rpr,
                    latin_font=f["latin_body"],
                    cjk_font=f["cjk_body"],
                    sz=sz_note,
                    color=c["subtle_text"],
                    bold=True,
                )
                lbl_r.append(lbl_rpr)
                lbl_r.append(make_el("w:t", {"xml:space": "preserve"}, "注："))
                note_p.append(lbl_r)

                for mn in moved_nodes:
                    if mn.tag == qn("w:r"):
                        mrpr = get_or_create(mn, "w:rPr", insert_first=True)
                        set_rpr(
                            mrpr,
                            latin_font=f["latin_body"],
                            cjk_font=f["cjk_body"],
                            sz=sz_note,
                            color=c["muted"],
                            bold=False,
                        )
                    note_p.append(mn)

                inserts.append((tbl, note_p))
                note_paras.add(note_p)

        _bold_caption_prefix(el, theme, r"^((?:表|Table)\s*\d+(?:\.\d+)?[:：.]?)\s*(.*)$")

    for tbl, note_p in inserts:
        body_list = list(body)
        if tbl in body_list:
            body.insert(body_list.index(tbl) + 1, note_p)

    return note_paras


def _apply_math_rpr(target_parent: ET.Element, math_font: str, sz: int, color: str, is_ctrl_pr: bool = False) -> None:
    if is_ctrl_pr:
        ctrl = target_parent.find("m:ctrlPr", NS)
        if ctrl is None:
            ctrl = make_el("m:ctrlPr")
            target_parent.append(ctrl)
        rpr = get_or_create(ctrl, "w:rPr")
        set_rpr(rpr, latin_font=math_font, cjk_font=math_font, sz=sz, color=color)
        return

    rpr = target_parent.find("w:rPr", NS)
    if rpr is None:
        rpr = make_el("w:rPr")
        mrpr = target_parent.find("m:rPr", NS)
        insert_pos = 1 if (mrpr is not None and list(target_parent)[0] is mrpr) else 0
        target_parent.insert(insert_pos, rpr)
    set_rpr(rpr, latin_font=math_font, cjk_font=math_font, sz=sz, color=color)


def _normalize_omml_tree(node: ET.Element, math_font: str, sz: int, color: str) -> None:
    ctrl_holders = {
        qn("m:dPr"),
        qn("m:fPr"),
        qn("m:sSubPr"),
        qn("m:sSupPr"),
        qn("m:sSubSupPr"),
        qn("m:radPr"),
        qn("m:naryPr"),
        qn("m:accPr"),
        qn("m:barPr"),
        qn("m:limLowPr"),
        qn("m:limUppPr"),
    }
    for el in node.iter():
        if el.tag == qn("m:r"):
            _apply_math_rpr(el, math_font, sz, color, is_ctrl_pr=False)
        elif el.tag in ctrl_holders:
            _apply_math_rpr(el, math_font, sz, color, is_ctrl_pr=True)


def _normalize_all_math(
    body: ET.Element,
    theme: dict,
    callout_tables: Set[ET.Element],
    dense_tables: Set[ET.Element],
    meta_tables: Set[ET.Element],
    note_paras: Set[ET.Element],
) -> None:
    math_font = theme["fonts"]["math"]
    sz = theme["sizes_half_pt"]
    c = theme["colors"]

    for child in body:
        if child.tag == qn("w:p"):
            st = _p_style(child)
            if child in note_paras:
                m_sz, m_col = sz.get("table_note", 16), c["muted"]
            elif st in ("TableCaption", "ImageCaption"):
                m_sz, m_col = sz["caption"], c["heading"]
            elif st == "Compact":
                m_sz, m_col = sz["list"], c["ink"]
            else:
                m_sz, m_col = sz["body"], c["ink"]
            for om in child.findall(".//m:oMath", NS):
                _normalize_omml_tree(om, math_font, m_sz, m_col)
        elif child.tag == qn("w:tbl"):
            if child in callout_tables:
                m_sz, m_col = sz["callout"], c["ink"]
            elif child in dense_tables:
                m_sz, m_col = sz["dense_table"], c["ink"]
            elif child in meta_tables:
                m_sz, m_col = sz["meta_value"], c["ink"]
            else:
                m_sz, m_col = sz["table"], c["ink"]
            for om in child.findall(".//m:oMath", NS):
                _normalize_omml_tree(om, math_font, m_sz, m_col)


def _polish_images_and_flow(body: ET.Element, theme: dict, content_w: int) -> None:
    bleed = theme["page"].get("wide_bleed_dxa", 0)
    fig_w = content_w + 2 * bleed
    target_cx = int(fig_w * 0.98 * EMU_PER_DXA)
    children = list(body)
    h2_style = theme["typography"].get("h2_style", "")

    for idx, el in enumerate(children):
        if el.tag != qn("w:p"):
            continue

        drawings = el.findall(".//w:drawing", NS)
        if drawings:
            for drw in drawings:
                ext = drw.find(f".//{{{WP_NS}}}extent")
                if ext is not None:
                    cx = int(ext.get("cx", "0"))
                    cy = int(ext.get("cy", "0"))
                    if cx > 0 and cy > 0:
                        scale = target_cx / cx
                        new_cx = target_cx
                        new_cy = int(round(cy * scale))
                        ext.set("cx", str(new_cx))
                        ext.set("cy", str(new_cy))
                        for aext in drw.findall(f".//{{{A_NS}}}xfrm/{{{A_NS}}}ext"):
                            aext.set("cx", str(new_cx))
                            aext.set("cy", str(new_cy))
            ppr = get_or_create(el, "w:pPr", insert_first=True)
            get_or_create(ppr, "w:keepNext")
            if bleed > 0:
                remove_children(ppr, ["w:ind"])
                ppr.append(
                    make_el(
                        "w:ind",
                        {"w:left": str(-bleed), "w:right": str(-bleed), "w:firstLineChars": "0", "w:firstLine": "0"},
                    )
                )
            jc = get_or_create(ppr, "w:jc")
            jc.set(qn("w:val"), "center")
            sort_children(ppr, PPR_ORDER)
            continue

        if idx > 0 and children[idx - 1].tag == qn("w:tbl"):
            st = _p_style(el)
            if st in ("BodyText", "FirstParagraph", "Normal", "Compact"):
                ppr = get_or_create(el, "w:pPr", insert_first=True)
                sp = get_or_create(ppr, "w:spacing")
                if int(sp.get(qn("w:before"), "0")) < 120:
                    sp.set(qn("w:before"), "120")
                sort_children(ppr, PPR_ORDER)

        st = _p_style(el)
        if st == "Heading2" and h2_style in ("modern_two_tone", "oxbridge_two_tone", "editorial_two_tone"):
            runs = el.findall("w:r", NS)
            if runs:
                t0 = runs[0].find("w:t", NS)
                if t0 is not None and t0.text:
                    m = re.match(r"^([一二三四五六七八九十]+[、.]|\d+[.、]\s*)(.+)$", t0.text)
                    if m:
                        prefix, rest = m.group(1), m.group(2)
                        t0.text = prefix
                        t0.set(qn("xml:space"), "preserve")
                        rpr0 = get_or_create(runs[0], "w:rPr", insert_first=True)
                        set_rpr(rpr0, color=theme["colors"]["accent"], bold=True)
                        r_rest = copy.deepcopy(runs[0])
                        r_rest.find("w:t", NS).text = rest
                        rpr_rest = get_or_create(r_rest, "w:rPr", insert_first=True)
                        set_rpr(rpr_rest, color=theme["colors"]["heading"], bold=True)
                        el.insert(list(el).index(runs[0]) + 1, r_rest)

        if st == "SourceCode":
            ppr = get_or_create(el, "w:pPr", insert_first=True)
            get_or_create(ppr, "w:keepLines")
            ind = get_or_create(ppr, "w:ind")
            ind.set(qn("w:firstLineChars"), "0")
            ind.set(qn("w:firstLine"), "0")
            prev_is_src = idx > 0 and children[idx - 1].tag == qn("w:p") and _p_style(children[idx - 1]) == "SourceCode"
            next_is_src = (
                idx + 1 < len(children)
                and children[idx + 1].tag == qn("w:p")
                and _p_style(children[idx + 1]) == "SourceCode"
            )
            sp = get_or_create(ppr, "w:spacing")
            sp.set(qn("w:before"), "0" if prev_is_src else "100")
            sp.set(qn("w:after"), "0" if next_is_src else "120")
            sp.set(qn("w:line"), "260")
            sp.set(qn("w:lineRule"), "auto")
            sort_children(ppr, PPR_ORDER)
        elif st in ("BodyText", "FirstParagraph", "Normal", "Compact", "TableCaption", "ImageCaption"):
            ppr = get_or_create(el, "w:pPr", insert_first=True)
            get_or_create(ppr, "w:kinsoku")
            get_or_create(ppr, "w:autoSpaceDE")
            get_or_create(ppr, "w:autoSpaceDN")
            if st == "TableCaption":
                get_or_create(ppr, "w:keepNext")
            if ppr.find("w:numPr", NS) is not None or st in ("Compact", "TableCaption", "ImageCaption"):
                ind = get_or_create(ppr, "w:ind")
                ind.set(qn("w:firstLineChars"), "0")
                if ppr.find("w:numPr", NS) is None:
                    ind.set(qn("w:firstLine"), "0")
            sort_children(ppr, PPR_ORDER)


def polish_docx(
    in_docx: Path,
    theme_path: Path,
    out_docx: Path,
    *,
    polish_mode: str = "full",
    style_remap: Optional[Dict[str, str]] = None,
) -> Path:
    theme = json.loads(theme_path.read_text(encoding="utf-8"))
    pg = theme["page"]
    page_w = int(pg["width_dxa"])
    page_h = int(pg["height_dxa"])
    if str(pg.get("orientation", "portrait")).lower() == "landscape" and page_w < page_h:
        page_w, page_h = page_h, page_w
    content_w = page_w - int(pg["margin_left_dxa"]) - int(pg["margin_right_dxa"])

    with zipfile.ZipFile(in_docx, "r") as zin, zipfile.ZipFile(out_docx, "w", zipfile.ZIP_DEFLATED) as zout:
        all_names = zin.namelist()
        for item in zin.infolist():
            data = zin.read(item.filename)

            if item.filename == "[Content_Types].xml":
                data, _ = ensure_content_types_complete(data, all_names)

            elif item.filename == "word/settings.xml":
                s_root, s_ns = parse_xml(data)
                remove_children(s_root, ["w:updateFields"])
                sort_children(s_root, SETTINGS_ORDER)
                data = serialize_xml(s_root, s_ns)

            elif item.filename == "word/styles.xml":
                st_root, st_ns = parse_xml(data)
                changed_st = False
                for st_el in st_root.findall("w:style", NS):
                    if sort_children(st_el, STYLE_ORDER):
                        changed_st = True
                    rpr_el = st_el.find("w:rPr", NS)
                    if rpr_el is not None and sort_children(rpr_el, RPR_ORDER):
                        changed_st = True
                if changed_st:
                    data = serialize_xml(st_root, st_ns)

            elif item.filename in ("word/webSettings.xml", "word/theme/theme1.xml"):
                head = data[:1024]
                if b"xmlns:ns0=" in head or b"xmlns:ns1=" in head:
                    x_root, x_ns = parse_xml(data)
                    data = serialize_xml(x_root, x_ns)

            elif item.filename == "word/numbering.xml" and polish_mode != "template-strict":
                data = _polish_numbering(data, theme)

            elif item.filename == "word/document.xml":
                root, declared = parse_xml(data)
                body = root.find("w:body", NS)
                if body is not None:
                    # Optional style ID remapping (used by Stage 3 --from-template)
                    if style_remap:
                        for pstyle in body.findall(".//w:pPr/w:pStyle", NS):
                            cur_val = pstyle.get(qn("w:val"))
                            if cur_val and cur_val in style_remap:
                                pstyle.set(qn("w:val"), style_remap[cur_val])

                    table_overrides, _directive_paras, landscape_tables, meta_marked_tables = _process_layout_directives(
                        body, theme
                    )
                    landscape_w = max(page_w, page_h) - int(pg["margin_left_dxa"]) - int(pg["margin_right_dxa"])

                    if polish_mode == "template-strict":
                        # Preserve user template aesthetics verbatim: only unwrap callouts, apply explicit
                        # table directives, sync OMML math size, and ensure header keepNext.
                        callout_tables = _convert_callout_markers(body, theme, content_w)
                        for tbl_el, tbl_ov in table_overrides.items():
                            if tbl_el not in callout_tables:
                                tw = landscape_w if tbl_el in landscape_tables else content_w
                                _style_data_table(tbl_el, theme, tw, table_override=tbl_ov)
                        for tbl_el in body.findall("w:tbl", NS):
                            if tbl_el in callout_tables:
                                continue
                            rows = tbl_el.findall("w:tr", NS)
                            if rows:
                                trpr = get_or_create(rows[0], "w:trPr", insert_first=True)
                                get_or_create(trpr, "w:tblHeader")
                                sort_children(trpr, TRPR_ORDER)
                        _normalize_all_math(body, theme, callout_tables, set(), set(), set())
                    else:
                        callout_tables = _convert_callout_markers(body, theme, content_w)
                        if polish_mode == "full":
                            _polish_masthead(body, theme, content_w)

                        meta_tables: Set[ET.Element] = set()
                        dense_tables: Set[ET.Element] = set()
                        for el in body.findall("w:tbl", NS):
                            if el in callout_tables:
                                continue
                            if (el in meta_marked_tables or _is_meta_table(el)) and el not in table_overrides:
                                _style_meta_table(el, theme, content_w)
                                meta_tables.add(el)
                            else:
                                tw = landscape_w if el in landscape_tables else content_w
                                if _style_data_table(el, theme, tw, table_override=table_overrides.get(el)):
                                    dense_tables.add(el)

                        note_paras = _apply_threeparttable(body, theme, dense_tables)
                        _normalize_all_math(body, theme, callout_tables, dense_tables, meta_tables, note_paras)
                        _polish_images_and_flow(body, theme, content_w)

                data = serialize_xml(root, declared)

            zout.writestr(item, data)

    return out_docx


if __name__ == "__main__":
    import argparse

    ap = argparse.ArgumentParser()
    ap.add_argument("in_docx", type=Path)
    ap.add_argument("theme", type=Path)
    ap.add_argument("out_docx", type=Path)
    args = ap.parse_args()
    polish_docx(args.in_docx, args.theme, args.out_docx)
    print(f"Polished docx: {args.out_docx}")
