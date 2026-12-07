#!/usr/bin/env python3
"""Surgical schema-safe OOXML patch engine for iterative human-craft Word refinements (`nwp patch`)."""

from __future__ import annotations

import argparse
import copy
import json
import re
import sys
import zipfile
from pathlib import Path
from typing import Any
import xml.etree.ElementTree as ET

from ooxml_utils import (
    A_NS,
    NS,
    PPR_ORDER,
    TBLPR_ORDER,
    TCPR_ORDER,
    W_NS,
    WP_NS,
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
from style_spec import (
    parse_bool,
    parse_color,
    parse_first_line_chars,
    parse_font_size_half_pt,
    parse_length_dxa,
    parse_line_spacing,
)

EMU_PER_DXA = 635


def _p_text(p: ET.Element) -> str:
    return "".join(p.itertext())


def _body_paragraphs(body: ET.Element) -> list[ET.Element]:
    return [el for el in list(body) if el.tag == qn("w:p")]


def _body_tables(body: ET.Element) -> list[ET.Element]:
    return [el for el in list(body) if el.tag == qn("w:tbl")]


def _body_drawings(body: ET.Element) -> list[ET.Element]:
    return body.findall(".//w:drawing", NS)


def _content_width_dxa(body: ET.Element) -> int:
    sect = body.find("w:sectPr", NS)
    if sect is None:
        return 11906 - 2722
    pg_sz = sect.find("w:pgSz", NS)
    pg_mar = sect.find("w:pgMar", NS)
    w = int(pg_sz.get(qn("w:w"))) if (pg_sz is not None and pg_sz.get(qn("w:w"))) else 11906
    ml = int(pg_mar.get(qn("w:left"))) if (pg_mar is not None and pg_mar.get(qn("w:left"))) else 1440
    mr = int(pg_mar.get(qn("w:right"))) if (pg_mar is not None and pg_mar.get(qn("w:right"))) else 1440
    return max(2000, w - ml - mr)


def _resolve_target_elements(body: ET.Element, target: dict[str, Any]) -> list[ET.Element]:
    paras = _body_paragraphs(body)
    tables = _body_tables(body)
    if "para" in target:
        idx = int(target["para"])
        if -len(paras) <= idx < len(paras):
            return [paras[idx]]
        raise IndexError(f"Paragraph index out of range: {idx} (total {len(paras)})")
    if "table" in target:
        idx = int(target["table"])
        if -len(tables) <= idx < len(tables):
            return [tables[idx]]
        raise IndexError(f"Table index out of range: {idx} (total {len(tables)})")
    if "heading" in target:
        needle = str(target["heading"]).strip()
        hits = []
        for p in paras:
            ps = p.find("./w:pPr/w:pStyle", NS)
            sid = (ps.get(qn("w:val")) or "") if ps is not None else ""
            if ("Heading" in sid or "标题" in sid or "Title" in sid) and needle in _p_text(p):
                hits.append(p)
        if not hits:
            # Fallback to any paragraph matching heading text
            hits = [p for p in paras if needle in _p_text(p)]
        return hits[:1] if not target.get("all") else hits
    if "match" in target:
        pat = re.compile(str(target["match"]))
        hits = [p for p in paras if pat.search(_p_text(p))]
        return hits if target.get("all", True) else hits[:1]
    raise ValueError(f"Unsupported target selector: {target}")


def _replace_text_in_para(p: ET.Element, find: str, replace: str, *, use_regex: bool = False) -> int:
    """Replace text inside a paragraph even across split runs, preserving first matched run's formatting."""
    runs = p.findall("w:r", NS)
    if not runs:
        return 0

    # Collect (run, t_el, start, end)
    segments: list[tuple[ET.Element, ET.Element, int, int]] = []
    buf: list[str] = []
    pos = 0
    for r in runs:
        for t in r.findall("w:t", NS):
            txt = t.text or ""
            segments.append((r, t, pos, pos + len(txt)))
            buf.append(txt)
            pos += len(txt)

    full = "".join(buf)
    if not full:
        return 0

    if use_regex:
        new_full, count = re.subn(find, replace, full)
    else:
        count = full.count(find)
        new_full = full.replace(find, replace) if count else full

    if count == 0:
        return 0

    # Fast path: single-run replacement preserves all neighboring runs untouched
    if not use_regex:
        replaced_local = 0
        for _r, t, _s, _e in segments:
            if t.text and find in t.text:
                replaced_local += t.text.count(find)
                t.text = t.text.replace(find, replace)
                t.set(qn("xml:space"), "preserve")
        if replaced_local == count:
            return count

    # Cross-run fallback: put updated full text in first text run, clear remaining text runs
    first_t = segments[0][1]
    first_t.text = new_full
    first_t.set(qn("xml:space"), "preserve")
    for _r, t, _s, _e in segments[1:]:
        t.text = ""
    return count


def _make_pagebreak_para() -> ET.Element:
    p = make_el("w:p")
    ppr = make_el("w:pPr")
    ppr.append(make_el("w:spacing", {"w:before": "0", "w:after": "0", "w:line": "20", "w:lineRule": "exact"}))
    p.append(ppr)
    r = make_el("w:r")
    r.append(make_el("w:br", {"w:type": "page"}))
    p.append(r)
    return p


def _op_insert_page_break(body: ET.Element, op: dict[str, Any]) -> str:
    targets = _resolve_target_elements(body, op["target"])
    if not targets:
        raise ValueError(f"No element matched target: {op['target']}")
    pos = str(op.get("position", "before")).lower()
    inserted = 0
    for el in targets:
        children = list(body)
        idx = children.index(el)
        pb = _make_pagebreak_para()
        body.insert(idx if pos == "before" else idx + 1, pb)
        inserted += 1
    return f"Inserted {inserted} page break(s) {pos} target"


def _op_style_paragraph(body: ET.Element, op: dict[str, Any]) -> str:
    targets = _resolve_target_elements(body, op["target"])
    if not targets:
        raise ValueError(f"No paragraph matched target: {op['target']}")
    styled = 0
    for p in targets:
        if p.tag != qn("w:p"):
            continue
        ppr = get_or_create(p, "w:pPr", insert_first=True)
        if "p_style" in op:
            ps = get_or_create(ppr, "w:pStyle")
            ps.set(qn("w:val"), str(op["p_style"]))
        if "align" in op:
            remove_children(ppr, ["w:jc"])
            ppr.append(make_el("w:jc", {"w:val": str(op["align"]).lower()}))
        if "space_before" in op or "space_after" in op or "line_spacing" in op:
            sp = get_or_create(ppr, "w:spacing")
            if "space_before" in op:
                sp.set(qn("w:before"), str(parse_length_dxa(op["space_before"])))
            if "space_after" in op:
                sp.set(qn("w:after"), str(parse_length_dxa(op["space_after"])))
            if "line_spacing" in op:
                lv, lr = parse_line_spacing(op["line_spacing"])
                sp.set(qn("w:line"), str(lv))
                sp.set(qn("w:lineRule"), lr)
        if "first_line_chars" in op:
            remove_children(ppr, ["w:ind"])
            ch = parse_first_line_chars(op["first_line_chars"])
            if ch > 0:
                ppr.append(make_el("w:ind", {"w:firstLineChars": str(ch)}))
            else:
                ppr.append(make_el("w:ind", {"w:firstLineChars": "0", "w:firstLine": "0"}))
        if "first_line_indent" in op:
            remove_children(ppr, ["w:ind"])
            ppr.append(make_el("w:ind", {"w:firstLine": str(parse_length_dxa(op["first_line_indent"]))}))
        for flag_key, tag in (
            ("keep_next", "w:keepNext"),
            ("keep_lines", "w:keepLines"),
            ("page_break_before", "w:pageBreakBefore"),
        ):
            if flag_key in op:
                remove_children(ppr, [tag])
                if parse_bool(op[flag_key]):
                    ppr.append(make_el(tag))
        sort_children(ppr, PPR_ORDER)

        # Optional run-level styling
        if any(k in op for k in ("font_cjk", "font_latin", "font", "size", "color", "bold", "italic", "bg")):
            font_all = op.get("font")
            for r in p.findall("w:r", NS):
                rpr = get_or_create(r, "w:rPr", insert_first=True)
                set_rpr(
                    rpr,
                    latin_font=op.get("font_latin") or font_all,
                    cjk_font=op.get("font_cjk") or font_all,
                    sz=parse_font_size_half_pt(op["size"]) if "size" in op else None,
                    color=parse_color(op["color"]) if "color" in op else None,
                    bold=parse_bool(op["bold"]) if "bold" in op else None,
                    italic=parse_bool(op["italic"]) if "italic" in op else None,
                    shading=parse_color(op["bg"]) if "bg" in op else None,
                )
        styled += 1
    return f"Styled {styled} paragraph(s)"


def _op_replace_text(body: ET.Element, op: dict[str, Any]) -> str:
    find = str(op["find"])
    replace = str(op["replace"])
    use_regex = bool(op.get("regex", False))
    if "target" in op and op["target"]:
        elements = _resolve_target_elements(body, op["target"])
        paras: list[ET.Element] = []
        for el in elements:
            if el.tag == qn("w:p"):
                paras.append(el)
            else:
                paras.extend(el.findall(".//w:p", NS))
    else:
        paras = body.findall(".//w:p", NS)

    total = sum(_replace_text_in_para(p, find, replace, use_regex=use_regex) for p in paras)
    return f"Replaced {total} occurrence(s) of {find!r}"


def _op_resize_image(body: ET.Element, op: dict[str, Any]) -> str:
    drawings = _body_drawings(body)
    idx = int(op["target"]["image"])
    if not (-len(drawings) <= idx < len(drawings)):
        raise IndexError(f"Image index out of range: {idx} (total {len(drawings)})")
    drw = drawings[idx]
    ext = drw.find(f".//{{{WP_NS}}}extent")
    if ext is None:
        raise ValueError(f"Image {idx} has no wp:extent element")
    old_cx = int(ext.get("cx") or 1)
    old_cy = int(ext.get("cy") or 1)

    if "scale" in op:
        factor = float(op["scale"])
        new_cx = max(10000, int(round(old_cx * factor)))
        new_cy = max(10000, int(round(old_cy * factor)))
    elif "width" in op:
        w_spec = str(op["width"]).strip()
        if w_spec.endswith("%"):
            pct = float(w_spec[:-1]) / 100.0
            content_emu = _content_width_dxa(body) * EMU_PER_DXA
            new_cx = max(10000, int(round(content_emu * pct)))
        else:
            new_cx = max(10000, parse_length_dxa(w_spec) * EMU_PER_DXA)
        new_cy = max(10000, int(round(old_cy * (new_cx / old_cx))))
    else:
        raise ValueError("resize_image requires 'width' (e.g. '12cm' or '80%') or 'scale'")

    ext.set("cx", str(new_cx))
    ext.set("cy", str(new_cy))
    for a_ext in drw.findall(f".//{{{A_NS}}}xfrm/{{{A_NS}}}ext"):
        a_ext.set("cx", str(new_cx))
        a_ext.set("cy", str(new_cy))
    return f"Resized image[{idx}] to {round(new_cx / 360000.0, 2)}x{round(new_cy / 360000.0, 2)}cm"


def _op_style_table(body: ET.Element, op: dict[str, Any]) -> str:
    tables = _resolve_target_elements(body, op["target"])
    if not tables or tables[0].tag != qn("w:tbl"):
        raise ValueError(f"No table matched target: {op['target']}")
    tbl = tables[0]
    rows = tbl.findall("w:tr", NS)
    if not rows:
        return "Table empty"
    ncols = max(len(r.findall("w:tc", NS)) for r in rows)
    tblpr = get_or_create(tbl, "w:tblPr", insert_first=True)

    # Determine table total width
    tblw_el = tblpr.find("w:tblW", NS)
    if tblw_el is not None and tblw_el.get(qn("w:type")) == "dxa" and tblw_el.get(qn("w:w")):
        table_w = int(tblw_el.get(qn("w:w")))
    else:
        table_w = _content_width_dxa(body)

    if "widths" in op:
        raw_w = op["widths"]
        if isinstance(raw_w, str):
            raw_w = [x.strip() for x in raw_w.split(",") if x.strip()]
        if len(raw_w) != ncols:
            raise ValueError(f"Expected {ncols} widths, got {len(raw_w)}")
        # Support either length strings ('3cm') or proportional numbers/percentages ([20, 50, 30])
        if any(isinstance(x, str) and re.search(r"(cm|mm|in|pt|dxa)$", x.lower()) for x in raw_w):
            col_dxa = [parse_length_dxa(x) for x in raw_w]
            table_w = sum(col_dxa)
        else:
            nums = [float(str(x).rstrip("%")) for x in raw_w]
            tot = sum(nums)
            col_dxa = [max(360, int(round(table_w * (v / tot)))) for v in nums]
            col_dxa[-1] += table_w - sum(col_dxa)

        remove_children(tblpr, ["w:tblW", "w:tblLayout"])
        tblpr.append(make_el("w:tblW", {"w:w": str(table_w), "w:type": "dxa"}))
        tblpr.append(make_el("w:tblLayout", {"w:type": "fixed"}))
        remove_children(tbl, ["w:tblGrid"])
        tgrid = make_el("w:tblGrid")
        for w in col_dxa:
            tgrid.append(make_el("w:gridCol", {"w:w": str(w)}))
        tbl.insert(1, tgrid)
        for tr in rows:
            tcs = tr.findall("w:tc", NS)
            col_cursor = 0
            for tc in tcs:
                tcpr = get_or_create(tc, "w:tcPr", insert_first=True)
                gs = tcpr.find("w:gridSpan", NS)
                span = int(gs.get(qn("w:val"))) if (gs is not None and gs.get(qn("w:val"))) else 1
                span_w = sum(col_dxa[col_cursor : col_cursor + span]) or col_dxa[-1]
                remove_children(tcpr, ["w:tcW"])
                tcpr.append(make_el("w:tcW", {"w:w": str(span_w), "w:type": "dxa"}))
                sort_children(tcpr, TCPR_ORDER)
                col_cursor += span

    if "align" in op:
        remove_children(tblpr, ["w:jc"])
        tblpr.append(make_el("w:jc", {"w:val": str(op["align"]).lower()}))

    if "style" in op:
        st = str(op["style"]).lower()
        strong = parse_color(op.get("border_strong_color", "18181B"))
        light = parse_color(op.get("border_color", "CBD5E1"))
        remove_children(tblpr, ["w:tblBorders"])
        tbdr = make_el("w:tblBorders")
        if st == "grid":
            set_border_side(tbdr, "top", val="single", sz=6, color=strong)
            set_border_side(tbdr, "bottom", val="single", sz=6, color=strong)
            set_border_side(tbdr, "left", val="single", sz=4, color=light)
            set_border_side(tbdr, "right", val="single", sz=4, color=light)
            set_border_side(tbdr, "insideH", val="single", sz=4, color=light)
            set_border_side(tbdr, "insideV", val="single", sz=4, color=light)
        elif st == "minimal_rows":
            set_border_side(tbdr, "top", val="single", sz=4, color=strong)
            set_border_side(tbdr, "bottom", val="single", sz=4, color=strong)
            set_border_side(tbdr, "insideH", val="single", sz=4, color=light)
            for side in ("left", "right", "insideV"):
                set_border_side(tbdr, side, val="none")
        else:  # booktabs
            set_border_side(tbdr, "top", val="single", sz=10, color=strong)
            set_border_side(tbdr, "bottom", val="single", sz=10, color=strong)
            set_border_side(tbdr, "insideH", val="single", sz=4, color=light)
            for side in ("left", "right", "insideV"):
                set_border_side(tbdr, side, val="none")
        tblpr.append(tbdr)

    if "repeat_header" in op and rows:
        trpr = get_or_create(rows[0], "w:trPr", insert_first=True)
        remove_children(trpr, ["w:tblHeader"])
        if parse_bool(op["repeat_header"]):
            trpr.append(make_el("w:tblHeader"))

    sort_children(tblpr, TBLPR_ORDER)

    for cell_spec in op.get("cells", []):
        r_sel = cell_spec.get("row", "*")
        c_sel = cell_spec.get("col", "*")
        r_indices = list(range(len(rows))) if r_sel == "*" else [int(r_sel) % len(rows)]
        for ri in r_indices:
            tcs = rows[ri].findall("w:tc", NS)
            if not tcs:
                continue
            c_indices = list(range(len(tcs))) if c_sel == "*" else [int(c_sel) % len(tcs)]
            for ci in c_indices:
                tc = tcs[ci]
                tcpr = get_or_create(tc, "w:tcPr", insert_first=True)
                if "bg" in cell_spec:
                    remove_children(tcpr, ["w:shd"])
                    tcpr.append(
                        make_el(
                            "w:shd",
                            {"w:val": "clear", "w:color": "auto", "w:fill": parse_color(cell_spec["bg"])},
                        )
                    )
                    sort_children(tcpr, TCPR_ORDER)
                if "text" in cell_spec:
                    paras = tc.findall("w:p", NS)
                    if paras:
                        t_els = paras[0].findall(".//w:t", NS)
                        if t_els:
                            t_els[0].text = str(cell_spec["text"])
                            t_els[0].set(qn("xml:space"), "preserve")
                            for extra_t in t_els[1:]:
                                extra_t.text = ""
                        else:
                            r_new = make_el("w:r")
                            r_new.append(make_el("w:t", {"xml:space": "preserve"}, str(cell_spec["text"])))
                            paras[0].append(r_new)
                for p in tc.findall("w:p", NS):
                    if "align" in cell_spec:
                        ppr = get_or_create(p, "w:pPr", insert_first=True)
                        remove_children(ppr, ["w:jc"])
                        ppr.append(make_el("w:jc", {"w:val": str(cell_spec["align"]).lower()}))
                        sort_children(ppr, PPR_ORDER)
                    if any(k in cell_spec for k in ("bold", "italic", "color", "size", "font_cjk", "font_latin")):
                        for r in p.findall("w:r", NS):
                            rpr = get_or_create(r, "w:rPr", insert_first=True)
                            set_rpr(
                                rpr,
                                latin_font=cell_spec.get("font_latin"),
                                cjk_font=cell_spec.get("font_cjk"),
                                sz=parse_font_size_half_pt(cell_spec["size"]) if "size" in cell_spec else None,
                                color=parse_color(cell_spec["color"]) if "color" in cell_spec else None,
                                bold=parse_bool(cell_spec["bold"]) if "bold" in cell_spec else None,
                                italic=parse_bool(cell_spec["italic"]) if "italic" in cell_spec else None,
                            )

    return "Updated table formatting"


def _op_delete_paragraph(body: ET.Element, op: dict[str, Any]) -> str:
    targets = _resolve_target_elements(body, op["target"])
    removed = 0
    for el in targets:
        if el.tag == qn("w:p") and el in list(body):
            body.remove(el)
            removed += 1
    return f"Deleted {removed} paragraph(s)"


def patch_docx(in_docx: Path, ops: list[dict[str, Any]], out_docx: Path) -> list[str]:
    """Apply a list of surgical patch operations to in_docx and write out_docx."""
    logs: list[str] = []
    hf_ops = [op for op in ops if op.get("op") == "set_header_footer"]
    body_ops = [op for op in ops if op.get("op") != "set_header_footer"]

    with zipfile.ZipFile(in_docx, "r") as zin:
        doc_root, doc_ns = parse_xml(zin.read("word/document.xml"))
        body = doc_root.find("w:body", NS)
        if body is None:
            raise ValueError("Invalid .docx: missing w:body")

        dispatch = {
            "insert_page_break": _op_insert_page_break,
            "style_paragraph": _op_style_paragraph,
            "replace_text": _op_replace_text,
            "resize_image": _op_resize_image,
            "style_table": _op_style_table,
            "delete_paragraph": _op_delete_paragraph,
        }
        for op in body_ops:
            kind = str(op.get("op", ""))
            fn = dispatch.get(kind)
            if fn is None:
                raise ValueError(f"Unknown patch op: {kind!r}")
            logs.append(f"[{kind}] {fn(body, op)}")

        new_doc_bytes = serialize_xml(doc_root, doc_ns)

        # Optional header/footer text updates
        updated_parts: dict[str, bytes] = {"word/document.xml": new_doc_bytes}
        for op in hf_ops:
            part = str(op.get("part", "header")).lower()
            target_member = op.get("member") or ("word/header1.xml" if part == "header" else "word/footer1.xml")
            if target_member not in zin.namelist():
                raise FileNotFoundError(f"Header/footer part not found in docx: {target_member}")
            hf_root, hf_ns = parse_xml(zin.read(target_member))
            if "find" in op and "replace" in op:
                cnt = sum(
                    _replace_text_in_para(p, str(op["find"]), str(op["replace"]), use_regex=bool(op.get("regex")))
                    for p in hf_root.findall(".//w:p", NS)
                )
                logs.append(f"[set_header_footer] Replaced {cnt} occurrence(s) in {target_member}")
            elif "text" in op:
                p = hf_root.find("w:p", NS)
                if p is None:
                    p = make_el("w:p")
                    hf_root.append(p)
                t_els = p.findall(".//w:t", NS)
                if t_els:
                    t_els[0].text = str(op["text"])
                    t_els[0].set(qn("xml:space"), "preserve")
                    for extra in t_els[1:]:
                        extra.text = ""
                else:
                    r_el = make_el("w:r")
                    r_el.append(make_el("w:t", {"xml:space": "preserve"}, str(op["text"])))
                    p.append(r_el)
                logs.append(f"[set_header_footer] Updated {target_member}")
            updated_parts[target_member] = serialize_xml(hf_root, hf_ns)

        out_docx.parent.mkdir(parents=True, exist_ok=True)
        tmp_out = out_docx.with_suffix(".patch_tmp.docx")
        with zipfile.ZipFile(tmp_out, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename in updated_parts:
                    zout.writestr(item, updated_parts[item.filename])
                else:
                    zout.writestr(item, zin.read(item.filename))
        tmp_out.replace(out_docx)

    return logs


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="Apply surgical OOXML patch operations to an existing .docx.")
    ap.add_argument("in_docx", type=Path)
    ap.add_argument("--ops", type=Path, default=None, help="JSON file containing a list of patch operations.")
    ap.add_argument("--op", dest="inline_ops", action="append", default=[], help="Inline JSON patch op (repeatable).")
    ap.add_argument("--out", type=Path, required=True, help="Output .docx path (may match in_docx for in-place update).")
    args = ap.parse_args(argv)

    ops: list[dict[str, Any]] = []
    if args.ops is not None:
        raw = json.loads(args.ops.read_text(encoding="utf-8"))
        if isinstance(raw, dict) and "ops" in raw:
            ops.extend(raw["ops"])
        elif isinstance(raw, list):
            ops.extend(raw)
        else:
            ap.error("--ops JSON must be a list of operations or {'ops': [...]}")
    for raw_inline in args.inline_ops:
        ops.append(json.loads(raw_inline))

    if not ops:
        ap.error("Provide at least one operation via --ops or --op")

    logs = patch_docx(args.in_docx.resolve(), ops, args.out.resolve())
    for line in logs:
        print(f"  {line}")
    print(f"[OK] Patched docx written: {args.out.resolve()}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
