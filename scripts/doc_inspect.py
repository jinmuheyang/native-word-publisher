#!/usr/bin/env python3
"""Compact structural outline & layout inspector for .docx documents (`nwp inspect`)."""

from __future__ import annotations

import argparse
import json
import sys
import zipfile
from pathlib import Path
from typing import Any
import xml.etree.ElementTree as ET

from ooxml_utils import A_NS, NS, R_NS, REL_NS, W_NS, WP_NS, parse_xml, qn

ASVG_NS = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"
DXA_PER_CM = 1440.0 / 2.54
EMU_PER_CM = 360000.0


def _dxa_to_cm(raw: str | None) -> float | None:
    if raw is None:
        return None
    try:
        return round(int(raw) / DXA_PER_CM, 2)
    except ValueError:
        return None


def _emu_to_cm(raw: str | None) -> float | None:
    if raw is None:
        return None
    try:
        return round(int(raw) / EMU_PER_CM, 2)
    except ValueError:
        return None


def _parse_section(sect_pr: ET.Element, idx: int) -> dict[str, Any]:
    pg_sz = sect_pr.find("w:pgSz", NS)
    pg_mar = sect_pr.find("w:pgMar", NS)
    w_cm = _dxa_to_cm(pg_sz.get(qn("w:w")) if pg_sz is not None else None)
    h_cm = _dxa_to_cm(pg_sz.get(qn("w:h")) if pg_sz is not None else None)
    orient = (pg_sz.get(qn("w:orient")) if pg_sz is not None else None) or (
        "landscape" if (w_cm and h_cm and w_cm > h_cm) else "portrait"
    )
    margins = {}
    if pg_mar is not None:
        for k in ("top", "bottom", "left", "right", "header", "footer"):
            margins[k] = _dxa_to_cm(pg_mar.get(qn(f"w:{k}")))
    hdrs = [el.get(qn("w:type")) or "default" for el in sect_pr.findall("w:headerReference", NS)]
    ftrs = [el.get(qn("w:type")) or "default" for el in sect_pr.findall("w:footerReference", NS)]
    return {
        "index": idx,
        "width_cm": w_cm,
        "height_cm": h_cm,
        "orientation": orient,
        "margins_cm": margins,
        "headers": hdrs,
        "footers": ftrs,
        "different_first_page": sect_pr.find("w:titlePg", NS) is not None,
    }


def inspect_docx(docx_path: Path, *, max_chars: int = 70) -> dict[str, Any]:
    """Return a structured structural map of sections, styles, paragraphs, tables, and images."""
    with zipfile.ZipFile(docx_path, "r") as zf:
        doc_root, _ = parse_xml(zf.read("word/document.xml"))
        styles_map: dict[str, dict[str, Any]] = {}
        if "word/styles.xml" in zf.namelist():
            s_root, _ = parse_xml(zf.read("word/styles.xml"))
            for st in s_root.findall("w:style", NS):
                sid = st.get(qn("w:styleId"))
                if not sid:
                    continue
                name_el = st.find("w:name", NS)
                rf = st.find("./w:rPr/w:rFonts", NS)
                sz_el = st.find("./w:rPr/w:sz", NS)
                styles_map[sid] = {
                    "name": name_el.get(qn("w:val")) if name_el is not None else sid,
                    "type": st.get(qn("w:type")) or "",
                    "font_cjk": rf.get(qn("w:eastAsia")) if rf is not None else None,
                    "font_latin": rf.get(qn("w:ascii")) if rf is not None else None,
                    "size_pt": round(int(sz_el.get(qn("w:val"))) / 2.0, 1) if (sz_el is not None and sz_el.get(qn("w:val"))) else None,
                }

        rel_targets: dict[str, str] = {}
        if "word/_rels/document.xml.rels" in zf.namelist():
            r_root, _ = parse_xml(zf.read("word/_rels/document.xml.rels"))
            for rel in r_root.findall(f"{{{REL_NS}}}Relationship"):
                rel_targets[rel.get("Id", "")] = rel.get("Target", "")

    body = doc_root.find("w:body", NS)
    if body is None:
        raise ValueError("Invalid .docx: missing w:body")

    sections: list[dict[str, Any]] = []
    paragraphs: list[dict[str, Any]] = []
    tables: list[dict[str, Any]] = []
    images: list[dict[str, Any]] = []
    used_styles: set[str] = set()

    p_idx = 0
    t_idx = 0
    img_idx = 0

    for child in list(body):
        if child.tag == qn("w:p"):
            ppr = child.find("w:pPr", NS)
            pstyle = None
            align = None
            keep_next = False
            page_break_before = False
            if ppr is not None:
                ps = ppr.find("w:pStyle", NS)
                if ps is not None:
                    pstyle = ps.get(qn("w:val"))
                    if pstyle:
                        used_styles.add(pstyle)
                jc = ppr.find("w:jc", NS)
                if jc is not None:
                    align = jc.get(qn("w:val"))
                keep_next = ppr.find("w:keepNext", NS) is not None
                page_break_before = ppr.find("w:pageBreakBefore", NS) is not None
                sp = ppr.find("w:sectPr", NS)
                if sp is not None:
                    sections.append(_parse_section(sp, len(sections)))

            has_br_page = any(
                br.get(qn("w:type")) == "page" for br in child.findall(".//w:br", NS)
            )
            full_text = "".join(child.itertext()).strip()
            preview = full_text if len(full_text) <= max_chars else full_text[: max_chars - 1] + "…"

            para_imgs: list[int] = []
            for drw in child.findall(".//w:drawing", NS):
                ext = drw.find(f".//{{{WP_NS}}}extent")
                blip = drw.find(f".//{{{A_NS}}}blip")
                svg_blip = drw.find(f".//{{{ASVG_NS}}}svgBlip")
                rid = blip.get(f"{{{R_NS}}}embed") if blip is not None else None
                svg_rid = svg_blip.get(f"{{{R_NS}}}embed") if svg_blip is not None else None
                images.append(
                    {
                        "index": img_idx,
                        "para_index": p_idx,
                        "width_cm": _emu_to_cm(ext.get("cx") if ext is not None else None),
                        "height_cm": _emu_to_cm(ext.get("cy") if ext is not None else None),
                        "target": rel_targets.get(rid or "", ""),
                        "has_svg_blip": svg_blip is not None,
                        "svg_target": rel_targets.get(svg_rid or "", "") if svg_rid else None,
                    }
                )
                para_imgs.append(img_idx)
                img_idx += 1

            paragraphs.append(
                {
                    "index": p_idx,
                    "style": pstyle or "Normal",
                    "align": align,
                    "keep_next": keep_next,
                    "page_break": has_br_page or page_break_before,
                    "images": para_imgs,
                    "text": preview,
                }
            )
            p_idx += 1

        elif child.tag == qn("w:tbl"):
            rows = child.findall("w:tr", NS)
            ncols = max((len(r.findall("w:tc", NS)) for r in rows), default=0)
            grid_cols = [
                int(gc.get(qn("w:w")) or 0)
                for gc in child.findall("./w:tblGrid/w:gridCol", NS)
            ]
            total_w = sum(grid_cols)
            col_pcts = (
                [round(100.0 * w / total_w, 1) for w in grid_cols]
                if total_w > 0
                else []
            )
            hdr_cells = (
                ["".join(tc.itertext()).strip()[:24] for tc in rows[0].findall("w:tc", NS)]
                if rows
                else []
            )
            has_tbl_header = (
                rows[0].find("./w:trPr/w:tblHeader", NS) is not None if rows else False
            )
            tables.append(
                {
                    "index": t_idx,
                    "rows": len(rows),
                    "cols": ncols,
                    "col_widths_pct": col_pcts,
                    "repeat_header": has_tbl_header,
                    "header_preview": hdr_cells,
                }
            )
            t_idx += 1

        elif child.tag == qn("w:sectPr"):
            sections.append(_parse_section(child, len(sections)))

    active_styles = {sid: styles_map[sid] for sid in sorted(used_styles) if sid in styles_map}
    return {
        "docx": str(docx_path),
        "sections": sections,
        "counts": {
            "sections": len(sections),
            "paragraphs": len(paragraphs),
            "tables": len(tables),
            "images": len(images),
        },
        "active_styles": active_styles,
        "paragraphs": paragraphs,
        "tables": tables,
        "images": images,
    }


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="Inspect a .docx structural outline, styles, tables, and image sizes.")
    ap.add_argument("docx", type=Path)
    ap.add_argument("--max-chars", type=int, default=70)
    ap.add_argument("--json", action="store_true", dest="as_json")
    args = ap.parse_args(argv)

    info = inspect_docx(args.docx.resolve(), max_chars=args.max_chars)
    if args.as_json:
        print(json.dumps(info, ensure_ascii=False, indent=2))
        return 0

    c = info["counts"]
    print(f"DOCX: {info['docx']}")
    print(f"Summary: {c['sections']} section(s), {c['paragraphs']} para(s), {c['tables']} table(s), {c['images']} image(s)")
    print("\nSections:")
    for s in info["sections"]:
        m = s["margins_cm"]
        print(
            f"  S[{s['index']}] {s['width_cm']}x{s['height_cm']}cm ({s['orientation']}) "
            f"margins(T/B/L/R)={m.get('top')}/{m.get('bottom')}/{m.get('left')}/{m.get('right')}cm "
            f"hdr={s['headers']} ftr={s['footers']}"
        )
    if info["tables"]:
        print("\nTables:")
        for t in info["tables"]:
            print(
                f"  T[{t['index']}] {t['rows']}x{t['cols']} widths%={t['col_widths_pct']} "
                f"repeat_hdr={t['repeat_header']} hdr={t['header_preview']}"
            )
    if info["images"]:
        print("\nImages:")
        for im in info["images"]:
            print(
                f"  IMG[{im['index']}] @P[{im['para_index']}] {im['width_cm']}x{im['height_cm']}cm "
                f"target={im['target']} svg_blip={im['has_svg_blip']}"
            )
    print("\nParagraphs:")
    for p in info["paragraphs"]:
        flags = []
        if p["align"]:
            flags.append(f"jc={p['align']}")
        if p["page_break"]:
            flags.append("PAGEBREAK")
        if p["images"]:
            flags.append(f"IMG{p['images']}")
        flag_str = f" ({', '.join(flags)})" if flags else ""
        if p["text"] or flags:
            print(f"  P[{p['index']:03d}] [{p['style']}]{flag_str}: {p['text']}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
