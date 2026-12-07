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


def _int_attr(el: ET.Element | None, attr: str) -> int:
    if el is None:
        return 0
    raw = el.get(qn(attr))
    if not raw:
        return 0
    try:
        return int(raw)
    except ValueError:
        return 0


UNRESOLVED_REF_MARKERS = (
    "Error! Reference source not found",
    "Error! Bookmark not defined",
    "错误!未找到引用源",
    "错误！未找到引用源",
    "错误!未定义书签",
    "错误！未定义书签",
)


def _check_field_result(
    instr: str,
    result_runs: list[str],
    story_label: str,
    findings: list[dict[str, Any]],
) -> None:
    cmd = instr.split()[0].upper() if instr.split() else ""
    res_text = "".join(result_runs)
    if cmd in ("REF", "PAGEREF", "TOC"):
        if any(err in res_text for err in UNRESOLVED_REF_MARKERS):
            findings.append(
                {
                    "code": "broken_ref_field",
                    "severity": "error",
                    "location": story_label,
                    "detail": f"{cmd} field displays unresolved reference error: {res_text.strip()!r}",
                }
            )
        elif cmd in ("REF", "PAGEREF") and len([x for x in result_runs if x.strip()]) >= 2:
            findings.append(
                {
                    "code": "fragmented_ref_field",
                    "severity": "warning",
                    "location": story_label,
                    "detail": f"{cmd} field ({instr[:40]}) result spans {len(result_runs)} text runs",
                }
            )


def _audit_story_fields(story_root: ET.Element, story_label: str) -> list[dict[str, Any]]:
    """Stack-based complex + simple field auditor across an entire story (paragraphs, tables, hyperlinks, nested fields)."""
    findings: list[dict[str, Any]] = []
    stack: list[dict[str, Any]] = []

    for el in story_root.iter():
        if el.tag == qn("w:fldSimple"):
            instr = (el.get(qn("w:instr")) or "").strip()
            simple_runs = [(t.text or "") for t in el.findall(".//w:t", NS)]
            _check_field_result(instr, simple_runs, story_label, findings)
            continue
        if el.tag == qn("w:fldChar"):
            ftype = (el.get(qn("w:fldCharType")) or "").lower()
            if ftype == "begin":
                stack.append({"phase": "instr", "instr": [], "result_runs": []})
            elif ftype == "separate" and stack and stack[-1]["phase"] == "instr":
                stack[-1]["phase"] = "result"
            elif ftype == "end" and stack:
                frame = stack.pop()
                instr = "".join(frame["instr"]).strip()
                res_text = "".join(frame["result_runs"])
                _check_field_result(instr, frame["result_runs"], story_label, findings)
                # Propagate inner field's rendered text to enclosing field's result buffer if active
                if stack and stack[-1]["phase"] == "result" and res_text:
                    stack[-1]["result_runs"].append(res_text)
        elif el.tag == qn("w:instrText") and stack and stack[-1]["phase"] == "instr":
            stack[-1]["instr"].append(el.text or "")
        elif el.tag == qn("w:t") and stack and stack[-1]["phase"] == "result":
            stack[-1]["result_runs"].append(el.text or "")

    return findings


def _audit_paragraph_style_and_indent(
    p: ET.Element,
    location: str,
    styles_map: dict[str, dict[str, Any]],
) -> list[dict[str, Any]]:
    findings: list[dict[str, Any]] = []
    ppr = p.find("w:pPr", NS)
    pstyle = None
    direct_ol: int | None = None
    if ppr is not None:
        ps = ppr.find("w:pStyle", NS)
        if ps is not None:
            pstyle = ps.get(qn("w:val"))
        ol_el = ppr.find("w:outlineLvl", NS)
        if ol_el is not None and ol_el.get(qn("w:val")):
            try:
                direct_ol = int(ol_el.get(qn("w:val")))
            except ValueError:
                pass
    if pstyle and styles_map and pstyle not in styles_map:
        findings.append(
            {
                "code": "unreferenced_style_id",
                "severity": "error",
                "location": location,
                "detail": f"Paragraph references styleId {pstyle!r} missing from word/styles.xml",
            }
        )
    ind_el = ppr.find("w:ind", NS) if ppr is not None else None
    fl_chars = _int_attr(ind_el, "w:firstLineChars")
    fl_dxa = _int_attr(ind_el, "w:firstLine")
    # Resolve direct paragraph outlineLvl first, then inherited style outlineLvl; 0..8 = heading, 9 = body text.
    eff_ol = direct_ol if direct_ol is not None else (styles_map.get(pstyle or "", {}).get("outline_lvl") if pstyle else None)
    if eff_ol == 9:
        is_heading = False
    elif eff_ol is not None:
        is_heading = 0 <= eff_ol <= 8
    else:
        is_heading = bool(pstyle and any(k in pstyle.lower() for k in ("heading", "title", "标题")))
    if is_heading and (fl_chars > 0 or fl_dxa > 0):
        findings.append(
            {
                "code": "heading_direct_indent",
                "severity": "error",
                "location": location,
                "detail": f"Heading [{pstyle}] has direct first-line indent (firstLineChars={fl_chars}, firstLine={fl_dxa})",
            }
        )
    if fl_chars > 0 and fl_dxa > 0:
        findings.append(
            {
                "code": "mixed_first_line_indent",
                "severity": "error",
                "location": location,
                "detail": f"Paragraph mixes firstLineChars={fl_chars} with physical firstLine={fl_dxa}",
            }
        )
    return findings


def inspect_docx(docx_path: Path, *, max_chars: int = 70, audit: bool = False) -> dict[str, Any]:
    """Return a structured structural map of sections, styles, paragraphs, tables, and images."""
    audit_findings: list[dict[str, Any]] = []
    with zipfile.ZipFile(docx_path, "r") as zf:
        doc_root, _ = parse_xml(zf.read("word/document.xml"))
        styles_map: dict[str, dict[str, Any]] = {}
        if "word/styles.xml" in zf.namelist():
            s_root, _ = parse_xml(zf.read("word/styles.xml"))
            based_on_map: dict[str, str] = {}
            for st in s_root.findall("w:style", NS):
                sid = st.get(qn("w:styleId"))
                if not sid:
                    continue
                name_el = st.find("w:name", NS)
                based_el = st.find("w:basedOn", NS)
                rf = st.find("./w:rPr/w:rFonts", NS)
                sz_el = st.find("./w:rPr/w:sz", NS)
                ol_el = st.find("./w:pPr/w:outlineLvl", NS)
                if based_el is not None and based_el.get(qn("w:val")):
                    based_on_map[sid] = based_el.get(qn("w:val"))
                styles_map[sid] = {
                    "name": name_el.get(qn("w:val")) if name_el is not None else sid,
                    "type": st.get(qn("w:type")) or "",
                    "font_cjk": rf.get(qn("w:eastAsia")) if rf is not None else None,
                    "font_latin": rf.get(qn("w:ascii")) if rf is not None else None,
                    "size_pt": round(int(sz_el.get(qn("w:val"))) / 2.0, 1) if (sz_el is not None and sz_el.get(qn("w:val"))) else None,
                    "outline_lvl": int(ol_el.get(qn("w:val"))) if (ol_el is not None and ol_el.get(qn("w:val"))) else None,
                }
            # Resolve inherited outlineLvl through w:basedOn chains
            for sid, info_st in styles_map.items():
                if info_st["outline_lvl"] is not None:
                    continue
                seen_s: set[str] = {sid}
                cur_s = based_on_map.get(sid)
                while cur_s and cur_s not in seen_s and cur_s in styles_map:
                    seen_s.add(cur_s)
                    if styles_map[cur_s]["outline_lvl"] is not None:
                        info_st["outline_lvl"] = styles_map[cur_s]["outline_lvl"]
                        break
                    cur_s = based_on_map.get(cur_s)

        rel_targets: dict[str, str] = {}
        if "word/_rels/document.xml.rels" in zf.namelist():
            r_root, _ = parse_xml(zf.read("word/_rels/document.xml.rels"))
            for rel in r_root.findall(f"{{{REL_NS}}}Relationship"):
                rel_targets[rel.get("Id", "")] = rel.get("Target", "")

        if audit:
            dirty_attr = qn("w:dirty")
            for member in sorted(zf.namelist()):
                if member in ("word/document.xml", "word/footnotes.xml", "word/endnotes.xml") or (
                    member.startswith(("word/header", "word/footer")) and member.endswith(".xml")
                ):
                    m_root = doc_root if member == "word/document.xml" else parse_xml(zf.read(member))[0]
                    dirty_cnt = sum(
                        1
                        for fld in m_root.findall(f".//{{{W_NS}}}fldChar")
                        if (fld.get(dirty_attr) or "").lower() in ("true", "1")
                    )
                    if dirty_cnt:
                        audit_findings.append(
                            {
                                "code": "dirty_field",
                                "severity": "error",
                                "location": member,
                                "detail": f"Found {dirty_cnt} w:fldChar[@w:dirty] trigger(s)",
                            }
                        )
                    if member == "word/footnotes.xml":
                        for note in m_root.findall("w:footnote", NS):
                            nid = note.get(qn("w:id")) or "?"
                            audit_findings.extend(_audit_story_fields(note, f"{member}#id={nid}"))
                    elif member == "word/endnotes.xml":
                        for note in m_root.findall("w:endnote", NS):
                            nid = note.get(qn("w:id")) or "?"
                            audit_findings.extend(_audit_story_fields(note, f"{member}#id={nid}"))
                    else:
                        audit_findings.extend(_audit_story_fields(m_root, member))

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

            if audit:
                audit_findings.extend(_audit_paragraph_style_and_indent(child, f"P[{p_idx}]", styles_map))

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
            if audit:
                for r_i, tr in enumerate(rows):
                    for c_i, tc in enumerate(tr.findall("w:tc", NS)):
                        for tp_i, tp in enumerate(tc.findall(".//w:p", NS)):
                            audit_findings.extend(
                                _audit_paragraph_style_and_indent(tp, f"T[{t_idx}].R[{r_i}].C[{c_i}].P[{tp_i}]", styles_map)
                            )
            t_idx += 1

        elif child.tag == qn("w:sectPr"):
            sections.append(_parse_section(child, len(sections)))

    active_styles = {sid: styles_map[sid] for sid in sorted(used_styles) if sid in styles_map}
    result: dict[str, Any] = {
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
    if audit:
        err_cnt = sum(1 for f in audit_findings if f.get("severity", "error") == "error")
        warn_cnt = len(audit_findings) - err_cnt
        result["audit"] = {
            "ok": err_cnt == 0,
            "count": len(audit_findings),
            "errors": err_cnt,
            "warnings": warn_cnt,
            "findings": audit_findings,
        }
    return result


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="Inspect a .docx structural outline, styles, tables, and image sizes.")
    ap.add_argument("docx", type=Path)
    ap.add_argument("--max-chars", type=int, default=70)
    ap.add_argument("--audit", action="store_true", help="Also run lightweight OOXML hygiene audit (heading indents, mixed indents, broken/fragmented REF fields, missing styleIds, dirty fields).")
    ap.add_argument("--json", action="store_true", dest="as_json")
    args = ap.parse_args(argv)

    info = inspect_docx(args.docx.resolve(), max_chars=args.max_chars, audit=args.audit)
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
    if args.audit and "audit" in info:
        aud = info["audit"]
        aud_status = (
            f"PASS (0 errors, {aud['warnings']} warning(s))"
            if aud["ok"]
            else f"FAIL ({aud['errors']} error(s), {aud['warnings']} warning(s))"
        )
        print(f"\nOOXML Audit: {aud_status}")
        for fnd in aud["findings"]:
            sev = fnd.get("severity", "error").upper()
            print(f"  [{sev}:{fnd['code']}] {fnd['location']}: {fnd['detail']}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
