#!/usr/bin/env python3
"""Template classifier & Style DNA analyzer for .docx, .dotx, and .pdf files (`nwp analyze`)."""

from __future__ import annotations

import argparse
import json
import re
import subprocess
import sys
import zipfile
from collections import Counter
from pathlib import Path
from typing import Any
import xml.etree.ElementTree as ET

from form_filler import detect_form_slots_from_root
from nwp_paths import find_poppler_tool, render_pdf_previews
from ooxml_utils import NS, REL_NS, W_NS, parse_xml, qn

DXA_PER_CM = 1440.0 / 2.54
PT_PER_CM = 72.0 / 2.54
JINJA_VAR_RE = re.compile(r"\{\{\s*([A-Za-z_][\w.\[\]]*)\s*(?:\|[^}]*)?\}\}")
JINJA_TAG_RE = re.compile(r"\{%(?:tr|p|tc|r)?\s*(for\s+[^%]+|if\s+[^%]+)\s*%\}")

ROLE_NAME_HINTS: dict[str, tuple[str, ...]] = {
    "body": ("normal", "body text", "bodytext", "正文", "正文文本", "论文正文"),
    "h1": ("heading 1", "heading1", "标题 1", "标题1", "一级标题", "章标题"),
    "h2": ("heading 2", "heading2", "标题 2", "标题2", "二级标题", "节标题"),
    "h3": ("heading 3", "heading3", "标题 3", "标题3", "三级标题"),
    "h4": ("heading 4", "heading4", "标题 4", "标题4", "四级标题"),
    "title": ("title", "标题", "论文题目", "文档标题"),
    "subtitle": ("subtitle", "副标题"),
    "table_caption": ("table caption", "tablecaption", "表题", "表格标题"),
    "image_caption": ("caption", "image caption", "imagecaption", "图题", "题注"),
    "blockquote": ("quote", "block text", "blocktext", "引用", "摘要"),
}


def _dxa_to_cm(val: int | None) -> float | None:
    return round(val / DXA_PER_CM, 2) if val is not None else None


def _extract_rpr_dict(rpr: ET.Element | None) -> dict[str, Any]:
    out: dict[str, Any] = {}
    if rpr is None:
        return out
    rf = rpr.find("w:rFonts", NS)
    if rf is not None:
        if rf.get(qn("w:eastAsia")):
            out["font_cjk"] = rf.get(qn("w:eastAsia"))
        if rf.get(qn("w:ascii")):
            out["font_latin"] = rf.get(qn("w:ascii"))
        elif rf.get(qn("w:hAnsi")):
            out["font_latin"] = rf.get(qn("w:hAnsi"))
    sz = rpr.find("w:sz", NS)
    if sz is not None and sz.get(qn("w:val")):
        try:
            out["size_half_pt"] = int(sz.get(qn("w:val")))
            out["size_pt"] = round(out["size_half_pt"] / 2.0, 1)
        except ValueError:
            pass
    col = rpr.find("w:color", NS)
    if col is not None and col.get(qn("w:val")) and col.get(qn("w:val")).lower() != "auto":
        out["color"] = col.get(qn("w:val")).upper()
    b = rpr.find("w:b", NS)
    if b is not None:
        out["bold"] = (b.get(qn("w:val")) or "1").lower() not in ("0", "false")
    it = rpr.find("w:i", NS)
    if it is not None:
        out["italic"] = (it.get(qn("w:val")) or "1").lower() not in ("0", "false")
    return out


def _extract_ppr_dict(ppr: ET.Element | None) -> dict[str, Any]:
    out: dict[str, Any] = {}
    if ppr is None:
        return out
    jc = ppr.find("w:jc", NS)
    if jc is not None and jc.get(qn("w:val")):
        out["align"] = jc.get(qn("w:val"))
    sp = ppr.find("w:spacing", NS)
    if sp is not None:
        for attr, key in (("w:before", "before"), ("w:after", "after"), ("w:line", "line")):
            if sp.get(qn(attr)):
                try:
                    out[key] = int(sp.get(qn(attr)))
                except ValueError:
                    pass
        if sp.get(qn("w:lineRule")):
            out["line_rule"] = sp.get(qn("w:lineRule"))
    ind = ppr.find("w:ind", NS)
    if ind is not None:
        if ind.get(qn("w:firstLineChars")):
            try:
                out["first_line_chars"] = int(ind.get(qn("w:firstLineChars")))
            except ValueError:
                pass
        if ind.get(qn("w:firstLine")):
            try:
                out["first_line_dxa"] = int(ind.get(qn("w:firstLine")))
            except ValueError:
                pass
    ol = ppr.find("w:outlineLvl", NS)
    if ol is not None and ol.get(qn("w:val")):
        try:
            out["outline_lvl"] = int(ol.get(qn("w:val")))
        except ValueError:
            pass
    if ppr.find("w:numPr", NS) is not None:
        out["has_numbering"] = True
    if ppr.find("w:pageBreakBefore", NS) is not None:
        out["page_break_before"] = True
    return out


def _resolve_styles(styles_root: ET.Element) -> tuple[dict[str, Any], dict[str, dict[str, Any]]]:
    """Resolve docDefaults + inheritance chains across all paragraph styles."""
    doc_defaults: dict[str, Any] = {}
    dd = styles_root.find("w:docDefaults", NS)
    if dd is not None:
        doc_defaults.update(_extract_rpr_dict(dd.find("./w:rPrDefault/w:rPr", NS)))
        doc_defaults.update(_extract_ppr_dict(dd.find("./w:pPrDefault/w:pPr", NS)))

    raw_styles: dict[str, dict[str, Any]] = {}
    for st in styles_root.findall("w:style", NS):
        if st.get(qn("w:type")) != "paragraph":
            continue
        sid = st.get(qn("w:styleId"))
        if not sid:
            continue
        name_el = st.find("w:name", NS)
        based_el = st.find("w:basedOn", NS)
        raw_styles[sid] = {
            "style_id": sid,
            "name": name_el.get(qn("w:val")) if name_el is not None else sid,
            "based_on": based_el.get(qn("w:val")) if based_el is not None else None,
            "is_default": (st.get(qn("w:default")) or "0") in ("1", "true"),
            "props": {**_extract_rpr_dict(st.find("w:rPr", NS)), **_extract_ppr_dict(st.find("w:pPr", NS))},
        }

    resolved: dict[str, dict[str, Any]] = {}

    def resolve_one(sid: str, seen: set[str] | None = None) -> dict[str, Any]:
        if sid in resolved:
            return resolved[sid]
        seen = seen or set()
        if sid in seen or sid not in raw_styles:
            return dict(doc_defaults)
        seen.add(sid)
        entry = raw_styles[sid]
        base = resolve_one(entry["based_on"], seen) if entry["based_on"] else dict(doc_defaults)
        merged = {**base, **entry["props"]}
        merged["style_id"] = sid
        merged["name"] = entry["name"]
        merged["is_default"] = entry["is_default"]
        resolved[sid] = merged
        return merged

    for sid in raw_styles:
        resolve_one(sid)

    return doc_defaults, resolved


def _infer_style_map(resolved_styles: dict[str, dict[str, Any]], body: ET.Element | None = None) -> dict[str, str]:
    """Map semantic roles (body, h1..h4, title, subtitle, caption, blockquote) to template styleIds.

    Prefers styles actually used in `document.xml` (and custom localized styles like `论文正文` / `一级标题`)
    over unused built-in fallback styles like `Normal` or `Heading1`.
    """
    role_map: dict[str, str] = {}

    # Count actual paragraph style usage in document.xml (paragraphs omitting w:pStyle inherit the default style)
    default_para_sid = next((sid for sid, info in resolved_styles.items() if info.get("is_default")), None)
    used_counts: Counter[str] = Counter()
    prose_counts: Counter[str] = Counter()
    if body is not None:
        for p in body.findall("w:p", NS):
            ps = p.find("./w:pPr/w:pStyle", NS)
            sid = (ps.get(qn("w:val")) if ps is not None else None) or default_para_sid
            if sid:
                used_counts[sid] += 1
                if len("".join(p.itertext()).strip()) >= 20:
                    prose_counts[sid] += 1

    def _pick_best(candidates: list[str], *, prefer_prose: bool = False) -> str | None:
        if not candidates:
            return None
        generic_fallbacks = {"normal", "heading1", "heading2", "heading3", "heading4"}

        def score(sid: str) -> tuple[int, int, int]:
            usage = prose_counts.get(sid, 0) if prefer_prose else used_counts.get(sid, 0)
            is_specific = 1 if sid.lower() not in generic_fallbacks else 0
            return (1 if usage > 0 else 0, usage, is_specific)

        return max(candidates, key=score)

    # 1. Exact/localized name & styleId match (ranking used & custom-specific styles highest)
    for role, hints in ROLE_NAME_HINTS.items():
        hint_set = {h.lower() for h in hints}
        cands = [
            sid
            for sid, info in resolved_styles.items()
            if sid.lower() in hint_set or info["name"].strip().lower() in hint_set
        ]
        chosen = _pick_best(cands, prefer_prose=(role == "body"))
        if chosen:
            role_map[role] = chosen

    # 2. Fill headings via outlineLvl (0..3 -> h1..h4) when localized names didn't match
    for lvl, role in ((0, "h1"), (1, "h2"), (2, "h3"), (3, "h4")):
        if role not in role_map:
            cands = [
                sid
                for sid, info in resolved_styles.items()
                if info.get("outline_lvl") == lvl and "toc" not in info["name"].lower()
            ]
            chosen = _pick_best(cands)
            if chosen:
                role_map[role] = chosen

    # 3. Fallback body style to most-used prose style or default paragraph style
    if "body" not in role_map:
        heading_sids = {role_map.get(k) for k in ("h1", "h2", "h3", "h4", "title", "subtitle")}
        non_hdr_prose = [(sid, cnt) for sid, cnt in prose_counts.items() if sid not in heading_sids]
        if non_hdr_prose:
            role_map["body"] = max(non_hdr_prose, key=lambda x: x[1])[0]
        else:
            for sid, info in resolved_styles.items():
                if info.get("is_default"):
                    role_map["body"] = sid
                    break

    return role_map


def _detect_direct_body_format(body: ET.Element) -> dict[str, Any]:
    """Sample body paragraphs in document.xml to detect direct formatting when styles weren't used."""
    cjk_fonts: Counter[str] = Counter()
    latin_fonts: Counter[str] = Counter()
    sizes: Counter[int] = Counter()
    lines: Counter[tuple[int, str]] = Counter()

    for p in body.findall("w:p", NS):
        txt = "".join(p.itertext()).strip()
        if len(txt) < 15:
            continue
        ppr = p.find("w:pPr", NS)
        if ppr is not None:
            ps = ppr.find("w:pStyle", NS)
            sid = (ps.get(qn("w:val")) or "") if ps is not None else ""
            if any(k in sid.lower() for k in ("heading", "title", "toc", "标题")):
                continue
            sp = ppr.find("w:spacing", NS)
            if sp is not None and sp.get(qn("w:line")):
                try:
                    lines[(int(sp.get(qn("w:line"))), sp.get(qn("w:lineRule")) or "auto")] += 1
                except ValueError:
                    pass
        for r in p.findall("w:r", NS):
            rpr = _extract_rpr_dict(r.find("w:rPr", NS))
            if "font_cjk" in rpr:
                cjk_fonts[rpr["font_cjk"]] += 1
            if "font_latin" in rpr:
                latin_fonts[rpr["font_latin"]] += 1
            if "size_half_pt" in rpr:
                sizes[rpr["size_half_pt"]] += 1

    out: dict[str, Any] = {}
    if cjk_fonts:
        out["font_cjk"] = cjk_fonts.most_common(1)[0][0]
    if latin_fonts:
        out["font_latin"] = latin_fonts.most_common(1)[0][0]
    if sizes:
        sz = sizes.most_common(1)[0][0]
        out["size_half_pt"] = sz
        out["size_pt"] = round(sz / 2.0, 1)
    if lines:
        lv, lr = lines.most_common(1)[0][0]
        out["line"] = lv
        out["line_rule"] = lr
    return out


def _detect_dominant_table_style(body: ET.Element) -> str:
    grid_votes = 0
    booktabs_votes = 0
    for tbl in body.findall("w:tbl", NS):
        bdr = tbl.find("./w:tblPr/w:tblBorders", NS)
        if bdr is None:
            continue
        iv = bdr.find("w:insideV", NS)
        left = bdr.find("w:left", NS)
        has_vert = (iv is not None and (iv.get(qn("w:val")) or "none") != "none") or (
            left is not None and (left.get(qn("w:val")) or "none") != "none"
        )
        if has_vert:
            grid_votes += 1
        else:
            booktabs_votes += 1
    if grid_votes > booktabs_votes:
        return "grid"
    return "booktabs"


def _analyze_docx_or_dotx(file_path: Path) -> dict[str, Any]:
    with zipfile.ZipFile(file_path, "r") as zf:
        names = set(zf.namelist())
        doc_root, _ = parse_xml(zf.read("word/document.xml"))
        styles_root = parse_xml(zf.read("word/styles.xml"))[0] if "word/styles.xml" in names else None
        settings_root = parse_xml(zf.read("word/settings.xml"))[0] if "word/settings.xml" in names else None

        # Scan Jinja2 tags across document + headers + footers
        jinja_vars: set[str] = set()
        jinja_tags: set[str] = set()
        for member in names:
            if member == "word/document.xml" or (
                member.startswith(("word/header", "word/footer")) and member.endswith(".xml")
            ):
                txt = "".join(ET.fromstring(zf.read(member)).itertext())
                jinja_vars.update(JINJA_VAR_RE.findall(txt))
                jinja_tags.update(t.strip() for t in JINJA_TAG_RE.findall(txt))

        # Check headers/footers and embedded header logos
        hdr_parts = sorted(n for n in names if n.startswith("word/header") and n.endswith(".xml"))
        ftr_parts = sorted(n for n in names if n.startswith("word/footer") and n.endswith(".xml"))
        header_has_images = any(
            (b"<w:drawing" in zf.read(hp) or b"<v:imagedata" in zf.read(hp)) for hp in hdr_parts
        )
        media_files = sorted(n for n in names if n.startswith("word/media/"))

    body = doc_root.find("w:body", NS)
    if body is None:
        raise ValueError("Invalid Word package: missing w:body")

    # Sections & page layout (use last sectPr as body section)
    sect_prs = body.findall(".//w:sectPr", NS)
    body_sect = body.find("w:sectPr", NS)
    if body_sect is None and sect_prs:
        body_sect = sect_prs[-1]
    page_info: dict[str, Any] = {
        "width_dxa": 11906,
        "height_dxa": 16838,
        "margin_top_dxa": 1440,
        "margin_bottom_dxa": 1440,
        "margin_left_dxa": 1800,
        "margin_right_dxa": 1800,
        "header_dxa": 851,
        "footer_dxa": 992,
        "orientation": "portrait",
        "different_first_page": False,
        "odd_even_headers": settings_root is not None and settings_root.find(f".//{{{W_NS}}}evenAndOddHeaders") is not None,
    }
    if body_sect is not None:
        pg_sz = body_sect.find("w:pgSz", NS)
        pg_mar = body_sect.find("w:pgMar", NS)
        if pg_sz is not None:
            if pg_sz.get(qn("w:w")):
                page_info["width_dxa"] = int(pg_sz.get(qn("w:w")))
            if pg_sz.get(qn("w:h")):
                page_info["height_dxa"] = int(pg_sz.get(qn("w:h")))
            page_info["orientation"] = pg_sz.get(qn("w:orient")) or (
                "landscape" if page_info["width_dxa"] > page_info["height_dxa"] else "portrait"
            )
        if pg_mar is not None:
            for attr, key in (
                ("w:top", "margin_top_dxa"),
                ("w:bottom", "margin_bottom_dxa"),
                ("w:left", "margin_left_dxa"),
                ("w:right", "margin_right_dxa"),
                ("w:header", "header_dxa"),
                ("w:footer", "footer_dxa"),
                ("w:gutter", "gutter_dxa"),
            ):
                if pg_mar.get(qn(attr)):
                    page_info[key] = int(pg_mar.get(qn(attr)))
        page_info["different_first_page"] = body_sect.find("w:titlePg", NS) is not None

    page_info["width_cm"] = _dxa_to_cm(page_info["width_dxa"])
    page_info["height_cm"] = _dxa_to_cm(page_info["height_dxa"])
    page_info["margins_cm"] = {
        "top": _dxa_to_cm(page_info["margin_top_dxa"]),
        "bottom": _dxa_to_cm(page_info["margin_bottom_dxa"]),
        "left": _dxa_to_cm(page_info["margin_left_dxa"]),
        "right": _dxa_to_cm(page_info["margin_right_dxa"]),
    }

    doc_defaults, resolved_styles = _resolve_styles(styles_root) if styles_root is not None else ({}, {})
    style_map = _infer_style_map(resolved_styles, body)
    direct_body = _detect_direct_body_format(body)
    form_info = detect_form_slots_from_root(doc_root)
    dom_table_style = _detect_dominant_table_style(body)

    auto_numbered_headings = [
        lvl for lvl in ("h1", "h2", "h3", "h4") if lvl in style_map and resolved_styles.get(style_map[lvl], {}).get("has_numbering")
    ]

    # Prose vs table heuristic for template classification
    top_paras = [el for el in list(body) if el.tag == qn("w:p")]
    top_tables = [el for el in list(body) if el.tag == qn("w:tbl")]
    prose_paras = [p for p in top_paras if len("".join(p.itertext()).strip()) >= 25]
    heading_paras = [
        p
        for p in top_paras
        if (p.find("./w:pPr/w:pStyle", NS) is not None)
        and (p.find("./w:pPr/w:pStyle", NS).get(qn("w:val")) in {style_map.get(k) for k in ("h1", "h2", "h3", "h4")})
    ]

    has_frontmatter = len(sect_prs) >= 2

    # Classify template kind
    reasons: list[str] = []
    if jinja_vars or jinja_tags:
        kind = "docxtpl_template"
        recommended = "nwp fill --template <file> --data <data.json> --out <out.docx>"
        reasons.append(f"Detected {len(jinja_vars)} Jinja2 variable(s) and {len(jinja_tags)} control tag(s)")
    elif (
        form_info["fillable_slot_count"] >= 2
        and len(prose_paras) <= 3
        and len(heading_paras) <= 1
        and len(top_tables) >= 1
    ):
        kind = "fixed_form"
        recommended = "nwp fill-form <file> --data <slots.json> --out <out.docx>"
        reasons.append(
            f"Detected {form_info['fillable_slot_count']} fillable blank slot(s) across {len(top_tables)} form table(s) with minimal prose"
        )
    else:
        kind = "style_and_shell_template"
        recommended = "nwp build <input.md> --from-template <file> --out <out.docx>" + (
            " --keep-frontmatter" if has_frontmatter else ""
        )
        reasons.append(
            f"Document/shell template ({len(sect_prs)} section(s), {len(resolved_styles)} paragraph style(s), "
            f"{len(hdr_parts)} header(s), {len(ftr_parts)} footer(s))"
        )

    role_profiles = {
        role: resolved_styles[sid] for role, sid in style_map.items() if sid in resolved_styles
    }

    return {
        "file": str(file_path),
        "format": file_path.suffix.lower().lstrip("."),
        "kind": kind,
        "recommended_command": recommended,
        "reasons": reasons,
        "sections_count": len(sect_prs),
        "has_frontmatter": has_frontmatter,
        "headers": hdr_parts,
        "footers": ftr_parts,
        "header_has_images": header_has_images,
        "media_count": len(media_files),
        "page": page_info,
        "style_map": style_map,
        "role_profiles": role_profiles,
        "direct_body_format": direct_body,
        "dominant_table_style": dom_table_style,
        "auto_numbered_headings": auto_numbered_headings,
        "docxtpl": {
            "variables": sorted(jinja_vars),
            "tags": sorted(jinja_tags),
        },
        "form_slots": form_info,
    }


def _clean_pdf_font_name(raw: str) -> str:
    # Strip 6-letter PDF subset prefix like ABCDEF+NotoSerifSC-Regular
    return re.sub(r"^[A-Z]{6}\+", "", raw.strip())


def _analyze_pdf(file_path: Path, *, preview_dir: Path | None = None) -> dict[str, Any]:
    pdfinfo_bin = find_poppler_tool("pdfinfo")
    pdffonts_bin = find_poppler_tool("pdffonts")
    pdftotext_bin = find_poppler_tool("pdftotext")
    if not pdfinfo_bin:
        raise RuntimeError("poppler (`pdfinfo`) not found; install poppler to analyze PDF references.")

    # 1. Page count & size via pdfinfo
    info_out = subprocess.check_output([pdfinfo_bin, str(file_path)], text=True, errors="ignore")
    pages = 1
    w_pt, h_pt = 595.28, 841.89
    for line in info_out.splitlines():
        if line.startswith("Pages:"):
            pages = int(line.split(":", 1)[1].strip())
        elif line.startswith("Page size:"):
            m = re.search(r"([0-9.]+)\s*x\s*([0-9.]+)\s*pts", line)
            if m:
                w_pt, h_pt = float(m.group(1)), float(m.group(2))

    w_cm, h_cm = round(w_pt / PT_PER_CM, 2), round(h_pt / PT_PER_CM, 2)
    orientation = "landscape" if w_pt > h_pt else "portrait"
    short_cm, long_cm = sorted((w_cm, h_cm))
    if abs(short_cm - 21.0) < 0.6 and abs(long_cm - 29.7) < 0.6:
        page_preset = "A4"
    elif abs(short_cm - 21.59) < 0.6 and abs(long_cm - 27.94) < 0.6:
        page_preset = "Letter"
    elif abs(short_cm - 18.2) < 0.6 and abs(long_cm - 25.7) < 0.6:
        page_preset = "B5"
    else:
        page_preset = "Custom"

    # 2. Fonts via pdffonts
    fonts_clean: list[str] = []
    if pdffonts_bin:
        f_out = subprocess.check_output([pdffonts_bin, str(file_path)], text=True, errors="ignore")
        seen_f: set[str] = set()
        for line in f_out.splitlines()[2:]:
            parts = line.split()
            if parts:
                fn = _clean_pdf_font_name(parts[0])
                if fn and fn not in seen_f:
                    seen_f.add(fn)
                    fonts_clean.append(fn)

    # 3. Empirical margins & font sizes via pdftotext -bbox-layout
    margins_cm: dict[str, float] = {"top": 2.5, "bottom": 2.5, "left": 2.5, "right": 2.5}
    body_size_pt: float | None = None
    heading_sizes_pt: list[float] = []
    if pdftotext_bin:
        last_page = min(pages, 6)
        bbox_xml = subprocess.check_output(
            [pdftotext_bin, "-f", "1", "-l", str(last_page), "-bbox-layout", str(file_path), "-"],
            text=True,
            errors="ignore",
        )
        # Parse per-page <page width="..." height="..."> blocks so mixed-size/orientation pages use their own bands
        page_re = re.compile(r'<page\s+width="([0-9.]+)"\s+height="([0-9.]+)">(.*?)</page>', flags=re.S)
        word_re = re.compile(
            r'<word\s+xMin="([0-9.]+)"\s+yMin="([0-9.]+)"\s+xMax="([0-9.]+)"\s+yMax="([0-9.]+)">([^<]*)</word>'
        )
        body_lefts: list[float] = []
        body_rights: list[float] = []
        body_tops: list[float] = []
        body_bottoms: list[float] = []
        body_heights: Counter[float] = Counter()
        all_lefts: list[float] = []
        all_rights: list[float] = []
        all_tops: list[float] = []
        all_bottoms: list[float] = []
        all_heights: Counter[float] = Counter()

        page_blocks = [(float(pm.group(1)), float(pm.group(2)), pm.group(3)) for pm in page_re.finditer(bbox_xml)]
        if not page_blocks:
            page_blocks = [(w_pt, h_pt, bbox_xml)]

        for pw, ph, chunk_xml in page_blocks:
            hdr_band = ph * 0.065
            ftr_band = ph * 0.935
            for m in word_re.finditer(chunk_xml):
                x0, y0, x1, y1, txt = float(m.group(1)), float(m.group(2)), float(m.group(3)), float(m.group(4)), m.group(5)
                t_clean = txt.strip()
                if not t_clean:
                    continue
                l_dist, r_dist, t_dist, b_dist = x0, max(0.0, pw - x1), y0, max(0.0, ph - y1)
                all_lefts.append(l_dist)
                all_rights.append(r_dist)
                all_tops.append(t_dist)
                all_bottoms.append(b_dist)
                # CJK PDF glyph bboxes include generous ascender/descender padding (~1.43x nominal pt)
                scale = 0.70 if re.search(r"[\u4e00-\u9fff]", t_clean) else 0.80
                h_est = round(((y1 - y0) * scale) * 2.0) / 2.0
                if 6.0 <= h_est <= 36.0:
                    all_heights[h_est] += len(t_clean)
                in_body_band = (y0 >= hdr_band) and (y1 <= ftr_band)
                if in_body_band:
                    body_lefts.append(l_dist)
                    body_rights.append(r_dist)
                    body_tops.append(t_dist)
                    body_bottoms.append(b_dist)
                    if 6.0 <= h_est <= 36.0:
                        body_heights[h_est] += len(t_clean)

        lefts = body_lefts or all_lefts
        rights = body_rights or all_rights
        tops = body_tops or all_tops
        bottoms = body_bottoms or all_bottoms
        heights = body_heights or all_heights
        if lefts and tops:
            lefts.sort()
            rights.sort()
            tops.sort()
            bottoms.sort()
            p02 = max(0, int(len(lefts) * 0.02))
            p05 = max(0, int(len(rights) * 0.05))
            top_cm = round(max(0.8, tops[0] / PT_PER_CM), 2)
            raw_bottom_cm = round(max(0.8, bottoms[0] / PT_PER_CM), 2)
            margins_cm = {
                "left": round(max(0.8, lefts[p02] / PT_PER_CM), 2),
                "right": round(max(0.8, rights[p05] / PT_PER_CM), 2),
                "top": top_cm,
                "bottom": raw_bottom_cm if raw_bottom_cm <= 5.0 else top_cm,
            }
        if heights:
            body_size_pt = heights.most_common(1)[0][0]
            heading_sizes_pt = sorted(
                {sz for sz, cnt in heights.items() if sz >= body_size_pt + 1.5 and cnt >= 2},
                reverse=True,
            )[:4]

    preview_pages: list[str] = []
    if preview_dir is not None:
        preview_pages = [str(p) for p in render_pdf_previews(file_path, preview_dir, dpi=130)]

    # Build starter style_override candidate
    suggested_override: dict[str, Any] = {
        "page": {
            "size": page_preset if page_preset != "Custom" else "A4",
            "orientation": orientation,
            "margin_top": f"{margins_cm['top']}cm",
            "margin_bottom": f"{margins_cm['bottom']}cm",
            "margin_left": f"{margins_cm['left']}cm",
            "margin_right": f"{margins_cm['right']}cm",
        },
        "body": {
            "size": f"{body_size_pt or 10.5}pt",
        },
    }
    if heading_sizes_pt:
        suggested_override["headings"] = {}
        for idx, hsz in enumerate(heading_sizes_pt[:3], start=1):
            suggested_override["headings"][f"h{idx}"] = {"size": f"{hsz}pt"}

    return {
        "file": str(file_path),
        "format": "pdf",
        "kind": "pdf_reference",
        "recommended_command": "Inspect preview PNGs using your image-viewing tool, refine suggested_style_override into style_override.json, then run `nwp build <input.md> --style-override style_override.json --out <out.docx>`",
        "pages": pages,
        "page": {
            "preset": page_preset,
            "width_cm": w_cm,
            "height_cm": h_cm,
            "orientation": orientation,
            "margins_cm": margins_cm,
        },
        "fonts": fonts_clean,
        "estimated_body_size_pt": body_size_pt,
        "estimated_heading_sizes_pt": heading_sizes_pt,
        "suggested_style_override": suggested_override,
        "preview_pages": preview_pages,
    }


def analyze_template(file_path: Path, *, preview_dir: Path | None = None) -> dict[str, Any]:
    ext = file_path.suffix.lower()
    if ext in (".docx", ".dotx"):
        return _analyze_docx_or_dotx(file_path)
    if ext == ".pdf":
        return _analyze_pdf(file_path, preview_dir=preview_dir)
    raise ValueError(f"Unsupported template format: {ext} (supported: .docx, .dotx, .pdf)")


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="Analyze a user-uploaded .docx, .dotx, or .pdf template.")
    ap.add_argument("template_file", type=Path)
    ap.add_argument("--preview-dir", type=Path, default=None, help="For PDF inputs, render sample pages to PNG.")
    ap.add_argument("--emit-override", type=Path, default=None, help="For PDF inputs, write suggested style_override JSON.")
    ap.add_argument("--json", action="store_true", dest="as_json")
    args = ap.parse_args(argv)

    info = analyze_template(
        args.template_file.resolve(),
        preview_dir=args.preview_dir.resolve() if args.preview_dir else None,
    )
    if args.emit_override and info.get("suggested_style_override"):
        args.emit_override.parent.mkdir(parents=True, exist_ok=True)
        args.emit_override.write_text(
            json.dumps(info["suggested_style_override"], ensure_ascii=False, indent=2),
            encoding="utf-8",
        )

    if args.as_json:
        print(json.dumps(info, ensure_ascii=False, indent=2))
        return 0

    print(f"Template : {info['file']} ({info['format'].upper()})")
    print(f"Kind     : {info['kind']}")
    print(f"Next step: {info['recommended_command']}")
    pg = info["page"]
    m = pg["margins_cm"]
    print(
        f"Page     : {pg['width_cm']}x{pg['height_cm']}cm ({pg['orientation']}) "
        f"margins(T/B/L/R)={m['top']}/{m['bottom']}/{m['left']}/{m['right']}cm"
    )

    if info["kind"] == "docxtpl_template":
        print(f"Variables: {info['docxtpl']['variables']}")
        if info["docxtpl"]["tags"]:
            print(f"Tags     : {info['docxtpl']['tags']}")
    elif info["kind"] == "fixed_form":
        slots = info["form_slots"]["slots"]
        print(f"Slots ({len(slots)}):")
        for s in slots:
            print(f"  {s['slot_id']} [{s['mode']}] label={s['label']!r} current={s['current_text']!r}")
        if info["form_slots"]["checkboxes"]:
            print(f"Checkboxes: {info['form_slots']['checkboxes']}")
    elif info["kind"] == "style_and_shell_template":
        print(
            f"Shell    : sections={info['sections_count']} frontmatter={info['has_frontmatter']} "
            f"headers={len(info['headers'])} (logos={info['header_has_images']}) footers={len(info['footers'])} "
            f"table_style={info['dominant_table_style']}"
        )
        print(f"StyleMap : {info['style_map']}")
        if info["auto_numbered_headings"]:
            print(f"AutoNums : {info['auto_numbered_headings']} (pass --strip-md-heading-nums if Markdown has manual numbers)")
        for role, prof in info["role_profiles"].items():
            print(
                f"  {role:14s} -> {prof['style_id']} ({prof['name']}): "
                f"cjk={prof.get('font_cjk')} latin={prof.get('font_latin')} size={prof.get('size_pt')}pt"
            )
    elif info["kind"] == "pdf_reference":
        print(f"Fonts    : {info['fonts'][:12]}")
        print(f"Sizes    : body≈{info['estimated_body_size_pt']}pt | headings≈{info['estimated_heading_sizes_pt']}pt")
        if info["preview_pages"]:
            print("Previews :")
            for p in info["preview_pages"]:
                print(f"  {p}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
