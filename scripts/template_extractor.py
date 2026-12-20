#!/usr/bin/env python3
"""High-fidelity Word (.docx / .dotx) template extractor, reference-shell builder, and front-matter splicer."""

from __future__ import annotations

import argparse
import copy
import json
import posixpath
import re
import shutil
import sys
import zipfile
from pathlib import Path
from typing import Any
import xml.etree.ElementTree as ET

from doc_patch import _replace_text_in_para
from nwp_paths import resolve_theme_path
from ooxml_utils import (
    CT_NS,
    NS,
    PPR_ORDER,
    R_NS,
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
    set_rpr,
    sort_children,
)
from style_spec import apply_style_overrides
from template_analyzer import analyze_template

DOTX_CONTENT_TYPES = {
    "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml",
    "application/vnd.ms-word.template.macroEnabledTemplate.main+xml",
}
DOCX_MAIN_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"

# Pandoc emitted style ID -> template semantic role
PANDOC_TO_ROLE = {
    "Normal": "body",
    "BodyText": "body",
    "FirstParagraph": "body",
    "Compact": "body",
    "Heading1": "h1",
    "Heading2": "h2",
    "Heading3": "h3",
    "Heading4": "h4",
    "Title": "title",
    "Subtitle": "subtitle",
    "TableCaption": "table_caption",
    "ImageCaption": "image_caption",
    "BlockText": "blockquote",
}

HEADING_NUM_PREFIX_RE = re.compile(
    r"^(#{1,4}\s+)(?:第[一二三四五六七八九十百0-9]+[章节篇部]\s*|[一二三四五六七八九十]+[、.．]\s*|\d+(?:\.\d+)*\.?\s+)"
)


def strip_markdown_heading_numbers(md_text: str) -> str:
    """Strip manual numbering prefixes from Markdown headings when the Word template uses auto-numbering."""
    out_lines: list[str] = []
    in_fence = False
    for line in md_text.splitlines():
        stripped = line.lstrip()
        if stripped.startswith(("```", "~~~")):
            in_fence = not in_fence
            out_lines.append(line)
            continue
        if not in_fence:
            line = HEADING_NUM_PREFIX_RE.sub(r"\1", line)
        out_lines.append(line)
    return "\n".join(out_lines) + ("\n" if md_text.endswith("\n") else "")


def _normalize_content_types_for_docx(ct_bytes: bytes) -> bytes:
    """Convert .dotx template main ContentType to standard .docx document main ContentType."""
    root, declared = parse_xml(ct_bytes)
    changed = False
    for el in root:
        if el.tag == f"{{{CT_NS}}}Override" and el.get("ContentType") in DOTX_CONTENT_TYPES:
            el.set("ContentType", DOCX_MAIN_CONTENT_TYPE)
            changed = True
    return serialize_xml(root, declared) if changed else ct_bytes


def _ensure_pandoc_bridge_styles(
    styles_bytes: bytes,
    style_map: dict[str, str],
    direct_body: dict[str, Any],
) -> bytes:
    """Ensure Pandoc's expected styleIds exist in the template's styles.xml and inherit from template styles."""
    root, declared = parse_xml(styles_bytes)
    existing_by_id: dict[str, ET.Element] = {}
    for st in root.findall("w:style", NS):
        sid = st.get(qn("w:styleId"))
        if sid:
            existing_by_id[sid] = st

    # If the template's body style lacks explicit font/size but sample body paragraphs used direct formatting,
    # promote that statistical direct formatting onto the body style so compiled body matches visually.
    body_sid = style_map.get("body")
    if body_sid and body_sid in existing_by_id and direct_body:
        b_st = existing_by_id[body_sid]
        b_rpr = get_or_create(b_st, "w:rPr")
        existing_rf = b_rpr.find("w:rFonts", NS)
        existing_sz = b_rpr.find("w:sz", NS)
        set_rpr(
            b_rpr,
            latin_font=direct_body.get("font_latin") if existing_rf is None else None,
            cjk_font=direct_body.get("font_cjk") if existing_rf is None else None,
            sz=direct_body.get("size_half_pt") if existing_sz is None else None,
        )
        sort_children(b_st, STYLE_ORDER)

    for pandoc_sid, role in PANDOC_TO_ROLE.items():
        target_sid = style_map.get(role)
        if not target_sid or target_sid == pandoc_sid:
            continue
        if pandoc_sid not in existing_by_id and target_sid in existing_by_id:
            st_el = make_el("w:style", {"w:type": "paragraph", "w:customStyle": "1", "w:styleId": pandoc_sid})
            st_el.append(make_el("w:name", {"w:val": pandoc_sid}))
            st_el.append(make_el("w:basedOn", {"w:val": target_sid}))
            root.append(st_el)
            existing_by_id[pandoc_sid] = st_el

    return serialize_xml(root, declared)


def _derive_theme_from_analysis(analysis: dict[str, Any]) -> dict[str, Any]:
    """Build a compatible theme dictionary reflecting the user template's true fonts, sizes, and page setup."""
    base = json.loads(resolve_theme_path("journal_general").read_text(encoding="utf-8"))
    pg = analysis["page"]
    base["name"] = "extracted_template"
    base["display_name"] = f"Extracted from {Path(analysis['file']).name}"
    base["page"].update(
        {
            "width_dxa": pg["width_dxa"],
            "height_dxa": pg["height_dxa"],
            "margin_top_dxa": pg["margin_top_dxa"],
            "margin_bottom_dxa": pg["margin_bottom_dxa"],
            "margin_left_dxa": pg["margin_left_dxa"],
            "margin_right_dxa": pg["margin_right_dxa"],
            "header_dxa": pg.get("header_dxa", 851),
            "footer_dxa": pg.get("footer_dxa", 992),
            "orientation": pg.get("orientation", "portrait"),
            "different_first_page": pg.get("different_first_page", False),
            "odd_even_headers": pg.get("odd_even_headers", False),
            "wide_bleed_dxa": 0,
        }
    )

    body_prof = {**analysis.get("direct_body_format", {}), **analysis.get("role_profiles", {}).get("body", {})}
    h1_prof = analysis.get("role_profiles", {}).get("h1", {})
    h2_prof = analysis.get("role_profiles", {}).get("h2", {})
    h3_prof = analysis.get("role_profiles", {}).get("h3", {})

    if body_prof.get("font_cjk"):
        base["fonts"]["cjk_body"] = body_prof["font_cjk"]
        base["fonts"]["cjk_callout"] = body_prof["font_cjk"]
    if body_prof.get("font_latin"):
        base["fonts"]["latin_body"] = body_prof["font_latin"]
        base["fonts"]["latin_callout"] = body_prof["font_latin"]
    if h1_prof.get("font_cjk") or h2_prof.get("font_cjk"):
        base["fonts"]["cjk_heading"] = h1_prof.get("font_cjk") or h2_prof.get("font_cjk")
    if h1_prof.get("font_latin") or h2_prof.get("font_latin"):
        base["fonts"]["latin_heading"] = h1_prof.get("font_latin") or h2_prof.get("font_latin")

    if body_prof.get("size_half_pt"):
        base["sizes_half_pt"]["body"] = body_prof["size_half_pt"]
        base["sizes_half_pt"]["list"] = body_prof["size_half_pt"]
    if h1_prof.get("size_half_pt"):
        base["sizes_half_pt"]["title"] = h1_prof["size_half_pt"]
    if h2_prof.get("size_half_pt"):
        base["sizes_half_pt"]["h2"] = h2_prof["size_half_pt"]
    if h3_prof.get("size_half_pt"):
        base["sizes_half_pt"]["h3"] = h3_prof["size_half_pt"]

    if body_prof.get("color"):
        base["colors"]["ink"] = body_prof["color"]
    if h1_prof.get("color"):
        base["colors"]["heading"] = h1_prof["color"]

    base["typography"]["table_style"] = analysis.get("dominant_table_style", "booktabs")
    base["typography"]["threeparttable"] = base["typography"]["table_style"] == "booktabs"
    if body_prof.get("line"):
        base["typography"]["body_line"] = body_prof["line"]
        base["typography"]["body_line_rule"] = body_prof.get("line_rule", "auto")
    if "first_line_chars" in body_prof:
        base["typography"]["first_line_chars"] = body_prof["first_line_chars"]

    return base


def extract_template_pack(template_path: Path, out_dir: Path) -> dict[str, Any]:
    """Extract a reusable template pack (reference_base.docx, template_profile.json, derived_theme.json)."""
    out_dir.mkdir(parents=True, exist_ok=True)
    analysis = analyze_template(template_path)
    if analysis["format"] not in ("docx", "dotx"):
        raise ValueError(f"extract-template requires .docx or .dotx, got: {template_path.suffix}")

    style_map = analysis["style_map"]
    direct_body = analysis.get("direct_body_format", {})
    pandoc_remap = {
        pandoc_sid: style_map[role]
        for pandoc_sid, role in PANDOC_TO_ROLE.items()
        if role in style_map and style_map[role] != pandoc_sid
    }

    ref_docx = out_dir / "reference_base.docx"
    with zipfile.ZipFile(template_path, "r") as zin, zipfile.ZipFile(ref_docx, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "[Content_Types].xml":
                data = _normalize_content_types_for_docx(data)
            elif item.filename == "word/settings.xml":
                s_root, s_ns = parse_xml(data)
                remove_children(s_root, ["w:updateFields"])
                sort_children(s_root, SETTINGS_ORDER)
                data = serialize_xml(s_root, s_ns)
            elif item.filename == "word/styles.xml":
                data = _ensure_pandoc_bridge_styles(data, style_map, direct_body)
            elif item.filename == "word/document.xml":
                # Keep empty body + ONLY the final body sectPr so Pandoc inherits template page/header/footer/logos
                d_root, d_ns = parse_xml(data)
                body = d_root.find("w:body", NS)
                if body is not None:
                    final_sect = body.find("w:sectPr", NS)
                    for ch in list(body):
                        body.remove(ch)
                    body.append(make_el("w:p"))
                    if final_sect is not None:
                        body.append(final_sect)
                data = serialize_xml(d_root, d_ns)
            zout.writestr(item, data)

    # Preserve normalized full template copy when front-matter splicing may be requested
    source_copy = out_dir / "source_template.docx"
    with zipfile.ZipFile(template_path, "r") as zin, zipfile.ZipFile(source_copy, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "[Content_Types].xml":
                data = _normalize_content_types_for_docx(data)
            zout.writestr(item, data)

    derived_theme = _derive_theme_from_analysis(analysis)
    theme_path = out_dir / "derived_theme.json"
    theme_path.write_text(json.dumps(derived_theme, ensure_ascii=False, indent=2), encoding="utf-8")

    profile = {
        "source_file": str(template_path),
        "reference_docx": str(ref_docx),
        "source_template_docx": str(source_copy),
        "derived_theme_json": str(theme_path),
        "style_map": style_map,
        "pandoc_style_remap": pandoc_remap,
        "auto_numbered_headings": analysis["auto_numbered_headings"],
        "has_frontmatter": analysis["has_frontmatter"],
        "sections_count": analysis["sections_count"],
        "dominant_table_style": analysis["dominant_table_style"],
        "page": analysis["page"],
    }
    profile_path = out_dir / "template_profile.json"
    profile_path.write_text(json.dumps(profile, ensure_ascii=False, indent=2), encoding="utf-8")
    return profile


def apply_overrides_to_reference_docx(
    ref_docx: Path,
    overrides: dict[str, Any],
    derived_theme: dict[str, Any],
    style_map: dict[str, str],
) -> None:
    """Surgically apply explicit user `--style-override` / `--set` deltas onto an extracted template reference."""
    if not overrides:
        return
    eff = apply_style_overrides(derived_theme, overrides)

    tmp_out = ref_docx.with_suffix(".ov_tmp.docx")
    with zipfile.ZipFile(ref_docx, "r") as zin, zipfile.ZipFile(tmp_out, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "word/document.xml" and "page" in overrides:
                d_root, d_ns = parse_xml(data)
                body = d_root.find("w:body", NS)
                sect = body.find("w:sectPr", NS) if body is not None else None
                if sect is not None:
                    pg = eff["page"]
                    w, h = int(pg["width_dxa"]), int(pg["height_dxa"])
                    ori = str(pg.get("orientation", "portrait")).lower()
                    if ori == "landscape" and w < h:
                        w, h = h, w
                    pgsz = get_or_create(sect, "w:pgSz")
                    pgsz.set(qn("w:w"), str(w))
                    pgsz.set(qn("w:h"), str(h))
                    if ori == "landscape":
                        pgsz.set(qn("w:orient"), "landscape")
                    pgmar = get_or_create(sect, "w:pgMar")
                    for attr, key in (
                        ("w:top", "margin_top_dxa"),
                        ("w:bottom", "margin_bottom_dxa"),
                        ("w:left", "margin_left_dxa"),
                        ("w:right", "margin_right_dxa"),
                        ("w:header", "header_dxa"),
                        ("w:footer", "footer_dxa"),
                    ):
                        if key in pg:
                            pgmar.set(qn(attr), str(pg[key]))
                    sort_children(sect, SECTPR_ORDER)
                data = serialize_xml(d_root, d_ns)

            elif item.filename == "word/styles.xml" and any(k in overrides for k in ("body", "headings")):
                s_root, s_ns = parse_xml(data)
                by_id = {st.get(qn("w:styleId")): st for st in s_root.findall("w:style", NS) if st.get(qn("w:styleId"))}

                if "body" in overrides:
                    ob = overrides["body"]
                    body_sid = style_map.get("body")
                    # When body_sid == Normal and an indent override is requested, preserve existing template
                    # BodyText/FirstParagraph definitions intact (e.g. for preserved cover styles inheriting them);
                    # compiled prose is routed to a dedicated NwpBodyIndented style after compilation.
                    if body_sid == "Normal" and any(k in ob for k in ("first_line_indent", "first_line_chars")):
                        body_targets = {"Normal"}
                    else:
                        body_targets = {body_sid, "Normal", "BodyText", "FirstParagraph"}
                    for sid in body_targets:
                        st = by_id.get(sid)
                        if st is None:
                            continue
                        rpr = get_or_create(st, "w:rPr")
                        set_rpr(
                            rpr,
                            latin_font=eff["fonts"]["latin_body"] if "font_latin" in ob else None,
                            cjk_font=eff["fonts"]["cjk_body"] if "font_cjk" in ob else None,
                            sz=eff["sizes_half_pt"]["body"] if "size" in ob else None,
                            color=eff["colors"]["ink"] if "color" in ob else None,
                        )
                        ppr = get_or_create(st, "w:pPr")
                        if "line_spacing" in ob or "space_before" in ob or "space_after" in ob:
                            sp = get_or_create(ppr, "w:spacing")
                            if "line_spacing" in ob:
                                sp.set(qn("w:line"), str(eff["typography"]["body_line"]))
                                sp.set(qn("w:lineRule"), str(eff["typography"].get("body_line_rule", "auto")))
                            if "space_before" in ob:
                                sp.set(qn("w:before"), str(eff["typography"].get("body_before", 0)))
                            if "space_after" in ob:
                                sp.set(qn("w:after"), str(eff["typography"]["body_after"]))
                        if ("first_line_indent" in ob or "first_line_chars" in ob) and sid != "Normal":
                            ind = get_or_create(ppr, "w:ind")
                            for attr in ("w:firstLine", "w:firstLineChars", "w:hanging", "w:hangingChars"):
                                ind.attrib.pop(qn(attr), None)
                            if "first_line_indent" in ob:
                                dxa = eff["typography"].get("first_line_indent_dxa", 0)
                                ind.set(qn("w:firstLine"), str(dxa))
                                if dxa == 0:
                                    ind.set(qn("w:firstLineChars"), "0")
                            else:
                                ch = eff["typography"]["first_line_chars"]
                                ind.set(qn("w:firstLineChars"), str(ch))
                                if ch == 0:
                                    ind.set(qn("w:firstLine"), "0")
                        if "align" in ob:
                            remove_children(ppr, ["w:jc"])
                            ppr.append(make_el("w:jc", {"w:val": eff["typography"]["body_align"]}))
                        sort_children(ppr, PPR_ORDER)
                        sort_children(st, STYLE_ORDER)

                if "headings" in overrides:
                    oh = overrides["headings"]
                    shared_cjk = eff["fonts"]["cjk_heading"] if "font_cjk" in oh else None
                    shared_latin = eff["fonts"]["latin_heading"] if "font_latin" in oh else None
                    shared_color = eff["colors"]["heading"] if "color" in oh else None
                    has_shared = any(x is not None for x in (shared_cjk, shared_latin, shared_color))
                    for lvl, pandoc_id in (("h1", "Heading1"), ("h2", "Heading2"), ("h3", "Heading3"), ("h4", "Heading4")):
                        if lvl not in oh and not has_shared:
                            continue
                        hv = eff.get("headings", {}).get(lvl, {})
                        for sid in {style_map.get(lvl), pandoc_id}:
                            st = by_id.get(sid)
                            if st is None:
                                continue
                            rpr = get_or_create(st, "w:rPr")
                            set_rpr(
                                rpr,
                                latin_font=hv.get("font_latin") or shared_latin,
                                cjk_font=hv.get("font_cjk") or shared_cjk,
                                sz=hv.get("size"),
                                color=hv.get("color") or shared_color,
                                bold=hv.get("bold"),
                                italic=hv.get("italic"),
                            )
                            ppr = get_or_create(st, "w:pPr")
                            if "align" in hv:
                                remove_children(ppr, ["w:jc"])
                                ppr.append(make_el("w:jc", {"w:val": hv["align"]}))
                            if any(k in hv for k in ("before", "after", "line")):
                                sp = get_or_create(ppr, "w:spacing")
                                if "before" in hv:
                                    sp.set(qn("w:before"), str(hv["before"]))
                                if "after" in hv:
                                    sp.set(qn("w:after"), str(hv["after"]))
                                if "line" in hv:
                                    sp.set(qn("w:line"), str(hv["line"]))
                                    sp.set(qn("w:lineRule"), hv.get("line_rule", "auto"))
                            if "page_break_before" in hv:
                                remove_children(ppr, ["w:pageBreakBefore"])
                                if hv["page_break_before"]:
                                    ppr.append(make_el("w:pageBreakBefore"))
                            sort_children(ppr, PPR_ORDER)
                            sort_children(st, STYLE_ORDER)
                data = serialize_xml(s_root, s_ns)

            zout.writestr(item, data)
    tmp_out.replace(ref_docx)


def allocate_unique_style_id(docx_path: Path, base_id: str = "NwpBodyIndented") -> str:
    """Return `base_id` or a numbered variant guaranteed not to collide with any existing styleId in docx_path."""
    existing: set[str] = set()
    with zipfile.ZipFile(docx_path, "r") as zf:
        if "word/styles.xml" in zf.namelist():
            s_root, _ = parse_xml(zf.read("word/styles.xml"))
            existing = {st.get(qn("w:styleId")) or "" for st in s_root.findall("w:style", NS)}
    if base_id not in existing:
        return base_id
    idx = 2
    while f"{base_id}{idx}" in existing:
        idx += 1
    return f"{base_id}{idx}"


def ensure_normal_indented_body_style(
    out_docx: Path,
    body_override: dict[str, Any],
    eff_theme: dict[str, Any],
    *,
    style_id: str = "NwpBodyIndented",
) -> None:
    """Inject a dedicated Normal-based style carrying only the requested body indent delta."""
    tmp_out = out_docx.with_suffix(".nwpbody_tmp.docx")
    with zipfile.ZipFile(out_docx, "r") as zin, zipfile.ZipFile(tmp_out, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "word/styles.xml":
                s_root, s_ns = parse_xml(data)
                if s_root.find(f"./w:style[@w:styleId='{style_id}']", NS) is None:
                    st = make_el("w:style", {"w:type": "paragraph", "w:customStyle": "1", "w:styleId": style_id})
                    st.append(make_el("w:name", {"w:val": style_id}))
                    st.append(make_el("w:basedOn", {"w:val": "Normal"}))
                    ppr = make_el("w:pPr")
                    ind = make_el("w:ind")
                    if "first_line_indent" in body_override:
                        dxa = eff_theme["typography"].get("first_line_indent_dxa", 0)
                        ind.set(qn("w:firstLine"), str(dxa))
                        if dxa == 0:
                            ind.set(qn("w:firstLineChars"), "0")
                    elif "first_line_chars" in body_override:
                        ch = eff_theme["typography"].get("first_line_chars", 0)
                        ind.set(qn("w:firstLineChars"), str(ch))
                        if ch == 0:
                            ind.set(qn("w:firstLine"), "0")
                    ppr.append(ind)
                    sort_children(ppr, PPR_ORDER)
                    st.append(ppr)
                    s_root.append(st)
                    data = serialize_xml(s_root, s_ns)
            zout.writestr(item, data)
    tmp_out.replace(out_docx)


def splice_frontmatter_from_template(
    source_template_docx: Path,
    compiled_body_docx: Path,
    out_docx: Path,
    replacements: dict[str, str] | None = None,
) -> int:
    """Splice intact front-matter sections (cover/declaration/TOC) from user template ahead of compiled body."""
    with zipfile.ZipFile(source_template_docx, "r") as ztpl:
        tpl_names = set(ztpl.namelist())
        tpl_doc, _ = parse_xml(ztpl.read("word/document.xml"))
        tpl_body = tpl_doc.find("w:body", NS)
        if tpl_body is None:
            shutil.copy2(compiled_body_docx, out_docx)
            return 0

        tpl_children = list(tpl_body)
        # Find the last paragraph containing a section break (w:pPr/w:sectPr)
        last_sb_idx = -1
        for idx, ch in enumerate(tpl_children):
            if ch.tag == qn("w:p") and ch.find("./w:pPr/w:sectPr", NS) is not None:
                last_sb_idx = idx
        if last_sb_idx < 0:
            shutil.copy2(compiled_body_docx, out_docx)
            return 0

        fm_nodes = [copy.deepcopy(el) for el in tpl_children[: last_sb_idx + 1]]

        # Apply optional text slot replacements on front-matter paragraphs/tables
        if replacements:
            for node in fm_nodes:
                paras = [node] if node.tag == qn("w:p") else node.findall(".//w:p", NS)
                for p in paras:
                    for find_s, repl_s in replacements.items():
                        _replace_text_in_para(p, str(find_s), str(repl_s))

        # Strip w:dirty flags inside front-matter fields for zero-popup export
        dirty_attr = qn("w:dirty")
        for node in fm_nodes:
            for fld in node.findall(f".//{{{W_NS}}}fldChar"):
                fld.attrib.pop(dirty_attr, None)

        # Collect rIds referenced anywhere inside fm_nodes
        tpl_rels: dict[str, tuple[str, str, str]] = {}
        if "word/_rels/document.xml.rels" in tpl_names:
            tr_root, _ = parse_xml(ztpl.read("word/_rels/document.xml.rels"))
            for rel in tr_root.findall(f"{{{REL_NS}}}Relationship"):
                tpl_rels[rel.get("Id", "")] = (
                    rel.get("Type", ""),
                    rel.get("Target", ""),
                    rel.get("TargetMode", ""),
                )

        rid_attrs = (f"{{{R_NS}}}id", f"{{{R_NS}}}embed", f"{{{R_NS}}}link")
        used_rids: set[str] = set()
        for node in fm_nodes:
            for el in node.iter():
                for attr in rid_attrs:
                    val = el.get(attr)
                    if val and val in tpl_rels:
                        used_rids.add(val)

        # Read target parts referenced by front-matter relationships
        copied_blobs: dict[str, bytes] = {}
        rid_remap: dict[str, str] = {}
        new_rel_entries: list[tuple[str, str, str, str]] = []
        tpl_ct_map: dict[str, str] = {}
        tpl_ct_defaults: dict[str, str] = {}
        if "[Content_Types].xml" in tpl_names:
            tct_root, _ = parse_xml(ztpl.read("[Content_Types].xml"))
            for el in tct_root:
                if el.tag == f"{{{CT_NS}}}Override" and el.get("PartName") and el.get("ContentType"):
                    tpl_ct_map[el.get("PartName")] = el.get("ContentType")
                elif el.tag == f"{{{CT_NS}}}Default" and el.get("Extension") and el.get("ContentType"):
                    tpl_ct_defaults[el.get("Extension").lower()] = el.get("ContentType")

        with zipfile.ZipFile(compiled_body_docx, "r") as zbody:
            body_names = set(zbody.namelist())
            body_doc, body_ns = parse_xml(zbody.read("word/document.xml"))
            body_el = body_doc.find("w:body", NS)
            body_rels_root, body_rels_ns = parse_xml(zbody.read("word/_rels/document.xml.rels"))
            body_ct_root, body_ct_ns = parse_xml(zbody.read("[Content_Types].xml"))

            existing_rids = {el.get("Id", "") for el in body_rels_root}
            body_ct_overrides = {
                el.get("PartName"): el.get("ContentType")
                for el in body_ct_root
                if el.tag == f"{{{CT_NS}}}Override" and el.get("PartName")
            }
            body_ct_defaults = {
                (el.get("Extension") or "").lower(): el.get("ContentType", "")
                for el in body_ct_root
                if el.tag == f"{{{CT_NS}}}Default" and el.get("Extension")
            }
            next_idx = 1
            # Never copy the discarded template main document if a header/footer links to document.xml#Bookmark
            copied_part_map: dict[str, str] = {"word/document.xml": "word/document.xml"}
            in_progress: set[str] = set()
            pending_rels: list[tuple[str, str, ET.Element, dict[str, str], list[tuple[ET.Element, str, str]]]] = []

            def _effective_ct(member: str, overrides_map: dict[str, str], defaults_map: dict[str, str]) -> str | None:
                pn = "/" + member
                if pn in overrides_map:
                    return overrides_map[pn]
                ext_low = posixpath.splitext(member)[1].lstrip(".").lower()
                return defaults_map.get(ext_low) if ext_low else None

            def _ensure_content_type(src_member: str, dst_member: str) -> None:
                src_pn = "/" + src_member
                dst_pn = "/" + dst_member
                ext_low = posixpath.splitext(dst_member)[1].lstrip(".").lower()
                src_eff_ct = tpl_ct_map.get(src_pn) or tpl_ct_defaults.get(
                    posixpath.splitext(src_member)[1].lstrip(".").lower()
                )
                if not src_eff_ct:
                    return
                if src_pn in tpl_ct_map:
                    if dst_pn not in body_ct_overrides:
                        ov = ET.Element(f"{{{CT_NS}}}Override")
                        ov.set("PartName", dst_pn)
                        ov.set("ContentType", src_eff_ct)
                        body_ct_root.append(ov)
                        body_ct_overrides[dst_pn] = src_eff_ct
                    return
                if ext_low and ext_low not in body_ct_defaults:
                    df = ET.Element(f"{{{CT_NS}}}Default")
                    df.set("Extension", ext_low)
                    df.set("ContentType", src_eff_ct)
                    body_ct_root.append(df)
                    body_ct_defaults[ext_low] = src_eff_ct
                elif ext_low and body_ct_defaults.get(ext_low) != src_eff_ct and dst_pn not in body_ct_overrides:
                    ov = ET.Element(f"{{{CT_NS}}}Override")
                    ov.set("PartName", dst_pn)
                    ov.set("ContentType", src_eff_ct)
                    body_ct_root.append(ov)
                    body_ct_overrides[dst_pn] = src_eff_ct

            def _allocate_unique_member(src_member: str) -> str:
                nonlocal next_idx
                stem, ext = posixpath.splitext(posixpath.basename(src_member))
                sub_dir = posixpath.dirname(src_member)
                while True:
                    cand_name = f"{stem}_fm{next_idx}{ext}"
                    next_idx += 1
                    cand = posixpath.join(sub_dir, cand_name) if sub_dir else cand_name
                    cand_rels = posixpath.join(posixpath.dirname(cand), "_rels", posixpath.basename(cand) + ".rels")
                    if (
                        cand not in body_names
                        and cand not in copied_blobs
                        and cand_rels not in body_names
                        and cand_rels not in copied_blobs
                    ):
                        return cand

            def _copy_part_recursive(src_member: str) -> str:
                """Recursively copy a template part and all transitive .rels dependencies without collisions."""
                if src_member in copied_part_map:
                    return copied_part_map[src_member]
                if src_member not in tpl_names:
                    return src_member

                src_bytes = ztpl.read(src_member)
                src_dir = posixpath.dirname(src_member)
                src_rels = posixpath.join(src_dir, "_rels", posixpath.basename(src_member) + ".rels")
                has_src_rels = src_rels in tpl_names

                # Pre-register placeholder to break any cyclic references safely
                copied_part_map[src_member] = src_member
                in_progress.add(src_member)
                depends_on_cycle = False

                resolved_rel_srcs: list[tuple[ET.Element, str, str]] = []
                pr_root: ET.Element | None = None
                pr_ns: dict[str, str] = {}
                try:
                    if has_src_rels:
                        pr_root, pr_ns = parse_xml(ztpl.read(src_rels))
                        for nrel in pr_root.findall(f"{{{REL_NS}}}Relationship"):
                            if (nrel.get("TargetMode") or "").lower() == "external":
                                continue
                            ntarget = nrel.get("Target", "")
                            if not ntarget:
                                continue
                            npath, hash_sep, nfrag = ntarget.partition("#")
                            if not npath:
                                continue
                            n_src = (
                                npath.lstrip("/")
                                if npath.startswith("/")
                                else posixpath.normpath(posixpath.join(src_dir, npath))
                            )
                            if n_src in tpl_names:
                                if n_src in in_progress:
                                    depends_on_cycle = True
                                else:
                                    _copy_part_recursive(n_src)
                                resolved_rel_srcs.append((nrel, n_src, hash_sep + nfrag))

                    def _serialize_rels_for(dst_member_path: str) -> bytes | None:
                        if pr_root is None:
                            return None
                        dst_dir = posixpath.dirname(dst_member_path)
                        for nrel, n_src, frag_tail in resolved_rel_srcs:
                            n_dst = copied_part_map.get(n_src, n_src)
                            nrel.set("Target", posixpath.relpath(n_dst, dst_dir) + frag_tail)
                        return serialize_xml(pr_root, pr_ns)

                    # Reuse body's existing part ONLY when bytes, remapped .rels, AND effective content type match,
                    # and the part does not hold an unresolved back-edge into an active cycle ancestor.
                    src_ct = _effective_ct(src_member, tpl_ct_map, tpl_ct_defaults)
                    dst_ct = _effective_ct(src_member, body_ct_overrides, body_ct_defaults)
                    can_reuse = (
                        not depends_on_cycle
                        and src_member in body_names
                        and zbody.read(src_member) == src_bytes
                        and (src_ct is None or src_ct == dst_ct)
                    )
                    if can_reuse:
                        if has_src_rels:
                            candidate_rels_bytes = _serialize_rels_for(src_member)
                            can_reuse = (src_rels in body_names) and (zbody.read(src_rels) == candidate_rels_bytes)
                        else:
                            can_reuse = src_rels not in body_names

                    if can_reuse:
                        copied_part_map[src_member] = src_member
                        return src_member

                    if (
                        src_member not in body_names
                        and src_member not in copied_blobs
                        and (not has_src_rels or (src_rels not in body_names and src_rels not in copied_blobs))
                    ):
                        dst_member = src_member
                    else:
                        dst_member = _allocate_unique_member(src_member)

                    copied_part_map[src_member] = dst_member
                    copied_blobs[dst_member] = src_bytes
                    _ensure_content_type(src_member, dst_member)

                    if has_src_rels and pr_root is not None:
                        dst_part_rels = posixpath.join(
                            posixpath.dirname(dst_member), "_rels", posixpath.basename(dst_member) + ".rels"
                        )
                        # Reserve slot immediately for collision checks; finalize targets once full copied_part_map settles
                        copied_blobs[dst_part_rels] = b""
                        pending_rels.append((dst_member, dst_part_rels, pr_root, pr_ns, resolved_rel_srcs))

                    return dst_member
                finally:
                    in_progress.discard(src_member)

            for old_rid in sorted(used_rids):
                rtype, target, tmode = tpl_rels[old_rid]
                while f"rIdFm{next_idx}" in existing_rids:
                    next_idx += 1
                new_rid = f"rIdFm{next_idx}"
                existing_rids.add(new_rid)
                next_idx += 1
                rid_remap[old_rid] = new_rid

                if tmode.lower() == "external":
                    new_rel_entries.append((new_rid, rtype, target, tmode))
                    continue

                tpath, hash_sep, tfrag = target.partition("#")
                if not tpath:
                    new_rel_entries.append((new_rid, rtype, target, tmode))
                    continue
                src_member = tpath.lstrip("/") if tpath.startswith("/") else posixpath.normpath(posixpath.join("word", tpath))
                if src_member in tpl_names:
                    dst_member = _copy_part_recursive(src_member)
                    dst_target = posixpath.relpath(dst_member, "word") + hash_sep + tfrag
                else:
                    dst_target = target
                new_rel_entries.append((new_rid, rtype, dst_target, tmode))

            # Finalize all copied .rels targets using complete copied_part_map (resolves self-links & cycles)
            for dst_member, dst_part_rels, pr_root, pr_ns, rel_srcs in pending_rels:
                dst_dir = posixpath.dirname(dst_member)
                for nrel, n_src, frag_tail in rel_srcs:
                    n_dst = copied_part_map.get(n_src, n_src)
                    nrel.set("Target", posixpath.relpath(n_dst, dst_dir) + frag_tail)
                copied_blobs[dst_part_rels] = serialize_xml(pr_root, pr_ns)

            # Remap rIds inside front-matter nodes
            for node in fm_nodes:
                for el in node.iter():
                    for attr in rid_attrs:
                        val = el.get(attr)
                        if val and val in rid_remap:
                            el.set(attr, rid_remap[val])

            # Append new rels
            for rid, rtype, target, tmode in new_rel_entries:
                rel = ET.Element(f"{{{REL_NS}}}Relationship")
                rel.set("Id", rid)
                rel.set("Type", rtype)
                rel.set("Target", target)
                if tmode:
                    rel.set("TargetMode", tmode)
                body_rels_root.append(rel)

            # Insert front-matter nodes at start of compiled body & restart Arabic page numbers on body section
            for offset, node in enumerate(fm_nodes):
                body_el.insert(offset, node)
            body_sect = body_el.find("w:sectPr", NS)
            if body_sect is not None:
                remove_children(body_sect, ["w:pgNumType"])
                body_sect.append(make_el("w:pgNumType", {"w:fmt": "decimal", "w:start": "1"}))
                sort_children(body_sect, SECTPR_ORDER)

            new_doc_bytes = serialize_xml(body_doc, body_ns)
            new_rels_bytes = serialize_xml(body_rels_root, body_rels_ns)
            new_ct_bytes = serialize_xml(body_ct_root, body_ct_ns)

            out_docx.parent.mkdir(parents=True, exist_ok=True)
            tmp_out = out_docx.with_suffix(".fm_tmp.docx")
            with zipfile.ZipFile(tmp_out, "w", zipfile.ZIP_DEFLATED) as zout:
                for item in zbody.infolist():
                    if item.filename == "word/document.xml":
                        zout.writestr(item, new_doc_bytes)
                    elif item.filename == "word/_rels/document.xml.rels":
                        zout.writestr(item, new_rels_bytes)
                    elif item.filename == "[Content_Types].xml":
                        zout.writestr(item, new_ct_bytes)
                    else:
                        zout.writestr(item, zbody.read(item.filename))
                for mpath, mbytes in copied_blobs.items():
                    zout.writestr(mpath, mbytes)
            tmp_out.replace(out_docx)

    return len(fm_nodes)


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="Extract a reusable template pack from a user .docx or .dotx file.")
    ap.add_argument("template_file", type=Path, help="User .docx or .dotx template.")
    ap.add_argument("--out-dir", type=Path, required=True, help="Output directory for the extracted template pack.")
    ap.add_argument("--json", action="store_true", dest="as_json")
    args = ap.parse_args(argv)

    profile = extract_template_pack(args.template_file.resolve(), args.out_dir.resolve())
    if args.as_json:
        print(json.dumps(profile, ensure_ascii=False, indent=2))
    else:
        print(f"[OK] Extracted template pack -> {args.out_dir.resolve()}")
        print(f"  reference_docx : {profile['reference_docx']}")
        print(f"  style_map      : {profile['style_map']}")
        print(f"  has_frontmatter: {profile['has_frontmatter']} (sections={profile['sections_count']})")
        if profile["auto_numbered_headings"]:
            print(f"  auto_numbered  : {profile['auto_numbered_headings']}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
