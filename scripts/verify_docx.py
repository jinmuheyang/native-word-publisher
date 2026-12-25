#!/usr/bin/env python3
"""Automated package integrity verification and visual preview rendering for .docx deliverables."""

from __future__ import annotations

import argparse
import json
import posixpath
import sys
import zipfile
from pathlib import Path
from typing import Any
import xml.etree.ElementTree as ET

from nwp_paths import render_pdf_previews
from ooxml_utils import (
    A_NS,
    CONTAINER_SCHEMA_ORDERS,
    CT_NS,
    NS,
    PIC_NS,
    R_NS,
    REL_NS,
    W_NS,
    WP_NS,
    infer_xml_part_content_type,
    qn,
)

ASVG_NS = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"

REQUIRED_PARTS = (
    "[Content_Types].xml",
    "word/document.xml",
    "word/styles.xml",
    "word/settings.xml",
    "word/_rels/document.xml.rels",
)


def _resolve_rel_target(rels_member: str, target: str) -> str:
    """Resolve an internal OOXML relationship target relative to its source part."""
    if target.startswith("/"):
        return target.lstrip("/")
    rels_dir = posixpath.dirname(rels_member)
    base_dir = posixpath.dirname(rels_dir) if posixpath.basename(rels_dir) == "_rels" else rels_dir
    return posixpath.normpath(posixpath.join(base_dir, target))


def verify_docx(
    docx_path: Path,
    *,
    expect_svg: int | None = None,
    min_svg: int | None = None,
    expect_fonts: bool = False,
    pdf_path: Path | None = None,
    preview_dir: Path | None = None,
    dpi: int = 140,
) -> dict[str, Any]:
    """Inspect OOXML package integrity, sentinel cleanliness, dual-track SVGs, and embedded fonts."""
    checks: list[dict[str, Any]] = []
    metrics: dict[str, Any] = {
        "docx": str(docx_path),
        "docx_bytes": 0,
        "xml_parts_checked": 0,
        "sections": 0,
        "drawings": 0,
        "svg_media_files": 0,
        "svg_blips": 0,
        "embedded_font_files": 0,
        "embed_truetype_flag": False,
        "pdf": str(pdf_path) if pdf_path else None,
        "preview_pages": [],
    }

    def record(name: str, ok: bool, detail: str) -> None:
        checks.append({"name": name, "ok": ok, "detail": detail})

    if not docx_path.exists():
        record("file_exists", False, f"File not found: {docx_path}")
        return {"ok": False, "metrics": metrics, "checks": checks}

    metrics["docx_bytes"] = docx_path.stat().st_size
    if metrics["docx_bytes"] == 0:
        record("file_nonempty", False, "DOCX file is 0 bytes")
        return {"ok": False, "metrics": metrics, "checks": checks}

    try:
        zf = zipfile.ZipFile(docx_path, "r")
    except zipfile.BadZipFile as exc:
        record("zip_valid", False, f"Invalid ZIP archive: {exc}")
        return {"ok": False, "metrics": metrics, "checks": checks}

    with zf:
        bad_member = zf.testzip()
        record(
            "zip_crc",
            bad_member is None,
            "All archive members passed CRC" if bad_member is None else f"Corrupted member: {bad_member}",
        )

        names = set(zf.namelist())
        missing_parts = [p for p in REQUIRED_PARTS if p not in names]
        record(
            "required_parts",
            not missing_parts,
            "All required OOXML parts present" if not missing_parts else f"Missing: {missing_parts}",
        )

        xml_errors: list[str] = []
        parsed: dict[str, ET.Element] = {}
        for member in sorted(names):
            if member.endswith((".xml", ".rels")):
                try:
                    parsed[member] = ET.fromstring(zf.read(member))
                except ET.ParseError as exc:
                    xml_errors.append(f"{member}: {exc}")
        metrics["xml_parts_checked"] = len(parsed)
        record(
            "xml_well_formed",
            not xml_errors,
            f"Parsed {len(parsed)} XML/rels parts cleanly" if not xml_errors else "; ".join(xml_errors),
        )

        if "word/document.xml" in names:
            doc_text = zf.read("word/document.xml").decode("utf-8", errors="replace")
            has_sentinel = ("@@CALLOUT" in doc_text) or ("@@NWP_" in doc_text)
            record(
                "no_sentinels",
                not has_sentinel,
                "Zero @@CALLOUT / @@NWP_ sentinels"
                if not has_sentinel
                else "Residual @@CALLOUT or @@NWP_ sentinel found in document.xml",
            )

        doc_root = parsed.get("word/document.xml")
        rels_root = parsed.get("word/_rels/document.xml.rels")
        settings_root = parsed.get("word/settings.xml")
        ct_root = parsed.get("[Content_Types].xml")

        if settings_root is not None:
            uf_nodes = settings_root.findall(f".//{{{W_NS}}}updateFields")
            record(
                "no_update_fields_prompt",
                len(uf_nodes) == 0,
                "Zero w:updateFields nodes" if not uf_nodes else f"Found {len(uf_nodes)} w:updateFields node(s)",
            )
            metrics["embed_truetype_flag"] = settings_root.find(f".//{{{W_NS}}}embedTrueTypeFonts") is not None

        dirty_attr = qn("w:dirty")
        dirty_hits: list[str] = []
        for member, root_el in parsed.items():
            if member == "word/document.xml" or (
                member.startswith(("word/header", "word/footer")) and member.endswith(".xml")
            ):
                for fld in root_el.findall(f".//{{{W_NS}}}fldChar"):
                    if (fld.get(dirty_attr) or "").lower() in ("true", "1"):
                        dirty_hits.append(member)
        record(
            "no_dirty_fields",
            not dirty_hits,
            "Zero w:fldChar[@w:dirty] triggers"
            if not dirty_hits
            else f"Found {len(dirty_hits)} dirty field trigger(s) in {sorted(set(dirty_hits))}",
        )

        rels_by_member: dict[str, dict[str, tuple[str, str]]] = {}
        dangling_targets: list[str] = []
        duplicate_rel_ids: list[str] = []
        total_rels_checked = 0
        rels_members = sorted(m for m in parsed if m.endswith(".rels"))
        for rels_member in rels_members:
            r_el = parsed[rels_member]
            rmap: dict[str, tuple[str, str]] = {}
            for rel in r_el.findall(f"{{{REL_NS}}}Relationship"):
                rid = rel.get("Id", "")
                target = rel.get("Target", "")
                mode = rel.get("TargetMode", "")
                total_rels_checked += 1
                if rid in rmap:
                    duplicate_rel_ids.append(f"{rels_member}:{rid}")
                rmap[rid] = (target, mode)
                if mode.lower() != "external" and target:
                    target_path, _, _ = target.partition("#")
                    if not target_path:
                        # Fragment-only URI targets the source part owning this .rels file
                        src_name = posixpath.basename(rels_member).removesuffix(".rels")
                        if src_name:
                            resolved = _resolve_rel_target(rels_member, src_name)
                        else:
                            continue
                    else:
                        resolved = _resolve_rel_target(rels_member, target_path)
                    if resolved not in names:
                        src_label = posixpath.basename(rels_member).removesuffix(".rels") or rels_member
                        dangling_targets.append(f"{src_label}:{rid}->{resolved}")
            rels_by_member[rels_member] = rmap
        if rels_members:
            record(
                "rels_ids_unique",
                not duplicate_rel_ids,
                f"All relationship IDs across {len(rels_members)} .rels part(s) are unique"
                if not duplicate_rel_ids
                else f"Duplicate relationship IDs: {duplicate_rel_ids}",
            )
            record(
                "rels_targets_exist",
                not dangling_targets,
                f"All {total_rels_checked} relationship(s) across {len(rels_members)} .rels part(s) resolve"
                if not dangling_targets
                else f"Missing targets: {dangling_targets}",
            )

        svg_media = sorted(n for n in names if n.startswith("word/media/") and n.lower().endswith(".svg"))
        metrics["svg_media_files"] = len(svg_media)

        story_members = sorted(
            m
            for m in parsed
            if m in ("word/document.xml", "word/footnotes.xml", "word/endnotes.xml")
            or (m.startswith(("word/header", "word/footer")) and m.endswith(".xml"))
        )
        if doc_root is not None:
            metrics["sections"] = len(doc_root.findall(".//w:sectPr", NS))

        ct_overrides: dict[str, str] = {}
        ct_defaults: dict[str, str] = {}
        if ct_root is not None:
            for el in ct_root:
                if el.tag == f"{{{CT_NS}}}Override" and el.get("PartName") and el.get("ContentType"):
                    ct_overrides[el.get("PartName")] = el.get("ContentType", "").strip().lower()
                elif el.tag == f"{{{CT_NS}}}Default" and el.get("Extension") and el.get("ContentType"):
                    ct_defaults[el.get("Extension", "").strip().lower()] = el.get("ContentType", "").strip().lower()

            missing_ct: list[str] = []
            for member in sorted(names):
                if member == "[Content_Types].xml" or member.endswith("/"):
                    continue
                pn = "/" + member.lstrip("/")
                if pn in ct_overrides:
                    continue
                base_name = posixpath.basename(member)
                ext_low = base_name.rsplit(".", 1)[-1].lower() if "." in base_name else ""
                if ext_low == "xml" and infer_xml_part_content_type(member) is not None:
                    missing_ct.append(f"{member} (missing Override)")
                elif ext_low not in ct_defaults:
                    missing_ct.append(member)
            record(
                "all_parts_have_content_type",
                not missing_ct,
                f"All {len([n for n in names if n != '[Content_Types].xml' and not n.endswith('/')])} archive part(s) have valid OPC ContentTypes"
                if not missing_ct
                else f"Missing [Content_Types].xml entries (triggers Word recovery popup): {missing_ct[:10]}",
            )

        schema_order_errors: list[str] = []
        schema_rank_cache = {
            ctag: ({qn(t): i for i, t in enumerate(order)}, len(order) + 100)
            for ctag, order in CONTAINER_SCHEMA_ORDERS.items()
        }
        for member in sorted(parsed):
            if not (member.startswith("word/") and member.endswith(".xml")):
                continue
            for el in parsed[member].iter():
                spec = schema_rank_cache.get(el.tag)
                if spec is None:
                    continue
                rmap_o, def_r = spec
                keys = [rmap_o.get(c.tag, def_r) for c in list(el)]
                if keys != sorted(keys):
                    el_name = el.tag.split("}", 1)[-1]
                    ch_names = [c.tag.split("}", 1)[-1] for c in list(el)]
                    schema_order_errors.append(f"{posixpath.basename(member)}:{el_name}{ch_names}")
        record(
            "ooxml_schema_order",
            not schema_order_errors,
            "All OOXML property/border/style/settings containers follow ECMA-376 child ordering"
            if not schema_order_errors
            else f"{len(schema_order_errors)} schema ordering violation(s), sample={schema_order_errors[:5]}",
        )

        table_errors: list[str] = []
        field_errors: list[str] = []
        drawing_id_errors: list[str] = []
        for story_member in story_members:
            s_root = parsed[story_member]
            s_base = posixpath.basename(story_member)
            for tbl in s_root.findall(f".//{{{W_NS}}}tbl"):
                tchildren = list(tbl)
                if not tbl.findall(f"{{{W_NS}}}tr"):
                    table_errors.append(f"{s_base}:empty_tbl")
                pr_idx = next((i for i, c in enumerate(tchildren) if c.tag == f"{{{W_NS}}}tblPr"), None)
                grid_idx = next((i for i, c in enumerate(tchildren) if c.tag == f"{{{W_NS}}}tblGrid"), None)
                if pr_idx is not None and pr_idx != 0:
                    table_errors.append(f"{s_base}:tblPr_not_first")
                if grid_idx is not None and grid_idx != (1 if pr_idx is not None else 0):
                    table_errors.append(f"{s_base}:tblGrid_misplaced")
            for tr in s_root.findall(f".//{{{W_NS}}}tr"):
                if not tr.findall(f"{{{W_NS}}}tc"):
                    table_errors.append(f"{s_base}:empty_tr")
            for tc in s_root.findall(f".//{{{W_NS}}}tc"):
                tc_ch = list(tc)
                if not tc_ch or tc_ch[-1].tag != f"{{{W_NS}}}p":
                    table_errors.append(f"{s_base}:tc_missing_trailing_p")

            fld_depth = 0
            for fld in s_root.findall(f".//{{{W_NS}}}fldChar"):
                ft = (fld.get(qn("w:fldCharType")) or "").lower()
                if ft == "begin":
                    fld_depth += 1
                elif ft == "end":
                    fld_depth -= 1
                    if fld_depth < 0:
                        field_errors.append(f"{s_base}:unmatched_fldChar_end")
                        break
            if fld_depth > 0:
                field_errors.append(f"{s_base}:unclosed_fldChar_begin({fld_depth})")

            seen_drw_ids: set[int] = set()
            for el in s_root.iter():
                if el.tag in (f"{{{WP_NS}}}docPr", f"{{{PIC_NS}}}cNvPr"):
                    raw_id = el.get("id") or ""
                    if not raw_id.isdigit() or int(raw_id) <= 0:
                        drawing_id_errors.append(f"{s_base}:{el.tag.split('}')[-1]}(id={raw_id!r})")
                    else:
                        iv = int(raw_id)
                        if iv in seen_drw_ids:
                            drawing_id_errors.append(f"{s_base}:dup_id={iv}")
                        seen_drw_ids.add(iv)

        if story_members:
            record(
                "table_structure_valid",
                not table_errors,
                "All tables/rows/cells satisfy Word structural invariants"
                if not table_errors
                else f"Table structural errors: {table_errors[:8]}",
            )
            record(
                "fields_balanced",
                not field_errors,
                "All w:fldChar begin/end pairs are balanced"
                if not field_errors
                else f"Unbalanced field markers: {field_errors[:8]}",
            )
            record(
                "drawing_ids_unique",
                not drawing_id_errors,
                "All wp:docPr and pic:cNvPr IDs are positive unique integers"
                if not drawing_id_errors
                else f"Invalid/duplicate drawing IDs: {drawing_id_errors[:8]}",
            )

        def _eff_svg_ct(part_path: str) -> str:
            ext_low = posixpath.splitext(part_path)[1].lstrip(".").lower()
            return ct_overrides.get("/" + part_path) or ct_defaults.get(ext_low) or ""

        total_drawings = 0
        total_svg_blips_raw = 0
        valid_svg_blips = 0
        missing_rids: list[str] = []
        referenced_svg_targets: set[str] = set()
        invalid_svg_targets: list[str] = []

        for story_member in story_members:
            s_root = parsed[story_member]
            story_rels_path = posixpath.join(
                posixpath.dirname(story_member), "_rels", posixpath.basename(story_member) + ".rels"
            )
            s_rel_map = rels_by_member.get(story_rels_path, {})
            story_drawings = s_root.findall(".//w:drawing", NS)
            story_svg_blips = s_root.findall(f".//{{{ASVG_NS}}}svgBlip")
            total_drawings += len(story_drawings)
            total_svg_blips_raw += len(story_svg_blips)

            for el in s_root.findall(f".//{{{A_NS}}}blip"):
                rid = el.get(f"{{{R_NS}}}embed")
                if rid and rid not in s_rel_map:
                    missing_rids.append(f"{posixpath.basename(story_member)}:{rid}")

            for el in story_svg_blips:
                rid = el.get(f"{{{R_NS}}}embed")
                if not rid or rid not in s_rel_map:
                    missing_rids.append(f"{posixpath.basename(story_member)}:{rid or '<empty>'}")
                    continue
                target, mode = s_rel_map[rid]
                if mode.lower() == "external":
                    invalid_svg_targets.append(f"{posixpath.basename(story_member)}:{rid}->external({target})")
                    continue
                tpath, _, _ = target.partition("#")
                resolved = _resolve_rel_target(story_rels_path, tpath)
                if resolved not in names or not resolved.lower().endswith(".svg"):
                    invalid_svg_targets.append(f"{posixpath.basename(story_member)}:{rid}->{resolved}")
                else:
                    referenced_svg_targets.add(resolved)
                    if _eff_svg_ct(resolved) == "image/svg+xml":
                        valid_svg_blips += 1

        metrics["drawings"] = total_drawings
        metrics["svg_blips"] = valid_svg_blips

        if story_members:
            record(
                "drawing_rids_valid",
                not missing_rids,
                f"All {total_drawings} drawing(s) and {total_svg_blips_raw} SVG blip(s) have valid rIds"
                if not missing_rids
                else f"Dangling image rIds: {missing_rids}",
            )

            if svg_media or total_svg_blips_raw:
                bad_svg_cts: list[str] = []
                for svg_part in sorted(referenced_svg_targets | set(svg_media)):
                    eff_ct = _eff_svg_ct(svg_part)
                    if eff_ct != "image/svg+xml":
                        bad_svg_cts.append(f"{svg_part}:{eff_ct or '<missing>'}")

                has_svg_ct = bool(referenced_svg_targets | set(svg_media)) and not bad_svg_cts
                svg_ok = has_svg_ct and not invalid_svg_targets and referenced_svg_targets == set(svg_media)
                record(
                    "svg_dual_track_consistent",
                    svg_ok,
                    f"svg_media={len(svg_media)}, svg_blips={valid_svg_blips}, "
                    f"referenced_svgs={len(referenced_svg_targets)}, svg_content_type={has_svg_ct}"
                    + (f", invalid={invalid_svg_targets}" if invalid_svg_targets else "")
                    + (f", bad_ct={bad_svg_cts}" if bad_svg_cts else ""),
                )

        if expect_svg is not None:
            ok_svg = metrics["svg_blips"] == expect_svg
            record(
                "expect_svg_count",
                ok_svg,
                f"Expected {expect_svg} SVG blip(s); found blips={metrics['svg_blips']}, media={metrics['svg_media_files']}",
            )
        if min_svg is not None:
            ok_min = metrics["svg_blips"] >= min_svg
            record(
                "min_svg_count",
                ok_min,
                f"Expected >= {min_svg} SVG blip(s); found blips={metrics['svg_blips']}, media={metrics['svg_media_files']}",
            )

        font_files = sorted(n for n in names if n.startswith("word/fonts/") and not n.endswith("/"))
        metrics["embedded_font_files"] = len(font_files)
        if expect_fonts:
            ok_fonts = len(font_files) > 0 and metrics["embed_truetype_flag"]
            record(
                "embedded_fonts",
                ok_fonts,
                f"font_files={len(font_files)}, embedTrueTypeFonts={metrics['embed_truetype_flag']}",
            )

    if pdf_path is not None:
        if not pdf_path.exists():
            record("pdf_exists", False, f"PDF not found: {pdf_path}")
        else:
            head = pdf_path.read_bytes()[:8]
            pdf_ok = head.startswith(b"%PDF-") and pdf_path.stat().st_size > 100
            record(
                "pdf_valid",
                pdf_ok,
                f"PDF ready ({pdf_path.stat().st_size // 1024} KB)"
                if pdf_ok
                else f"Invalid or empty PDF: {pdf_path}",
            )
            if pdf_ok and preview_dir is not None:
                pages = render_pdf_previews(pdf_path, preview_dir, dpi=dpi)
                metrics["preview_pages"] = [str(p) for p in pages]
                record("preview_rendered", len(pages) > 0, f"Rendered {len(pages)} PNG page(s) into {preview_dir}")
    elif preview_dir is not None:
        record("preview_rendered", False, "--preview-dir requires --pdf <path>")

    overall_ok = all(c["ok"] for c in checks)
    return {"ok": overall_ok, "metrics": metrics, "checks": checks}


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="Verify .docx package integrity and optionally render PDF page previews.")
    ap.add_argument("docx", type=Path, help="Path to generated .docx file.")
    ap.add_argument("--expect-svg", type=int, default=None, help="Assert exact number of embedded asvg:svgBlip SVGs.")
    ap.add_argument("--min-svg", type=int, default=None, help="Assert minimum number of embedded asvg:svgBlip SVGs.")
    ap.add_argument("--expect-fonts", action="store_true", help="Assert subsetted TrueType fonts are embedded.")
    ap.add_argument("--pdf", type=Path, default=None, help="Optional companion PDF to validate.")
    ap.add_argument("--preview-dir", type=Path, default=None, help="Render companion PDF pages to PNGs for visual inspection.")
    ap.add_argument("--dpi", type=int, default=140, help="DPI for pdftoppm preview rendering (default: 140).")
    ap.add_argument("--json", action="store_true", dest="as_json", help="Emit JSON output.")
    args = ap.parse_args(argv)

    report = verify_docx(
        args.docx.resolve(),
        expect_svg=args.expect_svg,
        min_svg=args.min_svg,
        expect_fonts=args.expect_fonts,
        pdf_path=args.pdf.resolve() if args.pdf else None,
        preview_dir=args.preview_dir.resolve() if args.preview_dir else None,
        dpi=args.dpi,
    )

    if args.as_json:
        print(json.dumps(report, ensure_ascii=False, indent=2))
    else:
        status = "PASS" if report["ok"] else "FAIL"
        m = report["metrics"]
        print(f"[{status}] {m['docx']} ({m['docx_bytes'] // 1024} KB)")
        print(
            f"  sections={m['sections']} drawings={m['drawings']} "
            f"svg_blips={m['svg_blips']} embedded_fonts={m['embedded_font_files']}"
        )
        for chk in report["checks"]:
            tag = "OK" if chk["ok"] else "FAIL"
            print(f"  [{tag}] {chk['name']}: {chk['detail']}")
        if m["preview_pages"]:
            print("  Preview pages (inspect every page using your image-viewing tool):")
            for p in m["preview_pages"]:
                print(f"    {p}")

    return 0 if report["ok"] else 1


if __name__ == "__main__":
    sys.exit(main())
