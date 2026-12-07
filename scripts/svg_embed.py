#!/usr/bin/env python3
"""Native Word vector SVG + PNG dual-track embedding (asvg:svgBlip).

For every embedded PNG in a .docx that has a matching .svg source file, injects
Microsoft Office's native `asvg:svgBlip` extension right next to the PNG fallback.
Modern Microsoft Word (Mac & Windows 2019+/365) renders the crisp infinite-DPI SVG,
while legacy viewers cleanly fall back to the 300 DPI PNG.
"""

from __future__ import annotations

import hashlib
import posixpath
import zipfile
from pathlib import Path
from typing import Dict, List, Mapping
import xml.etree.ElementTree as ET

from ooxml_utils import A_NS, CT_NS, NS, R_NS, REL_NS, parse_xml, qn, serialize_xml

ASVG_NS = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"
SVG_EXT_URI = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}"
IMG_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"


def _resolve_story_target(rels_member: str, target: str) -> str:
    tpath, _, _ = target.partition("#")
    if tpath.startswith("/"):
        return tpath.lstrip("/")
    rels_dir = posixpath.dirname(rels_member)
    base_dir = posixpath.dirname(rels_dir) if posixpath.basename(rels_dir) == "_rels" else rels_dir
    return posixpath.normpath(posixpath.join(base_dir, tpath))


def embed_svg_blips(
    docx_path: Path,
    svg_by_order: List[Path | None] | None = None,
    *,
    svg_by_sha256: Mapping[str, Path] | None = None,
) -> int:
    """Attach native SVG vector blips to embedded <a:blip> elements.

    When `svg_by_sha256` is supplied, matches each <w:drawing>'s actual PNG fallback bytes
    across all DOCX stories (document, footnotes, endnotes, headers, footers) so footnote or
    YAML metadata drawings can never shift or misalign SVG assignments.
    """
    use_hash = bool(svg_by_sha256)
    has_svg_work = use_hash or any(p is not None and p.exists() for p in (svg_by_order or []))

    ET.register_namespace("asvg", ASVG_NS)

    tmp_out = docx_path.with_suffix(".svgtmp.docx")
    embedded_count = 0

    with zipfile.ZipFile(docx_path, "r") as zin:
        names = set(zin.namelist())
        if not has_svg_work and "word/footnotes.xml" not in names and "word/endnotes.xml" not in names:
            return 0
        ct_root, ct_ns = parse_xml(zin.read("[Content_Types].xml"))
        doc_rel_targets: Dict[str, tuple[str, str]] = {}
        if "word/_rels/document.xml.rels" in names:
            dr_root, _ = parse_xml(zin.read("word/_rels/document.xml.rels"))
            doc_rel_targets = {
                el.get("Id", ""): (el.get("Target", ""), el.get("TargetMode", ""))
                for el in dr_root.findall(f"{{{REL_NS}}}Relationship")
            }

        story_members = ["word/document.xml"]
        if use_hash or not has_svg_work:
            for extra in ("word/footnotes.xml", "word/endnotes.xml"):
                if extra in names:
                    story_members.append(extra)
            if use_hash:
                story_members.extend(
                    sorted(n for n in names if n.startswith(("word/header", "word/footer")) and n.endswith(".xml"))
                )

        updated_parts: Dict[str, bytes] = {}
        new_media: Dict[str, bytes] = {}
        svg_media_by_src: Dict[Path, str] = {}
        media_seq = 1

        def alloc_svg_media(svg_path: Path) -> str:
            nonlocal media_seq
            resolved = svg_path.resolve()
            if resolved in svg_media_by_src:
                return svg_media_by_src[resolved]
            while f"word/media/vector_{media_seq}.svg" in names or f"word/media/vector_{media_seq}.svg" in new_media:
                media_seq += 1
            rel_media = f"media/vector_{media_seq}.svg"
            media_seq += 1
            new_media[f"word/{rel_media}"] = resolved.read_bytes()
            svg_media_by_src[resolved] = rel_media
            return rel_media

        for story_member in story_members:
            if story_member not in names:
                continue
            story_root, story_ns = parse_xml(zin.read(story_member))
            story_dir = posixpath.dirname(story_member)
            rels_member = posixpath.join(story_dir, "_rels", posixpath.basename(story_member) + ".rels")
            if rels_member in names:
                rels_root, rels_ns = parse_xml(zin.read(rels_member))
            else:
                rels_root = ET.Element(f"{{{REL_NS}}}Relationships")
                rels_ns = {"": REL_NS}

            rel_targets: Dict[str, tuple[str, str]] = {
                el.get("Id", ""): (el.get("Target", ""), el.get("TargetMode", ""))
                for el in rels_root.findall(f"{{{REL_NS}}}Relationship")
            }
            existing_rids = set(rel_targets)
            next_rid_num = 950

            def alloc_rid() -> str:
                nonlocal next_rid_num
                while f"rId{next_rid_num}" in existing_rids:
                    next_rid_num += 1
                rid = f"rId{next_rid_num}"
                existing_rids.add(rid)
                next_rid_num += 1
                return rid

            story_changed = False
            rels_changed = False
            drawings = story_root.findall(".//w:drawing", NS)
            for idx, drw in enumerate(drawings):
                blip = drw.find(f".//{{{A_NS}}}blip")
                if blip is None:
                    continue

                # Heal Pandoc 3.x quirk: footnote/endnote drawing rIds are emitted into document.xml.rels
                # instead of footnotes.xml.rels; mirror the image relationship into the owning story's .rels.
                png_rid = blip.get(f"{{{R_NS}}}embed")
                if (
                    story_member in ("word/footnotes.xml", "word/endnotes.xml")
                    and png_rid
                    and png_rid not in rel_targets
                    and png_rid in doc_rel_targets
                ):
                    dtgt, dmode = doc_rel_targets[png_rid]
                    if dmode.lower() != "external" and dtgt:
                        rel_copy = ET.Element(f"{{{REL_NS}}}Relationship")
                        rel_copy.set("Id", png_rid)
                        rel_copy.set("Type", IMG_REL_TYPE)
                        rel_copy.set("Target", dtgt)
                        rels_root.append(rel_copy)
                        rel_targets[png_rid] = (dtgt, dmode)
                        existing_rids.add(png_rid)
                        rels_changed = True

                if not has_svg_work:
                    continue

                svg_path: Path | None = None
                if use_hash:
                    if not png_rid or png_rid not in rel_targets:
                        continue
                    tgt, mode = rel_targets[png_rid]
                    if mode.lower() == "external" or not tgt:
                        continue
                    resolved_png = _resolve_story_target(rels_member, tgt)
                    if resolved_png not in names:
                        continue
                    digest = hashlib.sha256(zin.read(resolved_png)).hexdigest()
                    svg_path = svg_by_sha256.get(digest) if svg_by_sha256 else None
                else:
                    if svg_by_order is None or idx >= len(svg_by_order):
                        break
                    svg_path = svg_by_order[idx]

                if svg_path is None or not svg_path.exists():
                    continue

                rid = alloc_rid()
                rel_media = alloc_svg_media(svg_path)
                rel_target = posixpath.relpath(f"word/{rel_media}", story_dir)

                rel = ET.Element(f"{{{REL_NS}}}Relationship")
                rel.set("Id", rid)
                rel.set("Type", IMG_REL_TYPE)
                rel.set("Target", rel_target)
                rels_root.append(rel)

                # Remove any existing SVG extension before adding fresh one
                ext_lst = blip.find(f"{{{A_NS}}}extLst")
                if ext_lst is None:
                    ext_lst = ET.SubElement(blip, f"{{{A_NS}}}extLst")
                for old_ext in list(ext_lst.findall(f"{{{A_NS}}}ext")):
                    if old_ext.get("uri") == SVG_EXT_URI:
                        ext_lst.remove(old_ext)

                ext = ET.SubElement(ext_lst, f"{{{A_NS}}}ext")
                ext.set("uri", SVG_EXT_URI)
                svg_blip = ET.SubElement(ext, f"{{{ASVG_NS}}}svgBlip")
                svg_blip.set(f"{{{R_NS}}}embed", rid)
                embedded_count += 1
                story_changed = True
                rels_changed = True

            if story_changed:
                story_ns_out = dict(story_ns)
                story_ns_out.setdefault("asvg", ASVG_NS)
                updated_parts[story_member] = serialize_xml(story_root, story_ns_out)
            if rels_changed:
                updated_parts[rels_member] = serialize_xml(rels_root, rels_ns)

        if not updated_parts:
            return 0

        if embedded_count > 0:
            # Ensure [Content_Types].xml declares svg extension with image/svg+xml
            has_svg_ct = any(
                el.tag == f"{{{CT_NS}}}Default"
                and (el.get("Extension") or "").lower() == "svg"
                and (el.get("ContentType") or "").strip().lower() == "image/svg+xml"
                for el in ct_root
            )
            if not has_svg_ct:
                for el in list(ct_root):
                    if el.tag == f"{{{CT_NS}}}Default" and (el.get("Extension") or "").lower() == "svg":
                        ct_root.remove(el)
                d_el = ET.Element(f"{{{CT_NS}}}Default")
                d_el.set("Extension", "svg")
                d_el.set("ContentType", "image/svg+xml")
                ct_root.insert(0, d_el)
            updated_parts["[Content_Types].xml"] = serialize_xml(ct_root, ct_ns)

        with zipfile.ZipFile(tmp_out, "w", zipfile.ZIP_DEFLATED) as zout:
            written: set[str] = set()
            for item in zin.infolist():
                if item.filename in updated_parts:
                    zout.writestr(item, updated_parts[item.filename])
                else:
                    zout.writestr(item, zin.read(item.filename))
                written.add(item.filename)
            for mpath, mbytes in updated_parts.items():
                if mpath not in written:
                    zout.writestr(mpath, mbytes)
            for mpath, mbytes in new_media.items():
                zout.writestr(mpath, mbytes)

    tmp_out.replace(docx_path)
    return embedded_count
