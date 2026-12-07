#!/usr/bin/env python3
"""Native Word vector SVG + PNG dual-track embedding (asvg:svgBlip).

For every embedded PNG in a .docx that has a matching .svg source file, injects
Microsoft Office's native `asvg:svgBlip` extension right next to the PNG fallback.
Modern Microsoft Word (Mac & Windows 2019+/365) renders the crisp infinite-DPI SVG,
while legacy viewers cleanly fall back to the 300 DPI PNG.
"""

from __future__ import annotations

import zipfile
from pathlib import Path
from typing import Dict, List
import xml.etree.ElementTree as ET

from ooxml_utils import A_NS, CT_NS, NS, R_NS, REL_NS, parse_xml, qn, serialize_xml

ASVG_NS = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"
SVG_EXT_URI = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}"
IMG_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"


def embed_svg_blips(docx_path: Path, svg_by_order: List[Path | None]) -> int:
    """Attach native SVG vector blips to embedded <a:blip> elements in document order.

    Args:
        docx_path: Path to the .docx file to update in-place.
        svg_by_order: List aligned with the order of <w:drawing> elements in document.xml;
            entries that are None or non-existent Paths are skipped.

    Returns:
        Number of SVGs successfully embedded.
    """
    if not any(p is not None and p.exists() for p in svg_by_order):
        return 0

    ET.register_namespace("asvg", ASVG_NS)

    tmp_out = docx_path.with_suffix(".svgtmp.docx")
    embedded_count = 0

    with zipfile.ZipFile(docx_path, "r") as zin:
        doc_bytes = zin.read("word/document.xml")
        rels_bytes = zin.read("word/_rels/document.xml.rels")
        ct_bytes = zin.read("[Content_Types].xml")

        doc_root, doc_ns = parse_xml(doc_bytes)
        rels_root, rels_ns = parse_xml(rels_bytes)
        ct_root, ct_ns = parse_xml(ct_bytes)

        existing_rids = {el.get("Id", "") for el in rels_root}
        next_rid_num = 950

        def alloc_rid() -> str:
            nonlocal next_rid_num
            while f"rId{next_rid_num}" in existing_rids:
                next_rid_num += 1
            rid = f"rId{next_rid_num}"
            existing_rids.add(rid)
            next_rid_num += 1
            return rid

        new_media: Dict[str, bytes] = {}
        drawings = doc_root.findall(".//w:drawing", NS)

        for idx, drw in enumerate(drawings):
            if idx >= len(svg_by_order):
                break
            svg_path = svg_by_order[idx]
            if svg_path is None or not svg_path.exists():
                continue

            blip = drw.find(f".//{{{A_NS}}}blip")
            if blip is None:
                continue

            rid = alloc_rid()
            media_name = f"media/vector_{idx + 1}.svg"
            new_media[f"word/{media_name}"] = svg_path.read_bytes()

            rel = ET.Element(f"{{{REL_NS}}}Relationship")
            rel.set("Id", rid)
            rel.set("Type", IMG_REL_TYPE)
            rel.set("Target", media_name)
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

        if embedded_count == 0:
            return 0

        # Ensure [Content_Types].xml declares svg extension
        has_svg_ct = any(
            el.tag == f"{{{CT_NS}}}Default" and (el.get("Extension") or "").lower() == "svg"
            for el in ct_root
        )
        if not has_svg_ct:
            d_el = ET.Element(f"{{{CT_NS}}}Default")
            d_el.set("Extension", "svg")
            d_el.set("ContentType", "image/svg+xml")
            ct_root.insert(0, d_el)

        doc_ns_out = dict(doc_ns)
        doc_ns_out.setdefault("asvg", ASVG_NS)

        new_doc_bytes = serialize_xml(doc_root, doc_ns_out)
        new_rels_bytes = serialize_xml(rels_root, rels_ns)
        new_ct_bytes = serialize_xml(ct_root, ct_ns)

        with zipfile.ZipFile(tmp_out, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename == "word/document.xml":
                    zout.writestr(item, new_doc_bytes)
                elif item.filename == "word/_rels/document.xml.rels":
                    zout.writestr(item, new_rels_bytes)
                elif item.filename == "[Content_Types].xml":
                    zout.writestr(item, new_ct_bytes)
                else:
                    zout.writestr(item, zin.read(item.filename))
            for mpath, mbytes in new_media.items():
                zout.writestr(mpath, mbytes)

    tmp_out.replace(docx_path)
    return embedded_count
