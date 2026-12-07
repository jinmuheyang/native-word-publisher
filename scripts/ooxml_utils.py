#!/usr/bin/env python3
"""Zero-dependency OOXML utilities with strict namespace and schema ordering."""

from __future__ import annotations

import re
import xml.etree.ElementTree as ET
from typing import Dict, Iterable, List, Optional, Tuple

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"

KNOWN_NS: Dict[str, str] = {
    "w": W_NS,
    "m": M_NS,
    "r": R_NS,
    "a": A_NS,
    "wp": WP_NS,
    "pic": PIC_NS,
    "mc": MC_NS,
    "o": "urn:schemas-microsoft-com:office:office",
    "v": "urn:schemas-microsoft-com:vml",
    "w10": "urn:schemas-microsoft-com:office:word",
    "sl": "http://schemas.openxmlformats.org/schemaLibrary/2006/main",
    "w14": "http://schemas.microsoft.com/office/word/2010/wordml",
    "w15": "http://schemas.microsoft.com/office/word/2012/wordml",
    "wps": "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
    "wpg": "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup",
    "wpi": "http://schemas.microsoft.com/office/word/2010/wordprocessingInk",
    "wne": "http://schemas.microsoft.com/office/word/2006/wordml",
    "wpc": "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas",
    "cx": "http://schemas.microsoft.com/office/drawing/2014/chartex",
    "xml": "http://www.w3.org/XML/1998/namespace",
}

NS = {"w": W_NS, "m": M_NS, "r": R_NS, "a": A_NS, "wp": WP_NS, "pic": PIC_NS}


def register_known_namespaces(extra: Optional[Dict[str, str]] = None) -> None:
    for prefix, uri in KNOWN_NS.items():
        if prefix != "xml":
            ET.register_namespace(prefix, uri)
    if extra:
        for prefix, uri in extra.items():
            if prefix != "xml":
                ET.register_namespace(prefix, uri)


def extract_root_xmlns(xml_bytes: bytes) -> Dict[str, str]:
    """Extract xmlns='uri' and xmlns:prefix='uri' declarations from the XML root opening tag."""
    head = xml_bytes[:4096].decode("utf-8", errors="ignore")
    # Skip XML declaration <?...?> and comments
    head_clean = re.sub(r"<\?[^?]*\?>", "", head)
    head_clean = re.sub(r"<!--.*?-->", "", head_clean, flags=re.S)
    m = re.search(r"<([A-Za-z_][\w:.-]*)([^>]*)>", head_clean)
    if not m:
        return {}
    attrs = m.group(2)
    found: Dict[str, str] = {}
    dm = re.search(r'\bxmlns\s*=\s*"([^"]+)"', attrs)
    if dm:
        found[""] = dm.group(1)
    for pm in re.finditer(r'\bxmlns:([A-Za-z_][\w.-]*)\s*=\s*"([^"]+)"', attrs):
        found[pm.group(1)] = pm.group(2)
    return found


def parse_xml(xml_bytes: bytes) -> Tuple[ET.Element, Dict[str, str]]:
    declared = extract_root_xmlns(xml_bytes)
    register_known_namespaces(declared)
    root = ET.fromstring(xml_bytes)
    return root, declared


def serialize_xml(root: ET.Element, original_xmlns: Optional[Dict[str, str]] = None) -> bytes:
    """Serialize ElementTree preserving all original root xmlns declarations."""
    register_known_namespaces(original_xmlns)
    # Remove any lingering default namespace registration if this doc does not use one
    if not original_xmlns or "" not in original_xmlns:
        ET._namespace_map.pop(REL_NS, None)
        ET._namespace_map.pop(CT_NS, None)
    raw = ET.tostring(root, encoding="utf-8", xml_declaration=True).decode("utf-8")
    if original_xmlns:
        # Ensure all original xmlns:prefix declarations still exist on root opening tag
        m = re.search(r"(<[A-Za-z_][\w:.-]*)([^>]*)(/?>)", raw)
        if m:
            open_name, open_attrs, close_tok = m.group(1), m.group(2), m.group(3)
            missing = []
            for prefix, uri in original_xmlns.items():
                if not prefix:
                    continue
                if f"xmlns:{prefix}=" not in open_attrs:
                    missing.append(f' xmlns:{prefix}="{uri}"')
            if missing:
                rebuilt = f"{open_name}{open_attrs}{''.join(missing)}{close_tok}"
                raw = raw[: m.start()] + rebuilt + raw[m.end() :]
    return raw.encode("utf-8")


def qn(tag: str) -> str:
    prefix, local = tag.split(":", 1)
    return f"{{{KNOWN_NS[prefix]}}}{local}"


def make_el(tag: str, attrib: Optional[Dict[str, str]] = None, text: Optional[str] = None) -> ET.Element:
    el = ET.Element(qn(tag))
    if attrib:
        for k, v in attrib.items():
            if ":" in k:
                el.set(qn(k), str(v))
            else:
                el.set(k, str(v))
    if text is not None:
        el.text = text
    return el


def get_or_create(parent: ET.Element, tag: str, insert_first: bool = False) -> ET.Element:
    found = parent.find(qn(tag))
    if found is not None:
        return found
    el = make_el(tag)
    if insert_first:
        parent.insert(0, el)
    else:
        parent.append(el)
    return el


def remove_children(parent: ET.Element, tags: Iterable[str]) -> None:
    targets = {qn(t) for t in tags}
    for child in list(parent):
        if child.tag in targets:
            parent.remove(child)


# Strict OOXML child ordering lists for key containers
PPR_ORDER = [
    "w:pStyle",
    "w:keepNext",
    "w:keepLines",
    "w:pageBreakBefore",
    "w:framePr",
    "w:widowControl",
    "w:numPr",
    "w:suppressLineNumbers",
    "w:pBdr",
    "w:shd",
    "w:tabs",
    "w:suppressAutoHyphens",
    "w:kinsoku",
    "w:wordWrap",
    "w:overflowPunct",
    "w:topLinePunct",
    "w:autoSpaceDE",
    "w:autoSpaceDN",
    "w:bidi",
    "w:adjustRightInd",
    "w:snapToGrid",
    "w:spacing",
    "w:ind",
    "w:contextualSpacing",
    "w:mirrorIndents",
    "w:suppressOverlap",
    "w:jc",
    "w:textDirection",
    "w:textAlignment",
    "w:textboxTightWrap",
    "w:outlineLvl",
    "w:divId",
    "w:cnfStyle",
    "w:rPr",
    "w:sectPr",
    "w:pPrChange",
]

RPR_ORDER = [
    "w:rStyle",
    "w:rFonts",
    "w:b",
    "w:bCs",
    "w:i",
    "w:iCs",
    "w:caps",
    "w:smallCaps",
    "w:strike",
    "w:dstrike",
    "w:outline",
    "w:shadow",
    "w:emboss",
    "w:imprint",
    "w:noProof",
    "w:snapToGrid",
    "w:vanish",
    "w:webHidden",
    "w:color",
    "w:spacing",
    "w:w",
    "w:kern",
    "w:position",
    "w:sz",
    "w:szCs",
    "w:highlight",
    "w:u",
    "w:effect",
    "w:bdr",
    "w:shd",
    "w:fitText",
    "w:vertAlign",
    "w:rtl",
    "w:cs",
    "w:em",
    "w:lang",
    "w:eastAsianLayout",
    "w:specVanish",
    "w:oMath",
]

TBLPR_ORDER = [
    "w:tblStyle",
    "w:tblpPr",
    "w:tblOverlap",
    "w:bidiVisual",
    "w:tblStyleRowBandSize",
    "w:tblStyleColBandSize",
    "w:tblW",
    "w:jc",
    "w:tblCellSpacing",
    "w:tblInd",
    "w:tblBorders",
    "w:shd",
    "w:tblLayout",
    "w:tblCellMar",
    "w:tblLook",
    "w:tblCaption",
    "w:tblDescription",
]

TCPR_ORDER = [
    "w:cnfStyle",
    "w:tcW",
    "w:gridSpan",
    "w:hMerge",
    "w:vMerge",
    "w:tcBorders",
    "w:shd",
    "w:noWrap",
    "w:tcMar",
    "w:textDirection",
    "w:tcFitText",
    "w:vAlign",
    "w:hideMark",
]

SECTPR_ORDER = [
    "w:headerReference",
    "w:footerReference",
    "w:footnotePr",
    "w:endnotePr",
    "w:type",
    "w:pgSz",
    "w:pgMar",
    "w:paperSrc",
    "w:pgBorders",
    "w:lnNumType",
    "w:pgNumType",
    "w:cols",
    "w:formProt",
    "w:vAlign",
    "w:noEndnote",
    "w:titlePg",
    "w:textDirection",
    "w:bidi",
    "w:rtlGutter",
    "w:docGrid",
]


def sort_children(parent: ET.Element, order_tags: List[str]) -> None:
    rank = {qn(t): idx for idx, t in enumerate(order_tags)}
    default_rank = len(order_tags) + 100
    children = list(parent)
    children.sort(key=lambda c: rank.get(c.tag, default_rank))
    for c in list(parent):
        parent.remove(c)
    for c in children:
        parent.append(c)


def set_rpr(
    rpr: ET.Element,
    latin_font: Optional[str] = None,
    cjk_font: Optional[str] = None,
    sz: Optional[int] = None,
    color: Optional[str] = None,
    bold: Optional[bool] = None,
    italic: Optional[bool] = None,
    shading: Optional[str] = None,
    char_spacing: Optional[int] = None,
) -> None:
    if latin_font is not None or cjk_font is not None:
        rf = get_or_create(rpr, "w:rFonts")
        # Clear theme font overrides so explicit fonts always win
        for attr in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
            rf.attrib.pop(qn(f"w:{attr}"), None)
        if latin_font is not None:
            rf.set(qn("w:ascii"), latin_font)
            rf.set(qn("w:hAnsi"), latin_font)
            rf.set(qn("w:cs"), latin_font)
        if cjk_font is not None:
            rf.set(qn("w:eastAsia"), cjk_font)

    if sz is not None:
        s_el = get_or_create(rpr, "w:sz")
        s_el.set(qn("w:val"), str(sz))
        scs_el = get_or_create(rpr, "w:szCs")
        scs_el.set(qn("w:val"), str(sz))

    if color is not None:
        c_el = get_or_create(rpr, "w:color")
        for attr in ("themeColor", "themeShade", "themeTint"):
            c_el.attrib.pop(qn(f"w:{attr}"), None)
        c_el.set(qn("w:val"), color)

    if bold is not None:
        remove_children(rpr, ["w:b", "w:bCs"])
        b_el = make_el("w:b", {"w:val": "1" if bold else "0"})
        bcs_el = make_el("w:bCs", {"w:val": "1" if bold else "0"})
        rpr.append(b_el)
        rpr.append(bcs_el)

    if italic is not None:
        remove_children(rpr, ["w:i", "w:iCs"])
        i_el = make_el("w:i", {"w:val": "1" if italic else "0"})
        ics_el = make_el("w:iCs", {"w:val": "1" if italic else "0"})
        rpr.append(i_el)
        rpr.append(ics_el)

    if shading is not None:
        remove_children(rpr, ["w:shd"])
        rpr.append(make_el("w:shd", {"w:val": "clear", "w:color": "auto", "w:fill": shading}))

    if char_spacing is not None:
        sp = get_or_create(rpr, "w:spacing")
        sp.set(qn("w:val"), str(char_spacing))

    sort_children(rpr, RPR_ORDER)


def set_border_side(
    parent_bdr: ET.Element,
    side: str,
    val: str = "single",
    sz: int = 4,
    color: str = "E2E8F0",
    space: int = 0,
) -> None:
    remove_children(parent_bdr, [f"w:{side}"])
    if val == "none":
        parent_bdr.append(make_el(f"w:{side}", {"w:val": "none", "w:sz": "0", "w:space": "0", "w:color": "auto"}))
    else:
        parent_bdr.append(
            make_el(
                f"w:{side}",
                {"w:val": val, "w:sz": str(sz), "w:space": str(space), "w:color": color},
            )
        )
