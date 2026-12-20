#!/usr/bin/env python3
"""Zero-dependency OOXML utilities with strict namespace and schema ordering."""

from __future__ import annotations

import io
import re
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Tuple

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture"
ASVG_NS = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"

KNOWN_NS: Dict[str, str] = {
    "w": W_NS,
    "m": M_NS,
    "r": R_NS,
    "a": A_NS,
    "a14": "http://schemas.microsoft.com/office/drawing/2010/main",
    "wp": WP_NS,
    "wp14": "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing",
    "pic": PIC_NS,
    "asvg": ASVG_NS,
    "mc": MC_NS,
    "o": "urn:schemas-microsoft-com:office:office",
    "v": "urn:schemas-microsoft-com:vml",
    "w10": "urn:schemas-microsoft-com:office:word",
    "sl": "http://schemas.openxmlformats.org/schemaLibrary/2006/main",
    "w14": "http://schemas.microsoft.com/office/word/2010/wordml",
    "w15": "http://schemas.microsoft.com/office/word/2012/wordml",
    "w16": "http://schemas.microsoft.com/office/word/2018/wordml",
    "w16cex": "http://schemas.microsoft.com/office/word/2018/wordml/cex",
    "w16cid": "http://schemas.microsoft.com/office/word/2016/wordml/cid",
    "w16se": "http://schemas.microsoft.com/office/word/2015/wordml/symex",
    "wps": "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
    "wpg": "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup",
    "wpi": "http://schemas.microsoft.com/office/word/2010/wordprocessingInk",
    "wne": "http://schemas.microsoft.com/office/word/2006/wordml",
    "wpc": "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas",
    "cx": "http://schemas.microsoft.com/office/drawing/2014/chartex",
    "thm15": "http://schemas.microsoft.com/office/thememl/2012/main",
    "xml": "http://www.w3.org/XML/1998/namespace",
}

_CANONICAL_URI_TO_PREFIX: Dict[str, str] = {
    uri: prefix for prefix, uri in KNOWN_NS.items() if prefix != "xml"
}
_AUTO_NS_PREFIX_RE = re.compile(r"^ns\d+$")

NS = {"w": W_NS, "m": M_NS, "r": R_NS, "a": A_NS, "wp": WP_NS, "pic": PIC_NS}


def register_known_namespaces(extra: Optional[Dict[str, str]] = None) -> None:
    for prefix, uri in KNOWN_NS.items():
        if prefix != "xml":
            ET.register_namespace(prefix, uri)
    if extra:
        for prefix, uri in extra.items():
            if prefix == "xml":
                continue
            # Never let synthetic ElementTree prefixes (`ns0`, `ns1`) clobber canonical OOXML prefixes
            if _AUTO_NS_PREFIX_RE.match(prefix) and uri in _CANONICAL_URI_TO_PREFIX:
                continue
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
        # Ensure all original non-synthetic xmlns:prefix declarations still exist on root opening tag
        m = re.search(r"(<[A-Za-z_][\w:.-]*)([^>]*)(/?>)", raw)
        if m:
            open_name, open_attrs, close_tok = m.group(1), m.group(2), m.group(3)
            missing = []
            for prefix, uri in original_xmlns.items():
                if not prefix:
                    continue
                if _AUTO_NS_PREFIX_RE.match(prefix) and uri in _CANONICAL_URI_TO_PREFIX:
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
    "w:rPrChange",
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
    "w:tblPrChange",
]

TRPR_ORDER = [
    "w:cnfStyle",
    "w:divId",
    "w:gridBefore",
    "w:gridAfter",
    "w:wBefore",
    "w:wAfter",
    "w:cantSplit",
    "w:trHeight",
    "w:tblHeader",
    "w:tblCellSpacing",
    "w:jc",
    "w:hidden",
    "w:ins",
    "w:del",
    "w:trPrChange",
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
    "w:headers",
    "w:cellIns",
    "w:cellDel",
    "w:cellMerge",
    "w:tcPrChange",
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
    "w:printerSettings",
    "w:sectPrChange",
]

STYLE_ORDER = [
    "w:name",
    "w:aliases",
    "w:basedOn",
    "w:next",
    "w:link",
    "w:autoRedefine",
    "w:hidden",
    "w:uiPriority",
    "w:semiHidden",
    "w:unhideWhenUsed",
    "w:qFormat",
    "w:locked",
    "w:personal",
    "w:personalCompose",
    "w:personalReply",
    "w:rsid",
    "w:pPr",
    "w:rPr",
    "w:tblPr",
    "w:trPr",
    "w:tcPr",
    "w:tblStylePr",
]

LVL_ORDER = [
    "w:start",
    "w:numFmt",
    "w:lvlRestart",
    "w:pStyle",
    "w:isLgl",
    "w:suff",
    "w:lvlText",
    "w:lvlPicBulletId",
    "w:legacy",
    "w:lvlJc",
    "w:pPr",
    "w:rPr",
]

BORDER_ORDER = [
    "w:top",
    "w:start",
    "w:left",
    "w:bottom",
    "w:end",
    "w:right",
    "w:between",
    "w:bar",
    "w:insideH",
    "w:insideV",
    "w:tl2br",
    "w:tr2bl",
]

TCMAR_ORDER = [
    "w:top",
    "w:start",
    "w:left",
    "w:bottom",
    "w:end",
    "w:right",
]

# ISO/IEC 29500-1 CT_Settings canonical sequence (Word 2010+/365 extensions stay stably at tail)
SETTINGS_ORDER = [
    "w:writeProtection",
    "w:view",
    "w:zoom",
    "w:removePersonalInformation",
    "w:removeDateAndTime",
    "w:doNotDisplayPageBoundaries",
    "w:displayBackgroundShape",
    "w:printPostScriptOverText",
    "w:printFractionalCharacterWidth",
    "w:printFormsData",
    "w:embedTrueTypeFonts",
    "w:embedSystemFonts",
    "w:saveSubsetFonts",
    "w:saveFormsData",
    "w:mirrorMargins",
    "w:alignBordersAndEdges",
    "w:bordersDoNotSurroundHeader",
    "w:bordersDoNotSurroundFooter",
    "w:gutterAtTop",
    "w:hideSpellingErrors",
    "w:hideGrammaticalErrors",
    "w:activeWritingStyle",
    "w:proofState",
    "w:formsDesign",
    "w:attachedTemplate",
    "w:linkStyles",
    "w:stylePaneFormatFilter",
    "w:stylePaneSortMethod",
    "w:documentType",
    "w:mailMerge",
    "w:revisionView",
    "w:trackRevisions",
    "w:doNotTrackMoves",
    "w:doNotTrackFormatting",
    "w:documentProtection",
    "w:autoFormatOverride",
    "w:styleLockTheme",
    "w:styleLockQFSet",
    "w:defaultTabStop",
    "w:autoHyphenation",
    "w:consecutiveHyphenLimit",
    "w:hyphenationZone",
    "w:doNotHyphenateCaps",
    "w:showEnvelope",
    "w:summaryLength",
    "w:clickAndTypeStyle",
    "w:defaultTableStyle",
    "w:evenAndOddHeaders",
    "w:bookFoldRevPrinting",
    "w:bookFoldPrinting",
    "w:bookFoldPrintingSheets",
    "w:drawingGridHorizontalSpacing",
    "w:drawingGridVerticalSpacing",
    "w:displayHorizontalDrawingGridEvery",
    "w:displayVerticalDrawingGridEvery",
    "w:doNotUseMarginsForDrawingGridOrigin",
    "w:drawingGridHorizontalOrigin",
    "w:drawingGridVerticalOrigin",
    "w:doNotShadeFormData",
    "w:noPunctuationKerning",
    "w:characterSpacingControl",
    "w:printTwoOnOne",
    "w:strictFirstAndLastChars",
    "w:noLineBreaksAfter",
    "w:noLineBreaksBefore",
    "w:savePreviewPicture",
    "w:doNotValidateAgainstSchema",
    "w:saveInvalidXml",
    "w:ignoreMixedContent",
    "w:alwaysShowPlaceholderText",
    "w:doNotDemarcateInvalidXml",
    "w:saveXmlDataOnly",
    "w:useXSLTWhenSaving",
    "w:saveThroughXslt",
    "w:showXMLTags",
    "w:alwaysMergeEmptyNamespace",
    "w:updateFields",
    "w:hdrShapeDefaults",
    "w:footnotePr",
    "w:endnotePr",
    "w:compat",
    "w:docVars",
    "w:rsids",
    "m:mathPr",
    "w:uiCompat97To2003",
    "w:attachedSchema",
    "w:themeFontLang",
    "w:clrSchemeMapping",
    "w:doNotIncludeSubdocsInStats",
    "w:doNotAutoCompressPictures",
    "w:forceUpgrade",
    "w:captions",
    "w:readModeInkLockDown",
    "w:smartTagType",
    "sl:schemaLibrary",
    "w:shapeDefaults",
    "w:doNotEmbedSmartTags",
    "w:decimalSymbol",
    "w:listSeparator",
]

CONTAINER_SCHEMA_ORDERS: Dict[str, List[str]] = {
    qn("w:style"): STYLE_ORDER,
    qn("w:lvl"): LVL_ORDER,
    qn("w:pPr"): PPR_ORDER,
    qn("w:rPr"): RPR_ORDER,
    qn("w:tblPr"): TBLPR_ORDER,
    qn("w:trPr"): TRPR_ORDER,
    qn("w:tcPr"): TCPR_ORDER,
    qn("w:sectPr"): SECTPR_ORDER,
    qn("w:tblBorders"): BORDER_ORDER,
    qn("w:tcBorders"): BORDER_ORDER,
    qn("w:pBdr"): BORDER_ORDER,
    qn("w:tcMar"): TCMAR_ORDER,
    qn("w:tblCellMar"): TCMAR_ORDER,
    qn("w:settings"): SETTINGS_ORDER,
}

DEFAULT_EXT_CONTENT_TYPES: Dict[str, str] = {
    "rels": "application/vnd.openxmlformats-package.relationships+xml",
    "xml": "application/xml",
    "png": "image/png",
    "jpg": "image/jpeg",
    "jpeg": "image/jpeg",
    "gif": "image/gif",
    "bmp": "image/bmp",
    "tif": "image/tiff",
    "tiff": "image/tiff",
    "webp": "image/webp",
    "svg": "image/svg+xml",
    "emf": "image/x-emf",
    "wmf": "image/x-wmf",
    "odttf": "application/vnd.openxmlformats-officedocument.obfuscatedFont",
    "ttf": "application/x-font-ttf",
    "otf": "application/vnd.ms-opentype",
    "vml": "application/vnd.openxmlformats-officedocument.vmlDrawing",
    "bin": "application/vnd.openxmlformats-officedocument.oleObject",
}


def infer_xml_part_content_type(member: str) -> Optional[str]:
    """Return canonical OPC Override ContentType for well-known WordprocessingML XML parts."""
    m = member.lstrip("/")
    exact = {
        "word/document.xml": "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
        "word/styles.xml": "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml",
        "word/settings.xml": "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml",
        "word/webSettings.xml": "application/vnd.openxmlformats-officedocument.wordprocessingml.webSettings+xml",
        "word/fontTable.xml": "application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml",
        "word/numbering.xml": "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml",
        "word/footnotes.xml": "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml",
        "word/endnotes.xml": "application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml",
        "word/comments.xml": "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml",
        "docProps/core.xml": "application/vnd.openxmlformats-package.core-properties+xml",
        "docProps/app.xml": "application/vnd.openxmlformats-officedocument.extended-properties+xml",
        "docProps/custom.xml": "application/vnd.openxmlformats-officedocument.custom-properties+xml",
    }
    if m in exact:
        return exact[m]
    if m.startswith("word/header") and m.endswith(".xml"):
        return "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"
    if m.startswith("word/footer") and m.endswith(".xml"):
        return "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"
    if m.startswith("word/theme/") and m.endswith(".xml"):
        return "application/vnd.openxmlformats-officedocument.theme+xml"
    return None


def sort_children(parent: ET.Element, order_tags: List[str]) -> bool:
    """Sort parent's children by order_tags (stable for unknown tags). Returns True if order changed."""
    rank = {qn(t): idx for idx, t in enumerate(order_tags)}
    default_rank = len(order_tags) + 100
    children = list(parent)
    keys = [rank.get(c.tag, default_rank) for c in children]
    if keys == sorted(keys):
        return False
    children.sort(key=lambda c: rank.get(c.tag, default_rank))
    for c in list(parent):
        parent.remove(c)
    for c in children:
        parent.append(c)
    return True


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
    sort_children(parent_bdr, BORDER_ORDER)


def ensure_content_types_complete(ct_bytes: bytes, archive_members: Iterable[str]) -> Tuple[bytes, List[str]]:
    """Ensure every ZIP member in a .docx package has a valid OPC Default or Override ContentType."""
    root, declared = parse_xml(ct_bytes)
    defaults: Dict[str, str] = {}
    overrides: Dict[str, str] = {}
    for el in root:
        if el.tag == f"{{{CT_NS}}}Default" and el.get("Extension"):
            defaults[el.get("Extension", "").strip().lower()] = el.get("ContentType", "").strip()
        elif el.tag == f"{{{CT_NS}}}Override" and el.get("PartName"):
            overrides[el.get("PartName", "").strip()] = el.get("ContentType", "").strip()

    added: List[str] = []

    def _insert_default(ext: str, ctype: str) -> None:
        d_el = ET.Element(f"{{{CT_NS}}}Default")
        d_el.set("Extension", ext)
        d_el.set("ContentType", ctype)
        # Keep <Default> entries grouped ahead of <Override> entries (Word canonical convention)
        insert_pos = 0
        for idx, child in enumerate(list(root)):
            if child.tag == f"{{{CT_NS}}}Default":
                insert_pos = idx + 1
        root.insert(insert_pos, d_el)
        defaults[ext] = ctype
        added.append(f"Default:{ext}={ctype}")

    def _append_override(part_name: str, ctype: str) -> None:
        ov = ET.Element(f"{{{CT_NS}}}Override")
        ov.set("PartName", part_name)
        ov.set("ContentType", ctype)
        root.append(ov)
        overrides[part_name] = ctype
        added.append(f"Override:{part_name}={ctype}")

    for member in sorted(set(archive_members)):
        if not member or member == "[Content_Types].xml" or member.endswith("/"):
            continue
        part_name = "/" + member.lstrip("/")
        if part_name in overrides:
            continue
        ext = member.rsplit(".", 1)[-1].lower() if "." in member.rsplit("/", 1)[-1] else ""
        if ext == "xml":
            inferred_ov = infer_xml_part_content_type(member)
            if inferred_ov is not None:
                _append_override(part_name, inferred_ov)
                continue
        if ext in defaults:
            continue
        if ext in DEFAULT_EXT_CONTENT_TYPES:
            _insert_default(ext, DEFAULT_EXT_CONTENT_TYPES[ext])
        else:
            inferred_ov = infer_xml_part_content_type(member)
            if inferred_ov is not None:
                _append_override(part_name, inferred_ov)

    if not added:
        return ct_bytes, []
    return serialize_xml(root, declared), added


def _sanitize_xml_tree(
    root: ET.Element,
    *,
    strip_dirty: bool = True,
    fix_tables: bool = False,
    dedup_drawing_ids: bool = False,
) -> Dict[str, int]:
    """Repair OOXML schema child ordering, table invariants, dirty fields, and drawing IDs in-place."""
    stats = {
        "schema_reordered": 0,
        "dirty_fields_stripped": 0,
        "tables_repaired": 0,
        "drawing_ids_reassigned": 0,
    }
    dirty_attr = qn("w:dirty")
    fld_char_tag = qn("w:fldChar")
    tbl_tag = qn("w:tbl")
    tbl_pr_tag = qn("w:tblPr")
    tbl_grid_tag = qn("w:tblGrid")
    tc_tag = qn("w:tc")
    p_tag = qn("w:p")
    docpr_tag = f"{{{WP_NS}}}docPr"
    cnvpr_tag = f"{{{PIC_NS}}}cNvPr"

    seen_ids: set[int] = set()
    next_id = 1

    def _alloc_id() -> int:
        nonlocal next_id
        while next_id in seen_ids:
            next_id += 1
        seen_ids.add(next_id)
        next_id += 1
        return next_id - 1

    # First pass: collect valid unique drawing IDs so already-valid IDs stay stable
    if dedup_drawing_ids:
        for el in root.iter():
            if el.tag in (docpr_tag, cnvpr_tag):
                raw_id = el.get("id") or ""
                if raw_id.isdigit() and int(raw_id) > 0:
                    val = int(raw_id)
                    if val >= next_id:
                        next_id = val + 1

    used_ids: set[int] = set()
    for el in root.iter():
        order = CONTAINER_SCHEMA_ORDERS.get(el.tag)
        if order is not None and sort_children(el, order):
            stats["schema_reordered"] += 1

        if strip_dirty and el.tag == fld_char_tag and dirty_attr in el.attrib:
            del el.attrib[dirty_attr]
            stats["dirty_fields_stripped"] += 1

        if fix_tables and el.tag == tbl_tag:
            children = list(el)
            pr_idx = next((i for i, c in enumerate(children) if c.tag == tbl_pr_tag), None)
            grid_idx = next((i for i, c in enumerate(children) if c.tag == tbl_grid_tag), None)
            if (pr_idx is not None and pr_idx != 0) or (
                grid_idx is not None and grid_idx != (1 if pr_idx is not None else 0)
            ):
                pr_el = children[pr_idx] if pr_idx is not None else None
                grid_el = children[grid_idx] if grid_idx is not None else None
                rest = [c for c in children if c is not pr_el and c is not grid_el]
                for c in children:
                    el.remove(c)
                if pr_el is not None:
                    el.append(pr_el)
                if grid_el is not None:
                    el.append(grid_el)
                for c in rest:
                    el.append(c)
                stats["tables_repaired"] += 1

        if fix_tables and el.tag == tc_tag:
            tc_children = list(el)
            if not tc_children or tc_children[-1].tag != p_tag:
                el.append(make_el("w:p"))
                stats["tables_repaired"] += 1

        if dedup_drawing_ids and el.tag in (docpr_tag, cnvpr_tag):
            raw_id = el.get("id") or ""
            if raw_id.isdigit() and int(raw_id) > 0 and int(raw_id) not in used_ids:
                used_ids.add(int(raw_id))
                seen_ids.add(int(raw_id))
            else:
                new_id = _alloc_id()
                used_ids.add(new_id)
                el.set("id", str(new_id))
                stats["drawing_ids_reassigned"] += 1

    return stats


def sanitize_docx_bytes(
    src_docx: Path,
    *,
    strip_update_prompts: bool = True,
) -> Tuple[bytes, Dict[str, Any]]:
    """Return strictly schema-clean .docx ZIP bytes + summary of any auto-healed OPC/OOXML issues.

    Guarantees Microsoft Word opens the package silently with zero "unreadable content" or
    "update fields?" modal dialogs:
      - Ensures every ZIP archive part has a matching `[Content_Types].xml` Default/Override entry.
      - Enforces ECMA-376 child ordering across `w:style`, `w:lvl`, `w:pPr`, `w:rPr`, `w:tblPr`,
        `w:trPr`, `w:tcPr`, `w:sectPr`, `w:tblBorders`, `w:tcBorders`, `w:pBdr`, `w:tcMar`,
        `w:tblCellMar`, and `w:settings`.
      - Enforces `w:tc` ending with `w:p` and `w:tblPr`/`w:tblGrid` leading `w:tbl`.
      - Ensures positive unique `wp:docPr/@id` and `pic:cNvPr/@id` per XML story.
      - Normalizes synthetic `ns0:`/`ns1:` prefixes on canonical OOXML namespaces.
      - Strips `w:updateFields` and `w:fldChar[@w:dirty]` prompts when `strip_update_prompts=True`.
    """
    report: Dict[str, Any] = {
        "content_types_added": [],
        "schema_reordered": 0,
        "update_fields_stripped": 0,
        "dirty_fields_stripped": 0,
        "tables_repaired": 0,
        "drawing_ids_reassigned": 0,
        "namespaces_normalized": 0,
    }

    buf = io.BytesIO()
    with zipfile.ZipFile(src_docx, "r") as zin, zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
        all_names = zin.namelist()
        for item in zin.infolist():
            name = item.filename
            data = zin.read(name)

            if name == "[Content_Types].xml":
                data, added_ct = ensure_content_types_complete(data, all_names)
                report["content_types_added"] = added_ct
            elif name == "word/settings.xml":
                s_root, s_ns = parse_xml(data)
                changed = False
                if strip_update_prompts:
                    before = len(list(s_root))
                    remove_children(s_root, ["w:updateFields"])
                    removed = before - len(list(s_root))
                    if removed:
                        report["update_fields_stripped"] += removed
                        changed = True
                if sort_children(s_root, SETTINGS_ORDER):
                    report["schema_reordered"] += 1
                    changed = True
                if changed:
                    data = serialize_xml(s_root, s_ns)
            elif name in ("word/styles.xml", "word/numbering.xml"):
                x_root, x_ns = parse_xml(data)
                st = _sanitize_xml_tree(x_root, strip_dirty=False, fix_tables=False, dedup_drawing_ids=False)
                if st["schema_reordered"] > 0:
                    report["schema_reordered"] += st["schema_reordered"]
                    data = serialize_xml(x_root, x_ns)
            elif name in ("word/document.xml", "word/footnotes.xml", "word/endnotes.xml") or (
                name.startswith(("word/header", "word/footer")) and name.endswith(".xml")
            ):
                x_root, x_ns = parse_xml(data)
                st = _sanitize_xml_tree(
                    x_root,
                    strip_dirty=strip_update_prompts,
                    fix_tables=True,
                    dedup_drawing_ids=True,
                )
                total_mut = sum(st.values())
                for k, v in st.items():
                    report[k] += v
                if total_mut > 0 or b"xmlns:ns0=" in data[:1024]:
                    if b"xmlns:ns0=" in data[:1024]:
                        report["namespaces_normalized"] += 1
                    data = serialize_xml(x_root, x_ns)
            elif name in ("word/webSettings.xml", "word/theme/theme1.xml"):
                head = data[:1024]
                if b"xmlns:ns0=" in head or b"xmlns:ns1=" in head:
                    x_root, x_ns = parse_xml(data)
                    data = serialize_xml(x_root, x_ns)
                    report["namespaces_normalized"] += 1

            zout.writestr(item, data)

    report["healed_total"] = (
        len(report["content_types_added"])
        + report["schema_reordered"]
        + report["update_fields_stripped"]
        + report["dirty_fields_stripped"]
        + report["tables_repaired"]
        + report["drawing_ids_reassigned"]
        + report["namespaces_normalized"]
    )
    return buf.getvalue(), report


def sanitize_docx_file(
    src_docx: Path,
    dst_docx: Optional[Path] = None,
    *,
    strip_update_prompts: bool = True,
) -> Dict[str, Any]:
    """Sanitize src_docx and write strictly valid OOXML to dst_docx (in-place if dst_docx is None)."""
    target = src_docx if dst_docx is None else dst_docx
    raw_bytes, report = sanitize_docx_bytes(src_docx, strip_update_prompts=strip_update_prompts)
    target.parent.mkdir(parents=True, exist_ok=True)
    if target.resolve() == src_docx.resolve():
        tmp = target.with_suffix(".san_tmp.docx")
        tmp.write_bytes(raw_bytes)
        tmp.replace(target)
    else:
        with open(target, "wb") as fh:
            fh.write(raw_bytes)
    return report
