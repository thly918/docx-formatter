"""Low-level OOXML XML helpers using Python stdlib ElementTree.

Ensures namespace prefix preservation, valid OOXML child element ordering,
and safe serialization so Microsoft Word / WPS open output files with zero warnings.
"""

from __future__ import annotations

import copy
import re
import xml.etree.ElementTree as ET
from typing import Dict, Iterable, List, Optional, Tuple

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
WP14_NS = "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
V_NS = "urn:schemas-microsoft-com:vml"
O_NS = "urn:schemas-microsoft-com:office:office"
W10_NS = "urn:schemas-microsoft-com:office:word"
W14_NS = "http://schemas.microsoft.com/office/word/2010/wordml"
W15_NS = "http://schemas.microsoft.com/office/word/2012/wordml"
WPC_NS = "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas"
WPG_NS = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"
WPS_NS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
WPI_NS = "http://schemas.microsoft.com/office/word/2010/wordprocessingInk"
WNE_NS = "http://schemas.microsoft.com/office/word/2006/wordml"
XML_NS = "http://www.w3.org/XML/1998/namespace"
RELS_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
CP_NS = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
DC_NS = "http://purl.org/dc/elements/1.1/"
DCTERMS_NS = "http://purl.org/dc/terms/"

STANDARD_OOXML_NS: Dict[str, str] = {
    "w": W_NS,
    "r": R_NS,
    "wp": WP_NS,
    "wp14": WP14_NS,
    "a": A_NS,
    "a14": "http://schemas.microsoft.com/office/drawing/2010/main",
    "a16": "http://schemas.microsoft.com/office/drawing/2014/main",
    "asvg": "http://schemas.microsoft.com/office/drawing/2016/SVG/main",
    "pic": PIC_NS,
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
    "dgm": "http://schemas.openxmlformats.org/drawingml/2006/diagram",
    "lc": "http://schemas.openxmlformats.org/drawingml/2006/lockedCanvas",
    "mc": MC_NS,
    "m": M_NS,
    "v": V_NS,
    "o": O_NS,
    "w10": W10_NS,
    "w14": W14_NS,
    "w15": W15_NS,
    "wpc": WPC_NS,
    "wpg": WPG_NS,
    "wps": WPS_NS,
    "wpi": WPI_NS,
    "wne": WNE_NS,
    "w16": "http://schemas.microsoft.com/office/word/2018/wordml",
    "w16cex": "http://schemas.microsoft.com/office/word/2018/wordml/cex",
    "w16cid": "http://schemas.microsoft.com/office/word/2016/wordml/cid",
    "w16se": "http://schemas.microsoft.com/office/word/2015/wordml/symex",
    "w16sdtdh": "http://schemas.microsoft.com/office/word/2020/wordml/sdtdatahash",
    "cx": "http://schemas.microsoft.com/office/drawing/2014/chartex",
    "cx1": "http://schemas.microsoft.com/office/drawing/2015/9/8/chartex",
    "cx2": "http://schemas.microsoft.com/office/drawing/2015/10/21/chartex",
    "cx3": "http://schemas.microsoft.com/office/drawing/2016/5/9/chartex",
    "cx4": "http://schemas.microsoft.com/office/drawing/2016/5/10/chartex",
    "cx5": "http://schemas.microsoft.com/office/drawing/2016/5/11/chartex",
    "cx6": "http://schemas.microsoft.com/office/drawing/2016/5/12/chartex",
    "cx7": "http://schemas.microsoft.com/office/drawing/2016/5/13/chartex",
    "cx8": "http://schemas.microsoft.com/office/drawing/2016/5/14/chartex",
    "aink": "http://schemas.microsoft.com/office/drawing/2016/ink",
    "am3d": "http://schemas.microsoft.com/office/drawing/2017/model3d",
    "cp": CP_NS,
    "dc": DC_NS,
    "dcterms": DCTERMS_NS,
}

# Canonical OOXML child orders (ECMA-376) to prevent Word schema warnings
PPR_ORDER: List[str] = [
    "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr",
    "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd",
    "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct",
    "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
    "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents",
    "suppressOverlap", "jc", "textDirection", "textAlignment",
    "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr",
    "pPrChange",
]

RPR_ORDER: List[str] = [
    "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps",
    "strike", "dstrike", "outline", "shadow", "emboss", "imprint",
    "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing",
    "w", "kern", "position", "sz", "szCs", "highlight", "u", "effect",
    "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang",
    "eastAsiaLayout", "specVanish", "oMath", "rPrChange",
]

TBLPR_ORDER: List[str] = [
    "tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize",
    "tblStyleColBandSize", "tblW", "jc", "tblCellSpacing", "tblInd",
    "tblBorders", "shd", "tblLayout", "tblCellMar", "tblLook",
    "tblCaption", "tblDescription", "tblPrChange",
]

TCPR_ORDER: List[str] = [
    "cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders",
    "shd", "noWrap", "tcMar", "textDirection", "tcFitText", "vAlign",
    "hideMark", "headers", "cellIns", "cellDel", "cellMerge", "tcPrChange",
]

SECTPR_ORDER: List[str] = [
    "headerReference", "footerReference", "footnotePr", "endnotePr", "type",
    "pgSz", "pgMar", "paperSrc", "pgBorders", "lnNumType", "pgNumType",
    "cols", "formProt", "vAlign", "noEndnote", "titlePg", "textDirection",
    "bidi", "rtlGutter", "docGrid", "printerSettings", "sectPrChange",
]

_XMLNS_DECL_RE = re.compile(r'xmlns(?::([A-Za-z0-9_.-]+))?="([^"]+)"')


def w_tag(local: str) -> str:
    return f"{{{W_NS}}}{local}"


def r_tag(local: str) -> str:
    return f"{{{R_NS}}}{local}"


def qn(ns: str, local: str) -> str:
    return f"{{{ns}}}{local}"


def local_name(tag: str) -> str:
    if "}" in tag:
        return tag.split("}", 1)[1]
    return tag


def clone_el(el: ET.Element) -> ET.Element:
    return copy.deepcopy(el)


def extract_ns_decls(xml_bytes: bytes) -> Dict[str, str]:
    """Extract xmlns[:prefix]="uri" declarations from the root element."""
    head = xml_bytes[:8192].decode("utf-8", errors="ignore")
    m = re.search(r"<[A-Za-z_][^>]*>", head)
    if not m:
        return {}
    tag_text = m.group(0)
    decls: Dict[str, str] = {}
    for prefix, uri in _XMLNS_DECL_RE.findall(tag_text):
        decls[prefix or ""] = uri
    return decls


def extract_all_ns_decls(xml_bytes: bytes) -> Dict[str, str]:
    """Extract all xmlns:prefix="uri" declarations anywhere in an XML document."""
    text = xml_bytes.decode("utf-8", errors="ignore")
    decls: Dict[str, str] = {}
    for prefix, uri in _XMLNS_DECL_RE.findall(text):
        if prefix and prefix not in decls:
            decls[prefix] = uri
    return decls


def register_ooxml_namespaces(extra: Optional[Dict[str, str]] = None) -> None:
    """Register standard and document-specific OOXML prefixes in ElementTree."""
    for prefix, uri in STANDARD_OOXML_NS.items():
        ET.register_namespace(prefix, uri)
    if extra:
        for prefix, uri in extra.items():
            if prefix:
                ET.register_namespace(prefix, uri)


def serialize_xml(
    root: ET.Element,
    preserve_root_ns: Optional[Dict[str, str]] = None,
    default_ns: Optional[str] = None,
) -> bytes:
    """Serialize an ElementTree root to clean UTF-8 XML bytes.

    When `preserve_root_ns` is given, any xmlns:prefix declarations that
    ElementTree omits (e.g. prefixes referenced only in mc:Ignorable) are
    re-injected onto the root tag so Word never flags unreadable content.
    """
    register_ooxml_namespaces(preserve_root_ns)
    if default_ns:
        ET.register_namespace("", default_ns)

    xml_str = ET.tostring(root, encoding="unicode")

    if preserve_root_ns:
        m = re.match(r"^(<[^\s>/]+)([^>]*)(/?>)", xml_str)
        if m:
            open_name, attrs, close_bracket = m.group(1), m.group(2), m.group(3)
            existing = set(p for p, _ in _XMLNS_DECL_RE.findall(attrs))
            additions: List[str] = []
            for prefix, uri in preserve_root_ns.items():
                if not prefix:
                    continue
                if prefix not in existing:
                    additions.append(f' xmlns:{prefix}="{uri}"')
            if additions:
                xml_str = open_name + attrs + "".join(additions) + close_bracket + xml_str[m.end():]

    header = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    return (header + xml_str).encode("utf-8")


def insert_ordered(parent: ET.Element, child: ET.Element, order: List[str]) -> ET.Element:
    """Insert `child` into `parent` respecting `order` of local tag names."""
    target_name = local_name(child.tag)
    try:
        target_idx = order.index(target_name)
    except ValueError:
        parent.append(child)
        return child

    for i, existing in enumerate(list(parent)):
        ex_name = local_name(existing.tag)
        try:
            ex_idx = order.index(ex_name)
        except ValueError:
            continue
        if ex_idx > target_idx:
            parent.insert(i, child)
            return child
    parent.append(child)
    return child


def get_or_create_pPr(p: ET.Element) -> ET.Element:
    pPr = p.find(w_tag("pPr"))
    if pPr is None:
        pPr = ET.Element(w_tag("pPr"))
        p.insert(0, pPr)
    return pPr


def get_or_create_rPr(r: ET.Element) -> ET.Element:
    rPr = r.find(w_tag("rPr"))
    if rPr is None:
        rPr = ET.Element(w_tag("rPr"))
        r.insert(0, rPr)
    return rPr


def get_or_create_tblPr(tbl: ET.Element) -> ET.Element:
    tblPr = tbl.find(w_tag("tblPr"))
    if tblPr is None:
        tblPr = ET.Element(w_tag("tblPr"))
        tbl.insert(0, tblPr)
    return tblPr


def set_child_ordered(
    parent: ET.Element,
    tag: str,
    order: List[str],
    attrib: Optional[Dict[str, str]] = None,
) -> ET.Element:
    """Replace or insert a direct child with given tag and attributes."""
    existing = parent.find(tag)
    if existing is not None:
        parent.remove(existing)
    child = ET.Element(tag, attrib or {})
    return insert_ordered(parent, child, order)


def remove_children(parent: Optional[ET.Element], local_names: Iterable[str]) -> None:
    if parent is None:
        return
    names = set(local_names)
    for child in list(parent):
        if local_name(child.tag) in names:
            parent.remove(child)


def get_text(el: Optional[ET.Element]) -> str:
    """Extract all visible text from `<w:t>` and `<w:tab>` elements."""
    if el is None:
        return ""
    parts: List[str] = []
    for node in el.iter():
        ln = local_name(node.tag)
        if ln == "t" and node.text:
            parts.append(node.text)
        elif ln == "tab":
            parts.append("\t")
    return "".join(parts)


def get_p_style(p: ET.Element) -> Optional[str]:
    pPr = p.find(w_tag("pPr"))
    if pPr is None:
        return None
    ps = pPr.find(w_tag("pStyle"))
    return ps.get(w_tag("val")) if ps is not None else None


def get_p_num_pr(p: ET.Element) -> Optional[Tuple[Optional[str], Optional[str]]]:
    pPr = p.find(w_tag("pPr"))
    if pPr is None:
        return None
    np = pPr.find(w_tag("numPr"))
    if np is None:
        return None
    nid_el = np.find(w_tag("numId"))
    ilvl_el = np.find(w_tag("ilvl"))
    nid = nid_el.get(w_tag("val")) if nid_el is not None else None
    ilvl = ilvl_el.get(w_tag("val")) if ilvl_el is not None else "0"
    return (nid, ilvl)


def get_p_jc(p: ET.Element) -> Optional[str]:
    pPr = p.find(w_tag("pPr"))
    if pPr is None:
        return None
    jc = pPr.find(w_tag("jc"))
    return jc.get(w_tag("val")) if jc is not None else None


def get_p_ind(p: ET.Element) -> Dict[str, str]:
    pPr = p.find(w_tag("pPr"))
    if pPr is None:
        return {}
    ind = pPr.find(w_tag("ind"))
    if ind is None:
        return {}
    return {local_name(k): v for k, v in ind.attrib.items()}


def has_page_break(p: ET.Element) -> bool:
    pPr = p.find(w_tag("pPr"))
    if pPr is not None and pPr.find(w_tag("pageBreakBefore")) is not None:
        return True
    for br in p.findall(f".//{w_tag('br')}"):
        if br.get(w_tag("type")) == "page":
            return True
    return False


def has_drawing(el: ET.Element) -> bool:
    return (
        el.find(f".//{w_tag('drawing')}") is not None
        or el.find(f".//{w_tag('pict')}") is not None
    )


def is_bool_on(el: Optional[ET.Element]) -> bool:
    """Interpret OOXML toggle properties like `<w:b/>` vs `<w:b w:val='0'/>`."""
    if el is None:
        return False
    val = el.get(w_tag("val"))
    if val is None:
        return True
    return val.lower() not in ("0", "false", "off", "none")


def set_t_text(t_el: ET.Element, text: str) -> None:
    t_el.text = text
    if text.startswith(" ") or text.endswith(" ") or "  " in text:
        t_el.set(f"{{{XML_NS}}}space", "preserve")
    else:
        t_el.attrib.pop(f"{{{XML_NS}}}space", None)
