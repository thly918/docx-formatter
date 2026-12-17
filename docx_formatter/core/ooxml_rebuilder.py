"""Template-first OOXML rebuilder.

Uses the template .docx as the base package shell (preserving styles, theme,
numbering definitions, cover layout/logo, and footers), injects cover slots,
copies & remaps target media/hyperlinks/bookmarks, and rebuilds body content
according to the user-confirmed MappingPlan.
"""

from __future__ import annotations

import re
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Dict, List, Optional, Set, Tuple

from .doc_analyzer import is_toc_content_control, is_toc_title_text
from .inline_cleaner import (
    HEADING_PREFIX_RE,
    ORDERED_LIST_PREFIX_RE,
    UNORDERED_LIST_PREFIX_RE,
    clean_paragraph_runs,
    strip_leading_prefix,
)
from .linter import lint_document
from .schema import (
    CoverSlots,
    ElementInfo,
    FormatOptions,
    FormatResult,
    LintIssue,
    MappingPlan,
    Role,
    TemplateProfile,
)
from .xml_utils import (
    A_NS,
    CT_NS,
    PIC_NS,
    PPR_ORDER,
    RELS_NS,
    RPR_ORDER,
    SECTPR_ORDER,
    TBLPR_ORDER,
    TCPR_ORDER,
    V_NS,
    WP_NS,
    clone_el,
    extract_all_ns_decls,
    extract_ns_decls,
    get_or_create_pPr,
    register_ooxml_namespaces,
    get_or_create_rPr,
    get_or_create_tblPr,
    get_text,
    has_page_break,
    insert_ordered,
    local_name,
    qn,
    r_tag,
    remove_children,
    serialize_xml,
    set_child_ordered,
    set_t_text,
    w_tag,
)

_MEDIA_CONTENT_TYPES: Dict[str, str] = {
    "png": "image/png",
    "jpg": "image/jpeg",
    "jpeg": "image/jpeg",
    "gif": "image/gif",
    "bmp": "image/bmp",
    "webp": "image/webp",
    "tif": "image/tiff",
    "tiff": "image/tiff",
    "emf": "image/x-emf",
    "wmf": "image/x-wmf",
    "svg": "image/svg+xml",
}

_HEADER_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header"
_HEADER_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"

_HEADING_ROLE_LEVEL: Dict[Role, int] = {
    Role.HEADING_1: 1,
    Role.HEADING_2: 2,
    Role.HEADING_3: 3,
    Role.HEADING_4: 4,
    Role.HEADING_5: 5,
    Role.HEADING_6: 6,
}

_ORDERED_LIST_LEVEL: Dict[Role, int] = {
    Role.LIST_ORDERED_1: 0,
    Role.LIST_ORDERED_2: 1,
    Role.LIST_ORDERED_3: 2,
}

_UNORDERED_LIST_LEVEL: Dict[Role, int] = {
    Role.LIST_UNORDERED_1: 0,
    Role.LIST_UNORDERED_2: 1,
    Role.LIST_UNORDERED_3: 2,
}


def _parse_rels(rels_bytes: bytes) -> Tuple[ET.Element, Dict[str, ET.Element], int]:
    root = ET.fromstring(rels_bytes)
    by_id: Dict[str, ET.Element] = {}
    max_num = 0
    for rel in root:
        rid = rel.get("Id") or ""
        by_id[rid] = rel
        m = re.match(r"^rId(\d+)$", rid)
        if m:
            max_num = max(max_num, int(m.group(1)))
    return root, by_id, max_num + 1


def _ensure_content_type_default(ct_root: ET.Element, ext: str, content_type: str) -> None:
    ext_l = ext.lower().lstrip(".")
    for el in ct_root:
        if local_name(el.tag) == "Default" and (el.get("Extension") or "").lower() == ext_l:
            return
    default_el = ET.Element(qn(CT_NS, "Default"), {"Extension": ext_l, "ContentType": content_type})
    ct_root.insert(0, default_el)


def _ensure_content_type_override(ct_root: ET.Element, part_name: str, content_type: str) -> None:
    for el in ct_root:
        if local_name(el.tag) == "Override" and el.get("PartName") == part_name:
            return
    ov = ET.Element(qn(CT_NS, "Override"), {"PartName": part_name, "ContentType": content_type})
    ct_root.append(ov)


def _collect_referenced_rids(elements: List[ET.Element]) -> Set[str]:
    rids: Set[str] = set()
    rid_attrs = (r_tag("id"), r_tag("embed"), r_tag("link"))
    for el in elements:
        for node in el.iter():
            for attr in rid_attrs:
                val = node.get(attr)
                if val:
                    rids.add(val)
    return rids


def _remap_element_ids(
    el: ET.Element,
    rid_remap: Dict[str, str],
    bm_remap: Dict[str, str],
    next_bm_id: List[int],
    next_docpr_id: List[int],
) -> None:
    """Rewrite rId references, bookmark IDs, and drawing docPr IDs inside a copied element."""
    rid_attrs = (r_tag("id"), r_tag("embed"), r_tag("link"))
    docpr_tag = qn(WP_NS, "docPr")
    cnvpr_tag = qn(PIC_NS, "cNvPr")
    bm_start_tag = w_tag("bookmarkStart")
    bm_end_tag = w_tag("bookmarkEnd")

    for node in el.iter():
        for attr in rid_attrs:
            old = node.get(attr)
            if old and old in rid_remap:
                node.set(attr, rid_remap[old])

        if node.tag == bm_start_tag:
            old_bm = node.get(w_tag("id"))
            if old_bm is not None:
                if old_bm not in bm_remap:
                    bm_remap[old_bm] = str(next_bm_id[0])
                    next_bm_id[0] += 1
                node.set(w_tag("id"), bm_remap[old_bm])
        elif node.tag == bm_end_tag:
            old_bm = node.get(w_tag("id"))
            if old_bm is not None:
                if old_bm not in bm_remap:
                    bm_remap[old_bm] = str(next_bm_id[0])
                    next_bm_id[0] += 1
                node.set(w_tag("id"), bm_remap[old_bm])
        elif node.tag == docpr_tag or node.tag == cnvpr_tag:
            node.set("id", str(next_docpr_id[0]))
            next_docpr_id[0] += 1


def _allocate_restarted_num_id(
    numbering_root: Optional[ET.Element],
    abstract_num_id: Optional[str],
) -> Optional[str]:
    """Append a new <w:num> referencing `abstract_num_id` with startOverride=1."""
    if numbering_root is None or not abstract_num_id:
        return None
    max_id = 0
    for num in numbering_root.findall(w_tag("num")):
        nid = num.get(w_tag("numId")) or "0"
        if nid.isdigit():
            max_id = max(max_id, int(nid))
    new_id = str(max_id + 1)
    num_el = ET.SubElement(numbering_root, w_tag("num"), {w_tag("numId"): new_id})
    ET.SubElement(num_el, w_tag("abstractNumId"), {w_tag("val"): abstract_num_id})
    for lvl in range(3):
        ov = ET.SubElement(num_el, w_tag("lvlOverride"), {w_tag("ilvl"): str(lvl)})
        ET.SubElement(ov, w_tag("startOverride"), {w_tag("val"): "1"})
    return new_id


def _inject_cover_table(
    cover_tbl: ET.Element,
    slots: CoverSlots,
    options: FormatOptions,
    fixes: List[str],
) -> None:
    """Inject CoverSlots into a template cover layout table while preserving logo & styles."""
    rows = cover_tbl.findall(w_tag("tr"))
    if not rows:
        return

    # Row 0: Logo (untouched) + Classification checkbox / text
    if len(rows) >= 1 and slots.classification:
        cell0 = rows[0].find(w_tag("tc"))
        if cell0 is not None:
            p0 = cell0.find(w_tag("p"))
            if p0 is not None:
                runs = list(p0.findall(w_tag("r")))
                sym_indices = [i for i, r in enumerate(runs) if r.find(w_tag("sym")) is not None]
                if len(sym_indices) >= 2:
                    # Template uses Webdings checkbox symbols before '通用' and '保密'
                    cls_val = slots.classification.strip()
                    choose_secret = any(k in cls_val for k in ("保密", "秘密", "机密", "绝密"))
                    for sym_pos, r_idx in enumerate(sym_indices[:2]):
                        sym = runs[r_idx].find(w_tag("sym"))
                        if sym is None:
                            continue
                        checked = (sym_pos == 1 and choose_secret) or (sym_pos == 0 and not choose_secret)
                        if checked:
                            sym.set(w_tag("font"), "Wingdings")
                            sym.set(w_tag("char"), "F0FE")
                        else:
                            sym.set(w_tag("font"), "Webdings")
                            sym.set(w_tag("char"), "F063")
                    fixes.append(f"封面密级已勾选为「{'保密' if choose_secret else '通用'}」（保留模板Logo）")
                else:
                    # Fallback: replace text after '密级：'
                    for r in runs:
                        t_el = r.find(w_tag("t"))
                        if t_el is not None and t_el.text and "密级" in t_el.text:
                            idx_colon = max(t_el.text.find("："), t_el.text.find(":"))
                            if idx_colon >= 0:
                                set_t_text(t_el, t_el.text[: idx_colon + 1] + slots.classification)
                                fixes.append(f"封面密级已更新为「{slots.classification}」")
                                break

    # Row 1: Main Title (and optional subtitle metadata)
    if len(rows) >= 2 and slots.title_lines:
        cell1 = rows[1].find(w_tag("tc"))
        if cell1 is not None:
            orig_ps = cell1.findall(w_tag("p"))
            proto_pPr = clone_el(orig_ps[0].find(w_tag("pPr"))) if (orig_ps and orig_ps[0].find(w_tag("pPr")) is not None) else None
            proto_rPr = None
            for op in orig_ps:
                for r in op.findall(w_tag("r")):
                    if get_text(r).strip() and r.find(w_tag("rPr")) is not None:
                        proto_rPr = clone_el(r.find(w_tag("rPr")))
                        break
                if proto_rPr is not None:
                    break

            for op in orig_ps:
                cell1.remove(op)

            # Use 36pt (template default) unless title is very long (>40 chars total -> 28pt/32pt)
            total_title_chars = sum(len(line) for line in slots.title_lines)
            title_sz_override: Optional[str] = None
            if total_title_chars > 38:
                title_sz_override = "60"  # 30pt fits cleanly in exact-height cover cell

            for line in slots.title_lines:
                new_p = ET.SubElement(cell1, w_tag("p"))
                if proto_pPr is not None:
                    ppr_copy = clone_el(proto_pPr)
                    if title_sz_override:
                        p_rpr = ppr_copy.find(w_tag("rPr"))
                        if p_rpr is not None:
                            set_child_ordered(p_rpr, w_tag("sz"), RPR_ORDER, {w_tag("val"): title_sz_override})
                    new_p.append(ppr_copy)
                else:
                    pPr = ET.SubElement(new_p, w_tag("pPr"))
                    ET.SubElement(pPr, w_tag("jc"), {w_tag("val"): "center"})
                new_r = ET.SubElement(new_p, w_tag("r"))
                if proto_rPr is not None:
                    rpr_copy = clone_el(proto_rPr)
                    if title_sz_override:
                        set_child_ordered(rpr_copy, w_tag("sz"), RPR_ORDER, {w_tag("val"): title_sz_override})
                    new_r.append(rpr_copy)
                t_el = ET.SubElement(new_r, w_tag("t"))
                set_t_text(t_el, line)

            if options.include_cover_meta_in_title_cell and slots.subtitle_meta:
                for m_idx, meta_line in enumerate(slots.subtitle_meta):
                    mp = ET.SubElement(cell1, w_tag("p"))
                    mpPr = ET.SubElement(mp, w_tag("pPr"))
                    ET.SubElement(
                        mpPr,
                        w_tag("spacing"),
                        {w_tag("before"): "280" if m_idx == 0 else "100", w_tag("line"): "240", w_tag("lineRule"): "auto"},
                    )
                    ET.SubElement(mpPr, w_tag("jc"), {w_tag("val"): "center"})
                    mr = ET.SubElement(mp, w_tag("r"))
                    mrPr = ET.SubElement(mr, w_tag("rPr"))
                    ET.SubElement(
                        mrPr,
                        w_tag("rFonts"),
                        {w_tag("ascii"): "Times New Roman", w_tag("eastAsia"): "宋体", w_tag("hAnsi"): "Times New Roman"},
                    )
                    sz_val = "28" if m_idx == 0 else "22"
                    ET.SubElement(mrPr, w_tag("sz"), {w_tag("val"): sz_val})
                    ET.SubElement(mrPr, w_tag("szCs"), {w_tag("val"): sz_val})
                    mt = ET.SubElement(mr, w_tag("t"))
                    set_t_text(mt, meta_line)
            fixes.append(f"封面标题已注入模板封面表（{len(slots.title_lines)} 行主标题）")

    # Row 2: Organization & Date (also strips stray page break inside cell)
    if len(rows) >= 3:
        cell2 = rows[2].find(w_tag("tc"))
        if cell2 is not None:
            orig_ps = cell2.findall(w_tag("p"))
            org_pPr = clone_el(orig_ps[0].find(w_tag("pPr"))) if (len(orig_ps) >= 1 and orig_ps[0].find(w_tag("pPr")) is not None) else None
            org_rPr = None
            if len(orig_ps) >= 1:
                for r in orig_ps[0].findall(w_tag("r")):
                    if get_text(r).strip() and r.find(w_tag("rPr")) is not None:
                        org_rPr = clone_el(r.find(w_tag("rPr")))
                        break
            date_pPr = clone_el(orig_ps[1].find(w_tag("pPr"))) if (len(orig_ps) >= 2 and orig_ps[1].find(w_tag("pPr")) is not None) else org_pPr
            date_rPr = org_rPr
            if len(orig_ps) >= 2:
                for r in orig_ps[1].findall(w_tag("r")):
                    if get_text(r).strip() and r.find(w_tag("rPr")) is not None:
                        date_rPr = clone_el(r.find(w_tag("rPr")))
                        break

            org_text = slots.organization or (get_text(orig_ps[0]).strip() if len(orig_ps) >= 1 else "")
            date_text = slots.date or (get_text(orig_ps[1]).strip() if len(orig_ps) >= 2 else "")

            for op in orig_ps:
                cell2.remove(op)

            if org_text:
                p_org = ET.SubElement(cell2, w_tag("p"))
                if org_pPr is not None:
                    p_org.append(clone_el(org_pPr))
                r_org = ET.SubElement(p_org, w_tag("r"))
                if org_rPr is not None:
                    r_org.append(clone_el(org_rPr))
                set_t_text(ET.SubElement(r_org, w_tag("t")), org_text)

            if date_text:
                p_dt = ET.SubElement(cell2, w_tag("p"))
                if date_pPr is not None:
                    p_dt.append(clone_el(date_pPr))
                r_dt = ET.SubElement(p_dt, w_tag("r"))
                if date_rPr is not None:
                    r_dt.append(clone_el(date_rPr))
                set_t_text(ET.SubElement(r_dt, w_tag("t")), date_text)

            fixes.append(f"封面落款与日期已对齐模板楷体格式（{org_text} / {date_text}）")


def _build_sect_pr(
    template_sect_pr: ET.Element,
    *,
    is_first_section: bool,
    orient: str,
    header_rid: Optional[str],
) -> ET.Element:
    """Construct a normalized <w:sectPr> inheriting template page geometry & footer."""
    sp = clone_el(template_sect_pr)
    # Clean headerReference; only attach on section 1 if explicitly requested
    remove_children(sp, ["headerReference"])
    if is_first_section and header_rid:
        hdr_el = ET.Element(
            w_tag("headerReference"),
            {w_tag("type"): "default", r_tag("id"): header_rid},
        )
        insert_ordered(sp, hdr_el, SECTPR_ORDER)

    if not is_first_section:
        # Subsequent sections continue numbering & inherit default header/footer without titlePg
        remove_children(sp, ["footerReference", "titlePg", "pgNumType"])

    if orient == "landscape":
        pgSz = sp.find(w_tag("pgSz"))
        if pgSz is not None:
            w_val = pgSz.get(w_tag("w")) or "11906"
            h_val = pgSz.get(w_tag("h")) or "16838"
            long_side = str(max(int(w_val), int(h_val)))
            short_side = str(min(int(w_val), int(h_val)))
            pgSz.set(w_tag("w"), long_side)
            pgSz.set(w_tag("h"), short_side)
            pgSz.set(w_tag("orient"), "landscape")
        pgMar = sp.find(w_tag("pgMar"))
        if pgMar is not None:
            pgMar.set(w_tag("top"), "1020")
            pgMar.set(w_tag("bottom"), "1020")
            pgMar.set(w_tag("left"), "1134")
            pgMar.set(w_tag("right"), "1134")
    else:
        pgSz = sp.find(w_tag("pgSz"))
        if pgSz is not None:
            pgSz.attrib.pop(w_tag("orient"), None)
    return sp


def _color_clean_kwargs(options: FormatOptions, *, structural: bool) -> Dict[str, bool]:
    mode = options.font_color_mode
    if mode == "template_all":
        return {
            "strip_color_always": True,
            "strip_all_uniform_color": True,
            "strip_superscript_color": True,
        }
    if mode == "template_smart":
        return {
            "strip_color_always": structural,
            "strip_all_uniform_color": True,
            "strip_superscript_color": False,
        }
    return {
        "strip_color_always": False,
        "strip_all_uniform_color": False,
        "strip_superscript_color": False,
    }


def _format_table(
    tbl: ET.Element,
    profile: TemplateProfile,
    options: FormatOptions,
    color_counter: Optional[List[int]] = None,
) -> None:
    """Apply template Table style, uniform borders, header repetition, and clean cell runs."""
    rows = tbl.findall(w_tag("tr"))
    if not rows:
        return
    col_count = max((len(r.findall(w_tag("tc"))) for r in rows), default=1)

    tblPr = get_or_create_tblPr(tbl)
    if profile.table_style_id:
        set_child_ordered(
            tblPr,
            w_tag("tblStyle"),
            TBLPR_ORDER,
            {w_tag("val"): profile.table_style_id},
        )
    set_child_ordered(tblPr, w_tag("jc"), TBLPR_ORDER, {w_tag("val"): "center"})
    # Remove manual inconsistent gray borders so template Table style borders unify all tables
    remove_children(tblPr, ["tblBorders"])
    set_child_ordered(
        tblPr,
        w_tag("tblLook"),
        TBLPR_ORDER,
        {
            w_tag("val"): "04A0",
            w_tag("firstRow"): "1",
            w_tag("lastRow"): "0",
            w_tag("firstColumn"): "0",
            w_tag("lastColumn"): "0",
            w_tag("noHBand"): "0",
            w_tag("noVBand"): "1",
        },
    )
    # Ensure full usable width if auto
    tblW = tblPr.find(w_tag("tblW"))
    if tblW is None or (tblW.get(w_tag("type")) == "auto" and tblW.get(w_tag("w")) == "0"):
        set_child_ordered(
            tblPr,
            w_tag("tblW"),
            TBLPR_ORDER,
            {w_tag("w"): "5000", w_tag("type"): "pct"},
        )

    # Decide target cell font size (half-points) in adaptive vs strict mode
    target_sz: Optional[int] = None
    if options.table_mode == "adaptive":
        if col_count >= 7:
            target_sz = 18  # 9pt
        elif col_count >= 5:
            target_sz = 20  # 10pt
        elif col_count == 4:
            target_sz = 21  # 10.5pt
        else:
            target_sz = None  # inherit template 12pt
    else:
        target_sz = None  # strict template size

    for r_idx, tr in enumerate(rows):
        trPr = tr.find(w_tag("trPr"))
        if r_idx == 0:
            if trPr is None:
                trPr = ET.Element(w_tag("trPr"))
                tr.insert(0, trPr)
            if trPr.find(w_tag("tblHeader")) is None:
                ET.SubElement(trPr, w_tag("tblHeader"))
            if trPr.find(w_tag("cnfStyle")) is None:
                ET.SubElement(
                    trPr,
                    w_tag("cnfStyle"),
                    {
                        w_tag("val"): "100000000000",
                        w_tag("firstRow"): "1",
                        w_tag("lastRow"): "0",
                        w_tag("firstColumn"): "0",
                        w_tag("lastColumn"): "0",
                        w_tag("oddVBand"): "0",
                        w_tag("evenVBand"): "0",
                        w_tag("oddHBand"): "0",
                        w_tag("evenHBand"): "0",
                        w_tag("firstRowFirstColumn"): "0",
                        w_tag("firstRowLastColumn"): "0",
                        w_tag("lastRowFirstColumn"): "0",
                        w_tag("lastRowLastColumn"): "0",
                    },
                )

        for tc in tr.findall(w_tag("tc")):
            tcPr = tc.find(w_tag("tcPr"))
            if tcPr is not None:
                remove_children(tcPr, ["tcBorders"])
                if r_idx == 0 and options.table_header_shading == "template":
                    remove_children(tcPr, ["shd"])
                # Ensure vertical center alignment
                if tcPr.find(w_tag("vAlign")) is None:
                    insert_ordered(tcPr, ET.Element(w_tag("vAlign"), {w_tag("val"): "center"}), TCPR_ORDER)

            for p in tc.findall(w_tag("p")):
                pPr = get_or_create_pPr(p)
                if profile.table_cell_style_id:
                    set_child_ordered(pPr, w_tag("pStyle"), PPR_ORDER, {w_tag("val"): profile.table_cell_style_id})
                remove_children(pPr, ["ind"])
                set_child_ordered(
                    pPr,
                    w_tag("spacing"),
                    PPR_ORDER,
                    {w_tag("before"): "40", w_tag("after"): "40", w_tag("line"): "260", w_tag("lineRule"): "auto"},
                )
                if r_idx == 0:
                    set_child_ordered(pPr, w_tag("jc"), PPR_ORDER, {w_tag("val"): "center"})
                clean_paragraph_runs(
                    p,
                    strip_bold_always=(r_idx == 0 and bool(profile.table_style_id)),  # Table firstRow style provides bold
                    strip_all_uniform_bold=False,
                    strip_fonts=True,
                    strip_size=True,
                    preserve_sz_value=target_sz,
                    hyperlink_style_id=profile.hyperlink_style_id,
                    hyperlink_style_mode=options.hyperlink_style_mode,
                    color_counter=color_counter,
                    **_color_clean_kwargs(options, structural=(r_idx == 0)),
                )


# ---------------------------------------------------------------------------
# Table of contents (目录)
# ---------------------------------------------------------------------------

_TOC_ROLES = (Role.TOC_TITLE, Role.TOC_ENTRY)
_TOC_INSTR = ' TOC \\o "1-3" \\h \\z \\u '
_DEFAULT_TOC_TITLE = "目 录"
_CN_DIGITS = "零一二三四五六七八九"


def _style_by_name(styles_root: ET.Element, name: str) -> Optional[ET.Element]:
    target = name.lower()
    for st in styles_root.findall(w_tag("style")):
        if st.get(w_tag("type")) != "paragraph":
            continue
        n_el = st.find(w_tag("name"))
        if n_el is not None and (n_el.get(w_tag("val")) or "").lower() == target:
            return st
    return None


def _unique_style_id(styles_root: ET.Element, preferred: str) -> str:
    used = {st.get(w_tag("styleId")) for st in styles_root.findall(w_tag("style"))}
    if preferred not in used:
        return preferred
    n = 1
    while f"DF{preferred}{n}" in used:
        n += 1
    return f"DF{preferred}{n}"


def _make_para_style(
    style_id: str,
    name: str,
    based_on: str,
    *,
    ppr_children: List[ET.Element],
    rpr_children: List[ET.Element],
    qformat: bool = False,
) -> ET.Element:
    st = ET.Element(w_tag("style"), {w_tag("type"): "paragraph", w_tag("styleId"): style_id})
    ET.SubElement(st, w_tag("name"), {w_tag("val"): name})
    ET.SubElement(st, w_tag("basedOn"), {w_tag("val"): based_on})
    ET.SubElement(st, w_tag("next"), {w_tag("val"): based_on})
    ET.SubElement(st, w_tag("uiPriority"), {w_tag("val"): "39"})
    ET.SubElement(st, w_tag("unhideWhenUsed"))
    if qformat:
        ET.SubElement(st, w_tag("qFormat"))
    ppr = ET.SubElement(st, w_tag("pPr"))
    ppr.extend(ppr_children)
    rpr = ET.SubElement(st, w_tag("rPr"))
    rpr.extend(rpr_children)
    return st


def _el(tag: str, **attrs: str) -> ET.Element:
    return ET.Element(w_tag(tag), {w_tag(k): v for k, v in attrs.items()})


def _toc_text_width(sect_pr: ET.Element) -> int:
    """Usable text width (twips) for right-aligned TOC page numbers."""
    pg_sz = sect_pr.find(w_tag("pgSz"))
    pg_mar = sect_pr.find(w_tag("pgMar"))

    def _iv(el: Optional[ET.Element], attr: str, default: int) -> int:
        try:
            return int(el.get(w_tag(attr)) or default) if el is not None else default
        except ValueError:
            return default

    width = _iv(pg_sz, "w", 11906)
    if pg_sz is not None and pg_sz.get(w_tag("orient")) == "landscape":
        width = min(width, _iv(pg_sz, "h", 16838))
    usable = width - _iv(pg_mar, "left", 1800) - _iv(pg_mar, "right", 1800) - _iv(pg_mar, "gutter", 0)
    return max(usable, 4000)


def _ensure_toc_styles(
    styles_root: ET.Element,
    normal_sid: str,
    text_width: int,
) -> Tuple[str, Dict[int, str], bool]:
    """Return (title_style_id, {level: toc_style_id}, template_defined).

    If the template defines its own `toc 1`, keep its TOC styles and fill missing levels.
    The defaults in the output styles.xml are:
      - TOC Heading: 黑体 三号 加粗 居中 段前段后 12 磅，不编号、大纲级别=正文
      - toc 1/2/3:   宋体 + Times New Roman 小四、1.5 倍行距、纯黑、点状前导符右对齐页码；
                     目录 1 顶格加粗，目录 2 左缩进 1 字符，目录 3 左缩进 2 字符
    """
    tpl_toc1 = _style_by_name(styles_root, "toc 1")
    template_defined = tpl_toc1 is not None
    toc_sids: Dict[int, str] = {}

    def _replace_or_new(name: str, preferred_id: str) -> str:
        existing = _style_by_name(styles_root, name)
        if existing is not None:
            sid = existing.get(w_tag("styleId")) or preferred_id
            styles_root.remove(existing)
            return sid
        return _unique_style_id(styles_root, preferred_id)

    def _fonts(ea: str) -> ET.Element:
        return _el("rFonts", ascii="Times New Roman", eastAsia=ea, hAnsi="Times New Roman", cs="Times New Roman")

    for lvl in (1, 2, 3):
        name = f"toc {lvl}"
        existing = _style_by_name(styles_root, name) if template_defined else None
        if existing is not None and (sid := existing.get(w_tag("styleId"))):
            toc_sids[lvl] = sid
            continue
        sid = _replace_or_new(name, f"TOC{lvl}")
        tabs = _el("tabs")
        tabs.append(_el("tab", val="right", leader="dot", pos=str(text_width)))
        indent_chars = (lvl - 1) * 100
        rpr: List[ET.Element] = [_fonts("宋体")]
        if lvl == 1:
            rpr += [_el("b"), _el("bCs")]
        rpr += [_el("color", val="000000"), _el("sz", val="24"), _el("szCs", val="24")]
        styles_root.append(
            _make_para_style(
                sid,
                name,
                normal_sid,
                ppr_children=[
                    tabs,
                    _el("spacing", before="0", after="0", line="360", lineRule="auto"),
                    _el(
                        "ind",
                        left=str(indent_chars * 24 // 10),
                        leftChars=str(indent_chars),
                        firstLine="0",
                        firstLineChars="0",
                    ),
                    _el("jc", val="left"),
                ],
                rpr_children=rpr,
            )
        )
        toc_sids[lvl] = sid

    title_st = _style_by_name(styles_root, "TOC Heading")
    if title_st is not None and template_defined:
        title_sid = title_st.get(w_tag("styleId")) or ""
    else:
        title_sid = _replace_or_new("TOC Heading", "TOCHeading")
        styles_root.append(
            _make_para_style(
                title_sid,
                "TOC Heading",
                normal_sid,
                qformat=True,
                ppr_children=[
                    _el("keepNext"),
                    _el("keepLines"),
                    _el("spacing", before="240", after="240", line="240", lineRule="auto"),
                    _el("ind", left="0", leftChars="0", firstLine="0", firstLineChars="0"),
                    _el("jc", val="center"),
                    _el("outlineLvl", val="9"),
                ],
                rpr_children=[
                    _fonts("黑体"),
                    _el("b"),
                    _el("bCs"),
                    _el("color", val="000000"),
                    _el("sz", val="32"),
                    _el("szCs", val="32"),
                ],
            )
        )
    return title_sid, toc_sids, template_defined


def _format_number(value: int, num_fmt: str) -> str:
    fmt = (num_fmt or "decimal").lower()
    if fmt in ("chinesecounting", "chinesecountingthousand", "ideographtraditional") and 0 < value < 100:
        tens, ones = divmod(value, 10)
        if tens == 0:
            return _CN_DIGITS[ones]
        return ("" if tens == 1 else _CN_DIGITS[tens]) + "十" + (_CN_DIGITS[ones] if ones else "")
    if fmt == "upperletter" and 0 < value <= 26:
        return chr(ord("A") + value - 1)
    if fmt == "lowerletter" and 0 < value <= 26:
        return chr(ord("a") + value - 1)
    return str(value)


def _heading_number_text(profile: TemplateProfile, level: int, counters: List[int]) -> str:
    """Render the template's automatic heading number (e.g. '2.1.3') for the cached TOC text."""
    numbering = profile.heading_numbering or {}
    if not numbering.get("enabled"):
        return ""
    levels = numbering.get("levels", {}) or {}
    lvl_text = (levels.get(str(level), {}) or {}).get("lvlText") or ""
    if not lvl_text:
        return ""

    def _sub(m: "re.Match[str]") -> str:
        k = int(m.group(1))
        fmt = (levels.get(str(k), {}) or {}).get("numFmt") or "decimal"
        return _format_number(counters[k - 1] if 0 < k <= len(counters) else 0, fmt)

    return re.sub(r"%(\d)", _sub, lvl_text).strip()


def _add_bookmark(p: ET.Element, name: str, bm_id: str) -> None:
    start = ET.Element(w_tag("bookmarkStart"), {w_tag("id"): bm_id, w_tag("name"): name})
    insert_at = 1 if (len(p) and local_name(p[0].tag) == "pPr") else 0
    p.insert(insert_at, start)
    p.append(ET.Element(w_tag("bookmarkEnd"), {w_tag("id"): bm_id}))


def _fld_run(fld_type: str) -> ET.Element:
    r = ET.Element(w_tag("r"))
    ET.SubElement(r, w_tag("fldChar"), {w_tag("fldCharType"): fld_type})
    return r


def _instr_run(instr: str) -> ET.Element:
    r = ET.Element(w_tag("r"))
    it = ET.SubElement(r, w_tag("instrText"))
    it.text = instr
    it.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    return r


def _text_run(text: str) -> ET.Element:
    r = ET.Element(w_tag("r"))
    set_t_text(ET.SubElement(r, w_tag("t")), text)
    return r


def _build_toc_block(
    title_text: str,
    title_sid: str,
    toc_sids: Dict[int, str],
    entries: List[Tuple[int, str, str, str]],
    text_width: int,
    *,
    page_break_before: bool,
) -> List[ET.Element]:
    """Build「目 录」title + a Word TOC field whose cached result lists `entries`.

    entries: (level 1-3, number text, heading text, bookmark name). Cached page numbers are
    left empty; they are filled by refresh_toc_page_numbers() or Word's「更新域」.
    """
    out: List[ET.Element] = []

    title_p = ET.Element(w_tag("p"))
    t_ppr = ET.SubElement(title_p, w_tag("pPr"))
    ET.SubElement(t_ppr, w_tag("pStyle"), {w_tag("val"): title_sid})
    if page_break_before:
        ET.SubElement(t_ppr, w_tag("pageBreakBefore"))
    np_el = ET.SubElement(t_ppr, w_tag("numPr"))
    ET.SubElement(np_el, w_tag("ilvl"), {w_tag("val"): "0"})
    ET.SubElement(np_el, w_tag("numId"), {w_tag("val"): "0"})
    ET.SubElement(t_ppr, w_tag("outlineLvl"), {w_tag("val"): "9"})
    title_p.append(_text_run(title_text))
    out.append(title_p)

    def _entry_ppr(p: ET.Element, lvl: int) -> None:
        ppr = ET.SubElement(p, w_tag("pPr"))
        sid = toc_sids.get(lvl) or toc_sids.get(1)
        if sid:
            ET.SubElement(ppr, w_tag("pStyle"), {w_tag("val"): sid})
        tabs = ET.SubElement(ppr, w_tag("tabs"))
        ET.SubElement(
            tabs, w_tag("tab"), {w_tag("val"): "right", w_tag("leader"): "dot", w_tag("pos"): str(text_width)}
        )

    if not entries:
        p = ET.Element(w_tag("p"))
        _entry_ppr(p, 1)
        p.extend([_fld_run("begin"), _instr_run(_TOC_INSTR), _fld_run("separate")])
        p.append(_text_run("（未找到 1–3 级标题，请在 Word 中右键此处选择“更新域”）"))
        p.append(_fld_run("end"))
        out.append(p)
        return out

    for i, (lvl, num_text, text, bm_name) in enumerate(entries):
        p = ET.Element(w_tag("p"))
        _entry_ppr(p, lvl)
        if i == 0:
            p.extend([_fld_run("begin"), _instr_run(_TOC_INSTR), _fld_run("separate")])
        link = ET.SubElement(p, w_tag("hyperlink"), {w_tag("anchor"): bm_name, w_tag("history"): "1"})
        link.append(_text_run(f"{num_text} {text}" if num_text else text))
        tab_r = ET.SubElement(link, w_tag("r"))
        ET.SubElement(tab_r, w_tag("tab"))
        link.extend(
            [
                _fld_run("begin"),
                _instr_run(f" PAGEREF {bm_name} \\h "),
                _fld_run("separate"),
                _fld_run("end"),
            ]
        )
        if i == len(entries) - 1:
            p.append(_fld_run("end"))
        out.append(p)
    return out


def _page_break_paragraph() -> ET.Element:
    p = ET.Element(w_tag("p"))
    r = ET.SubElement(p, w_tag("r"))
    ET.SubElement(r, w_tag("br"), {w_tag("type"): "page"})
    return p


def rebuild_document(plan: MappingPlan, output_path: str) -> FormatResult:
    """Execute template-first OOXML reconstruction according to `plan`."""
    profile = plan.template_profile
    options = plan.options
    tpl_path = Path(profile.source_path)
    tgt_path = Path(plan.target_path)
    out_path = Path(output_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    stats: Dict[str, int] = {
        "headings_formatted": 0,
        "unnumbered_headings_formatted": 0,
        "double_numbers_stripped": 0,
        "body_formatted": 0,
        "lists_formatted": 0,
        "tables_formatted": 0,
        "figures_formatted": 0,
        "captions_formatted": 0,
        "bibliography_formatted": 0,
        "empty_removed": 0,
        "sections_preserved": 1,
        "media_copied": 0,
        "hyperlinks_remapped": 0,
        "colors_cleaned": 0,
    }
    color_counter: List[int] = [0]
    fixes: List[str] = []

    with zipfile.ZipFile(tpl_path, "r") as z_tpl, zipfile.ZipFile(tgt_path, "r") as z_tgt:
        tpl_doc_bytes = z_tpl.read("word/document.xml")
        tgt_doc_bytes = z_tgt.read("word/document.xml")

        # Register all inner + root namespaces so no ns0/ns8 prefix ever leaks
        all_ns = extract_all_ns_decls(tgt_doc_bytes)
        all_ns.update(extract_all_ns_decls(tpl_doc_bytes))
        register_ooxml_namespaces(all_ns)

        # Merge root namespace declarations so mc:Ignorable stays 100% valid
        merged_ns = extract_ns_decls(tgt_doc_bytes)
        merged_ns.update(extract_ns_decls(tpl_doc_bytes))

        tpl_doc_root = ET.fromstring(tpl_doc_bytes)
        tgt_doc_root = ET.fromstring(tgt_doc_bytes)
        tpl_body = tpl_doc_root.find(w_tag("body"))
        tgt_body = tgt_doc_root.find(w_tag("body"))
        if tpl_body is None or tgt_body is None:
            raise ValueError("Missing w:body in template or target docx")

        tpl_rels_root, tpl_rels_map, next_rid = _parse_rels(z_tpl.read("word/_rels/document.xml.rels"))
        _, tgt_rels_map, _ = _parse_rels(z_tgt.read("word/_rels/document.xml.rels"))
        ct_root = ET.fromstring(z_tpl.read("[Content_Types].xml"))

        numbering_root: Optional[ET.Element] = None
        numbering_ns: Dict[str, str] = {}
        if "word/numbering.xml" in z_tpl.namelist():
            num_bytes = z_tpl.read("word/numbering.xml")
            numbering_ns = extract_ns_decls(num_bytes)
            numbering_root = ET.fromstring(num_bytes)

        # Extract template's default portrait sectPr
        tpl_sect_pr = tpl_body.find(w_tag("sectPr"))
        if tpl_sect_pr is None:
            raise ValueError("Template missing trailing w:sectPr")
        template_sect_pr_copy = clone_el(tpl_sect_pr)

        # Optional: copy target header if header_policy == 'target'
        extra_zip_files: Dict[str, bytes] = {}
        target_header_rid: Optional[str] = None
        if options.header_policy == "target":
            for _, rel_el in tgt_rels_map.items():
                if rel_el.get("Type") == _HEADER_REL_TYPE:
                    hdr_target = rel_el.get("Target") or ""
                    hdr_zip_path = f"word/{hdr_target}" if not hdr_target.startswith("word/") else hdr_target
                    if hdr_zip_path in z_tgt.namelist():
                        new_hdr_name = "header_target1.xml"
                        extra_zip_files[f"word/{new_hdr_name}"] = z_tgt.read(hdr_zip_path)
                        _ensure_content_type_override(ct_root, f"/word/{new_hdr_name}", _HEADER_CONTENT_TYPE)
                        target_header_rid = f"rId{next_rid}"
                        next_rid += 1
                        ET.SubElement(
                            tpl_rels_root,
                            qn(RELS_NS, "Relationship"),
                            {
                                "Id": target_header_rid,
                                "Type": _HEADER_REL_TYPE,
                                "Target": new_hdr_name,
                            },
                        )
                        fixes.append("保留了原文档页眉（header_policy=target）")
                        break
        else:
            if not profile.page_setup.get("has_header"):
                fixes.append("已按模板规范移除非模板页眉")

        # Prepare template cover elements to retain
        tpl_children = list(tpl_body)
        kept_cover_nodes: List[ET.Element] = []
        if profile.has_cover and options.use_template_cover and profile.cover_end_body_index >= 0:
            for i in range(profile.cover_end_body_index + 1):
                if i < len(tpl_children) and local_name(tpl_children[i].tag) != "sectPr":
                    kept_cover_nodes.append(clone_el(tpl_children[i]))
            if profile.cover_type == "table" and kept_cover_nodes and local_name(kept_cover_nodes[0].tag) == "tbl":
                _inject_cover_table(kept_cover_nodes[0], plan.cover_slots, options, fixes)
            # Ensure exactly one page break paragraph follows the cover table
            has_trailing_pb = (
                len(kept_cover_nodes) >= 2
                and local_name(kept_cover_nodes[-1].tag) == "p"
                and has_page_break(kept_cover_nodes[-1])
            )
            if not has_trailing_pb:
                pb_p = ET.Element(w_tag("p"))
                pb_r = ET.SubElement(pb_p, w_tag("r"))
                ET.SubElement(pb_r, w_tag("br"), {w_tag("type"): "page"})
                kept_cover_nodes.append(pb_p)

        # Clear template body completely and re-insert cover nodes
        for child in list(tpl_body):
            tpl_body.remove(child)
        for cn in kept_cover_nodes:
            tpl_body.append(cn)

        # Gather raw target top-level elements (matching ElementInfo.body_index)
        tgt_elements = [c for c in list(tgt_body) if local_name(c.tag) in ("p", "tbl")]
        tgt_final_sect_pr = tgt_body.find(w_tag("sectPr"))
        tgt_final_orient = "portrait"
        if tgt_final_sect_pr is not None:
            f_pgsz = tgt_final_sect_pr.find(w_tag("pgSz"))
            if f_pgsz is not None and f_pgsz.get(w_tag("orient")) == "landscape":
                tgt_final_orient = "landscape"

        # Determine which target elements will be copied so we only transfer needed media/rels
        selected_pairs: List[Tuple[ElementInfo, Role, ET.Element]] = []
        for el_info in plan.elements:
            if el_info.body_index >= len(tgt_elements):
                continue
            role = plan.resolve_role(el_info.body_index)
            if role == Role.COVER and profile.has_cover and options.use_template_cover:
                continue
            if role == Role.EMPTY_REMOVE and not el_info.features.get("has_sectPr"):
                stats["empty_removed"] += 1
                continue
            if role == Role.SECTION_BREAK and not options.keep_landscape_sections:
                continue
            selected_pairs.append((el_info, role, clone_el(tgt_elements[el_info.body_index])))

        # Remap relationships (images & external hyperlinks) from target to output package
        referenced_rids = _collect_referenced_rids([el for _, _, el in selected_pairs])
        rid_remap: Dict[str, str] = {}
        media_counter = 1
        for old_rid in sorted(referenced_rids):
            rel_el = tgt_rels_map.get(old_rid)
            if rel_el is None:
                continue
            rel_type = rel_el.get("Type") or ""
            target_mode = rel_el.get("TargetMode")
            rel_target = rel_el.get("Target") or ""

            new_rid = f"rId{next_rid}"
            next_rid += 1
            rid_remap[old_rid] = new_rid

            if target_mode == "External":
                ET.SubElement(
                    tpl_rels_root,
                    qn(RELS_NS, "Relationship"),
                    {
                        "Id": new_rid,
                        "Type": rel_type,
                        "Target": rel_target,
                        "TargetMode": "External",
                    },
                )
                stats["hyperlinks_remapped"] += 1
            elif "image" in rel_type.lower() or rel_target.startswith("media/"):
                src_zip_path = f"word/{rel_target}" if not rel_target.startswith("word/") else rel_target
                if src_zip_path in z_tgt.namelist():
                    ext = Path(rel_target).suffix.lower() or ".png"
                    new_media_rel = f"media/imported_{media_counter}{ext}"
                    media_counter += 1
                    extra_zip_files[f"word/{new_media_rel}"] = z_tgt.read(src_zip_path)
                    ct = _MEDIA_CONTENT_TYPES.get(ext.lstrip("."), "application/octet-stream")
                    _ensure_content_type_default(ct_root, ext.lstrip("."), ct)
                    ET.SubElement(
                        tpl_rels_root,
                        qn(RELS_NS, "Relationship"),
                        {
                            "Id": new_rid,
                            "Type": rel_type,
                            "Target": new_media_rel,
                        },
                    )
                    stats["media_copied"] += 1

        bm_remap: Dict[str, str] = {}
        next_bm_id = [1000]
        next_docpr_id = [100]

        # --- Table of contents planning ---
        # A TOC inside a top-level content control (<w:sdt>) is not part of tgt_elements;
        # remember the index of the next p/tbl so we can place the TOC at the same spot.
        sdt_toc_node: Optional[ET.Element] = None
        sdt_toc_anchor: Optional[int] = None
        _pt_seen = 0
        for c in list(tgt_body):
            ln = local_name(c.tag)
            if ln in ("p", "tbl"):
                _pt_seen += 1
            elif sdt_toc_node is None and is_toc_content_control(c):
                sdt_toc_node = clone_el(c)
                sdt_toc_anchor = _pt_seen

        toc_mode = options.toc_mode
        has_toc_roles = any(r in _TOC_ROLES for _, r, _ in selected_pairs)
        has_source_toc = has_toc_roles or sdt_toc_node is not None
        generate_toc = (toc_mode == "rebuild" and has_source_toc) or toc_mode == "auto_insert"
        toc_title_text = next((ei.text.strip() for ei, r, _ in selected_pairs if r == Role.TOC_TITLE), "")
        if not toc_title_text and sdt_toc_node is not None:
            toc_title_text = next(
                (text for p in sdt_toc_node.iter(w_tag("p")) if is_toc_title_text(text := get_text(p).strip())),
                "",
            )
        toc_title_text = toc_title_text or _DEFAULT_TOC_TITLE
        toc_emitted = False
        toc_insert_index = -1
        toc_split_sections = False
        sdt_kept = False
        toc_entries: List[Tuple[int, str, str, str]] = []
        heading_counters = [0, 0, 0, 0, 0, 0]
        restart_body_numbering = [False]

        def _finish_sect_pr(sp: ET.Element) -> ET.Element:
            # First body section after a separately numbered TOC section restarts at page 1
            if restart_body_numbering[0]:
                set_child_ordered(
                    sp, w_tag("pgNumType"), SECTPR_ORDER, {w_tag("fmt"): "decimal", w_tag("start"): "1"}
                )
                restart_body_numbering[0] = False
            return sp

        def _register_toc_heading(p: ET.Element, level: int, number_text: str) -> None:
            if not generate_toc or level > 3:
                return
            text = re.sub(r"\s+", " ", get_text(p).replace("\t", " ")).strip()
            if not text:
                return
            bm_name = f"_Toc9{len(toc_entries) + 1:08d}"
            _add_bookmark(p, bm_name, str(next_bm_id[0]))
            next_bm_id[0] += 1
            toc_entries.append((level, number_text, text, bm_name))

        # Rebuild each selected element into tpl_body
        after_heading = False
        active_ordered_num_id: Optional[str] = None
        section_index = 0

        for pos, (el_info, role, node) in enumerate(selected_pairs):
            _remap_element_ids(node, rid_remap, bm_remap, next_bm_id, next_docpr_id)

            # Keep mode: re-insert a content-control TOC at its original position
            if (
                toc_mode == "keep"
                and sdt_toc_node is not None
                and not sdt_kept
                and sdt_toc_anchor is not None
                and el_info.body_index >= sdt_toc_anchor
            ):
                _remap_element_ids(sdt_toc_node, rid_remap, bm_remap, next_bm_id, next_docpr_id)
                tpl_body.append(sdt_toc_node)
                sdt_kept = True

            # Generate mode: reserve the TOC position (filled after all headings are known)
            if generate_toc and not toc_emitted:
                at_source_toc = role in _TOC_ROLES or (
                    sdt_toc_anchor is not None and el_info.body_index >= sdt_toc_anchor
                )
                at_auto_spot = not has_source_toc and role != Role.COVER
                if at_source_toc or at_auto_spot:
                    toc_emitted = True
                    toc_insert_index = len(tpl_body)
                    # Directly after the template cover: cover / TOC (Ⅰ, Ⅱ…) / body (1, 2…) sections
                    toc_split_sections = bool(kept_cover_nodes) and toc_insert_index == len(kept_cover_nodes)
                    if toc_split_sections:
                        section_index += 2
                        restart_body_numbering[0] = True

            if role in _TOC_ROLES and toc_mode != "keep":
                # Old TOC title / entries / field boundaries are replaced by the rebuilt TOC
                continue

            if role not in _ORDERED_LIST_LEVEL:
                active_ordered_num_id = None

            # Section-break-only paragraph
            if role == Role.SECTION_BREAK or (role == Role.EMPTY_REMOVE and el_info.features.get("has_sectPr")):
                orient = el_info.features.get("sect_orient", "portrait")
                sect_p = ET.Element(w_tag("p"))
                sect_pPr = ET.SubElement(sect_p, w_tag("pPr"))
                built_sp = _build_sect_pr(
                    template_sect_pr_copy,
                    is_first_section=(section_index == 0),
                    orient=orient,
                    header_rid=target_header_rid,
                )
                sect_pPr.append(_finish_sect_pr(built_sp))
                tpl_body.append(sect_p)
                section_index += 1
                stats["sections_preserved"] += 1
                continue

            # Table
            if role == Role.TABLE and local_name(node.tag) == "tbl":
                _format_table(node, profile, options, color_counter=color_counter)
                tpl_body.append(node)
                stats["tables_formatted"] += 1
                after_heading = False
                continue

            # Paragraphs
            if local_name(node.tag) != "p":
                tpl_body.append(node)
                continue

            # Preserve attached sectPr on non-empty paragraph if present
            attached_sect_orient: Optional[str] = None
            orig_pPr = node.find(w_tag("pPr"))
            if orig_pPr is not None and orig_pPr.find(w_tag("sectPr")) is not None:
                if options.keep_landscape_sections:
                    attached_sect_orient = el_info.features.get("sect_orient", "portrait")
                remove_children(orig_pPr, ["sectPr"])

            if role == Role.KEEP_ORIGINAL:
                pass

            elif role in _HEADING_ROLE_LEVEL:
                lvl = _HEADING_ROLE_LEVEL[role]
                h_sid = profile.heading_styles.get(lvl) or profile.heading_styles.get(1) or profile.normal_style_id
                pPr = get_or_create_pPr(node)
                keep_pb = pPr.find(w_tag("pageBreakBefore")) is not None
                remove_children(pPr, ["pStyle", "ind", "spacing", "jc", "numPr", "pBdr", "shd", "tabs", "keepNext", "keepLines", "outlineLvl"])
                set_child_ordered(pPr, w_tag("pStyle"), PPR_ORDER, {w_tag("val"): h_sid})
                if keep_pb:
                    set_child_ordered(pPr, w_tag("pageBreakBefore"), PPR_ORDER)
                if options.strip_duplicate_numbering and profile.heading_numbering.get("enabled"):
                    stripped = strip_leading_prefix(node, HEADING_PREFIX_RE)
                    if stripped:
                        stats["double_numbers_stripped"] += 1
                        fixes.append(f"剥离重复手写标题编号「{stripped}」（{get_text(node).strip()[:30]}）")
                clean_paragraph_runs(
                    node,
                    strip_bold_always=True,
                    strip_fonts=True,
                    strip_size=True,
                    hyperlink_style_id=profile.hyperlink_style_id,
                    hyperlink_style_mode=options.hyperlink_style_mode,
                    color_counter=color_counter,
                    **_color_clean_kwargs(options, structural=True),
                )
                heading_counters[lvl - 1] += 1
                for deeper in range(lvl, len(heading_counters)):
                    heading_counters[deeper] = 0
                _register_toc_heading(node, lvl, _heading_number_text(profile, lvl, heading_counters))
                stats["headings_formatted"] += 1
                after_heading = True

            elif role in (Role.UNNUMBERED_HEADING_1, Role.UNNUMBERED_HEADING_2):
                lvl = 1 if role == Role.UNNUMBERED_HEADING_1 else 2
                h_sid = profile.heading_styles.get(lvl) or profile.normal_style_id
                pPr = get_or_create_pPr(node)
                keep_pb = pPr.find(w_tag("pageBreakBefore")) is not None
                remove_children(pPr, ["pStyle", "ind", "spacing", "jc", "numPr", "pBdr", "shd", "tabs"])
                set_child_ordered(pPr, w_tag("pStyle"), PPR_ORDER, {w_tag("val"): h_sid})
                if keep_pb:
                    set_child_ordered(pPr, w_tag("pageBreakBefore"), PPR_ORDER)
                # Explicitly suppress numbering on unnumbered headings (e.g. 附录 / 附录 A)
                num_pr = ET.Element(w_tag("numPr"))
                ET.SubElement(num_pr, w_tag("numId"), {w_tag("val"): "0"})
                insert_ordered(pPr, num_pr, PPR_ORDER)
                clean_paragraph_runs(
                    node,
                    strip_bold_always=True,
                    strip_fonts=True,
                    strip_size=True,
                    color_counter=color_counter,
                    **_color_clean_kwargs(options, structural=True),
                )
                _register_toc_heading(node, lvl, "")
                stats["unnumbered_headings_formatted"] += 1
                after_heading = True

            elif role == Role.BODY:
                b_sid = (
                    profile.first_paragraph_style_id
                    if (after_heading and profile.first_paragraph_style_id)
                    else (profile.body_style_id or profile.normal_style_id)
                )
                pPr = get_or_create_pPr(node)
                remove_children(pPr, ["pStyle", "ind", "spacing", "jc", "numPr", "pBdr", "shd", "tabs"])
                set_child_ordered(pPr, w_tag("pStyle"), PPR_ORDER, {w_tag("val"): b_sid})
                clean_paragraph_runs(
                    node,
                    strip_bold_always=False,
                    strip_all_uniform_bold=True,
                    strip_fonts=True,
                    strip_size=True,
                    hyperlink_style_id=profile.hyperlink_style_id,
                    hyperlink_style_mode=options.hyperlink_style_mode,
                    color_counter=color_counter,
                    **_color_clean_kwargs(options, structural=False),
                )
                stats["body_formatted"] += 1
                after_heading = False

            elif role in _ORDERED_LIST_LEVEL:
                ilvl = _ORDERED_LIST_LEVEL[role]
                if active_ordered_num_id is None:
                    active_ordered_num_id = (
                        _allocate_restarted_num_id(numbering_root, profile.ordered_list_abstract_id)
                        or profile.ordered_list_num_id
                    )
                if options.strip_duplicate_numbering:
                    strip_leading_prefix(node, ORDERED_LIST_PREFIX_RE)
                pPr = get_or_create_pPr(node)
                remove_children(pPr, ["pStyle", "ind", "spacing", "jc", "numPr", "pBdr", "shd", "tabs"])
                # Use Normal style so numbering.xml's left=0 / firstLine indentation governs second-line flush
                if profile.normal_style_id:
                    set_child_ordered(pPr, w_tag("pStyle"), PPR_ORDER, {w_tag("val"): profile.normal_style_id})
                if active_ordered_num_id:
                    np_el = ET.Element(w_tag("numPr"))
                    ET.SubElement(np_el, w_tag("ilvl"), {w_tag("val"): str(ilvl)})
                    ET.SubElement(np_el, w_tag("numId"), {w_tag("val"): active_ordered_num_id})
                    insert_ordered(pPr, np_el, PPR_ORDER)
                clean_paragraph_runs(
                    node,
                    strip_bold_always=False,
                    strip_all_uniform_bold=True,
                    strip_fonts=True,
                    strip_size=True,
                    hyperlink_style_id=profile.hyperlink_style_id,
                    hyperlink_style_mode=options.hyperlink_style_mode,
                    color_counter=color_counter,
                    **_color_clean_kwargs(options, structural=False),
                )
                stats["lists_formatted"] += 1
                after_heading = False

            elif role in _UNORDERED_LIST_LEVEL:
                ilvl = _UNORDERED_LIST_LEVEL[role]
                if options.strip_duplicate_numbering:
                    strip_leading_prefix(node, UNORDERED_LIST_PREFIX_RE)
                pPr = get_or_create_pPr(node)
                remove_children(pPr, ["pStyle", "ind", "spacing", "jc", "numPr", "pBdr", "shd", "tabs"])
                if profile.normal_style_id:
                    set_child_ordered(pPr, w_tag("pStyle"), PPR_ORDER, {w_tag("val"): profile.normal_style_id})
                if profile.unordered_list_num_id:
                    np_el = ET.Element(w_tag("numPr"))
                    ET.SubElement(np_el, w_tag("ilvl"), {w_tag("val"): str(ilvl)})
                    ET.SubElement(np_el, w_tag("numId"), {w_tag("val"): profile.unordered_list_num_id})
                    insert_ordered(pPr, np_el, PPR_ORDER)
                clean_paragraph_runs(
                    node,
                    strip_bold_always=False,
                    strip_all_uniform_bold=True,
                    strip_fonts=True,
                    strip_size=True,
                    hyperlink_style_id=profile.hyperlink_style_id,
                    hyperlink_style_mode=options.hyperlink_style_mode,
                    color_counter=color_counter,
                    **_color_clean_kwargs(options, structural=False),
                )
                stats["lists_formatted"] += 1
                after_heading = False

            elif role == Role.FIGURE:
                next_is_cap = (
                    pos + 1 < len(selected_pairs)
                    and selected_pairs[pos + 1][1] == Role.IMAGE_CAPTION
                )
                f_sid = (
                    profile.captioned_figure_style_id
                    if (next_is_cap and profile.captioned_figure_style_id)
                    else (profile.figure_style_id or profile.normal_style_id)
                )
                pPr = get_or_create_pPr(node)
                # Strip broken negative/hanging indents (fixes Fig 1-1 offset)
                remove_children(pPr, ["pStyle", "ind", "spacing", "jc", "numPr"])
                set_child_ordered(pPr, w_tag("pStyle"), PPR_ORDER, {w_tag("val"): f_sid})
                stats["figures_formatted"] += 1
                after_heading = False

            elif role == Role.IMAGE_CAPTION:
                c_sid = profile.image_caption_style_id or profile.normal_style_id
                pPr = get_or_create_pPr(node)
                remove_children(pPr, ["pStyle", "ind", "spacing", "jc", "keepNext", "numPr"])
                set_child_ordered(pPr, w_tag("pStyle"), PPR_ORDER, {w_tag("val"): c_sid})
                clean_paragraph_runs(
                    node,
                    strip_bold_always=(options.caption_style_mode == "template"),
                    strip_all_uniform_bold=(options.caption_style_mode == "template"),
                    strip_fonts=True,
                    strip_size=(options.caption_style_mode == "template"),
                    preserve_sz_value=None if options.caption_style_mode == "template" else 21,
                    hyperlink_style_id=profile.hyperlink_style_id,
                    hyperlink_style_mode=options.hyperlink_style_mode,
                    color_counter=color_counter,
                    **_color_clean_kwargs(options, structural=True),
                )
                stats["captions_formatted"] += 1
                after_heading = False

            elif role == Role.TABLE_CAPTION:
                c_sid = profile.table_caption_style_id or profile.normal_style_id
                pPr = get_or_create_pPr(node)
                remove_children(pPr, ["pStyle", "ind", "spacing", "jc", "keepNext", "numPr"])
                set_child_ordered(pPr, w_tag("pStyle"), PPR_ORDER, {w_tag("val"): c_sid})
                clean_paragraph_runs(
                    node,
                    strip_bold_always=(options.caption_style_mode == "template"),
                    strip_all_uniform_bold=(options.caption_style_mode == "template"),
                    strip_fonts=True,
                    strip_size=(options.caption_style_mode == "template"),
                    preserve_sz_value=None if options.caption_style_mode == "template" else 21,
                    hyperlink_style_id=profile.hyperlink_style_id,
                    hyperlink_style_mode=options.hyperlink_style_mode,
                    color_counter=color_counter,
                    **_color_clean_kwargs(options, structural=True),
                )
                stats["captions_formatted"] += 1
                after_heading = False

            elif role == Role.TABLE_NOTE:
                pPr = get_or_create_pPr(node)
                remove_children(pPr, ["pStyle", "ind", "spacing", "jc", "numPr"])
                set_child_ordered(pPr, w_tag("pStyle"), PPR_ORDER, {w_tag("val"): profile.normal_style_id})
                set_child_ordered(
                    pPr,
                    w_tag("spacing"),
                    PPR_ORDER,
                    {w_tag("before"): "40", w_tag("after"): "160", w_tag("line"): "240", w_tag("lineRule"): "auto"},
                )
                clean_paragraph_runs(
                    node,
                    strip_bold_always=False,
                    strip_all_uniform_bold=False,
                    strip_fonts=True,
                    strip_size=True,
                    preserve_sz_value=18,
                    hyperlink_style_id=profile.hyperlink_style_id,
                    hyperlink_style_mode=options.hyperlink_style_mode,
                    color_counter=color_counter,
                    **_color_clean_kwargs(options, structural=False),
                )
                after_heading = False

            elif role == Role.BIBLIOGRAPHY:
                bib_sid = profile.bibliography_style_id or profile.normal_style_id
                pPr = get_or_create_pPr(node)
                remove_children(pPr, ["pStyle", "ind", "spacing", "jc", "numPr"])
                set_child_ordered(pPr, w_tag("pStyle"), PPR_ORDER, {w_tag("val"): bib_sid})
                # Match template's own P[015] hanging indent so 3-digit [239] aligns cleanly
                set_child_ordered(pPr, w_tag("ind"), PPR_ORDER, {w_tag("left"): "420", w_tag("hanging"): "420"})
                set_child_ordered(pPr, w_tag("spacing"), PPR_ORDER, {w_tag("after"): "40"})
                bib_sz = 18 if options.bibliography_font_mode == "compact_9pt" else None
                clean_paragraph_runs(
                    node,
                    strip_bold_always=False,
                    strip_all_uniform_bold=True,
                    strip_fonts=True,
                    strip_size=True,
                    preserve_sz_value=bib_sz,
                    hyperlink_style_id=profile.hyperlink_style_id,
                    hyperlink_style_mode=options.hyperlink_style_mode,
                    color_counter=color_counter,
                    **_color_clean_kwargs(options, structural=False),
                )
                stats["bibliography_formatted"] += 1
                after_heading = False

            elif role == Role.BLOCK_QUOTE:
                q_sid = profile.blockquote_style_id or profile.body_style_id or profile.normal_style_id
                pPr = get_or_create_pPr(node)
                remove_children(pPr, ["pStyle", "ind", "spacing", "jc", "numPr", "pBdr", "shd"])
                set_child_ordered(pPr, w_tag("pStyle"), PPR_ORDER, {w_tag("val"): q_sid})
                clean_paragraph_runs(
                    node,
                    strip_fonts=True,
                    strip_size=True,
                    hyperlink_style_id=profile.hyperlink_style_id,
                    hyperlink_style_mode=options.hyperlink_style_mode,
                    color_counter=color_counter,
                    **_color_clean_kwargs(options, structural=False),
                )
                after_heading = False

            elif role == Role.CODE_BLOCK:
                c_sid = profile.code_block_style_id or profile.normal_style_id
                pPr = get_or_create_pPr(node)
                remove_children(pPr, ["pStyle", "ind", "spacing", "jc", "numPr", "pBdr", "shd"])
                set_child_ordered(pPr, w_tag("pStyle"), PPR_ORDER, {w_tag("val"): c_sid})
                after_heading = False

            # Re-attach normalized sectPr if this non-empty paragraph ended a section
            if attached_sect_orient is not None:
                pPr = get_or_create_pPr(node)
                built_sp = _build_sect_pr(
                    template_sect_pr_copy,
                    is_first_section=(section_index == 0),
                    orient=attached_sect_orient,
                    header_rid=target_header_rid,
                )
                insert_ordered(pPr, _finish_sect_pr(built_sp), PPR_ORDER)
                section_index += 1
                stats["sections_preserved"] += 1

            tpl_body.append(node)

        # Append final document <w:sectPr>
        final_sp = _build_sect_pr(
            template_sect_pr_copy,
            is_first_section=(section_index == 0),
            orient=tgt_final_orient if options.keep_landscape_sections else "portrait",
            header_rid=target_header_rid,
        )
        tpl_body.append(_finish_sect_pr(final_sp))

        # Content-control TOC located after the last paragraph (keep mode)
        if toc_mode == "keep" and sdt_toc_node is not None and not sdt_kept:
            _remap_element_ids(sdt_toc_node, rid_remap, bm_remap, next_bm_id, next_docpr_id)
            tpl_body.insert(len(tpl_body) - 1, sdt_toc_node)

        # Build and insert the rebuilt TOC now that every heading has a bookmark
        out_styles_bytes: Optional[bytes] = None
        if generate_toc:
            if not toc_emitted:
                toc_insert_index = len(tpl_body) - 1  # before the final sectPr
            styles_bytes = z_tpl.read("word/styles.xml")
            styles_ns = extract_ns_decls(styles_bytes)
            register_ooxml_namespaces(extract_all_ns_decls(styles_bytes))
            styles_root = ET.fromstring(styles_bytes)
            text_width = _toc_text_width(template_sect_pr_copy)
            title_sid, toc_sids, tpl_has_toc_styles = _ensure_toc_styles(
                styles_root, profile.normal_style_id, text_width
            )
            out_styles_bytes = serialize_xml(styles_root, preserve_root_ns=styles_ns)

            body_children = list(tpl_body)
            prev_el = body_children[toc_insert_index - 1] if toc_insert_index > 0 else None
            next_el = body_children[toc_insert_index] if toc_insert_index < len(body_children) else None
            toc_block = _build_toc_block(
                toc_title_text,
                title_sid,
                toc_sids,
                toc_entries,
                text_width,
                page_break_before=(
                    not toc_split_sections
                    and prev_el is not None
                    and not (local_name(prev_el.tag) == "p" and has_page_break(prev_el))
                ),
            )

            if toc_split_sections:
                # The cover's trailing page-break paragraph becomes the cover section break
                if (
                    prev_el is not None
                    and local_name(prev_el.tag) == "p"
                    and has_page_break(prev_el)
                    and not get_text(prev_el).strip()
                    and prev_el.find(f".//{w_tag('drawing')}") is None
                ):
                    tpl_body.remove(prev_el)
                    toc_insert_index -= 1
                cover_sect_p = ET.Element(w_tag("p"))
                ET.SubElement(cover_sect_p, w_tag("pPr")).append(
                    _build_sect_pr(
                        template_sect_pr_copy, is_first_section=True, orient="portrait", header_rid=target_header_rid
                    )
                )
                toc_sp = _build_sect_pr(
                    template_sect_pr_copy, is_first_section=False, orient="portrait", header_rid=target_header_rid
                )
                remove_children(toc_sp, ["type"])
                set_child_ordered(
                    toc_sp, w_tag("pgNumType"), SECTPR_ORDER, {w_tag("fmt"): "upperRoman", w_tag("start"): "1"}
                )
                toc_sect_p = ET.Element(w_tag("p"))
                ET.SubElement(toc_sect_p, w_tag("pPr")).append(toc_sp)
                toc_block = [cover_sect_p] + toc_block + [toc_sect_p]
                stats["sections_preserved"] += 2
            elif next_el is not None and local_name(next_el.tag) == "p":
                # Body continues on a new page (pageBreakBefore avoids an extra blank page
                # when the next heading style already breaks the page)
                n_ppr = get_or_create_pPr(next_el)
                if n_ppr.find(w_tag("pageBreakBefore")) is None:
                    insert_ordered(n_ppr, ET.Element(w_tag("pageBreakBefore")), PPR_ORDER)
            elif next_el is not None and local_name(next_el.tag) == "tbl":
                toc_block.append(_page_break_paragraph())

            for offset, el in enumerate(toc_block):
                tpl_body.insert(toc_insert_index + offset, el)

            stats["toc_entries"] = len(toc_entries)
            src_desc = "重建原文目录" if has_source_toc else "自动插入目录"
            style_desc = "沿用模板目录样式" if tpl_has_toc_styles else "按默认规范补齐目录 1–3 级与目录标题样式"
            fixes.append(f"已{src_desc}：{len(toc_entries)} 条 1–3 级标题，{style_desc}")
            if toc_split_sections:
                fixes.append("目录单独成节：目录页码为 Ⅰ、Ⅱ…，正文从第 1 页开始")

        stats["colors_cleaned"] = color_counter[0]

        # Summary fixes
        if profile.heading_numbering.get("all_flush_left"):
            fixes.append("已继承模板 numbering.xml，1–6 级标题编号全部顶格对齐")
        if stats["lists_formatted"] > 0 and profile.list_second_line_flush.get("ordered", {}).get("second_line_flush"):
            fixes.append(f"已将 {stats['lists_formatted']} 条列表转为模板第二行顶格自动列表")
        if stats["tables_formatted"] > 0:
            fixes.append(f"已统一 {stats['tables_formatted']} 个表格为模板样式（mode={options.table_mode}）")
        if stats["colors_cleaned"] > 0:
            fixes.append(f"已统一清理 {stats['colors_cleaned']} 处非模板文字颜色（mode={options.font_color_mode}）")
        if stats["empty_removed"] > 0:
            fixes.append(f"已清理 {stats['empty_removed']} 个多余空段")

        # Serialize modified XML parts
        out_doc_bytes = serialize_xml(tpl_doc_root, preserve_root_ns=merged_ns)
        out_rels_bytes = serialize_xml(tpl_rels_root, default_ns=RELS_NS)
        out_ct_bytes = serialize_xml(ct_root, default_ns=CT_NS)
        out_num_bytes = (
            serialize_xml(numbering_root, preserve_root_ns=numbering_ns)
            if numbering_root is not None
            else None
        )

        # Write output .docx package based on template ZIP
        with zipfile.ZipFile(out_path, "w", compression=zipfile.ZIP_DEFLATED) as z_out:
            for item in z_tpl.infolist():
                fname = item.filename
                if fname == "word/document.xml":
                    z_out.writestr(fname, out_doc_bytes)
                elif fname == "word/_rels/document.xml.rels":
                    z_out.writestr(fname, out_rels_bytes)
                elif fname == "[Content_Types].xml":
                    z_out.writestr(fname, out_ct_bytes)
                elif fname == "word/numbering.xml" and out_num_bytes is not None:
                    z_out.writestr(fname, out_num_bytes)
                elif fname == "word/styles.xml" and out_styles_bytes is not None:
                    z_out.writestr(fname, out_styles_bytes)
                else:
                    z_out.writestr(fname, z_tpl.read(fname))
            for extra_name, extra_data in extra_zip_files.items():
                z_out.writestr(extra_name, extra_data)

    # Fill TOC page numbers without the "update fields?" prompt (needs local Word/WPS)
    toc_warning = None
    if generate_toc:
        if options.refresh_toc_with_word:
            from .toc_refresh import refresh_toc_page_numbers

            refreshed, refresh_msg = refresh_toc_page_numbers(out_path)
            if refreshed:
                fixes.append(refresh_msg)
            else:
                toc_warning = LintIssue(
                    "warning", "TOC_UPDATE_REQUIRED",
                    f"目录页码未自动填充（{refresh_msg}）：请在 Word 中右键目录 →「更新域」→「更新整个目录」",
                )
        else:
            fixes.append("目录页码未自动填充（已关闭后台刷新）：请在 Word 中右键目录 →「更新域」→「只更新页码」")

    lint_issues = lint_document(str(out_path), profile)
    if toc_warning is not None:
        lint_issues.append(toc_warning)
    return FormatResult(
        output_path=str(out_path),
        stats=stats,
        fixes_applied=fixes,
        lint_issues=lint_issues,
    )
