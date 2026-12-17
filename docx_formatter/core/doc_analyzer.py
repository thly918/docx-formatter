"""Analyze a target .docx into canonical semantic roles and cover slots.

Implements Tier 1 (strong OOXML structure) + Tier 2 (heuristic feature & context)
classification so even poorly styled or hand-formatted Word files are recognized accurately.
"""

from __future__ import annotations

import re
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from .schema import CoverSlots, ElementInfo, FormatOptions, Role
from .template_profiler import _parse_numbering, _parse_styles
from .xml_utils import (
    get_p_ind,
    get_p_jc,
    get_p_num_pr,
    get_p_style,
    get_text,
    has_drawing,
    has_page_break,
    is_bool_on,
    local_name,
    w_tag,
)

_CAPTION_FIG_RE = re.compile(r"^图\s*[\dA-Za-z]+(?:[-–—.]\d+)?(?:[\s\u3000:：]|$)")
_CAPTION_TBL_RE = re.compile(r"^表\s*[\dA-Za-z]+(?:[-–—.]\d+)?(?:[\s\u3000:：]|$)")
_NOTE_RE = re.compile(r"^(?:注|说明|备注|资料来源|数据来源)[：:]")
_BIB_ITEM_RE = re.compile(r"^\[\d+\]")
_APPENDIX_H1_RE = re.compile(r"^(?:附录|附\s*录|致谢|参考文献)$")
_APPENDIX_H2_RE = re.compile(r"^附录\s*[A-Za-z\d一二三四五六七八九十]+(?:[\s\u3000:：]|$)")
_CHAPTER_H1_RE = re.compile(r"^第[一二三四五六七八九十百\d]+章(?:[\s\u3000]|$)")
_NUM_HEADING_RE = re.compile(r"^(\d+(?:\.\d+){0,4})[\s\u3000]+")

# Manual list patterns
_LIST_CN_PAREN_RE = re.compile(r"^[（(][一二三四五六七八九十]+[）)]")
_LIST_ARABIC_PAREN_RE = re.compile(r"^[（(]\d+[）)]")
# "1." / "1)" / "1、" — but not multi-level numbers such as "1.1" / "2.1.3" (headings / TOC entries)
_LIST_ARABIC_DOT_RE = re.compile(r"^\d+(?:[)、]|\.(?!\d))\s*")
_LIST_BULLET_RE = re.compile(r"^[•·▪●■◆○◇▶▷►\-–—*]\s+")

_CLASSIFICATION_RE = re.compile(r"^密\s*级[：:]\s*(.*)$")
_DATE_RE = re.compile(r"^(?:20\d{2}|19\d{2})\s*年\s*\d{1,2}\s*月(?:\s*\d{1,2}\s*日)?$")
_META_PREFIX_RE = re.compile(r"^(?:项目代号|项目编号|文档编号|版本|版本号|编制|编写|作者|审核|批准)[：:]")
_ORG_HINT_RE = re.compile(r"(?:有限公司|研究院|研究所|集团|学院|大学|中心|公司|部门|项目组)$")

_TOC_TITLE_TEXTS = {"目录", "目次", "contents", "tableofcontents"}
_TOC_STYLE_NAME_RE = re.compile(r"^(?:toc|目录)\s*([1-9])$", re.IGNORECASE)


def is_toc_title_text(text: str) -> bool:
    """True for '目录' / '目 录' / 'Contents' style TOC titles."""
    return re.sub(r"[\s　]+", "", text).lower() in _TOC_TITLE_TEXTS


def _is_toc_instr(instr: str) -> bool:
    parts = instr.strip().split(None, 1)
    return bool(parts) and parts[0].upper() == "TOC"


def find_toc_field_paragraphs(children: List[ET.Element]) -> set[int]:
    """Return the full paragraph range of each complete top-level TOC field."""
    hits: set[int] = set()
    stack: List[Tuple[int, List[str]]] = []
    for idx, ch in enumerate(children):
        if ch.tag != w_tag("p"):
            stack.clear()
            continue
        for node in ch.iter():
            ln = local_name(node.tag)
            if ln == "fldChar":
                ftype = node.get(w_tag("fldCharType"))
                if ftype == "begin":
                    stack.append((idx, []))
                elif ftype == "end" and stack:
                    first, instruction = stack.pop()
                    if not stack and _is_toc_instr("".join(instruction)):
                        hits.update(range(first, idx + 1))
            elif ln == "instrText" and stack:
                stack[-1][1].append(node.text or "")
            elif ln == "fldSimple" and not stack and _is_toc_instr(node.get(w_tag("instr"), "")):
                hits.add(idx)
    return hits


def is_toc_content_control(node: ET.Element) -> bool:
    return node.tag == w_tag("sdt") and bool(find_toc_field_paragraphs(list(node.iter(w_tag("p")))))


def _style_toc_level(style_info: Optional[Dict[str, Any]]) -> Optional[int]:
    if not style_info:
        return None
    m = _TOC_STYLE_NAME_RE.match((style_info.get("name") or "").strip())
    return int(m.group(1)) if m else None


_HEADING_ROLES = {
    1: Role.HEADING_1,
    2: Role.HEADING_2,
    3: Role.HEADING_3,
    4: Role.HEADING_4,
    5: Role.HEADING_5,
    6: Role.HEADING_6,
}


def _inspect_paragraph_runs(p: ET.Element, default_sz: int) -> Dict[str, Any]:
    """Extract dominant font size (weighted by chars, ignoring superscripts), bold, and EastAsia font."""
    runs = [r for r in p.findall(w_tag("r")) if get_text(r).strip()]
    if not runs:
        return {"all_bold": False, "any_bold": False, "sz": default_sz, "ea_font": None}

    bolds: List[bool] = []
    sz_weights: Dict[int, int] = {}
    ea_fonts: List[str] = []
    for r in runs:
        txt = get_text(r).strip()
        rPr = r.find(w_tag("rPr"))
        va = rPr.find(w_tag("vertAlign")) if rPr is not None else None
        if va is not None and (va.get(w_tag("val")) or "").lower() in ("superscript", "subscript"):
            continue
        bolds.append(is_bool_on(rPr.find(w_tag("b"))) if rPr is not None else False)
        run_sz = default_sz
        if rPr is not None:
            sz_el = rPr.find(w_tag("sz"))
            if sz_el is not None and sz_el.get(w_tag("val")):
                try:
                    run_sz = int(sz_el.get(w_tag("val")) or str(default_sz))
                except ValueError:
                    pass
            rf = rPr.find(w_tag("rFonts"))
            if rf is not None and rf.get(w_tag("eastAsia")):
                ea_fonts.append(rf.get(w_tag("eastAsia")) or "")
        sz_weights[run_sz] = sz_weights.get(run_sz, 0) + len(txt)

    dom_sz = max(sz_weights.items(), key=lambda kv: kv[1])[0] if sz_weights else default_sz
    return {
        "all_bold": bool(bolds) and all(bolds),
        "any_bold": any(bolds),
        "sz": dom_sz,
        "ea_font": ea_fonts[0] if ea_fonts else None,
    }


def _style_heading_level(style_info: Optional[Dict[str, Any]]) -> Optional[int]:
    if not style_info:
        return None
    name = (style_info.get("name") or "").lower()
    if "toc" in name:
        return None
    m = re.match(r"^(?:heading|标题)\s*([1-6])$", name)
    if m:
        return int(m.group(1))
    ol = style_info.get("outlineLvl")
    if ol is not None and 0 <= ol <= 5:
        return ol + 1
    return None


def _detect_cover_zone(
    children: List[ET.Element],
    styles: Dict[str, Dict[str, Any]],
    default_sz: int,
    first_toc_index: int,
) -> Tuple[int, CoverSlots]:
    """Identify target document cover zone (if present) and extract structured CoverSlots."""
    slots = CoverSlots()
    if not children:
        return -1, slots

    # Case 1: Leading cover table
    if local_name(children[0].tag) == "tbl":
        rows = children[0].findall(w_tag("tr"))
        if 2 <= len(rows) <= 5 and all(len(r.findall(w_tag("tc"))) <= 2 for r in rows):
            raw_lines: List[str] = []
            for tr in rows:
                for p in tr.findall(f".//{w_tag('p')}"):
                    t = get_text(p).strip()
                    if t:
                        raw_lines.append(t)
            end_idx = 0
            if first_toc_index > 1 and len(children) > 1 and local_name(children[1].tag) == "p":
                if has_page_break(children[1]) and not get_text(children[1]).strip():
                    end_idx = 1
            _populate_cover_slots(slots, raw_lines, [(t, default_sz, False, "center") for t in raw_lines])
            slots.detected_end_index = end_idx
            return end_idx, slots

    # Case 2: Leading paragraphs before a page break, heading, or TOC.
    candidate_end = -1
    for idx, ch in enumerate(children[:35]):
        if idx == first_toc_index:
            candidate_end = idx - 1
            break
        if local_name(ch.tag) != "p":
            break
        sid = get_p_style(ch)
        h_lvl = _style_heading_level(styles.get(sid or ""))
        if h_lvl is not None:
            if idx >= 2:
                candidate_end = idx - 1
            break
        if has_page_break(ch):
            candidate_end = idx
            break

    if candidate_end < 1:
        return -1, slots

    # Verify candidate zone actually looks like a cover (centered text or large title font or classification/date)
    meta_items: List[Tuple[str, int, bool, Optional[str]]] = []
    raw_lines = []
    has_cover_signal = False
    for idx in range(candidate_end + 1):
        ch = children[idx]
        if local_name(ch.tag) != "p":
            continue
        txt = get_text(ch).strip()
        if not txt:
            continue
        rf = _inspect_paragraph_runs(ch, default_sz)
        jc = get_p_jc(ch)
        raw_lines.append(txt)
        meta_items.append((txt, rf["sz"], rf["all_bold"], jc))
        if (
            jc == "center"
            or rf["sz"] >= 32
            or _CLASSIFICATION_RE.match(txt)
            or _DATE_RE.match(txt)
        ):
            has_cover_signal = True

    if not raw_lines or not has_cover_signal:
        return -1, slots

    _populate_cover_slots(slots, raw_lines, meta_items)
    slots.detected_end_index = candidate_end
    return candidate_end, slots


def _populate_cover_slots(
    slots: CoverSlots,
    raw_lines: List[str],
    meta_items: List[Tuple[str, int, bool, Optional[str]]],
) -> None:
    slots.raw_paragraphs = list(raw_lines)
    max_sz = max((sz for _, sz, _, _ in meta_items), default=24)

    remaining: List[Tuple[str, int, bool, Optional[str]]] = []
    for txt, sz, is_bold, jc in meta_items:
        m_cls = _CLASSIFICATION_RE.match(txt)
        if m_cls and not slots.classification:
            val = m_cls.group(1).strip()
            slots.classification = val or "通用"
            continue
        if _DATE_RE.match(txt):
            slots.date = txt
            continue
        if _META_PREFIX_RE.match(txt):
            slots.subtitle_meta.append(txt)
            continue
        remaining.append((txt, sz, is_bold, jc))

    # Identify organization (usually near bottom & ends with org keyword)
    org_idx = -1
    for i in range(len(remaining) - 1, -1, -1):
        txt = remaining[i][0]
        if _ORG_HINT_RE.search(txt) and len(txt) <= 35:
            slots.organization = txt
            org_idx = i
            break
    if org_idx >= 0:
        remaining.pop(org_idx)

    # Title lines: largest font items or remaining top lines
    for txt, sz, is_bold, _ in remaining:
        if sz >= max(max_sz - 4, 28) or is_bold or not slots.title_lines:
            slots.title_lines.append(txt)
        else:
            slots.subtitle_meta.append(txt)


def _detect_manual_list_type(text: str) -> Optional[str]:
    t = text.strip()
    if _LIST_CN_PAREN_RE.match(t):
        return "cn_paren"
    if _LIST_ARABIC_PAREN_RE.match(t):
        return "arabic_paren"
    if _LIST_ARABIC_DOT_RE.match(t):
        return "arabic_dot"
    if _LIST_BULLET_RE.match(t):
        return "bullet"
    return None


def analyze_document(
    target_path: str,
    options: Optional[FormatOptions] = None,
) -> Tuple[List[ElementInfo], CoverSlots, Dict[str, Any]]:
    """Analyze all top-level body elements of `target_path` into ElementInfo list + CoverSlots."""
    opts = options or FormatOptions()
    path = Path(target_path).resolve()
    if not path.is_file():
        raise FileNotFoundError(f"Target document not found: {path}")

    with zipfile.ZipFile(path, "r") as zf:
        styles, doc_defaults = _parse_styles(zf.read("word/styles.xml"))
        abstracts: Dict[str, Dict[str, Any]] = {}
        num_to_abstract: Dict[str, str] = {}
        if "word/numbering.xml" in zf.namelist():
            abstracts, num_to_abstract = _parse_numbering(zf.read("word/numbering.xml"))
        doc_root = ET.fromstring(zf.read("word/document.xml"))
        body = doc_root.find(w_tag("body"))
        if body is None:
            raise ValueError("Invalid target docx: missing w:body")

    default_sz = int(doc_defaults.get("sz", 24))
    children: List[ET.Element] = []
    sdt_toc_index = None
    for child in body:
        if local_name(child.tag) in ("p", "tbl"):
            children.append(child)
        elif sdt_toc_index is None and is_toc_content_control(child):
            sdt_toc_index = len(children)
    toc_field_paras = find_toc_field_paragraphs(children)
    first_toc_title = next(
        (i for i, ch in enumerate(children[:35]) if ch.tag == w_tag("p") and is_toc_title_text(get_text(ch))),
        len(children),
    )
    first_toc_index = min(first_toc_title, min(toc_field_paras, default=len(children)))
    if sdt_toc_index is not None:
        first_toc_index = min(first_toc_index, sdt_toc_index)
    cover_end_idx, cover_slots = _detect_cover_zone(children, styles, default_sz, first_toc_index)

    # Pre-scan manual list runs to require >=2 consecutive items for ordered Chinese/Arabic prefixes
    manual_list_kind: Dict[int, str] = {}
    i = max(cover_end_idx + 1, 0)
    while i < len(children):
        ch = children[i]
        if i in toc_field_paras or local_name(ch.tag) != "p":
            i += 1
            continue
        kind = _detect_manual_list_type(get_text(ch))
        if kind:
            j = i + 1
            while j < len(children) and j not in toc_field_paras and local_name(children[j].tag) == "p":
                if _detect_manual_list_type(get_text(children[j])) == kind:
                    j += 1
                else:
                    break
            run_len = j - i
            if kind == "bullet" or run_len >= 2:
                for k in range(i, j):
                    manual_list_kind[k] = kind
            i = j
        else:
            i += 1

    elements: List[ElementInfo] = []
    in_bibliography = False
    section_count = 1
    landscape_sections = 0

    for idx, ch in enumerate(children):
        tag = local_name(ch.tag)

        # Cover zone
        if idx <= cover_end_idx:
            txt = get_text(ch).strip()
            elements.append(
                ElementInfo(
                    body_index=idx,
                    tag=tag,
                    orig_style_id=get_p_style(ch) if tag == "p" else None,
                    orig_style_name=None,
                    text=txt,
                    detected_role=Role.COVER,
                    confidence=0.95,
                    reason="位于文档封面区域（首个分页符/正文一级标题之前）",
                    group_id="cover",
                    features={"is_empty": not bool(txt)},
                )
            )
            continue

        # Table element
        if tag == "tbl":
            rows = ch.findall(w_tag("tr"))
            col_count = max((len(r.findall(w_tag("tc"))) for r in rows), default=0)
            tblPr = ch.find(w_tag("tblPr"))
            ts_el = tblPr.find(w_tag("tblStyle")) if tblPr is not None else None
            tstyle = ts_el.get(w_tag("val")) if ts_el is not None else None
            header_preview = " | ".join(
                get_text(tc).strip()[:16] for tc in (rows[0].findall(w_tag("tc")) if rows else [])[:4]
            )
            gid = f"tbl_style:{tstyle}" if tstyle else ("tbl_wide" if col_count >= 6 else "tbl_normal")
            elements.append(
                ElementInfo(
                    body_index=idx,
                    tag="tbl",
                    orig_style_id=tstyle,
                    orig_style_name=styles.get(tstyle or "", {}).get("name"),
                    text=f"[{len(rows)}行×{col_count}列] {header_preview}",
                    detected_role=Role.TABLE,
                    confidence=1.0,
                    reason=f"表格（{len(rows)}行×{col_count}列，原样式={tstyle or '无'}）",
                    group_id=gid,
                    features={"rows": len(rows), "cols": col_count, "tblStyle": tstyle},
                )
            )
            continue

        # Paragraph element
        txt = get_text(ch).strip()
        sid = get_p_style(ch)
        sinfo = styles.get(sid or "")
        sname = sinfo.get("name") if sinfo else None
        pPr = ch.find(w_tag("pPr"))
        sect_pr = pPr.find(w_tag("sectPr")) if pPr is not None else None
        has_sect = sect_pr is not None
        sect_orient = "portrait"
        if sect_pr is not None:
            section_count += 1
            pgSz = sect_pr.find(w_tag("pgSz"))
            if pgSz is not None and pgSz.get(w_tag("orient")) == "landscape":
                sect_orient = "landscape"
                landscape_sections += 1

        jc = get_p_jc(ch)
        ind = get_p_ind(ch)
        rf = _inspect_paragraph_runs(ch, default_sz)
        has_img = has_drawing(ch)
        keep_next = pPr is not None and pPr.find(w_tag("keepNext")) is not None
        pb_before = pPr is not None and pPr.find(w_tag("pageBreakBefore")) is not None
        num_pr = get_p_num_pr(ch)

        features: Dict[str, Any] = {
            "jc": jc,
            "ind": ind,
            "sz": rf["sz"],
            "all_bold": rf["all_bold"],
            "ea_font": rf["ea_font"],
            "has_drawing": has_img,
            "has_sectPr": has_sect,
            "sect_orient": sect_orient,
            "keepNext": keep_next,
            "pageBreakBefore": pb_before,
            "numPr": num_pr,
        }

        # 0. Table of contents: title「目 录」 and entries (TOC field span or toc N styles).
        #    Must precede heading/list/empty checks, otherwise entries like "1.1 …" become lists
        #    and field-boundary paragraphs get removed as empty, exposing raw TOC field code.
        if txt and len(txt) <= 20 and is_toc_title_text(txt) and not has_img:
            elements.append(
                ElementInfo(
                    body_index=idx, tag="p", orig_style_id=sid, orig_style_name=sname,
                    text=txt, detected_role=Role.TOC_TITLE, confidence=0.97,
                    reason="目录标题（目录 / 目 录 / Contents）",
                    group_id="toc:title", features=features,
                )
            )
            continue
        toc_lvl = _style_toc_level(sinfo)
        if (idx in toc_field_paras or toc_lvl is not None) and not has_img:
            elements.append(
                ElementInfo(
                    body_index=idx, tag="p", orig_style_id=sid, orig_style_name=sname,
                    text=txt or "[目录域边界]", detected_role=Role.TOC_ENTRY, confidence=0.97,
                    reason="位于 Word 目录域（TOC）内" if idx in toc_field_paras else f"目录样式 '{sname}'",
                    group_id="toc:entries", features={**features, "toc_level": toc_lvl},
                )
            )
            continue

        # 1. Section-break-only paragraph
        if has_sect and not txt and not has_img:
            elements.append(
                ElementInfo(
                    body_index=idx,
                    tag="p",
                    orig_style_id=sid,
                    orig_style_name=sname,
                    text=f"[分节符 · 上节方向={sect_orient}]",
                    detected_role=Role.SECTION_BREAK,
                    confidence=1.0,
                    reason="包含 w:sectPr 的分节段落",
                    group_id="section_break",
                    features=features,
                )
            )
            continue

        # 2. Drawing / figure paragraph
        if has_img:
            elements.append(
                ElementInfo(
                    body_index=idx,
                    tag="p",
                    orig_style_id=sid,
                    orig_style_name=sname,
                    text=txt or "[嵌入图片]",
                    detected_role=Role.FIGURE,
                    confidence=1.0,
                    reason="包含嵌入图片 (w:drawing/w:pict)",
                    group_id=f"figure:{sid or 'none'}",
                    features=features,
                )
            )
            continue

        # 3. Empty paragraph (but never drop paragraphs carrying field begin/end markers)
        if not txt and ch.find(f".//{w_tag('fldChar')}") is not None:
            elements.append(
                ElementInfo(
                    body_index=idx, tag="p", orig_style_id=sid, orig_style_name=sname,
                    text="[域边界段落]", detected_role=Role.KEEP_ORIGINAL, confidence=0.9,
                    reason="仅含域起止标记的段落（删除会破坏域配对）",
                    group_id="field_boundary", features=features,
                )
            )
            continue
        if not txt:
            elements.append(
                ElementInfo(
                    body_index=idx,
                    tag="p",
                    orig_style_id=sid,
                    orig_style_name=sname,
                    text="[空段]",
                    detected_role=Role.EMPTY_REMOVE if opts.remove_redundant_empty_paragraphs else Role.KEEP_ORIGINAL,
                    confidence=0.95,
                    reason=f"空白段落（原样式={sid or '无'}）",
                    group_id="empty_para",
                    features=features,
                )
            )
            continue

        # 4. Tier 1: Explicit Heading style
        h_lvl = _style_heading_level(sinfo)
        if h_lvl is not None:
            if h_lvl == 1:
                in_bibliography = ("参考文献" in txt)
            role = _HEADING_ROLES[h_lvl]
            elements.append(
                ElementInfo(
                    body_index=idx,
                    tag="p",
                    orig_style_id=sid,
                    orig_style_name=sname,
                    text=txt,
                    detected_role=role,
                    confidence=0.99,
                    reason=f"原文档样式 '{sid}'（{sname}）对应大纲级别 {h_lvl}",
                    group_id=f"style:{sid}",
                    features=features,
                )
            )
            continue

        # 5. Tier 1: Explicit specialized styles (Bibliography / BlockQuote / SourceCode / Caption)
        sname_l = (sname or "").lower()
        if sid and ("bibliography" in sname_l or "参考文献" in sname_l):
            elements.append(
                ElementInfo(
                    body_index=idx, tag="p", orig_style_id=sid, orig_style_name=sname,
                    text=txt, detected_role=Role.BIBLIOGRAPHY, confidence=0.98,
                    reason=f"原样式 '{sname}' 为参考文献", group_id=f"style:{sid}", features=features,
                )
            )
            continue
        if sid and ("block text" in sname_l or "quote" in sname_l or "引述" in sname_l):
            elements.append(
                ElementInfo(
                    body_index=idx, tag="p", orig_style_id=sid, orig_style_name=sname,
                    text=txt, detected_role=Role.BLOCK_QUOTE, confidence=0.96,
                    reason=f"原样式 '{sname}' 为引述块", group_id=f"style:{sid}", features=features,
                )
            )
            continue
        if sid and ("source code" in sname_l or "code" in sname_l):
            elements.append(
                ElementInfo(
                    body_index=idx, tag="p", orig_style_id=sid, orig_style_name=sname,
                    text=txt, detected_role=Role.CODE_BLOCK, confidence=0.96,
                    reason=f"原样式 '{sname}' 为代码块", group_id=f"style:{sid}", features=features,
                )
            )
            continue
        if sid and ("image caption" in sname_l or "figure caption" in sname_l):
            elements.append(
                ElementInfo(
                    body_index=idx, tag="p", orig_style_id=sid, orig_style_name=sname,
                    text=txt, detected_role=Role.IMAGE_CAPTION, confidence=0.98,
                    reason=f"原样式 '{sname}' 为图题", group_id=f"style:{sid}", features=features,
                )
            )
            continue
        if sid and ("table caption" in sname_l):
            elements.append(
                ElementInfo(
                    body_index=idx, tag="p", orig_style_id=sid, orig_style_name=sname,
                    text=txt, detected_role=Role.TABLE_CAPTION, confidence=0.98,
                    reason=f"原样式 '{sname}' 为表题", group_id=f"style:{sid}", features=features,
                )
            )
            continue

        # 6. Tier 1: Word native numPr list
        if num_pr and num_pr[0] and num_pr[0] != "0":
            nid, ilvl_s = num_pr
            ilvl = min(int(ilvl_s or "0"), 2)
            aid = num_to_abstract.get(nid, "")
            lvl_info = abstracts.get(aid, {}).get(str(ilvl), {})
            is_bullet = (lvl_info.get("numFmt") or "").lower() == "bullet"
            if is_bullet:
                role = [Role.LIST_UNORDERED_1, Role.LIST_UNORDERED_2, Role.LIST_UNORDERED_3][ilvl]
                gid = f"num_unord_lvl{ilvl + 1}"
            else:
                role = [Role.LIST_ORDERED_1, Role.LIST_ORDERED_2, Role.LIST_ORDERED_3][ilvl]
                gid = f"num_ord_lvl{ilvl + 1}"
            elements.append(
                ElementInfo(
                    body_index=idx, tag="p", orig_style_id=sid, orig_style_name=sname,
                    text=txt, detected_role=role, confidence=0.98,
                    reason=f"Word 自动列表 (numId={nid}, ilvl={ilvl})", group_id=gid, features=features,
                )
            )
            continue

        # 7. Tier 2 Heuristics for unstyled / Normal paragraphs
        # 7a. Bibliography items (e.g. [1] ... with hanging indent or inside 参考文献 section)
        if _BIB_ITEM_RE.match(txt) and (in_bibliography or "hanging" in ind):
            elements.append(
                ElementInfo(
                    body_index=idx, tag="p", orig_style_id=sid, orig_style_name=sname,
                    text=txt, detected_role=Role.BIBLIOGRAPHY, confidence=0.96,
                    reason="匹配 [编号] 参考文献条目且带悬挂缩进",
                    group_id="heuristic:bibliography",
                    features=features,
                )
            )
            continue

        # 7b. Unstyled Appendix / Unnumbered Pseudo-headings
        if _APPENDIX_H1_RE.match(txt) and (rf["all_bold"] or rf["sz"] >= 28 or pb_before or keep_next):
            in_bibliography = ("参考文献" in txt)
            elements.append(
                ElementInfo(
                    body_index=idx, tag="p", orig_style_id=sid, orig_style_name=sname,
                    text=txt, detected_role=Role.UNNUMBERED_HEADING_1, confidence=0.94,
                    reason=f"无样式独立章节标题（加粗/{rf['sz']/2:.1f}pt）",
                    group_id="heuristic:unnumbered_h1",
                    features=features,
                )
            )
            continue

        if _APPENDIX_H2_RE.match(txt) and len(txt) <= 60 and not txt.endswith(("。", "；")):
            if rf["all_bold"] or rf["sz"] >= 26 or keep_next:
                elements.append(
                    ElementInfo(
                        body_index=idx, tag="p", orig_style_id=sid, orig_style_name=sname,
                        text=txt, detected_role=Role.UNNUMBERED_HEADING_2, confidence=0.94,
                        reason=f"无样式附录子标题（加粗/{rf['sz']/2:.1f}pt）",
                        group_id="heuristic:unnumbered_h2",
                        features=features,
                    )
                )
                continue

        # 7c. General pseudo-heading (for completely unstyled documents)
        if (
            len(txt) <= 55
            and not txt.endswith(("。", "；", "，", ",", ";"))
            and (rf["all_bold"] and (rf["sz"] >= 28 or keep_next))
            and jc != "center"
            and not _CAPTION_TBL_RE.match(txt)
            and not _CAPTION_FIG_RE.match(txt)
        ):
            if _CHAPTER_H1_RE.match(txt) or rf["sz"] >= 32:
                role, gid = Role.HEADING_1, "heuristic:pseudo_h1"
            elif _NUM_HEADING_RE.match(txt):
                depth = _NUM_HEADING_RE.match(txt).group(1).count(".") + 1  # type: ignore[union-attr]
                depth = min(max(depth, 1), 6)
                role, gid = _HEADING_ROLES[depth], f"heuristic:pseudo_h{depth}"
            else:
                role, gid = Role.HEADING_2, "heuristic:pseudo_h2"
            elements.append(
                ElementInfo(
                    body_index=idx, tag="p", orig_style_id=sid, orig_style_name=sname,
                    text=txt, detected_role=role, confidence=0.82,
                    reason=f"无样式加粗短行（{rf['sz']/2:.1f}pt），疑似标题",
                    group_id=gid, features=features,
                )
            )
            continue

        # 7d. Captions (Table & Figure) — distinguish carefully from prose like '表 2-2 汇总了...。'
        is_sentence_prose = txt.endswith(("。", "；", "！", "？"))
        if _CAPTION_TBL_RE.match(txt) and not is_sentence_prose and len(txt) <= 90 and (jc == "center" or keep_next):
            elements.append(
                ElementInfo(
                    body_index=idx, tag="p", orig_style_id=sid, orig_style_name=sname,
                    text=txt, detected_role=Role.TABLE_CAPTION, confidence=0.97,
                    reason="居中/与下段同页且匹配 '表 X-X' 题注格式",
                    group_id="heuristic:table_caption",
                    features=features,
                )
            )
            continue

        if _CAPTION_FIG_RE.match(txt) and not is_sentence_prose and len(txt) <= 90 and (jc == "center" or keep_next):
            elements.append(
                ElementInfo(
                    body_index=idx, tag="p", orig_style_id=sid, orig_style_name=sname,
                    text=txt, detected_role=Role.IMAGE_CAPTION, confidence=0.97,
                    reason="居中/与下段同页且匹配 '图 X-X' 题注格式",
                    group_id="heuristic:image_caption",
                    features=features,
                )
            )
            continue

        # 7e. Table notes ('注：...' / '说明：...')
        if _NOTE_RE.match(txt) and (rf["sz"] < default_sz or "firstLine" not in ind):
            elements.append(
                ElementInfo(
                    body_index=idx, tag="p", orig_style_id=sid, orig_style_name=sname,
                    text=txt, detected_role=Role.TABLE_NOTE, confidence=0.95,
                    reason="匹配 '注：/说明：' 且字号小于正文或无首行缩进",
                    group_id="heuristic:table_note",
                    features=features,
                )
            )
            continue

        # 7f. Contiguous manual lists
        if idx in manual_list_kind:
            mlk = manual_list_kind[idx]
            if mlk == "bullet":
                role = Role.LIST_UNORDERED_1
                gid = "heuristic:manual_list_bullet"
                reason = "手工项目符号列表"
            elif mlk == "cn_paren":
                role = Role.LIST_ORDERED_1 if opts.convert_chinese_list_to_ordered else Role.BODY
                gid = "heuristic:manual_list_cn_paren"
                reason = "连续中文序号段落（（一）、（二）…），可转为模板有序列表"
            else:
                role = Role.LIST_ORDERED_1
                gid = f"heuristic:manual_list_{mlk}"
                reason = f"连续手工编号列表 ({mlk})"
            elements.append(
                ElementInfo(
                    body_index=idx, tag="p", orig_style_id=sid, orig_style_name=sname,
                    text=txt, detected_role=role, confidence=0.88,
                    reason=reason, group_id=gid, features={**features, "manual_list_kind": mlk},
                )
            )
            continue

        # 7g. Body text (distinguish indented body vs non-indented / wrong-size body intro paragraphs)
        has_first_line = "firstLine" in ind or "firstLineChars" in ind
        if sid:
            gid = f"style:{sid}"
            reason = f"正文样式 '{sname or sid}'"
        elif has_first_line and rf["sz"] == default_sz:
            gid = "body:normal_indented"
            reason = "无样式首行缩进正文段落"
        else:
            gid = "body:unindented_or_alt_sz"
            reason = f"无样式无首行缩进/异字号({rf['sz']/2:.1f}pt)正文导语"

        elements.append(
            ElementInfo(
                body_index=idx, tag="p", orig_style_id=sid, orig_style_name=sname,
                text=txt, detected_role=Role.BODY, confidence=0.92,
                reason=reason, group_id=gid, features=features,
            )
        )

    doc_meta = {
        "total_elements": len(children),
        "section_count": section_count,
        "landscape_sections": landscape_sections,
        "default_sz": default_sz,
        "cover_detected": cover_end_idx >= 0,
        "has_toc": sdt_toc_index is not None or any(
            e.detected_role in (Role.TOC_TITLE, Role.TOC_ENTRY) for e in elements
        ),
    }
    return elements, cover_slots, doc_meta
