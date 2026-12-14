"""Analyze an uploaded .docx template into a structured TemplateProfile."""

from __future__ import annotations

import hashlib
import xml.etree.ElementTree as ET
import zipfile
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from .schema import TemplateProfile
from .xml_utils import (
    get_p_num_pr,
    get_text,
    has_drawing,
    has_page_break,
    local_name,
    r_tag,
    w_tag,
)


def _parse_styles(styles_xml: bytes) -> Tuple[Dict[str, Dict[str, Any]], Dict[str, Any]]:
    root = ET.fromstring(styles_xml)
    defaults: Dict[str, Any] = {"sz": 24}
    dd_sz = root.find(f".//{w_tag('rPrDefault')}/{w_tag('rPr')}/{w_tag('sz')}")
    if dd_sz is not None and dd_sz.get(w_tag("val")):
        try:
            defaults["sz"] = int(dd_sz.get(w_tag("val")) or "24")
        except ValueError:
            pass

    styles: Dict[str, Dict[str, Any]] = {}
    for st in root.findall(w_tag("style")):
        sid = st.get(w_tag("styleId"))
        if not sid:
            continue
        stype = st.get(w_tag("type")) or "paragraph"
        is_default = st.get(w_tag("default")) == "1"
        name_el = st.find(w_tag("name"))
        name = name_el.get(w_tag("val")) if name_el is not None else sid
        based_el = st.find(w_tag("basedOn"))
        based_on = based_el.get(w_tag("val")) if based_el is not None else None

        outline_lvl: Optional[int] = None
        num_id: Optional[str] = None
        ilvl: Optional[str] = None
        pPr = st.find(w_tag("pPr"))
        if pPr is not None:
            ol = pPr.find(w_tag("outlineLvl"))
            if ol is not None and ol.get(w_tag("val")) is not None:
                try:
                    outline_lvl = int(ol.get(w_tag("val")) or "9")
                except ValueError:
                    pass
            np = pPr.find(w_tag("numPr"))
            if np is not None:
                nid_el = np.find(w_tag("numId"))
                ilvl_el = np.find(w_tag("ilvl"))
                num_id = nid_el.get(w_tag("val")) if nid_el is not None else None
                ilvl = ilvl_el.get(w_tag("val")) if ilvl_el is not None else "0"

        rPr = st.find(w_tag("rPr"))
        sz: Optional[int] = None
        ea_font: Optional[str] = None
        ascii_font: Optional[str] = None
        if rPr is not None:
            sz_el = rPr.find(w_tag("sz"))
            if sz_el is not None and sz_el.get(w_tag("val")):
                try:
                    sz = int(sz_el.get(w_tag("val")) or "0")
                except ValueError:
                    pass
            rf = rPr.find(w_tag("rFonts"))
            if rf is not None:
                ea_font = rf.get(w_tag("eastAsia"))
                ascii_font = rf.get(w_tag("ascii"))

        styles[sid] = {
            "styleId": sid,
            "name": name,
            "type": stype,
            "default": is_default,
            "basedOn": based_on,
            "outlineLvl": outline_lvl,
            "numId": num_id,
            "ilvl": ilvl,
            "sz": sz,
            "eaFont": ea_font,
            "asciiFont": ascii_font,
        }
    return styles, defaults


def _parse_numbering(numbering_xml: bytes) -> Tuple[Dict[str, Dict[str, Any]], Dict[str, str]]:
    root = ET.fromstring(numbering_xml)
    abstracts: Dict[str, Dict[str, Any]] = {}
    for ab in root.findall(w_tag("abstractNum")):
        aid = ab.get(w_tag("abstractNumId"))
        if aid is None:
            continue
        lvls: Dict[str, Dict[str, Any]] = {}
        for lvl in ab.findall(w_tag("lvl")):
            ilvl = lvl.get(w_tag("ilvl")) or "0"
            info: Dict[str, Any] = {}
            for tag in ("start", "numFmt", "pStyle", "lvlText", "lvlJc", "suff"):
                el = lvl.find(w_tag(tag))
                if el is not None:
                    info[tag] = el.get(w_tag("val"))
            ind = lvl.find(f"{w_tag('pPr')}/{w_tag('ind')}")
            if ind is not None:
                info["ind"] = {local_name(k): v for k, v in ind.attrib.items()}
            lvls[ilvl] = info
        abstracts[aid] = lvls

    num_to_abstract: Dict[str, str] = {}
    for num in root.findall(w_tag("num")):
        nid = num.get(w_tag("numId"))
        aid_el = num.find(w_tag("abstractNumId"))
        if nid is not None and aid_el is not None and aid_el.get(w_tag("val")) is not None:
            num_to_abstract[nid] = aid_el.get(w_tag("val")) or ""
    return abstracts, num_to_abstract


def _find_style_by_names(
    styles: Dict[str, Dict[str, Any]],
    stype: str,
    candidates: List[str],
) -> Optional[str]:
    lower_candidates = [c.lower() for c in candidates]
    for c in candidates:
        if c in styles and styles[c]["type"] == stype:
            return c
    for lc in lower_candidates:
        for sid, info in styles.items():
            if info["type"] == stype and (info["name"] or "").lower() == lc:
                return sid
    for lc in lower_candidates:
        for sid, info in styles.items():
            if info["type"] == stype and lc in (info["name"] or "").lower():
                return sid
    return None


def _detect_template_cover(body: ET.Element) -> Tuple[bool, str, int, bool, Dict[str, Any]]:
    """Inspect the start of the template body to locate cover table/paragraphs."""
    children = list(body)
    if not children:
        return False, "none", -1, False, {}

    first = children[0]
    if local_name(first.tag) == "tbl":
        rows = first.findall(w_tag("tr"))
        has_logo = has_drawing(first)
        row_texts: List[str] = []
        for tr in rows:
            txt = " | ".join(
                get_text(tc).strip() for tc in tr.findall(w_tag("tc")) if get_text(tc).strip()
            )
            row_texts.append(txt)
        end_idx = 0
        if len(children) > 1 and local_name(children[1].tag) == "p":
            p1 = children[1]
            if has_page_break(p1) and not get_text(p1).strip() and not has_drawing(p1):
                end_idx = 1
        preview = {
            "rows": len(rows),
            "row_texts": row_texts,
            "has_logo": has_logo,
        }
        return True, "table", end_idx, has_logo, preview

    cover_paras: List[str] = []
    for idx, ch in enumerate(children[:25]):
        if local_name(ch.tag) != "p":
            break
        txt = get_text(ch).strip()
        if txt:
            cover_paras.append(txt)
        if has_page_break(ch):
            if cover_paras:
                return (
                    True,
                    "paragraphs",
                    idx,
                    any(has_drawing(c) for c in children[: idx + 1]),
                    {"paragraphs": cover_paras},
                )
            break
    return False, "none", -1, False, {}


def _detect_list_definitions(
    body: ET.Element,
    abstracts: Dict[str, Dict[str, Any]],
    num_to_abstract: Dict[str, str],
    heading_num_ids: set[str],
) -> Tuple[Optional[str], Optional[str], Optional[str], Optional[str], Dict[str, Any]]:
    """Identify preferred ordered and unordered list numIds from template usage + numbering.xml."""
    ordered_num_id: Optional[str] = None
    ordered_abs_id: Optional[str] = None
    unordered_num_id: Optional[str] = None
    unordered_abs_id: Optional[str] = None

    for p in body.findall(w_tag("p")):
        np = get_p_num_pr(p)
        if not np:
            continue
        nid, _ = np
        if not nid or nid == "0" or nid in heading_num_ids:
            continue
        aid = num_to_abstract.get(nid)
        if not aid or aid not in abstracts:
            continue
        lvl0 = abstracts[aid].get("0", {})
        fmt = (lvl0.get("numFmt") or "").lower()
        if fmt == "bullet" and unordered_num_id is None:
            unordered_num_id = nid
            unordered_abs_id = aid
        elif fmt and fmt != "bullet" and ordered_num_id is None:
            ordered_num_id = nid
            ordered_abs_id = aid

    for nid, aid in sorted(num_to_abstract.items(), key=lambda x: int(x[0]) if x[0].isdigit() else 9999):
        if nid in heading_num_ids or aid not in abstracts:
            continue
        lvl0 = abstracts[aid].get("0", {})
        if lvl0.get("pStyle"):
            continue
        fmt = (lvl0.get("numFmt") or "").lower()
        if fmt == "bullet" and unordered_num_id is None:
            unordered_num_id = nid
            unordered_abs_id = aid
        elif fmt in ("decimal", "lowerLetter", "upperLetter", "chineseCounting") and ordered_num_id is None:
            ordered_num_id = nid
            ordered_abs_id = aid

    def _is_second_line_flush(aid: Optional[str]) -> Dict[str, Any]:
        if not aid or aid not in abstracts:
            return {"detected": False, "second_line_flush": False}
        lvl0 = abstracts[aid].get("0", {})
        ind = lvl0.get("ind", {})
        left = int(ind.get("left", "0") or "0")
        hanging = int(ind.get("hanging", "0") or "0")
        first_line = int(ind.get("firstLine", "0") or "0")
        return {
            "detected": True,
            "abstractNumId": aid,
            "numFmt": lvl0.get("numFmt"),
            "lvlText": lvl0.get("lvlText"),
            "left": left,
            "firstLine": first_line,
            "hanging": hanging,
            "second_line_flush": (left == 0 and hanging == 0),
        }

    flush_info = {
        "ordered": _is_second_line_flush(ordered_abs_id),
        "unordered": _is_second_line_flush(unordered_abs_id),
    }
    return ordered_num_id, ordered_abs_id, unordered_num_id, unordered_abs_id, flush_info


def profile_template(template_path: str, name: Optional[str] = None) -> TemplateProfile:
    """Parse a template .docx and extract all formatting rules & style IDs."""
    path = Path(template_path).resolve()
    if not path.is_file():
        raise FileNotFoundError(f"Template not found: {path}")

    raw_bytes = path.read_bytes()
    tid = hashlib.sha256(raw_bytes).hexdigest()[:12]
    display_name = name or path.stem

    with zipfile.ZipFile(path, "r") as zf:
        styles, doc_defaults = _parse_styles(zf.read("word/styles.xml"))
        abstracts: Dict[str, Dict[str, Any]] = {}
        num_to_abstract: Dict[str, str] = {}
        if "word/numbering.xml" in zf.namelist():
            abstracts, num_to_abstract = _parse_numbering(zf.read("word/numbering.xml"))

        doc_root = ET.fromstring(zf.read("word/document.xml"))
        body = doc_root.find(w_tag("body"))
        if body is None:
            raise ValueError("Invalid docx: missing w:body")

        rels_map: Dict[str, Tuple[str, str]] = {}
        if "word/_rels/document.xml.rels" in zf.namelist():
            rels_root = ET.fromstring(zf.read("word/_rels/document.xml.rels"))
            for rel in rels_root:
                rid = rel.get("Id") or ""
                rtype = (rel.get("Type") or "").split("/")[-1]
                target = rel.get("Target") or ""
                rels_map[rid] = (rtype, target)

        has_cover, cover_type, cover_end_idx, cover_has_logo, cover_preview = (
            _detect_template_cover(body)
        )

        sect_prs = body.findall(f".//{w_tag('sectPr')}")
        sect_pr = sect_prs[-1] if sect_prs else None
        page_setup: Dict[str, Any] = {}
        if sect_pr is not None:
            pgSz = sect_pr.find(w_tag("pgSz"))
            pgMar = sect_pr.find(w_tag("pgMar"))
            pgNumType = sect_pr.find(w_tag("pgNumType"))
            hdrs = [
                (h.get(w_tag("type")) or "default", rels_map.get(h.get(r_tag("id")) or ""))
                for h in sect_pr.findall(w_tag("headerReference"))
            ]
            ftrs = [
                (f.get(w_tag("type")) or "default", rels_map.get(f.get(r_tag("id")) or ""))
                for f in sect_pr.findall(w_tag("footerReference"))
            ]
            page_setup = {
                "pgSz": {local_name(k): v for k, v in pgSz.attrib.items()} if pgSz is not None else {},
                "pgMar": {local_name(k): v for k, v in pgMar.attrib.items()} if pgMar is not None else {},
                "titlePg": sect_pr.find(w_tag("titlePg")) is not None,
                "pgNumStart": pgNumType.get(w_tag("start")) if pgNumType is not None else None,
                "has_header": len(hdrs) > 0,
                "has_footer": len(ftrs) > 0,
                "headers": [{"type": t, "target": info[1] if info else ""} for t, info in hdrs],
                "footers": [{"type": t, "target": info[1] if info else ""} for t, info in ftrs],
            }

        heading_styles: Dict[int, str] = {}
        for lvl in range(1, 7):
            sid = _find_style_by_names(styles, "paragraph", [f"heading {lvl}", f"标题 {lvl}", f"Heading{lvl}"])
            if not sid:
                for cand_id, info in styles.items():
                    if info["type"] == "paragraph" and info["outlineLvl"] == lvl - 1:
                        if "toc" not in (info["name"] or "").lower():
                            sid = cand_id
                            break
            if sid:
                heading_styles[lvl] = sid

        heading_num_ids: set[str] = set()
        heading_numbering: Dict[str, Any] = {"enabled": False, "levels": {}}
        h1_sid = heading_styles.get(1)
        if h1_sid and styles[h1_sid].get("numId"):
            hnid = styles[h1_sid]["numId"]
            heading_num_ids.add(hnid)
            haid = num_to_abstract.get(hnid)
            if haid and haid in abstracts:
                lvls_summary: Dict[str, Any] = {}
                all_flush = True
                for l_idx in range(6):
                    l_info = abstracts[haid].get(str(l_idx), {})
                    ind = l_info.get("ind", {})
                    left = int(ind.get("left", "0") or "0")
                    first_line = int(ind.get("firstLine", "0") or "0")
                    if left != 0:
                        all_flush = False
                    lvls_summary[str(l_idx + 1)] = {
                        "lvlText": l_info.get("lvlText", ""),
                        "numFmt": l_info.get("numFmt", ""),
                        "left": left,
                        "firstLine": first_line,
                    }
                heading_numbering = {
                    "enabled": True,
                    "numId": hnid,
                    "abstractNumId": haid,
                    "all_flush_left": all_flush,
                    "h1_flush_left": lvls_summary.get("1", {}).get("left", 0) == 0,
                    "levels": lvls_summary,
                }
        for sid in heading_styles.values():
            nid = styles.get(sid, {}).get("numId")
            if nid:
                heading_num_ids.add(nid)

        normal_sid = next(
            (sid for sid, info in styles.items() if info["type"] == "paragraph" and info["default"]),
            None,
        ) or _find_style_by_names(styles, "paragraph", ["Normal", "正文"]) or "a"

        first_para_sid = _find_style_by_names(styles, "paragraph", ["First Paragraph", "FirstParagraph"])
        body_sid = _find_style_by_names(styles, "paragraph", ["Body Text", "BodyText", "正文文本"]) or first_para_sid or normal_sid
        table_sid = _find_style_by_names(styles, "table", ["Table", "Table Grid", "网格型"])
        table_cell_sid = _find_style_by_names(styles, "paragraph", ["Compact"])
        figure_sid = _find_style_by_names(styles, "paragraph", ["Figure"])
        cap_figure_sid = _find_style_by_names(styles, "paragraph", ["Captioned Figure", "CaptionedFigure"]) or figure_sid
        img_cap_sid = _find_style_by_names(styles, "paragraph", ["Image Caption", "ImageCaption", "caption", "题注"])
        tbl_cap_sid = _find_style_by_names(styles, "paragraph", ["Table Caption", "TableCaption", "caption", "题注"])
        bib_sid = _find_style_by_names(styles, "paragraph", ["Bibliography", "参考文献"])
        quote_sid = _find_style_by_names(styles, "paragraph", ["Block Text", "Quote", "引述"])
        code_sid = _find_style_by_names(styles, "paragraph", ["Source Code", "SourceCode", "Code"])
        inline_code_sid = _find_style_by_names(styles, "character", ["Inline Code", "InlineCode"])
        hyperlink_sid = _find_style_by_names(styles, "character", ["Hyperlink", "超链接"])
        footer_sid = _find_style_by_names(styles, "paragraph", ["footer", "页脚"])
        header_sid = _find_style_by_names(styles, "paragraph", ["header", "页眉"])

        table_font_sz = doc_defaults.get("sz", 24)
        if table_sid and styles.get(table_sid, {}).get("sz"):
            table_font_sz = int(styles[table_sid]["sz"])

        ord_nid, ord_aid, unord_nid, unord_aid, flush_info = _detect_list_definitions(
            body, abstracts, num_to_abstract, heading_num_ids
        )

        notes: List[str] = []
        if has_cover:
            notes.append(
                f"包含首页封面（类型：{cover_type}，{'含Logo图片' if cover_has_logo else '无Logo'}）"
            )
        else:
            notes.append("未检测到首页封面")
        if heading_numbering.get("enabled"):
            flush_desc = "全部顶格" if heading_numbering.get("all_flush_left") else (
                "一级标题顶格" if heading_numbering.get("h1_flush_left") else "含缩进"
            )
            notes.append(
                f"标题自动编号已启用（numId={heading_numbering['numId']}，{flush_desc}，覆盖 {len(heading_styles)} 级标题）"
            )
        else:
            notes.append(f"标题未绑定自动编号（识别到 {len(heading_styles)} 级标题样式）")
        if body_sid:
            notes.append(f"正文样式：{styles[body_sid]['name']} (id={body_sid})")
        if ord_nid or unord_nid:
            ord_flush = "第二行顶格" if flush_info["ordered"].get("second_line_flush") else "悬挂缩进"
            unord_flush = "第二行顶格" if flush_info["unordered"].get("second_line_flush") else "悬挂缩进"
            notes.append(
                f"列表体系：有序(numId={ord_nid}, {ord_flush}) / 无序(numId={unord_nid}, {unord_flush})"
            )
        if table_sid:
            notes.append(f"表格样式：{styles[table_sid]['name']}（默认 {table_font_sz / 2:.1f}pt）")
        hdr_desc = "有页眉" if page_setup.get("has_header") else "无页眉"
        ftr_desc = "有页脚页码" if page_setup.get("has_footer") else "无页脚"
        notes.append(
            f"版心与页眉脚：{'首页不同' if page_setup.get('titlePg') else '首页同正文'}、{hdr_desc}、{ftr_desc}"
        )

    return TemplateProfile(
        template_id=tid,
        name=display_name,
        source_path=str(path),
        created_at=datetime.now(timezone.utc).isoformat(timespec="seconds"),
        has_cover=has_cover,
        cover_type=cover_type,
        cover_end_body_index=cover_end_idx,
        cover_has_logo=cover_has_logo,
        cover_slots_preview=cover_preview,
        page_setup=page_setup,
        heading_styles=heading_styles,
        heading_numbering=heading_numbering,
        normal_style_id=normal_sid,
        first_paragraph_style_id=first_para_sid,
        body_style_id=body_sid,
        ordered_list_num_id=ord_nid,
        ordered_list_abstract_id=ord_aid,
        unordered_list_num_id=unord_nid,
        unordered_list_abstract_id=unord_aid,
        list_second_line_flush=flush_info,
        table_style_id=table_sid,
        table_cell_style_id=table_cell_sid,
        table_font_sz_half_pt=table_font_sz,
        figure_style_id=figure_sid,
        captioned_figure_style_id=cap_figure_sid,
        image_caption_style_id=img_cap_sid,
        table_caption_style_id=tbl_cap_sid,
        bibliography_style_id=bib_sid,
        blockquote_style_id=quote_sid,
        code_block_style_id=code_sid,
        inline_code_style_id=inline_code_sid,
        hyperlink_style_id=hyperlink_sid,
        footer_style_id=footer_sid,
        header_style_id=header_sid,
        all_styles=styles,
        summary_notes=notes,
    )
