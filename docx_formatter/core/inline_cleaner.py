"""Clean paragraph/run direct formatting while preserving semantic inline styling."""

from __future__ import annotations

import re
import xml.etree.ElementTree as ET
from typing import List, Optional, Pattern, Tuple

from .xml_utils import (
    RPR_ORDER,
    get_text,
    is_bool_on,
    local_name,
    remove_children,
    set_child_ordered,
    set_t_text,
    w_tag,
)

# Regex patterns for stripping manual numbering prefixes when template auto-numbers
HEADING_PREFIX_RE: Pattern[str] = re.compile(
    r"^(?:第[一二三四五六七八九十百零\d]+[章节篇部]\s*"
    r"|\d+(?:\.\d+)+[\s\u3000、.]*"
    r"|\d+[、.]\s*)"
)

ORDERED_LIST_PREFIX_RE: Pattern[str] = re.compile(
    r"^(?:[（(][一二三四五六七八九十\d]+[）)][\s\u3000、.]*"
    r"|[一二三四五六七八九十]+[、.][\s\u3000]*"
    r"|\d+(?:[)、]|\.(?!\d))[\s\u3000]*"
    r"|[a-zA-Z][.)][\s\u3000]*)"
)

UNORDERED_LIST_PREFIX_RE: Pattern[str] = re.compile(
    r"^(?:[•·▪●■◆○◇▶▷►\-–—*]\s*)"
)

_CODE_FONTS = {"consolas", "fira code", "courier new", "menlo", "monaco", "source code pro"}
_SYMBOL_FONTS = {"wingdings", "wingdings 2", "wingdings 3", "webdings", "symbol"}


def strip_leading_prefix(p: ET.Element, pattern: Pattern[str]) -> Optional[str]:
    """Strip a regex match from the beginning of a paragraph's visible text across runs.

    Returns the stripped prefix string if matched, else None.
    Preserves bookmarks, comments, and runs beyond the matched prefix.
    """
    # Collect direct text nodes in document order (stop at hyperlink/field/drawing)
    t_nodes: List[Tuple[ET.Element, ET.Element]] = []
    for child in list(p):
        ln = local_name(child.tag)
        if ln == "r":
            if child.find(w_tag("fldChar")) is not None or child.find(w_tag("drawing")) is not None:
                break
            for sub in list(child):
                if local_name(sub.tag) == "t" and sub.text:
                    t_nodes.append((child, sub))
        elif ln in ("hyperlink", "fldSimple", "oMath", "oMathPara"):
            break

    if not t_nodes:
        return None

    full_text = "".join(t.text or "" for _, t in t_nodes)
    stripped_leading_ws = full_text.lstrip(" \t\u3000")
    ws_offset = len(full_text) - len(stripped_leading_ws)
    m = pattern.match(stripped_leading_ws)
    if not m:
        return None

    # Ensure we do not strip the entire paragraph text
    if m.end() >= len(stripped_leading_ws):
        return None

    to_remove = ws_offset + m.end()
    removed_text = full_text[:to_remove]
    remaining = to_remove
    for run_el, t_el in t_nodes:
        if remaining <= 0:
            break
        txt = t_el.text or ""
        if len(txt) <= remaining:
            remaining -= len(txt)
            run_el.remove(t_el)
            # Drop run if it has no remaining content children besides rPr
            content_children = [c for c in list(run_el) if local_name(c.tag) != "rPr"]
            if not content_children and run_el in list(p):
                p.remove(run_el)
        else:
            set_t_text(t_el, txt[remaining:])
            remaining = 0

    return removed_text.strip()


def _is_special_run(r: ET.Element) -> bool:
    """Return True if run holds drawings, symbols, fields, or inline code."""
    for sub in list(r):
        ln = local_name(sub.tag)
        if ln in ("drawing", "pict", "sym", "fldChar", "instrText", "object"):
            return True
    rPr = r.find(w_tag("rPr"))
    if rPr is not None:
        rStyle = rPr.find(w_tag("rStyle"))
        if rStyle is not None:
            val = (rStyle.get(w_tag("val")) or "").lower()
            if "code" in val or "hyperlink" in val or "footnote" in val:
                return True
        rFonts = rPr.find(w_tag("rFonts"))
        if rFonts is not None:
            for attr in ("ascii", "hAnsi", "cs"):
                fn = (rFonts.get(w_tag(attr)) or "").lower()
                if fn in _CODE_FONTS or fn in _SYMBOL_FONTS:
                    return True
    return False


def _is_superscript_or_subscript(rPr: Optional[ET.Element]) -> bool:
    if rPr is None:
        return False
    va = rPr.find(w_tag("vertAlign"))
    if va is None:
        return False
    return (va.get(w_tag("val")) or "").lower() in ("superscript", "subscript")


def _run_non_black_color_key(r: ET.Element) -> Optional[str]:
    """Return a normalized key if run has an explicit non-black color, else None."""
    rPr = r.find(w_tag("rPr"))
    if rPr is None:
        return None
    col = rPr.find(w_tag("color"))
    if col is None:
        return None
    val = (col.get(w_tag("val")) or "").lower()
    theme = (col.get(w_tag("themeColor")) or "").lower()
    if not val and not theme:
        return None
    if val in ("000000", "auto") and not theme:
        return None
    return f"{val}|{theme}"


def _is_hyperlink_rstyle(rPr: ET.Element, hyperlink_style_id: Optional[str]) -> bool:
    rs = rPr.find(w_tag("rStyle"))
    if rs is None:
        return False
    val = rs.get(w_tag("val")) or ""
    if hyperlink_style_id and val == hyperlink_style_id:
        return True
    return "hyperlink" in val.lower() or "超链接" in val


def clean_paragraph_runs(
    p: ET.Element,
    *,
    strip_bold_always: bool = False,
    strip_all_uniform_bold: bool = True,
    strip_fonts: bool = True,
    strip_size: bool = True,
    strip_black_color: bool = True,
    strip_color_always: bool = False,
    strip_all_uniform_color: bool = False,
    strip_superscript_color: bool = False,
    preserve_sz_value: Optional[int] = None,
    hyperlink_style_id: Optional[str] = None,
    hyperlink_style_mode: str = "template",
    color_counter: Optional[List[int]] = None,
) -> int:
    """Clean direct formatting on runs in paragraph `p` while preserving inline semantics.

    Returns number of runs modified. If `color_counter` (1-item int list) is passed,
    increments `color_counter[0]` for each non-black color stripped.
    """
    modified = 0

    # 1. Clean paragraph mark rPr (fixes mismatched auto-numbering font size, e.g. sz=28 on H1/H2)
    pPr = p.find(w_tag("pPr"))
    if pPr is not None:
        p_rPr = pPr.find(w_tag("rPr"))
        if p_rPr is not None:
            remove_children(p_rPr, ["rFonts", "b", "bCs", "i", "iCs", "sz", "szCs", "color", "shd"])
            if preserve_sz_value is not None:
                set_child_ordered(p_rPr, w_tag("sz"), RPR_ORDER, {w_tag("val"): str(preserve_sz_value)})
                set_child_ordered(p_rPr, w_tag("szCs"), RPR_ORDER, {w_tag("val"): str(preserve_sz_value)})
            if len(list(p_rPr)) == 0:
                pPr.remove(p_rPr)

    # 2. Collect text runs (direct + inside w:fldSimple) to detect uniform bold / uniform color
    direct_text_runs: List[ET.Element] = []
    non_sup_text_runs: List[ET.Element] = []
    for child in list(p):
        ln = local_name(child.tag)
        cand_runs: List[ET.Element] = []
        if ln == "r":
            cand_runs = [child]
        elif ln == "fldSimple":
            cand_runs = child.findall(w_tag("r"))
        for r in cand_runs:
            if not _is_special_run(r) and get_text(r).strip():
                direct_text_runs.append(r)
                if not _is_superscript_or_subscript(r.find(w_tag("rPr"))):
                    non_sup_text_runs.append(r)

    all_bold = False
    if direct_text_runs and strip_all_uniform_bold:
        all_bold = all(
            is_bool_on(r.find(f"{w_tag('rPr')}/{w_tag('b')}")) for r in direct_text_runs
        )

    all_uniform_color = False
    if non_sup_text_runs and strip_all_uniform_color:
        color_keys = [_run_non_black_color_key(r) for r in non_sup_text_runs]
        if color_keys[0] is not None and all(k == color_keys[0] for k in color_keys):
            all_uniform_color = True

    def _clean_normal_run(r: ET.Element) -> bool:
        if _is_special_run(r):
            return False
        rPr = r.find(w_tag("rPr"))
        if rPr is None:
            if preserve_sz_value is not None:
                rPr = ET.Element(w_tag("rPr"))
                r.insert(0, rPr)
                set_child_ordered(rPr, w_tag("sz"), RPR_ORDER, {w_tag("val"): str(preserve_sz_value)})
                set_child_ordered(rPr, w_tag("szCs"), RPR_ORDER, {w_tag("val"): str(preserve_sz_value)})
                return True
            return False

        is_sup = _is_superscript_or_subscript(rPr)
        before_len = len(list(rPr))
        had_non_black = _run_non_black_color_key(r) is not None
        if strip_fonts:
            remove_children(rPr, ["rFonts"])
        if strip_size and not is_sup:
            remove_children(rPr, ["sz", "szCs"])
        if strip_bold_always or all_bold:
            remove_children(rPr, ["b", "bCs"])

        col = rPr.find(w_tag("color"))
        if col is not None:
            if is_sup:
                if strip_superscript_color:
                    rPr.remove(col)
                    if had_non_black and color_counter is not None:
                        color_counter[0] += 1
            elif strip_color_always or all_uniform_color:
                rPr.remove(col)
                if had_non_black and color_counter is not None:
                    color_counter[0] += 1
            elif strip_black_color:
                val = (col.get(w_tag("val")) or "").lower()
                theme = col.get(w_tag("themeColor"))
                if val in ("000000", "auto") and not theme:
                    rPr.remove(col)

        # Fix stray szCs mismatch on superscripts (e.g., sz=18 with szCs=28)
        if is_sup:
            sz_el = rPr.find(w_tag("sz"))
            szcs_el = rPr.find(w_tag("szCs"))
            if sz_el is not None and szcs_el is not None:
                szcs_el.set(w_tag("val"), sz_el.get(w_tag("val")) or "18")

        if preserve_sz_value is not None and not is_sup:
            set_child_ordered(rPr, w_tag("sz"), RPR_ORDER, {w_tag("val"): str(preserve_sz_value)})
            set_child_ordered(rPr, w_tag("szCs"), RPR_ORDER, {w_tag("val"): str(preserve_sz_value)})

        if len(list(rPr)) == 0:
            r.remove(rPr)
        return len(list(rPr)) != before_len or preserve_sz_value is not None

    # 3. Clean direct runs, fldSimple runs, and hyperlinks
    for child in list(p):
        ln = local_name(child.tag)
        if ln == "r":
            if _clean_normal_run(child):
                modified += 1
        elif ln == "fldSimple":
            for r in child.findall(w_tag("r")):
                if _clean_normal_run(r):
                    modified += 1
        elif ln == "hyperlink":
            # Handle internal citation links & external URL hyperlinks carefully
            is_external = child.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id") is not None
            for r in child.findall(w_tag("r")):
                rPr = r.find(w_tag("rPr"))
                if rPr is None:
                    rPr = ET.Element(w_tag("rPr"))
                    r.insert(0, rPr)
                is_sup = _is_superscript_or_subscript(rPr)
                had_non_black = _run_non_black_color_key(r) is not None
                if is_sup:
                    # Keep superscript citation vertical alignment, fix szCs mismatch
                    sz_el = rPr.find(w_tag("sz"))
                    szcs_el = rPr.find(w_tag("szCs"))
                    if sz_el is not None and szcs_el is not None:
                        szcs_el.set(w_tag("val"), sz_el.get(w_tag("val")) or "18")
                    remove_children(rPr, ["rFonts"])
                    if strip_superscript_color:
                        remove_children(rPr, ["color", "u"])
                        if _is_hyperlink_rstyle(rPr, hyperlink_style_id):
                            remove_children(rPr, ["rStyle"])
                        if had_non_black and color_counter is not None:
                            color_counter[0] += 1
                    modified += 1
                elif not is_external:
                    # Internal anchor link (non-superscript)
                    if strip_fonts:
                        remove_children(rPr, ["rFonts"])
                    if strip_color_always or all_uniform_color:
                        remove_children(rPr, ["color"])
                        if hyperlink_style_mode == "black":
                            remove_children(rPr, ["u"])
                            if _is_hyperlink_rstyle(rPr, hyperlink_style_id):
                                remove_children(rPr, ["rStyle"])
                        if had_non_black and color_counter is not None:
                            color_counter[0] += 1
                    if len(list(rPr)) == 0:
                        r.remove(rPr)
                    modified += 1
                elif hyperlink_style_mode == "black":
                    remove_children(rPr, ["rFonts", "color", "u"])
                    if _is_hyperlink_rstyle(rPr, hyperlink_style_id):
                        remove_children(rPr, ["rStyle"])
                    if preserve_sz_value is not None:
                        set_child_ordered(rPr, w_tag("sz"), RPR_ORDER, {w_tag("val"): str(preserve_sz_value)})
                        set_child_ordered(rPr, w_tag("szCs"), RPR_ORDER, {w_tag("val"): str(preserve_sz_value)})
                    else:
                        remove_children(rPr, ["sz", "szCs"])
                    if had_non_black and color_counter is not None:
                        color_counter[0] += 1
                    if len(list(rPr)) == 0:
                        r.remove(rPr)
                    modified += 1
                elif hyperlink_style_mode == "template" and hyperlink_style_id:
                    remove_children(rPr, ["rFonts", "color", "u"])
                    set_child_ordered(rPr, w_tag("rStyle"), RPR_ORDER, {w_tag("val"): hyperlink_style_id})
                    if preserve_sz_value is not None:
                        set_child_ordered(rPr, w_tag("sz"), RPR_ORDER, {w_tag("val"): str(preserve_sz_value)})
                        set_child_ordered(rPr, w_tag("szCs"), RPR_ORDER, {w_tag("val"): str(preserve_sz_value)})
                    else:
                        remove_children(rPr, ["sz", "szCs"])
                    modified += 1

    return modified
