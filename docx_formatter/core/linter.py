"""Automated post-formatting quality & OOXML integrity checker."""

from __future__ import annotations

import re
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Dict, List, Optional, Set

from .schema import LintIssue, TemplateProfile
from .template_profiler import _parse_numbering, _parse_styles
from .xml_utils import (
    MC_NS,
    WP_NS,
    extract_ns_decls,
    get_p_ind,
    get_p_num_pr,
    get_p_style,
    get_text,
    has_drawing,
    local_name,
    qn,
    r_tag,
    w_tag,
)

_DOUBLE_NUM_RE = re.compile(r"^\d+(?:\.\d+)+[\s\u3000、.]")
_NS_LEAK_RE = re.compile(r"</?ns\d+:")


def lint_document(
    docx_path: str,
    template_profile: Optional[TemplateProfile] = None,
) -> List[LintIssue]:
    """Audit a .docx file for OOXML integrity and conformance to `template_profile`."""
    path = Path(docx_path)
    issues: List[LintIssue] = []
    if not path.is_file():
        return [LintIssue("error", "FILE_MISSING", f"文件不存在: {path}")]

    with zipfile.ZipFile(path, "r") as zf:
        names = set(zf.namelist())
        doc_bytes = zf.read("word/document.xml")
        doc_text = doc_bytes.decode("utf-8", errors="replace")

        # 1. XML namespace leak & mc:Ignorable integrity
        if _NS_LEAK_RE.search(doc_text):
            issues.append(LintIssue("error", "XML_NS_LEAK", "word/document.xml 中存在未注册的 ns0/ns1 命名空间前缀", "word/document.xml"))

        doc_root = ET.fromstring(doc_bytes)
        ns_decls = extract_ns_decls(doc_bytes)
        ignorable = doc_root.get(qn(MC_NS, "Ignorable")) or ""
        missing_ign = [p for p in ignorable.split() if p and p not in ns_decls]
        if missing_ign:
            issues.append(
                LintIssue(
                    "error",
                    "MC_IGNORABLE_MISSING",
                    f"mc:Ignorable 引用了未声明的命名空间前缀: {', '.join(missing_ign)}",
                    "word/document.xml",
                )
            )

        # 2. Relationships & media target integrity
        rels_root = ET.fromstring(zf.read("word/_rels/document.xml.rels"))
        valid_rids: Set[str] = set()
        for rel in rels_root:
            rid = rel.get("Id") or ""
            valid_rids.add(rid)
            if rel.get("TargetMode") != "External":
                target = rel.get("Target") or ""
                if not target.startswith("../"):
                    zip_target = f"word/{target}" if not target.startswith("word/") else target
                    if zip_target not in names:
                        issues.append(
                            LintIssue("error", "BROKEN_REL_TARGET", f"关系 {rid} 指向缺失文件: {zip_target}", "document.xml.rels")
                        )

        rid_attrs = (r_tag("id"), r_tag("embed"), r_tag("link"))
        broken_refs = set()
        for node in doc_root.iter():
            for attr in rid_attrs:
                val = node.get(attr)
                if val and val not in valid_rids:
                    broken_refs.add(val)
        if broken_refs:
            issues.append(
                LintIssue("error", "BROKEN_RID_REF", f"正文中存在未定义的 rId 引用: {sorted(broken_refs)[:5]}", "word/document.xml")
            )

        # 3. Duplicate wp:docPr IDs
        seen_docpr: Set[str] = set()
        dup_docpr: List[str] = []
        for dp in doc_root.findall(f".//{qn(WP_NS, 'docPr')}"):
            did = dp.get("id") or ""
            if did in seen_docpr:
                dup_docpr.append(did)
            seen_docpr.add(did)
        if dup_docpr:
            issues.append(LintIssue("warning", "DUP_DOCPR_ID", f"存在重复的图片 docPr id: {dup_docpr[:5]}", "word/document.xml"))

        # 4. Content & template conformance checks
        styles, _ = _parse_styles(zf.read("word/styles.xml"))
        abstracts: Dict[str, Dict[str, dict]] = {}
        num_to_abstract: Dict[str, str] = {}
        if "word/numbering.xml" in names:
            abstracts, num_to_abstract = _parse_numbering(zf.read("word/numbering.xml"))

        body = doc_root.find(w_tag("body"))
        if body is None:
            issues.append(LintIssue("error", "MISSING_BODY", "缺少 w:body 节点"))
            return issues

        # Heading numbering indentation check
        if template_profile and template_profile.heading_numbering.get("all_flush_left"):
            hnid = template_profile.heading_numbering.get("numId")
            haid = num_to_abstract.get(hnid or "")
            if haid and haid in abstracts:
                for lvl_idx in range(6):
                    ind = abstracts[haid].get(str(lvl_idx), {}).get("ind", {})
                    left = int(ind.get("left", "0") or "0")
                    if left != 0:
                        issues.append(
                            LintIssue(
                                "warning",
                                "HEADING_NUM_INDENT",
                                f"numbering.xml 中 {lvl_idx + 1} 级标题存在缩进 left={left}（模板要求顶格）",
                                "word/numbering.xml",
                            )
                        )

        # Cover presence check
        children = [c for c in list(body) if local_name(c.tag) in ("p", "tbl")]
        if template_profile and template_profile.has_cover and template_profile.cover_type == "table":
            if not children or local_name(children[0].tag) != "tbl":
                issues.append(LintIssue("warning", "COVER_TABLE_MISSING", "首元素不是模板封面表格", "body[0]"))
            elif template_profile.cover_has_logo and not has_drawing(children[0]):
                issues.append(LintIssue("warning", "COVER_LOGO_MISSING", "封面表格中缺少模板 Logo 图片", "body[0]"))

        heading_sids = set(template_profile.heading_styles.values()) if template_profile else set()
        unstyled_tables = 0
        double_num_headings: List[str] = []
        heading_mark_sz_overrides: List[str] = []
        negative_fig_indents = 0
        sz_cs_mismatches = 0
        body_start = 1 if (children and local_name(children[0].tag) == "tbl") else 0

        for idx, ch in enumerate(children):
            tag = local_name(ch.tag)
            if tag == "tbl":
                if idx == 0 and template_profile and template_profile.cover_type == "table":
                    continue
                tblPr = ch.find(w_tag("tblPr"))
                ts = tblPr.find(w_tag("tblStyle")) if tblPr is not None else None
                if template_profile and template_profile.table_style_id:
                    if ts is None or ts.get(w_tag("val")) != template_profile.table_style_id:
                        unstyled_tables += 1
                for rPr in ch.findall(f".//{w_tag('r')}/{w_tag('rPr')}"):
                    sz = rPr.find(w_tag("sz"))
                    szcs = rPr.find(w_tag("szCs"))
                    if sz is not None and szcs is not None and sz.get(w_tag("val")) != szcs.get(w_tag("val")):
                        sz_cs_mismatches += 1
                continue

            if idx < body_start:
                continue

            sid = get_p_style(ch)
            txt = get_text(ch).strip()
            pPr = ch.find(w_tag("pPr"))
            if sid in heading_sids:
                np = get_p_num_pr(ch)
                is_suppressed = (np is not None and np[0] == "0")
                if not is_suppressed and _DOUBLE_NUM_RE.match(txt):
                    double_num_headings.append(txt[:40])
                if pPr is not None:
                    prpr = pPr.find(w_tag("rPr"))
                    if prpr is not None and prpr.find(w_tag("sz")) is not None:
                        heading_mark_sz_overrides.append(txt[:30])

            if has_drawing(ch):
                ind = get_p_ind(ch)
                for k in ("left", "leftChars"):
                    v = ind.get(k)
                    if v and v.startswith("-"):
                        negative_fig_indents += 1
                        break

        if double_num_headings:
            issues.append(
                LintIssue(
                    "warning",
                    "DOUBLE_HEADING_NUMBER",
                    f"检测到 {len(double_num_headings)} 处疑似双重编号标题: {double_num_headings[:3]}",
                    "headings",
                )
            )
        if heading_mark_sz_overrides:
            issues.append(
                LintIssue(
                    "warning",
                    "HEADING_MARK_SZ_OVERRIDE",
                    f"检测到 {len(heading_mark_sz_overrides)} 处标题段落标记残留字号覆写（会导致自动编号偏小）: {heading_mark_sz_overrides[:3]}",
                    "headings",
                )
            )
        if unstyled_tables:
            issues.append(
                LintIssue(
                    "warning",
                    "UNSTYLED_TABLES",
                    f"有 {unstyled_tables} 个表格未套用模板表格样式",
                    "tables",
                )
            )
        if negative_fig_indents:
            issues.append(
                LintIssue(
                    "warning",
                    "NEGATIVE_FIGURE_INDENT",
                    f"有 {negative_fig_indents} 处图片段落存在异常负缩进",
                    "figures",
                )
            )
        if sz_cs_mismatches:
            issues.append(
                LintIssue(
                    "info",
                    "TABLE_SZ_CS_MISMATCH",
                    f"表格中存在 {sz_cs_mismatches} 处 sz/szCs 字号不一致",
                    "tables",
                )
            )

    return issues
