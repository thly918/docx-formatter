"""Cluster analyzed elements into human-friendly StyleGroups and build MappingPlan."""

from __future__ import annotations

from collections import OrderedDict
from typing import Dict, List, Optional

from .doc_analyzer import analyze_document
from .schema import (
    ElementInfo,
    FormatOptions,
    MappingPlan,
    Role,
    StyleGroup,
    TemplateProfile,
)

_GROUP_DISPLAY_NAMES: Dict[str, str] = {
    "cover": "文档首页 / 封面区域",
    "section_break": "分节符（含横向宽表分节）",
    "empty_para": "多余空白段落",
    "body:normal_indented": "无样式 · 首行缩进正文段落",
    "body:unindented_or_alt_sz": "无样式 · 缺缩进/异字号正文导语（如表前说明）",
    "heuristic:table_caption": "无样式 · 表题（表 X-X）",
    "heuristic:image_caption": "无样式 · 图题（图 X-X）",
    "heuristic:table_note": "无样式 · 表注 / 说明（注：…）",
    "heuristic:bibliography": "无样式 · 参考文献条目（[1]…）",
    "heuristic:unnumbered_h1": "无样式 · 独立大章标题（如附录）",
    "heuristic:unnumbered_h2": "无样式 · 附录子标题（如附录 A/B）",
    "heuristic:manual_list_cn_paren": "手动中文序号列表（（一）、（二）…）",
    "heuristic:manual_list_arabic_paren": "手动数字括号列表（(1)、(2)…）",
    "heuristic:manual_list_arabic_dot": "手动数字列表（1.、2.…）",
    "heuristic:manual_list_bullet": "手动项目符号列表（• / -）",
    "toc:title": "目录标题（目 录）",
    "toc:entries": "目录条目（Word 目录域 / 目录样式）",
    "field_boundary": "域起止标记段落（保留以免域代码外露）",
    "tbl_normal": "无样式 · 常规正文表格（≤5列）",
    "tbl_wide": "无样式 · 多列宽表（≥6列）",
}


def _describe_group(gid: str, items: List[ElementInfo]) -> str:
    if gid in _GROUP_DISPLAY_NAMES:
        return _GROUP_DISPLAY_NAMES[gid]
    first = items[0]
    if gid.startswith("style:"):
        sid = gid.split(":", 1)[1]
        sname = first.orig_style_name or sid
        return f"原样式 \"{sid}\"（{sname}）"
    if gid.startswith("figure:"):
        sid = gid.split(":", 1)[1]
        return f"嵌入图片段落（原样式：{sid}）"
    if gid.startswith("tbl_style:"):
        sid = gid.split(":", 1)[1]
        return f"表格（原样式：{sid}）"
    if gid.startswith("num_ord_lvl"):
        lvl = gid[-1]
        return f"Word 自动有序列表 · {lvl}级"
    if gid.startswith("num_unord_lvl"):
        lvl = gid[-1]
        return f"Word 自动无序列表 · {lvl}级"
    if gid.startswith("heuristic:pseudo_h"):
        lvl = gid[-1]
        return f"无样式 · 疑似 {lvl} 级标题"
    return gid


def _group_notes(gid: str, items: List[ElementInfo], profile: TemplateProfile) -> str:
    role = items[0].detected_role
    if role in (Role.HEADING_1, Role.HEADING_2, Role.HEADING_3, Role.HEADING_4, Role.HEADING_5, Role.HEADING_6):
        lvl = int(role.value.split("_")[1])
        tsid = profile.heading_styles.get(lvl, "未找到")
        extra = "将自动套用模板编号并清理缩进/字号覆写"
        return f"模板样式={tsid}；{extra}"
    if role == Role.BODY:
        return f"将套用模板正文样式 {profile.body_style_id}（统一首行缩进、字号与段距）"
    if role in (Role.LIST_ORDERED_1, Role.LIST_ORDERED_2, Role.LIST_ORDERED_3):
        flush = profile.list_second_line_flush.get("ordered", {}).get("second_line_flush")
        return f"将套用模板有序列表 numId={profile.ordered_list_num_id}（{'第二行顶格' if flush else '模板缩进'}）"
    if role in (Role.LIST_UNORDERED_1, Role.LIST_UNORDERED_2, Role.LIST_UNORDERED_3):
        flush = profile.list_second_line_flush.get("unordered", {}).get("second_line_flush")
        return f"将套用模板无序列表 numId={profile.unordered_list_num_id}（{'第二行顶格' if flush else '模板缩进'}）"
    if role == Role.TABLE:
        return f"将套用模板表格样式 {profile.table_style_id}，统一框线与表头"
    if role == Role.COVER:
        return "将抽取密级/标题/单位/日期填入模板封面" if profile.has_cover else "模板无封面，保留原文"
    if role == Role.BIBLIOGRAPHY:
        return f"将套用模板参考文献样式 {profile.bibliography_style_id} 并保留所有引用书签"
    if role in (Role.TOC_TITLE, Role.TOC_ENTRY):
        return "旧目录将被删除，按模板目录样式（目录 1–3 级）重建自动目录"
    return items[0].reason


def build_mapping_plan(
    template_profile: TemplateProfile,
    target_path: str,
    options: Optional[FormatOptions] = None,
) -> MappingPlan:
    """Analyze `target_path` and produce a grouped, user-editable MappingPlan."""
    opts = options or FormatOptions()
    elements, cover_slots, _ = analyze_document(target_path, opts)

    buckets: "OrderedDict[str, List[ElementInfo]]" = OrderedDict()
    for el in elements:
        buckets.setdefault(el.group_id, []).append(el)

    groups: List[StyleGroup] = []
    for gid, items in buckets.items():
        suggested = items[0].detected_role
        samples = []
        for it in items:
            t = it.text.strip()
            if t and t not in samples:
                samples.append(t[:70] + ("…" if len(t) > 70 else ""))
            if len(samples) >= 4:
                break
        groups.append(
            StyleGroup(
                group_id=gid,
                label=_describe_group(gid, items),
                suggested_role=suggested,
                target_role=suggested,
                count=len(items),
                element_indices=[it.body_index for it in items],
                samples=samples,
                notes=_group_notes(gid, items, template_profile),
            )
        )

    return MappingPlan(
        template_profile=template_profile,
        target_path=target_path,
        cover_slots=cover_slots,
        elements=elements,
        groups=groups,
        options=opts,
    )
