"""Canonical intermediate representation (IR), template profile, and mapping models."""

from __future__ import annotations

from dataclasses import asdict, dataclass, field
from enum import Enum
from typing import Any, Dict, List, Optional


class Role(str, Enum):
    """Canonical semantic roles decoupling target styles from template styles."""

    COVER = "cover"
    HEADING_1 = "heading_1"
    HEADING_2 = "heading_2"
    HEADING_3 = "heading_3"
    HEADING_4 = "heading_4"
    HEADING_5 = "heading_5"
    HEADING_6 = "heading_6"
    UNNUMBERED_HEADING_1 = "unnumbered_heading_1"
    UNNUMBERED_HEADING_2 = "unnumbered_heading_2"
    BODY = "body"
    LIST_ORDERED_1 = "list_ordered_1"
    LIST_ORDERED_2 = "list_ordered_2"
    LIST_ORDERED_3 = "list_ordered_3"
    LIST_UNORDERED_1 = "list_unordered_1"
    LIST_UNORDERED_2 = "list_unordered_2"
    LIST_UNORDERED_3 = "list_unordered_3"
    FIGURE = "figure"
    IMAGE_CAPTION = "image_caption"
    TABLE = "table"
    TABLE_CAPTION = "table_caption"
    TABLE_NOTE = "table_note"
    BLOCK_QUOTE = "block_quote"
    CODE_BLOCK = "code_block"
    BIBLIOGRAPHY = "bibliography"
    TOC_TITLE = "toc_title"
    TOC_ENTRY = "toc_entry"
    SECTION_BREAK = "section_break"
    EMPTY_REMOVE = "empty_remove"
    KEEP_ORIGINAL = "keep_original"


ROLE_LABELS: Dict[Role, str] = {
    Role.COVER: "封面内容（填入模板封面）",
    Role.HEADING_1: "一级标题（自动编号）",
    Role.HEADING_2: "二级标题（自动编号）",
    Role.HEADING_3: "三级标题（自动编号）",
    Role.HEADING_4: "四级标题（自动编号）",
    Role.HEADING_5: "五级标题（自动编号）",
    Role.HEADING_6: "六级标题（自动编号）",
    Role.UNNUMBERED_HEADING_1: "一级标题（不编号，如附录）",
    Role.UNNUMBERED_HEADING_2: "二级标题（不编号，如附录A）",
    Role.BODY: "正文段落",
    Role.LIST_ORDERED_1: "有序列表 · 1级",
    Role.LIST_ORDERED_2: "有序列表 · 2级",
    Role.LIST_ORDERED_3: "有序列表 · 3级",
    Role.LIST_UNORDERED_1: "无序列表 · 1级",
    Role.LIST_UNORDERED_2: "无序列表 · 2级",
    Role.LIST_UNORDERED_3: "无序列表 · 3级",
    Role.FIGURE: "图片段落",
    Role.IMAGE_CAPTION: "图题（图注）",
    Role.TABLE: "正文表格",
    Role.TABLE_CAPTION: "表题（表注）",
    Role.TABLE_NOTE: "表注 / 注释",
    Role.BLOCK_QUOTE: "引述块",
    Role.CODE_BLOCK: "代码块",
    Role.BIBLIOGRAPHY: "参考文献条目",
    Role.TOC_TITLE: "目录标题（「目 录」，不编号、不进目录）",
    Role.TOC_ENTRY: "目录条目（按模板重建自动目录）",
    Role.SECTION_BREAK: "分节符（保留横竖版切换）",
    Role.EMPTY_REMOVE: "多余空段（移除）",
    Role.KEEP_ORIGINAL: "保持原样",
}


@dataclass
class CoverSlots:
    """Structured cover metadata extracted from target doc for template cover injection."""

    classification: str = ""
    title_lines: List[str] = field(default_factory=list)
    subtitle_meta: List[str] = field(default_factory=list)
    organization: str = ""
    date: str = ""
    raw_paragraphs: List[str] = field(default_factory=list)
    detected_end_index: int = -1

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)

    @classmethod
    def from_dict(cls, data: Dict[str, Any]) -> "CoverSlots":
        return cls(**{k: v for k, v in data.items() if k in cls.__dataclass_fields__})


@dataclass
class TemplateProfile:
    """Parsed specification of a reference .docx template."""

    template_id: str
    name: str
    source_path: str
    created_at: str = ""
    has_cover: bool = False
    cover_type: str = "none"
    cover_end_body_index: int = -1
    cover_has_logo: bool = False
    cover_slots_preview: Dict[str, Any] = field(default_factory=dict)
    page_setup: Dict[str, Any] = field(default_factory=dict)
    heading_styles: Dict[int, str] = field(default_factory=dict)
    heading_numbering: Dict[str, Any] = field(default_factory=dict)
    normal_style_id: str = "Normal"
    first_paragraph_style_id: Optional[str] = None
    body_style_id: Optional[str] = None
    ordered_list_num_id: Optional[str] = None
    ordered_list_abstract_id: Optional[str] = None
    unordered_list_num_id: Optional[str] = None
    unordered_list_abstract_id: Optional[str] = None
    list_second_line_flush: Dict[str, Any] = field(default_factory=dict)
    table_style_id: Optional[str] = None
    table_cell_style_id: Optional[str] = None
    table_font_sz_half_pt: int = 24
    figure_style_id: Optional[str] = None
    captioned_figure_style_id: Optional[str] = None
    image_caption_style_id: Optional[str] = None
    table_caption_style_id: Optional[str] = None
    bibliography_style_id: Optional[str] = None
    blockquote_style_id: Optional[str] = None
    code_block_style_id: Optional[str] = None
    inline_code_style_id: Optional[str] = None
    hyperlink_style_id: Optional[str] = None
    footer_style_id: Optional[str] = None
    header_style_id: Optional[str] = None
    all_styles: Dict[str, Dict[str, Any]] = field(default_factory=dict)
    summary_notes: List[str] = field(default_factory=list)

    def to_dict(self) -> Dict[str, Any]:
        d = asdict(self)
        d["heading_styles"] = {str(k): v for k, v in self.heading_styles.items()}
        return d

    @classmethod
    def from_dict(cls, data: Dict[str, Any]) -> "TemplateProfile":
        d = dict(data)
        if "heading_styles" in d and isinstance(d["heading_styles"], dict):
            d["heading_styles"] = {int(k): v for k, v in d["heading_styles"].items()}
        return cls(**{k: v for k, v in d.items() if k in cls.__dataclass_fields__})


@dataclass
class ElementInfo:
    """Analyzed top-level body element (paragraph or table) in target document."""

    body_index: int
    tag: str
    orig_style_id: Optional[str]
    orig_style_name: Optional[str]
    text: str
    detected_role: Role
    confidence: float
    reason: str
    group_id: str
    features: Dict[str, Any] = field(default_factory=dict)


@dataclass
class StyleGroup:
    """Cluster of target elements sharing structural/style characteristics."""

    group_id: str
    label: str
    suggested_role: Role
    target_role: Role
    count: int
    element_indices: List[int] = field(default_factory=list)
    samples: List[str] = field(default_factory=list)
    notes: str = ""

    def to_dict(self) -> Dict[str, Any]:
        return {
            "group_id": self.group_id,
            "label": self.label,
            "suggested_role": self.suggested_role.value,
            "target_role": self.target_role.value,
            "count": self.count,
            "element_indices": self.element_indices,
            "samples": self.samples,
            "notes": self.notes,
        }


@dataclass
class FormatOptions:
    """User-configurable policies for resolving template vs target conflicts."""

    use_template_cover: bool = True
    include_cover_meta_in_title_cell: bool = True
    keep_landscape_sections: bool = True
    header_policy: str = "template"
    strip_duplicate_numbering: bool = True
    convert_chinese_list_to_ordered: bool = True
    table_mode: str = "adaptive"
    table_header_shading: str = "template"
    caption_style_mode: str = "template"
    font_color_mode: str = "template_all"
    remove_redundant_empty_paragraphs: bool = True
    hyperlink_style_mode: str = "template"
    bibliography_font_mode: str = "template"
    # 目录处理：rebuild=原文有目录时按模板重建；auto_insert=原文无目录时也自动插入；keep=原样保留
    toc_mode: str = "rebuild"
    # 生成后若本机装有 Word/WPS，则在后台静默刷新目录页码（不弹窗）
    refresh_toc_with_word: bool = True

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)

    @classmethod
    def from_dict(cls, data: Dict[str, Any]) -> "FormatOptions":
        return cls(**{k: v for k, v in data.items() if k in cls.__dataclass_fields__})


@dataclass
class MappingPlan:
    """Complete editable plan driving template-first reconstruction."""

    template_profile: TemplateProfile
    target_path: str
    cover_slots: CoverSlots
    elements: List[ElementInfo]
    groups: List[StyleGroup]
    element_overrides: Dict[int, Role] = field(default_factory=dict)
    options: FormatOptions = field(default_factory=FormatOptions)

    def resolve_role(self, body_index: int) -> Role:
        if body_index in self.element_overrides:
            return self.element_overrides[body_index]
        group_map = {g.group_id: g.target_role for g in self.groups}
        for el in self.elements:
            if el.body_index == body_index:
                return group_map.get(el.group_id, el.detected_role)
        return Role.KEEP_ORIGINAL

    def set_group_role(self, group_id: str, new_role: Role) -> None:
        for g in self.groups:
            if g.group_id == group_id:
                g.target_role = new_role
                return

    def set_element_override(self, body_index: int, new_role: Optional[Role]) -> None:
        if new_role is None:
            self.element_overrides.pop(body_index, None)
        else:
            self.element_overrides[body_index] = new_role


@dataclass
class LintIssue:
    severity: str
    code: str
    message: str
    location: str = ""


@dataclass
class FormatResult:
    output_path: str
    stats: Dict[str, int] = field(default_factory=dict)
    fixes_applied: List[str] = field(default_factory=list)
    lint_issues: List[LintIssue] = field(default_factory=list)
