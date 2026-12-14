"""Zero-dependency OOXML core engine for template-based Word formatting."""

from .schema import (
    CoverSlots,
    ElementInfo,
    FormatOptions,
    FormatResult,
    LintIssue,
    MappingPlan,
    Role,
    ROLE_LABELS,
    StyleGroup,
    TemplateProfile,
)
from .template_profiler import profile_template
from .doc_analyzer import analyze_document
from .style_mapper import build_mapping_plan
from .ooxml_rebuilder import rebuild_document
from .linter import lint_document
from .template_store import TemplateStore

__all__ = [
    "CoverSlots",
    "ElementInfo",
    "FormatOptions",
    "FormatResult",
    "LintIssue",
    "MappingPlan",
    "Role",
    "ROLE_LABELS",
    "StyleGroup",
    "TemplateProfile",
    "TemplateStore",
    "analyze_document",
    "build_mapping_plan",
    "lint_document",
    "profile_template",
    "rebuild_document",
]
