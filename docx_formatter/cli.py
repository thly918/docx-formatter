"""Command-line interface for docx-formatter (works with zero external dependencies)."""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import List, Optional

from .core import (
    FormatOptions,
    ROLE_LABELS,
    build_mapping_plan,
    lint_document,
    profile_template,
    rebuild_document,
)


def _cmd_profile(args: argparse.Namespace) -> int:
    prof = profile_template(args.template, name=args.name)
    if args.json:
        print(json.dumps(prof.to_dict(), ensure_ascii=False, indent=2))
        return 0
    print(f"模板名称: {prof.name} (id={prof.template_id})")
    print(f"文件路径: {prof.source_path}")
    print("模板规范摘要:")
    for note in prof.summary_notes:
        print(f"  - {note}")
    print(f"标题样式映射: {prof.heading_styles}")
    return 0


def _cmd_analyze(args: argparse.Namespace) -> int:
    prof = profile_template(args.template)
    opts = FormatOptions(
        convert_chinese_list_to_ordered=not args.no_cn_list,
        keep_landscape_sections=not args.no_landscape,
    )
    plan = build_mapping_plan(prof, args.target, opts)
    if args.json:
        payload = {
            "cover_slots": plan.cover_slots.to_dict(),
            "groups": [g.to_dict() for g in plan.groups],
        }
        print(json.dumps(payload, ensure_ascii=False, indent=2))
        return 0
    print("=== 识别到的封面信息 ===")
    cs = plan.cover_slots
    print(f"  密级: {cs.classification or '（未识别）'}")
    print(f"  主标题: {' / '.join(cs.title_lines) or '（未识别）'}")
    if cs.subtitle_meta:
        print(f"  附加信息: {' | '.join(cs.subtitle_meta)}")
    print(f"  落款单位: {cs.organization or '（未识别）'}")
    print(f"  日期: {cs.date or '（未识别）'}")
    print(f"\n=== 样式分组映射 ({len(plan.groups)} 组) ===")
    for g in plan.groups:
        print(f"  [{g.count:3d}] {g.label}  -->  {ROLE_LABELS[g.target_role]}")
        if g.samples:
            print(f"        示例: {g.samples[0]}")
    return 0


def _cmd_format(args: argparse.Namespace) -> int:
    prof = profile_template(args.template)
    opts = FormatOptions(
        use_template_cover=not args.no_cover,
        include_cover_meta_in_title_cell=not args.no_cover_meta,
        keep_landscape_sections=not args.no_landscape,
        header_policy="target" if args.keep_header else "template",
        strip_duplicate_numbering=not args.keep_dup_numbers,
        convert_chinese_list_to_ordered=not args.no_cn_list,
        table_mode="strict" if args.strict_tables else "adaptive",
        table_header_shading="preserve" if args.keep_table_shading else "template",
        caption_style_mode="keep_bold" if args.keep_bold_captions else "template",
        font_color_mode=args.font_color,
        hyperlink_style_mode="black" if args.hyperlink_black else ("preserve" if args.keep_hyperlink_color else "template"),
        bibliography_font_mode="compact_9pt" if args.compact_bib else "template",
        toc_mode=args.toc,
        refresh_toc_with_word=not args.no_toc_refresh,
    )
    plan = build_mapping_plan(prof, args.target, opts)
    out_path = args.output or str(Path(args.target).with_name(f"{Path(args.target).stem}_已格式化.docx"))
    result = rebuild_document(plan, out_path)

    if args.json:
        print(
            json.dumps(
                {
                    "output_path": result.output_path,
                    "stats": result.stats,
                    "fixes_applied": result.fixes_applied,
                    "lint_issues": [vars(i) for i in result.lint_issues],
                },
                ensure_ascii=False,
                indent=2,
            )
        )
        return 0

    print(f"格式化完成: {result.output_path}")
    print("统计:")
    for k, v in result.stats.items():
        print(f"  - {k}: {v}")
    print("自动修复:")
    for fx in result.fixes_applied:
        print(f"  * {fx}")
    print(f"质检问题: {len(result.lint_issues)} 项")
    for iss in result.lint_issues:
        print(f"  [{iss.severity.upper()}] {iss.code}: {iss.message}")
    return 0 if not any(i.severity == "error" for i in result.lint_issues) else 2


def _cmd_lint(args: argparse.Namespace) -> int:
    prof = profile_template(args.template) if args.template else None
    issues = lint_document(args.target, prof)
    if args.json:
        print(json.dumps([vars(i) for i in issues], ensure_ascii=False, indent=2))
    else:
        print(f"质检结果 ({args.target}): 共 {len(issues)} 项")
        for iss in issues:
            print(f"  [{iss.severity.upper()}] {iss.code}: {iss.message}")
    return 0 if not any(i.severity == "error" for i in issues) else 2


def _cmd_gui(_args: argparse.Namespace) -> int:
    from .ui.main_window import launch_app

    return launch_app()


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="docx-formatter",
        description="基于 Word 模板的智能格式规范化工具（支持 CLI 与 Windows 桌面端）",
    )
    sub = parser.add_subparsers(dest="command")

    p_prof = sub.add_parser("profile", help="解析并展示模板规范")
    p_prof.add_argument("template", help="模板 .docx 路径")
    p_prof.add_argument("--name", help="自定义模板名称")
    p_prof.add_argument("--json", action="store_true", help="输出 JSON")
    p_prof.set_defaults(func=_cmd_profile)

    p_ana = sub.add_parser("analyze", help="分析目标 Word 的样式分组与封面槽位")
    p_ana.add_argument("template", help="模板 .docx 路径")
    p_ana.add_argument("target", help="目标 .docx 路径")
    p_ana.add_argument("--no-cn-list", action="store_true", help="不将（一）（二）识别为有序列表")
    p_ana.add_argument("--no-landscape", action="store_true", help="不保留横向分节")
    p_ana.add_argument("--json", action="store_true", help="输出 JSON")
    p_ana.set_defaults(func=_cmd_analyze)

    p_fmt = sub.add_parser("format", help="按模板格式化目标 Word 并自动质检")
    p_fmt.add_argument("template", help="模板 .docx 路径")
    p_fmt.add_argument("target", help="目标 .docx 路径")
    p_fmt.add_argument("-o", "--output", help="输出 .docx 路径")
    p_fmt.add_argument("--no-cover", action="store_true", help="不套用模板封面")
    p_fmt.add_argument("--no-cover-meta", action="store_true", help="封面不附加项目代号/版本信息")
    p_fmt.add_argument("--no-landscape", action="store_true", help="强制全部转为竖版单节")
    p_fmt.add_argument("--keep-header", action="store_true", help="保留目标文档页眉")
    p_fmt.add_argument("--keep-dup-numbers", action="store_true", help="不剥离重复手写编号")
    p_fmt.add_argument("--no-cn-list", action="store_true", help="中文序号（一）保持正文段落")
    p_fmt.add_argument("--strict-tables", action="store_true", help="严格按模板表格字号（12pt）")
    p_fmt.add_argument("--keep-table-shading", action="store_true", help="保留原表头浅蓝底纹")
    p_fmt.add_argument("--keep-bold-captions", action="store_true", help="图题/表题保留黑体加粗 10.5pt")
    p_fmt.add_argument(
        "--font-color",
        choices=["template_all", "template_smart", "preserve"],
        default="template_all",
        help="字体颜色策略：template_all(默认全部按模板统一为黑，含上标引用) / template_smart(保留局部强调与上标色) / preserve",
    )
    p_fmt.add_argument("--hyperlink-black", action="store_true", help="外部超链接也统一为黑色无下划线")
    p_fmt.add_argument("--keep-hyperlink-color", action="store_true", help="保留原超链接颜色")
    p_fmt.add_argument("--compact-bib", action="store_true", help="参考文献使用紧凑 9pt 字号")
    p_fmt.add_argument(
        "--toc",
        choices=["rebuild", "auto_insert", "keep"],
        default="rebuild",
        help="目录处理：rebuild(默认，原文有目录时按模板重建) / auto_insert(无目录时也插入) / keep(原样保留)",
    )
    p_fmt.add_argument("--no-toc-refresh", action="store_true", help="不调用本机 Word/WPS 刷新目录页码")
    p_fmt.add_argument("--json", action="store_true", help="输出 JSON")
    p_fmt.set_defaults(func=_cmd_format)

    p_lint = sub.add_parser("lint", help="按模板规则质检任意 .docx")
    p_lint.add_argument("target", help="待检 .docx 路径")
    p_lint.add_argument("-t", "--template", help="参照模板 .docx 路径")
    p_lint.add_argument("--json", action="store_true", help="输出 JSON")
    p_lint.set_defaults(func=_cmd_lint)

    p_gui = sub.add_parser("gui", help="启动 Windows 桌面图形界面")
    p_gui.set_defaults(func=_cmd_gui)

    return parser


def main(argv: Optional[List[str]] = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    if not args.command:
        parser.print_help()
        return 0
    return args.func(args)


if __name__ == "__main__":
    sys.exit(main())
