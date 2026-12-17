"""Main Windows Desktop application window for DOCX Template Formatter."""

from __future__ import annotations

import sys
from pathlib import Path
from typing import List, Optional

from ..core.ooxml_rebuilder import rebuild_document
from ..core.schema import FormatOptions, FormatResult, MappingPlan, TemplateProfile
from ..core.style_mapper import build_mapping_plan
from ..core.template_store import TemplateStore


_APP_STYLESHEET = """
QMainWindow { background-color: #F5F7FA; }
QGroupBox {
    font-weight: 600;
    border: 1px solid #D5DCE4;
    border-radius: 6px;
    margin-top: 10px;
    padding: 10px 8px 8px 8px;
    background-color: #FFFFFF;
}
QGroupBox::title {
    subcontrol-origin: margin;
    left: 10px;
    padding: 0 6px;
    color: #1F4E79;
}
QPushButton {
    padding: 6px 14px;
    border: 1px solid #C5D0DC;
    border-radius: 4px;
    background-color: #FFFFFF;
}
QPushButton:hover { background-color: #EEF4FA; border-color: #1F4E79; }
QPushButton:disabled { color: #99A3AD; background-color: #F2F4F7; }
QPushButton#PrimaryBtn {
    background-color: #1F4E79;
    color: #FFFFFF;
    border: none;
    font-weight: 600;
    padding: 8px 18px;
}
QPushButton#PrimaryBtn:hover { background-color: #173C5E; }
QPushButton#PrimaryBtn:disabled { background-color: #9BB0C5; }
QListWidget, QTableWidget, QLineEdit, QPlainTextEdit, QComboBox {
    border: 1px solid #CBD5E1;
    border-radius: 4px;
    background-color: #FFFFFF;
}
QTabWidget::pane {
    border: 1px solid #D5DCE4;
    border-radius: 6px;
    background-color: #FFFFFF;
    padding: 8px;
}
QTabBar::tab {
    padding: 8px 18px;
    margin-right: 4px;
    border: 1px solid #D5DCE4;
    border-bottom: none;
    border-top-left-radius: 6px;
    border-top-right-radius: 6px;
    background-color: #EBF0F5;
}
QTabBar::tab:selected {
    background-color: #FFFFFF;
    color: #1F4E79;
    font-weight: 600;
}
"""


def _default_output_path(source_path: str) -> str:
    source = Path(source_path)
    return str(source.with_name(f"{source.stem}-已按模板格式化.docx"))


def launch_app(store_dir: Optional[str] = None) -> int:
    """Initialize Qt6 and show the main desktop window."""
    try:
        from PySide6.QtCore import Qt, QThread, Signal, Slot
        from PySide6.QtGui import QDragEnterEvent, QDropEvent, QFont
        from PySide6.QtWidgets import (
            QApplication,
            QCheckBox,
            QComboBox,
            QFileDialog,
            QFormLayout,
            QFrame,
            QGroupBox,
            QHBoxLayout,
            QLabel,
            QLineEdit,
            QListWidget,
            QListWidgetItem,
            QMainWindow,
            QMessageBox,
            QPlainTextEdit,
            QPushButton,
            QSplitter,
            QTabWidget,
            QVBoxLayout,
            QWidget,
        )
    except ImportError:
        print(
            "[错误] 未安装 PySide6，无法启动桌面界面。\n"
            "请先执行：pip install -r requirements.txt\n"
            "或使用零依赖命令行模式：python -m docx_formatter --help",
            file=sys.stderr,
        )
        return 1

    from .mapping_panel import MappingPanel
    from .preview_panel import PreviewPanel

    class _AnalyzeWorker(QThread):
        completed = Signal(object, str)

        def __init__(self, profile: TemplateProfile, target_path: str, options: FormatOptions) -> None:
            super().__init__()
            self.profile = profile
            self.target_path = target_path
            self.options = options

        def run(self) -> None:
            try:
                plan = build_mapping_plan(self.profile, self.target_path, self.options)
                self.completed.emit(plan, "")
            except Exception as exc:
                self.completed.emit(None, str(exc))

    class _RebuildWorker(QThread):
        finished = Signal(object, str)

        def __init__(self, plan: MappingPlan, output_path: str) -> None:
            super().__init__()
            self.plan = plan
            self.output_path = output_path

        def run(self) -> None:
            try:
                result = rebuild_document(self.plan, self.output_path)
                self.finished.emit(result, "")
            except Exception as exc:
                self.finished.emit(None, str(exc))

    class _DropZoneLabel(QLabel):
        file_dropped = Signal(str)

        def __init__(self, text: str, parent: Optional[QWidget] = None) -> None:
            super().__init__(text, parent)
            self.setAcceptDrops(True)
            self.setAlignment(Qt.AlignmentFlag.AlignCenter)
            self.setStyleSheet(
                "border: 2px dashed #94A3B8; border-radius: 6px; padding: 12px; "
                "color: #475569; background-color: #F8FAFC;"
            )

        def dragEnterEvent(self, event: QDragEnterEvent) -> None:
            if event.mimeData().hasUrls():
                for url in event.mimeData().urls():
                    if url.toLocalFile().lower().endswith(".docx"):
                        event.acceptProposedAction()
                        return
            event.ignore()

        def dropEvent(self, event: QDropEvent) -> None:
            for url in event.mimeData().urls():
                fpath = url.toLocalFile()
                if fpath.lower().endswith(".docx"):
                    self.file_dropped.emit(fpath)
                    return

    class MainWindow(QMainWindow):
        def __init__(self) -> None:
            super().__init__()
            self.setWindowTitle("Word 模板智能格式化工具 (DOCX Formatter MVP)")
            self.resize(1340, 840)
            self.store = TemplateStore(store_dir)
            self._templates: List[TemplateProfile] = []
            self._active_template: Optional[TemplateProfile] = None
            self._target_path: str = ""
            self._analyze_worker: Optional[_AnalyzeWorker] = None
            self._rebuild_worker: Optional[_RebuildWorker] = None
            self._build_ui()
            self._refresh_templates()

        def _build_ui(self) -> None:
            central = QWidget()
            self.setCentralWidget(central)
            main_layout = QHBoxLayout(central)
            main_layout.setContentsMargins(10, 10, 10, 10)
            main_layout.setSpacing(10)

            outer_split = QSplitter(Qt.Orientation.Horizontal)
            main_layout.addWidget(outer_split)

            # === Left Sidebar: Template Library ===
            sidebar = QFrame()
            sidebar.setMinimumWidth(270)
            sidebar.setMaximumWidth(360)
            sb_layout = QVBoxLayout(sidebar)
            sb_layout.setContentsMargins(0, 0, 0, 0)
            sb_layout.setSpacing(8)

            lib_box = QGroupBox("模板库（上传一次，长期复用）")
            lib_layout = QVBoxLayout(lib_box)

            self.tpl_drop = _DropZoneLabel("拖拽模板 .docx 到此处\n或点击下方按钮上传")
            self.tpl_drop.file_dropped.connect(self._upload_template_path)
            lib_layout.addWidget(self.tpl_drop)

            tpl_btns = QHBoxLayout()
            self.btn_add_tpl = QPushButton("上传模板")
            self.btn_add_tpl.setObjectName("PrimaryBtn")
            self.btn_add_tpl.clicked.connect(self._browse_upload_template)
            tpl_btns.addWidget(self.btn_add_tpl)

            self.btn_del_tpl = QPushButton("删除")
            self.btn_del_tpl.setEnabled(False)
            self.btn_del_tpl.clicked.connect(self._delete_selected_template)
            tpl_btns.addWidget(self.btn_del_tpl)
            lib_layout.addLayout(tpl_btns)

            self.list_templates = QListWidget()
            self.list_templates.currentRowChanged.connect(self._on_template_selected)
            lib_layout.addWidget(self.list_templates, 1)
            sb_layout.addWidget(lib_box, 1)

            summary_box = QGroupBox("当前模板规范摘要")
            sum_layout = QVBoxLayout(summary_box)
            self.txt_tpl_summary = QPlainTextEdit()
            self.txt_tpl_summary.setReadOnly(True)
            self.txt_tpl_summary.setMaximumHeight(220)
            self.txt_tpl_summary.setPlaceholderText("请选择或上传一个 .docx 模板...")
            sum_layout.addWidget(self.txt_tpl_summary)
            sb_layout.addWidget(summary_box)

            outer_split.addWidget(sidebar)

            # === Right Area: 3-Step Workflow Tabs ===
            self.tabs = QTabWidget()
            outer_split.addWidget(self.tabs)
            outer_split.setSizes([290, 1020])

            self.tabs.addTab(self._build_step1_tab(), "1. 模板规则与策略")
            self.tabs.addTab(self._build_step2_tab(), "2. 目标文档与样式映射")
            self.tabs.addTab(self._build_step3_tab(), "3. 质检报告与预览导出")

            self.statusBar().showMessage("就绪 — 请先上传/选择模板，再导入目标 Word 文档。")

        def _build_step1_tab(self) -> QWidget:
            page = QWidget()
            layout = QVBoxLayout(page)
            layout.setSpacing(10)

            info_box = QGroupBox("模板解析详情")
            info_layout = QVBoxLayout(info_box)
            self.txt_tpl_detail = QPlainTextEdit()
            self.txt_tpl_detail.setReadOnly(True)
            self.txt_tpl_detail.setPlaceholderText("上传或选择左侧模板后，此处展示标题、编号、正文、列表、表格及页眉页脚规范。")
            info_layout.addWidget(self.txt_tpl_detail)
            layout.addWidget(info_box, 1)

            opt_box = QGroupBox("格式化策略开关（解决模板与目标文档冲突）")
            opt_layout = QHBoxLayout(opt_box)

            col1 = QVBoxLayout()
            self.chk_cover = QCheckBox("套用模板首页封面（保留模板 Logo 与固定行高表格）")
            self.chk_cover.setChecked(True)
            col1.addWidget(self.chk_cover)

            self.chk_cover_meta = QCheckBox("在封面主标题下方保留项目代号/版本号等附加信息")
            self.chk_cover_meta.setChecked(True)
            col1.addWidget(self.chk_cover_meta)

            self.chk_landscape = QCheckBox("保留目标文档的横向宽表分节（自动继承模板页脚）")
            self.chk_landscape.setChecked(True)
            col1.addWidget(self.chk_landscape)

            self.chk_strip_dup = QCheckBox("自动剥离重复手写编号（如 4.1.3 / （一））")
            self.chk_strip_dup.setChecked(True)
            col1.addWidget(self.chk_strip_dup)

            self.chk_cn_list = QCheckBox("将连续中文序号（（一）、（二）…）转为模板自动有序列表")
            self.chk_cn_list.setChecked(True)
            col1.addWidget(self.chk_cn_list)

            self.chk_remove_empty = QCheckBox("清理正文中多余的空白段落")
            self.chk_remove_empty.setChecked(True)
            col1.addWidget(self.chk_remove_empty)

            self.chk_toc_refresh = QCheckBox("生成后调用本机 Word/WPS 后台刷新目录页码（不弹窗）")
            self.chk_toc_refresh.setChecked(True)
            col1.addWidget(self.chk_toc_refresh)
            opt_layout.addLayout(col1, 1)

            col2 = QFormLayout()
            self.cmb_header = QComboBox()
            self.cmb_header.addItem("按模板规范（模板无页眉则移除）", "template")
            self.cmb_header.addItem("保留目标文档原有页眉", "target")
            col2.addRow("页眉策略：", self.cmb_header)

            self.cmb_table_mode = QComboBox()
            self.cmb_table_mode.addItem("自适应（推荐：多列宽表自动缩小字号防溢出）", "adaptive")
            self.cmb_table_mode.addItem("严格模式（全部表格统一使用模板字号）", "strict")
            col2.addRow("表格字号：", self.cmb_table_mode)

            self.cmb_table_shd = QComboBox()
            self.cmb_table_shd.addItem("按模板样式（移除手动浅蓝底纹）", "template")
            self.cmb_table_shd.addItem("保留目标文档表头底纹", "preserve")
            col2.addRow("表头底纹：", self.cmb_table_shd)

            self.cmb_caption = QComboBox()
            self.cmb_caption.addItem("按模板题注样式（居中、不加粗）", "template")
            self.cmb_caption.addItem("保留黑体加粗 10.5pt", "keep_bold")
            col2.addRow("图/表题注：", self.cmb_caption)

            self.cmb_font_color = QComboBox()
            self.cmb_font_color.addItem("全部按模板统一为黑色（含表题/标题/上标引用）", "template_all")
            self.cmb_font_color.addItem("按模板统一（保留正文局部强调与上标引用色）", "template_smart")
            self.cmb_font_color.addItem("保留原稿非黑色文字颜色", "preserve")
            col2.addRow("字体颜色：", self.cmb_font_color)

            self.cmb_bib = QComboBox()
            self.cmb_bib.addItem("按模板参考文献字号（12pt）", "template")
            self.cmb_bib.addItem("紧凑五号半 / 小五（9pt）", "compact_9pt")
            col2.addRow("参考文献：", self.cmb_bib)

            self.cmb_link = QComboBox()
            self.cmb_link.addItem("套用模板超链接样式", "template")
            self.cmb_link.addItem("统一为黑色（不标蓝、无下划线）", "black")
            self.cmb_link.addItem("保留目标文档原超链接颜色", "preserve")
            col2.addRow("超链接样式：", self.cmb_link)

            self.cmb_toc = QComboBox()
            self.cmb_toc.addItem("原文有目录时按模板重建（推荐）", "rebuild")
            self.cmb_toc.addItem("原文无目录时也自动插入目录", "auto_insert")
            self.cmb_toc.addItem("目录保持原样不处理", "keep")
            col2.addRow("目录处理：", self.cmb_toc)
            opt_layout.addLayout(col2, 1)

            layout.addWidget(opt_box)

            foot = QHBoxLayout()
            foot.addStretch(1)
            btn_next = QPushButton("下一步：导入目标 Word 文档 →")
            btn_next.setObjectName("PrimaryBtn")
            btn_next.clicked.connect(lambda: self.tabs.setCurrentIndex(1))
            foot.addWidget(btn_next)
            layout.addLayout(foot)
            return page

        def _build_step2_tab(self) -> QWidget:
            page = QWidget()
            layout = QVBoxLayout(page)
            layout.setSpacing(8)

            pick_box = QGroupBox("选择或拖入待格式化的目标 Word 文档")
            pick_layout = QVBoxLayout(pick_box)

            self.target_drop = _DropZoneLabel("拖拽目标 .docx 文档到此处自动识别样式结构")
            self.target_drop.file_dropped.connect(self._load_target_doc)
            pick_layout.addWidget(self.target_drop)

            row = QHBoxLayout()
            self.edit_target_path = QLineEdit()
            self.edit_target_path.setReadOnly(True)
            self.edit_target_path.setPlaceholderText("尚未选择目标 .docx 文件...")
            row.addWidget(self.edit_target_path, 1)

            btn_browse_tgt = QPushButton("选择目标文档...")
            btn_browse_tgt.clicked.connect(self._browse_target_doc)
            row.addWidget(btn_browse_tgt)

            self.btn_reanalyze = QPushButton("按当前策略重新识别")
            self.btn_reanalyze.setEnabled(False)
            self.btn_reanalyze.clicked.connect(self._reanalyze_target_doc)
            row.addWidget(self.btn_reanalyze)
            pick_layout.addLayout(row)
            layout.addWidget(pick_box)

            self.mapping_panel = MappingPanel()
            layout.addWidget(self.mapping_panel, 1)

            out_row = QHBoxLayout()
            out_row.addWidget(QLabel("输出文件："))
            self.edit_output_path = QLineEdit()
            self.edit_output_path.setPlaceholderText("选择目标文档后自动生成默认输出路径...")
            out_row.addWidget(self.edit_output_path, 1)

            btn_browse_out = QPushButton("浏览...")
            btn_browse_out.clicked.connect(self._browse_output_path)
            out_row.addWidget(btn_browse_out)

            self.btn_generate = QPushButton("开始格式化并自动质检 →")
            self.btn_generate.setObjectName("PrimaryBtn")
            self.btn_generate.setEnabled(False)
            self.btn_generate.clicked.connect(self._run_rebuild)
            out_row.addWidget(self.btn_generate)
            layout.addLayout(out_row)
            return page

        def _build_step3_tab(self) -> QWidget:
            page = QWidget()
            layout = QVBoxLayout(page)
            self.preview_panel = PreviewPanel()
            layout.addWidget(self.preview_panel, 1)
            return page

        def _collect_options(self) -> FormatOptions:
            return FormatOptions(
                use_template_cover=self.chk_cover.isChecked(),
                include_cover_meta_in_title_cell=self.chk_cover_meta.isChecked(),
                keep_landscape_sections=self.chk_landscape.isChecked(),
                header_policy=str(self.cmb_header.currentData()),
                strip_duplicate_numbering=self.chk_strip_dup.isChecked(),
                convert_chinese_list_to_ordered=self.chk_cn_list.isChecked(),
                table_mode=str(self.cmb_table_mode.currentData()),
                table_header_shading=str(self.cmb_table_shd.currentData()),
                caption_style_mode=str(self.cmb_caption.currentData()),
                font_color_mode=str(self.cmb_font_color.currentData()),
                remove_redundant_empty_paragraphs=self.chk_remove_empty.isChecked(),
                hyperlink_style_mode=str(self.cmb_link.currentData()),
                bibliography_font_mode=str(self.cmb_bib.currentData()),
                toc_mode=str(self.cmb_toc.currentData()),
                refresh_toc_with_word=self.chk_toc_refresh.isChecked(),
            )

        def _refresh_templates(self, select_id: Optional[str] = None) -> None:
            self._templates = self.store.list_templates()
            self.list_templates.clear()
            target_row = 0
            for idx, prof in enumerate(self._templates):
                item = QListWidgetItem(prof.name)
                item.setToolTip(prof.source_path)
                self.list_templates.addItem(item)
                if select_id and prof.template_id == select_id:
                    target_row = idx
            if self._templates:
                self.list_templates.setCurrentRow(target_row)
            else:
                self._active_template = None
                self.btn_del_tpl.setEnabled(False)
                self.txt_tpl_summary.clear()
                self.txt_tpl_detail.clear()

        def _browse_upload_template(self) -> None:
            fpath, _ = QFileDialog.getOpenFileName(
                self, "选择 Word 模板文件", "", "Word 文档 (*.docx)"
            )
            if fpath:
                self._upload_template_path(fpath)

        def _upload_template_path(self, fpath: str) -> None:
            try:
                prof = self.store.add_template(fpath)
                self._refresh_templates(select_id=prof.template_id)
                self.statusBar().showMessage(f"模板已入库：{prof.name}")
            except Exception as exc:
                QMessageBox.critical(self, "模板解析失败", f"无法解析模板文件：\n{exc}")

        def _delete_selected_template(self) -> None:
            if not self._active_template:
                return
            ans = QMessageBox.question(
                self,
                "确认删除",
                f"确定要从本地模板库中移除「{self._active_template.name}」吗？",
            )
            if ans == QMessageBox.StandardButton.Yes:
                self.store.delete_template(self._active_template.template_id)
                self._refresh_templates()

        def _on_template_selected(self, row: int) -> None:
            if row < 0 or row >= len(self._templates):
                self._active_template = None
                self.btn_del_tpl.setEnabled(False)
                return
            prof = self._templates[row]
            self._active_template = prof
            self.btn_del_tpl.setEnabled(True)
            self.txt_tpl_summary.setPlainText("\n".join(f"• {n}" for n in prof.summary_notes))

            detail_lines = [
                f"模板名称：{prof.name}",
                f"模板 ID：{prof.template_id}",
                f"存储路径：{prof.source_path}",
                "",
                "【核心规范画像】",
                *[f"  - {n}" for n in prof.summary_notes],
                "",
                "【样式 ID 映射表】",
                f"  - 1~6 级标题：{prof.heading_styles}",
                f"  - 正文样式：Body={prof.body_style_id}, FirstParagraph={prof.first_paragraph_style_id}, Normal={prof.normal_style_id}",
                f"  - 有序 / 无序列表：numId={prof.ordered_list_num_id} / numId={prof.unordered_list_num_id}",
                f"  - 表格与单元格样式：Table={prof.table_style_id} ({prof.table_font_sz_half_pt / 2:.1f}pt), Cell={prof.table_cell_style_id}",
                f"  - 图片与题注：Figure={prof.captioned_figure_style_id}, 图题={prof.image_caption_style_id}, 表题={prof.table_caption_style_id}",
                f"  - 参考文献 / 引述 / 代码：Bib={prof.bibliography_style_id}, Quote={prof.blockquote_style_id}, Code={prof.code_block_style_id}",
            ]
            self.txt_tpl_detail.setPlainText("\n".join(detail_lines))

            if self._target_path:
                self._reanalyze_target_doc()

        def _browse_target_doc(self) -> None:
            fpath, _ = QFileDialog.getOpenFileName(
                self, "选择待格式化的目标 Word 文档", "", "Word 文档 (*.docx)"
            )
            if fpath:
                self._load_target_doc(fpath)

        def _reanalyze_target_doc(self) -> None:
            self._load_target_doc(self._target_path, preserve_output=True)

        def _load_target_doc(self, fpath: str, *, preserve_output: bool = False) -> None:
            if not fpath:
                return
            if not self._active_template:
                QMessageBox.warning(self, "请先选择模板", "请先在左侧上传或选择一个 Word 模板。")
                return
            self._target_path = fpath
            self.edit_target_path.setText(fpath)
            if not preserve_output or not self.edit_output_path.text().strip():
                self.edit_output_path.setText(_default_output_path(fpath))

            self.mapping_panel.set_plan(None)
            self.btn_generate.setEnabled(False)
            self.btn_reanalyze.setEnabled(False)
            self.statusBar().showMessage("正在识别目标文档样式与封面槽位...")

            worker = _AnalyzeWorker(self._active_template, fpath, self._collect_options())
            worker.setParent(self)
            worker.completed.connect(self._on_analyze_finished)
            worker.finished.connect(worker.deleteLater)
            self._analyze_worker = worker
            worker.start()

        @Slot(object, str)
        def _on_analyze_finished(self, plan: Optional[MappingPlan], err: str) -> None:
            if self.sender() is not self._analyze_worker:
                return
            self._analyze_worker = None
            self.btn_reanalyze.setEnabled(bool(self._target_path))
            if err or plan is None:
                QMessageBox.critical(self, "文档分析失败", err or "未知错误")
                self.statusBar().showMessage("文档分析失败")
                return
            self.mapping_panel.set_plan(plan)
            self.btn_generate.setEnabled(self._rebuild_worker is None)
            self.statusBar().showMessage(
                f"识别完成：共 {len(plan.elements)} 个文档块，聚类为 {len(plan.groups)} 个样式组，请确认映射后生成。"
            )

        def _browse_output_path(self) -> None:
            default = self.edit_output_path.text().strip() or "formatted.docx"
            dst, _ = QFileDialog.getSaveFileName(
                self, "选择输出 Word 路径", default, "Word 文档 (*.docx)"
            )
            if dst:
                self.edit_output_path.setText(dst)

        def _run_rebuild(self) -> None:
            if self._analyze_worker is not None or self._rebuild_worker is not None:
                return
            plan = self.mapping_panel.get_plan()
            if plan is None:
                QMessageBox.warning(self, "缺少映射方案", "请先导入并分析目标文档。")
                return
            plan.options = self._collect_options()
            out_path = self.edit_output_path.text().strip()
            if not out_path:
                out_path = _default_output_path(plan.target_path)
                self.edit_output_path.setText(out_path)

            self.btn_generate.setEnabled(False)
            self.statusBar().showMessage("正在以模板为底壳重建文档并执行质检...")

            self._rebuild_worker = _RebuildWorker(plan, out_path)
            self._rebuild_worker.finished.connect(self._on_rebuild_finished)
            self._rebuild_worker.start()

        def _on_rebuild_finished(self, result: Optional[FormatResult], err: str) -> None:
            worker = self._rebuild_worker
            assert worker is not None
            worker.wait()
            self._rebuild_worker = None
            plan = self.mapping_panel.get_plan()
            self.btn_generate.setEnabled(self._analyze_worker is None and plan is not None)
            if err or result is None:
                QMessageBox.critical(self, "格式化失败", err or "未知错误")
                self.statusBar().showMessage("格式化失败")
                return
            self.preview_panel.set_result(result)
            if plan is worker.plan:
                self.tabs.setCurrentIndex(2)
                self.statusBar().showMessage(f"格式化完成：{result.output_path}")

    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    app.setFont(QFont("Microsoft YaHei UI", 9))
    app.setStyleSheet(_APP_STYLESHEET)
    win = MainWindow()
    win.show()
    return app.exec()
