"""Step 3 workspace: Quality lint report, applied fixes, and local Word/WPS PDF page preview."""

from __future__ import annotations

import shutil
import tempfile
from pathlib import Path
from typing import List, Optional

from PySide6.QtCore import Qt, QThread, Signal
from PySide6.QtGui import QColor, QPixmap
from PySide6.QtWidgets import (
    QAbstractItemView,
    QFileDialog,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QListWidget,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QSplitter,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from ..core.preview import convert_docx_to_pdf, open_in_system_app, render_pdf_pages
from ..core.schema import FormatResult


class _RenderPreviewWorker(QThread):
    """Background thread running Word/WPS COM (or LibreOffice) -> PDF -> PNG preview."""

    finished = Signal(list, int, str)

    def __init__(self, docx_path: str, work_dir: Path) -> None:
        super().__init__()
        self.docx_path = docx_path
        self.work_dir = work_dir

    def run(self) -> None:
        pdf_path = self.work_dir / "preview.pdf"
        ok, msg = convert_docx_to_pdf(self.docx_path, pdf_path)
        if not ok:
            self.finished.emit([], 0, msg)
            return
        img_dir = self.work_dir / "pages"
        images, total, err = render_pdf_pages(pdf_path, img_dir, dpi=130, max_pages=40)
        if err:
            self.finished.emit([], total, f"{msg}；{err}")
            return
        self.finished.emit([str(p) for p in images], total, f"{msg}（共 {total} 页，已加载前 {len(images)} 页）")


class PreviewPanel(QWidget):
    """Displays formatting stats, fixes, lint diagnostics, and high-fidelity local preview."""

    def __init__(self, parent: Optional[QWidget] = None) -> None:
        super().__init__(parent)
        self._result: Optional[FormatResult] = None
        self._page_images: List[str] = []
        self._current_page = 0
        self._total_pages = 0
        self._temp_dir: Optional[Path] = None
        self._worker: Optional[_RenderPreviewWorker] = None
        self._build_ui()

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(8)

        # Top summary & action bar
        top_box = QGroupBox("生成结果与快捷操作")
        top_layout = QVBoxLayout(top_box)

        self.lbl_status = QLabel("尚未执行格式化。请在第 2 步确认映射后点击“生成格式化文档并质检”。")
        self.lbl_status.setWordWrap(True)
        self.lbl_status.setStyleSheet("font-weight: 600; font-size: 13px;")
        top_layout.addWidget(self.lbl_status)

        self.lbl_stats = QLabel("")
        self.lbl_stats.setWordWrap(True)
        self.lbl_stats.setStyleSheet("color: #333;")
        top_layout.addWidget(self.lbl_stats)

        btn_row = QHBoxLayout()
        self.btn_open_word = QPushButton("用 Word / WPS 打开")
        self.btn_open_word.setEnabled(False)
        self.btn_open_word.clicked.connect(self._open_output_file)
        btn_row.addWidget(self.btn_open_word)

        self.btn_open_dir = QPushButton("打开输出目录")
        self.btn_open_dir.setEnabled(False)
        self.btn_open_dir.clicked.connect(self._open_output_dir)
        btn_row.addWidget(self.btn_open_dir)

        self.btn_save_as = QPushButton("另存为...")
        self.btn_save_as.setEnabled(False)
        self.btn_save_as.clicked.connect(self._save_as)
        btn_row.addWidget(self.btn_save_as)

        self.btn_render = QPushButton("渲染页面预览（调用本机 Word/WPS）")
        self.btn_render.setEnabled(False)
        self.btn_render.clicked.connect(self._start_render_preview)
        btn_row.addWidget(self.btn_render)
        btn_row.addStretch(1)
        top_layout.addLayout(btn_row)
        root.addWidget(top_box)

        # Main split: Left = Fixes + Lint Report; Right = Rendered Page Preview
        splitter = QSplitter(Qt.Orientation.Horizontal)
        root.addWidget(splitter, 1)

        left_split = QSplitter(Qt.Orientation.Vertical)
        splitter.addWidget(left_split)

        fix_box = QGroupBox("自动修复与规范化记录")
        fix_layout = QVBoxLayout(fix_box)
        self.list_fixes = QListWidget()
        fix_layout.addWidget(self.list_fixes)
        left_split.addWidget(fix_box)

        lint_box = QGroupBox("自动格式与 OOXML 完整性检查")
        lint_layout = QVBoxLayout(lint_box)
        self.lint_table = QTableWidget(0, 4)
        self.lint_table.setHorizontalHeaderLabels(["级别", "检查项", "说明", "位置"])
        self.lint_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.lint_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.lint_table.verticalHeader().setVisible(False)
        lh = self.lint_table.horizontalHeader()
        lh.setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        lh.setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        lh.setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)
        lh.setSectionResizeMode(3, QHeaderView.ResizeMode.ResizeToContents)
        lint_layout.addWidget(self.lint_table)
        left_split.addWidget(lint_box)
        left_split.setSizes([240, 260])

        # Right: Visual page preview
        preview_box = QGroupBox("本地高保真分页预览")
        pv_layout = QVBoxLayout(preview_box)

        nav_row = QHBoxLayout()
        self.btn_prev = QPushButton("上一页")
        self.btn_prev.setEnabled(False)
        self.btn_prev.clicked.connect(self._prev_page)
        nav_row.addWidget(self.btn_prev)

        self.lbl_page = QLabel("未渲染预览")
        self.lbl_page.setAlignment(Qt.AlignmentFlag.AlignCenter)
        nav_row.addWidget(self.lbl_page, 1)

        self.btn_next = QPushButton("下一页")
        self.btn_next.setEnabled(False)
        self.btn_next.clicked.connect(self._next_page)
        nav_row.addWidget(self.btn_next)
        pv_layout.addLayout(nav_row)

        self.scroll = QScrollArea()
        self.scroll.setWidgetResizable(True)
        self.scroll.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.lbl_image = QLabel("点击上方“渲染页面预览”按钮，将通过本机 Word/WPS 静默转 PDF 并分页预览。")
        self.lbl_image.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.lbl_image.setWordWrap(True)
        self.lbl_image.setStyleSheet("color: #666; padding: 24px;")
        self.scroll.setWidget(self.lbl_image)
        pv_layout.addWidget(self.scroll, 1)

        splitter.addWidget(preview_box)
        splitter.setSizes([480, 560])

    def set_result(self, result: FormatResult) -> None:
        self._result = result
        self._page_images = []
        self._current_page = 0
        self._total_pages = 0

        err_cnt = sum(1 for i in result.lint_issues if i.severity == "error")
        warn_cnt = sum(1 for i in result.lint_issues if i.severity == "warning")
        if err_cnt == 0 and warn_cnt == 0:
            badge = "质检全部通过（0 错误 / 0 警告）"
            color = "#1B7F37"
        elif err_cnt == 0:
            badge = f"已生成（0 错误 / {warn_cnt} 条警告）"
            color = "#B26A00"
        else:
            badge = f"存在 {err_cnt} 个错误，请检查下方报告"
            color = "#C62828"

        self.lbl_status.setText(f"{badge}  |  输出文件：{result.output_path}")
        self.lbl_status.setStyleSheet(f"font-weight: 600; font-size: 13px; color: {color};")

        st = result.stats
        self.lbl_stats.setText(
            f"标题 {st.get('headings_formatted', 0)}（含不编号 {st.get('unnumbered_headings_formatted', 0)}） · "
            f"正文 {st.get('body_formatted', 0)} · 列表 {st.get('lists_formatted', 0)} · "
            f"表格 {st.get('tables_formatted', 0)} · 图片 {st.get('figures_formatted', 0)} · "
            f"题注 {st.get('captions_formatted', 0)} · 文献 {st.get('bibliography_formatted', 0)} · "
            f"目录条目 {st.get('toc_entries', 0)} · "
            f"分节 {st.get('sections_preserved', 1)} · 剥离双重编号 {st.get('double_numbers_stripped', 0)} · "
            f"统一颜色 {st.get('colors_cleaned', 0)} · 清理空段 {st.get('empty_removed', 0)}"
        )

        self.list_fixes.clear()
        for fx in result.fixes_applied:
            self.list_fixes.addItem(f"✔ {fx}")

        self.lint_table.setRowCount(0)
        if not result.lint_issues:
            self.lint_table.insertRow(0)
            ok_item = QTableWidgetItem("PASS")
            ok_item.setForeground(QColor("#1B7F37"))
            self.lint_table.setItem(0, 0, ok_item)
            self.lint_table.setItem(0, 1, QTableWidgetItem("ALL_CHECKS"))
            self.lint_table.setItem(0, 2, QTableWidgetItem("OOXML 结构完整性与模板规范检查全部通过，未发现异常。"))
            self.lint_table.setItem(0, 3, QTableWidgetItem("-"))
        else:
            for idx, iss in enumerate(result.lint_issues):
                self.lint_table.insertRow(idx)
                sev_item = QTableWidgetItem(iss.severity.upper())
                if iss.severity == "error":
                    sev_item.setForeground(QColor("#C62828"))
                elif iss.severity == "warning":
                    sev_item.setForeground(QColor("#B26A00"))
                self.lint_table.setItem(idx, 0, sev_item)
                self.lint_table.setItem(idx, 1, QTableWidgetItem(iss.code))
                self.lint_table.setItem(idx, 2, QTableWidgetItem(iss.message))
                self.lint_table.setItem(idx, 3, QTableWidgetItem(iss.location or "-"))

        self.btn_open_word.setEnabled(True)
        self.btn_open_dir.setEnabled(True)
        self.btn_save_as.setEnabled(True)
        self.btn_render.setEnabled(True)
        self.btn_prev.setEnabled(False)
        self.btn_next.setEnabled(False)
        self.lbl_page.setText("就绪，可点击“渲染页面预览”")
        self.lbl_image.setPixmap(QPixmap())
        self.lbl_image.setText("点击上方“渲染页面预览”查看本机 Word/WPS 渲染后的真实分页效果。")

    def _open_output_file(self) -> None:
        if self._result:
            open_in_system_app(self._result.output_path)

    def _open_output_dir(self) -> None:
        if self._result:
            open_in_system_app(Path(self._result.output_path).parent)

    def _save_as(self) -> None:
        if not self._result:
            return
        dst, _ = QFileDialog.getSaveFileName(
            self, "另存格式化后的 Word 文档", self._result.output_path, "Word 文档 (*.docx)"
        )
        if dst:
            try:
                shutil.copy2(self._result.output_path, dst)
                QMessageBox.information(self, "保存成功", f"已保存到：\n{dst}")
            except Exception as exc:
                QMessageBox.critical(self, "保存失败", str(exc))

    def _start_render_preview(self) -> None:
        if not self._result:
            return
        if self._worker is not None and self._worker.isRunning():
            return
        self._cleanup_temp()
        self._temp_dir = Path(tempfile.mkdtemp(prefix="docx_fmt_preview_"))
        self.btn_render.setEnabled(False)
        self.lbl_page.setText("正在调用本机 Word / WPS / LibreOffice 渲染 PDF，请稍候...")
        self.lbl_image.setText("渲染中...")

        self._worker = _RenderPreviewWorker(self._result.output_path, self._temp_dir)
        self._worker.finished.connect(self._on_render_finished)
        self._worker.start()

    def _on_render_finished(self, images: List[str], total: int, message: str) -> None:
        self.btn_render.setEnabled(True)
        self._page_images = images
        self._total_pages = total
        self._current_page = 0
        if not images:
            self.lbl_page.setText("预览不可用")
            self.lbl_image.setText(f"未能渲染内嵌预览：{message}\n\n建议点击“用 Word / WPS 打开”直接查看最终效果。")
            return
        self.lbl_page.setText(message)
        self._show_page(0)

    def _show_page(self, idx: int) -> None:
        if not self._page_images:
            return
        idx = max(0, min(idx, len(self._page_images) - 1))
        self._current_page = idx
        pix = QPixmap(self._page_images[idx])
        if not pix.isNull():
            target_w = max(self.scroll.viewport().width() - 32, 420)
            scaled = pix.scaledToWidth(target_w, Qt.TransformationMode.SmoothTransformation)
            self.lbl_image.setPixmap(scaled)
            self.lbl_image.setText("")
        self.lbl_page.setText(f"第 {idx + 1} / {len(self._page_images)} 页（文档共 {self._total_pages} 页）")
        self.btn_prev.setEnabled(idx > 0)
        self.btn_next.setEnabled(idx < len(self._page_images) - 1)

    def _prev_page(self) -> None:
        self._show_page(self._current_page - 1)

    def _next_page(self) -> None:
        self._show_page(self._current_page + 1)

    def _cleanup_temp(self) -> None:
        if self._temp_dir and self._temp_dir.exists():
            shutil.rmtree(self._temp_dir, ignore_errors=True)
            self._temp_dir = None

    def closeEvent(self, event) -> None:  # type: ignore[override]
        self._cleanup_temp()
        super().closeEvent(event)
