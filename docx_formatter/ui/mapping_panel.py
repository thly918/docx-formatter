"""Step 2 workspace: Style group mapping table, single-element override, and cover slot editor."""

from __future__ import annotations

from typing import List, Optional

from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (
    QAbstractItemView,
    QComboBox,
    QFormLayout,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QPlainTextEdit,
    QPushButton,
    QSplitter,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from ..core.schema import CoverSlots, ElementInfo, MappingPlan, ROLE_LABELS, Role, StyleGroup

_ORDERED_ROLES: List[Role] = [
    Role.COVER,
    Role.HEADING_1,
    Role.HEADING_2,
    Role.HEADING_3,
    Role.HEADING_4,
    Role.HEADING_5,
    Role.HEADING_6,
    Role.UNNUMBERED_HEADING_1,
    Role.UNNUMBERED_HEADING_2,
    Role.BODY,
    Role.LIST_ORDERED_1,
    Role.LIST_ORDERED_2,
    Role.LIST_ORDERED_3,
    Role.LIST_UNORDERED_1,
    Role.LIST_UNORDERED_2,
    Role.LIST_UNORDERED_3,
    Role.FIGURE,
    Role.IMAGE_CAPTION,
    Role.TABLE,
    Role.TABLE_CAPTION,
    Role.TABLE_NOTE,
    Role.BLOCK_QUOTE,
    Role.CODE_BLOCK,
    Role.BIBLIOGRAPHY,
    Role.SECTION_BREAK,
    Role.EMPTY_REMOVE,
    Role.KEEP_ORIGINAL,
]


class MappingPanel(QWidget):
    """Interactive editor for MappingPlan groups, element overrides, and cover slots."""

    plan_changed = Signal()

    def __init__(self, parent: Optional[QWidget] = None) -> None:
        super().__init__(parent)
        self._plan: Optional[MappingPlan] = None
        self._el_by_index: dict[int, ElementInfo] = {}
        self._suppress_signals = False
        self._build_ui()

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(8)

        splitter = QSplitter(Qt.Orientation.Horizontal)
        root.addWidget(splitter, 1)

        # Left side: vertical split between Group Mapping Table and Element Detail Table
        left_splitter = QSplitter(Qt.Orientation.Vertical)
        splitter.addWidget(left_splitter)

        # Top-left: Style Groups Table
        grp_box = QGroupBox("样式聚类映射表（点击行可展开查看具体段落并单独微调）")
        grp_layout = QVBoxLayout(grp_box)

        self.group_table = QTableWidget(0, 5)
        self.group_table.setHorizontalHeaderLabels(
            ["识别分组（原样式 / 特征）", "数量", "系统建议", "映射为模板角色", "处理说明"]
        )
        self.group_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.group_table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.group_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.group_table.verticalHeader().setVisible(False)
        self.group_table.setAlternatingRowColors(True)
        header = self.group_table.horizontalHeader()
        header.setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
        header.setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(3, QHeaderView.ResizeMode.Interactive)
        header.setSectionResizeMode(4, QHeaderView.ResizeMode.Stretch)
        self.group_table.setColumnWidth(3, 210)
        self.group_table.itemSelectionChanged.connect(self._on_group_selected)
        grp_layout.addWidget(self.group_table)
        left_splitter.addWidget(grp_box)

        # Bottom-left: Selected Group Samples & Individual Element Overrides
        detail_box = QGroupBox("分组内容预览与单段特例覆写")
        detail_layout = QVBoxLayout(detail_box)
        self.detail_hint = QLabel("请在上方选择一个样式分组查看其包含的段落或表格。")
        self.detail_hint.setStyleSheet("color: #555;")
        detail_layout.addWidget(self.detail_hint)

        self.elem_table = QTableWidget(0, 4)
        self.elem_table.setHorizontalHeaderLabels(["位置", "内容预览", "识别依据", "单段角色覆写"])
        self.elem_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.elem_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.elem_table.verticalHeader().setVisible(False)
        self.elem_table.setAlternatingRowColors(True)
        e_hdr = self.elem_table.horizontalHeader()
        e_hdr.setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        e_hdr.setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        e_hdr.setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)
        e_hdr.setSectionResizeMode(3, QHeaderView.ResizeMode.Interactive)
        self.elem_table.setColumnWidth(3, 200)
        detail_layout.addWidget(self.elem_table)
        left_splitter.addWidget(detail_box)
        left_splitter.setSizes([380, 220])

        # Right side: Cover Slots Editor
        cover_box = QGroupBox("封面槽位校对（自动填入模板首页）")
        cover_layout = QVBoxLayout(cover_box)
        cover_tip = QLabel(
            "系统已从目标文档首页自动抽取以下字段。生成时将保留模板原有封面布局与 Logo，仅替换文字内容："
        )
        cover_tip.setWordWrap(True)
        cover_tip.setStyleSheet("color: #555; font-size: 12px;")
        cover_layout.addWidget(cover_tip)

        form = QFormLayout()
        form.setLabelAlignment(Qt.AlignmentFlag.AlignRight)

        self.edit_classification = QLineEdit()
        self.edit_classification.setPlaceholderText("如：通用 / 保密")
        self.edit_classification.textChanged.connect(self._on_cover_edited)
        form.addRow("密级：", self.edit_classification)

        self.edit_title = QPlainTextEdit()
        self.edit_title.setPlaceholderText("主标题（每行一段，支持多行）")
        self.edit_title.setMaximumHeight(96)
        self.edit_title.textChanged.connect(self._on_cover_edited)
        form.addRow("主标题：", self.edit_title)

        self.edit_subtitle = QPlainTextEdit()
        self.edit_subtitle.setPlaceholderText("项目代号、版本号等附加信息（每行一段，可留空）")
        self.edit_subtitle.setMaximumHeight(88)
        self.edit_subtitle.textChanged.connect(self._on_cover_edited)
        form.addRow("附加信息：", self.edit_subtitle)

        self.edit_org = QLineEdit()
        self.edit_org.setPlaceholderText("编制单位 / 公司名称")
        self.edit_org.textChanged.connect(self._on_cover_edited)
        form.addRow("落款单位：", self.edit_org)

        self.edit_date = QLineEdit()
        self.edit_date.setPlaceholderText("如：2026 年 12 月")
        self.edit_date.textChanged.connect(self._on_cover_edited)
        form.addRow("日期：", self.edit_date)

        cover_layout.addLayout(form)

        reset_row = QHBoxLayout()
        reset_row.addStretch(1)
        self.btn_reset_roles = QPushButton("重置全部映射为系统建议")
        self.btn_reset_roles.clicked.connect(self._reset_all_roles)
        reset_row.addWidget(self.btn_reset_roles)
        cover_layout.addLayout(reset_row)
        cover_layout.addStretch(1)

        splitter.addWidget(cover_box)
        splitter.setSizes([740, 320])

    def set_plan(self, plan: Optional[MappingPlan]) -> None:
        self._plan = plan
        self._el_by_index = {e.body_index: e for e in plan.elements} if plan else {}
        self._populate_groups()
        self._populate_cover()
        self.elem_table.setRowCount(0)
        if plan and plan.groups:
            self.group_table.selectRow(0)
        else:
            self.detail_hint.setText("尚未加载目标文档。")

    def get_plan(self) -> Optional[MappingPlan]:
        if self._plan is not None:
            self._sync_cover_from_inputs()
        return self._plan

    def _populate_groups(self) -> None:
        self._suppress_signals = True
        try:
            self.group_table.setRowCount(0)
            if not self._plan:
                return
            for row_idx, grp in enumerate(self._plan.groups):
                self.group_table.insertRow(row_idx)
                lbl_item = QTableWidgetItem(grp.label)
                lbl_item.setData(Qt.ItemDataRole.UserRole, grp.group_id)
                self.group_table.setItem(row_idx, 0, lbl_item)

                cnt_item = QTableWidgetItem(str(grp.count))
                cnt_item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                self.group_table.setItem(row_idx, 1, cnt_item)

                sug_item = QTableWidgetItem(ROLE_LABELS.get(grp.suggested_role, grp.suggested_role.value))
                self.group_table.setItem(row_idx, 2, sug_item)

                combo = QComboBox()
                for r in _ORDERED_ROLES:
                    combo.addItem(ROLE_LABELS[r], r)
                cur_idx = combo.findData(grp.target_role)
                if cur_idx >= 0:
                    combo.setCurrentIndex(cur_idx)
                combo.currentIndexChanged.connect(
                    lambda _idx, gid=grp.group_id, cb=combo: self._on_group_role_changed(gid, cb)
                )
                self.group_table.setCellWidget(row_idx, 3, combo)

                notes_item = QTableWidgetItem(grp.notes)
                self.group_table.setItem(row_idx, 4, notes_item)
        finally:
            self._suppress_signals = False

    def _populate_cover(self) -> None:
        self._suppress_signals = True
        try:
            slots: CoverSlots = self._plan.cover_slots if self._plan else CoverSlots()
            self.edit_classification.setText(slots.classification)
            self.edit_title.setPlainText("\n".join(slots.title_lines))
            self.edit_subtitle.setPlainText("\n".join(slots.subtitle_meta))
            self.edit_org.setText(slots.organization)
            self.edit_date.setText(slots.date)
        finally:
            self._suppress_signals = False

    def _sync_cover_from_inputs(self) -> None:
        if not self._plan:
            return
        cs = self._plan.cover_slots
        cs.classification = self.edit_classification.text().strip()
        cs.title_lines = [
            ln.strip() for ln in self.edit_title.toPlainText().splitlines() if ln.strip()
        ]
        cs.subtitle_meta = [
            ln.strip() for ln in self.edit_subtitle.toPlainText().splitlines() if ln.strip()
        ]
        cs.organization = self.edit_org.text().strip()
        cs.date = self.edit_date.text().strip()

    def _on_cover_edited(self) -> None:
        if self._suppress_signals:
            return
        self._sync_cover_from_inputs()
        self.plan_changed.emit()

    def _on_group_role_changed(self, group_id: str, combo: QComboBox) -> None:
        if self._suppress_signals or not self._plan:
            return
        role = combo.currentData()
        if isinstance(role, Role):
            self._plan.set_group_role(group_id, role)
            self.plan_changed.emit()
            self._on_group_selected()

    def _find_group(self, group_id: str) -> Optional[StyleGroup]:
        if not self._plan:
            return None
        for g in self._plan.groups:
            if g.group_id == group_id:
                return g
        return None

    def _on_group_selected(self) -> None:
        if not self._plan:
            return
        rows = self.group_table.selectionModel().selectedRows()
        if not rows:
            return
        row = rows[0].row()
        item = self.group_table.item(row, 0)
        if item is None:
            return
        gid = item.data(Qt.ItemDataRole.UserRole)
        grp = self._find_group(gid)
        if grp is None:
            return

        max_show = 80
        total = len(grp.element_indices)
        suffix = f"（仅展示前 {max_show} 项）" if total > max_show else ""
        self.detail_hint.setText(
            f"当前分组：{grp.label} — 共 {total} 项，默认映射为「{ROLE_LABELS[grp.target_role]}」{suffix}"
        )

        self._suppress_signals = True
        try:
            self.elem_table.setRowCount(0)
            for r_idx, b_idx in enumerate(grp.element_indices[:max_show]):
                el = self._el_by_index.get(b_idx)
                if el is None:
                    continue
                self.elem_table.insertRow(r_idx)
                pos_item = QTableWidgetItem(f"#{b_idx}")
                pos_item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                self.elem_table.setItem(r_idx, 0, pos_item)

                preview = el.text.replace("\n", " ")[:100]
                self.elem_table.setItem(r_idx, 1, QTableWidgetItem(preview))
                self.elem_table.setItem(r_idx, 2, QTableWidgetItem(el.reason))

                cb = QComboBox()
                cb.addItem("（跟随分组设置）", None)
                for role in _ORDERED_ROLES:
                    cb.addItem(ROLE_LABELS[role], role)
                override = self._plan.element_overrides.get(b_idx)
                if override is not None:
                    idx_found = cb.findData(override)
                    if idx_found >= 0:
                        cb.setCurrentIndex(idx_found)
                cb.currentIndexChanged.connect(
                    lambda _i, bi=b_idx, box=cb: self._on_elem_override_changed(bi, box)
                )
                self.elem_table.setCellWidget(r_idx, 3, cb)
        finally:
            self._suppress_signals = False

    def _on_elem_override_changed(self, body_index: int, combo: QComboBox) -> None:
        if self._suppress_signals or not self._plan:
            return
        role = combo.currentData()
        self._plan.set_element_override(body_index, role if isinstance(role, Role) else None)
        self.plan_changed.emit()

    def _reset_all_roles(self) -> None:
        if not self._plan:
            return
        for g in self._plan.groups:
            g.target_role = g.suggested_role
        self._plan.element_overrides.clear()
        self._populate_groups()
        self._on_group_selected()
        self.plan_changed.emit()
