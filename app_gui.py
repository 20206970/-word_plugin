#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
论文格式化工具 GUI  |  深夜实验室主题 v3
深墨绿 #07100F / 青绿霓虹 #00FFB2 / 琥珀点缀 #FFB347
"""

import sys
import os
from pathlib import Path
from typing import Optional

from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QLabel, QPushButton, QLineEdit, QFileDialog, QMessageBox,
    QProgressBar, QFrame, QDoubleSpinBox, QGroupBox,
    QTabWidget, QTextEdit, QCheckBox, QSplitter,
    QTreeWidget, QTreeWidgetItem, QHeaderView,
)
from PySide6.QtCore import Qt, QThread, Signal, QTimer
from PySide6.QtGui import QFont, QDragEnterEvent, QDropEvent, QScreen, QColor

from docx import Document

QSS = """
QWidget {
    background-color: #07100F;
    color: #C8DDD8;
    font-family: "Fira Code", "JetBrains Mono", "Cascadia Code", "Consolas", "Microsoft YaHei UI", sans-serif;
    font-size: 13px;
}
QMainWindow { background-color: #07100F; }
QFrame#card { background-color: #0B1A17; border: 1px solid #163028; border-radius: 16px; }
QFrame#card_lo { background-color: #091512; border: 1px solid #163028; border-radius: 12px; }
QFrame#header_frame {
    background: qlineargradient(x1:0,y1:0,x2:1,y2:1, stop:0 #0B1E1A, stop:0.5 #0D2420, stop:1 #091812);
    border: 1px solid #1A3A30; border-bottom: 2px solid #00C98A; border-radius: 16px;
}
QFrame#divider { background: #163028; max-height: 1px; border: none; }
QSplitter::handle {
    background: qlineargradient(x1:0,y1:0,x2:0,y2:1, stop:0 transparent, stop:0.2 #163028, stop:0.8 #163028, stop:1 transparent);
    width: 2px;
}
QTabWidget::pane { border: 1px solid #163028; border-radius: 14px; background-color: #0B1A17; top: -1px; }
QTabBar { background: transparent; }
QTabBar::tab {
    background: transparent; color: #2A5046; border: 1px solid transparent; border-bottom: none;
    padding: 10px 28px; border-top-left-radius: 10px; border-top-right-radius: 10px;
    font-weight: 700; font-size: 12px; letter-spacing: 1px; margin-right: 3px;
}
QTabBar::tab:selected {
    background: qlineargradient(x1:0,y1:0,x2:0,y2:1, stop:0 #122520, stop:1 #0B1A17);
    color: #00FFB2; border: 1px solid #1A4038; border-bottom: 2px solid #00FFB2;
}
QTabBar::tab:hover:!selected { background: rgba(0,255,178,0.05); color: #5A9A8A; border: 1px solid #163028; }
QLineEdit {
    background-color: #091512; border: 1.5px solid #163028; border-radius: 10px;
    padding: 10px 14px; color: #C8DDD8; font-size: 13px; selection-background-color: #005A3A;
}
QLineEdit:focus { border-color: #00FFB2; background-color: #0B1E1A; color: #E8F5F0; }
QLineEdit:hover { border-color: #1A4038; }
QDoubleSpinBox {
    background-color: #091512; border: 1.5px solid #163028; border-radius: 10px;
    padding: 8px 10px; color: #C8DDD8; font-size: 13px;
}
QDoubleSpinBox:focus { border-color: #00FFB2; }
QDoubleSpinBox::up-button, QDoubleSpinBox::down-button { background-color: #061210; border: none; border-radius: 3px; width: 18px; }
QDoubleSpinBox::up-button:hover, QDoubleSpinBox::down-button:hover { background-color: #005A3A; }
QPushButton#btn_primary {
    background: qlineargradient(x1:0,y1:0,x2:1,y2:0, stop:0 #007A54, stop:0.5 #00C98A, stop:1 #00FFB2);
    color: #020D0A; border: none; border-radius: 11px; padding: 13px 38px; font-size: 14px; font-weight: 800; letter-spacing: 0.8px;
}
QPushButton#btn_primary:hover { background: qlineargradient(x1:0,y1:0,x2:1,y2:0, stop:0 #00C98A, stop:1 #80FFD8); }
QPushButton#btn_primary:pressed { background: qlineargradient(x1:0,y1:0,x2:1,y2:0, stop:0 #004A34, stop:1 #007A54); }
QPushButton#btn_primary:disabled { background: #163028; color: #2A5046; }
QPushButton#btn_detect {
    background: transparent; color: #FFB347; border: 1.5px solid #7A5220; border-radius: 11px;
    padding: 13px 38px; font-size: 14px; font-weight: 700;
}
QPushButton#btn_detect:hover { background: rgba(255,179,71,0.10); color: #FFD080; border-color: #FFB347; }
QPushButton#btn_detect:pressed { background: rgba(255,179,71,0.20); }
QPushButton#btn_detect:disabled { color: #2A5046; border-color: #163028; }
QPushButton#btn_secondary {
    background: transparent; color: #00C98A; border: 1.5px solid #1A4038; border-radius: 8px;
    padding: 6px 16px; font-size: 12px; font-weight: 700;
}
QPushButton#btn_secondary:hover { background: rgba(0,201,138,0.10); color: #00FFB2; border-color: #00C98A; }
QPushButton#btn_secondary:pressed { background: #005A3A; color: #E8F5F0; }
QPushButton#btn_danger {
    background: transparent; color: #FF6B6B; border: 1.5px solid #4A1E1E; border-radius: 8px;
    padding: 6px 16px; font-size: 12px; font-weight: 700;
}
QPushButton#btn_danger:hover { background: rgba(255,107,107,0.10); border-color: #FF6B6B; }
QPushButton#btn_danger:pressed { background: rgba(255,107,107,0.22); }
QPushButton#btn_browse {
    background-color: #091512; color: #4A8070; border: 1.5px solid #163028; border-radius: 10px;
    padding: 9px 14px; font-size: 12px; font-weight: 600;
}
QPushButton#btn_browse:hover { background-color: #0B1E1A; border-color: #00FFB2; color: #00FFB2; }
QProgressBar { background-color: #091512; border: none; border-radius: 5px; text-align: center; color: transparent; }
QProgressBar::chunk {
    background: qlineargradient(x1:0,y1:0,x2:1,y2:0, stop:0 #007A54, stop:0.4 #00C98A, stop:0.8 #00FFB2, stop:1 #80FFD8);
    border-radius: 5px;
}
QTextEdit#log_box {
    background-color: #040A08; border: 1px solid #163028; border-radius: 11px;
    color: #4A8070; font-family: "Fira Code", "JetBrains Mono", "Consolas", monospace;
    font-size: 12px; padding: 10px 14px;
}
QTreeWidget {
    background-color: #040A08; border: 1px solid #163028; border-radius: 11px;
    color: #C8DDD8; font-size: 12px; alternate-background-color: #07100F;
    outline: none; show-decoration-selected: 1;
}
QTreeWidget::item { padding: 7px 4px; border-bottom: 1px solid #0B1A17; }
QTreeWidget::item:selected {
    background: qlineargradient(x1:0,y1:0,x2:1,y2:0, stop:0 rgba(0,255,178,0.15), stop:1 transparent);
    color: #00FFB2;
}
QTreeWidget::item:hover:!selected { background: rgba(0,255,178,0.05); }
QHeaderView::section {
    background-color: #07100F; color: #2A5046; border: none;
    border-bottom: 1px solid #163028; border-right: 1px solid #163028;
    padding: 7px 10px; font-weight: 700; font-size: 11px; letter-spacing: 0.8px;
}
QCheckBox { color: #4A8070; spacing: 9px; font-size: 12px; }
QCheckBox::indicator { width: 16px; height: 16px; border: 1.5px solid #1A4038; border-radius: 5px; background-color: #091512; }
QCheckBox::indicator:checked {
    background: qlineargradient(x1:0,y1:0,x2:1,y2:1, stop:0 #00FFB2, stop:1 #007A54);
    border-color: #00C98A;
}
QCheckBox::indicator:hover { border-color: #00C98A; }
QCheckBox:checked { color: #C8DDD8; }
QGroupBox {
    border: 1px solid #163028; border-radius: 12px; margin-top: 16px; padding-top: 8px;
    color: #2A5046; font-size: 11px; font-weight: 700; letter-spacing: 0.5px;
}
QGroupBox::title { subcontrol-origin: margin; left: 14px; padding: 0 6px; color: #4A8070; }
QScrollBar:vertical { background: transparent; width: 6px; border-radius: 3px; margin: 0; }
QScrollBar::handle:vertical { background: #163028; border-radius: 3px; min-height: 24px; }
QScrollBar::handle:vertical:hover { background: #00C98A; }
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical { height: 0; }
QScrollBar::add-page:vertical, QScrollBar::sub-page:vertical { background: transparent; }
QScrollBar:horizontal { background: transparent; height: 6px; border-radius: 3px; }
QScrollBar::handle:horizontal { background: #163028; border-radius: 3px; min-width: 24px; }
QScrollBar::handle:horizontal:hover { background: #00C98A; }
QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal { width: 0; }
QLabel#lbl_app_title { color: #E8F5F0; font-size: 22px; font-weight: 800; letter-spacing: 0.5px; }
QLabel#lbl_app_sub { color: #2A5046; font-size: 10px; letter-spacing: 2.5px; }
QLabel#lbl_badge {
    background-color: #061210; color: #00FFB2; border: 1px solid #1A4038; border-radius: 6px;
    padding: 3px 10px; font-size: 10px; font-weight: 700; letter-spacing: 1px;
}
QLabel#lbl_badge_amber {
    background-color: #0D0800; color: #FFB347; border: 1px solid #7A5220; border-radius: 6px;
    padding: 3px 10px; font-size: 10px; font-weight: 700; letter-spacing: 1px;
}
QLabel#lbl_section { color: #4A8070; font-size: 10px; font-weight: 700; letter-spacing: 1.5px; }
QLabel#lbl_stat { color: #4A8070; font-size: 12px; }
QLabel#lbl_status { color: #2A5046; font-size: 11px; letter-spacing: 0.3px; }
"""


# ================================================================
#  DropLineEdit
# ================================================================
class DropLineEdit(QLineEdit):
    def __init__(self, *args, accept_dirs=False, **kwargs):
        super().__init__(*args, **kwargs)
        self.accept_dirs = accept_dirs
        self.setAcceptDrops(True)

    def dragEnterEvent(self, e: QDragEnterEvent):
        if e.mimeData().hasUrls():
            e.acceptProposedAction()
        else:
            e.ignore()

    def dropEvent(self, e: QDropEvent):
        urls = e.mimeData().urls()
        if not urls:
            return
        path = urls[0].toLocalFile()
        if self.accept_dirs:
            if os.path.isdir(path) or path.lower().endswith(".docx"):
                self.setText(path)
        else:
            if path.lower().endswith(".docx"):
                self.setText(path)
        e.acceptProposedAction()


# ================================================================
#  FeatureCard
# ================================================================
class FeatureCard(QFrame):
    ICONS = {
        "F1": "⬛", "F2": "Aa", "F3": "≡", "F4": "⊞",
        "F5": "⬧", "F6": "∑", "F7": "¶", "F8": "◉",
    }
    COLORS = {
        "F1": "#38BDF8", "F2": "#A78BFA", "F3": "#00FFB2", "F4": "#FFB347",
        "F5": "#F472B6", "F6": "#FB923C", "F7": "#60A5FA", "F8": "#4ADE80",
    }
    toggled = Signal(str, bool)

    def __init__(self, key, label, checked, parent=None):
        super().__init__(parent)
        self.key = key
        self._checked = checked
        self.setObjectName("card_lo")
        self.setFixedSize(86, 80)
        self.setCursor(Qt.PointingHandCursor)
        vl = QVBoxLayout(self)
        vl.setContentsMargins(6, 10, 6, 8)
        vl.setSpacing(3)
        vl.setAlignment(Qt.AlignCenter)
        col = self.COLORS.get(key, "#00FFB2")
        self.lbl_icon = QLabel(self.ICONS.get(key, "◆"))
        self.lbl_icon.setAlignment(Qt.AlignCenter)
        self.lbl_icon.setStyleSheet(f"color:{col};font-size:16px;background:transparent;border:none;")
        self.lbl_key = QLabel(key)
        self.lbl_key.setAlignment(Qt.AlignCenter)
        self.lbl_key.setStyleSheet(f"color:{col};font-size:10px;font-weight:800;background:transparent;border:none;letter-spacing:0.8px;")
        self.lbl_name = QLabel(label)
        self.lbl_name.setAlignment(Qt.AlignCenter)
        self.lbl_name.setStyleSheet("color:#2A5046;font-size:10px;background:transparent;border:none;")
        vl.addWidget(self.lbl_icon)
        vl.addWidget(self.lbl_key)
        vl.addWidget(self.lbl_name)
        self._update_style()

    def _update_style(self):
        col = self.COLORS.get(self.key, "#00FFB2")
        if self._checked:
            self.setStyleSheet(
                f"QFrame#card_lo {{background-color:#0D2018;"
                f"border:1.5px solid {col};border-radius:12px;}}"
            )
            self.lbl_name.setStyleSheet(f"color:{col};font-size:10px;background:transparent;border:none;")
        else:
            self.setStyleSheet(
                "QFrame#card_lo {background-color:#07100F;border:1px solid #163028;border-radius:12px;}"
            )
            self.lbl_name.setStyleSheet("color:#2A5046;font-size:10px;background:transparent;border:none;")

    def mousePressEvent(self, e):
        self._checked = not self._checked
        self._update_style()
        self.toggled.emit(self.key, self._checked)

    def is_checked(self):
        return self._checked


# ================================================================
#  FormatOptionsGroup
# ================================================================
class FormatOptionsGroup(QGroupBox):
    def __init__(self, parent=None):
        super().__init__("格式化模块", parent)
        layout = QHBoxLayout(self)
        layout.setSpacing(8)
        layout.setContentsMargins(12, 18, 12, 12)
        ITEMS = [
            ("F1", "页面",   True),
            ("F2", "字体",   True),
            ("F3", "标题",   True),
            ("F4", "三线表", True),
            ("F5", "插图",   True),
            ("F6", "公式",   False),
            ("F7", "参考文", True),
            ("F8", "摘要",   True),
        ]
        self._cards = {}
        for key, label, default in ITEMS:
            card = FeatureCard(key, label, default)
            self._cards[key] = card
            layout.addWidget(card)
        layout.addStretch()

    def get_options(self) -> dict:
        return {k: c.is_checked() for k, c in self._cards.items()}


# ================================================================
#  BorderParamGroup
# ================================================================
class BorderParamGroup(QGroupBox):
    def __init__(self, parent=None):
        super().__init__("线宽参数（磅，0 = 使用默认值）", parent)
        layout = QHBoxLayout(self)
        layout.setSpacing(16)

        def make_spin(default_val, label_text):
            wrap = QWidget()
            vl = QVBoxLayout(wrap)
            vl.setContentsMargins(0, 0, 0, 0)
            vl.setSpacing(4)
            lbl = QLabel(label_text)
            lbl.setObjectName("lbl_section")
            spin = QDoubleSpinBox()
            spin.setRange(0.0, 10.0)
            spin.setSingleStep(0.25)
            spin.setDecimals(2)
            spin.setValue(default_val)
            spin.setToolTip(f"0 = 使用默认值（{default_val} pt）")
            vl.addWidget(lbl)
            vl.addWidget(spin)
            return wrap, spin

        w1, self.spin_top    = make_spin(1.5,  "顶线 (pt)")
        w2, self.spin_mid    = make_spin(0.75, "栏目线 (pt)")
        w3, self.spin_bottom = make_spin(1.5,  "底线 (pt)")
        layout.addWidget(w1)
        layout.addWidget(w2)
        layout.addWidget(w3)
        layout.addStretch()

    def get_values(self):
        return (
            self.spin_top.value() or None,
            self.spin_mid.value() or None,
            self.spin_bottom.value() or None,
        )


# ================================================================
#  FormatPanel
# ================================================================
class FormatPanel(QWidget):
    format_requested = Signal(dict)
    detect_requested = Signal(str)

    def __init__(self, parent=None):
        super().__init__(parent)
        root = QVBoxLayout(self)
        root.setContentsMargins(24, 20, 24, 18)
        root.setSpacing(14)

        lbl_in = QLabel("INPUT FILE")
        lbl_in.setObjectName("lbl_section")
        row_in = QHBoxLayout()
        row_in.setSpacing(8)
        self.edit_input = DropLineEdit(placeholderText="选择或拖入 .docx 文件...")
        self.edit_input.setMinimumHeight(40)
        btn_in = QPushButton("浏览")
        btn_in.setObjectName("btn_browse")
        btn_in.setFixedWidth(64)
        btn_in.setCursor(Qt.PointingHandCursor)
        btn_in.clicked.connect(self._browse_input)
        row_in.addWidget(self.edit_input)
        row_in.addWidget(btn_in)

        lbl_out = QLabel("OUTPUT FILE")
        lbl_out.setObjectName("lbl_section")
        row_out = QHBoxLayout()
        row_out.setSpacing(8)
        self.edit_output = DropLineEdit(placeholderText="留空则自动生成（原名 + _formatted）")
        self.edit_output.setMinimumHeight(40)
        btn_out = QPushButton("浏览")
        btn_out.setObjectName("btn_browse")
        btn_out.setFixedWidth(64)
        btn_out.setCursor(Qt.PointingHandCursor)
        btn_out.clicked.connect(self._browse_output)
        row_out.addWidget(self.edit_output)
        row_out.addWidget(btn_out)

        self.options_group = FormatOptionsGroup()

        div = QFrame()
        div.setObjectName("divider")
        div.setFrameShape(QFrame.HLine)
        div.setStyleSheet("background:#163028;max-height:1px;border:none;")

        btn_row = QHBoxLayout()
        btn_row.setSpacing(10)
        self.btn_detect = QPushButton("\u2315  格式检测")
        self.btn_detect.setObjectName("btn_detect")
        self.btn_detect.setCursor(Qt.PointingHandCursor)
        self.btn_detect.setMinimumHeight(46)
        self.btn_detect.clicked.connect(self._on_detect)

        self.btn_format = QPushButton("\u26a1  一键格式化")
        self.btn_format.setObjectName("btn_primary")
        self.btn_format.setCursor(Qt.PointingHandCursor)
        self.btn_format.setMinimumHeight(46)
        self.btn_format.clicked.connect(self._on_format)
        self.btn_format.setShortcut("Return")

        btn_clear = QPushButton("\u232b  清空")
        btn_clear.setObjectName("btn_danger")
        btn_clear.setCursor(Qt.PointingHandCursor)
        btn_clear.setMinimumHeight(46)
        btn_clear.setFixedWidth(88)
        btn_clear.clicked.connect(self._clear)

        btn_row.addWidget(self.btn_detect)
        btn_row.addWidget(self.btn_format)
        btn_row.addWidget(btn_clear)

        root.addWidget(lbl_in)
        root.addLayout(row_in)
        root.addWidget(lbl_out)
        root.addLayout(row_out)
        root.addWidget(self.options_group)
        root.addWidget(div)
        root.addStretch()
        root.addLayout(btn_row)

    def _browse_input(self):
        path, _ = QFileDialog.getOpenFileName(self, "选择输入文件", "", "Word 文档 (*.docx)")
        if path:
            self.edit_input.setText(path)

    def _browse_output(self):
        path, _ = QFileDialog.getSaveFileName(self, "选择输出文件", "", "Word 文档 (*.docx)")
        if path:
            if not path.lower().endswith(".docx"):
                path += ".docx"
            self.edit_output.setText(path)

    def _clear(self):
        self.edit_input.clear()
        self.edit_output.clear()

    def _validate_input(self):
        inp = self.edit_input.text().strip()
        if not inp:
            QMessageBox.warning(self, "提示", "请先选择输入文件。")
            return False
        if not os.path.isfile(inp):
            QMessageBox.warning(self, "提示", f"文件不存在：\n{inp}")
            return False
        if not inp.lower().endswith(".docx"):
            QMessageBox.warning(self, "提示", "仅支持 .docx 格式文件。")
            return False
        return True

    def _on_detect(self):
        if not self._validate_input():
            return
        self.detect_requested.emit(self.edit_input.text().strip())

    def _on_format(self):
        if not self._validate_input():
            return
        self.format_requested.emit({
            "input":   self.edit_input.text().strip(),
            "output":  self.edit_output.text().strip(),
            "options": self.options_group.get_options(),
        })


# ================================================================
#  SingleFilePanel
# ================================================================
class SingleFilePanel(QWidget):
    convert_requested = Signal(dict)

    def __init__(self, parent=None):
        super().__init__(parent)
        root = QVBoxLayout(self)
        root.setContentsMargins(24, 20, 24, 20)
        root.setSpacing(14)

        lbl_in = QLabel("INPUT FILE")
        lbl_in.setObjectName("lbl_section")
        row_in = QHBoxLayout()
        row_in.setSpacing(8)
        self.edit_input = DropLineEdit(placeholderText="选择或拖入 .docx 文件...")
        self.edit_input.setMinimumHeight(40)
        btn_in = QPushButton("浏览")
        btn_in.setObjectName("btn_browse")
        btn_in.setFixedWidth(64)
        btn_in.setCursor(Qt.PointingHandCursor)
        btn_in.clicked.connect(self._browse_input)
        row_in.addWidget(self.edit_input)
        row_in.addWidget(btn_in)

        lbl_out = QLabel("OUTPUT FILE")
        lbl_out.setObjectName("lbl_section")
        row_out = QHBoxLayout()
        row_out.setSpacing(8)
        self.edit_output = DropLineEdit(placeholderText="留空则自动生成（原名 + _3line）")
        self.edit_output.setMinimumHeight(40)
        btn_out = QPushButton("浏览")
        btn_out.setObjectName("btn_browse")
        btn_out.setFixedWidth(64)
        btn_out.setCursor(Qt.PointingHandCursor)
        btn_out.clicked.connect(self._browse_output)
        row_out.addWidget(self.edit_output)
        row_out.addWidget(btn_out)

        self.chk_overwrite = QCheckBox("覆盖原文件")
        self.border_group  = BorderParamGroup()

        btn_row = QHBoxLayout()
        btn_row.setSpacing(10)
        self.btn_convert = QPushButton("\u25b6  开始转换")
        self.btn_convert.setObjectName("btn_primary")
        self.btn_convert.setCursor(Qt.PointingHandCursor)
        self.btn_convert.setMinimumHeight(46)
        self.btn_convert.clicked.connect(self._on_convert)
        btn_clear = QPushButton("\u232b  清空")
        btn_clear.setObjectName("btn_danger")
        btn_clear.setCursor(Qt.PointingHandCursor)
        btn_clear.setMinimumHeight(46)
        btn_clear.setFixedWidth(88)
        btn_clear.clicked.connect(self._clear)
        btn_row.addWidget(self.btn_convert)
        btn_row.addWidget(btn_clear)

        root.addWidget(lbl_in)
        root.addLayout(row_in)
        root.addWidget(lbl_out)
        root.addLayout(row_out)
        root.addWidget(self.chk_overwrite)
        root.addWidget(self.border_group)
        root.addStretch()
        root.addLayout(btn_row)

    def _browse_input(self):
        path, _ = QFileDialog.getOpenFileName(self, "选择输入文件", "", "Word 文档 (*.docx)")
        if path:
            self.edit_input.setText(path)

    def _browse_output(self):
        path, _ = QFileDialog.getSaveFileName(self, "选择输出文件", "", "Word 文档 (*.docx)")
        if path:
            if not path.lower().endswith(".docx"):
                path += ".docx"
            self.edit_output.setText(path)

    def _clear(self):
        self.edit_input.clear()
        self.edit_output.clear()
        self.chk_overwrite.setChecked(False)

    def _on_convert(self):
        inp = self.edit_input.text().strip()
        if not inp:
            QMessageBox.warning(self, "提示", "请先选择输入文件。")
            return
        if not os.path.isfile(inp):
            QMessageBox.warning(self, "提示", f"文件不存在：\n{inp}")
            return
        if not inp.lower().endswith(".docx"):
            QMessageBox.warning(self, "提示", "仅支持 .docx 格式文件。")
            return
        top, mid, bottom = self.border_group.get_values()
        self.convert_requested.emit({
            "mode": "single", "input": inp,
            "output": self.edit_output.text().strip(),
            "overwrite": self.chk_overwrite.isChecked(),
            "top_pt": top, "mid_pt": mid, "bottom_pt": bottom,
            "suffix": "_3line", "recursive": False,
        })


# ================================================================
#  BatchPanel
# ================================================================
class BatchPanel(QWidget):
    convert_requested = Signal(dict)

    def __init__(self, parent=None):
        super().__init__(parent)
        root = QVBoxLayout(self)
        root.setContentsMargins(24, 20, 24, 20)
        root.setSpacing(14)

        lbl_dir = QLabel("TARGET DIRECTORY")
        lbl_dir.setObjectName("lbl_section")
        row_dir = QHBoxLayout()
        row_dir.setSpacing(8)
        self.edit_dir = DropLineEdit(placeholderText="选择或拖入文件夹...", accept_dirs=True)
        self.edit_dir.setMinimumHeight(40)
        btn_dir = QPushButton("浏览")
        btn_dir.setObjectName("btn_browse")
        btn_dir.setFixedWidth(64)
        btn_dir.setCursor(Qt.PointingHandCursor)
        btn_dir.clicked.connect(self._browse_dir)
        row_dir.addWidget(self.edit_dir)
        row_dir.addWidget(btn_dir)

        lbl_suffix = QLabel("OUTPUT SUFFIX")
        lbl_suffix.setObjectName("lbl_section")
        self.edit_suffix = QLineEdit("_3line")
        self.edit_suffix.setMinimumHeight(40)
        self.chk_recursive = QCheckBox("递归处理子目录")
        self.border_group  = BorderParamGroup()

        btn_row = QHBoxLayout()
        btn_row.setSpacing(10)
        self.btn_convert = QPushButton("\u25b6  批量转换")
        self.btn_convert.setObjectName("btn_primary")
        self.btn_convert.setCursor(Qt.PointingHandCursor)
        self.btn_convert.setMinimumHeight(46)
        self.btn_convert.clicked.connect(self._on_convert)
        btn_clear = QPushButton("\u232b  清空")
        btn_clear.setObjectName("btn_danger")
        btn_clear.setCursor(Qt.PointingHandCursor)
        btn_clear.setMinimumHeight(46)
        btn_clear.setFixedWidth(88)
        btn_clear.clicked.connect(self._clear)
        btn_row.addWidget(self.btn_convert)
        btn_row.addWidget(btn_clear)

        root.addWidget(lbl_dir)
        root.addLayout(row_dir)
        root.addWidget(lbl_suffix)
        root.addWidget(self.edit_suffix)
        root.addWidget(self.chk_recursive)
        root.addWidget(self.border_group)
        root.addStretch()
        root.addLayout(btn_row)

    def _browse_dir(self):
        path = QFileDialog.getExistingDirectory(self, "选择目录")
        if path:
            self.edit_dir.setText(path)

    def _clear(self):
        self.edit_dir.clear()
        self.edit_suffix.setText("_3line")
        self.chk_recursive.setChecked(False)

    def _on_convert(self):
        d = self.edit_dir.text().strip()
        if not d:
            QMessageBox.warning(self, "提示", "请先选择目标目录。")
            return
        if not os.path.isdir(d):
            QMessageBox.warning(self, "提示", f"目录不存在：\n{d}")
            return
        suffix = self.edit_suffix.text().strip() or "_3line"
        top, mid, bottom = self.border_group.get_values()
        self.convert_requested.emit({
            "mode": "batch", "input": d, "output": "",
            "overwrite": False,
            "top_pt": top, "mid_pt": mid, "bottom_pt": bottom,
            "suffix": suffix, "recursive": self.chk_recursive.isChecked(),
        })


# ================================================================
#  IssueReportWidget
# ================================================================
class IssueReportWidget(QWidget):
    SEV_ICON  = {"error": "\u25cf", "warning": "\u25cb"}
    SEV_COLOR = {"error": "#FF6B6B", "warning": "#FFB347"}

    def __init__(self, parent=None):
        super().__init__(parent)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(8)

        stat_row = QHBoxLayout()
        self.stat_label = QLabel("尚未检测")
        self.stat_label.setObjectName("lbl_stat")
        self.badge_err  = QLabel("错误 0")
        self.badge_warn = QLabel("警告 0")
        for b, color in [(self.badge_err, "#FF6B6B"), (self.badge_warn, "#FFB347")]:
            b.setStyleSheet(
                f"color:{color};background:transparent;"
                f"border:1px solid {color};border-radius:5px;"
                "padding:2px 8px;font-size:11px;font-weight:700;"
            )
        stat_row.addWidget(self.stat_label)
        stat_row.addStretch()
        stat_row.addWidget(self.badge_err)
        stat_row.addSpacing(6)
        stat_row.addWidget(self.badge_warn)
        layout.addLayout(stat_row)

        self.tree = QTreeWidget()
        self.tree.setAlternatingRowColors(True)
        self.tree.setColumnCount(5)
        self.tree.setHeaderLabels(["严重性", "类别", "需求ID", "位置", "问题描述"])
        self.tree.header().setSectionResizeMode(4, QHeaderView.Stretch)
        self.tree.header().resizeSection(0, 68)
        self.tree.header().resizeSection(1, 72)
        self.tree.header().resizeSection(2, 72)
        self.tree.header().resizeSection(3, 110)
        layout.addWidget(self.tree)

    def load_issues(self, issues: list):
        self.tree.clear()
        errors   = sum(1 for i in issues if i.severity == "error")
        warnings = sum(1 for i in issues if i.severity == "warning")
        self.badge_err.setText(f"错误 {errors}")
        self.badge_warn.setText(f"警告 {warnings}")
        if issues:
            self.stat_label.setText(f"共 {len(issues)} 个格式问题")
            self.stat_label.setStyleSheet("color:#4A8070;font-size:12px;")
        else:
            self.stat_label.setText("\u2714 未发现格式问题")
            self.stat_label.setStyleSheet("color:#00FFB2;font-size:12px;font-weight:700;")
            return

        category_items: dict = {}
        for issue in issues:
            cat = issue.category
            if cat not in category_items:
                parent = QTreeWidgetItem(self.tree, [f"  {cat}", "", "", "", ""])
                parent.setForeground(0, QColor("#4A8070"))
                parent.setExpanded(True)
                category_items[cat] = parent
            parent = category_items[cat]
            icon  = self.SEV_ICON.get(issue.severity, "?")
            color = self.SEV_COLOR.get(issue.severity, "#C8DDD8")
            child = QTreeWidgetItem(parent, [
                f"{icon} {issue.severity}",
                issue.category,
                issue.req_id,
                issue.location,
                issue.message,
            ])
            for col in range(5):
                child.setForeground(col, QColor(color))
            child.setToolTip(4, issue.fix_hint)


# ================================================================
#  FormatWorker
# ================================================================
class FormatWorker(QThread):
    log_signal      = Signal(str, str)
    progress_signal = Signal(int)
    done_signal     = Signal(bool, str)

    def __init__(self, input_path, output_path, options):
        super().__init__()
        self.input_path  = input_path
        self.output_path = output_path
        self.options     = options

    def run(self):
        try:
            from formatter.pipeline import FormattingPipeline, FormatOptions
        except ImportError as e:
            self.log_signal.emit("[导入失败] " + str(e), "error")
            self.done_signal.emit(False, "依赖导入失败，请检查项目结构。")
            return

        self.log_signal.emit("正在读取文档：" + self.input_path, "info")
        self.progress_signal.emit(5)
        try:
            doc = Document(self.input_path)
        except Exception as e:
            self.log_signal.emit("[错误] 无法打开文档：" + str(e), "error")
            self.done_signal.emit(False, str(e))
            return

        opt = FormatOptions(
            page_setup = self.options.get("F1", True),
            fonts      = self.options.get("F2", True),
            headings   = self.options.get("F3", True),
            tables     = self.options.get("F4", True),
            figures    = self.options.get("F5", True),
            formulas   = self.options.get("F6", False),
            references = self.options.get("F7", True),
            abstract   = self.options.get("F8", True),
        )

        def progress_cb(current, total, name):
            pct = 5 + int(current / max(total, 1) * 85)
            self.progress_signal.emit(pct)
            self.log_signal.emit(f"[{current}/{total}] 正在执行：{name}", "info")

        pipeline = FormattingPipeline(doc, opt)
        try:
            logs = pipeline.run(progress_cb=progress_cb)
        except Exception as e:
            self.log_signal.emit("[ERROR] 格式化流程异常：" + str(e), "error")
            self.done_signal.emit(False, str(e))
            return

        for line in logs:
            level = "error" if "ERROR" in line else ("warning" if "[W]" in line else "success")
            self.log_signal.emit(line, level)

        self.progress_signal.emit(95)
        out = self.output_path or str(
            Path(self.input_path).parent / (Path(self.input_path).stem + "_formatted.docx")
        )
        try:
            doc.save(out)
            self.progress_signal.emit(100)
            self.log_signal.emit("文档已保存：" + out, "success")
            self.done_signal.emit(True, "输出文件：\n" + out)
        except Exception as e:
            self.log_signal.emit("[错误] 保存失败：" + str(e), "error")
            self.done_signal.emit(False, str(e))


# ================================================================
#  DetectWorker
# ================================================================
class DetectWorker(QThread):
    log_signal      = Signal(str, str)
    progress_signal = Signal(int)
    done_signal     = Signal(bool, list)

    def __init__(self, input_path):
        super().__init__()
        self.input_path = input_path

    def run(self):
        try:
            from formatter.detector import DocumentDetector
        except ImportError as e:
            self.log_signal.emit("[导入失败] " + str(e), "error")
            self.done_signal.emit(False, [])
            return

        self.log_signal.emit("正在读取文档：" + self.input_path, "info")
        self.progress_signal.emit(10)
        try:
            doc = Document(self.input_path)
        except Exception as e:
            self.log_signal.emit("[错误] 无法打开文档：" + str(e), "error")
            self.done_signal.emit(False, [])
            return

        self.log_signal.emit("正在执行格式检测...", "info")
        self.progress_signal.emit(30)
        try:
            detector = DocumentDetector(doc)
            issues   = detector.detect_all()
            self.progress_signal.emit(100)
            errors   = sum(1 for i in issues if i.severity == "error")
            warnings = sum(1 for i in issues if i.severity == "warning")
            self.log_signal.emit(
                f"检测完成：共 {len(issues)} 个问题（错误 {errors}，警告 {warnings}）",
                "warning" if issues else "success"
            )
            self.done_signal.emit(True, issues)
        except Exception as e:
            self.log_signal.emit("[ERROR] 检测异常：" + str(e), "error")
            self.done_signal.emit(False, [])


# ================================================================
#  ConvertWorker
# ================================================================
class ConvertWorker(QThread):
    log_signal      = Signal(str, str)
    progress_signal = Signal(int)
    done_signal     = Signal(bool, str)

    def __init__(self, mode, input_path, output_path, overwrite,
                 top_pt, mid_pt, bottom_pt, suffix, recursive):
        super().__init__()
        self.mode        = mode
        self.input_path  = input_path
        self.output_path = output_path
        self.overwrite   = overwrite
        self.top_pt      = top_pt
        self.mid_pt      = mid_pt
        self.bottom_pt   = bottom_pt
        self.suffix      = suffix
        self.recursive   = recursive

    def run(self):
        try:
            from three_line_table import convert_file
        except ImportError as e:
            self.log_signal.emit("[导入失败] " + str(e), "error")
            self.done_signal.emit(False, "依赖导入失败，请检查项目结构。")
            return

        kw = dict(top_pt=self.top_pt, mid_pt=self.mid_pt, bottom_pt=self.bottom_pt)
        if self.mode == "single":
            self.log_signal.emit("正在转换：" + self.input_path, "info")
            self.progress_signal.emit(20)
            try:
                out = convert_file(self.input_path,
                                   output_path=self.output_path or None,
                                   overwrite=self.overwrite, **kw)
                self.progress_signal.emit(100)
                self.log_signal.emit("转换成功 -> " + out, "success")
                self.done_signal.emit(True, "输出文件：\n" + out)
            except Exception as e:
                self.progress_signal.emit(0)
                self.log_signal.emit("转换失败：" + str(e), "error")
                self.done_signal.emit(False, str(e))
        else:
            self.log_signal.emit("扫描目录：" + self.input_path, "info")
            self.progress_signal.emit(5)
            pattern = "**/*.docx" if self.recursive else "*.docx"
            files = [
                f for f in Path(self.input_path).glob(pattern)
                if not f.stem.endswith(self.suffix)
            ]
            total = len(files)
            if total == 0:
                self.log_signal.emit("目录中未找到任何 .docx 文件。", "warning")
                self.done_signal.emit(False, "未找到可转换文件。")
                return
            self.log_signal.emit(f"共找到 {total} 个文件，开始转换...", "info")
            ok_cnt, err_cnt = 0, 0
            for idx, f in enumerate(files):
                out = str(f.parent / (f.stem + self.suffix + f.suffix))
                try:
                    convert_file(str(f), out, **kw)
                    self.log_signal.emit(f"[OK]  {f.name}  ->  {Path(out).name}", "success")
                    ok_cnt += 1
                except Exception as e:
                    self.log_signal.emit(f"[ERR] {f.name}：{e}", "error")
                    err_cnt += 1
                self.progress_signal.emit(int((idx + 1) / total * 100))
            summary = f"完成：成功 {ok_cnt} 个，失败 {err_cnt} 个。"
            self.log_signal.emit(summary, "info")
            self.done_signal.emit(err_cnt == 0, summary)


# ================================================================
#  MainWindow
# ================================================================
class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("论文格式化工具")
        self.setMinimumSize(960, 680)
        self._worker: Optional[QThread] = None
        self._setup_ui()

    def _setup_ui(self):
        central = QWidget()
        self.setCentralWidget(central)
        ml = QVBoxLayout(central)
        ml.setContentsMargins(20, 16, 20, 16)
        ml.setSpacing(12)

        # ── 顶部标题栏 ──────────────────────────────────────
        header = QFrame()
        header.setObjectName("header_frame")
        hl = QHBoxLayout(header)
        hl.setContentsMargins(24, 16, 24, 16)
        hl.setSpacing(0)

        # 左侧竖向装饰条
        accent_bar = QFrame()
        accent_bar.setFixedSize(4, 44)
        accent_bar.setStyleSheet(
            "background: qlineargradient(x1:0,y1:0,x2:0,y2:1,"
            "stop:0 #00FFB2, stop:0.5 #00C98A, stop:1 #007A54);"
            "border-radius: 2px;"
        )

        title_col = QVBoxLayout()
        title_col.setSpacing(4)
        lbl_title = QLabel("论文格式化工具")
        lbl_title.setObjectName("lbl_app_title")
        lbl_sub = QLabel("FORMAT DETECTOR  ·  ONE-CLICK FORMATTER  ·  THREE-LINE TABLE")
        lbl_sub.setObjectName("lbl_app_sub")
        title_col.addWidget(lbl_title)
        title_col.addWidget(lbl_sub)

        badge_ver = QLabel("v3  F1~F8")
        badge_ver.setObjectName("lbl_badge")

        badge_lab = QLabel("DEEP NIGHT LAB")
        badge_lab.setObjectName("lbl_badge_amber")

        badge_col = QVBoxLayout()
        badge_col.setSpacing(6)
        badge_col.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        badge_col.addWidget(badge_ver)
        badge_col.addWidget(badge_lab)

        hl.addWidget(accent_bar)
        hl.addSpacing(16)
        hl.addLayout(title_col)
        hl.addStretch()
        hl.addLayout(badge_col)

        # ── 主标签页 ────────────────────────────────────────
        self.tabs = QTabWidget()

        # 全文格式化页（左右分栏）
        fmt_page   = QWidget()
        fmt_layout = QVBoxLayout(fmt_page)
        fmt_layout.setContentsMargins(0, 0, 0, 0)

        splitter = QSplitter(Qt.Horizontal)
        splitter.setHandleWidth(2)

        left_card = QFrame()
        left_card.setObjectName("card")
        left_vl = QVBoxLayout(left_card)
        left_vl.setContentsMargins(0, 0, 0, 0)
        self.panel_format = FormatPanel()
        self.panel_format.format_requested.connect(self._start_format)
        self.panel_format.detect_requested.connect(self._start_detect)
        left_vl.addWidget(self.panel_format)

        right_card = QFrame()
        right_card.setObjectName("card")
        right_vl = QVBoxLayout(right_card)
        right_vl.setContentsMargins(16, 16, 16, 16)
        right_vl.setSpacing(10)
        lbl_report = QLabel("DETECTION REPORT")
        lbl_report.setObjectName("lbl_section")
        self.issue_widget = IssueReportWidget()
        right_vl.addWidget(lbl_report)
        right_vl.addWidget(self.issue_widget)

        splitter.addWidget(left_card)
        splitter.addWidget(right_card)
        splitter.setSizes([400, 560])
        fmt_layout.addWidget(splitter)

        # 三线表页
        three_page   = QWidget()
        three_layout = QVBoxLayout(three_page)
        three_layout.setContentsMargins(0, 0, 0, 0)
        three_tabs = QTabWidget()
        self.panel_single = SingleFilePanel()
        self.panel_batch  = BatchPanel()
        self.panel_single.convert_requested.connect(self._start_convert)
        self.panel_batch.convert_requested.connect(self._start_convert)
        three_tabs.addTab(self.panel_single, "  单文件转换  ")
        three_tabs.addTab(self.panel_batch,  "  批量转换  ")
        three_layout.addWidget(three_tabs)

        self.tabs.addTab(fmt_page,   "  全文格式化  ")
        self.tabs.addTab(three_page, "  三线表转换  ")

        # ── 进度条 ───────────────────────────────────────────
        self.progress = QProgressBar()
        self.progress.setValue(0)
        self.progress.setTextVisible(False)
        self.progress.setFixedHeight(8)

        # ── 日志区 ───────────────────────────────────────────
        log_frame = QFrame()
        log_frame.setObjectName("card")
        log_vl = QVBoxLayout(log_frame)
        log_vl.setContentsMargins(16, 12, 16, 12)
        log_vl.setSpacing(8)

        log_hdr = QHBoxLayout()
        lbl_log = QLabel("RUNTIME LOG")
        lbl_log.setObjectName("lbl_section")
        btn_copy = QPushButton("复制")
        btn_copy.setObjectName("btn_secondary")
        btn_copy.setCursor(Qt.PointingHandCursor)
        btn_copy.setFixedHeight(28)
        btn_copy.clicked.connect(self._copy_log)
        btn_clr = QPushButton("清空")
        btn_clr.setObjectName("btn_danger")
        btn_clr.setCursor(Qt.PointingHandCursor)
        btn_clr.setFixedHeight(28)
        btn_clr.clicked.connect(self._clear_log)
        log_hdr.addWidget(lbl_log)
        log_hdr.addStretch()
        log_hdr.addWidget(btn_copy)
        log_hdr.addSpacing(6)
        log_hdr.addWidget(btn_clr)

        self.log_box = QTextEdit()
        self.log_box.setObjectName("log_box")
        self.log_box.setReadOnly(True)
        self.log_box.setMinimumHeight(80)
        self.log_box.setMaximumHeight(160)
        log_vl.addLayout(log_hdr)
        log_vl.addWidget(self.log_box)

        # ── 状态栏 ───────────────────────────────────────────
        status_row = QHBoxLayout()
        self.lbl_status_dot = QLabel("●")
        self.lbl_status_dot.setStyleSheet("color:#163028;font-size:8px;")
        self.lbl_status = QLabel("就绪")
        self.lbl_status.setObjectName("lbl_status")
        self.lbl_status.setAlignment(Qt.AlignRight)
        status_row.addStretch()
        status_row.addWidget(self.lbl_status_dot)
        status_row.addSpacing(4)
        status_row.addWidget(self.lbl_status)

        ml.addWidget(header,      0)
        ml.addWidget(self.tabs,   5)
        ml.addWidget(self.progress, 0)
        ml.addWidget(log_frame,   2)
        ml.addLayout(status_row,  0)

    # ── 格式化 ──────────────────────────────────────────────
    def _start_format(self, params: dict):
        if self._worker and self._worker.isRunning():
            QMessageBox.information(self, "提示", "任务正在进行中，请稍候...")
            return
        self._set_fmt_buttons_enabled(False)
        self.progress.setValue(0)
        self._set_status("格式化中...", "#FFB347")
        self._log("=" * 52, "info")
        self._worker = FormatWorker(
            input_path  = params["input"],
            output_path = params["output"],
            options     = params["options"],
        )
        self._worker.log_signal.connect(self._log)
        self._worker.progress_signal.connect(self.progress.setValue)
        self._worker.done_signal.connect(self._on_format_done)
        self._worker.start()

    def _on_format_done(self, success: bool, summary: str):
        self._set_fmt_buttons_enabled(True)
        if success:
            self._set_status("格式化完成", "#00FFB2")
            QMessageBox.information(self, "格式化成功", summary)
        else:
            self._set_status("格式化失败", "#FF6B6B")
            QMessageBox.critical(self, "格式化失败", summary)

    # ── 检测 ────────────────────────────────────────────────
    def _start_detect(self, input_path: str):
        if self._worker and self._worker.isRunning():
            QMessageBox.information(self, "提示", "任务正在进行中，请稍候...")
            return
        self._set_fmt_buttons_enabled(False)
        self.progress.setValue(0)
        self._set_status("检测中...", "#38BDF8")
        self._log("=" * 52, "info")
        self._worker = DetectWorker(input_path)
        self._worker.log_signal.connect(self._log)
        self._worker.progress_signal.connect(self.progress.setValue)
        self._worker.done_signal.connect(self._on_detect_done)
        self._worker.start()

    def _on_detect_done(self, success: bool, issues: list):
        self._set_fmt_buttons_enabled(True)
        if success:
            self.issue_widget.load_issues(issues)
            self._set_status(f"检测完成，共 {len(issues)} 个问题", "#00FFB2" if not issues else "#FFB347")
        else:
            self._set_status("检测失败", "#FF6B6B")

    # ── 三线表转换 ──────────────────────────────────────────
    def _start_convert(self, params: dict):
        if self._worker and self._worker.isRunning():
            QMessageBox.information(self, "提示", "任务正在进行中，请稍候...")
            return
        self._set_convert_buttons_enabled(False)
        self.progress.setValue(0)
        self._set_status("转换中...", "#FFB347")
        self._log("=" * 52, "info")
        self._worker = ConvertWorker(
            mode        = params["mode"],
            input_path  = params["input"],
            output_path = params["output"],
            overwrite   = params["overwrite"],
            top_pt      = params["top_pt"],
            mid_pt      = params["mid_pt"],
            bottom_pt   = params["bottom_pt"],
            suffix      = params["suffix"],
            recursive   = params["recursive"],
        )
        self._worker.log_signal.connect(self._log)
        self._worker.progress_signal.connect(self.progress.setValue)
        self._worker.done_signal.connect(self._on_convert_done)
        self._worker.start()

    def _on_convert_done(self, success: bool, summary: str):
        self._set_convert_buttons_enabled(True)
        if success:
            self._set_status("转换完成", "#00FFB2")
            QMessageBox.information(self, "转换成功", summary)
        else:
            self._set_status("转换失败", "#FF6B6B")
            QMessageBox.critical(self, "转换失败", summary)

    # ── 工具方法 ────────────────────────────────────────────
    def _set_fmt_buttons_enabled(self, enabled: bool):
        self.panel_format.btn_format.setEnabled(enabled)
        self.panel_format.btn_detect.setEnabled(enabled)

    def _set_convert_buttons_enabled(self, enabled: bool):
        self.panel_single.btn_convert.setEnabled(enabled)
        self.panel_batch.btn_convert.setEnabled(enabled)

    def _set_status(self, msg: str, dot_color: str = "#163028"):
        self.lbl_status.setText(msg)
        self.lbl_status_dot.setStyleSheet(f"color:{dot_color};font-size:8px;")

    def _log(self, msg: str, level: str = "info"):
        color_map = {
            "info":    "#4A8070",
            "success": "#00C98A",
            "error":   "#FF6B6B",
            "warning": "#FFB347",
        }
        color = color_map.get(level, "#4A8070")
        # 给不同级别加前缀标签
        prefix_map = {
            "info":    "<span style='color:#2A5046;'>[INFO]</span>",
            "success": "<span style='color:#007A54;'>[OK]</span>&nbsp;&nbsp;",
            "error":   "<span style='color:#7A1E1E;'>[ERR]</span>&nbsp;",
            "warning": "<span style='color:#7A5220;'>[WARN]</span>",
        }
        prefix = prefix_map.get(level, "")
        self.log_box.append(f'{prefix} <span style="color:{color};">{msg}</span>')
        sb = self.log_box.verticalScrollBar()
        sb.setValue(sb.maximum())

    def _copy_log(self):
        QApplication.clipboard().setText(self.log_box.toPlainText())
        self._set_status("日志已复制到剪贴板", "#00FFB2")
        QTimer.singleShot(2000, lambda: self._set_status("就绪", "#163028"))

    def _clear_log(self):
        self.log_box.clear()
        self.progress.setValue(0)
        self._set_status("就绪", "#163028")


# ================================================================
#  程序入口
# ================================================================
def main():
    QApplication.setHighDpiScaleFactorRoundingPolicy(
        Qt.HighDpiScaleFactorRoundingPolicy.PassThrough
    )
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    app.setStyleSheet(QSS)
    app.setFont(QFont("Microsoft YaHei UI", 10))

    win = MainWindow()
    screen: QScreen = app.primaryScreen()
    sr = screen.availableGeometry()
    sw, sh = sr.width(), sr.height()
    iw = max(980, int(sw * 0.70))
    ih = max(720, int(sh * 0.82))
    win.resize(iw, ih)
    win.move(sr.left() + (sw - iw) // 2, sr.top() + (sh - ih) // 2)
    win.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
