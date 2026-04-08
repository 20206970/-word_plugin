"""页面格式化器 — F1 页面设置（纸张大小、页边距、正文行距）。"""

from __future__ import annotations

from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

from .config import (
    PAGE_WIDTH, PAGE_HEIGHT,
    PAGE_TOP_MARGIN, PAGE_BOTTOM_MARGIN,
    PAGE_LEFT_MARGIN, PAGE_RIGHT_MARGIN,
    LINE_SPACING_PT,
)
from .utils import get_paragraph_heading_level, set_line_spacing_exact


class PageFormatter:
    """F1 页面设置格式化器。"""

    def __init__(self, doc: Document) -> None:
        self.doc = doc

    def format(self) -> list:
        """依次执行页面大小、页边距、正文行距设置，返回日志列表。"""
        logs = []
        self._set_page_size()
        logs.append("[F1] 已设置纸张大小为 A4")
        self._set_margins()
        logs.append(
            f"[F1] 已设置页边距：上/下 {PAGE_TOP_MARGIN/360000:.1f}cm，"
            f"左 {PAGE_LEFT_MARGIN/360000:.1f}cm，右 {PAGE_RIGHT_MARGIN/360000:.1f}cm"
        )
        self._set_body_line_spacing()
        logs.append(f"[F1] 已设置正文固定行距 {LINE_SPACING_PT}pt")
        return logs

    def _set_page_size(self) -> None:
        """遍历所有节，设置 A4 纸张大小。"""
        for section in self.doc.sections:
            section.page_width  = PAGE_WIDTH
            section.page_height = PAGE_HEIGHT

    def _set_margins(self) -> None:
        """遍历所有节，设置页边距。"""
        for section in self.doc.sections:
            section.top_margin    = PAGE_TOP_MARGIN
            section.bottom_margin = PAGE_BOTTOM_MARGIN
            section.left_margin   = PAGE_LEFT_MARGIN
            section.right_margin  = PAGE_RIGHT_MARGIN

    def _set_body_line_spacing(self) -> None:
        """遍历非标题段落，用 XML 写入固定行距（20磅）。"""
        for para in self.doc.paragraphs:
            if get_paragraph_heading_level(para) is not None:
                continue
            if not para.text.strip():
                continue
            set_line_spacing_exact(para, LINE_SPACING_PT)

