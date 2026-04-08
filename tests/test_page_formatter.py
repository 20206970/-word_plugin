"""页面格式化器测试 — F1 页面设置（纸张大小、页边距、行距）。"""

import pytest
from docx import Document
from docx.shared import Cm, Pt

from formatter.page_formatter import PageFormatter
from formatter.config import (
    PAGE_WIDTH, PAGE_HEIGHT,
    PAGE_TOP_MARGIN, PAGE_BOTTOM_MARGIN,
    PAGE_LEFT_MARGIN, PAGE_RIGHT_MARGIN,
    LINE_SPACING_PT,
)
from formatter.utils import get_paragraph_heading_level


class TestPageFormatter:
    """F1 页面设置格式化测试。"""

    def test_format_returns_logs(self):
        """格式化后应返回非空日志列表。"""
        doc = Document()
        formatter = PageFormatter(doc)
        logs = formatter.format()
        assert isinstance(logs, list)
        assert len(logs) > 0
        assert "[F1]" in logs[0]

    def test_page_size_set_to_a4(self):
        """格式化后纸张大小应为 A4。"""
        doc = Document()
        formatter = PageFormatter(doc)
        formatter.format()
        for section in doc.sections:
            # 使用容差比较（允许 ±1cm 的误差）
            assert abs(section.page_width - PAGE_WIDTH) < 36000  # 约 0.1cm
            assert abs(section.page_height - PAGE_HEIGHT) < 36000

    def test_margins_set_correctly(self):
        """格式化后页边距应符合规范。"""
        doc = Document()
        formatter = PageFormatter(doc)
        formatter.format()
        for section in doc.sections:
            # 使用容差比较（允许 ±1% 的误差）
            tolerance = 10000  # EMU 单位
            assert abs(section.top_margin - PAGE_TOP_MARGIN) < tolerance
            assert abs(section.bottom_margin - PAGE_BOTTOM_MARGIN) < tolerance
            assert abs(section.left_margin - PAGE_LEFT_MARGIN) < tolerance
            assert abs(section.right_margin - PAGE_RIGHT_MARGIN) < tolerance

    def test_body_line_spacing_set(self):
        """正文段落应设置固定行距。"""
        doc = Document()
        # 添加正文段落（非标题）
        doc.add_paragraph("这是正文内容。")
        doc.add_paragraph("这是另一段正文。")

        formatter = PageFormatter(doc)
        formatter.format()

        # 验证正文段落行距已设置
        for para in doc.paragraphs:
            if get_paragraph_heading_level(para) is None and para.text.strip():
                # 检查 XML 中是否设置了固定行距
                pPr = para._p.get_or_add_pPr()
                spacing = pPr.find("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}spacing")
                assert spacing is not None, "正文段落应设置行距"
                line = spacing.get("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}line")
                expected_twips = int(LINE_SPACING_PT * 20)
                assert line == str(expected_twips), f"行距应为 {expected_twips} twips"

    def test_heading_paragraph_skipped(self):
        """标题段落不应设置正文行距。"""
        doc = Document()
        doc.add_heading("第1章 测试标题", level=1)

        formatter = PageFormatter(doc)
        formatter.format()

        # 标题段落不应被修改
        para = doc.paragraphs[0]
        pPr = para._p.get_or_add_pPr()
        spacing = pPr.find("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}spacing")
        # 标题不应有固定行距设置
        if spacing is not None:
            line = spacing.get("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}line")
            assert line is None or line != str(LINE_SPACING_PT * 20)

    def test_multiple_sections_all_formatted(self):
        """多节文档所有节都应格式化。"""
        doc = Document()
        # 添加新节
        doc.add_section()
        doc.add_section()

        formatter = PageFormatter(doc)
        formatter.format()

        assert len(doc.sections) == 3
        for section in doc.sections:
            # 使用容差比较
            assert abs(section.page_width - PAGE_WIDTH) < 36000
            assert abs(section.page_height - PAGE_HEIGHT) < 36000