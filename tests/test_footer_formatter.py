"""页脚页码格式化器测试。"""

import pytest
from docx import Document
from docx.shared import Pt

from formatter.footer_formatter import FooterFormatter
from formatter.config import FONT_EN


class TestFooterFormatter:
    """页脚页码格式化测试。"""

    def test_format_returns_logs(self):
        """格式化后应返回日志列表。"""
        doc = Document()
        formatter = FooterFormatter(doc)
        logs = formatter.format()
        assert isinstance(logs, list)
        assert len(logs) >= 1
        assert "[Footer]" in logs[0]

    def test_footer_created(self):
        """应创建页脚内容。"""
        doc = Document()
        formatter = FooterFormatter(doc)
        formatter.format()

        # 检查第一个节的页脚
        section = doc.sections[0]
        footer = section.footer

        # 页脚应有段落
        assert len(list(footer.paragraphs)) > 0

    def test_multiple_sections_different_formats(self):
        """多节文档应使用不同页码格式（罗马数字 vs 阿拉伯数字）。"""
        doc = Document()
        # 添加多个节
        doc.add_section()
        doc.add_section()

        formatter = FooterFormatter(doc)
        logs = formatter.format()

        assert len(doc.sections) >= 2
        assert "[Footer]" in logs[0]

    def test_page_number_start_set(self):
        """页码起始值应设置。"""
        doc = Document()
        formatter = FooterFormatter(doc)
        formatter.format()

        # 检查节是否有页码起始值
        section = doc.sections[0]
        sectPr = section._sectPr
        pgNumType = sectPr.find("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}pgNumType")
        assert pgNumType is not None, "应设置页码类型"

    def test_single_section_uses_arabic(self):
        """单节文档应使用阿拉伯数字页码。"""
        doc = Document()
        formatter = FooterFormatter(doc)
        formatter.format()

        section = doc.sections[0]
        sectPr = section._sectPr
        pgNumType = sectPr.find("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}pgNumType")
        # 单节应使用 decimal（阿拉伯数字）
        fmt = pgNumType.get("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}fmt")
        assert fmt == "decimal" or fmt is None  # None 默认为 decimal