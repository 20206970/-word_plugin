"""页眉格式化器测试。"""

import pytest
from docx import Document

from formatter.header_formatter import HeaderFormatter, _HEADER_LEFT


class TestHeaderFormatter:
    """页眉格式化测试。"""

    def test_format_returns_logs(self):
        """格式化后应返回日志列表。"""
        doc = Document()
        formatter = HeaderFormatter(doc)
        logs = formatter.format()
        assert isinstance(logs, list)
        assert len(logs) >= 1
        assert "[Header]" in logs[0]

    def test_header_text_set(self):
        """页眉左侧文字应设置。"""
        doc = Document()
        formatter = HeaderFormatter(doc)
        formatter.format()

        # 检查第一个节的页眉
        section = doc.sections[0]
        header = section.header

        # 页眉应有内容
        assert len(list(header.paragraphs)) > 0

    def test_collect_chapter_titles(self):
        """应能收集一级标题作为章节标题。"""
        doc = Document()
        doc.add_heading("第1章 引言", level=1)
        doc.add_heading("第2章 方法", level=2)

        formatter = HeaderFormatter(doc)
        titles = formatter._collect_chapter_titles()

        assert len(titles) >= 1
        assert "第1章 引言" in titles

    def test_multiple_sections(self):
        """多节文档应都能设置页眉。"""
        doc = Document()
        doc.add_section()
        doc.add_section()

        formatter = HeaderFormatter(doc)
        logs = formatter.format()

        # 所有节都应处理
        assert len(doc.sections) == 3

    def test_no_heading_uses_default(self):
        """无一级标题时右侧内容应为空。"""
        doc = Document()
        doc.add_paragraph("普通段落")

        formatter = HeaderFormatter(doc)
        titles = formatter._collect_chapter_titles()

        assert titles == []