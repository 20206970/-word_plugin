"""目录格式化器测试。"""

import pytest
from docx import Document

from formatter.toc_formatter import TocFormatter


class TestTocFormatter:
    """目录格式化测试。"""

    def test_format_returns_logs(self):
        """格式化后应返回日志列表。"""
        doc = Document()
        formatter = TocFormatter(doc)
        logs = formatter.format()
        assert isinstance(logs, list)

    def test_toc_title_recognition(self):
        """应能识别目录标题。"""
        doc = Document()
        para = doc.add_paragraph("目录")

        formatter = TocFormatter(doc)
        is_title = formatter._is_toc_title(para, "")

        assert is_title is True

    def test_toc_entry_recognition(self):
        """应能识别目录条目样式。"""
        # 测试样式名识别逻辑
        from formatter.toc_formatter import _TOC_STYLE_LEVEL

        assert _TOC_STYLE_LEVEL.get("目录 1") == 1
        assert _TOC_STYLE_LEVEL.get("TOC 2") == 2
        assert _TOC_STYLE_LEVEL.get("toc 3") == 3

    def test_no_toc_returns_info_log(self):
        """无目录时应返回信息日志。"""
        doc = Document()
        doc.add_paragraph("普通段落")

        formatter = TocFormatter(doc)
        logs = formatter.format()

        # 应包含跳过信息
        assert any("[TOC]" in log for log in logs)

    def test_format_toc_title_alignment(self):
        """目录标题应居中对齐。"""
        doc = Document()
        para = doc.add_paragraph("目录")
        # 模拟 TOC 标题样式
        from docx.enum.text import WD_ALIGN_PARAGRAPH

        formatter = TocFormatter(doc)
        formatter._format_toc_title(para)

        assert para.paragraph_format.alignment == WD_ALIGN_PARAGRAPH.CENTER

    def test_format_toc_l1_entry(self):
        """一级目录条目应左对齐、无缩进。"""
        doc = Document()
        para = doc.add_paragraph("第1章 引言")

        formatter = TocFormatter(doc)
        formatter._format_toc_entry(para, level=1)

        from docx.enum.text import WD_ALIGN_PARAGRAPH
        assert para.paragraph_format.alignment == WD_ALIGN_PARAGRAPH.LEFT

    def test_format_toc_l2_entry(self):
        """二级目录条目应有缩进。"""
        doc = Document()
        para = doc.add_paragraph("1.1 节标题")

        formatter = TocFormatter(doc)
        formatter._format_toc_entry(para, level=2)

        # 二级应有左缩进
        left_indent = para.paragraph_format.left_indent
        assert left_indent is not None and left_indent.pt > 0