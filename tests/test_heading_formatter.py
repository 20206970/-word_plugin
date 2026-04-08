"""标题层级格式化器单元测试。"""

import pytest
from docx import Document
from docx.oxml.ns import qn
from docx.enum.text import WD_ALIGN_PARAGRAPH

from formatter.heading_formatter import HeadingFormatter
from formatter.utils import get_paragraph_heading_level


class TestGetParagraphHeadingLevel:
    def test_word_style_heading1(self):
        doc = Document()
        para = doc.add_heading("第1章 引言", level=1)
        assert get_paragraph_heading_level(para) == 1

    def test_word_style_heading2(self):
        doc = Document()
        para = doc.add_heading("1.1 节标题", level=2)
        assert get_paragraph_heading_level(para) == 2

    def test_regex_fallback_heading1(self):
        doc = Document()
        para = doc.add_paragraph("第二章 文献综述")
        assert get_paragraph_heading_level(para) == 1

    def test_regex_fallback_heading2(self):
        doc = Document()
        para = doc.add_paragraph("1.1 研究背景")
        assert get_paragraph_heading_level(para) == 2

    def test_regex_fallback_heading3(self):
        doc = Document()
        para = doc.add_paragraph("1.1.1 具体内容")
        assert get_paragraph_heading_level(para) == 3

    def test_body_paragraph_returns_none(self):
        doc = Document()
        para = doc.add_paragraph("这是普通正文段落")
        assert get_paragraph_heading_level(para) is None


class TestHeadingFormatter:
    def test_h1_centered(self):
        doc = Document()
        para = doc.add_heading("第1章 引言", level=1)
        formatter = HeadingFormatter(doc)
        formatter.format()
        assert para.paragraph_format.alignment == WD_ALIGN_PARAGRAPH.CENTER

    def test_h1_page_break_before(self):
        doc = Document()
        para = doc.add_heading("第1章 引言", level=1)
        formatter = HeadingFormatter(doc)
        formatter.format()
        pPr = para._p.find(qn("w:pPr"))
        assert pPr is not None
        pb = pPr.find(qn("w:pageBreakBefore"))
        assert pb is not None, "一级标题应有 pageBreakBefore"

    def test_h2_left_aligned(self):
        doc = Document()
        para = doc.add_heading("1.1 节标题", level=2)
        formatter = HeadingFormatter(doc)
        formatter.format()
        assert para.paragraph_format.alignment == WD_ALIGN_PARAGRAPH.LEFT

    def test_format_returns_logs(self):
        doc = Document()
        doc.add_heading("第1章 引言", level=1)
        formatter = HeadingFormatter(doc)
        logs = formatter.format()
        assert isinstance(logs, list)
        assert len(logs) > 0

