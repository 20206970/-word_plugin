"""字体格式化器单元测试。"""

import pytest
from docx import Document
from docx.shared import Pt

from formatter.font_formatter import (
    format_body_fonts,
    format_heading_fonts,
    _split_run_by_charset,
    set_run_font,
)
from formatter.utils import is_chinese
from formatter.config import FONT_EN, FONT_CN_BODY, SIZE_BODY


class TestIsChineseUtil:
    def test_chinese_char(self):
        assert is_chinese("中") is True
        assert is_chinese("文") is True

    def test_english_char(self):
        assert is_chinese("a") is False
        assert is_chinese("Z") is False
        assert is_chinese("0") is False

    def test_punctuation(self):
        assert is_chinese("。") is False  # 中文标点不在 CJK 统一汉字区


class TestSplitRunByCharset:
    def test_pure_chinese_no_split(self):
        """纯中文 run 不应被拆分。"""
        doc = Document()
        para = doc.add_paragraph("纯中文内容")
        run = para.runs[0]
        result = _split_run_by_charset(run)
        assert len(result) == 1
        assert result[0].text == "纯中文内容"

    def test_pure_english_no_split(self):
        """纯英文 run 不应被拆分。"""
        doc = Document()
        para = doc.add_paragraph("pure english")
        run = para.runs[0]
        result = _split_run_by_charset(run)
        assert len(result) == 1
        assert result[0].text == "pure english"

    def test_pure_digits_no_split(self):
        """纯数字 run 不应被拆分。"""
        doc = Document()
        para = doc.add_paragraph("123456")
        run = para.runs[0]
        result = _split_run_by_charset(run)
        assert len(result) == 1

    def test_empty_run_no_split(self):
        """空 run 直接返回，不拆分。"""
        doc = Document()
        para = doc.add_paragraph("")
        run = para.add_run("")
        result = _split_run_by_charset(run)
        assert len(result) == 1

    def test_mixed_cn_en_splits(self):
        """中英混排应被拆分为多个 run。"""
        doc = Document()
        para = doc.add_paragraph("中文English混排")
        run = para.runs[0]
        result = _split_run_by_charset(run)
        assert len(result) >= 2
        # 拆分后文本拼接应等于原文
        combined = "".join(r.text for r in result)
        assert combined == "中文English混排"

    def test_mixed_en_cn_splits(self):
        """英文开头的中英混排也应被正确拆分。"""
        doc = Document()
        para = doc.add_paragraph("Hello世界")
        run = para.runs[0]
        result = _split_run_by_charset(run)
        assert len(result) >= 2
        combined = "".join(r.text for r in result)
        assert combined == "Hello世界"

    def test_mixed_preserves_bold(self):
        """中英混排拆分后，所有子 run 应继承粗体属性。"""
        doc = Document()
        para = doc.add_paragraph()
        run = para.add_run("中文English")
        run.bold = True
        result = _split_run_by_charset(run)
        assert len(result) >= 2
        for r in result:
            assert r.bold is True, f"子 run '{r.text}' 未继承粗体属性"

    def test_mixed_preserves_italic(self):
        """中英混排拆分后，所有子 run 应继承斜体属性。"""
        doc = Document()
        para = doc.add_paragraph()
        run = para.add_run("测试italic")
        run.italic = True
        result = _split_run_by_charset(run)
        assert len(result) >= 2
        for r in result:
            assert r.italic is True, f"子 run '{r.text}' 未继承斜体属性"

    def test_mixed_preserves_underline(self):
        """中英混排拆分后，所有子 run 应继承下划线属性。"""
        doc = Document()
        para = doc.add_paragraph()
        run = para.add_run("下划线underline")
        run.underline = True
        result = _split_run_by_charset(run)
        assert len(result) >= 2
        for r in result:
            assert r.underline is True, f"子 run '{r.text}' 未继承下划线属性"

    def test_mixed_preserves_font_size(self):
        """中英混排拆分后，所有子 run 应继承字号属性。"""
        doc = Document()
        para = doc.add_paragraph()
        run = para.add_run("字号FontSize")
        run.font.size = Pt(14)
        result = _split_run_by_charset(run)
        assert len(result) >= 2
        for r in result:
            assert r.font.size == Pt(14), f"子 run '{r.text}' 未继承字号"

    def test_mixed_with_spaces_preserves_text(self):
        """含空格的中英混排，拆分后文本拼接应完整。"""
        doc = Document()
        para = doc.add_paragraph("中文 English 内容")
        run = para.runs[0]
        result = _split_run_by_charset(run)
        combined = "".join(r.text for r in result)
        assert combined == "中文 English 内容"

    def test_multiple_mixed_segments(self):
        """多段交替中英文，拆分后文本完整且顺序正确。"""
        doc = Document()
        original = "ABC中文DEF汉字GHI"
        para = doc.add_paragraph(original)
        run = para.runs[0]
        result = _split_run_by_charset(run)
        combined = "".join(r.text for r in result)
        assert combined == original
        assert len(result) >= 3


class TestFormatBodyFonts:
    def test_applies_to_body_paragraphs(self):
        doc = Document()
        doc.add_paragraph("正文内容 test content")
        logs = format_body_fonts(doc)
        assert len(logs) == 1
        assert "正文段落" in logs[0]

    def test_skips_headings(self):
        doc = Document()
        doc.add_heading("第1章 标题", level=1)
        doc.add_paragraph("正文段落")
        logs = format_body_fonts(doc)
        # 只有1个正文段落被处理
        assert "1 个正文段落" in logs[0]


class TestFormatHeadingFonts:
    def test_applies_to_headings(self):
        doc = Document()
        doc.add_heading("第1章 引言", level=1)
        doc.add_heading("1.1 背景", level=2)
        logs = format_heading_fonts(doc)
        assert "标题段落" in logs[0]
        assert "2 个" in logs[0]

