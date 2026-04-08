"""代码段格式化器测试。"""

import pytest
from docx import Document

from formatter.code_formatter import CodeFormatter, _CODE_STYLE_NAMES, _MONOSPACE_FONTS


class TestCodeFormatter:
    """代码段格式化测试。"""

    def test_format_returns_logs(self):
        """格式化后应返回日志列表。"""
        doc = Document()
        formatter = CodeFormatter(doc)
        logs = formatter.format()
        assert isinstance(logs, list)

    def test_code_style_names_defined(self):
        """代码样式名集合应正确包含常见名称。"""
        assert "代码" in _CODE_STYLE_NAMES
        assert "code" in _CODE_STYLE_NAMES
        assert "html code" in _CODE_STYLE_NAMES

    def test_monospace_fonts_defined(self):
        """等宽字体集合应包含常见字体。"""
        assert "courier new" in _MONOSPACE_FONTS
        assert "consolas" in _MONOSPACE_FONTS

    def test_no_code_returns_info_log(self):
        """无代码段时应返回信息日志。"""
        doc = Document()
        doc.add_paragraph("普通段落")

        formatter = CodeFormatter(doc)
        logs = formatter.format()

        # 应包含跳过信息
        assert any("[Code]" in log for log in logs)

    def test_is_code_paragraph_by_style(self):
        """应通过样式名识别代码段。"""
        doc = Document()
        para = doc.add_paragraph("print('hello')")
        para.style.name = "代码"

        formatter = CodeFormatter(doc)
        is_code = formatter._is_code_paragraph(para)

        assert is_code is True

    def test_is_code_paragraph_by_font(self):
        """应通过等宽字体识别代码段。"""
        doc = Document()
        para = doc.add_paragraph("const x = 1;")
        run = para.runs[0]
        run.font.name = "Consolas"

        formatter = CodeFormatter(doc)
        is_code = formatter._is_code_paragraph(para)

        assert is_code is True

    def test_format_code_paragraph_no_bold(self):
        """代码段落不应加粗。"""
        doc = Document()
        para = doc.add_paragraph("print('test')")
        para.style.name = "代码"

        formatter = CodeFormatter(doc)
        formatter._format_code_paragraph(para)

        for run in para.runs:
            if run.text.strip():
                assert run.bold is not True, "代码不应加粗"

    def test_has_chinese_detection(self):
        """应能检测中文。"""
        formatter = CodeFormatter(Document())

        assert formatter._has_chinese("你好") is True
        assert formatter._has_chinese("hello") is False
        assert formatter._has_chinese("hello你好") is True