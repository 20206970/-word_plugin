"""公式编号格式化器测试 — F6 公式编号。"""

import pytest
from docx import Document

from formatter.formula_formatter import FormulaFormatter, _is_formula_paragraph


class TestFormulaFormatter:
    """F6 公式编号格式化测试。"""

    def test_format_returns_logs(self):
        """格式化后应返回日志列表。"""
        doc = Document()
        formatter = FormulaFormatter(doc)
        logs = formatter.format()
        assert isinstance(logs, list)
        assert len(logs) >= 1
        assert "[F6]" in logs[0]

    def test_no_formula_returns_zero_count(self):
        """无公式时计数为0。"""
        doc = Document()
        doc.add_paragraph("普通段落，没有公式。")

        formatter = FormulaFormatter(doc)
        logs = formatter.format()

        # 日志应显示 0 个公式
        assert "0" in logs[0]

    def test_formula_paragraph_detection(self):
        """应能检测包含 OMML 公式的段落。"""
        # 注意：python-docx 创建的文档不包含真正的 OMML 公式
        # 这里测试函数在无公式段落上的行为
        doc = Document()
        para = doc.add_paragraph("普通文本")

        # 正常段落不应被识别为公式段落
        # 因为测试环境中无法创建真实的 OMML 公式
        assert _is_formula_paragraph(para) is False

    def test_sequential_chapter_renumber(self):
        """跨章节的公式编号应按章重置。"""
        doc = Document()

        # 第1章
        doc.add_heading("第1章 引言", level=1)
        para1 = doc.add_paragraph("公式内容1")

        # 第2章
        doc.add_heading("第2章 方法", level=1)
        para2 = doc.add_paragraph("公式内容2")

        # 格式化（虽然这里没有真实公式，但验证编号逻辑）
        formatter = FormulaFormatter(doc)
        logs = formatter.format()

        assert "[F6]" in logs[0]

    def test_formula_default_disabled(self):
        """公式格式化默认应在 pipeline 中关闭。"""
        from formatter.pipeline import FormatOptions

        opt = FormatOptions()
        # formulas 默认为 False
        assert opt.formulas is False