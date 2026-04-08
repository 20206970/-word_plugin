"""格式检测器单元测试。"""

import pytest
from docx import Document
from docx.shared import Cm

from formatter.detector import DocumentDetector, FormatIssue


def _make_clean_doc() -> Document:
    """创建一个满足所有规范的最简文档（期望0个错误）。"""
    doc = Document()
    # 设置页边距
    for section in doc.sections:
        section.page_width    = Cm(21)
        section.page_height   = Cm(29.7)
        section.top_margin    = Cm(2.5)
        section.bottom_margin = Cm(2.5)
        section.left_margin   = Cm(3.0)
        section.right_margin  = Cm(2.5)
    # 添加摘要
    doc.add_paragraph("摘要")
    doc.add_paragraph("关键词：测试")
    # 添加正文
    doc.add_paragraph("这是正文内容。")
    # 添加参考文献
    doc.add_paragraph("参考文献")
    doc.add_paragraph("[1] 作者, 标题, 期刊, 2020.")
    return doc


def _make_bad_margin_doc() -> Document:
    """创建页边距不规范的文档。"""
    doc = Document()
    for section in doc.sections:
        section.left_margin  = Cm(2.0)  # 应为 3.0cm
        section.right_margin = Cm(3.0)  # 应为 2.5cm
    return doc


class TestPageSetup:
    def test_clean_doc_no_page_issues(self):
        doc = _make_clean_doc()
        detector = DocumentDetector(doc)
        issues = detector.check_page_setup()
        assert len(issues) == 0, f"期望无页面问题，实际：{issues}"

    def test_bad_margin_detected(self):
        doc = _make_bad_margin_doc()
        detector = DocumentDetector(doc)
        issues = detector.check_page_setup()
        assert len(issues) > 0, "应检测到页边距问题"
        categories = {i.category for i in issues}
        assert "页面" in categories


class TestBodyFonts:
    def test_no_issues_on_empty_doc(self):
        doc = Document()
        detector = DocumentDetector(doc)
        issues = detector.check_body_fonts()
        assert issues == []


class TestHeadingLevels:
    def test_no_issues_on_normal_headings(self):
        doc = Document()
        doc.add_heading("第1章 引言", level=1)
        doc.add_heading("1.1 研究背景", level=2)
        detector = DocumentDetector(doc)
        issues = detector.check_heading_levels()
        assert len(issues) == 0


class TestTableCaptions:
    def test_table_without_caption(self):
        doc = Document()
        doc.add_paragraph("正文段落")
        doc.add_table(rows=2, cols=2)
        detector = DocumentDetector(doc)
        issues = detector.check_table_captions()
        assert any(i.req_id == "F4-06" for i in issues)

    def test_table_with_valid_caption(self):
        doc = Document()
        doc.add_paragraph("表1.1 测试表格")
        doc.add_table(rows=2, cols=2)
        detector = DocumentDetector(doc)
        issues = detector.check_table_captions()
        assert all(i.req_id != "F4-06" for i in issues)


class TestReferences:
    def test_missing_ref_section(self):
        doc = Document()
        doc.add_paragraph("正文内容")
        detector = DocumentDetector(doc)
        issues = detector.check_references()
        assert issues == []  # 无参考文献区，静默跳过

    def test_invalid_ref_format(self):
        doc = Document()
        doc.add_paragraph("参考文献")
        doc.add_paragraph("作者, 标题, 2020.")  # 缺少 [数字] 前缀
        detector = DocumentDetector(doc)
        issues = detector.check_references()
        assert any(i.req_id == "F7-03" for i in issues)

    def test_valid_ref_format(self):
        doc = Document()
        doc.add_paragraph("参考文献")
        p = doc.add_paragraph("[1] 作者, 标题, 期刊, 2020.")
        # 设置悬挂缩进
        from docx.shared import Pt
        p.paragraph_format.left_indent       = Pt(21)
        p.paragraph_format.first_line_indent = Pt(-21)
        detector = DocumentDetector(doc)
        issues = detector.check_references()
        format_issues = [i for i in issues if i.req_id == "F7-03"]
        assert len(format_issues) == 0


class TestAbstract:
    def test_missing_abstract(self):
        doc = Document()
        doc.add_paragraph("正文内容")
        detector = DocumentDetector(doc)
        issues = detector.check_abstract()
        assert any(i.req_id == "F8-01" for i in issues)

    def test_present_abstract(self):
        doc = Document()
        doc.add_paragraph("摘要")
        doc.add_paragraph("关键词：测试；关键词")
        detector = DocumentDetector(doc)
        issues = detector.check_abstract()
        # 有摘要，不应有 F8-01 问题
        assert not any(i.req_id == "F8-01" for i in issues)

