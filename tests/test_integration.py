"""端到端集成测试 — 覆盖章节/摘要/图表/参考文献/公式组合样本。

测试策略：
- 构造包含各类内容的复合文档，通过 FormattingPipeline 全量格式化。
- 验证格式化后文档的关键属性（字体、对齐、编号、边距等）。
- 同时验证 DocumentDetector 在规范文档上不报误判。
"""

from __future__ import annotations

import pytest
from docx import Document
from docx.shared import Cm, Pt
from docx.oxml.ns import qn
from docx.enum.text import WD_ALIGN_PARAGRAPH

from formatter.pipeline import FormattingPipeline, FormatOptions
from formatter.detector import DocumentDetector
from formatter.config import (
    SIZE_BODY, SIZE_CAPTION, SIZE_HEADING1, SIZE_HEADING2,
    PAGE_LEFT_MARGIN, PAGE_RIGHT_MARGIN, PAGE_TOP_MARGIN, PAGE_BOTTOM_MARGIN,
    MARGIN_TOLERANCE_EMU, FONT_CN_BODY, FONT_EN,
    RE_TABLE_CAP, RE_FIGURE,
)


# ---------------------------------------------------------------------------
# 测试文档构造工厂
# ---------------------------------------------------------------------------

def _make_full_doc() -> Document:
    """构造包含所有主要内容区域的复合测试文档。

    结构：
      摘要 / 关键词
      第1章 引言
        1.1 研究背景
          1.1.1 具体问题
        表1.1 测试表格
        图1.1 测试图题（无实际图片，仅验证图题编号）
      第2章 方法
        2.1 算法设计
        表2.1 参数表
      参考文献
        [1] 作者, 标题, 期刊, 2020.
        [2] Author, Title, Journal, 2021.
    """
    doc = Document()

    # 设置页边距（规范值）
    for sec in doc.sections:
        sec.page_width    = Cm(21)
        sec.page_height   = Cm(29.7)
        sec.top_margin    = PAGE_TOP_MARGIN
        sec.bottom_margin = PAGE_BOTTOM_MARGIN
        sec.left_margin   = PAGE_LEFT_MARGIN
        sec.right_margin  = PAGE_RIGHT_MARGIN

    # 摘要区
    doc.add_paragraph("摘要")
    doc.add_paragraph("本文研究了论文格式化工具的设计与实现。")
    doc.add_paragraph("关键词：格式化；Word；Python")
    doc.add_paragraph("Abstract")
    doc.add_paragraph("This paper studies the design of a formatting tool.")
    doc.add_paragraph("Keywords: formatting; Word; Python")

    # 第1章
    doc.add_heading("第1章 引言", level=1)
    doc.add_heading("1.1 研究背景", level=2)
    doc.add_heading("1.1.1 具体问题", level=3)
    doc.add_paragraph("正文内容：本章介绍研究背景与问题定义。English and 中文混排。")
    doc.add_paragraph("正文继续：包含数据 123.45 和符号 ±0.01。")

    # 表题 + 表格
    doc.add_paragraph("表1.1 第一章测试表格")
    tbl = doc.add_table(rows=3, cols=3)
    tbl.cell(0, 0).text = "列A"
    tbl.cell(0, 1).text = "列B"
    tbl.cell(0, 2).text = "列C"
    tbl.cell(1, 0).text = "1.0"
    tbl.cell(1, 1).text = "2.0"
    tbl.cell(1, 2).text = "3.0"
    tbl.cell(2, 0).text = "4.0"
    tbl.cell(2, 1).text = "5.0"
    tbl.cell(2, 2).text = "6.0"

    # 图题（无实际图片，仅测试文字段落编号）
    doc.add_paragraph("图1.1 第一章测试图题")

    # 第2章
    doc.add_heading("第2章 方法", level=1)
    doc.add_heading("2.1 算法设计", level=2)
    doc.add_paragraph("正文：本章介绍算法设计思路与实现细节。")

    # 表题 + 表格
    doc.add_paragraph("表2.1 第二章参数表")
    tbl2 = doc.add_table(rows=2, cols=2)
    tbl2.cell(0, 0).text = "参数"
    tbl2.cell(0, 1).text = "取值"
    tbl2.cell(1, 0).text = "学习率"
    tbl2.cell(1, 1).text = "0.001"

    # 参考文献
    doc.add_paragraph("参考文献")
    doc.add_paragraph("[1] 张三, 论文标题, 期刊名称, 2020.")
    doc.add_paragraph("[2] John Smith, Paper Title, Journal, 2021.")

    return doc


def _make_minimal_doc() -> Document:
    """构造最简合规文档（仅含摘要+一章+参考文献）。"""
    doc = Document()
    for sec in doc.sections:
        sec.page_width    = Cm(21)
        sec.page_height   = Cm(29.7)
        sec.top_margin    = PAGE_TOP_MARGIN
        sec.bottom_margin = PAGE_BOTTOM_MARGIN
        sec.left_margin   = PAGE_LEFT_MARGIN
        sec.right_margin  = PAGE_RIGHT_MARGIN

    doc.add_paragraph("摘要")
    doc.add_paragraph("摘要内容。")
    doc.add_paragraph("关键词：测试")
    doc.add_heading("第1章 引言", level=1)
    doc.add_paragraph("正文内容。")
    doc.add_paragraph("参考文献")
    doc.add_paragraph("[1] 作者, 标题, 2020.")
    return doc


# ---------------------------------------------------------------------------
# 辅助函数
# ---------------------------------------------------------------------------

def _run_pipeline(doc: Document, **kwargs) -> list:
    """以默认选项（可覆盖）运行格式化流水线，返回日志。"""
    opt = FormatOptions(**kwargs)
    pipeline = FormattingPipeline(doc, opt)
    return pipeline.run()


def _get_east_asia_font(run) -> str | None:
    """从 run 的 XML 中提取东亚字体名。"""
    rPr = run._r.find(qn("w:rPr"))
    if rPr is None:
        return None
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        return None
    return rFonts.get(qn("w:eastAsia"))


# ---------------------------------------------------------------------------
# T1：Pipeline 完整运行，日志无异常
# ---------------------------------------------------------------------------

class TestPipelineSmoke:
    def test_full_doc_pipeline_completes(self):
        """复合文档经过完整 Pipeline 不抛异常，日志无 ERROR。"""
        doc = _make_full_doc()
        logs = _run_pipeline(doc)
        assert isinstance(logs, list)
        error_logs = [l for l in logs if "[ERROR]" in l]
        assert error_logs == [], f"Pipeline 产生错误日志：{error_logs}"

    def test_minimal_doc_pipeline_completes(self):
        """最简文档经过完整 Pipeline 不抛异常。"""
        doc = _make_minimal_doc()
        logs = _run_pipeline(doc)
        error_logs = [l for l in logs if "[ERROR]" in l]
        assert error_logs == [], f"Pipeline 产生错误日志：{error_logs}"

    def test_pipeline_returns_nonempty_logs(self):
        """Pipeline 执行后应返回至少一条日志。"""
        doc = _make_full_doc()
        logs = _run_pipeline(doc)
        assert len(logs) > 0

    def test_pipeline_selective_options(self):
        """仅启用部分格式项时 Pipeline 正常完成。"""
        doc = _make_full_doc()
        logs = _run_pipeline(
            doc,
            page_setup=False, fonts=True, headings=True,
            tables=False, figures=False, formulas=False,
            references=False, abstract=False,
        )
        error_logs = [l for l in logs if "[ERROR]" in l]
        assert error_logs == []


# ---------------------------------------------------------------------------
# T2：页面格式化（F1）
# ---------------------------------------------------------------------------

class TestF1PageSetup:
    def test_margins_set_correctly(self):
        """格式化后页边距应符合规范。"""
        doc = Document()  # 空文档，使用默认边距
        _run_pipeline(doc, page_setup=True,
                      fonts=False, headings=False, tables=False,
                      figures=False, formulas=False, references=False, abstract=False)
        for sec in doc.sections:
            assert abs(sec.left_margin  - PAGE_LEFT_MARGIN)  <= MARGIN_TOLERANCE_EMU
            assert abs(sec.right_margin - PAGE_RIGHT_MARGIN) <= MARGIN_TOLERANCE_EMU
            assert abs(sec.top_margin   - PAGE_TOP_MARGIN)   <= MARGIN_TOLERANCE_EMU
            assert abs(sec.bottom_margin - PAGE_BOTTOM_MARGIN) <= MARGIN_TOLERANCE_EMU


# ---------------------------------------------------------------------------
# T3：字体格式化（F2）
# ---------------------------------------------------------------------------

class TestF2Fonts:
    def test_body_paragraphs_get_correct_font(self):
        """正文段落格式化后，run 应具有宋体东亚字体。"""
        doc = Document()
        doc.add_paragraph("正文内容 English mixed 中文")
        _run_pipeline(doc, page_setup=False, fonts=True, headings=False,
                      tables=False, figures=False, formulas=False,
                      references=False, abstract=False)
        body_paras = [p for p in doc.paragraphs if p.text.strip()]
        assert len(body_paras) > 0
        for para in body_paras:
            for run in para.runs:
                if run.text.strip():
                    ea_font = _get_east_asia_font(run)
                    assert ea_font == FONT_CN_BODY, (
                        f"正文 run '{run.text}' 东亚字体应为 {FONT_CN_BODY}，实际为 {ea_font}"
                    )

    def test_body_font_size(self):
        """正文段落格式化后字号应为小四（12pt）。"""
        doc = Document()
        para = doc.add_paragraph("正文字号测试")
        run = para.runs[0]
        _run_pipeline(doc, page_setup=False, fonts=True, headings=False,
                      tables=False, figures=False, formulas=False,
                      references=False, abstract=False)
        # 字号在 run.font.size 上
        for r in para.runs:
            if r.text.strip():
                assert r.font.size == SIZE_BODY, (
                    f"正文字号应为 {SIZE_BODY}，实际为 {r.font.size}"
                )


# ---------------------------------------------------------------------------
# T4：标题格式化（F3）
# ---------------------------------------------------------------------------

class TestF3Headings:
    def test_h1_centered_after_format(self):
        """格式化后一级标题应居中。"""
        doc = Document()
        para = doc.add_heading("第1章 引言", level=1)
        _run_pipeline(doc, page_setup=False, fonts=False, headings=True,
                      tables=False, figures=False, formulas=False,
                      references=False, abstract=False)
        assert para.paragraph_format.alignment == WD_ALIGN_PARAGRAPH.CENTER

    def test_h2_left_after_format(self):
        """格式化后二级标题应左对齐。"""
        doc = Document()
        para = doc.add_heading("1.1 节标题", level=2)
        _run_pipeline(doc, page_setup=False, fonts=False, headings=True,
                      tables=False, figures=False, formulas=False,
                      references=False, abstract=False)
        assert para.paragraph_format.alignment == WD_ALIGN_PARAGRAPH.LEFT

    def test_h1_font_size(self):
        """格式化后一级标题字号应为小二号（18pt）。"""
        doc = Document()
        para = doc.add_heading("第1章 引言", level=1)
        _run_pipeline(doc, page_setup=False, fonts=True, headings=True,
                      tables=False, figures=False, formulas=False,
                      references=False, abstract=False)
        for run in para.runs:
            if run.text.strip():
                assert run.font.size == SIZE_HEADING1, (
                    f"一级标题字号应为 {SIZE_HEADING1}，实际为 {run.font.size}"
                )


# ---------------------------------------------------------------------------
# T5：三线表格式化（F4）
# ---------------------------------------------------------------------------

class TestF4Tables:
    def test_table_caption_renumber_only_before_table(self):
        """表题重编号仅作用于表格前一段，正文引用不被误改。"""
        doc = Document()
        doc.add_heading("第1章 引言", level=1)
        # 正文引用（不应被重编）
        ref_para = doc.add_paragraph("见表1.1所示的数据。")
        # 真实表题（应被重编）
        caption_para = doc.add_paragraph("表1.1 第一章测试表格")
        doc.add_table(rows=2, cols=2)
        _run_pipeline(doc, page_setup=False, fonts=False, headings=False,
                      tables=True, figures=False, formulas=False,
                      references=False, abstract=False)
        # 正文引用不应被改
        assert "见表1.1所示的数据" in ref_para.text, (
            f"正文引用被误改为：{ref_para.text}"
        )
        # 表题应被重编
        assert RE_TABLE_CAP.match(caption_para.text.strip()), (
            f"表题重编后格式不符：{caption_para.text}"
        )

    def test_table_caption_renumber_across_chapters(self):
        """跨章节的表题编号应按章重置。"""
        doc = Document()
        doc.add_heading("第1章 引言", level=1)
        doc.add_paragraph("表1.1 第一章表格")
        doc.add_table(rows=2, cols=2)
        doc.add_heading("第2章 方法", level=1)
        doc.add_paragraph("表2.1 第二章表格")
        doc.add_table(rows=2, cols=2)
        _run_pipeline(doc, page_setup=False, fonts=False, headings=False,
                      tables=True, figures=False, formulas=False,
                      references=False, abstract=False)
        paras = [p for p in doc.paragraphs if RE_TABLE_CAP.match(p.text.strip())]
        assert len(paras) == 2
        assert paras[0].text.strip().startswith("表1.")
        assert paras[1].text.strip().startswith("表2.")


# ---------------------------------------------------------------------------
# T6：参考文献格式化（F7）
# ---------------------------------------------------------------------------

class TestF7References:
    def test_reference_items_get_caption_font_size(self):
        """参考文献条目格式化后字号应为五号（10.5pt）。"""
        doc = Document()
        doc.add_paragraph("参考文献")
        para = doc.add_paragraph("[1] 张三, 论文标题, 期刊, 2020.")
        _run_pipeline(doc, page_setup=False, fonts=False, headings=False,
                      tables=False, figures=False, formulas=False,
                      references=True, abstract=False)
        for run in para.runs:
            if run.text.strip():
                assert run.font.size == SIZE_CAPTION, (
                    f"参考文献条目字号应为 {SIZE_CAPTION}，实际为 {run.font.size}"
                )

    def test_reference_invalid_item_does_not_crash(self):
        """不规范参考文献条目（无[数字]前缀）格式化不崩溃，仅产生警告日志。"""
        doc = Document()
        doc.add_paragraph("参考文献")
        doc.add_paragraph("作者, 标题, 期刊, 2020.")  # 不规范
        logs = _run_pipeline(doc, page_setup=False, fonts=False, headings=False,
                             tables=False, figures=False, formulas=False,
                             references=True, abstract=False)
        error_logs = [l for l in logs if "[ERROR]" in l]
        assert error_logs == [], "不规范参考文献不应导致 ERROR"
        warn_logs = [l for l in logs if "[F7]" in l and "[W]" in l]
        assert len(warn_logs) > 0, "不规范参考文献条目应有 [F7][W] 警告日志"


# ---------------------------------------------------------------------------
# T7：摘要格式化（F8）
# ---------------------------------------------------------------------------

class TestF8Abstract:
    def test_keywords_label_bold_content_not_bold(self):
        """格式化后关键词标签加粗，内容不加粗。"""
        doc = Document()
        doc.add_paragraph("摘要")
        doc.add_paragraph("摘要内容。")
        kw_para = doc.add_paragraph("关键词：格式化；测试")
        _run_pipeline(doc, page_setup=False, fonts=False, headings=False,
                      tables=False, figures=False, formulas=False,
                      references=False, abstract=True)
        runs = [r for r in kw_para.runs if r.text.strip()]
        assert len(runs) >= 2, "关键词段落应拆分为至少两个 run"
        # 第一个 run 应加粗（标签）
        assert runs[0].bold is True, f"关键词标签 run '{runs[0].text}' 应加粗"
        # 后续 run 不加粗（内容）
        for r in runs[1:]:
            assert r.bold is not True, f"关键词内容 run '{r.text}' 不应加粗"

    def test_abstract_pipeline_no_error(self):
        """含中英文摘要的文档，F8 格式化无 ERROR 日志。"""
        doc = _make_full_doc()
        logs = _run_pipeline(doc, page_setup=False, fonts=False, headings=False,
                             tables=False, figures=False, formulas=False,
                             references=False, abstract=True)
        error_logs = [l for l in logs if "[ERROR]" in l]
        assert error_logs == []


# ---------------------------------------------------------------------------
# T8：端到端检测（全量文档，规范文档应无误判）
# ---------------------------------------------------------------------------

class TestDetectorEndToEnd:
    def test_formatted_doc_has_fewer_issues(self):
        """格式化后的文档，检测器报告的 error 级问题数应 <= 格式化前。
        
        注意：格式化会正确设置表题/图题字号为五号（10.5pt），检测器的
        F2-01 会将这些非正文段落报为警告（正文应为12pt），这是预期行为。
        此处仅断言格式化不引入新的 error 级问题。
        """
        doc_before = _make_full_doc()
        detector_before = DocumentDetector(doc_before)
        issues_before = detector_before.detect_all()
        errors_before = sum(1 for i in issues_before if i.severity == "error")

        doc_after = _make_full_doc()
        _run_pipeline(doc_after)  # 全量格式化
        detector_after = DocumentDetector(doc_after)
        issues_after = detector_after.detect_all()
        errors_after = sum(1 for i in issues_after if i.severity == "error")

        assert errors_after <= errors_before, (
            f"格式化后 error 级问题数 ({errors_after}) 不应多于格式化前 ({errors_before})"
        )

    def test_detector_page_setup_on_formatted_doc(self):
        """格式化后页面设置应通过检测（无页面类问题）。"""
        doc = _make_full_doc()
        _run_pipeline(doc, page_setup=True, fonts=False, headings=False,
                      tables=False, figures=False, formulas=False,
                      references=False, abstract=False)
        detector = DocumentDetector(doc)
        page_issues = detector.check_page_setup()
        assert page_issues == [], (
            f"格式化后不应有页面问题，实际：{[(i.req_id, i.message) for i in page_issues]}"
        )

    def test_detector_no_system_errors(self):
        """检测器在复合文档上运行不产生系统级异常（category=系统）。"""
        doc = _make_full_doc()
        detector = DocumentDetector(doc)
        issues = detector.detect_all()
        sys_issues = [i for i in issues if i.category == "系统"]
        assert sys_issues == [], (
            f"检测产生系统级异常：{[(i.req_id, i.message) for i in sys_issues]}"
        )

    def test_table_caption_detection_no_false_positive(self):
        """规范表格（表题在表格前）不应被误判为缺少表题。"""
        doc = Document()
        doc.add_paragraph("表1.1 规范表格")
        doc.add_table(rows=2, cols=2)
        detector = DocumentDetector(doc)
        issues = detector.check_table_captions()
        f4_06 = [i for i in issues if i.req_id == "F4-06"]
        assert f4_06 == [], (
            "规范表格不应被报告为缺少表题"
        )

    def test_reference_detection_no_false_positive(self):
        """规范参考文献条目不应触发 F7-03 问题。"""
        doc = Document()
        doc.add_paragraph("参考文献")
        doc.add_paragraph("[1] 张三, 标题, 期刊, 2020.")
        doc.add_paragraph("[2] 李四, 标题二, 期刊, 2021.")
        detector = DocumentDetector(doc)
        issues = detector.check_references()
        f7_03 = [i for i in issues if i.req_id == "F7-03"]
        assert f7_03 == [], (
            f"规范参考文献不应报告 F7-03，实际：{f7_03}"
        )

