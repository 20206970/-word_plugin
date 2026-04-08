"""摘要与关键词格式化器 — F8。"""

from __future__ import annotations

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.shared import Pt

from .config import (
    FONT_CN_BODY, FONT_CN_HEADING, FONT_EN,
    SIZE_BODY, SIZE_HEADING1,
    RE_ABSTRACT_CN, RE_ABSTRACT_EN, RE_KEYWORDS_CN, RE_KEYWORDS_EN,
    LINE_SPACING_PT,
)
from .utils import get_paragraph_heading_level, set_east_asia_font, set_line_spacing_exact


class AbstractFormatter:
    """F8 摘要与关键词格式化器。"""

    def __init__(self, doc: Document) -> None:
        self.doc = doc

    def format(self) -> list:
        paras = self.doc.paragraphs
        logs = []
        in_abstract = False
        count = 0
        last_abstract_body_idx = -1   # 记录最后一个摘要正文段落的索引

        for idx, para in enumerate(paras):
            text = para.text.strip()

            # 检测摘要标题行（中英文）
            if RE_ABSTRACT_CN.match(text) or RE_ABSTRACT_EN.match(text):
                in_abstract = True
                self._format_abstract_title(para, text)
                logs.append(f"[F8] 已格式化摘要标题：{text}")
                continue

            if not in_abstract:
                continue

            # 遇到一级标题时结束摘要区
            if get_paragraph_heading_level(para) == 1:
                in_abstract = False
                continue

            if not text:
                continue

            # 中文关键词行
            if RE_KEYWORDS_CN.match(text):
                self._ensure_blank_line_before(paras, idx)
                self._format_keywords_cn(para, text)
                logs.append("[F8] 已格式化中文关键词行")
                continue

            # 英文关键词行
            if RE_KEYWORDS_EN.match(text):
                self._ensure_blank_line_before(paras, idx)
                self._format_keywords_en(para, text)
                logs.append("[F8] 已格式化英文关键词行")
                continue

            # 摘要正文：宋体小四，首行缩进 2 字符，固定行距
            self._format_abstract_body(para)
            last_abstract_body_idx = idx
            count += 1

        logs.append(f"[F8] 已格式化 {count} 个摘要正文段落")
        return logs

    # ------------------------------------------------------------------

    def _format_abstract_title(self, para, text: str) -> None:
        """摘要标题：黑体小二号加粗居中，段前0.8行，段后0.5行，单倍行距。"""
        para.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
        # 段前 0.8 行（以小二号18pt为基准）
        para.paragraph_format.space_before = Pt(0.8 * 18)
        para.paragraph_format.space_after  = Pt(0.5 * 18)
        # 单倍行距
        self._set_line_spacing_single(para)
        for run in para.runs:
            run.bold = True
            run.font.size = SIZE_HEADING1
            set_east_asia_font(run, FONT_CN_HEADING, FONT_EN)

    def _format_abstract_body(self, para) -> None:
        """摘要正文：宋体小四，首行缩进2字符，固定行距。"""
        pf = para.paragraph_format
        # 首行缩进 2 字符（2 × 小四 12pt）
        pf.first_line_indent = Pt(SIZE_BODY.pt * 2)
        pf.space_before = Pt(0)
        pf.space_after  = Pt(0)
        set_line_spacing_exact(para, LINE_SPACING_PT)
        for run in para.runs:
            run.font.size = SIZE_BODY
            set_east_asia_font(run, FONT_CN_BODY, FONT_EN)

    def _format_keywords_cn(self, para, text: str) -> None:
        """中文关键词段落：「关键词：」黑体小四，内容宋体小四，固定行距。"""
        import re
        m = RE_KEYWORDS_CN.match(text)
        if not m:
            return
        label = m.group(0)                          # 「关键词：」
        keywords_raw = text[m.end():]               # 内容部分
        keywords_content = re.sub(r'[;；,，]\s*', '；', keywords_raw.strip())

        # 清空所有 run
        p = para._p
        for r in p.findall(qn("w:r")):
            p.remove(r)

        # run_label：黑体小四加粗
        run_label = para.add_run(label)
        run_label.bold = True
        run_label.font.size = SIZE_BODY
        set_east_asia_font(run_label, FONT_CN_HEADING, FONT_EN)  # 黑体

        # run_content：宋体小四不加粗
        run_content = para.add_run(keywords_content)
        run_content.bold = False
        run_content.font.size = SIZE_BODY
        set_east_asia_font(run_content, FONT_CN_BODY, FONT_EN)

        # 段落格式
        para.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
        para.paragraph_format.first_line_indent = Pt(0)
        para.paragraph_format.space_before = Pt(0)
        para.paragraph_format.space_after  = Pt(0)
        set_line_spacing_exact(para, LINE_SPACING_PT)

    def _format_keywords_en(self, para, text: str) -> None:
        """英文关键词段落：「Key words:」Times New Roman 小四加粗，内容不加粗。"""
        import re
        m = RE_KEYWORDS_EN.match(text)
        if not m:
            return
        label = m.group(0)
        keywords_raw = text[m.end():]
        keywords_content = re.sub(r'[;；]\s*', '; ', keywords_raw.strip())

        # 清空所有 run
        p = para._p
        for r in p.findall(qn("w:r")):
            p.remove(r)

        # run_label：Times New Roman 小四加粗
        run_label = para.add_run(label)
        run_label.bold = True
        run_label.font.size = SIZE_BODY
        set_east_asia_font(run_label, FONT_EN, FONT_EN)

        # run_content：Times New Roman 小四不加粗
        run_content = para.add_run(keywords_content)
        run_content.bold = False
        run_content.font.size = SIZE_BODY
        set_east_asia_font(run_content, FONT_EN, FONT_EN)

        para.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
        para.paragraph_format.first_line_indent = Pt(0)
        para.paragraph_format.space_before = Pt(0)
        para.paragraph_format.space_after  = Pt(0)
        set_line_spacing_exact(para, LINE_SPACING_PT)

    def _ensure_blank_line_before(self, paras, kw_idx: int) -> None:
        """确保关键词段落前有空行（space_before 设为一行高度）。

        实现：将关键词段落的 space_before 设为 LINE_SPACING_PT，
        等效于与上一个摘要正文段落之间空一行。
        """
        para = paras[kw_idx]
        # 用 space_before 模拟空一行（LINE_SPACING_PT 磅）
        para.paragraph_format.space_before = Pt(LINE_SPACING_PT)

    def _set_line_spacing_single(self, para) -> None:
        """设置单倍行距。"""
        pPr = para._p.get_or_add_pPr()
        spacing = pPr.find(qn("w:spacing"))
        if spacing is None:
            spacing = OxmlElement("w:spacing")
            pPr.append(spacing)
        spacing.set(qn("w:line"),     "240")
        spacing.set(qn("w:lineRule"), "auto")
        # 清除 exact 行距
        for attr in [qn("w:before"), qn("w:after")]:
            pass  # space_before/after 已通过 paragraph_format 设置
