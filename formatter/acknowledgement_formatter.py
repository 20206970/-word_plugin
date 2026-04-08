"""致谢格式化器。

规范（4.3 节）：
- 格式同正文：宋体小四，固定值 23 磅行距，首行缩进 2 字符
- 「致谢」标题：黑体小二号，居中，段前 0.8 行，段后 0.5 行，单倍行距

识别策略：
  找到文本为「致谢」或「致谢语」的段落，对其后直至下一个一级标题（或文档结尾）
  的所有段落应用正文格式。
"""

from __future__ import annotations

import re

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.shared import Pt

from .config import FONT_CN_BODY, FONT_CN_HEADING, FONT_EN, SIZE_BODY, SIZE_HEADING1, LINE_SPACING_PT
from .utils import get_paragraph_heading_level, set_east_asia_font, set_line_spacing_exact

_RE_ACK = re.compile(r'^致谢[语]?$')


class AcknowledgementFormatter:
    """致谢章节格式化器。"""

    def __init__(self, doc: Document) -> None:
        self.doc = doc

    def format(self) -> list:
        logs: list = []
        paras = self.doc.paragraphs
        ack_start = None

        # 找「致谢」标题段落
        for idx, para in enumerate(paras):
            if _RE_ACK.match(para.text.strip()):
                ack_start = idx
                break

        if ack_start is None:
            logs.append("[Ack][I] 未检测到致谢章节，已跳过")
            return logs

        count = 0
        for idx in range(ack_start, len(paras)):
            para = paras[idx]
            text = para.text.strip()

            # 致谢标题本身
            if idx == ack_start:
                self._format_ack_title(para)
                logs.append(f"[Ack] 已格式化致谢标题：{text}")
                continue

            # 遇到下一个一级标题（如参考文献之后的附录等）则停止
            if get_paragraph_heading_level(para) == 1:
                break

            if not text:
                continue

            # 致谢正文：同正文格式
            self._format_ack_body(para)
            count += 1

        logs.append(f"[Ack] 已格式化致谢正文 {count} 个段落")
        return logs

    # ------------------------------------------------------------------

    def _format_ack_title(self, para) -> None:
        """致谢标题：黑体小二号，居中，段前 0.8 行，段后 0.5 行，单倍行距。"""
        para.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
        para.paragraph_format.space_before = Pt(0.8 * SIZE_HEADING1.pt)
        para.paragraph_format.space_after  = Pt(0.5 * SIZE_HEADING1.pt)
        self._set_line_spacing_single(para)
        for run in para.runs:
            run.bold = True
            run.font.size = SIZE_HEADING1
            set_east_asia_font(run, FONT_CN_HEADING, FONT_EN)

    def _format_ack_body(self, para) -> None:
        """致谢正文：宋体小四，首行缩进 2 字符，固定行距 23 磅。"""
        pf = para.paragraph_format
        pf.first_line_indent = Pt(SIZE_BODY.pt * 2)
        pf.space_before = Pt(0)
        pf.space_after  = Pt(0)
        set_line_spacing_exact(para, LINE_SPACING_PT)
        for run in para.runs:
            run.font.size = SIZE_BODY
            set_east_asia_font(run, FONT_CN_BODY, FONT_EN)

    @staticmethod
    def _set_line_spacing_single(para) -> None:
        pPr = para._p.get_or_add_pPr()
        spacing = pPr.find(qn("w:spacing"))
        if spacing is None:
            spacing = OxmlElement("w:spacing")
            pPr.append(spacing)
        spacing.set(qn("w:line"),     "240")
        spacing.set(qn("w:lineRule"), "auto")

