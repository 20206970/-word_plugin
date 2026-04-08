"""标题层级格式化器 — F3 标题样式、对齐、分页符、段间距。"""

from __future__ import annotations

import re

from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt

from .config import (
    FONT_CN_HEADING, FONT_CN_BODY, FONT_EN,
    SIZE_HEADING1, SIZE_HEADING2, SIZE_HEADING3, SIZE_HEADING4,
)
from .utils import get_paragraph_heading_level, set_east_asia_font


# 编号与正文之间应为两个西文空格
_TWO_SPACES = "  "  # 两个半角空格

# 各级标题编号正则（用于检测/补充间距）
_RE_HEADING_NUM = {
    1: re.compile(r'^(第\s*[\d一二三四五六七八九十]+\s*章)(\S)'),
    2: re.compile(r'^(\d+\.\d+)(\S)'),
    3: re.compile(r'^(\d+\.\d+\.\d+)(\S)'),
    4: re.compile(r'^(\(\d+\))(\S)'),
}

# 每个层级的格式规则
# space_before/after 单位：磅（基于对应字号 × 倍数）
_HEADING_RULES = {
    1: dict(
        cn_font=FONT_CN_HEADING, size=SIZE_HEADING1, bold=True,
        align=WD_ALIGN_PARAGRAPH.CENTER, page_break=True, indent=None,
        space_before=Pt(0.8 * SIZE_HEADING1.pt),
        space_after =Pt(0.5 * SIZE_HEADING1.pt),
    ),
    2: dict(
        cn_font=FONT_CN_HEADING, size=SIZE_HEADING2, bold=True,
        align=WD_ALIGN_PARAGRAPH.LEFT, page_break=False, indent=None,
        space_before=Pt(0.5 * SIZE_HEADING2.pt),
        space_after =Pt(0.5 * SIZE_HEADING2.pt),
    ),
    3: dict(
        cn_font=FONT_CN_HEADING, size=SIZE_HEADING3, bold=True,
        align=WD_ALIGN_PARAGRAPH.LEFT, page_break=False, indent=None,
        space_before=Pt(0.5 * SIZE_HEADING3.pt),
        space_after =Pt(0.5 * SIZE_HEADING3.pt),
    ),
    4: dict(
        cn_font=FONT_CN_BODY, size=SIZE_HEADING4, bold=False,
        align=WD_ALIGN_PARAGRAPH.LEFT, page_break=False,
        indent=Pt(SIZE_HEADING4.pt * 2),
        space_before=None, space_after=None,
    ),
}


class HeadingFormatter:
    """F3 标题层级格式化器。"""

    def __init__(self, doc: Document) -> None:
        self.doc = doc

    def format(self) -> list:
        count = {1: 0, 2: 0, 3: 0, 4: 0}
        for para in self.doc.paragraphs:
            level = get_paragraph_heading_level(para)
            if level is None or level not in _HEADING_RULES:
                continue
            rule = _HEADING_RULES[level]
            self._apply_rule(para, rule, level)
            count[level] += 1

        logs = [
            f"[F3] 已格式化标题：一级 {count[1]} 个，二级 {count[2]} 个，"
            f"三级 {count[3]} 个，四级 {count[4]} 个"
        ]
        return logs

    def _apply_rule(self, para, rule: dict, level: int) -> None:
        pf = para.paragraph_format

        # 1. 对齐
        pf.alignment = rule["align"]

        # 2. 段前/段后间距
        if rule["space_before"] is not None:
            pf.space_before = rule["space_before"]
        if rule["space_after"] is not None:
            pf.space_after = rule["space_after"]

        # 3. 单倍行距
        self._set_line_spacing_single(para)

        # 4. 缩进（四级标题）
        if rule["indent"] is not None:
            pf.left_indent = rule["indent"]

        # 5. 分页符（一级标题前）
        if rule["page_break"]:
            self._set_page_break_before(para)

        # 6. 字体
        for run in para.runs:
            run.bold = rule["bold"]
            run.font.size = rule["size"]
            set_east_asia_font(run, rule["cn_font"], FONT_EN)

        # 7. 补充编号与名称之间的两个西文空格
        self._fix_heading_spacing(para, level)

    def _fix_heading_spacing(self, para, level: int) -> None:
        """确保标题编号与名称之间有两个西文空格。

        规范：「1  绪论」、「1.1  国内外现状」（编号后空两个西文空格）。
        若检测到编号后直接跟着非空格字符，则插入两个空格。
        """
        pattern = _RE_HEADING_NUM.get(level)
        if pattern is None:
            return
        full_text = para.text
        m = pattern.match(full_text)
        if not m:
            return  # 已有空格或不匹配，跳过

        # 直接重建段落文本：编号 + 两个空格 + 剩余文字
        num_part  = m.group(1)          # 编号部分，如 「1.1」
        rest_part = full_text[m.end(1):]  # 空格+名称，或直接名称
        # 去掉编号后已有的空格，统一补充两个西文空格
        rest_part = rest_part.lstrip(" ")
        new_text  = num_part + _TWO_SPACES + rest_part

        # 将新文本写回第一个 run，清空其余 run
        runs = para.runs
        if not runs:
            return
        runs[0].text = new_text
        for run in runs[1:]:
            run.text = ""

    @staticmethod
    def _set_page_break_before(para) -> None:
        """向段落 pPr 写入 pageBreakBefore 元素。"""
        pPr = para._p.get_or_add_pPr()
        existing = pPr.find(qn("w:pageBreakBefore"))
        if existing is None:
            pb = OxmlElement("w:pageBreakBefore")
            pPr.append(pb)

    @staticmethod
    def _set_line_spacing_single(para) -> None:
        """设置单倍行距。"""
        pPr = para._p.get_or_add_pPr()
        spacing = pPr.find(qn("w:spacing"))
        if spacing is None:
            spacing = OxmlElement("w:spacing")
            pPr.append(spacing)
        spacing.set(qn("w:line"),     "240")
        spacing.set(qn("w:lineRule"), "auto")
