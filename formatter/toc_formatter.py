"""目录格式化器 — 设置目录标题及各级条目的字体、缩进、行距。

规范（2.5 节）：
- 目录标题：小二号黑体，居中，段前 0.8 行，段后 0.5 行，单倍行距
  「目录」两字间空两个中文空格
- 一级条目：四号黑体，居左，1.5 倍行距
- 二/三级条目：宋体小四，居左，左缩进 2 字符（约 2 × 小四字号），1.5 倍行距
- 序号用阿拉伯数字，不含标点，最多三级

识别策略：
  通过段落样式名识别目录区域：
    「目录 1」/「TOC 1」/「toc 1」 → 一级条目
    「目录 2」/「TOC 2」           → 二级条目
    「目录 3」/「TOC 3」           → 三级条目
    文本为「目录」（或含「目  录」）的段落   → 目录标题
"""

from __future__ import annotations

from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH

from .config import FONT_CN_BODY, FONT_CN_HEADING, FONT_EN
from .utils import set_east_asia_font


# 目录条目样式名映射
_TOC_STYLE_LEVEL: dict[str, int] = {
    "目录 1": 1, "toc 1": 1, "TOC 1": 1,
    "目录 2": 2, "toc 2": 2, "TOC 2": 2,
    "目录 3": 3, "toc 3": 3, "TOC 3": 3,
}

# 目录标题样式名
_TOC_TITLE_STYLES = {"目录标题", "TOC Heading", "toc heading"}

# 字号
_SIZE_TOC_TITLE  = Pt(18)   # 小二号
_SIZE_TOC_L1     = Pt(14)   # 四号
_SIZE_TOC_L2_L3  = Pt(12)   # 小四号

# 1.5 倍行距对应的 twips 值（使用 lineRule=auto，line=360）
_LINE_SPACING_15 = 360   # 240 * 1.5


class TocFormatter:
    """F-TOC 目录格式化器。"""

    def __init__(self, doc: Document) -> None:
        self.doc = doc

    def format(self) -> list:
        """格式化目录区域，返回日志列表。"""
        logs: list = []
        title_count = 0
        entry_count = 0

        for para in self.doc.paragraphs:
            style_name = para.style.name if para.style else ""

            # 判断是否是目录标题段落
            if self._is_toc_title(para, style_name):
                self._format_toc_title(para)
                title_count += 1
                continue

            # 判断是否是目录条目
            level = _TOC_STYLE_LEVEL.get(style_name)
            if level is not None:
                self._format_toc_entry(para, level)
                entry_count += 1

        if title_count == 0 and entry_count == 0:
            logs.append("[TOC][I] 未检测到目录段落（无 TOC 1/2/3 样式），已跳过")
        else:
            logs.append(
                f"[TOC] 已格式化目录：标题 {title_count} 个，条目 {entry_count} 个"
            )
        return logs

    # ------------------------------------------------------------------

    def _is_toc_title(self, para, style_name: str) -> bool:
        """判断段落是否为目录标题。"""
        if style_name in _TOC_TITLE_STYLES:
            return True
        # 文本匹配：「目录」或「目　录」（含全角空格）
        text = para.text.replace("\u3000", "").replace(" ", "").strip()
        return text == "目录"

    def _format_toc_title(self, para) -> None:
        """格式化目录标题段落。"""
        # 对齐
        para.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
        # 段前 0.8 行，段后 0.5 行（行 = 单倍行距 = 240 twips）
        para.paragraph_format.space_before = Pt(0.8 * 12)  # 约 0.8 行（基准12pt）
        para.paragraph_format.space_after  = Pt(0.5 * 12)
        # 单倍行距
        self._set_line_spacing_single(para)
        # 字体：黑体小二
        for run in para.runs:
            run.font.size = _SIZE_TOC_TITLE
            run.bold = True
            set_east_asia_font(run, FONT_CN_HEADING, FONT_EN)
        # 若段落无 run（纯样式控制），设置段落默认字体
        self._set_para_font_xml(para, _SIZE_TOC_TITLE, FONT_CN_HEADING, bold=True)

    def _format_toc_entry(self, para, level: int) -> None:
        """格式化目录条目段落。"""
        pf = para.paragraph_format
        # 对齐：左对齐
        pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
        # 段前段后：0
        pf.space_before = Pt(0)
        pf.space_after  = Pt(0)
        # 1.5 倍行距
        self._set_line_spacing_15(para)

        if level == 1:
            # 一级：四号黑体，无缩进
            pf.left_indent = Pt(0)
            for run in para.runs:
                run.font.size = _SIZE_TOC_L1
                run.bold = True
                set_east_asia_font(run, FONT_CN_HEADING, FONT_EN)
            self._set_para_font_xml(para, _SIZE_TOC_L1, FONT_CN_HEADING, bold=True)
        else:
            # 二/三级：小四宋体，左缩进 2 字符（2 × 12pt = 24pt）
            pf.left_indent = Pt(24)
            for run in para.runs:
                run.font.size = _SIZE_TOC_L2_L3
                run.bold = False
                set_east_asia_font(run, FONT_CN_BODY, FONT_EN)
            self._set_para_font_xml(para, _SIZE_TOC_L2_L3, FONT_CN_BODY, bold=False)

    def _set_line_spacing_single(self, para) -> None:
        """设置单倍行距。"""
        pPr = para._p.get_or_add_pPr()
        spacing = pPr.find(qn("w:spacing"))
        if spacing is None:
            spacing = OxmlElement("w:spacing")
            pPr.append(spacing)
        spacing.set(qn("w:line"),     "240")
        spacing.set(qn("w:lineRule"), "auto")

    def _set_line_spacing_15(self, para) -> None:
        """设置 1.5 倍行距。"""
        pPr = para._p.get_or_add_pPr()
        spacing = pPr.find(qn("w:spacing"))
        if spacing is None:
            spacing = OxmlElement("w:spacing")
            pPr.append(spacing)
        spacing.set(qn("w:line"),     str(_LINE_SPACING_15))
        spacing.set(qn("w:lineRule"), "auto")

    def _set_para_font_xml(self, para, size: Pt, cn_font: str, bold: bool) -> None:
        """在段落的 pPr/rPr 中设置默认字体/字号，用于无 run 的情况。"""
        pPr = para._p.get_or_add_pPr()
        rPr = pPr.find(qn("w:rPr"))
        if rPr is None:
            rPr = OxmlElement("w:rPr")
            pPr.append(rPr)
        # 字体
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is None:
            rFonts = OxmlElement("w:rFonts")
            rPr.insert(0, rFonts)
        rFonts.set(qn("w:eastAsia"), cn_font)
        rFonts.set(qn("w:ascii"),    FONT_EN)
        rFonts.set(qn("w:hAnsi"),    FONT_EN)
        # 字号（half-points）
        half_pts = str(int(size.pt * 2))
        sz = rPr.find(qn("w:sz"))
        if sz is None:
            sz = OxmlElement("w:sz")
            rPr.append(sz)
        sz.set(qn("w:val"), half_pts)
        szCs = rPr.find(qn("w:szCs"))
        if szCs is None:
            szCs = OxmlElement("w:szCs")
            rPr.append(szCs)
        szCs.set(qn("w:val"), half_pts)
        # 加粗
        b_elem = rPr.find(qn("w:b"))
        if bold:
            if b_elem is None:
                b_elem = OxmlElement("w:b")
                rPr.append(b_elem)
        else:
            if b_elem is not None:
                rPr.remove(b_elem)

