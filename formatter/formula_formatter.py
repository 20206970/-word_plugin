"""公式编号格式化器 — F6 识别 OMML 公式段落，追加制表位右对齐编号。

编号格式：[公式内容] <居中tab> <右对齐tab>(章号.序号)
制表位设置：
  - 中点居中 tab：页面可用宽度 1/2 处（约 8.25 cm，基于左边距 3cm、右边距 2cm、A4 宽 21cm）
  - 右边距右对齐 tab：页面可用宽度处（约 16.0 cm）
"""

from __future__ import annotations

from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.shared import Cm, Pt

from .config import (
    PAGE_WIDTH, PAGE_LEFT_MARGIN, PAGE_RIGHT_MARGIN,
    FONT_EN, SIZE_BODY,
)
from .utils import get_paragraph_heading_level, set_east_asia_font

_OMML_TAGS = {
    "{http://schemas.openxmlformats.org/officeDocument/2006/math}oMath",
    "{http://schemas.openxmlformats.org/officeDocument/2006/math}oMathPara",
}

# 可用页面宽度 = 纸张宽 - 左边距 - 右边距（EMU）
_TEXT_WIDTH_EMU = PAGE_WIDTH - PAGE_LEFT_MARGIN - PAGE_RIGHT_MARGIN

# 制表位位置（单位：twips，1 EMU = 1440/914400 twips，即除以 635）
_TAB_CENTER_TWIPS = int(_TEXT_WIDTH_EMU / 2 / 635)   # 中点居中 tab
_TAB_RIGHT_TWIPS  = int(_TEXT_WIDTH_EMU / 635)        # 右对齐 tab


def _is_formula_paragraph(para) -> bool:
    """检查段落 XML 是否含 OMML 公式标志。"""
    for child in para._p.iter():
        if child.tag in _OMML_TAGS:
            return True
    return False


def _set_formula_tabs(para) -> None:
    """为公式段落设置两个制表位：中点居中 tab + 右对齐 tab。

    XML 结构：
    <w:pPr>
      <w:tabs>
        <w:tab w:val="center" w:pos="{center_pos}"/>
        <w:tab w:val="right"  w:pos="{right_pos}"/>
      </w:tabs>
    </w:pPr>
    """
    pPr = para._p.get_or_add_pPr()

    # 移除已有的 tabs 元素，重新写入
    old_tabs = pPr.find(qn("w:tabs"))
    if old_tabs is not None:
        pPr.remove(old_tabs)

    tabs = OxmlElement("w:tabs")

    # 居中制表位（用于公式居中）
    tab_center = OxmlElement("w:tab")
    tab_center.set(qn("w:val"), "center")
    tab_center.set(qn("w:pos"), str(_TAB_CENTER_TWIPS))
    tabs.append(tab_center)

    # 右对齐制表位（用于编号右对齐）
    tab_right = OxmlElement("w:tab")
    tab_right.set(qn("w:val"), "right")
    tab_right.set(qn("w:pos"), str(_TAB_RIGHT_TWIPS))
    tabs.append(tab_right)

    pPr.append(tabs)


class FormulaFormatter:
    """F6 公式编号格式化器（默认关闭，理工科论文按需开启）。"""

    def __init__(self, doc: Document) -> None:
        self.doc = doc

    def format(self) -> list:
        chapter = 0
        formula_seq = 0
        count = 0

        for para in self.doc.paragraphs:
            level = get_paragraph_heading_level(para)
            if level == 1:
                chapter += 1
                formula_seq = 0
                continue

            if not _is_formula_paragraph(para):
                continue

            formula_seq += 1
            label = f"({chapter}.{formula_seq})"

            try:
                # 1. 设置制表位（中点居中 + 右对齐）
                _set_formula_tabs(para)

                # 2. 追加「\t编号」run，字体与正文一致
                # 注意：前面已有公式内容，追加 \t 使编号跳到右对齐制表位
                label_run = para.add_run("\t" + label)
                label_run.font.size = SIZE_BODY
                set_east_asia_font(label_run, FONT_CN_BODY, FONT_EN)

                count += 1
            except Exception:
                pass

        return [f"[F6] 已为 {count} 个公式段落追加右对齐编号"]
