"""通用工具函数，供各 formatter 模块共享使用。"""

from __future__ import annotations

from typing import Generator, Optional, Union

from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.shared import Pt
from docx.table import Table
from docx.text.paragraph import Paragraph

from .config import HEADING_STYLE_NAMES, RE_HEADING1, RE_HEADING2, RE_HEADING3, RE_HEADING4, SIZE_CAPTION


def iter_block_items(doc: Document) -> Generator[Union[Paragraph, Table], None, None]:
    """按文档顺序依次 yield 段落(Paragraph) 和表格(Table)。"""
    parent = doc.element.body
    for child in parent.iterchildren():
        if child.tag == qn("w:p"):
            yield Paragraph(child, doc)
        elif child.tag == qn("w:tbl"):
            yield Table(child, doc)


def get_paragraph_heading_level(para: Paragraph) -> Optional[int]:
    """获取段落的标题层级（1~4），非标题返回 None。

    优先使用 Word 样式名，其次用正则兜底匹配。
    """
    style_name = para.style.name if para.style else ""
    for level, names in HEADING_STYLE_NAMES.items():
        if style_name in names:
            return level

    # 正则兜底
    text = para.text.strip()
    if RE_HEADING1.match(text):
        return 1
    if RE_HEADING3.match(text):   # 必须在 RE_HEADING2 前检测（更具体）
        return 3
    if RE_HEADING2.match(text):
        return 2
    if RE_HEADING4.match(text):
        return 4
    return None


def set_east_asia_font(run, font_name: str, en_font: str = "Times New Roman") -> None:
    """设置 run 的东亚（中文）字体，同时设置西文字体。"""
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:eastAsia"), font_name)
    rFonts.set(qn("w:ascii"),    en_font)
    rFonts.set(qn("w:hAnsi"),    en_font)


def set_line_spacing_exact(paragraph: Paragraph, pt: float) -> None:
    """设置段落固定行距，单位磅（pt）。1pt = 20 twips。"""
    twips = int(pt * 20)
    pPr = paragraph._p.get_or_add_pPr()
    spacing = pPr.find(qn("w:spacing"))
    if spacing is None:
        spacing = OxmlElement("w:spacing")
        pPr.append(spacing)
    spacing.set(qn("w:line"),     str(twips))
    spacing.set(qn("w:lineRule"), "exact")


def set_hanging_indent(paragraph: Paragraph, chars: float = 2,
                       font_size_pt: float = None) -> None:
    """设置悬挂缩进。chars 为缩进字符数（1字符 ≈ font_size_pt 磅）。
    
    若 font_size_pt 为 None，默认使用 SIZE_CAPTION（五号，10.5pt）。
    """
    if font_size_pt is None:
        font_size_pt = SIZE_CAPTION.pt
    indent_pt = chars * font_size_pt
    pf = paragraph.paragraph_format
    pf.left_indent       = Pt(indent_pt)
    pf.first_line_indent = Pt(-indent_pt)


def is_chinese(char: str) -> bool:
    """判断单个字符是否为中文。"""
    cp = ord(char)
    return (
        0x4E00 <= cp <= 0x9FFF or   # CJK 统一汉字
        0x3400 <= cp <= 0x4DBF or   # CJK 扩展 A
        0x20000 <= cp <= 0x2A6DF or # CJK 扩展 B
        0x2A700 <= cp <= 0x2B73F or # CJK 扩展 C
        0x2B740 <= cp <= 0x2B81F or # CJK 扩展 D
        0xF900 <= cp <= 0xFAFF or   # CJK 兼容汉字
        0x2F800 <= cp <= 0x2FA1F    # CJK 兼容汉字补充
    )

