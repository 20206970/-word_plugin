"""通用工具函数，供各 formatter 模块共享使用。"""

from __future__ import annotations

import re
from typing import Generator, List, Optional, Pattern, Tuple, Union

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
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


def set_line_spacing_single(paragraph: Paragraph) -> None:
    """设置段落单倍行距。

    统一的单倍行距设置方法，避免在多个 formatter 中重复实现。
    """
    pPr = paragraph._p.get_or_add_pPr()
    spacing = pPr.find(qn("w:spacing"))
    if spacing is None:
        spacing = OxmlElement("w:spacing")
        pPr.append(spacing)
    spacing.set(qn("w:line"), "240")
    spacing.set(qn("w:lineRule"), "auto")


def set_paragraph_font(
    para: Paragraph,
    cn_font: str,
    en_font: str,
    size,
    bold: bool = False
) -> None:
    """设置段落中所有 run 的字体。

    统一的字体设置方法，避免在多个 formatter 中重复实现。
    """
    for run in para.runs:
        run.font.size = size
        run.bold = bold
        set_east_asia_font(run, cn_font, en_font)


def clear_paragraph_runs(para: Paragraph) -> None:
    """清空段落中的所有 run。

    统一的 run 清理方法，避免直接操作 XML 的重复代码。
    """
    p = para._p
    for r in p.findall(qn("w:r")):
        p.remove(r)


def renumber_captions(
    doc: Document,
    caption_pattern: Pattern,
    prefix: str,
    target_indices: set[int],
) -> List[str]:
    """通用的图/表题重编号函数。

    Args:
        doc: Document 对象
        caption_pattern: 编译后的正则表达式，用于匹配图/表题
        prefix: "图" 或 "表"
        target_indices: 需要重编号的段落索引集合

    Returns:
        日志消息列表
    """
    from .config import FONT_CN_BODY, FONT_EN, SIZE_CAPTION

    chapter = 0
    seq = 0
    renamed = 0

    items_list = list(iter_block_items(doc))

    for i, item in enumerate(items_list):
        if isinstance(item, Paragraph):
            level = get_paragraph_heading_level(item)
            if level == 1:
                chapter += 1
                seq = 0

            # 仅处理目标索引位置且匹配图/表题格式的段落
            if i in target_indices:
                text = item.text.strip()
                m = caption_pattern.match(text)
                if m:
                    seq += 1
                    caption_body = text[m.end():].strip()
                    new_text = f"{prefix}{chapter}.{seq} {caption_body}"

                    # 清空并重建文本
                    for run in item.runs:
                        run.text = ""
                    if item.runs:
                        item.runs[0].text = new_text
                    else:
                        item.add_run(new_text)

                    # 格式化图/表题字体
                    for run in item.runs:
                        run.font.size = SIZE_CAPTION
                        set_east_asia_font(run, FONT_CN_BODY, FONT_EN)

                    item.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    renamed += 1

    return [f"[F{4 if prefix == '表' else 5}] 已重编号 {renamed} 个{prefix}题"]

