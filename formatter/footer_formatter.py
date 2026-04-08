"""页码格式化器 — 设置页脚页码格式与装饰符。

规范（1.3 节）：
- 郑重声明～目录：罗马数字（Ⅰ、Ⅱ……）
- 正文起：阿拉伯数字（1、2……）
- 字体：五号 Times New Roman，底端居中
- 格式：数字两侧各加「—」，如 -1-
"""

from __future__ import annotations

from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH

from .config import FONT_EN


_FOOTER_FONT_SIZE = Pt(10.5)  # 五号
_DASH = "—"


class FooterFormatter:
    """F-Footer 页码格式化器。"""

    def __init__(self, doc: Document) -> None:
        self.doc = doc

    def format(self) -> list:
        """为所有节设置页脚页码，返回日志列表。"""
        logs: list = []
        sections = list(self.doc.sections)
        total = len(sections)

        for sec_idx, section in enumerate(sections):
            try:
                # 第1节（郑重声明~目录）用罗马数字，其余用阿拉伯数字
                use_roman = (sec_idx == 0 and total > 1)
                self._set_section_footer(section, use_roman=use_roman)
            except Exception as exc:
                logs.append(f"[Footer][W] 第{sec_idx+1}节页码设置失败：{exc}")

        logs.append(
            f"[Footer] 已设置页码：底端居中，五号 Times New Roman，"
            f"格式 {_DASH}1{_DASH}，共{total}节"
        )
        return logs

    # ------------------------------------------------------------------

    def _set_section_footer(self, section, use_roman: bool) -> None:
        """为单个节设置页脚。"""
        footer = section.footer
        footer.is_linked_to_previous = False

        # 取第一个段落
        if footer.paragraphs:
            para = footer.paragraphs[0]
        else:
            para = footer.add_paragraph()

        # 清空段落内容
        p = para._p
        for r in p.findall(qn("w:r")):
            p.remove(r)
        for fld in p.findall(qn("w:fldSimple")):
            p.remove(fld)

        # 居中对齐
        para.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER

        # 左侧「—」
        run_l = para.add_run(_DASH)
        self._apply_footer_font(run_l)

        # PAGE 域代码
        self._insert_page_field(para, use_roman)

        # 右侧「—」
        run_r = para.add_run(_DASH)
        self._apply_footer_font(run_r)

        # 设置页码起始值
        self._set_page_number_start(section, start=1, use_roman=use_roman)

    def _insert_page_field(self, para, use_roman: bool) -> None:
        """在段落中插入 PAGE 域代码 XML。"""
        p = para._p

        r_begin = OxmlElement("w:r")
        self._set_run_font_xml(r_begin)
        fld_begin = OxmlElement("w:fldChar")
        fld_begin.set(qn("w:fldCharType"), "begin")
        r_begin.append(fld_begin)
        p.append(r_begin)

        r_instr = OxmlElement("w:r")
        self._set_run_font_xml(r_instr)
        instr = OxmlElement("w:instrText")
        instr.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        instr.text = " PAGE \\* ROMAN " if use_roman else " PAGE "
        r_instr.append(instr)
        p.append(r_instr)

        r_sep = OxmlElement("w:r")
        fld_sep = OxmlElement("w:fldChar")
        fld_sep.set(qn("w:fldCharType"), "separate")
        r_sep.append(fld_sep)
        p.append(r_sep)

        r_val = OxmlElement("w:r")
        self._set_run_font_xml(r_val)
        t_val = OxmlElement("w:t")
        t_val.text = "I" if use_roman else "1"
        r_val.append(t_val)
        p.append(r_val)

        r_end = OxmlElement("w:r")
        fld_end = OxmlElement("w:fldChar")
        fld_end.set(qn("w:fldCharType"), "end")
        r_end.append(fld_end)
        p.append(r_end)

    def _set_run_font_xml(self, r_elem) -> None:
        """为 XML run 元素设置五号 Times New Roman 字体属性。"""
        rPr = OxmlElement("w:rPr")
        sz = OxmlElement("w:sz")
        sz.set(qn("w:val"), "21")  # 五号 = 10.5pt = 21 half-points
        szCs = OxmlElement("w:szCs")
        szCs.set(qn("w:val"), "21")
        rFonts = OxmlElement("w:rFonts")
        rFonts.set(qn("w:ascii"),    FONT_EN)
        rFonts.set(qn("w:hAnsi"),    FONT_EN)
        rFonts.set(qn("w:eastAsia"), FONT_EN)
        rPr.append(rFonts)
        rPr.append(sz)
        rPr.append(szCs)
        r_elem.insert(0, rPr)

    def _apply_footer_font(self, run) -> None:
        """设置页脚 run 的字体为五号 Times New Roman。"""
        run.font.size = _FOOTER_FONT_SIZE
        rPr = run._r.get_or_add_rPr()
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is None:
            rFonts = OxmlElement("w:rFonts")
            rPr.insert(0, rFonts)
        rFonts.set(qn("w:ascii"),    FONT_EN)
        rFonts.set(qn("w:hAnsi"),    FONT_EN)
        rFonts.set(qn("w:eastAsia"), FONT_EN)

    def _set_page_number_start(self, section, start: int, use_roman: bool) -> None:
        """通过节的 pgNumType XML 设置页码起始值与格式。"""
        sectPr = section._sectPr
        pgNumType = sectPr.find(qn("w:pgNumType"))
        if pgNumType is None:
            pgNumType = OxmlElement("w:pgNumType")
            sectPr.append(pgNumType)
        pgNumType.set(qn("w:start"), str(start))
        if use_roman:
            pgNumType.set(qn("w:fmt"), "upperRoman")
        else:
            pgNumType.set(qn("w:fmt"), "decimal")
