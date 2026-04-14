"""三线表格式化器 — F4 三线表边框、字体、表题编号。"""

from __future__ import annotations

from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt
from docx.table import Table
from docx.text.paragraph import Paragraph

from .config import (
    FONT_CN_BODY, FONT_EN,
    SIZE_CAPTION,
    RE_TABLE_CAP,
)
from .utils import (
    get_paragraph_heading_level,
    set_east_asia_font,
    iter_block_items,
    renumber_captions,
    set_paragraph_font,
)
from three_line_table import apply_three_line_table


class TableFormatter:
    """F4 三线表格式化器。"""

    def __init__(self, doc: Document) -> None:
        self.doc = doc

    def format(self) -> list:
        logs = []
        logs.extend(self._apply_all_three_line())
        logs.extend(self._format_all_table_fonts())
        logs.extend(self._format_all_table_alignment())
        logs.extend(self._renumber_table_captions())
        return logs

    # ------------------------------------------------------------------

    def _apply_all_three_line(self) -> list:
        count = 0
        for table in self.doc.tables:
            try:
                apply_three_line_table(table)
                count += 1
            except Exception:
                pass
        return [f"[F4] 已将 {count} 个表格转换为三线表"]

    def _format_all_table_fonts(self) -> list:
        count = 0
        for table in self.doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for para in cell.paragraphs:
                        set_paragraph_font(para, FONT_CN_BODY, FONT_EN, SIZE_CAPTION)
            count += 1
        return [f"[F4] 已格式化 {count} 个表格内字体（宋体/Times New Roman 五号）"]

    def _format_all_table_alignment(self) -> list:
        """表格整体居中；所有单元格内容居中对齐。"""
        count = 0
        for table in self.doc.tables:
            # 整体（表格块）居中
            tbl = table._tbl
            tblPr = tbl.find(qn("w:tblPr"))
            if tblPr is not None:
                jc = tblPr.find(qn("w:jc"))
                if jc is None:
                    jc = OxmlElement("w:jc")
                    tblPr.append(jc)
                jc.set(qn("w:val"), "center")

            # 所有单元格内容居中（XML 层直接写入，绕过样式覆盖）
            for row in table.rows:
                for cell in row.cells:
                    for para in cell.paragraphs:
                        pPr = para._p.get_or_add_pPr()
                        jc_p = pPr.find(qn("w:jc"))
                        if jc_p is None:
                            jc_p = OxmlElement("w:jc")
                            pPr.append(jc_p)
                        jc_p.set(qn("w:val"), "center")
            count += 1
        return [f"[F4] 已设置 {count} 个表格对齐"]

    def _renumber_table_captions(self) -> list:
        """按「表章号.序号」格式重编号表题。

        严格策略：仅对"表格前一段"进行重编，避免误改正文引用。
        """
        # 第一遍：收集所有表格前一段的位置
        items_list = list(iter_block_items(self.doc))
        table_caption_indices = set()
        for i, item in enumerate(items_list):
            if isinstance(item, Table) and i > 0:
                prev_item = items_list[i - 1]
                if isinstance(prev_item, Paragraph):
                    table_caption_indices.add(i - 1)

        # 第二遍：使用通用的重编号函数
        logs = renumber_captions(
            self.doc,
            RE_TABLE_CAP,
            "表",
            table_caption_indices,
        )
        return [logs[0].replace("]", "]（仅限表格前一段）")]
