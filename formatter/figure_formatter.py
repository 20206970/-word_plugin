"""插图格式化器 — F5 图片居中、图题编号与字体。"""

from __future__ import annotations

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.table import Table
from docx.text.paragraph import Paragraph

from .config import (
    FONT_CN_BODY, FONT_EN,
    SIZE_CAPTION,
    RE_FIGURE,
)
from .utils import get_paragraph_heading_level, set_east_asia_font, iter_block_items

_BLIP_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"


class FigureFormatter:
    """F5 插图格式化器。"""

    def __init__(self, doc: Document) -> None:
        self.doc = doc

    def format(self) -> list:
        logs = []
        logs.extend(self._center_figures())
        logs.extend(self._renumber_figure_captions())
        return logs

    # ------------------------------------------------------------------

    def _center_figures(self) -> list:
        """将含图片的段落设置为居中对齐。"""
        count = 0
        for para in self.doc.paragraphs:
            if para._p.find(f".//{{{_BLIP_NS}}}blip") is not None:
                para.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
                count += 1
        return [f"[F5] 已将 {count} 个图片段落设为居中"]

    def _renumber_figure_captions(self) -> list:
        """按「图章号.序号」格式重编号图题。

        严格策略：优先只处理"图片后紧邻段落"的图题，避免误改正文引用。
        具体：第一遍收集图片段落后紧邻段落的索引；第二遍仅对这些位置
        的段落进行重编。
        """
        chapter = 0
        fig_seq = 0
        renamed = 0

        # 第一遍：收集所有图片段落后紧邻段落的位置
        items_list = list(iter_block_items(self.doc))
        figure_caption_indices = set()
        for i, item in enumerate(items_list):
            if isinstance(item, Paragraph):
                if item._p.find(f".//{{{_BLIP_NS}}}blip") is not None:
                    # 当前段落含图片，检查下一段落是否为图题
                    if i + 1 < len(items_list):
                        next_item = items_list[i + 1]
                        if isinstance(next_item, Paragraph):
                            figure_caption_indices.add(i + 1)

        # 第二遍：遍历所有 block，仅对图片后紧邻段落进行重编
        for i, item in enumerate(items_list):
            if isinstance(item, Paragraph):
                level = get_paragraph_heading_level(item)
                if level == 1:
                    chapter += 1
                    fig_seq = 0

                # 仅当该段落是图片后紧邻段落，且匹配图题格式时，才进行重编
                if i in figure_caption_indices:
                    text = item.text.strip()
                    m = RE_FIGURE.match(text)
                    if m:
                        fig_seq += 1
                        caption_body = text[m.end():].strip()
                        new_text = f"图{chapter}.{fig_seq} {caption_body}"
                        for run in item.runs:
                            run.text = ""
                        if item.runs:
                            item.runs[0].text = new_text
                        else:
                            item.add_run(new_text)
                        # 格式化图题字体
                        for run in item.runs:
                            run.font.size = SIZE_CAPTION
                            set_east_asia_font(run, FONT_CN_BODY, FONT_EN)
                        item.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
                        renamed += 1

        return [f"[F5] 已重编号 {renamed} 个图题（仅限图片后紧邻段落）"]

