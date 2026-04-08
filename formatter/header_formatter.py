"""页眉格式化器 — 设置页眉内容、字体和分隔线。

规范（1.4 节）：
- 从郑重声明页起加页眉，使用单线
- 左侧：「东北大学本科生毕业设计（论文）」
- 右侧：「章号 章标题」（随章节变化）
- 字体：五号宋体
- 封面、题名页、空白页不打印页眉

实现策略：
  python-docx 对页眉的支持有限，此处为所有节设置统一页眉。
  右侧章节标题使用"第X章"正则扫描文档，取第一章标题作为静态内容。
  若需动态章节页眉，须借助 Word 域代码（StyleRef），此处以静态方式实现。
"""

from __future__ import annotations

from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH

from .config import FONT_CN_BODY, FONT_EN, RE_HEADING1
from .utils import get_paragraph_heading_level, set_east_asia_font


_HEADER_LEFT  = "东北大学本科生毕业设计（论文）"
_HEADER_FONT_SIZE = Pt(10.5)   # 五号


class HeaderFormatter:
    """F-Header 页眉格式化器。"""

    def __init__(self, doc: Document) -> None:
        self.doc = doc

    def format(self) -> list:
        """为所有节设置页眉，返回日志列表。"""
        logs: list = []
        # 收集各章标题，用于右侧页眉内容（取第一章作为默认值）
        chapter_titles = self._collect_chapter_titles()
        right_text = chapter_titles[0] if chapter_titles else ""

        for sec_idx, section in enumerate(self.doc.sections):
            try:
                self._set_section_header(section, _HEADER_LEFT, right_text)
            except Exception as exc:
                logs.append(f"[Header][W] 第{sec_idx+1}节页眉设置失败：{exc}")

        logs.append(
            f"[Header] 已设置页眉：左侧'{_HEADER_LEFT}'，"
            f"右侧'{right_text}'，五号宋体"
        )
        return logs

    # ------------------------------------------------------------------

    def _collect_chapter_titles(self) -> list[str]:
        """扫描文档，收集所有一级标题文本。"""
        titles = []
        for para in self.doc.paragraphs:
            if get_paragraph_heading_level(para) == 1:
                text = para.text.strip()
                if text:
                    titles.append(text)
        return titles

    def _set_section_header(self, section, left_text: str, right_text: str) -> None:
        """为单个节设置左右分栏页眉，并添加下边框（单线）。"""
        header = section.header
        header.is_linked_to_previous = False

        # 清空原有段落内容
        for para in header.paragraphs:
            for run in para.runs:
                run.text = ""

        # 取第一个段落（若无则添加）
        if header.paragraphs:
            para = header.paragraphs[0]
        else:
            para = header.add_paragraph()

        # 清空段落所有 run
        for run in para.runs:
            run.clear()
        p = para._p
        # 移除所有子 run 节点
        for r in p.findall(qn("w:r")):
            p.remove(r)

        # 设置段落格式：左右分布用制表位实现
        self._set_header_tab(para)

        # 左侧文字
        run_left = para.add_run(left_text)
        self._apply_header_font(run_left)

        # 制表符（跳至右对齐位置）
        run_tab = para.add_run()
        tab_elem = OxmlElement("w:tab")
        run_tab._r.append(tab_elem)
        self._apply_header_font(run_tab)

        # 右侧文字
        run_right = para.add_run(right_text)
        self._apply_header_font(run_right)

        # 添加页眉下边框（单线）
        self._set_header_border(para)

    def _set_header_tab(self, para) -> None:
        """在页眉段落中设置一个右对齐制表位（位于页面右边缘）。"""
        pPr = para._p.get_or_add_pPr()
        tabs_elem = pPr.find(qn("w:tabs"))
        if tabs_elem is None:
            tabs_elem = OxmlElement("w:tabs")
            pPr.append(tabs_elem)
        # 清空旧 tab
        for old in tabs_elem.findall(qn("w:tab")):
            tabs_elem.remove(old)
        # 右对齐 tab，位置约 9000 twips（约 16cm，A4可打印宽度）
        tab = OxmlElement("w:tab")
        tab.set(qn("w:val"), "right")
        tab.set(qn("w:pos"), "9000")
        tabs_elem.append(tab)

    def _apply_header_font(self, run) -> None:
        """设置页眉 run 的字体为五号宋体。"""
        run.font.size = _HEADER_FONT_SIZE
        set_east_asia_font(run, FONT_CN_BODY, FONT_EN)

    def _set_header_border(self, para) -> None:
        """为页眉段落添加下边框（单线，1磅）。"""
        pPr = para._p.get_or_add_pPr()
        pBdr = pPr.find(qn("w:pBdr"))
        if pBdr is None:
            pBdr = OxmlElement("w:pBdr")
            pPr.append(pBdr)
        bottom = pBdr.find(qn("w:bottom"))
        if bottom is None:
            bottom = OxmlElement("w:bottom")
            pBdr.append(bottom)
        bottom.set(qn("w:val"),   "single")
        bottom.set(qn("w:sz"),    "8")    # 1pt = 8 (1/8pt 单位)
        bottom.set(qn("w:space"), "1")
        bottom.set(qn("w:color"), "000000")

