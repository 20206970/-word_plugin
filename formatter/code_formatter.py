"""程序代码段格式化器。

规范（3.5 节）：
- 代码字体：五号 Times New Roman
- 中文注释字体：五号宋体
- 段前：0 行，段后：0 行
- 行距：单倍行距
- 不加黑（不加粗）

识别策略：
  通过段落样式名识别代码块：
    「代码」/「Code」/「HTML Code」/「Preformatted Text」等样式名
  或段落所有 run 的字体均为等宽字体（Courier New / Consolas / Lucida Console）。
"""

from __future__ import annotations

from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.shared import Pt

from .config import FONT_CN_BODY, FONT_EN
from .utils import set_east_asia_font


# 代码块样式名集合（不区分大小写匹配）
_CODE_STYLE_NAMES = {
    "代码", "code", "html code", "preformatted text",
    "程序代码", "source code", "verbatim",
}

# 常见等宽字体（用于字体识别兜底）
_MONOSPACE_FONTS = {
    "courier new", "consolas", "lucida console", "monaco",
    "menlo", "inconsolata", "source code pro", "fira code",
}

_CODE_FONT_SIZE = Pt(10.5)  # 五号


class CodeFormatter:
    """程序代码段格式化器。"""

    def __init__(self, doc: Document) -> None:
        self.doc = doc

    def format(self) -> list:
        """格式化所有代码段落，返回日志列表。"""
        logs: list = []
        count = 0

        for para in self.doc.paragraphs:
            if not self._is_code_paragraph(para):
                continue
            self._format_code_paragraph(para)
            count += 1

        if count == 0:
            logs.append("[Code][I] 未检测到代码段落（无代码样式），已跳过")
        else:
            logs.append(f"[Code] 已格式化 {count} 个代码段落")
        return logs

    # ------------------------------------------------------------------

    def _is_code_paragraph(self, para) -> bool:
        """判断段落是否为代码段。"""
        style_name = (para.style.name if para.style else "").lower()
        if style_name in _CODE_STYLE_NAMES:
            return True
        # 兜底：所有非空 run 的字体均为等宽字体
        runs = [r for r in para.runs if r.text.strip()]
        if not runs:
            return False
        return all(
            (r.font.name or "").lower() in _MONOSPACE_FONTS
            for r in runs
        )

    def _format_code_paragraph(self, para) -> None:
        """格式化单个代码段落。"""
        pf = para.paragraph_format
        # 段前/段后：0
        pf.space_before = Pt(0)
        pf.space_after  = Pt(0)
        # 单倍行距
        self._set_line_spacing_single(para)

        for run in para.runs:
            # 不加粗
            run.bold = False
            run.font.size = _CODE_FONT_SIZE
            # 判断是否含中文（注释行）
            if self._has_chinese(run.text):
                # 中文注释：五号宋体
                set_east_asia_font(run, FONT_CN_BODY, FONT_EN)
            else:
                # 纯代码：五号 Times New Roman
                set_east_asia_font(run, FONT_EN, FONT_EN)

    def _has_chinese(self, text: str) -> bool:
        """判断文本是否含中文字符。"""
        return any(0x4E00 <= ord(c) <= 0x9FFF for c in text)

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

