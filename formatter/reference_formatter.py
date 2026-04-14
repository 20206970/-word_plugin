"""参考文献格式化器 — F7 标题与条目格式化。"""

from __future__ import annotations

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH

from .config import (
    FONT_CN_BODY, FONT_CN_HEADING, FONT_EN,
    SIZE_BODY, SIZE_CAPTION, SIZE_HEADING1,
    RE_REF_ITEM,
)
from .utils import (
    get_paragraph_heading_level,
    set_east_asia_font,
    set_line_spacing_exact,
    set_hanging_indent,
)


class ReferenceFormatter:
    """F7 参考文献格式化器。"""

    def __init__(self, doc: Document) -> None:
        self.doc = doc

    def format(self) -> list:
        paras = self.doc.paragraphs
        ref_start = None
        for idx, para in enumerate(paras):
            if para.text.strip() == "参考文献":
                ref_start = idx
                break

        if ref_start is None:
            return ["[F7] 未找到参考文献段落，跳过"]

        logs = []
        # 0. 在参考文献标题前插入分页符
        heading_para = paras[ref_start]
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn as _qn
        pPr = heading_para._p.get_or_add_pPr()
        pb = pPr.find(_qn("w:pageBreakBefore"))
        if pb is None:
            pb = OxmlElement("w:pageBreakBefore")
            pPr.append(pb)
        pb.set(_qn("w:val"), "true")

        # 1. 格式化「参考文献」标题
        heading_para = paras[ref_start]
        for run in heading_para.runs:
            run.bold = True
            run.font.size = SIZE_HEADING1
            set_east_asia_font(run, FONT_CN_HEADING, FONT_EN)
        heading_para.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
        logs.append("[F7] 已格式化参考文献标题")

        # 2. 格式化条目
        count = 0
        warn_count = 0
        seq = 0   # 当前已处理的条目序号（用于推断缺失编号）
        for idx in range(ref_start + 1, len(paras)):
            para = paras[idx]
            text = para.text.strip()
            if not text:
                continue
            if text in ("附录", "致谢", "致谢语") or get_paragraph_heading_level(para) == 1:
                break

            # 检测并修复条目序号格式
            m = RE_REF_ITEM.match(text)
            if m:
                seq = int(m.group(1))   # 同步当前序号
            else:
                # 自动补充缺失编号：在段落首个 run 前插入 [seq+1]
                seq += 1
                prefix = f"[{seq}] "
                if para.runs:
                    para.runs[0].text = prefix + para.runs[0].text
                else:
                    para.add_run(prefix)
                logs.append(
                    f"[F7][W] 第{idx+1}段参考文献条目不以 [数字] 开头，"
                    f"已自动补充编号 [{seq}]：{text[:40]}"
                )
                warn_count += 1

            # 字体
            for run in para.runs:
                run.font.size = SIZE_CAPTION
                set_east_asia_font(run, FONT_CN_BODY, FONT_EN)
            # 行距：1.5倍行距
            para.paragraph_format.line_spacing = 1.5
            # 悬挂缩进
            set_hanging_indent(para, chars=2, font_size_pt=SIZE_BODY.pt)
            count += 1

        logs.append(f"[F7] 已格式化 {count} 条参考文献条目")
        if warn_count:
            logs.append(f"[F7][W] 共 {warn_count} 条条目序号格式异常（不以 [数字] 开头）")
        return logs

