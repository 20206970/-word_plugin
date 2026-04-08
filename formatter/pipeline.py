"""格式化流水线 — 统一调度所有 formatter，支持按需启用/禁用各格式项。"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Callable, List, Optional

from docx import Document


@dataclass
class FormatOptions:
    """各格式项的开关配置。"""
    page_setup: bool = True   # F1 页面设置
    fonts:      bool = True   # F2 字体格式化
    headings:   bool = True   # F3 标题层级
    tables:     bool = True   # F4 三线表
    figures:    bool = True   # F5 插图
    formulas:   bool = False  # F6 公式编号（默认关闭）
    references: bool = True   # F7 参考文献
    abstract:   bool = True   # F8 摘要与关键词
    header:     bool = True   # 页眉格式化
    footer:     bool = True   # 页码格式化
    toc:        bool = True   # 目录格式化
    code:       bool = True   # 程序代码段格式化
    acknowledgement: bool = True  # 致谢格式化


class FormattingPipeline:
    """格式化流水线调度器。

    按照设计文档规定的执行顺序依次调用各 formatter：
    1. PageFormatter      — 页面/行距
    2. HeadingFormatter   — 标题层级 + 分页符
    3. AbstractFormatter  — 摘要区域
    4. FontFormatter      — 正文字体
    5. TableFormatter     — 三线表 + 表题编号
    6. FigureFormatter    — 插图居中 + 图题编号
    7. FormulaFormatter   — 公式编号（可选）
    8. ReferenceFormatter — 参考文献
    """

    def __init__(self, doc: Document, options: FormatOptions) -> None:
        self.doc = doc
        self.options = options

    def run(
        self,
        progress_cb: Optional[Callable[[int, int, str], None]] = None,
    ) -> List[str]:
        """按顺序执行各格式化步骤。

        Args:
            progress_cb: 可选进度回调 (current_step, total_steps, step_name)

        Returns:
            所有步骤的执行日志列表。
        """
        # 延迟导入，避免循环依赖
        from .page_formatter          import PageFormatter
        from .heading_formatter       import HeadingFormatter
        from .abstract_formatter      import AbstractFormatter
        from .font_formatter          import FontFormatter
        from .table_formatter         import TableFormatter
        from .figure_formatter        import FigureFormatter
        from .formula_formatter       import FormulaFormatter
        from .reference_formatter     import ReferenceFormatter
        from .header_formatter        import HeaderFormatter
        from .footer_formatter        import FooterFormatter
        from .toc_formatter           import TocFormatter
        from .code_formatter          import CodeFormatter
        from .acknowledgement_formatter import AcknowledgementFormatter

        steps = []
        opt = self.options

        if opt.page_setup:       steps.append(("F1 页面设置",   PageFormatter))
        if opt.headings:         steps.append(("F3 标题层级",   HeadingFormatter))
        if opt.abstract:         steps.append(("F8 摘要关键词", AbstractFormatter))
        if opt.fonts:            steps.append(("F2 字体格式化", FontFormatter))
        if opt.tables:           steps.append(("F4 三线表",     TableFormatter))
        if opt.figures:          steps.append(("F5 插图",       FigureFormatter))
        if opt.formulas:         steps.append(("F6 公式编号",   FormulaFormatter))
        if opt.references:       steps.append(("F7 参考文献",   ReferenceFormatter))
        if opt.toc:              steps.append(("TOC 目录",      TocFormatter))
        if opt.header:           steps.append(("Header 页眉",   HeaderFormatter))
        if opt.footer:           steps.append(("Footer 页码",   FooterFormatter))
        if opt.code:             steps.append(("Code 代码段",   CodeFormatter))
        if opt.acknowledgement:  steps.append(("Ack 致谢",      AcknowledgementFormatter))

        total = len(steps)
        all_logs: List[str] = []

        for idx, (step_name, FormatterClass) in enumerate(steps, start=1):
            if progress_cb:
                progress_cb(idx, total, step_name)
            try:
                formatter = FormatterClass(self.doc)
                logs = formatter.format()
                all_logs.extend(logs)
            except Exception as exc:
                msg = f"[ERROR] {step_name} 执行失败：{exc}"
                all_logs.append(msg)

        return all_logs
