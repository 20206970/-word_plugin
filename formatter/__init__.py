"""formatter 包：本科毕业论文格式化核心模块。"""

from .pipeline import FormattingPipeline, FormatOptions
from .detector import DocumentDetector, FormatIssue

__all__ = [
    "FormattingPipeline",
    "FormatOptions",
    "DocumentDetector",
    "FormatIssue",
]

