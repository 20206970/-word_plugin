"""three_line_table 包：将 docx 文档中所有表格转换为三线表。"""

from .converter import apply_three_line_table, convert_file, convert_directory

__all__ = ["apply_three_line_table", "convert_file", "convert_directory"]

