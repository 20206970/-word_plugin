"""核心转换逻辑模块。

提供将 docx 文档中所有表格转换为三线表的功能，
支持单文件转换与目录批量转换。
"""

import os
from collections import deque
from pathlib import Path
from typing import Optional

from docx import Document
from docx.table import Table

from .utils import (
    BORDER_THICK,
    BORDER_THIN,
    BORDER_COLOR,
    pt_to_sz,
    set_cell_borders,
    reset_table_style,
    clear_cell_shading,
)


# --------------------------------------------------------------------------- #
# 内部辅助函数
# --------------------------------------------------------------------------- #

def _get_row_span(cell) -> int:
    """获取单元格的实际行合并数（vMerge / gridSpan）。

    Returns:
        该单元格在行方向上占用的行数，通常为 1。
    """
    from docx.oxml.ns import qn
    tc = cell._tc
    tcPr = tc.find(qn("w:tcPr"))
    if tcPr is None:
        return 1
    # vMerge 的 restart 表示合并起点；无 val 或 val=continue 表示合并延续格
    vMerge = tcPr.find(qn("w:vMerge"))
    if vMerge is not None:
        val = vMerge.get(qn("w:val"), "")
        if val != "restart":
            return 0  # 合并延续格，跳过处理
    return 1


def _collect_all_tables(document: Document) -> list[Table]:
    """递归收集文档中所有表格，包括嵌套在表格单元格内的表格。

    Args:
        document: python-docx Document 对象。

    Returns:
        所有 Table 对象的列表（广度优先）。
    """
    all_tables = []
    queue = deque(document.tables)  # 使用 deque 以获得 O(1) 的 popleft 性能
    while queue:
        table = queue.popleft()
        all_tables.append(table)
        # 收集嵌套表格
        for row in table.rows:
            for cell in row.cells:
                for nested in cell.tables:
                    queue.append(nested)
    return all_tables


# --------------------------------------------------------------------------- #
# 核心转换函数
# --------------------------------------------------------------------------- #

def apply_three_line_table(
    table: Table,
    top_pt: Optional[float] = None,
    mid_pt: Optional[float] = None,
    bottom_pt: Optional[float] = None,
) -> None:
    """对单个 Table 对象应用三线表格式。

    规则：
    - 第 0 行（表头行）：上边框=顶线，下边框=栏目线，其余清除
    - 最后一行：下边框=底线，其余清除
    - 中间行：全部清除
    - 所有竖线（左、右、内部竖线）：清除

    Args:
        table:     python-docx Table 对象。
        top_pt:    顶线线宽（磅），默认 1.5 pt。
        mid_pt:    栏目线线宽（磅），默认 0.75 pt。
        bottom_pt: 底线线宽（磅），默认 1.5 pt。
    """
    # 1. 重置表格样式，清除表格级边框
    reset_table_style(table)

    rows = table.rows
    n_rows = len(rows)
    if n_rows == 0:
        return

    top_sz    = pt_to_sz(top_pt)    if top_pt    is not None else BORDER_THICK
    mid_sz    = pt_to_sz(mid_pt)    if mid_pt    is not None else BORDER_THIN
    bottom_sz = pt_to_sz(bottom_pt) if bottom_pt is not None else BORDER_THICK

    thick  = {"val": "single", "sz": top_sz,    "color": BORDER_COLOR}
    thin   = {"val": "single", "sz": mid_sz,    "color": BORDER_COLOR}
    bottom = {"val": "single", "sz": bottom_sz, "color": BORDER_COLOR}

    for i, row in enumerate(rows):
        is_first = (i == 0)
        is_last  = (i == n_rows - 1)

        seen_tcs_in_row = set()  # 仅在同一行内去重，避免横向合并单元格重复处理
        for cell in row.cells:
            tc_id = id(cell._tc)
            if tc_id in seen_tcs_in_row:
                continue
            seen_tcs_in_row.add(tc_id)

            # 跳过合并延续格
            if _get_row_span(cell) == 0:
                continue

            # 清除单元格底纹
            clear_cell_shading(cell)

            if is_first and is_last:
                # 只有一行：顶线 + 底线
                set_cell_borders(
                    cell,
                    top=thick, bottom=bottom,
                    left="nil", right="nil",
                    inside_h="nil", inside_v="nil",
                )
            elif is_first:
                # 第一行：顶线 + 栏目线
                set_cell_borders(
                    cell,
                    top=thick, bottom=thin,
                    left="nil", right="nil",
                    inside_h="nil", inside_v="nil",
                )
            elif is_last:
                # 最后一行：底线
                set_cell_borders(
                    cell,
                    top="nil", bottom=bottom,
                    left="nil", right="nil",
                    inside_h="nil", inside_v="nil",
                )
            else:
                # 中间行：全清除
                set_cell_borders(
                    cell,
                    top="nil", bottom="nil",
                    left="nil", right="nil",
                    inside_h="nil", inside_v="nil",
                )


def convert_file(
    input_path: str,
    output_path: Optional[str] = None,
    overwrite: bool = False,
    top_pt: Optional[float] = None,
    mid_pt: Optional[float] = None,
    bottom_pt: Optional[float] = None,
) -> str:
    """转换单个 docx 文件中的所有表格为三线表。

    Args:
        input_path:  输入文件路径。
        output_path: 输出文件路径。若为 None，则在原文件名后追加 '_3line'。
        overwrite:   若为 True，则允许覆盖原文件（output_path 与 input_path 相同时）。
        top_pt:      顶线线宽（磅），默认 1.5 pt。
        mid_pt:      栏目线线宽（磅），默认 0.75 pt。
        bottom_pt:   底线线宽（磅），默认 1.5 pt。

    Returns:
        实际输出文件路径。

    Raises:
        FileNotFoundError: 输入文件不存在。
        ValueError:        未指定 overwrite 但 output_path 与 input_path 相同。
    """
    input_path = str(input_path)
    if not os.path.isfile(input_path):
        raise FileNotFoundError(f"输入文件不存在：{input_path}")

    # 推断输出路径
    if output_path is None:
        p = Path(input_path)
        output_path = str(p.parent / f"{p.stem}_3line{p.suffix}")
    else:
        output_path = str(output_path)

    # 安全检查
    if (
        not overwrite
        and os.path.abspath(output_path) == os.path.abspath(input_path)
    ):
        raise ValueError(
            "output_path 与 input_path 相同，若要覆盖原文件请传入 overwrite=True"
        )

    doc = Document(input_path)
    tables = _collect_all_tables(doc)

    for table in tables:
        apply_three_line_table(table, top_pt=top_pt, mid_pt=mid_pt, bottom_pt=bottom_pt)

    doc.save(output_path)
    return output_path


def convert_directory(
    dir_path: str,
    suffix: str = "_3line",
    recursive: bool = False,
    top_pt: Optional[float] = None,
    mid_pt: Optional[float] = None,
    bottom_pt: Optional[float] = None,
) -> list:
    """批量转换目录下所有 docx 文件中的表格为三线表。

    转换结果保存为同目录下的新文件（原文件名 + suffix）。

    Args:
        dir_path:  目标目录路径。
        suffix:    输出文件名后缀，默认 '_3line'。
        recursive: 若为 True，则递归处理子目录。
        top_pt:    顶线线宽（磅），默认 1.5 pt。
        mid_pt:    栏目线线宽（磅），默认 0.75 pt。
        bottom_pt: 底线线宽（磅），默认 1.5 pt。

    Returns:
        成功转换的输出文件路径列表。

    Raises:
        NotADirectoryError: dir_path 不是有效目录。
    """
    dir_path = str(dir_path)
    if not os.path.isdir(dir_path):
        raise NotADirectoryError(f"不是有效目录：{dir_path}")

    pattern = "**/*.docx" if recursive else "*.docx"
    docx_files = list(Path(dir_path).glob(pattern))
    # 排除已是转换结果的文件（文件名以 suffix 结尾）
    docx_files = [
        f for f in docx_files
        if not f.stem.endswith(suffix)
    ]

    results = []
    errors  = []
    for f in docx_files:
        out = str(f.parent / f"{f.stem}{suffix}{f.suffix}")
        try:
            actual_out = convert_file(str(f), out,
                                      top_pt=top_pt, mid_pt=mid_pt, bottom_pt=bottom_pt)
            results.append(actual_out)
            print(f"[OK]  {f.name}  ->  {Path(actual_out).name}")
        except Exception as exc:
            errors.append((str(f), exc))
            print(f"[ERR] {f.name}：{exc}")

    print(f"\n转换完成：成功 {len(results)} 个，失败 {len(errors)} 个。")
    return results

