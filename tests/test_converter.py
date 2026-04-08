"""three_line_table 单元测试。

测试覆盖：
1. 普通多行表格的边框设置是否符合三线表规范
2. 只有一行的表格（顶线+底线）
3. 合并单元格场景不崩溃
4. convert_file 单文件转换（文件 I/O）
5. convert_file 异常场景（文件不存在、路径冲突）
6. convert_directory 批量转换

运行方式：
    cd d:/coding/word_plugin
    pip install python-docx
    python -m pytest tests/ -v
"""

import os
import sys
import tempfile
import shutil
from pathlib import Path

import pytest
from docx import Document
from docx.oxml.ns import qn

# 将项目根目录加入 sys.path，使 'three_line_table' 包可被导入
sys.path.insert(0, str(Path(__file__).parent.parent))

from three_line_table.converter import (
    apply_three_line_table,
    convert_file,
    convert_directory,
    _collect_all_tables,
)
from three_line_table.utils import BORDER_THICK, BORDER_THIN


# --------------------------------------------------------------------------- #
# 辅助工具
# --------------------------------------------------------------------------- #

def _make_docx_with_table(rows: int, cols: int, tmp_dir: str) -> str:
    """在临时目录中创建一个含有指定行列数普通表格的 docx 文件。"""
    doc = Document()
    doc.add_table(rows=rows, cols=cols)
    path = os.path.join(tmp_dir, "input.docx")
    doc.save(path)
    return path


def _get_border_val(cell, edge: str) -> str:
    """读取单元格指定方向边框的 w:val 属性，不存在时返回空字符串。"""
    tc = cell._tc
    tcPr = tc.find(qn("w:tcPr"))
    if tcPr is None:
        return ""
    tcBorders = tcPr.find(qn("w:tcBorders"))
    if tcBorders is None:
        return ""
    border_elem = tcBorders.find(qn(f"w:{edge}"))
    if border_elem is None:
        return ""
    return border_elem.get(qn("w:val"), "")


def _get_border_sz(cell, edge: str) -> str:
    """读取单元格指定方向边框的 w:sz 属性。"""
    tc = cell._tc
    tcPr = tc.find(qn("w:tcPr"))
    if tcPr is None:
        return ""
    tcBorders = tcPr.find(qn("w:tcBorders"))
    if tcBorders is None:
        return ""
    border_elem = tcBorders.find(qn(f"w:{edge}"))
    if border_elem is None:
        return ""
    return border_elem.get(qn("w:sz"), "")


# --------------------------------------------------------------------------- #
# 测试夹具
# --------------------------------------------------------------------------- #

@pytest.fixture
def tmp_dir():
    """每个测试函数使用独立临时目录，测试结束后自动清理。"""
    d = tempfile.mkdtemp()
    yield d
    shutil.rmtree(d, ignore_errors=True)


# --------------------------------------------------------------------------- #
# 测试 apply_three_line_table
# --------------------------------------------------------------------------- #

class TestApplyThreeLineTable:
    """直接对 Table 对象测试三线表逻辑。"""

    def _make_table(self, rows: int, cols: int = 3):
        """在内存中创建含表格的 Document，返回 (doc, table)。"""
        doc = Document()
        table = doc.add_table(rows=rows, cols=cols)
        return doc, table

    # ------------------------------------------------------------------ #
    # 普通三行表
    # ------------------------------------------------------------------ #

    def test_first_row_top_border_is_thick(self):
        """第一行的上边框应为粗线（顶线）。"""
        _, table = self._make_table(3)
        apply_three_line_table(table)
        cell = table.rows[0].cells[0]
        assert _get_border_sz(cell, "top") == BORDER_THICK

    def test_first_row_bottom_border_is_thin(self):
        """第一行的下边框应为细线（栏目线）。"""
        _, table = self._make_table(3)
        apply_three_line_table(table)
        cell = table.rows[0].cells[0]
        assert _get_border_sz(cell, "bottom") == BORDER_THIN

    def test_last_row_bottom_border_is_thick(self):
        """最后一行的下边框应为粗线（底线）。"""
        _, table = self._make_table(3)
        apply_three_line_table(table)
        cell = table.rows[2].cells[0]
        assert _get_border_sz(cell, "bottom") == BORDER_THICK

    def test_last_row_top_border_is_nil(self):
        """最后一行的上边框应清除。"""
        _, table = self._make_table(3)
        apply_three_line_table(table)
        cell = table.rows[2].cells[0]
        assert _get_border_val(cell, "top") == "nil"

    def test_middle_row_all_borders_nil(self):
        """中间行的所有边框应全部清除。"""
        _, table = self._make_table(4)
        apply_three_line_table(table)
        cell = table.rows[1].cells[0]
        for edge in ("top", "bottom", "left", "right"):
            assert _get_border_val(cell, edge) == "nil", (
                f"中间行 {edge} 边框应为 nil，实际为 {_get_border_val(cell, edge)}"
            )

    def test_left_and_right_borders_nil_on_all_rows(self):
        """所有行的左、右边框应清除。"""
        _, table = self._make_table(3)
        apply_three_line_table(table)
        for i, row in enumerate(table.rows):
            for cell in row.cells:
                for edge in ("left", "right"):
                    val = _get_border_val(cell, edge)
                    assert val == "nil", (
                        f"第 {i} 行 {edge} 边框应为 nil，实际为 {val}"
                    )

    def test_multiple_cols_all_processed(self):
        """多列表格中每列均正确设置边框。"""
        _, table = self._make_table(rows=3, cols=5)
        apply_three_line_table(table)
        for col_idx in range(5):
            first_cell = table.rows[0].cells[col_idx]
            assert _get_border_sz(first_cell, "top") == BORDER_THICK

    # ------------------------------------------------------------------ #
    # 只有一行的表格
    # ------------------------------------------------------------------ #

    def test_single_row_has_both_thick_borders(self):
        """只有一行的表格：上下均为粗线。"""
        _, table = self._make_table(1)
        apply_three_line_table(table)
        cell = table.rows[0].cells[0]
        assert _get_border_sz(cell, "top")    == BORDER_THICK
        assert _get_border_sz(cell, "bottom") == BORDER_THICK

    # ------------------------------------------------------------------ #
    # 只有两行的表格
    # ------------------------------------------------------------------ #

    def test_two_row_table(self):
        """两行表格：第 0 行顶线+栏目线，第 1 行底线。"""
        _, table = self._make_table(2)
        apply_three_line_table(table)
        row0_cell = table.rows[0].cells[0]
        row1_cell = table.rows[1].cells[0]
        assert _get_border_sz(row0_cell, "top")    == BORDER_THICK
        assert _get_border_sz(row0_cell, "bottom") == BORDER_THIN
        assert _get_border_sz(row1_cell, "bottom") == BORDER_THICK

    # ------------------------------------------------------------------ #
    # 重复调用幂等性
    # ------------------------------------------------------------------ #

    def test_idempotent(self):
        """对同一表格重复调用两次，结果应与调用一次相同。"""
        _, table = self._make_table(3)
        apply_three_line_table(table)
        apply_three_line_table(table)
        cell = table.rows[0].cells[0]
        assert _get_border_sz(cell, "top") == BORDER_THICK

    # ------------------------------------------------------------------ #
    # 合并单元格场景（横向合并）
    # ------------------------------------------------------------------ #

    def test_merged_cells_no_exception(self):
        """包含横向合并单元格的表格，转换时不应抛出异常。"""
        doc = Document()
        table = doc.add_table(rows=3, cols=3)
        # 合并第一行前两列
        table.rows[0].cells[0].merge(table.rows[0].cells[1])
        apply_three_line_table(table)  # 不应抛出

    def test_nested_table_collected(self):
        """嵌套表格应被 _collect_all_tables 正确收集。"""
        doc = Document()
        outer = doc.add_table(rows=2, cols=2)
        # 在外层表格第 0 行第 0 列内添加嵌套表格
        inner_cell = outer.rows[0].cells[0]
        inner_cell.add_table(rows=2, cols=2)
        all_tables = _collect_all_tables(doc)
        assert len(all_tables) == 2, (
            f"应收集到 2 个表格（1 外 + 1 嵌套），实际 {len(all_tables)}"
        )


# --------------------------------------------------------------------------- #
# 测试 convert_file
# --------------------------------------------------------------------------- #

class TestConvertFile:
    """测试文件级别的转换函数。"""

    def test_output_file_created(self, tmp_dir):
        """转换后应生成输出文件。"""
        inp = _make_docx_with_table(3, 3, tmp_dir)
        out = convert_file(inp)
        assert os.path.isfile(out), f"输出文件不存在：{out}"

    def test_default_output_name_has_suffix(self, tmp_dir):
        """默认输出文件名应以 '_3line' 结尾。"""
        inp = _make_docx_with_table(3, 3, tmp_dir)
        out = convert_file(inp)
        assert Path(out).stem.endswith("_3line")

    def test_custom_output_path(self, tmp_dir):
        """指定自定义输出路径时应正确保存。"""
        inp = _make_docx_with_table(3, 3, tmp_dir)
        custom_out = os.path.join(tmp_dir, "my_output.docx")
        out = convert_file(inp, output_path=custom_out)
        assert out == custom_out
        assert os.path.isfile(custom_out)

    def test_overwrite_flag(self, tmp_dir):
        """overwrite=True 时允许 output_path 与 input_path 相同。"""
        inp = _make_docx_with_table(3, 3, tmp_dir)
        out = convert_file(inp, output_path=inp, overwrite=True)
        assert os.path.isfile(out)

    def test_raises_when_same_path_without_overwrite(self, tmp_dir):
        """不指定 overwrite 时，output_path==input_path 应抛出 ValueError。"""
        inp = _make_docx_with_table(3, 3, tmp_dir)
        with pytest.raises(ValueError, match="overwrite"):
            convert_file(inp, output_path=inp)

    def test_raises_when_file_not_found(self, tmp_dir):
        """输入文件不存在时应抛出 FileNotFoundError。"""
        with pytest.raises(FileNotFoundError):
            convert_file(os.path.join(tmp_dir, "nonexistent.docx"))

    def test_output_is_valid_docx(self, tmp_dir):
        """输出文件应是可被 python-docx 正常打开的 docx 文件。"""
        inp = _make_docx_with_table(3, 3, tmp_dir)
        out = convert_file(inp)
        doc = Document(out)  # 不应抛出
        assert len(doc.tables) == 1

    def test_borders_correct_after_file_round_trip(self, tmp_dir):
        """保存再读取后，边框值应与写入时一致（验证文件 I/O 不丢失数据）。"""
        inp = _make_docx_with_table(3, 3, tmp_dir)
        out = convert_file(inp)
        doc = Document(out)
        table = doc.tables[0]
        first_cell = table.rows[0].cells[0]
        last_cell  = table.rows[-1].cells[0]
        assert _get_border_sz(first_cell, "top")   == BORDER_THICK
        assert _get_border_sz(first_cell, "bottom") == BORDER_THIN
        assert _get_border_sz(last_cell,  "bottom") == BORDER_THICK

    def test_document_without_tables(self, tmp_dir):
        """不含表格的文档应正常处理（不抛异常，输出文件存在）。"""
        doc = Document()
        doc.add_paragraph("这是一段没有表格的文字。")
        inp = os.path.join(tmp_dir, "no_table.docx")
        doc.save(inp)
        out = convert_file(inp)
        assert os.path.isfile(out)


# --------------------------------------------------------------------------- #
# 测试 convert_directory
# --------------------------------------------------------------------------- #

class TestConvertDirectory:
    """测试目录级别的批量转换函数。"""

    def test_converts_all_docx_in_dir(self, tmp_dir):
        """目录中所有 docx 文件应被转换。"""
        for name in ("a.docx", "b.docx"):
            doc = Document()
            doc.add_table(rows=2, cols=2)
            doc.save(os.path.join(tmp_dir, name))
        results = convert_directory(tmp_dir)
        assert len(results) == 2

    def test_output_files_have_suffix(self, tmp_dir):
        """批量转换的输出文件名应含 '_3line' 后缀。"""
        doc = Document()
        doc.add_table(rows=2, cols=2)
        doc.save(os.path.join(tmp_dir, "test.docx"))
        results = convert_directory(tmp_dir)
        assert all("_3line" in Path(r).name for r in results)

    def test_existing_3line_files_skipped(self, tmp_dir):
        """已经是 _3line 结尾的文件不应再次被转换（避免重复叠加）。"""
        doc = Document()
        doc.add_table(rows=2, cols=2)
        doc.save(os.path.join(tmp_dir, "test_3line.docx"))
        results = convert_directory(tmp_dir)
        assert len(results) == 0

    def test_empty_dir_returns_empty_list(self, tmp_dir):
        """空目录应返回空列表，不抛异常。"""
        results = convert_directory(tmp_dir)
        assert results == []

    def test_raises_for_invalid_dir(self, tmp_dir):
        """不存在的目录应抛出 NotADirectoryError。"""
        with pytest.raises(NotADirectoryError):
            convert_directory(os.path.join(tmp_dir, "nonexistent"))

    def test_custom_suffix(self, tmp_dir):
        """自定义 suffix 参数应正确体现在输出文件名中。"""
        doc = Document()
        doc.add_table(rows=2, cols=2)
        doc.save(os.path.join(tmp_dir, "test.docx"))
        results = convert_directory(tmp_dir, suffix="_converted")
        assert all("_converted" in Path(r).name for r in results)

