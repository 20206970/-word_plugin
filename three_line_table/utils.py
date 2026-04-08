"""边框 XML 工具函数模块。

负责生成和操作 OOXML 中的边框相关 XML 元素。
"""

from lxml import etree
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# 三线表线宽规范（单位：1/8 pt）
BORDER_THICK = "12"   # 1.5 pt，用于顶线和底线
BORDER_THIN  = "6"    # 0.75 pt，用于栏目线
BORDER_COLOR = "000000"  # 黑色


def pt_to_sz(pt: float) -> str:
    """将磅值（pt）转换为 OOXML 边框线宽单位（1/8 pt），返回字符串。

    例如：1.5 pt -> '12'，0.75 pt -> '6'

    Args:
        pt: 线宽，单位磅（pt）。

    Returns:
        OOXML sz 字符串（整数，向上取整）。
    """
    return str(max(1, round(pt * 8)))


def make_border_element(tag: str, val: str = "single", sz: str = BORDER_THICK,
                        color: str = BORDER_COLOR) -> etree._Element:
    """生成单条边框 XML 元素，如 <w:top w:val="single" w:sz="12" w:color="000000"/>。

    Args:
        tag:   边框方向标签，如 'top'、'bottom'、'left'、'right'、
               'insideH'、'insideV'。
        val:   边框样式，'single' 表示实线。
        sz:    线宽（1/8 pt），默认粗线 '12'。
        color: 颜色十六进制字符串（不含 #），默认黑色 '000000'。

    Returns:
        lxml Element 对象。
    """
    elem = OxmlElement(f"w:{tag}")
    elem.set(qn("w:val"),   val)
    elem.set(qn("w:sz"),    sz)
    elem.set(qn("w:color"), color)
    elem.set(qn("w:space"), "0")
    return elem


def make_nil_border_element(tag: str) -> etree._Element:
    """生成清除边框的 XML 元素，如 <w:left w:val="nil"/>。

    Args:
        tag: 边框方向标签。

    Returns:
        lxml Element 对象。
    """
    elem = OxmlElement(f"w:{tag}")
    elem.set(qn("w:val"), "nil")
    return elem


def set_cell_borders(cell, top=None, bottom=None,
                     left=None, right=None,
                     inside_h=None, inside_v=None) -> None:
    """设置单元格边框。

    每个参数可为以下值之一：
    - None：不修改该边框
    - 'nil'：清除该边框
    - dict：{'val': ..., 'sz': ..., 'color': ...} 指定边框样式

    Args:
        cell:     python-docx Cell 对象。
        top:      上边框设置。
        bottom:   下边框设置。
        left:     左边框设置。
        right:    右边框设置。
        inside_h: 内部横线设置。
        inside_v: 内部竖线设置。
    """
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()

    # 删除已有的 tcBorders，避免重复叠加
    existing = tcPr.find(qn("w:tcBorders"))
    if existing is not None:
        tcPr.remove(existing)

    tcBorders = OxmlElement("w:tcBorders")

    border_map = {
        "top":     top,
        "bottom":  bottom,
        "left":    left,
        "right":   right,
        "insideH": inside_h,
        "insideV": inside_v,
    }

    for tag, setting in border_map.items():
        if setting is None:
            continue
        if setting == "nil":
            tcBorders.append(make_nil_border_element(tag))
        elif isinstance(setting, dict):
            tcBorders.append(
                make_border_element(
                    tag,
                    val=setting.get("val", "single"),
                    sz=setting.get("sz", BORDER_THICK),
                    color=setting.get("color", BORDER_COLOR),
                )
            )

    tcPr.append(tcBorders)


def clear_table_borders(table) -> None:
    """清除表格级别的 tblBorders 设置，确保单元格级边框生效。

    Args:
        table: python-docx Table 对象。
    """
    tbl = table._tbl
    tblPr = tbl.find(qn("w:tblPr"))
    if tblPr is None:
        return
    tblBorders = tblPr.find(qn("w:tblBorders"))
    if tblBorders is not None:
        tblPr.remove(tblBorders)


def reset_table_style(table) -> None:
    """将表格样式重置为 'Table Normal'，防止内置样式覆盖自定义边框。

    Args:
        table: python-docx Table 对象。
    """
    try:
        table.style = "Table Normal"
    except KeyError:
        # 部分文档可能没有 'Table Normal' 样式，忽略
        pass
    clear_table_borders(table)


def clear_cell_shading(cell) -> None:
    """清除单元格底纹（背景色）。

    Args:
        cell: python-docx Cell 对象。
    """
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = tcPr.find(qn("w:shd"))
    if shd is not None:
        tcPr.remove(shd)
    # 写入透明底纹
    new_shd = OxmlElement("w:shd")
    new_shd.set(qn("w:val"),   "clear")
    new_shd.set(qn("w:color"), "auto")
    new_shd.set(qn("w:fill"),  "auto")
    tcPr.append(new_shd)

