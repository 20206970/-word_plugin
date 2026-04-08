"""全局格式规范常量。

所有规范数值集中在此处管理，各 formatter 模块从此处导入，
禁止在子模块中硬编码数值。
"""

import re
from docx.shared import Cm, Pt

# ---------------------------------------------------------------------------
# 字体规范
# ---------------------------------------------------------------------------

FONT_CN_BODY    = "宋体"           # 正文/图表/参考文献 中文字体
FONT_CN_HEADING = "黑体"           # 一级、二级标题 中文字体
FONT_EN         = "Times New Roman"  # 英文、数字、符号统一字体

SIZE_BODY     = Pt(12)    # 正文（小四号）
SIZE_HEADING1 = Pt(18)    # 一级标题（小二号）
SIZE_HEADING2 = Pt(14)    # 二级标题（四号）
SIZE_HEADING3 = Pt(12)    # 三级标题（小四号）
SIZE_HEADING4 = Pt(12)    # 四级标题（小四号）
SIZE_CAPTION  = Pt(10.5)  # 图题/表题/参考文献（五号）

# ---------------------------------------------------------------------------
# 页面规范
# ---------------------------------------------------------------------------

PAGE_TOP_MARGIN    = Cm(2.5)   # 上边距
PAGE_BOTTOM_MARGIN = Cm(2.5)   # 下边距
PAGE_LEFT_MARGIN   = Cm(3.0)   # 左边距
PAGE_RIGHT_MARGIN  = Cm(2.5)   # 右边距
PAGE_WIDTH         = Cm(21)    # A4 宽
PAGE_HEIGHT        = Cm(29.7)  # A4 高

LINE_SPACING_PT = 23  # 固定行距（磅）

# EMU 容差（±0.1 cm ≈ ±36000 EMU）
MARGIN_TOLERANCE_EMU = 36000

# ---------------------------------------------------------------------------
# 三线表线宽
# ---------------------------------------------------------------------------

TABLE_THICK_SZ = "12"       # 1.5 pt 顶线/底线（单位：1/8 pt）
TABLE_THIN_SZ  = "6"        # 0.75 pt 栏目线
TABLE_COLOR    = "000000"   # 黑色

# ---------------------------------------------------------------------------
# 结构识别正则
# ---------------------------------------------------------------------------

RE_HEADING1    = re.compile(r"^第\s*[\d一二三四五六七八九十]+\s*章")
RE_HEADING2    = re.compile(r"^(\d+)\.(\d+)\s")
RE_HEADING3    = re.compile(r"^(\d+)\.(\d+)\.(\d+)\s")
RE_HEADING4    = re.compile(r"^\((\d+)\)\s")
RE_FIGURE      = re.compile(r"^图\s*(\d+)[.．](\d+)")
RE_TABLE_CAP   = re.compile(r"^表\s*(\d+)[.．](\d+)")
RE_REF_ITEM    = re.compile(r"^\[(\d+)\]")
RE_ABSTRACT_CN = re.compile(r"^摘\s*要$")
RE_ABSTRACT_EN = re.compile(r"^Abstract$", re.IGNORECASE)
RE_KEYWORDS_CN = re.compile(r"^关键词[：:]")
RE_KEYWORDS_EN = re.compile(r"^[Kk]ey\s*[Ww]ords[：:：]?")

# ---------------------------------------------------------------------------
# 检测器相关常量
# ---------------------------------------------------------------------------

# FormatIssue.category 合法取值集合
ISSUE_CATEGORIES = frozenset({
    "页面", "字体", "标题", "表格", "图片", "公式", "参考文献", "摘要", "系统",
})

# 字号容差（EMU/半点，约 ±0.5pt），用于 check_body_fonts / check_heading_fonts
FONT_SIZE_TOLERANCE = 5000

# ---------------------------------------------------------------------------
# 段落样式名（Word 内置标题样式）
# ---------------------------------------------------------------------------

HEADING_STYLE_NAMES = {
    1: ["Heading 1", "标题 1", "heading 1"],
    2: ["Heading 2", "标题 2", "heading 2"],
    3: ["Heading 3", "标题 3", "heading 3"],
    4: ["Heading 4", "标题 4", "heading 4"],
}

