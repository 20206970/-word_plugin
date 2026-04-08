"""格式检测器 — 只读扫描文档，返回结构化问题列表，不修改文档。"""

from __future__ import annotations

from dataclasses import dataclass
from typing import List

from docx import Document
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph

from .config import (
    SIZE_BODY, SIZE_HEADING1, SIZE_HEADING2, SIZE_HEADING3, SIZE_HEADING4,
    PAGE_TOP_MARGIN, PAGE_BOTTOM_MARGIN, PAGE_LEFT_MARGIN, PAGE_RIGHT_MARGIN,
    MARGIN_TOLERANCE_EMU, FONT_SIZE_TOLERANCE,
    RE_HEADING1, RE_HEADING2, RE_HEADING3, RE_HEADING4,
    RE_FIGURE, RE_TABLE_CAP, RE_REF_ITEM,
    RE_ABSTRACT_CN, RE_ABSTRACT_EN, RE_KEYWORDS_CN,
    TABLE_THICK_SZ, TABLE_THIN_SZ,
)
from .utils import iter_block_items, get_paragraph_heading_level


@dataclass
class FormatIssue:
    severity: str   # "error" | "warning"
    category: str   # "页面"|"字体"|"标题"|"表格"|"图片"|"公式"|"参考文献"|"摘要"|"系统"
    req_id:   str
    location: str
    para_idx: int
    message:  str
    fix_hint: str


class DocumentDetector:
    """文档格式检测器。"""

    def __init__(self, doc: Document) -> None:
        self.doc = doc
        self._paragraphs = doc.paragraphs

    def detect_all(self) -> List[FormatIssue]:
        issues: List[FormatIssue] = []
        for method in [
            self.check_page_setup,
            self.check_body_fonts,
            self.check_heading_fonts,
            self.check_heading_levels,
            self.check_tables,
            self.check_table_captions,
            self.check_figures,
            self.check_formulas,
            self.check_references,
            self.check_abstract,
            self.check_citations,
            self.check_figure_references,
            self.check_table_references,
            self.check_section_breaks,
            self.check_chapter_boundaries,
            self.check_footnotes,
            self.check_large_table_continuation,
        ]:
            try:
                issues.extend(method())
            except Exception as exc:
                issues.append(FormatIssue(
                    severity="warning", category="系统", req_id="SYS",
                    location="", para_idx=-1,
                    message=f"检测步骤 {method.__name__} 执行失败：{exc}",
                    fix_hint="请检查文档格式是否正常",
                ))
        return issues

    # ------------------------------------------------------------------ F1

    def check_page_setup(self) -> List[FormatIssue]:
        issues: List[FormatIssue] = []
        tol = MARGIN_TOLERANCE_EMU
        checks = [
            ("top_margin",    PAGE_TOP_MARGIN,    "上边距", "F1-01"),
            ("bottom_margin", PAGE_BOTTOM_MARGIN, "下边距", "F1-01"),
            ("left_margin",   PAGE_LEFT_MARGIN,   "左边距", "F1-02"),
            ("right_margin",  PAGE_RIGHT_MARGIN,  "右边距", "F1-02"),
        ]
        for section in self.doc.sections:
            for attr, expected, label, req_id in checks:
                val = getattr(section, attr)
                if val is None or abs(val - expected) > tol:
                    actual_cm = round(val / 360000, 2) if val else "未知"
                    expected_cm = round(expected / 360000, 2)
                    issues.append(FormatIssue(
                        severity="error", category="页面", req_id=req_id,
                        location="节设置", para_idx=-1,
                        message=f"{label} 为 {actual_cm} cm，应为 {expected_cm} cm",
                        fix_hint=f"将 {label} 设置为 {expected_cm} cm",
                    ))
        return issues

    # ------------------------------------------------------------------ F2

    def check_body_fonts(self) -> List[FormatIssue]:
        issues: List[FormatIssue] = []
        for idx, para in enumerate(self._paragraphs):
            if get_paragraph_heading_level(para) is not None:
                continue
            if not para.text.strip():
                continue
            for run in para.runs:
                if not run.text.strip():
                    continue
                if run.font.size and abs(run.font.size - SIZE_BODY) > FONT_SIZE_TOLERANCE:
                    issues.append(FormatIssue(
                        severity="warning", category="字体", req_id="F2-01",
                        location=f"第{idx+1}段", para_idx=idx,
                        message=(
                            f"正文字号不为小四（12pt），"
                            f"当前：{run.font.size.pt:.1f}pt"
                        ),
                        fix_hint="将正文字号设置为小四（12pt）",
                    ))
        return issues

    def check_heading_fonts(self) -> List[FormatIssue]:
        issues: List[FormatIssue] = []
        expected_sizes = {1: SIZE_HEADING1, 2: SIZE_HEADING2, 3: SIZE_HEADING3, 4: SIZE_HEADING4}
        for idx, para in enumerate(self._paragraphs):
            level = get_paragraph_heading_level(para)
            if level is None or level not in expected_sizes:
                continue
            for run in para.runs:
                if not run.text.strip():
                    continue
                expected_sz = expected_sizes[level]
                if run.font.size and abs(run.font.size - expected_sz) > FONT_SIZE_TOLERANCE:
                    issues.append(FormatIssue(
                        severity="warning", category="字体",
                        req_id=f"F2-0{level+1}",
                        location=f"第{idx+1}段", para_idx=idx,
                        message=(
                            f"{level}级标题字号不符，"
                            f"当前：{run.font.size.pt:.1f}pt，"
                            f"应为：{expected_sz.pt:.1f}pt"
                        ),
                        fix_hint=f"将{level}级标题字号设置为 {expected_sz.pt:.1f}pt",
                    ))
        return issues

    # ------------------------------------------------------------------ F3

    def check_heading_levels(self) -> List[FormatIssue]:
        """检测标题层级与编号格式（F3-01~F3-05）。

        F3-01：一级标题应以「第X章」开头
        F3-02：二级标题应以「X.X 」格式开头
        F3-03：三级标题应以「X.X.X 」格式开头
        F3-04：四级标题应以「(X) 」格式开头
        F3-05：标题层级不应超过4级
        """
        issues: List[FormatIssue] = []
        for idx, para in enumerate(self._paragraphs):
            level = get_paragraph_heading_level(para)
            if level is None:
                continue

            text = para.text.strip()

            # F3-05：层级超过4级
            if level > 4:
                issues.append(FormatIssue(
                    severity="error", category="标题", req_id="F3-05",
                    location=f"第{idx+1}段", para_idx=idx,
                    message=f"标题层级超过4级（当前：{level}级）",
                    fix_hint="论文标题层级不应超过4级，请调整文档结构",
                ))
                continue

            # F3-01：一级标题编号格式
            if level == 1:
                if not RE_HEADING1.match(text):
                    issues.append(FormatIssue(
                        severity="error", category="标题", req_id="F3-01",
                        location=f"第{idx+1}段", para_idx=idx,
                        message=f"一级标题编号格式不符，应以'第X章'开头，当前：{text[:20]}",
                        fix_hint="一级标题格式为：第1章 标题文字",
                    ))

            # F3-02：二级标题编号格式
            elif level == 2:
                if not RE_HEADING2.match(text):
                    issues.append(FormatIssue(
                        severity="error", category="标题", req_id="F3-02",
                        location=f"第{idx+1}段", para_idx=idx,
                        message=f"二级标题编号格式不符，应以'X.X '开头，当前：{text[:20]}",
                        fix_hint="二级标题格式为：1.1 标题文字",
                    ))

            # F3-03：三级标题编号格式
            elif level == 3:
                if not RE_HEADING3.match(text):
                    issues.append(FormatIssue(
                        severity="error", category="标题", req_id="F3-03",
                        location=f"第{idx+1}段", para_idx=idx,
                        message=f"三级标题编号格式不符，应以'X.X.X '开头，当前：{text[:20]}",
                        fix_hint="三级标题格式为：1.1.1 标题文字",
                    ))

            # F3-04：四级标题编号格式
            elif level == 4:
                if not RE_HEADING4.match(text):
                    issues.append(FormatIssue(
                        severity="error", category="标题", req_id="F3-04",
                        location=f"第{idx+1}段", para_idx=idx,
                        message=f"四级标题编号格式不符，应以'(X) '开头，当前：{text[:20]}",
                        fix_hint="四级标题格式为：(1) 标题文字",
                    ))

        return issues

    # ------------------------------------------------------------------ F4

    @staticmethod
    def _get_border_info(tcBorders, tag: str):
        """从 tcBorders 元素中取出指定边框的 val 和 sz，不存在时返回 (None, None)。"""
        el = tcBorders.find(qn(tag))
        if el is None:
            return None, None
        val = el.get(qn("w:val"), "nil")
        sz  = el.get(qn("w:sz"),  "0")
        return val, sz

    def _get_cell_borders(self, cell):
        """获取单元格的 tcBorders 元素，不存在时返回 None。"""
        tcPr = cell._tc.find(qn("w:tcPr"))
        if tcPr is None:
            return None
        return tcPr.find(qn("w:tcBorders"))

    def check_tables(self) -> List[FormatIssue]:
        """检测三线表边框规范（F4-01~F4-03）。

        F4-01：顶线应为粗实线（sz=TABLE_THICK_SZ）
        F4-02：不应存在竖向边框（left/right/insideV）
        F4-03：底线应为粗实线，栏目线应为细实线，中间行不应有水平线
        """
        issues: List[FormatIssue] = []
        thick = TABLE_THICK_SZ   # "12"
        thin  = TABLE_THIN_SZ    # "6"

        for t_idx, table in enumerate(self.doc.tables):
            rows = table.rows
            if not rows:
                continue
            loc = f"表格#{t_idx+1}"
            n_rows = len(rows)

            # ---- 检查竖向边框（对所有行首个单元格抽查）----
            found_vert = False
            for row in rows:
                if found_vert:
                    break
                for cell in row.cells:
                    tcBorders = self._get_cell_borders(cell)
                    if tcBorders is None:
                        continue
                    for border_tag in ["w:left", "w:right", "w:insideV"]:
                        val, _ = self._get_border_info(tcBorders, border_tag)
                        if val not in (None, "nil", "none", ""):
                            issues.append(FormatIssue(
                                severity="warning", category="表格", req_id="F4-02",
                                location=loc, para_idx=-1,
                                message=f"{loc} 存在竖向边框，非标准三线表",
                                fix_hint="请将表格转换为三线表（去除所有竖线）",
                            ))
                            found_vert = True
                            break
                    if found_vert:
                        break

            # ---- 检查顶线（第一行 top border）----
            first_row_cell = rows[0].cells[0] if rows[0].cells else None
            if first_row_cell is not None:
                tcBorders = self._get_cell_borders(first_row_cell)
                if tcBorders is not None:
                    val, sz = self._get_border_info(tcBorders, "w:top")
                    if val in (None, "nil", "none", ""):
                        issues.append(FormatIssue(
                            severity="error", category="表格", req_id="F4-01",
                            location=loc, para_idx=-1,
                            message=f"{loc} 缺少顶线",
                            fix_hint="三线表顶线应为粗实线（1.5pt）",
                        ))
                    elif sz != thick:
                        issues.append(FormatIssue(
                            severity="warning", category="表格", req_id="F4-01",
                            location=loc, para_idx=-1,
                            message=f"{loc} 顶线线宽不符（当前 sz={sz}，应为 {thick}，即1.5pt）",
                            fix_hint="请将顶线线宽设为 1.5pt",
                        ))

                    # ---- 检查栏目线（第一行 bottom border）----
                    val, sz = self._get_border_info(tcBorders, "w:bottom")
                    if val in (None, "nil", "none", ""):
                        issues.append(FormatIssue(
                            severity="error", category="表格", req_id="F4-03",
                            location=loc, para_idx=-1,
                            message=f"{loc} 缺少栏目线（表头下分隔线）",
                            fix_hint="三线表栏目线应为细实线（0.75pt）",
                        ))
                    elif sz != thin:
                        issues.append(FormatIssue(
                            severity="warning", category="表格", req_id="F4-03",
                            location=loc, para_idx=-1,
                            message=f"{loc} 栏目线线宽不符（当前 sz={sz}，应为 {thin}，即0.75pt）",
                            fix_hint="请将栏目线线宽设为 0.75pt",
                        ))

            # ---- 检查底线（最后一行 bottom border）----
            if n_rows >= 1:
                last_row_cell = rows[n_rows - 1].cells[0] if rows[n_rows - 1].cells else None
                if last_row_cell is not None:
                    tcBorders = self._get_cell_borders(last_row_cell)
                    if tcBorders is not None:
                        val, sz = self._get_border_info(tcBorders, "w:bottom")
                        if val in (None, "nil", "none", ""):
                            issues.append(FormatIssue(
                                severity="error", category="表格", req_id="F4-01",
                                location=loc, para_idx=-1,
                                message=f"{loc} 缺少底线",
                                fix_hint="三线表底线应为粗实线（1.5pt）",
                            ))
                        elif sz != thick:
                            issues.append(FormatIssue(
                                severity="warning", category="表格", req_id="F4-01",
                                location=loc, para_idx=-1,
                                message=f"{loc} 底线线宽不符（当前 sz={sz}，应为 {thick}，即1.5pt）",
                                fix_hint="请将底线线宽设为 1.5pt",
                            ))

            # ---- 检查中间行不应有水平内线（insideH）----
            if n_rows > 2:
                for r_idx in range(1, n_rows - 1):
                    for cell in rows[r_idx].cells:
                        tcBorders = self._get_cell_borders(cell)
                        if tcBorders is None:
                            continue
                        val, _ = self._get_border_info(tcBorders, "w:insideH")
                        if val not in (None, "nil", "none", ""):
                            issues.append(FormatIssue(
                                severity="warning", category="表格", req_id="F4-03",
                                location=f"{loc} 第{r_idx+1}行", para_idx=-1,
                                message=f"{loc} 中间行存在水平内线，非标准三线表",
                                fix_hint="请删除表格中间行的水平线",
                            ))
                        break  # 每行只报一次

        return issues

    def check_table_captions(self) -> List[FormatIssue]:
        issues: List[FormatIssue] = []
        import re as _re
        # 标点符号检测正则（排除书名号、括号等常用符号）
        _RE_PUNCT = _re.compile(r'[，。！？；：、…—～「」『』【】《》〈〉""''·]')
        prev = None
        t_idx = 0
        for item in iter_block_items(self.doc):
            if isinstance(item, Table):
                t_idx += 1
                if not (isinstance(prev, Paragraph)
                        and RE_TABLE_CAP.match(prev.text.strip())):
                    issues.append(FormatIssue(
                        severity="warning", category="表格", req_id="F4-06",
                        location=f"表格#{t_idx}", para_idx=-1,
                        message=f"表格#{t_idx} 前缺少符合规范的表题（如：表1.1 标题）",
                        fix_hint="在表格前一段添加表题，格式为：表X.X 标题文字",
                    ))
                elif isinstance(prev, Paragraph):
                    # F4-07：表题中不能使用标点符号
                    cap_text = prev.text.strip()
                    # 去掉「表X.X 」前缀后检测标点
                    cap_body = _re.sub(r'^表\s*\d+[.．]\d+\s*', '', cap_text)
                    if _RE_PUNCT.search(cap_body):
                        issues.append(FormatIssue(
                            severity="warning", category="表格", req_id="F4-07",
                            location=f"表格#{t_idx}表题", para_idx=-1,
                            message=f"表题中含有标点符号：{cap_text[:30]}",
                            fix_hint="表标题中不能使用标点符号，请删除",
                        ))
            prev = item
        return issues

    # ------------------------------------------------------------------ F5

    def check_figures(self) -> List[FormatIssue]:
        issues: List[FormatIssue] = []
        paras = self._paragraphs
        ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
        for idx, para in enumerate(paras):
            if para._p.find(f".//{{{ns}}}blip") is None:
                continue
            if idx + 1 < len(paras):
                next_text = paras[idx + 1].text.strip()
                if not RE_FIGURE.match(next_text):
                    issues.append(FormatIssue(
                        severity="warning", category="图片", req_id="F5-02",
                        location=f"第{idx+1}段（图片）", para_idx=idx,
                        message="图片后缺少符合规范的图题（如：图1.1 标题）",
                        fix_hint="在图片下方添加图题，格式为：图X.X 标题文字",
                    ))
            else:
                issues.append(FormatIssue(
                    severity="warning", category="图片", req_id="F5-02",
                    location=f"第{idx+1}段（图片）", para_idx=idx,
                    message="图片后缺少图题",
                    fix_hint="在图片下方添加图题，格式为：图X.X 标题文字",
                ))
        return issues

    # ------------------------------------------------------------------ F6

    def check_formulas(self) -> List[FormatIssue]:
        """检测公式段落格式（F6-01~F6-03）。

        F6-01：公式应使用公式编辑器（OMML/OLE），不应以图片形式嵌入
        F6-02：公式段落应居中对齐
        F6-03：公式编号段落应含制表符（右对齐编号）
        """
        issues: List[FormatIssue] = []

        # OMML 公式命名空间
        NS_MATH = "http://schemas.openxmlformats.org/officeDocument/2006/math"
        NS_DRAW = "http://schemas.openxmlformats.org/drawingml/2006/main"
        # OLE 对象标签
        OLE_TAG = qn("w:object")

        for idx, para in enumerate(self._paragraphs):
            p = para._p

            has_omml = p.find(f"{{{NS_MATH}}}oMath") is not None
            has_ole  = p.find(f".//{OLE_TAG}") is not None
            has_img  = p.find(f".//{{{NS_DRAW}}}blip") is not None

            # F6-01：图片型公式检测（含图片但不含 OMML/OLE，且段落较短）
            if has_img and not has_omml and not has_ole:
                text = para.text.strip()
                # 仅当段落文字极少时才认为是独立公式图片（排除图题）
                if len(text) < 20:
                    from .config import RE_FIGURE
                    if not RE_FIGURE.match(text):
                        issues.append(FormatIssue(
                            severity="warning", category="公式", req_id="F6-01",
                            location=f"第{idx+1}段", para_idx=idx,
                            message="疑似以图片形式插入公式，应使用公式编辑器编辑",
                            fix_hint="请删除图片公式，使用 Word 公式编辑器（插入→公式）重新编辑",
                        ))

            # F6-02：含 OMML 公式的段落应居中
            if has_omml:
                from docx.enum.text import WD_ALIGN_PARAGRAPH
                align = para.paragraph_format.alignment
                if align not in (WD_ALIGN_PARAGRAPH.CENTER, None):
                    issues.append(FormatIssue(
                        severity="warning", category="公式", req_id="F6-02",
                        location=f"第{idx+1}段", para_idx=idx,
                        message="公式段落未居中对齐",
                        fix_hint="将公式段落对齐方式设置为居中",
                    ))

                # F6-03：公式段落应含制表符（用于右对齐编号）
                has_tab = any(
                    child.tag == qn("w:tab")
                    for r in p.findall(qn("w:r"))
                    for child in r
                )
                # 仅当段落文字含括号（疑似有编号）时才检测制表符
                text = para.text
                import re
                if re.search(r'[（(]\d+[.．]\d+[）)]', text) and not has_tab:
                    issues.append(FormatIssue(
                        severity="warning", category="公式", req_id="F6-03",
                        location=f"第{idx+1}段", para_idx=idx,
                        message="公式编号未使用制表位右对齐",
                        fix_hint="请使用制表位将公式编号右对齐至页面右侧",
                    ))

        return issues

    # ------------------------------------------------------------------ F7

    def check_references(self) -> List[FormatIssue]:
        import re as _re
        issues: List[FormatIssue] = []
        paras = self._paragraphs
        ref_start = None
        for idx, para in enumerate(paras):
            if para.text.strip() == "参考文献":
                ref_start = idx
                break
        if ref_start is None:
            return issues

        ref_items: List[str] = []
        for idx in range(ref_start + 1, len(paras)):
            para = paras[idx]
            text = para.text.strip()
            if not text:
                continue
            if text in ("附录", "致谢", "致谢语") or get_paragraph_heading_level(para) == 1:
                break
            ref_items.append(text)

            # F7-03：条目应以 [数字] 开头
            if not RE_REF_ITEM.match(text):
                issues.append(FormatIssue(
                    severity="warning", category="参考文献", req_id="F7-03",
                    location=f"第{idx+1}段", para_idx=idx,
                    message=f"参考文献条目不以 [数字] 开头：{text[:30]}",
                    fix_hint="参考文献条目格式应为：[1] 作者, 标题, ...",
                ))

            # F7-04（原）：悬挂缩进
            pf = para.paragraph_format
            if pf.first_line_indent is not None and pf.first_line_indent >= 0:
                issues.append(FormatIssue(
                    severity="warning", category="参考文献", req_id="F7-04",
                    location=f"第{idx+1}段", para_idx=idx,
                    message="参考文献条目缺少悬挂缩进",
                    fix_hint="将参考文献条目设置为悬挂缩进（约2字符）",
                ))

            # F7-06：条目结尾须以西文「.」结束
            if text and not text.endswith("."):
                issues.append(FormatIssue(
                    severity="warning", category="参考文献", req_id="F7-06",
                    location=f"第{idx+1}段", para_idx=idx,
                    message=f"参考文献条目未以西文'.'结尾：{text[-10:]}",
                    fix_hint="每条参考文献结尾应以西文句点'.'结束",
                ))

        # F7-05：不少于10篇
        if 0 < len(ref_items) < 10:
            issues.append(FormatIssue(
                severity="warning", category="参考文献", req_id="F7-05",
                location="参考文献区", para_idx=-1,
                message=f"参考文献数量不足10篇（当前{len(ref_items)}篇）",
                fix_hint="参考文献不少于10篇，且须全部引用",
            ))

        if ref_items:
            # F7-07：必须包含英文文献（含英文字母条目）
            has_en = any(_re.search(r'[A-Za-z]{4,}', item) for item in ref_items)
            if not has_en:
                issues.append(FormatIssue(
                    severity="warning", category="参考文献", req_id="F7-07",
                    location="参考文献区", para_idx=-1,
                    message="未检测到英文文献，参考文献中必须包含英文文献",
                    fix_hint="请添加至少一篇英文文献",
                ))

            # F7-08：必须包含网络资源（含 [DB/OL]、[EB/OL]、[J/OL] 等标志）
            has_web = any(
                _re.search(r'\[(?:DB|EB|J|M|CP)/OL\]', item, _re.IGNORECASE)
                for item in ref_items
            )
            if not has_web:
                issues.append(FormatIssue(
                    severity="warning", category="参考文献", req_id="F7-08",
                    location="参考文献区", para_idx=-1,
                    message="未检测到网络资源文献（如[DB/OL]、[EB/OL]），参考文献中必须包含网络资源",
                    fix_hint="请添加至少一篇网络资源文献，标注类型如[EB/OL]",
                ))

        return issues

    # ------------------------------------------------------------------ F8

    def check_abstract(self) -> List[FormatIssue]:
        issues: List[FormatIssue] = []
        paras = self._paragraphs
        found_cn = False
        found_keywords = False
        for idx, para in enumerate(paras):
            text = para.text.strip()
            if RE_ABSTRACT_CN.match(text) or RE_ABSTRACT_EN.match(text):
                found_cn = True
                # 检测标题加粗（仅当存在 runs 时检测）
                runs_with_text = [r for r in para.runs if r.text.strip()]
                if runs_with_text:
                    for run in runs_with_text:
                        if not run.bold:
                            issues.append(FormatIssue(
                                severity="warning", category="摘要", req_id="F8-02",
                                location=f"第{idx+1}段", para_idx=idx,
                                message=f"摘要标题未加粗：{text}",
                                fix_hint="将摘要标题设置为加粗",
                            ))
                            break
            if RE_KEYWORDS_CN.match(text):
                found_keywords = True
        if not found_cn:
            issues.append(FormatIssue(
                severity="warning", category="摘要", req_id="F8-01",
                location="全文", para_idx=-1,
                message="未找到摘要段落（应含'摘要'或'Abstract'标题）",
                fix_hint="请确认文档包含摘要部分",
            ))
        if not found_keywords:
            issues.append(FormatIssue(
                severity="warning", category="摘要", req_id="F8-03",
                location="全文", para_idx=-1,
                message="未找到关键词段落（应以'关键词：'开头）",
                fix_hint="请确认文档包含关键词部分",
            ))
        return issues

    # ------------------------------------------------------------------ 引文

    def check_citations(self) -> List[FormatIssue]:
        """检测引文标示规范（F9-01~F9-02）。

        F9-01：各级标题不得使用引文标示
        F9-02：正文引用顺序应与参考文献编号顺序一致
        """
        import re as _re
        issues: List[FormatIssue] = []
        RE_CITE = _re.compile(r'\[(\d+)\]')
        cited_order: list = []

        for idx, para in enumerate(self._paragraphs):
            text = para.text
            level = get_paragraph_heading_level(para)

            # F9-01：标题中不得出现引文标示
            if level is not None:
                if RE_CITE.search(text):
                    issues.append(FormatIssue(
                        severity="warning", category="标题", req_id="F9-01",
                        location=f"第{idx+1}段", para_idx=idx,
                        message=f"{level}级标题中出现引文标示：{text[:30]}",
                        fix_hint="各级标题不得使用引文标示（方括号上标）",
                    ))
                continue

            # 收集正文引用顺序
            for m in RE_CITE.finditer(text):
                num = int(m.group(1))
                cited_order.append((num, idx))

        # F9-02：引用顺序应单调递增（允许重复引用同一文献）
        last_num = 0
        for num, para_idx in cited_order:
            if num < last_num:
                issues.append(FormatIssue(
                    severity="warning", category="参考文献", req_id="F9-02",
                    location=f"第{para_idx+1}段", para_idx=para_idx,
                    message=f"引用顺序错乱：[{num}] 出现在 [{last_num}] 之后",
                    fix_hint="正文引用参考文献的顺序应按参考文献编号顺序依次出现",
                ))
            else:
                last_num = max(last_num, num)

        return issues

    # ------------------------------------------------------------------ 图/表引用

    def check_figure_references(self) -> List[FormatIssue]:
        """检测正文中图的引用规范（F5-04）。

        每幅图必须在正文中有明确说明性引用（「见图X.X」或「如图X.X所示」），
        不能仅写「如下图：」等字样。
        """
        import re as _re
        issues: List[FormatIssue] = []
        RE_FIG_REF_OK  = _re.compile(r'[见如]图\s*\d+[.．]\d+')
        RE_FIG_REF_BAD = _re.compile(r'如下图[：:]|下图[：:]?所示')

        for idx, para in enumerate(self._paragraphs):
            text = para.text
            if RE_FIG_REF_BAD.search(text):
                issues.append(FormatIssue(
                    severity="warning", category="图片", req_id="F5-04",
                    location=f"第{idx+1}段", para_idx=idx,
                    message=f"图引用格式不规范（'如下图'），应写明具体图号：{text[:40]}",
                    fix_hint="正确格式为：'……见图3.5。'或'……如图3.5所示。'",
                ))
        return issues

    def check_table_references(self) -> List[FormatIssue]:
        """检测正文中表的引用规范（F4-10）。"""
        import re as _re
        issues: List[FormatIssue] = []
        RE_TBL_REF_BAD = _re.compile(r'如下表[：:]|下表[：:]?所示')

        for idx, para in enumerate(self._paragraphs):
            text = para.text
            if RE_TBL_REF_BAD.search(text):
                issues.append(FormatIssue(
                    severity="warning", category="表格", req_id="F4-10",
                    location=f"第{idx+1}段", para_idx=idx,
                    message=f"表引用格式不规范（'如下表'），应写明具体表号：{text[:40]}",
                    fix_hint="正确格式为：'……见表3.5。'或'……如表3.5所示。'",
                ))
        return issues

    # ------------------------------------------------------------------ P3

    def check_section_breaks(self) -> List[FormatIssue]:
        """检测分节符/分页规则（SB-01~SB-02）。

        SB-01：文档应含多个节（至少2个），以便前后部分使用不同页码格式
        SB-02：每个节的分节符类型应为奇数页（oddPage）或下一页（nextPage）
        """
        issues: List[FormatIssue] = []
        sections = list(self.doc.sections)

        # SB-01：至少应有2个节（前言/目录节 + 正文节）
        if len(sections) < 2:
            issues.append(FormatIssue(
                severity="warning", category="页面", req_id="SB-01",
                location="文档节设置", para_idx=-1,
                message=f"文档仅有 {len(sections)} 个节，建议将前言/目录与正文分为不同节以设置不同页码格式",
                fix_hint="在目录结束处插入'分节符（下一页）'，在各章开始处插入'分节符（奇数页）'",
            ))
            return issues

        # SB-02：检查各节的分节符类型
        from docx.oxml.ns import qn as _qn
        valid_types = {"oddPage", "evenPage", "nextPage", "continuous"}
        for sec_idx, section in enumerate(sections[:-1]):  # 最后一节无分节符
            sectPr = section._sectPr
            type_elem = sectPr.find(_qn("w:type"))
            sec_type = type_elem.get(_qn("w:val"), "nextPage") if type_elem is not None else "nextPage"
            if sec_type == "continuous" and sec_idx == 0:
                issues.append(FormatIssue(
                    severity="warning", category="页面", req_id="SB-02",
                    location=f"第{sec_idx+1}节", para_idx=-1,
                    message=f"第{sec_idx+1}节分节符类型为'连续'，建议使用'下一页'或'奇数页'",
                    fix_hint="郑重声明后应使用'分节符（下一页）'，各章应使用'分节符（奇数页）'",
                ))
        return issues

    def check_chapter_boundaries(self) -> List[FormatIssue]:
        """检测每章不能以图/表开始和结尾（F5-03、F4-08）。"""
        import re as _re
        issues: List[FormatIssue] = []
        NS_DRAW = "http://schemas.openxmlformats.org/drawingml/2006/main"

        # 收集章节边界：每个一级标题后的第一个非空块，及下一个一级标题前的最后一个非空块
        from .utils import iter_block_items
        from docx.table import Table as _Table

        chapters: list = []  # [(章标题idx, 起始块列表, 结束块列表)]
        blocks = list(iter_block_items(self.doc))
        chapter_starts: list = []  # 每章第一个块的索引

        # 找所有一级标题位置
        h1_positions = []
        for i, block in enumerate(blocks):
            if isinstance(block, Paragraph) and get_paragraph_heading_level(block) == 1:
                h1_positions.append(i)

        def _is_figure_or_table(block) -> bool:
            if isinstance(block, _Table):
                return True
            if isinstance(block, Paragraph):
                return block._p.find(f".//{{{NS_DRAW}}}blip") is not None
            return False

        for ci, h1_pos in enumerate(h1_positions):
            # 章节范围：h1_pos+1 到 下一章h1_pos-1（或文档末）
            end_pos = h1_positions[ci + 1] if ci + 1 < len(h1_positions) else len(blocks)
            chapter_blocks = [
                b for b in blocks[h1_pos + 1:end_pos]
                if not (isinstance(b, Paragraph) and not b.text.strip())
            ]
            if not chapter_blocks:
                continue

            h1_text = blocks[h1_pos].text.strip()[:20]

            # 检查章首
            first_block = chapter_blocks[0]
            if _is_figure_or_table(first_block):
                issues.append(FormatIssue(
                    severity="warning", category="图片" if isinstance(first_block, Paragraph) else "表格",
                    req_id="F5-03" if isinstance(first_block, Paragraph) else "F4-08",
                    location=f"章节：{h1_text}", para_idx=-1,
                    message=f"章节「{h1_text}」以图/表开始，不符合规范",
                    fix_hint="每章不能以图或表开始，请在章首添加引导段落",
                ))

            # 检查章尾
            last_block = chapter_blocks[-1]
            if _is_figure_or_table(last_block):
                issues.append(FormatIssue(
                    severity="warning", category="图片" if isinstance(last_block, Paragraph) else "表格",
                    req_id="F5-03" if isinstance(last_block, Paragraph) else "F4-08",
                    location=f"章节：{h1_text}", para_idx=-1,
                    message=f"章节「{h1_text}」以图/表结尾，不符合规范",
                    fix_hint="每章不能以图或表结尾，请在章末添加说明段落",
                ))

        return issues

    def check_footnotes(self) -> List[FormatIssue]:
        """检测脚注（页末注）格式（FN-01）。

        FN-01：脚注正文字体应为宋体五号
        """
        issues: List[FormatIssue] = []
        # python-docx 通过 document.part.footnotes_part 访问脚注
        try:
            fns_part = self.doc.part.footnotes_part
            if fns_part is None:
                return issues
        except AttributeError:
            return issues

        NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
        expected_sz = "21"  # 五号 = 10.5pt = 21 half-points

        for fn_elem in fns_part._element.findall(f"{{{NS_W}}}footnote"):
            fn_id = fn_elem.get(f"{{{NS_W}}}id", "?")
            # 跳过分隔线脚注（id=-1/0）
            if fn_id in ("-1", "0"):
                continue
            for r_elem in fn_elem.iter(f"{{{NS_W}}}r"):
                rPr = r_elem.find(f"{{{NS_W}}}rPr")
                if rPr is None:
                    continue
                sz_elem = rPr.find(f"{{{NS_W}}}sz")
                if sz_elem is not None:
                    val = sz_elem.get(f"{{{NS_W}}}val", "")
                    if val and val != expected_sz:
                        issues.append(FormatIssue(
                            severity="warning", category="系统", req_id="FN-01",
                            location=f"脚注#{fn_id}", para_idx=-1,
                            message=f"脚注#{fn_id} 字号不符（当前{val}半点，应为21半点即五号）",
                            fix_hint="将脚注字体设置为宋体五号（10.5pt）",
                        ))
        return issues

    def check_large_table_continuation(self) -> List[FormatIssue]:
        """检测跨页大表是否有续表标注（F4-09）。

        启发式策略：若表格行数超过阈值（15行），认为可能跨页，
        检测文档中下一个同编号的表题是否含「续」字。
        """
        import re as _re
        issues: List[FormatIssue] = []
        from .utils import iter_block_items
        from docx.table import Table as _Table

        LARGE_TABLE_ROWS = 15  # 超过此行数视为可能跨页
        blocks = list(iter_block_items(self.doc))

        for i, block in enumerate(blocks):
            if not isinstance(block, _Table):
                continue
            if len(block.rows) < LARGE_TABLE_ROWS:
                continue

            # 获取此表格的表题（前一段）
            prev = blocks[i - 1] if i > 0 else None
            if not (isinstance(prev, Paragraph) and RE_TABLE_CAP.match(prev.text.strip())):
                continue

            cap_text = prev.text.strip()
            # 提取表编号（如 "表2.1"）
            m = RE_TABLE_CAP.match(cap_text)
            if not m:
                continue
            table_num = f"表{m.group(1)}.{m.group(2)}"

            # 在后续块中查找同编号续表标注
            found_continuation = False
            for j in range(i + 1, min(i + 30, len(blocks))):
                b = blocks[j]
                if isinstance(b, Paragraph):
                    txt = b.text.strip()
                    if table_num in txt and "续" in txt:
                        found_continuation = True
                        break

            if not found_continuation:
                issues.append(FormatIssue(
                    severity="warning", category="表格", req_id="F4-09",
                    location=f"{table_num}（{cap_text[:20]}）", para_idx=-1,
                    message=f"{table_num} 行数较多（{len(block.rows)}行），若跨页应在下页添加续表表头",
                    fix_hint=f"下页表格前添加表题：{table_num}（续） 原标题",
                ))

        return issues
