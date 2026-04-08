"""字体格式化器 — F2 正文及标题中英文字体设置。"""

from __future__ import annotations

import copy
from typing import List

from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.text.paragraph import Paragraph
from docx.text.run import Run

from .config import (
    FONT_CN_BODY, FONT_CN_HEADING, FONT_EN,
    SIZE_BODY, SIZE_HEADING1, SIZE_HEADING2, SIZE_HEADING3, SIZE_HEADING4,
)
from .utils import get_paragraph_heading_level, set_east_asia_font, is_chinese


# ---------------------------------------------------------------------------
# 底层工具
# ---------------------------------------------------------------------------

def _set_run_size(run: Run, size) -> None:
    run.font.size = size


def _split_run_by_charset(run: Run) -> List[Run]:
    """将混合中英文 run 拆分为若干纯中文/纯英文 run，保留原格式属性。

    若 run 文本全为一类字符，直接返回 [run]（不拆分）。
    拆分失败时回滚并返回原 [run]。
    """
    text = run.text
    if not text:
        return [run]

    # 检查是否需要拆分
    has_cn = any(is_chinese(c) for c in text)
    has_en = any(not is_chinese(c) and not c.isspace() for c in text)
    if not (has_cn and has_en):
        return [run]

    # 保存原始 XML 以备回滚
    original_xml = copy.deepcopy(run._r)

    try:
        # 将文本按中/非中分段
        segments: List[tuple] = []  # (text_fragment, is_cn)
        current_chars = [text[0]]
        current_cn = is_chinese(text[0])
        for ch in text[1:]:
            ch_cn = is_chinese(ch)
            if ch_cn == current_cn or ch.isspace():
                current_chars.append(ch)
            else:
                segments.append((''.join(current_chars), current_cn))
                current_chars = [ch]
                current_cn = ch_cn
        segments.append((''.join(current_chars), current_cn))

        if len(segments) <= 1:
            return [run]

        # 第一段复用原 run
        p = run._r.getparent()
        first_seg, first_cn = segments[0]
        run.text = first_seg
        new_runs = [run]

        # 后续段插入新 run（复制原 rPr）
        insert_pos = list(p).index(run._r) + 1
        for seg_text, seg_cn in segments[1:]:
            new_r = OxmlElement('w:r')
            # 复制 rPr
            orig_rPr = run._r.find(qn('w:rPr'))
            if orig_rPr is not None:
                new_r.append(copy.deepcopy(orig_rPr))
            t = OxmlElement('w:t')
            t.text = seg_text
            if seg_text.startswith(' ') or seg_text.endswith(' '):
                t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
            new_r.append(t)
            p.insert(insert_pos, new_r)
            insert_pos += 1
            # 包装成 Run 对象
            new_runs.append(Run(new_r, run._parent))

        return new_runs
    except Exception:
        # 回滚
        run._r.getparent().replace(run._r, original_xml)
        return [run]


def set_run_font(run: Run, cn_font: str, en_font: str, size=None) -> None:
    """对单个 run 设置中英文字体和字号。"""
    set_east_asia_font(run, cn_font, en_font)
    if size is not None:
        run.font.size = size


# ---------------------------------------------------------------------------
# 公共接口
# ---------------------------------------------------------------------------

def format_body_fonts(doc: Document) -> list:
    """格式化所有正文段落字体（跳过标题），返回日志。"""
    count = 0
    for para in doc.paragraphs:
        if get_paragraph_heading_level(para) is not None:
            continue
        if not para.text.strip():
            continue
        _apply_fonts_to_paragraph(para, FONT_CN_BODY, FONT_EN, SIZE_BODY)
        count += 1
    return [f"[F2] 已格式化 {count} 个正文段落字体"]


def format_heading_fonts(doc: Document) -> list:
    """格式化所有标题段落字体，返回日志。"""
    size_map = {
        1: SIZE_HEADING1,
        2: SIZE_HEADING2,
        3: SIZE_HEADING3,
        4: SIZE_HEADING4,
    }
    cn_font_map = {
        1: FONT_CN_HEADING,
        2: FONT_CN_HEADING,
        3: FONT_CN_BODY,
        4: FONT_CN_BODY,
    }
    count = 0
    for para in doc.paragraphs:
        level = get_paragraph_heading_level(para)
        if level is None:
            continue
        cn_font = cn_font_map.get(level, FONT_CN_BODY)
        size    = size_map.get(level, SIZE_BODY)
        _apply_fonts_to_paragraph(para, cn_font, FONT_EN, size)
        count += 1
    return [f"[F2] 已格式化 {count} 个标题段落字体"]


# ---------------------------------------------------------------------------
# 内部实现
# ---------------------------------------------------------------------------

def _apply_fonts_to_paragraph(
    para: Paragraph,
    cn_font: str,
    en_font: str,
    size,
) -> None:
    """对段落内所有 run 应用字体设置（含中英混排拆分）。"""
    original_runs = list(para.runs)
    for run in original_runs:
        sub_runs = _split_run_by_charset(run)
        for sr in sub_runs:
            text = sr.text
            if not text:
                continue
            sr_has_cn = any(is_chinese(c) for c in text)
            if sr_has_cn:
                set_run_font(sr, cn_font, en_font, size)
            else:
                set_run_font(sr, cn_font, en_font, size)


class FontFormatter:
    """F2 字体格式化器（Pipeline 调用接口）。"""

    def __init__(self, doc: Document) -> None:
        self.doc = doc

    def format(self) -> list:
        logs = []
        logs.extend(format_body_fonts(self.doc))
        logs.extend(format_heading_fonts(self.doc))
        return logs

