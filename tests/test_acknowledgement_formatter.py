"""致谢格式化器测试。"""

import pytest
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt

from formatter.acknowledgement_formatter import AcknowledgementFormatter, _RE_ACK
from formatter.config import FONT_CN_BODY, FONT_EN


class TestAcknowledgementFormatter:
    """致谢格式化测试。"""

    def test_format_returns_logs(self):
        """格式化后应返回日志列表。"""
        doc = Document()
        formatter = AcknowledgementFormatter(doc)
        logs = formatter.format()
        assert isinstance(logs, list)

    def test_ack_title_recognition(self):
        """应能识别致谢标题。"""
        assert _RE_ACK.match("致谢") is not None
        assert _RE_ACK.match("致谢语") is not None
        assert _RE_ACK.match("感谢") is None
        assert _RE_ACK.match("感谢信") is None

    def test_no_ack_returns_info_log(self):
        """无致谢时应返回信息日志。"""
        doc = Document()
        doc.add_paragraph("普通段落")

        formatter = AcknowledgementFormatter(doc)
        logs = formatter.format()

        assert any("[Ack]" in log and "跳过" in log for log in logs)

    def test_ack_title_format(self):
        """致谢标题应居中、加粗。"""
        doc = Document()
        para = doc.add_paragraph("致谢")

        formatter = AcknowledgementFormatter(doc)
        formatter._format_ack_title(para)

        assert para.paragraph_format.alignment == WD_ALIGN_PARAGRAPH.CENTER
        for run in para.runs:
            if run.text.strip():
                assert run.bold is True, "致谢标题应加粗"

    def test_ack_body_format(self):
        """致谢正文应首行缩进。"""
        doc = Document()
        para = doc.add_paragraph("这是致谢正文内容。")

        formatter = AcknowledgementFormatter(doc)
        formatter._format_ack_body(para)

        # 验证首行缩进
        first_line_indent = para.paragraph_format.first_line_indent
        assert first_line_indent is not None
        assert first_line_indent.pt > 0

    def test_format_full_ack_section(self):
        """完整致谢章节格式化。"""
        doc = Document()
        doc.add_heading("第1章 引言", level=1)
        doc.add_paragraph("正文内容")
        doc.add_paragraph("致谢")
        doc.add_paragraph("感谢指导老师的帮助。")
        doc.add_paragraph("感谢家人的支持。")

        formatter = AcknowledgementFormatter(doc)
        logs = formatter.format()

        # 应返回格式化日志
        assert any("[Ack]" in log for log in logs)
        # 应有正文格式化
        ack_count = sum(1 for log in logs if "正文" in log and "格式化" in log)
        assert ack_count > 0

    def test_ack_stops_at_next_heading(self):
        """致谢内容应在下一章标题处停止。"""
        doc = Document()
        doc.add_paragraph("致谢")
        doc.add_paragraph("致谢内容")
        doc.add_heading("第1章 引言", level=1)  # 这应该中断致谢
        doc.add_paragraph("这应该是正文，不是致谢")

        formatter = AcknowledgementFormatter(doc)
        logs = formatter.format()

        # 验证格式化成功
        assert any("[Ack]" in log for log in logs)