#!/usr/bin/env python3
"""本科毕业论文格式化工具 — CLI 入口。

用法（三线表转换，原有功能）：
  python main.py input.docx                        # 仅三线表转换
  python main.py input.docx --batch                # 批量转换目录

用法（论文全文格式化，新功能）：
  python main.py input.docx --format               # 全文格式化，输出 input_formatted.docx
  python main.py input.docx --format -o out.docx   # 指定输出路径
  python main.py input.docx --detect               # 仅检测格式问题，不修改文档
  python main.py input.docx --format --no-F6       # 关闭公式编号
"""

import argparse
import sys
from pathlib import Path

from three_line_table import convert_file, convert_directory


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="main.py",
        description="本科毕业论文格式化工具（含三线表转换）。",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=(
            "示例：\n"
            "  python main.py input.docx                  # 三线表转换\n"
            "  python main.py input.docx --format         # 全文格式化\n"
            "  python main.py input.docx --detect         # 格式检测\n"
            "  python main.py ./docs/ --batch             # 批量三线表转换\n"
        ),
    )

    parser.add_argument(
        "input",
        metavar="INPUT",
        help="输入的 .docx 文件路径，或使用 --batch 时指定目录路径。",
    )
    parser.add_argument(
        "-o", "--output",
        metavar="OUTPUT",
        default=None,
        help="输出文件路径（单文件模式有效）。默认在原文件名后追加后缀。",
    )

    # ---- 模式选择 ----
    mode_group = parser.add_mutually_exclusive_group()
    mode_group.add_argument(
        "--format",
        action="store_true",
        help="全文格式化模式：运行完整格式化流水线。",
    )
    mode_group.add_argument(
        "--detect",
        action="store_true",
        help="格式检测模式：只读扫描，输出问题报告，不修改文档。",
    )
    mode_group.add_argument(
        "--batch",
        action="store_true",
        help="批量三线表转换模式：将 INPUT 视为目录。",
    )

    # ---- 三线表 CLI 选项（原有）----
    parser.add_argument("--overwrite", action="store_true",
                        help="覆盖原文件（仅单文件三线表模式有效）。")
    parser.add_argument("--suffix", metavar="SUFFIX", default="_3line",
                        help="批量模式输出后缀，默认 '_3line'。")
    parser.add_argument("--recursive", action="store_true",
                        help="批量模式下递归处理子目录。")
    parser.add_argument("--top-pt",    metavar="PT", type=float, default=None)
    parser.add_argument("--mid-pt",    metavar="PT", type=float, default=None)
    parser.add_argument("--bottom-pt", metavar="PT", type=float, default=None)

    # ---- 全文格式化选项 ----
    parser.add_argument("--no-F1", action="store_true", help="跳过 F1 页面设置。")
    parser.add_argument("--no-F2", action="store_true", help="跳过 F2 字体格式化。")
    parser.add_argument("--no-F3", action="store_true", help="跳过 F3 标题层级。")
    parser.add_argument("--no-F4", action="store_true", help="跳过 F4 三线表。")
    parser.add_argument("--no-F5", action="store_true", help="跳过 F5 插图。")
    parser.add_argument("--no-F6", action="store_true", help="跳过 F6 公式编号（默认已关闭）。")
    parser.add_argument("--F6",    action="store_true", help="启用 F6 公式编号。")
    parser.add_argument("--no-F7", action="store_true", help="跳过 F7 参考文献。")
    parser.add_argument("--no-F8", action="store_true", help="跳过 F8 摘要。")

    return parser


def run_format(args) -> int:
    """执行全文格式化模式。"""
    from docx import Document
    from formatter.pipeline import FormattingPipeline, FormatOptions

    input_path = Path(args.input)
    if not input_path.is_file():
        print(f"[错误] 输入文件不存在：'{input_path}'", file=sys.stderr)
        return 1

    output_path = args.output
    if output_path is None:
        output_path = str(input_path.parent / f"{input_path.stem}_formatted{input_path.suffix}")

    options = FormatOptions(
        page_setup = not args.no_F1,
        fonts      = not args.no_F2,
        headings   = not args.no_F3,
        tables     = not args.no_F4,
        figures    = not args.no_F5,
        formulas   = args.F6 and not args.no_F6,
        references = not args.no_F7,
        abstract   = not args.no_F8,
    )

    print(f"正在格式化：{input_path.name} ...")
    try:
        doc = Document(str(input_path))
        pipeline = FormattingPipeline(doc, options)

        def _progress(step, total, name):
            print(f"  [{step}/{total}] {name}")

        logs = pipeline.run(progress_cb=_progress)
        doc.save(output_path)
    except PermissionError:
        print("[错误] 文件被占用，请关闭 Word/WPS 后重试。", file=sys.stderr)
        return 1
    except Exception as exc:
        print(f"[错误] 格式化失败：{exc}", file=sys.stderr)
        return 1

    print(f"\n格式化完成，共 {len(logs)} 条日志：")
    for log in logs:
        print(" ", log)
    print(f"\n已保存到：{output_path}")
    return 0


def run_detect(args) -> int:
    """执行格式检测模式。"""
    from docx import Document
    from formatter.detector import DocumentDetector

    input_path = Path(args.input)
    if not input_path.is_file():
        print(f"[错误] 输入文件不存在：'{input_path}'", file=sys.stderr)
        return 1

    print(f"正在检测：{input_path.name} ...\n")
    try:
        doc = Document(str(input_path))
        detector = DocumentDetector(doc)
        issues = detector.detect_all()
    except Exception as exc:
        print(f"[错误] 检测失败：{exc}", file=sys.stderr)
        return 1

    errors   = [i for i in issues if i.severity == "error"]
    warnings = [i for i in issues if i.severity == "warning"]

    print(f"检测完成：共 {len(issues)} 个问题（{len(errors)} 错误，{len(warnings)} 警告）\n")

    for issue in issues:
        icon = "[E]" if issue.severity == "error" else "[W]"
        print(f"{icon} [{issue.req_id}] {issue.category} | {issue.location}")
        print(f"    {issue.message}")
        print(f"    修复建议：{issue.fix_hint}")
        print()

    return 0 if not errors else 1


def run_batch(args) -> int:
    """执行批量三线表转换模式。"""
    input_path = Path(args.input)
    if not input_path.is_dir():
        print(f"[错误] --batch 模式下 INPUT 必须是目录：'{input_path}'", file=sys.stderr)
        return 1
    if args.output:
        print("[警告] --batch 模式下 -o/--output 参数无效，已忽略。", file=sys.stderr)
    try:
        results = convert_directory(
            str(input_path),
            suffix=args.suffix,
            recursive=args.recursive,
            top_pt=args.top_pt,
            mid_pt=args.mid_pt,
            bottom_pt=args.bottom_pt,
        )
    except NotADirectoryError as e:
        print(f"[错误] {e}", file=sys.stderr)
        return 1
    except Exception as e:
        print(f"[错误] 批量转换时发生意外错误：{e}", file=sys.stderr)
        return 1
    return 0 if results is not None else 1


def run_single_three_line(args) -> int:
    """执行单文件三线表转换（默认模式）。"""
    input_path = Path(args.input)
    if not input_path.is_file():
        print(f"[错误] 输入文件不存在：'{input_path}'", file=sys.stderr)
        return 1
    if input_path.suffix.lower() != ".docx":
        print(f"[错误] 仅支持 .docx 格式，当前：'{input_path.suffix}'", file=sys.stderr)
        return 1

    output_path = args.output
    if args.overwrite and output_path is None:
        output_path = str(input_path)

    try:
        out = convert_file(
            str(input_path),
            output_path=output_path,
            overwrite=args.overwrite,
            top_pt=args.top_pt,
            mid_pt=args.mid_pt,
            bottom_pt=args.bottom_pt,
        )
        print(f"[完成] {input_path.name}  ->  {Path(out).name}")
        return 0
    except FileNotFoundError as e:
        print(f"[错误] {e}", file=sys.stderr)
        return 1
    except ValueError as e:
        print(f"[错误] {e}", file=sys.stderr)
        return 1
    except Exception as e:
        print(f"[错误] 转换时发生意外错误：{e}", file=sys.stderr)
        return 1


def main() -> int:
    parser = build_parser()
    args = parser.parse_args()

    if args.format:
        return run_format(args)
    elif args.detect:
        return run_detect(args)
    elif args.batch:
        return run_batch(args)
    else:
        return run_single_three_line(args)


if __name__ == "__main__":
    sys.exit(main())
