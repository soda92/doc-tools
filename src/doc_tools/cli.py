"""md2docx 命令行入口。"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from .md2docx import convert, default_output_path, safe_filename


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="md2docx",
        description="把 Markdown 转为 DOCX（支持 front matter、表格、代码块、脚注）",
    )
    parser.add_argument("inputs", nargs="+", type=Path, help="输入 Markdown 文件")
    parser.add_argument(
        "-o",
        "--output-dir",
        type=Path,
        help="输出目录（默认写到每个输入文件同目录）",
    )
    parser.add_argument(
        "--title",
        help="覆盖文档标题（仅支持单个输入文件）",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    inputs = args.inputs
    for src in inputs:
        if not src.is_file():
            parser.error(f"输入文件不存在: {src}")
    if args.title and len(inputs) > 1:
        parser.error("--title 只能和单个输入文件一起使用")

    output_dir = args.output_dir
    if output_dir is not None:
        output_dir = output_dir.expanduser()
        output_dir.mkdir(parents=True, exist_ok=True)

    for src in inputs:
        src = src.expanduser()
        if args.title:
            dst = (output_dir if output_dir is not None else src.parent) / (
                safe_filename(args.title) + ".docx"
            )
        else:
            dst = default_output_path(src, output_dir)
        result = convert(src, dst, title=args.title)
        print(result)
    return 0


if __name__ == "__main__":
    sys.exit(main())
