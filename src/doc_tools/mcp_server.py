"""doc-tools 的 MCP stdio 服务入口。"""

from __future__ import annotations

import sys
from pathlib import Path

from mcp.server.mcpserver import MCPServer

from . import __version__
from .md2docx import (
    convert,
    convert_text,
    default_output_path,
    derive_title,
)

mcp = MCPServer(
    name="doc-tools",
    version=__version__,
    instructions=(
        "Personal document conversion tools. Use convert_markdown_file or "
        "convert_markdown_batch for Markdown files on disk, and "
        "convert_markdown_text when the Markdown content is provided directly. "
        "All tools produce .docx files with front matter, tables, code blocks, "
        "footnotes and clickable links preserved."
    ),
)


def _expand_path(path: str) -> Path:
    return Path(path).expanduser().resolve()


def _output_path(
    src: Path,
    output_dir: str | None = None,
    output_path: str | None = None,
    title: str | None = None,
) -> Path:
    if output_dir and output_path:
        raise ValueError("output_dir 和 output_path 不能同时指定")
    if output_path:
        return _expand_path(output_path)
    target_dir = _expand_path(output_dir) if output_dir else None
    return default_output_path(src, target_dir, title=title).resolve()


@mcp.tool()
def convert_markdown_file(
    input_path: str,
    output_dir: str | None = None,
    output_path: str | None = None,
    title: str | None = None,
) -> dict:
    """Convert one Markdown file to DOCX.

    Args:
        input_path: Path to the source .md file.
        output_dir: Directory for the generated .docx (uses title as filename).
        output_path: Explicit output .docx path; mutually exclusive with output_dir.
        title: Optional title override (also used for output filename when output_path is unset).
    """
    src = _expand_path(input_path)
    if not src.is_file():
        raise FileNotFoundError(f"输入文件不存在: {src}")
    dst = _output_path(src, output_dir=output_dir, output_path=output_path, title=title)
    convert(src, dst, title=title)
    return {
        "input": str(src),
        "output": str(dst),
        "title": (title or "").strip() or derive_title(src),
    }


@mcp.tool()
def convert_markdown_batch(input_paths: list[str], output_dir: str | None = None) -> dict:
    """Convert multiple Markdown files to DOCX.

    Args:
        input_paths: List of source .md files.
        output_dir: Optional output directory; defaults to each file's directory.
    """
    if not input_paths:
        raise ValueError("input_paths 不能为空")
    target_dir = _expand_path(output_dir) if output_dir else None
    results = []
    for raw_path in input_paths:
        src = _expand_path(raw_path)
        if not src.is_file():
            raise FileNotFoundError(f"输入文件不存在: {src}")
        dst = default_output_path(src, target_dir).resolve()
        convert(src, dst)
        results.append(
            {
                "input": str(src),
                "output": str(dst),
                "title": derive_title(src),
            }
        )
    return {"count": len(results), "results": results}


@mcp.tool()
def convert_markdown_text(
    markdown: str,
    output_path: str,
    title: str | None = None,
) -> dict:
    """Convert Markdown text directly to a DOCX file.

    Args:
        markdown: Markdown content to convert.
        output_path: Destination .docx path.
        title: Optional document title override.
    """
    dst = _expand_path(output_path)
    convert_text(markdown, dst, title=title)
    return {"output": str(dst), "title": title or ""}


def main() -> None:
    mcp.run(transport="stdio")


if __name__ == "__main__":
    sys.exit(main())
