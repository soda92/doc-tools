import asyncio

import pytest

from doc_tools import mcp_server


def test_convert_markdown_file_tool(tmp_path):
    src = tmp_path / "article.md"
    src.write_text(
        "---\ntitle: '工具标题'\ndescription: '摘要'\n---\n\n## 小节\n\n正文\n",
        encoding="utf-8",
    )
    out_dir = tmp_path / "out"

    result = mcp_server.convert_markdown_file(str(src), output_dir=str(out_dir))
    assert result["title"] == "工具标题"
    assert result["output"] == str((out_dir / "工具标题.docx").resolve())
    assert (out_dir / "工具标题.docx").is_file()


def test_convert_markdown_batch_tool(tmp_path):
    a = tmp_path / "a.md"
    b = tmp_path / "b.md"
    a.write_text("# 第一篇\n\nA\n", encoding="utf-8")
    b.write_text("# 第二篇\n\nB\n", encoding="utf-8")
    out_dir = tmp_path / "out"

    result = mcp_server.convert_markdown_batch([str(a), str(b)], output_dir=str(out_dir))
    assert result["count"] == 2
    assert (out_dir / "第一篇.docx").is_file()
    assert (out_dir / "第二篇.docx").is_file()


def test_convert_markdown_text_tool(tmp_path):
    dst = tmp_path / "text.docx"
    result = mcp_server.convert_markdown_text(
        "# 文本转换\n\n| A | B |\n| --- | --- |\n| 1 | 2 |\n",
        str(dst),
        title="覆盖标题",
    )
    assert result["output"] == str(dst.resolve())
    assert result["title"] == "覆盖标题"
    assert dst.is_file()


def test_convert_markdown_file_rejects_conflicting_outputs(tmp_path):
    src = tmp_path / "a.md"
    src.write_text("# A\n", encoding="utf-8")
    with pytest.raises(ValueError):
        mcp_server.convert_markdown_file(
            str(src), output_dir=str(tmp_path), output_path=str(tmp_path / "x.docx")
        )


def test_mcp_server_registers_tools():
    tools = asyncio.run(mcp_server.mcp.list_tools())
    names = {tool.name for tool in tools}
    assert {
        "convert_markdown_file",
        "convert_markdown_batch",
        "convert_markdown_text",
    } <= names
