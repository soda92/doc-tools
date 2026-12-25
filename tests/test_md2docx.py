from pathlib import Path

from docx import Document

from doc_tools import cli
from doc_tools.md2docx import (
    convert,
    convert_text,
    default_output_path,
    parse_front_matter,
    safe_filename,
)


def _doc(path: Path):
    return Document(str(path))


def test_front_matter_title_description_and_meta(tmp_path):
    md = """---
date: '2026-12-25T08:00:00+08:00'
title: '测试文档标题'
description: '这是文档摘要'
tags: ["OpenVPN", "Go"]
---

## 第一节

正文内容。
"""
    src = tmp_path / "input.md"
    src.write_text(md, encoding="utf-8")
    dst = tmp_path / "out.docx"
    convert(src, dst)

    doc = _doc(dst)
    texts = [p.text for p in doc.paragraphs]
    assert texts[0] == "测试文档标题"
    assert "这是文档摘要" in texts
    assert any("2026-12-25" in t and "OpenVPN" in t for t in texts)
    assert any("第一节" in t for t in texts)
    assert any("正文内容" in t for t in texts)


def test_tables_code_block_footnotes_and_links(tmp_path):
    md = """正文引用[^note]。

| 名称 | 说明 |
| --- | --- |
| A | 第一行 |

```go
fmt.Println("hello")
```

[^note]: 参考 [示例链接](https://example.com/doc)
"""
    dst = tmp_path / "out.docx"
    convert_text(md, dst, title="代码与表格")

    doc = _doc(dst)
    all_text = "\n".join(p.text for p in doc.paragraphs)
    table_texts = [
        "\n".join(cell.text for row in table.rows for cell in row.cells)
        for table in doc.tables
    ]
    assert any("fmt.Println" in t for t in table_texts)
    assert any("第一行" in t for t in table_texts)
    assert "注释" in all_text
    assert "[1]" in all_text
    assert "参考 示例链接" in all_text
    rel_targets = [rel.target_ref for rel in doc.part.rels.values()]
    assert "https://example.com/doc" in rel_targets


def test_ordered_lists_restart_numbering(tmp_path):
    md = """1. first
2. second

中间段落

1. alpha
2. beta
"""
    dst = tmp_path / "out.docx"
    convert_text(md, dst, title="列表")

    doc = _doc(dst)
    texts = [p.text for p in doc.paragraphs]
    assert "1. first" in texts
    assert "2. second" in texts
    assert "1. alpha" in texts
    assert "2. beta" in texts
    assert "3. alpha" not in texts


def test_inline_code_bold_italic_and_blockquote(tmp_path):
    md = """包含 `code`、**粗体** 和 *斜体*。

> 引用内容
"""
    dst = tmp_path / "out.docx"
    convert_text(md, dst, title="行内样式")

    doc = _doc(dst)
    all_text = "\n".join(p.text for p in doc.paragraphs)
    assert "包含 code" in all_text
    assert "粗体" in all_text
    assert "斜体" in all_text
    assert "引用内容" in all_text


def test_default_output_path_uses_title_and_output_dir(tmp_path):
    src = tmp_path / "post.md"
    src.write_text(
        "---\ntitle: '标题: 带符号?'\n---\n\n# 忽略\n", encoding="utf-8"
    )
    assert default_output_path(src) == tmp_path / "标题- 带符号-.docx"

    out_dir = tmp_path / "docs"
    assert default_output_path(src, out_dir) == out_dir / "标题- 带符号-.docx"


def test_cli_batch_convert_to_output_dir(tmp_path, capsys):
    a = tmp_path / "a.md"
    b = tmp_path / "b.md"
    a.write_text("---\ntitle: '第一篇'\n---\n\n正文 A\n", encoding="utf-8")
    b.write_text("# 第二篇\n\n正文 B\n", encoding="utf-8")
    out_dir = tmp_path / "out"

    rc = cli.main([str(a), str(b), "-o", str(out_dir)])
    assert rc == 0
    assert (out_dir / "第一篇.docx").is_file()
    assert (out_dir / "第二篇.docx").is_file()
    stdout = capsys.readouterr().out
    assert "第一篇.docx" in stdout
    assert "第二篇.docx" in stdout


def test_cli_title_override_requires_single_input(tmp_path):
    a = tmp_path / "a.md"
    b = tmp_path / "b.md"
    a.write_text("# A\n", encoding="utf-8")
    b.write_text("# B\n", encoding="utf-8")
    try:
        cli.main([str(a), str(b), "--title", "自定义"])
    except SystemExit as exc:
        assert exc.code == 2
    else:
        raise AssertionError("expected SystemExit")

    out = tmp_path / "out"
    rc = cli.main([str(a), "-o", str(out), "--title", "自定义标题"])
    assert rc == 0
    assert (out / "自定义标题.docx").is_file()


def test_parse_front_matter_and_safe_filename():
    meta, body = parse_front_matter("---\ntitle: '你好'\n---\n\n正文")
    assert meta["title"] == "你好"
    assert body.strip() == "正文"
    assert safe_filename('a/b:c*?') == "a-b-c--"
    assert safe_filename("...") == "document"
