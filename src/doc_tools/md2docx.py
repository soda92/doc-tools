"""把 Markdown（含 front matter、表格、代码块、脚注）转换为 DOCX。"""

from __future__ import annotations

import re
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from markdown_it import MarkdownIt

from .styles import (
    CJK_FONT,
    CODE_FONT,
    LATIN_FONT,
    add_hyperlink,
    configure_document,
    set_cell_margins,
    set_cell_shading,
    set_paragraph_border,
    set_run_font,
    set_table_borders,
    set_table_no_borders,
)

FOOTNOTE_MARKER_RE = re.compile(r"\u27e6FN:(\d+)\u27e7")
INVALID_FILENAME_RE = re.compile(r'[<>:"/\\|?*\x00-\x1f]')


def parse_front_matter(text: str):
    """返回 (front matter dict, body)。"""
    meta = {}
    if text.startswith("---"):
        parts = text.split("---", 2)
        if len(parts) >= 3:
            raw = parts[1]
            body = parts[2].lstrip("\n")
            for line in raw.splitlines():
                if ":" in line:
                    key, value = line.split(":", 1)
                    meta[key.strip()] = value.strip().strip("'\"")
            return meta, body
    return meta, text


def _first_h1(body: str) -> str:
    in_fence = False
    for line in body.splitlines():
        stripped = line.strip()
        if stripped.startswith("```"):
            in_fence = not in_fence
            continue
        if in_fence:
            continue
        m = re.match(r"^#\s+(.+?)\s*$", line)
        if m:
            return m.group(1)
    return ""


def derive_title(src: Path, meta: dict | None = None, body: str | None = None) -> str:
    """优先 front matter title，其次首个 H1，最后文件名。"""
    if meta is None or body is None:
        text = src.read_text(encoding="utf-8")
        meta, body = parse_front_matter(text)
    title = (meta.get("title") or "").strip() or _first_h1(body).strip()
    if not title:
        title = src.stem
    return title.replace("`", "").replace("**", "").replace("*", "").strip() or src.stem


def safe_filename(name: str) -> str:
    cleaned = INVALID_FILENAME_RE.sub("-", name).strip().strip(".")
    return cleaned or "document"


def default_output_path(
    src: Path, output_dir: Path | None = None, title: str | None = None
) -> Path:
    doc_title = (title or "").strip() or derive_title(src)
    filename = safe_filename(doc_title) + ".docx"
    target_dir = output_dir if output_dir is not None else src.parent
    return target_dir / filename


def extract_footnotes(body: str):
    """提取 [^id]: 定义，并把正文引用替换为内部占位符。"""
    defs = {}
    kept = []
    for line in body.splitlines():
        m = re.match(r"^\[\^([^\]]+)\]:\s*(.*)$", line)
        if m:
            defs[m.group(1)] = m.group(2).strip()
        else:
            kept.append(line)
    order = []

    def repl(match):
        fid = match.group(1)
        if fid not in defs:
            return match.group(0)
        if fid not in order:
            order.append(fid)
        num = order.index(fid) + 1
        return f"\u27e6FN:{num}\u27e7"

    cleaned = re.sub(r"\[\^([^\]]+)\]", repl, "\n".join(kept))
    footnotes = [(i + 1, defs[fid]) for i, fid in enumerate(order)]
    return cleaned, footnotes


def add_inline(paragraph, token, base_size=10.5):
    children = token.children or []
    bold = False
    italic = False
    link_url = None
    link_text = []

    def add_plain_run(text, code=False, url=None):
        if not text:
            return
        if url:
            add_hyperlink(
                paragraph,
                text,
                url,
                size=base_size if not code else base_size - 1,
            )
            return
        run = paragraph.add_run(text)
        if code:
            set_run_font(
                run,
                name=CODE_FONT,
                east_asia=CODE_FONT,
                size=base_size - 1,
                color="24292F",
            )
            rpr = run._element.get_or_add_rPr()
            shd = OxmlElement("w:shd")
            shd.set(qn("w:val"), "clear")
            shd.set(qn("w:color"), "auto")
            shd.set(qn("w:fill"), "F1F3F5")
            rpr.append(shd)
        else:
            set_run_font(run, size=base_size, bold=bold, italic=italic)

    def flush_link():
        nonlocal link_url, link_text
        if link_url is not None:
            add_plain_run("".join(link_text), url=link_url)
        link_url = None
        link_text = []

    for child in children:
        typ = child.type
        if typ == "text":
            text = child.content
            if link_url is not None:
                link_text.append(text)
            else:
                pos = 0
                for m in FOOTNOTE_MARKER_RE.finditer(text):
                    if m.start() > pos:
                        add_plain_run(text[pos : m.start()])
                    sup = paragraph.add_run(f"[{m.group(1)}]")
                    set_run_font(sup, size=base_size - 3, color="0563C1")
                    sup.font.superscript = True
                    pos = m.end()
                if pos < len(text):
                    add_plain_run(text[pos:])
        elif typ == "code_inline":
            if link_url is not None:
                link_text.append(child.content)
            else:
                add_plain_run(child.content, code=True)
        elif typ == "strong_open":
            bold = True
        elif typ == "strong_close":
            bold = False
        elif typ == "em_open":
            italic = True
        elif typ == "em_close":
            italic = False
        elif typ == "link_open":
            flush_link()
            link_url = child.attrGet("href") or ""
            link_text = []
        elif typ == "link_close":
            flush_link()
        elif typ == "softbreak":
            if link_url is not None:
                link_text.append(" ")
            else:
                run = paragraph.add_run(" ")
                set_run_font(run, size=base_size)
        elif typ == "hardbreak":
            if link_url is not None:
                link_text.append(" ")
            else:
                paragraph.add_run().add_break()
    flush_link()


class Renderer:
    def __init__(self, doc, md):
        self.doc = doc
        self.md = md

    def add_code_block(self, code):
        table = self.doc.add_table(rows=1, cols=1)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        set_table_no_borders(table)
        cell = table.cell(0, 0)
        set_cell_shading(cell, "F6F8FA")
        set_cell_margins(cell, top=120, start=180, bottom=120, end=180)
        lines = code.rstrip("\n").split("\n")
        for i, line in enumerate(lines):
            p = cell.paragraphs[0] if i == 0 else cell.add_paragraph()
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.0
            run = p.add_run(line if line else " ")
            set_run_font(
                run, name=CODE_FONT, east_asia=CODE_FONT, size=8.5, color="1F2328"
            )
        spacer = self.doc.add_paragraph()
        spacer.paragraph_format.space_before = Pt(0)
        spacer.paragraph_format.space_after = Pt(0)
        spacer.paragraph_format.line_spacing = 1.0
        spacer.add_run("")

    def add_table(self, rows):
        if not rows:
            return
        ncols = max(len(r) for r in rows)
        table = self.doc.add_table(rows=len(rows), cols=ncols)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = True
        set_table_borders(table)
        for ri, row in enumerate(rows):
            for ci in range(ncols):
                cell = table.cell(ri, ci)
                set_cell_margins(cell, top=80, start=120, bottom=80, end=120)
                p = cell.paragraphs[0]
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                p.paragraph_format.line_spacing = 1.15
                if ri == 0:
                    set_cell_shading(cell, "E8EEF7")
                if ci < len(row):
                    inline_token = row[ci]
                    if inline_token is not None:
                        add_inline(p, inline_token, base_size=9.5)
                    if ri == 0:
                        for r in p.runs:
                            r.bold = True
        spacer = self.doc.add_paragraph()
        spacer.paragraph_format.space_before = Pt(0)
        spacer.paragraph_format.space_after = Pt(0)
        spacer.add_run("")

    def render_tokens(self, tokens):
        i = 0
        list_stack = []
        while i < len(tokens):
            tok = tokens[i]
            typ = tok.type

            if typ == "heading_open":
                level = int(tok.tag[1])
                inline_tok = tokens[i + 1]
                heading_level = max(1, level - 1)
                heading = self.doc.add_heading(level=heading_level)
                heading.paragraph_format.keep_with_next = True
                add_inline(
                    heading,
                    inline_tok,
                    base_size={1: 15.5, 2: 13.0, 3: 11.5}.get(heading_level, 11),
                )
                i += 3
                continue

            if typ == "paragraph_open":
                inline_tok = tokens[i + 1]
                if list_stack and list_stack[-1].get("prefix") is not None:
                    entry = list_stack[-1]
                    p = self.doc.add_paragraph()
                    depth = entry["depth"]
                    p.paragraph_format.left_indent = Cm(0.55 * depth + 0.15)
                    p.paragraph_format.first_line_indent = Cm(-0.45)
                    marker = entry["prefix"]
                    entry["prefix"] = None
                    run = p.add_run(marker)
                    set_run_font(run, size=10.5, color="333333")
                else:
                    p = self.doc.add_paragraph()
                p.paragraph_format.space_after = Pt(6)
                p.paragraph_format.line_spacing = 1.4
                add_inline(p, inline_tok)
                i += 3
                continue

            if typ in ("fence", "code_block"):
                self.add_code_block(tok.content)
                i += 1
                continue

            if typ in ("bullet_list_open", "ordered_list_open"):
                kind = "bullet" if typ == "bullet_list_open" else "ordered"
                list_stack.append(
                    {
                        "kind": kind,
                        "counter": 0,
                        "depth": len(list_stack) + 1,
                        "prefix": None,
                    }
                )
                i += 1
                continue
            if typ in ("bullet_list_close", "ordered_list_close"):
                if list_stack:
                    list_stack.pop()
                i += 1
                continue
            if typ == "list_item_open":
                if list_stack:
                    entry = list_stack[-1]
                    entry["counter"] += 1
                    if entry["kind"] == "ordered":
                        entry["prefix"] = f"{entry['counter']}. "
                    else:
                        entry["prefix"] = "• " if entry["depth"] == 1 else "◦ "
                i += 1
                continue
            if typ == "list_item_close":
                if list_stack:
                    list_stack[-1]["prefix"] = None
                i += 1
                continue

            if typ == "table_open":
                rows = []
                current_row = None
                i += 1
                while i < len(tokens) and tokens[i].type != "table_close":
                    t = tokens[i]
                    if t.type == "tr_open":
                        current_row = []
                    elif t.type == "tr_close":
                        rows.append(current_row)
                        current_row = None
                    elif t.type in ("th_open", "td_open"):
                        inline_tok = tokens[i + 1] if i + 1 < len(tokens) else None
                        current_row.append(inline_tok)
                    i += 1
                self.add_table(rows)
                i += 1
                continue

            if typ == "hr":
                p = self.doc.add_paragraph()
                p.paragraph_format.space_before = Pt(6)
                p.paragraph_format.space_after = Pt(6)
                set_paragraph_border(p, edge="bottom", color="BFC9D9", size=6, space=1)
                i += 1
                continue

            if typ == "blockquote_open":
                i += 1
                while i < len(tokens) and tokens[i].type != "blockquote_close":
                    t = tokens[i]
                    if t.type == "paragraph_open":
                        inline_tok = tokens[i + 1]
                        p = self.doc.add_paragraph()
                        p.paragraph_format.left_indent = Cm(0.6)
                        p.paragraph_format.space_before = Pt(3)
                        p.paragraph_format.space_after = Pt(6)
                        set_paragraph_border(
                            p, edge="left", color="9DB3D1", size=18, space=8
                        )
                        add_inline(p, inline_tok)
                        i += 3
                    elif t.type in ("fence", "code_block"):
                        self.add_code_block(t.content)
                        i += 1
                    else:
                        i += 1
                i += 1
                continue

            if typ == "html_block":
                i += 1
                continue

            i += 1

    def add_footnotes(self, footnotes):
        if not footnotes:
            return
        p = self.doc.add_paragraph()
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(6)
        set_paragraph_border(p, edge="top", color="D0D7E2", size=4, space=6)
        run = p.add_run("注释")
        set_run_font(run, size=11.5, bold=True, color="1F3864")
        for num, content in footnotes:
            p = self.doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.45)
            p.paragraph_format.first_line_indent = Cm(-0.45)
            p.paragraph_format.space_after = Pt(3)
            p.paragraph_format.line_spacing = 1.25
            r = p.add_run(f"[{num}] ")
            set_run_font(r, size=9.5, color="4B5563")
            inline_toks = self.md.parseInline(content, {})
            if inline_toks and inline_toks[0].children:
                add_inline(p, inline_toks[0], base_size=9.5)


def _build_document(text: str, default_title: str, title_override: str | None = None):
    meta, body = parse_front_matter(text)
    body, footnotes = extract_footnotes(body)
    md = MarkdownIt("gfm-like", {"html": False, "linkify": False})
    tokens = md.parse(body, {})

    doc = Document()
    configure_document(doc)

    title = (
        (title_override or "").strip()
        or (meta.get("title") or "").strip()
        or _first_h1(body).strip()
        or default_title
    )
    title = title.replace("`", "").replace("**", "").replace("*", "").strip() or default_title

    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(6)
    r = p.add_run(title)
    set_run_font(r, size=21, bold=True, color="17365D")

    desc = meta.get("description")
    if desc:
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(5)
        r = p.add_run(desc)
        set_run_font(r, size=10.5, italic=True, color="555F6D")

    meta_bits = []
    if meta.get("date"):
        meta_bits.append(meta["date"][:10])
    if meta.get("tags"):
        meta_bits.append(
            meta["tags"].strip("[]").replace('"', "").replace(",", " ·")
        )
    if meta_bits:
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(10)
        r = p.add_run("   |   ".join(meta_bits))
        set_run_font(r, size=9, color="7A8494")
        set_paragraph_border(p, edge="bottom", color="9DB3D1", size=8, space=8)

    renderer = Renderer(doc, md)
    renderer.render_tokens(tokens)
    renderer.add_footnotes(footnotes)
    return doc, title


def convert(src: Path, dst: Path, title: str | None = None) -> Path:
    """把 src 指定的 Markdown 转换为 DOCX，返回输出路径。"""
    src = Path(src)
    dst = Path(dst)
    text = src.read_text(encoding="utf-8")
    doc, _ = _build_document(text, default_title=src.stem, title_override=title)
    dst.parent.mkdir(parents=True, exist_ok=True)
    doc.save(dst)
    return dst


def convert_text(
    markdown_text: str, dst: Path, title: str | None = None, default_title: str = "document"
) -> Path:
    """直接转换 Markdown 文本，主要供测试或后续 MCP 复用。"""
    dst = Path(dst)
    doc, _ = _build_document(
        markdown_text, default_title=default_title, title_override=title
    )
    dst.parent.mkdir(parents=True, exist_ok=True)
    doc.save(dst)
    return dst
