# doc-tools

个人文档转换工具集合，目前提供 **Markdown → DOCX**。

## 功能

- 支持 Markdown front matter（`title` / `description` / `date` / `tags`）
- 支持 GFM 表格、行内代码、粗体/斜体、链接、引用、有序/无序列表
- 支持围栏代码块（独立浅灰背景块）与脚注
- 中文字体默认 `Noto Sans CJK SC`，代码字体 `Consolas`
- 支持批量转换与自定义输出目录

## 安装

```bash
cd ~/src/doc-tools
uv sync

# 安装全局命令 md2docx（可编辑安装，改代码立即生效）
uv tool install --editable .
```

确认命令可用：

```bash
which md2docx
md2docx --help
```

## 使用

```bash
# 输出到输入文件同目录
md2docx content/post/example.zh.md

# 输出到指定目录
md2docx content/post/example.zh.md -o ~/Documents

# 批量转换
md2docx content/post/*.zh.md -o ~/Documents

# 单文件覆盖标题
md2docx input.md --title "自定义标题" -o ~/Documents
```

不经过全局命令时也可以：

```bash
cd ~/src/doc-tools
uv run md2docx input.md -o ~/Documents
```

默认输出文件名取自 front matter 的 `title`；没有时取第一个一级标题，再回退到输入文件名。

## 测试

```bash
uv run pytest
```

## MCP 服务

仓库同时提供 stdio MCP 服务 `doc-tools-mcp`，暴露以下工具：

- `convert_markdown_file`：单个 Markdown 文件转 DOCX
- `convert_markdown_batch`：批量转换
- `convert_markdown_text`：直接转换 Markdown 文本

### 安装到 OpenCode

```bash
opencode mcp add doc-tools --global -- /home/soda/.local/bin/doc-tools-mcp
opencode mcp list
```

也可以手动配置 `~/.config/opencode/opencode.json`：

```json
{
  "mcp": {
    "servers": {
      "doc-tools": {
        "type": "local",
        "command": ["/home/soda/.local/bin/doc-tools-mcp"]
      }
    }
  }
}
```

配置修改后 OpenCode 会自动重载；必要时可执行 `opencode mcp list` 确认状态为 connected。

## 结构

```text
src/doc_tools/
├── cli.py         # 命令行参数与批量处理
├── md2docx.py     # Markdown 解析与 DOCX 生成
├── mcp_server.py  # MCP stdio 服务与工具
└── styles.py      # 字体、表格、代码块、超链接等样式辅助
```

