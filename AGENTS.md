# AGENTS.md

## 测试

- `uv run pytest`
- 改动转换逻辑时，用 `fixtures/sample.md` 转换成 DOCX 做一次冒烟检查。
- 改动 MCP 工具后，重新执行 `uv tool install --editable .`，再用 `opencode mcp list` 确认 `doc-tools` 已连接。

## 约定

- 本仓库是个人通用文档转换工具，优先保持 CLI 简单、依赖精简。
- 不提交生成的 `.docx`、`.venv`、缓存或本地私有文档。
- 提交信息默认中文，格式 `类型(范围): 中文说明`。
