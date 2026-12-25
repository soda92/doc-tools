---
title: '示例文档'
description: '用于演示 md2docx 的 front matter、表格、代码块与脚注。'
date: '2026-12-25T08:00:00+08:00'
tags: ["Markdown", "DOCX"]
---

## 简介

这是一段包含 `行内代码`、**粗体** 和 [链接](https://example.com) 的正文[^demo]。

## 表格

| 列 | 说明 |
| --- | --- |
| A | 第一项 |
| B | 第二项 |

## 代码

```python
def hello(name: str) -> str:
    return f"hello {name}"
```

> 这是一段引用。

1. 第一步
2. 第二步

[^demo]: 这是脚注内容。
