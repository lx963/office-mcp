# Office MCP

一个通过 Windows COM 自动化 Microsoft Word 的本地 MCP Server。

```text
LLM / MCP Host → stdio → Office MCP → Python STA worker → pywin32 COM → Word
```

首版只支持 Word。它能够操作当前活动文档或调用方明确传入的绝对路径，并提供结构化分页读取、可撤销批量编辑、高级排版、保存和 PDF 导出。

## 运行要求

- Windows 10/11 的交互式桌面会话
- Microsoft Word 2016 或更高版本
- Python 3.11+
- 不支持 Windows Service、服务器 Session 0 或无人登录的 Office 自动化

## 安装

推荐使用 `uv`：

```powershell
cd F:\Codex_Project\office-mcp
uv tool install --editable ".[test]"
office-mcp doctor
```

开发模式：

```powershell
uv sync --extra test
uv run office-mcp doctor
uv run office-mcp serve
```

`serve` 使用 stdio。不要把普通日志或调试 `print` 写到 stdout；项目日志固定输出到 stderr。

## MCP Host 配置

安装为工具后，任何支持 stdio 的 MCP Host 都可以使用相同的进程配置：

```json
{
  "mcpServers": {
    "office-word": {
      "command": "office-mcp",
      "args": ["serve"]
    }
  }
}
```

从源码运行时：

```json
{
  "mcpServers": {
    "office-word": {
      "command": "uv",
      "args": ["--directory", "F:\\Codex_Project\\office-mcp", "run", "office-mcp", "serve"]
    }
  }
}
```

## 推荐调用流程

1. `word_status` 检查 Word 是否可用。
2. 使用 `word_list_documents`、`word_open_document` 或 `word_create_document` 获取 `document_id`。
3. 使用 `word_read_document` 分页读取结构，保存返回的 `snapshot_token` 和定位器。
4. 用 `word_apply_edits(dry_run=true)` 预览批量操作。
5. 使用相同快照正式执行；删除或替换内容时传 `confirm_destructive=true`。
6. 用 `word_save_document` 保存，用 `word_export_pdf` 导出。
7. 关闭未保存文档时明确选择 `save` 或 `discard`。

所有修改默认合并为一个 Word 撤销记录，但不会自动保存。若用户在可见 Word 窗口中改动了文档，旧快照或定位器会被拒绝。

## `word_apply_edits` 操作类型

- `insert_text`、`replace_text`、`delete_range`
- `format_text`、`format_paragraph`
- `insert_table`、`set_table_cell`、`format_table`
- `insert_image`、`insert_hyperlink`
- `set_header_footer`、`insert_break`、`set_page_layout`
- `insert_toc`、`update_toc`
- `add_note`、`insert_field`、`insert_caption`、`update_fields`

定位目标支持文档开头、文档结尾、当前选区、读取结果中的范围定位器，以及指定序号的查找结果。

### 示例：在文档末尾插入标题和正文

```json
{
  "document_id": "doc_...",
  "snapshot_token": "...",
  "edits": [
    {
      "type": "insert_text",
      "target": {"type": "document_end"},
      "text": "项目总结\r正文内容\r",
      "mode": "replace"
    }
  ]
}
```

批次中的所有定位目标都相对于批次开始时的快照解析。若要继续格式化刚插入的标题，应读取新快照或调用 `word_find`，再提交第二个编辑批次。

Word 样式名称会随 Office 显示语言变化，例如中文 Word 常用 `标题 1`，英文 Word 常用 `Heading 1`。

## 安全边界

- 文件参数必须是明确的绝对本地路径；拒绝相对路径、URL 和 UNC 路径。
- 程序化打开文档时临时强制禁用宏自动运行。
- 不暴露 VBA、任意 COM 方法或任意域代码。
- 超链接只允许 `http`、`https` 和 `mailto`。
- 覆盖文件、删除/替换内容以及丢弃未保存修改需要显式确认。
- 服务器不会退出附加到的用户 Word 实例，也不会静默丢弃未保存文档。

## 测试

```powershell
uv run pytest
```

真实 Word 集成测试默认跳过。明确允许启动 Word 后运行：

```powershell
$env:OFFICE_MCP_RUN_WORD_TESTS="1"
uv run pytest -m integration
```
