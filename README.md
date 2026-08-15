# Office MCP

一个通过 Windows COM 自动化 WPS Writer、Microsoft Word 和 PowerPoint 的本地 MCP Server。

```text
LLM / MCP Host → stdio → Office MCP ┬→ Word STA worker → WPS Writer / Word COM
                                    └→ PowerPoint STA worker → PowerPoint / Excel COM
```

WPS Writer 与 Word 共用结构化分页读取、可撤销批量编辑、高级排版、保存和 PDF 导出能力。PowerPoint 支持从零创建或打开演示文稿，并操作母版/版式、幻灯片、形状、连接线、文本、图片、表格、图表及其嵌入式 Excel 数据、备注、切换效果和动画；同时支持保存、PDF 导出及逐页图片渲染。

## 运行要求

- Windows 10/11 的交互式桌面会话
- WPS Writer 12.x、Microsoft Word 2016+ 和/或 PowerPoint 2016+
- 编辑图表数据时需要安装 Microsoft Excel
- Python 3.11+
- 不支持 Windows Service、服务器 Session 0 或无人登录的 Office 自动化

## 安装

推荐使用 `uv`：

```powershell
cd F:\Codex_Project\office-mcp
uv tool install --editable ".[test]"
office-mcp doctor --app all
```

开发模式：

```powershell
uv sync --extra test
uv run office-mcp doctor --app all
uv run office-mcp serve
```

`doctor --app` 可选 `word`、`powerpoint` 或 `all`，默认仍为 `word`。`serve` 使用 stdio；项目日志固定输出到 stderr，不会污染 MCP 协议帧。

## MCP Host 配置

安装为工具后：

```json
{
  "mcpServers": {
    "office-mcp": {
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
    "office-mcp": {
      "command": "uv",
      "args": ["--directory", "F:\\Codex_Project\\office-mcp", "run", "office-mcp", "serve"]
    }
  }
}
```

## PowerPoint 推荐调用流程

1. `powerpoint_status` 检查 PowerPoint、Excel 及功能能力。
2. 使用 `powerpoint_list_presentations`、`powerpoint_open_presentation` 或 `powerpoint_create_presentation` 获取 `presentation_id`。
3. 使用 `powerpoint_read_presentation` 分页读取结构和最新 `snapshot_token`；需要母版/版式 ID 时调用 `powerpoint_inspect_design`。
4. 用 `powerpoint_apply_edits(dry_run=true)` 校验最多 100 个强类型操作。
5. 使用同一快照正式执行；删除、替换、分组等操作需传 `confirm_destructive=true`。
6. 用 `powerpoint_save_presentation` 保存，用 `powerpoint_export_pdf` 导出 PDF，或用 `powerpoint_render_slides` 渲染 PNG/JPG。
7. `powerpoint_close_presentation` 必须明确处理未保存修改。

PowerPoint 批次支持 `client_id`：同一批中先创建幻灯片或形状，后续操作即可用 `client_slide` / `client_shape` 引用它。PowerPoint 没有对外暴露撤销工具；失败批次会尝试内部回滚，若无法确认完全回滚，会返回 `partial_apply` 错误并报告已执行的操作数。

### PowerPoint 操作类型

- 演示文稿：`set_page_setup`、`set_presentation_properties`、`apply_template`
- 幻灯片：`add_slide`、`duplicate_slide`、`delete_slide`、`move_slide`、`set_slide_hidden`、`set_slide_background`、`set_slide_layout`、`set_slide_transition`、`set_speaker_notes`
- 节与版式：`add_section`、`rename_section`、`delete_section`、`add_layout`、`duplicate_layout`、`rename_layout`、`delete_layout`
- 创建对象：`add_textbox`、`add_shape`、`add_connector`、`add_image`、`add_table`、`add_chart`
- 形状与文字：删除、复制、移动缩放、名称、替代文本、填充、线条、文本与段落格式、文本框、层级、组合/取消组合、超链接
- 表格：单元格编辑、合并、拆分和整体格式
- 图表：数据与图表类型、标题、图例、数据标签和坐标轴标题
- 动画：添加、更新、删除和排序

不开放 SmartArt、音视频、OLE、VBA 或任意 COM 调用。

### 示例：创建幻灯片并添加标题和图表

```json
{
  "presentation_id": "ppt_...",
  "snapshot_token": "...",
  "edits": [
    {
      "type": "add_slide",
      "client_id": "overview",
      "name": "Overview"
    },
    {
      "type": "add_textbox",
      "canvas": {"kind": "slide", "slide": {"type": "client_slide", "client_id": "overview"}},
      "client_id": "title",
      "geometry": {"left": 60, "top": 30, "width": 840, "height": 80},
      "text": "季度业务概览",
      "text_format": {"font_size": 32, "bold": true, "color_hex": "#17365D"}
    },
    {
      "type": "add_chart",
      "canvas": {"kind": "slide", "slide": {"type": "client_slide", "client_id": "overview"}},
      "client_id": "sales_chart",
      "geometry": {"left": 100, "top": 150, "width": 760, "height": 320},
      "chart_type": "column_clustered",
      "data": {
        "categories": ["Q1", "Q2", "Q3"],
        "series": [{"name": "销售额", "values": [120, 158, 191]}]
      },
      "title": "季度销售额"
    }
  ]
}
```

## Word / WPS Writer 推荐调用流程

1. `word_status` 检查选中的 Writer Provider。
2. 列出、打开或创建文档，获取 `document_id`。
3. `word_read_document` 分页读取，并保存定位器；服务会在当前 MCP 会话内记住最新的已确认快照。
4. `word_apply_edits(dry_run=true)` 预览，再正式执行。首次可显式传入 `snapshot_token`；在 `open`、`create`、`read`、`find` 或成功写入后，连续编辑和撤销可省略该参数。若用户在 Word/WPS 中手工修改了文档，服务会拒绝使用旧的会话快照，需重新读取或显式传入最新 token。
5. `word_save_document` 保存，`word_export_pdf` 导出，最后显式关闭。

`word_*` 工具在 WPS Writer 与 Microsoft Word 中保持同一契约。WPS Writer 已注册时始终优先；仅在 WPS 未注册时使用 Microsoft Word。若 WPS 已注册但启动失败，服务器会报告错误而不会静默切换应用。

编辑批次默认合并为一个撤销记录，并可通过 `word_undo_last_batch` 在没有外部改动时安全撤销。会话快照仅在当前 MCP 进程内保存，服务重启后不会写入磁盘或文档属性。

## 安全边界

- 文件参数必须是明确的绝对本地路径；拒绝相对路径、URL 和 UNC 路径。
- 程序化打开 Office 文件时临时强制禁用自动化宏。
- 不暴露 VBA、任意 COM 方法或任意域代码。
- 超链接只允许 `http`、`https` 和 `mailto`。
- 覆盖文件、删除/替换内容以及丢弃未保存修改需要显式确认。
- 服务器不会退出附加到的用户 Office 实例，也不会静默丢弃未保存内容。

## 测试

```powershell
uv run pytest
```

真实 Office 集成测试默认跳过。明确允许自动化对应应用后运行：

```powershell
$env:OFFICE_MCP_RUN_WORD_TESTS="1"
$env:OFFICE_MCP_RUN_WPS_TESTS="1"
$env:OFFICE_MCP_RUN_POWERPOINT_TESTS="1"
uv run pytest -m integration
```
