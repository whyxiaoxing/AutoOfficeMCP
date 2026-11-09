# AutoOfficeMCP 全工具功能测试（Check.md 配套脚本）

本目录是 `TODO/test/Check.md` 的 Python 实现，用于对运行中的 AutoOfficeMCP
（`POST /mcp`，默认 `http://127.0.0.1:8010`）做逐工具功能核验。

只依赖 Python 标准库（`urllib`、`zipfile`、`hashlib`、`concurrent.futures`），
不要求 `requests`、`pywin32` 或其它第三方包。

## 快速开始

```powershell
# 1. 启动 server（假设已在 F:\c#2\AutoOfficeMCP）
F:\c#2\AutoOfficeMCP\AutoOfficeMCP.exe

# 2. 生成夹具
py -X utf8 tests\all-tools\prepare_fixtures.py --force

# 3. 全量执行（场景 A + B）
py -X utf8 tests\all-tools\run_all.py --scenario both --parallel 4

# 也可以使用 PowerShell 包装
pwsh -NoProfile -ExecutionPolicy Bypass -File tests\all-tools\prepare-fixtures.ps1
pwsh -NoProfile -ExecutionPolicy Bypass -File tests\all-tools\run-all.ps1 -Scenario both -Parallel 4
```

常用过滤：

```powershell
py -X utf8 tests\all-tools\run_all.py --app word --mode C --scenario both
py -X utf8 tests\all-tools\run_all.py --tool word_insert_text --tool excel_write_data
py -X utf8 tests\all-tools\run_all.py --scenario B --parallel 1 --max-cases 20
```

结果写入 `tests/all-tools/results/run-<时间戳>.json` 与 `.md`。

矩阵覆盖校验：

```powershell
py -X utf8 tests\all-tools\validate_matrix.py
```

本次执行结果与缺陷明细见 [`FINDINGS.md`](FINDINGS.md)：
2026-11-09 全量 295 个场景任务，PASS 247 / GATED 19 / FAIL 4 / SKIP 25，
确认缺陷为 `ppt_insert_chart`、`word_comment_resolve`、`word_style_modify` 三项，
另有若干契约/文档问题。

## 文件分工

| 文件 | 作用 |
| :--- | :--- |
| `mcp_client.py` | JSON-RPC/HTTP 客户端：initialize、tools/list、tools/call、/health；解析 `content[0].text` 中追加的 data JSON |
| `fixtures.py` | 标准库生成 PNG/CSV、最小 DOCX/PPTX；把 `.potx` 转成 `.pptx` |
| `prepare_fixtures.py` | 生成 `base.docx` / `base.xlsx` / `base.pptx` 等夹具并写 `fixtures.json` |
| `cases.py` | Check.md 的 215 个工具矩阵 + 专项用例（含已删除工具的占位行） |
| `checks.py` | 逐个工具的“增加/改动/删除/回读”语义断言 |
| `run_all.py` | 场景 A/B 执行、文件哈希与 mtime 校验、并发、报告 |
| `prepare-fixtures.ps1` / `run-all.ps1` | PowerShell 薄包装，兼容 Check.md 的命令行写法 |

## 夹具策略

- **Word**：标准库写最小 OOXML（标题、正文、3×3 表格、样式），再用 MCP 工具补齐
  内嵌图片、2 条批注、页眉页脚、1 条修订。
- **PowerPoint**：把 Office 自带的 `WidescreenPresentation.potx` 通过改写
  Content-Type 转成真正的 `.pptx`，删除多余页只留 1 页，再插入一页“两栏内容”版式；
  之后用 MCP 工具插入 3×3 表格、备注、图片、两个形状并组合，添加动画与切换。
  这样保留完整版式集合，避免 `ppt_set_slide_layout` 因只有 Blank 版式而误报。
- **Excel**：`excel_create_workbook` 建 `Data/Calc/Format`，再写数据、公式、合并、
  批注、图表、命名区域、表格、超链接。
- **辅助文件**：`image.png`、`data.csv`、`test.thmx`（取自 Office 主题目录）。

所有基线对象 ID（图表名、幻灯片形状 ID、版式名）写入 `fixtures.json`，
测试用例用 `{chart_plain}` / `{ppt_pic}` / `{ppt_table}` / `{ppt_layout}` 等占位符解析。

## 场景与判定

- **场景 B**：每个用例复制一份富基线，执行目标工具并回读。
- **场景 A**：复制空白 `blank.docx` / `blank.pptx`，或调用
  `excel_create_workbook` 新建 `Sheet1`，验证“首次创建/首次写入”。
- 依赖基线既有对象的用例（如 `word_table_read` 读第 1 个表格、
  `ppt_delete_slide` 删第 2 页）只执行场景 B；
  `run_all.py` 中的 `SCENARIO_OVERRIDES` 记录例外。
- 状态：`PASS` / `GATED`（预期安全门禁）/ `FAIL` / `SKIP_REMOVED`
  （工具已从 tools/list 删除）/ `SKIP_FIXTURE` / `ERROR`（传输或脚本异常）。

通用判定：

1. 写工具（C/U/D）`savePolicy=save` 且调用成功，目标文件 SHA256/长度/mtime 必须变化；
   `excel_recalculate`、`excel_powerquery_refresh` 等允许无变化的工具显式设置
   `expect_change=False`。
2. 只读工具（R）调用前后源文件 SHA256、长度、mtime 必须完全一致。
3. 文件类工具（F）默认要求源文件不变；`excel_import` 例外（写目标工作簿）。
4. 所有用例至少一个回读工具成功；定制断言检查目标对象是否真的增加/修改/删除。
5. 全局检查：无新增 `~$` 锁文件、无残留运行中 worker/作业、Office 进程数不增加。

## 已知文档差异（测试时以实际 tools/list 为准）

- `Check.md` 按 215 个工具编写；当前 server `tools/list` 为 **202** 个。
  已删除：`office_open_document`、`office_close_document`、`office_save_document`、
  `office_save_all`、`office_activate_document`、`office_get_window_info`、
  `office_screenshot`、`office_undo`、`office_undo_last`、`office_undo_list`、
  `excel_freeze_and_view`、`ppt_insert_chart_from_excel`、`ppt_insert_table_from_excel`。
  这些行在 `cases.py` 中以 `missing=True` 保留，报告中显示 `SKIP_REMOVED`。
- `Check.md` 的 PPT 最小调用使用 0 基 `slideIndex`；当前描述符约定是
  **1 基，`<=0` 表示第 1 页**（`PowerPointComUtil.ResolveSlide`）。
- `Check.md` 的 `word_md_export` 使用 `path`，实际参数是 `outputPath`；
  `ppt_export_pdf` 使用 `path`，实际参数是 `outputFile`；
  `excel_protect_sheet` 没有 `protect` 参数（缺省即保护）。
- `excel_delete_chart` / `excel_update_chart` 在传 `sheetName` 时只接受裸图表名；
  但 `excel_list_charts` 返回的是 `Sheet!Chart` 组合名。
