# AutoOfficeMCP 测试发现（2026-11-09）

本次测试依据 `TODO/test/Check.md` 编写并执行，覆盖 `tools/list` 当前全部 **202** 个工具。
最终全量结果（`results/run-20261109-172225.*`）：

| 状态 | 数量 |
| :--- | ---: |
| PASS | 247 |
| GATED（预期安全/环境门禁） | 19 |
| FAIL | 4（3 个工具） |
| SKIP_REMOVED（已从 tools/list 删除） | 25 |
| ERROR | 0 |

全局检查：**无新增 `~$` 锁文件、无残留 worker/运行中作业、Office 进程数未增加。**

复现：

```powershell
py -X utf8 tests\all-tools\prepare_fixtures.py --force
py -X utf8 tests\all-tools\run_all.py --scenario both --parallel 4
py -X utf8 tests\all-tools\validate_matrix.py
```

---

## 一、确认的功能缺陷

### 1. `ppt_insert_chart` 必然失败：`Shapes.AddChart2` 返回 E_FAIL（P0）

- 现象：`INTERNAL_ERROR`，`HRESULT 0x80004005`，原始信息“对 COM 组件的调用返回了错误 HRESULT E_FAIL”。
- 位置：`PowerPointe/PowerPointToolExecutor.Shapes.cs:934` 的 `shapes.AddChart2(...)`。
- 复现范围：
  - 手写最小 PPTX（首轮 `base.pptx`）失败；
  - 用 Office 自带 `WidescreenPresentation.potx` 转成真实 `.pptx` 后仍然失败；
  - 场景 A（空白演示文稿）与场景 B（2 页基线）均失败。
- 影响：`ppt_insert_chart` 不可用；Check.md 的 P-28 无法通过；也无法为后续图表类格式工具准备夹具。
- 建议：在自动化/无界面 PowerPoint 下验证 `AddChart2` 是否可用；可退回 `AddOLEObject`/先插入默认图表再改数据，或明确依赖/版本限制并返回可诊断错误。

### 2. `word_comment_resolve` 设置 `Comment.Done` 触发 COM 异常（P1）

- 现象：`INVALID_PARAMS`，`HRESULT 0x800A11FD`，原始信息“此命令无效”；批注 `Done` 仍为 `false`。
- 位置：`Office/Word/WordToolExecutor.TodoWriteTools.cs:84` 的 `comment.Done = true;`。
- 复现：对基线第 1 条批注调用
  `word_comment_resolve {"file":"base.docx","commentIndex":1}` 必现；`word_comments_read` 显示该批注 `done=false`。
- 影响：Check.md W-09 失败；批注“解决”工作流不可用。
- 建议：确认 Word 2024 automation 下 `Comment.Done` 的可写性；若版本不支持，改用 `Comment.Done` 的替代字段或返回明确的“不支持”错误，而不是笼统的 `INVALID_PARAMS`。

### 3. `word_style_modify` 不解析英文内置样式名（P1）

- 现象：`styleName="Normal"` 返回 `INVALID_PARAMS 样式「Normal」不存在`。
- 证据：`word_styles_list` 返回的是本地化名称（`正文`、`标题 1`、`TOC 1` 等），没有 `Normal`；
  将同一用例改为 `styleName="正文"` 后调用成功。
- 影响：Check.md W-57 失败；按 OOXML/英文内置名编写的自动化脚本在中文 Office 上不可用。
- 建议：用 `WdBuiltInStyle` 枚举或 `styleId` 解析内置样式，而不是只做本地化名称精确匹配；或同时接受 `Normal`/`Heading 1` 等英文别名。

---

## 二、契约/实现问题（测试中规避或标记为 GATED）

### 4. `excel_export` 的剪贴板门禁过宽（P1）

- `Office/Security/ClipboardGuard.cs:18` 把 `excel_export` 整体列入剪贴板依赖工具。
- 实际只有 PNG 导出路径使用 `CopyPicture + Chart.Paste`；CSV/JSON/PDF 不需要剪贴板。
- 默认 `security.allowClipboard=false` 时，**CSV 导出也被拒绝**（E-24 GATED），Check.md §6.6 只把 PNG 列为门禁项。
- 建议：按 `format` 判断（PNG 才拦截），或把门禁下沉到 PNG 分支内部。

### 5. `excel_filter_data` / `excel_sort_data` 与 Excel 表（ListObject）重叠时失败（P1）

- `excel_filter_data {"range":"Data!A1:C9"}`（Data!A1:C5 已有表 `TestTable`）：
  `INVALID_RANGE`，原始信息 `类 Range 的 _AutoFilter 方法无效`。
- `excel_sort_data {"range":"Data!A1:C9"}`：`INVALID_RANGE`，`类 Range 的 _Sort 方法无效`；
  改为 `Data!A1:C5`（与表边界一致）或 `Calc!A1:C4`（无表）则成功。
- 影响：Check.md 的 E-25/E-69 示例范围（超过表边界）在含表工作簿上失败。
- 建议：检测目标范围与 `ListObjects` 的交集，使用 `ListObject.Range.AutoFilter/Sort`，或返回“请使用表边界范围”的明确提示。

### 6. `excel_print_setup` 在无默认打印机时 PARTIAL_APPLY（P2，环境相关）

- `orientation` 设置报“不能设置类 PageSetup 的 Orientation 属性”，工具整体返回 `PARTIAL_APPLY`。
- 该 worker 环境没有可用打印机；建议在设置前检查 `ActivePrinter`，无打印机时返回明确错误或跳过方向设置并提示。

### 7. `excel_delete_chart` / `excel_update_chart` 图表名解析不一致（P2）

- `excel_list_charts` 返回 `chartName: "Format!Chart 1"`（组合名）和 `sheet: "Format"`。
- 但传 `sheetName="Format"` + `chartName="Format!Chart 1"` 时，`FindChart` 只比较裸名，返回“找不到图表”；
  带 `sheetName` 时必须传 `"Chart 1"`，或不传 `sheetName` 时才能匹配组合名。
- 位置：`Xlsx/ExcelChartTools.cs:671-707`。
- 建议：`sheetName` 存在时同时接受 `Sheet!Chart` 组合名；或让 `list_charts` 额外返回裸名。

### 8. `excel_analyze_data` 名为只读，默认却写入单元格（P2）

- 不传 `targetRange` 时，工具仍输出到 `Data!F1:I11`（实际使用区域右侧），消息为
  “输出到 'Data'!F1:I11”。
- 默认 `savePolicy=none` 时结果被丢弃，调用方却看到“已输出”；需要 `savePolicy=save` 才落盘。
- 专项用例 X-06 改为传 `targetRange=Data!H1` + `savePolicy=save`，可正常写入并落盘（H1:K11）。
- 建议：不传 `targetRange` 时只返回分析结果、不写工作表；或把写行为显式化并在响应中标注 `saved=false`。

### 9. `ppt_list_shapes` 的 `zOrder` 数值不连续（P3）

- 第 1 页 4 个顶层形状，`ppt_set_zorder` 置顶图片后返回 `zOrder=6`（其余为 1/2/3），但列表顺序正确（图片最后）。
- 客户端若按 `zOrder == 1` 判断“在最前”会误判。建议归一化为 1..N 或文档说明其来自 COM `ZOrderPosition`。

### 10. `ppt_get_thumbnail` 返回 `data.pngBytes` 而非 MCP image content（P3）

- 结果只包含 base64 字符串 `pngBytes` + `mimeType`，`content` 中没有 `type=image`。
- 功能可用，但与“MCP 图像返回”惯例不同；建议同时提供 image content，便于客户端直接渲染。

### 11. worker 下 `range=selection` 为空操作（契约说明）

- `word_delete_text {"range":"selection"}`、`word_clear_format {"range":"selection"}` 在 worker 中选区为文档起点的折叠光标，返回成功但不删除/不修改。
- 这与 Check.md 的“选区”假设不符；工具说明应明确“worker 作业无持久选区”，测试改用 `range=all`。
- `word_format_text` 描述符只有 `range`，没有 `paragraphIndex`，Check.md W-24 的调用参数不存在。

---

## 三、运行期观察：worker/Office 清理依赖强杀（P2）

两轮全量测试约 2792 个 worker 作业，server stderr 统计：

| 日志 | 次数 |
| :--- | ---: |
| `断开 Office 加载项失败：COMAddIns[...]` | 9217 |
| `发送 shutdown 失败；管道已中断` | 2145 |
| `已强杀 Office 进程` | 2790 |

- 几乎每个作业都以“强杀 Office 进程”收尾，说明 worker 的 `Application.Quit()` 之后的
  管道收尾/Office 正常退出路径没有按预期完成。
- 每个 Word worker 都有 4 条 `COMAddIns` 断开失败，尽管 `security.disableAddins=true`。
- 作业结果与文件哈希校验正常，因此暂未造成数据损坏；但强杀不应成为常态路径，
  建议检查 worker shutdown 时序、`Quit` 返回值与加载项断开逻辑。

---

## 四、GATED 清单（预期门禁，不是功能失败）

| 工具 | 错误码 | 原因 |
| :--- | :--- | :--- |
| `excel_batch_rename_sheets` | CANCELLED | `security.allowDeleteSheet=false` |
| `excel_delete_row_col` | CANCELLED | 同上 |
| `excel_delete_sheet` | CANCELLED | 同上 |
| `word_table_delete_row_col` | CANCELLED | 复用 `allowDeleteSheet` 门禁 |
| `excel_run_vba` | VBA_DISABLED | `security.allowVba=false` |
| `ppt_execute_vba` | VBA_DISABLED | 同上 |
| `excel_camera_picture` | CLIPBOARD_DISABLED | `security.allowClipboard=false` |
| `excel_export` | CLIPBOARD_DISABLED | 工具级门禁过宽（见问题 4） |
| `excel_transform_data` | CLIPBOARD_DISABLED | 依赖剪贴板 |
| `word_image_layout` | CLIPBOARD_DISABLED | 依赖剪贴板 |
| `word_insert_equation` | CLIPBOARD_DISABLED | 降级路径依赖剪贴板 |
| `excel_print_setup` | PARTIAL_APPLY | 无默认打印机（见问题 6） |
| `word_vertical_text` | INVALID_PARAMS | 基线无浮动形状/文本框；当前工具集无法创建 |
| `office_stub_probe` | EXECUTOR_NOT_AVAILABLE | stub 预期 |
| `word_insert_text`（X-01） | INVALID_PARAMS | 单工具 `position=cursor` 预期拒绝 |
| `office_batch`（X-02/X-04） | INVALID_PARAMS | 全只读 + save、子命令携带 file 预期拒绝 |

---

## 五、Check.md 与实际 tools/list 的差异

Check.md 按 215 个工具编写，当前 server 为 **202** 个，以下 13 个已删除（`cases.py` 保留占位行，报告中显示 `SKIP_REMOVED`）：

```text
office_activate_document, office_close_document, office_get_window_info,
office_open_document, office_save_all, office_save_document, office_screenshot,
office_undo, office_undo_last, office_undo_list,
excel_freeze_and_view, ppt_insert_chart_from_excel, ppt_insert_table_from_excel
```

其它文档差异：

1. **PPT `slideIndex`**：Check.md 使用 0 基（0=第一页，2=第三页）；当前描述符约定是
   **1 基，`<=0` 表示第一页**（`PowerPointComUtil.ResolveSlide`）。
2. `word_md_export` 的参数是 `outputPath`，不是 Check.md 的 `path`。
3. `ppt_export_pdf` 的参数是 `outputFile`，不是 `path`。
4. `excel_protect_sheet` 没有 `protect` 参数（不传 `unprotect` 即保护）。
5. `word_md_export` 导出空白文档会生成 0 字节文件；场景 A 已改为只在场景 B 验证。
6. `excel_delete_chart` / `excel_update_chart` 的图表名约定见问题 7。
7. `excel_analyze_data` 在 Check.md 中标记为 R，但会写字（问题 8）。

---

## 六、测试覆盖说明

- 场景 B：全部 202 个工具。
- 场景 A：创建/文件/只读/编排类工具；依赖基线对象的更新/删除类工具只跑 B
  （`run_all.py` 的 `SCENARIO_OVERRIDES` 明确列出）。
- 每个写用例都执行“调用 → 独立回读 → 文件 SHA256/长度/mtime 对比”；
  只读用例要求源文件三元组完全不变；文件类工具检查输出存在且非空。
- `office_batch` / `office_batch_files` 额外覆盖了 Check.md §6.8 的只读+save 拒绝、
  子命令携带 `file` 拒绝、合法只读批次与合法写批次。
- `position=cursor` 单工具拒绝（§6.7）已覆盖。
- 夹具中 Word 基线含标题、正文、表格、图片、2 条批注、页眉页脚、1 条修订、
  中英混排与手工编号段落；PPT 基线来自 Office 自带宽屏模板，保留 10 个版式，
  含表格、图片、组合、动画、备注与切换；Excel 基线含 Data/Calc/Format、
  公式、表格、命名区域、图表、合并单元格、批注与超链接。
