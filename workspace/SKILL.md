---
name: autoofficemcp
description: 工具获取、文件上下载、MCP状态查询
MCP_IP: 127.0.0.1:8010
---

# 调用流程
全程使用 powershell 或 pwsh。
| 编辑的文档 | 获取接口 |
|---|---|
| Word | workspace/word.md、Tools/word/<工具>.json |
| Excel | workspace/xlsx.md、Tools/excel/<工具>.json |
| PPT | workspace/ppt.md、Tools/ppt/<工具>.json |

一般编辑不允许单个接口更改，使用脚本工作流；可选 python+requests（推荐）、python+urllib+urllib3、纯 powershell。先备份文件、获取工具名，上传工作文件；再逐一编写代码；一个长连接只修改一个文件，避免短连接。

# Word Excel PPT 工具获取与返回参数解析
第二种：GET /word|/xlsx|/ppt 取总览（加 `?refresh=true` 按最新描述符重建），GET /<路由>/<工具名> 取单工具参数（Markdown）
调用：POST /mcp，initialize→tools/call，带 Mcp-Session-Id
返回：result.content[0].text = 消息+"\n"+data JSON；失败看 errorCode

# 新增工具（2026-12-03）
| 工具 | 用途 | 关键参数 |
|---|---|---|
| `ppt_replace_text` | 全局查找替换（正文/表格/备注） | `find`、`replace`、`scope=slide/notes/all`、`slideIndex`；返回 replacedCount + hits |
| `ppt_section_manage` | 幻灯片分节 | `action=list/add/addsection/rename/delete/move`；`slideIndex`（add）、`sectionIndex`、`name`、`toPosition` |
| `ppt_hyperlink` | 形状/文字超链接 | `slideIndex`、`shapeId`、`action=set/list/remove`、`url`、`textStart/textLength` |
| `ppt_insert_smartart` | 插入 SmartArt 并填节点 | `slideIndex`、`layout`（索引或名称）、`nodes[]`、`left/top/width/height` |
| `ppt_create_presentation` | 从零新建 .pptx/.pptm | `path`、`slides[]`、`vbaCode`（仅 .pptm）、`overwrite`；toolManaged |
| `word_create_document` | 从零新建 .docx/.docm | `path`、`content`、`vbaCode`（仅 .docm）、`overwrite`；toolManaged |

说明：`vbaCode` 需 `security.allowVba=true` 且目标应用信任中心开启「信任对 VBA 工程对象模型的访问」（Word 与 PowerPoint/Excel 是**独立**设置项）。模板起稿/宏格式常量：.pptm=25、.docm=13。

# 执行语义（2026-12-03 起）
- **每文件一个 worker**：同一 `app + 文件路径` 的连续调用复用同一 worker 与已打开的文档，不再每次 Open→Close→退出进程。首次调用较慢（约 0.5–1.5s），后续同文件操作通常 10–200ms。
- **文档常驻 worker 内**：作业结束只保存、不关闭。worker 空闲超过 `worker.idleTimeoutSec`（默认 600s）、收到 shutdown、或进程崩溃时释放文档与文件锁。
- **文件锁影响**：文档在 worker 内常驻期间，外部程序再打开同一文件会冲突/只读。批量编辑同一文件时应连续调用；需要立即释放时停止服务或等空闲回收。
- **附着用户实例**：worker 优先附着已运行的 Office 实例（VBA 必须附着真实实例才能工作），因此打开文档可能抢占前台焦点——属预期行为。
- **MCP 绝不主动结束 Office 进程**：不要依赖服务清理 Office；停止服务只释放 COM 引用与文档锁。

# MCP 状态查询
GET /health → {ok,transport,sessions,requests,errors,workspace,routes,concurrency,activeJobCount,activeWorkerProcesses,note}
office_pool_status → queueDepth/runningCount/fileLockCount/recentErrors/activeJobs
office_list_documents → jobId/workerId/processId/documentPath/currentTool/status/savePolicy

# 文件上下载
上传：POST/PUT /files/upload?name=&overwrite=true → {ok,name,path,size}；409=FILE_EXISTS
下载：GET /files/download?name=&snapshot=true → 文件流；423=FILE_LOCKED
错误统一返回 {errorCode,message}

# 不建议的操作
1. 高频短链接与单次请求
2. 每次请求重新 initialize
