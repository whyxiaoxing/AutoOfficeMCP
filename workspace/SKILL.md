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

一般编辑不允许单个接口更改，使用脚本工作流；可选 python+requests（推荐）、python+urllib+urllib3、纯 powershell。先备份文件、获取工具名，再逐一编写代码；一个长连接只修改一个文件，避免短连接。

# Word Excel PPT 工具获取与返回参数解析
第二种：GET /word|/xlsx|/ppt 取总览，GET /<路由>/<工具名> 取单工具参数（Markdown）
调用：POST /mcp，initialize→tools/call，带 Mcp-Session-Id
返回：result.content[0].text = 消息+"\n"+data JSON；失败看 errorCode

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
