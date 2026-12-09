# 对照实验：同一文件、同一会话模式下，比较 1 条只读命令与 1 条写命令的 office_batch 耗时。
# 目的：验证 worker 作业内每条写命令的“全量演示文稿撤销快照”开销。
$ErrorActionPreference = 'Stop'
$base = 'http://127.0.0.1:8010'
$file = 'z_ppt_career_2027_v2.pptx'

function New-Session {
  $initBody = @{
    jsonrpc = '2.0'; id = 1; method = 'initialize'
    params = @{
      protocolVersion = '2024-11-05'; capabilities = @{}
      clientInfo = @{ name = 'probe-single-write'; version = '1.0' }
    }
  } | ConvertTo-Json -Depth 8
  $r = Invoke-WebRequest -Uri "$base/mcp" -Method Post -ContentType 'application/json' -Body $initBody -TimeoutSec 60 -UseBasicParsing
  $s = [string]$r.Headers['Mcp-Session-Id']
  if (-not $s) { throw 'initialize: no Mcp-Session-Id header' }
  $nt = '{"jsonrpc":"2.0","method":"notifications/initialized"}'
  try { Invoke-WebRequest -Uri "$base/mcp" -Method Post -ContentType 'application/json' -Headers @{ 'Mcp-Session-Id' = $s } -Body $nt -TimeoutSec 30 -UseBasicParsing | Out-Null } catch {}
  return $s
}

function Close-Session([string]$s) {
  if ($s) { try { Invoke-WebRequest -Uri "$base/mcp" -Method Delete -Headers @{ 'Mcp-Session-Id' = $s } -TimeoutSec 30 -UseBasicParsing | Out-Null } catch {} }
}

function Invoke-Batch([string]$label, [string]$savePolicy, [array]$cmds) {
  $sid = New-Session
  try {
    $bargs = @{ file = $file; app = 'ppt'; savePolicy = $savePolicy; confirm = $true; commands = $cmds }
    $body = @{ jsonrpc = '2.0'; id = 2; method = 'tools/call'; params = @{ name = 'office_batch'; arguments = $bargs } } | ConvertTo-Json -Depth 20
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    $r = Invoke-WebRequest -Uri "$base/mcp" -Method Post -ContentType 'application/json' -Headers @{ 'Mcp-Session-Id' = $sid } -Body $body -TimeoutSec 900 -UseBasicParsing
    $watch.Stop()
    $j = $r.Content | ConvertFrom-Json
    $txt = [string]$j.result.content[0].text
    "{0}: elapsed={1}s" -f $label, [math]::Round($watch.Elapsed.TotalSeconds, 1)
    $txt.Substring(0, [Math]::Min(300, $txt.Length))
    ''
  } finally { Close-Session $sid }
}

# 只读：ppt_list_shapes
Invoke-Batch 'READ  1 cmd' 'none' @(@{ tool = 'ppt_list_shapes'; arguments = @{ slideIndex = 1 } })
# 写：ppt_set_shape_text（内容与脚本 B1 相同，幂等）
Invoke-Batch 'WRITE 1 cmd' 'save' @(@{ tool = 'ppt_set_shape_text'; arguments = @{ slideIndex = 1; shapeId = 27; content = '人工智能工程师 · 职业规划陈述' } })
