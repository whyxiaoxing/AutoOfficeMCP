# 超时对齐验证：office_batch_files 单项 timeoutSec=1，PPT 启动+打开本身约 2.5s。
# 期望：调度器约 1s 返回 timeout（threadExited=true），worker 与自建 Office 被取消/清理，无残留 ~$。
$ErrorActionPreference = 'Stop'
$base = 'http://127.0.0.1:8010'
$file = 'z_ppt_career_2027_v2.pptx'

function New-Session {
  $initBody = @{
    jsonrpc = '2.0'; id = 1; method = 'initialize'
    params = @{
      protocolVersion = '2024-11-05'; capabilities = @{}
      clientInfo = @{ name = 'probe-timeout'; version = '1.0' }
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

$sid = New-Session
try {
  $args = @{
    items = @(
      @{
        app = 'ppt'; tool = 'ppt_list_shapes'; file = $file
        arguments = @{ slideIndex = 1 }; savePolicy = 'none'; timeoutSec = 1
      })
  }
  $body = @{ jsonrpc = '2.0'; id = 2; method = 'tools/call'; params = @{ name = 'office_batch_files'; arguments = $args } } | ConvertTo-Json -Depth 15
  $watch = [System.Diagnostics.Stopwatch]::StartNew()
  $r = Invoke-WebRequest -Uri "$base/mcp" -Method Post -ContentType 'application/json' -Headers @{ 'Mcp-Session-Id' = $sid } -Body $body -TimeoutSec 120 -UseBasicParsing
  $watch.Stop()
  "elapsed=$([math]::Round($watch.Elapsed.TotalSeconds, 2))s"
  $r.Content
} finally { Close-Session $sid }
