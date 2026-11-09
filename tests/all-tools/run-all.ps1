# 执行 Check.md 全工具功能测试（调用 Python 实现，仅标准库）。
# 示例：
#   .\run-all.ps1 -BaseUrl http://127.0.0.1:8010 -Scenario both -Parallel 4
param(
    [string]$BaseUrl = "http://127.0.0.1:8010",
    [ValidateSet("A", "B", "both")]
    [string]$Scenario = "both",
    [int]$Parallel = 4,
    [string[]]$Tool = @(),
    [string[]]$App = @(),
    [string[]]$Mode = @(),
    [switch]$Prepare
)

$ErrorActionPreference = "Stop"

$python = Get-Command py -ErrorAction SilentlyContinue
if (-not $python) {
    $python = Get-Command python -ErrorAction SilentlyContinue
}
if (-not $python) {
    throw "未找到 Python 3（py 或 python）。"
}

$arguments = @(
    "-X", "utf8",
    (Join-Path $PSScriptRoot "run_all.py"),
    "--base-url", $BaseUrl,
    "--scenario", $Scenario,
    "--parallel", $Parallel
)
foreach ($item in $Tool) { $arguments += @("--tool", $item) }
foreach ($item in $App) { $arguments += @("--app", $item) }
foreach ($item in $Mode) { $arguments += @("--mode", $item) }
if ($Prepare) { $arguments += "--prepare" }

& $python.Source @arguments
exit $LASTEXITCODE
