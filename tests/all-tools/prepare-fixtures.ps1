# 准备 Check.md 测试夹具（调用 Python 实现，仅标准库）。
$ErrorActionPreference = "Stop"

$python = Get-Command py -ErrorAction SilentlyContinue
if (-not $python) {
    $python = Get-Command python -ErrorAction SilentlyContinue
}
if (-not $python) {
    throw "未找到 Python 3（py 或 python）。"
}

& $python.Source -X utf8 (Join-Path $PSScriptRoot "prepare_fixtures.py") @args
exit $LASTEXITCODE
