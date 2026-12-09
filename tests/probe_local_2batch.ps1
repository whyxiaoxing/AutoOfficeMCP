# v3.1 content edits via AutoOfficeMCP - office_batch script workflow per SKILL.md.
# One MCP session; all edits are grouped into office_batch jobs (<=48 commands each,
# order preserved inside a job, ONE worker session per job -> fast + atomic-ish).
# Dependency boundaries get their own batch: insert -> [batch with trailing read]
# -> resolve new ids client-side -> format batch.
# IDEMPOTENT: safe to re-run - leftovers from partial runs are cleared by coordinate,
# deleting already-deleted shapes is tolerated (allowError).
$ErrorActionPreference = 'Stop'
$base = 'http://127.0.0.1:8010'
$file = 'z_ppt_career_2027_v2.pptx'   # v1 name is locked by an orphan Office handle (~$ owner file)
$YAHEI = '微软雅黑'
$CHUNK = 48          # office_batch server limit is 50; keep headroom

# ---------- sessions (new MCP version: NEVER reuse a session across calls) ----------
function New-Session {
  $initBody = @{
    jsonrpc = '2.0'; id = 1; method = 'initialize'
    params = @{
      protocolVersion = '2024-11-05'; capabilities = @{}
      clientInfo = @{ name = 'pwsh-office-batch'; version = '1.3' }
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

# ---------- batch engine ----------
$script:n = 1
$script:cmds = New-Object 'System.Collections.Generic.List[hashtable]'

function Add-Cmd {
  param([string]$tool, [hashtable]$a, [switch]$allowError)
  foreach ($ck in 'color', 'fillColor', 'lineColor') {
    if ($a.ContainsKey($ck) -and $a[$ck] -match '^[0-9A-Fa-f]{6}$') { $a[$ck] = '#' + $a[$ck] }
  }
  # office_batch forbids file/savePolicy inside per-command arguments
  foreach ($bad in 'file', 'savePolicy') { if ($a.ContainsKey($bad)) { $a.Remove($bad) } }
  $script:cmds.Add(@{ tool = $tool; arguments = $a; allow = [bool]$allowError })
}

function Invoke-BatchRaw([string]$savePolicy, [array]$cmds) {
  $script:n++
  $attempt = 0
  while ($true) {
  $attempt++
  $sid = New-Session                      # fresh session per attempt
  try {
    $bargs = @{ file = $file; app = 'ppt'; savePolicy = $savePolicy; confirm = $true; commands = $cmds }
    $body = @{ jsonrpc = '2.0'; id = $script:n; method = 'tools/call'; params = @{ name = 'office_batch'; arguments = $bargs } } | ConvertTo-Json -Depth 20
    $r = Invoke-WebRequest -Uri "$base/mcp" -Method Post -ContentType 'application/json' -Headers @{ 'Mcp-Session-Id' = $sid } -Body $body -TimeoutSec 900 -UseBasicParsing
    $j = $r.Content | ConvertFrom-Json
    if ($j.error) { throw ("RPC error on office_batch: {0}" -f $j.error.message) }
    if (-not $j.result -or -not $j.result.content -or -not $j.result.content[0].text) {
      throw 'office_batch: empty response body'
    }
    $txt = $j.result.content[0].text
    $nl = $txt.IndexOf("`n")
    $dj = if ($nl -ge 0) { $txt.Substring($nl + 1).Trim() } else { $txt.Trim() }
    $data = $null
    try { $data = $dj | ConvertFrom-Json } catch {
      throw ("office_batch: response is not JSON (head: {0})" -f $dj.Substring(0, [Math]::Min(200, $dj.Length)))
    }
    # locate completed[] (top-level / .data / .result across server versions)
    $comp = $null
    foreach ($holder in @($data, $data.data, $data.result)) {
      if ($holder -and $holder.PSObject.Properties['completed'] -and $holder.completed) { $comp = @($holder.completed); break }
    }
    if ($comp) { return @{ completed = $comp } }
    $delays = 5, 10, 20, 40
    if ($attempt -le $delays.Count) {
      $d = $delays[$attempt - 1]
      Write-Host ("  office_batch: no completed[] (attempt {0}, retry in {1}s)..." -f $attempt, $d)
      Start-Sleep -Seconds $d
      continue
    }
    throw ("office_batch: no completed[] in response (head: {0})" -f $dj.Substring(0, [Math]::Min(200, $dj.Length)))
  } finally { Close-Session $sid }
  }
}

function Flush-Batch([string]$savePolicy = 'save') {
  if ($script:cmds.Count -eq 0) { return @() }
  $all = $script:cmds
  $script:cmds = New-Object 'System.Collections.Generic.List[hashtable]'
  $results = @()
  for ($off = 0; $off -lt $all.Count; $off += $CHUNK) {
    # 注意：PowerShell 变量名大小写不敏感，分块变量不能叫 $chunk，否则会覆盖 $CHUNK（块大小）。
    $chunkItems = @($all | Select-Object -Skip $off -First $CHUNK)
    $wire = foreach ($c in $chunkItems) { @{ tool = $c.tool; arguments = $c.arguments } }
    Write-Host ("  batch {0}..{1} ({2} cmds, {3})" -f $off, ($off + $chunkItems.Count - 1), $chunkItems.Count, $savePolicy)
    $data = Invoke-BatchRaw $savePolicy @($wire)
    if (-not $data.completed) { throw ("office_batch returned no completed[] (requested {0})" -f $data.requestedCount) }
    foreach ($c in $data.completed) {
      $idx = $off + [int]$c.index
      if (-not $c.success -and -not $all[$idx].allow) {
        throw ("batch cmd #{0} {1} failed: {2} {3}" -f $idx, $c.tool, $c.errorCode, $c.message)
      }
      if (-not $c.success) { Write-Host ("    skip #{0} {1}: {2}" -f $idx, $c.tool, $c.message) }
      $results += ,@{ idx = $idx; tool = $c.tool; success = [bool]$c.success; data = $c.data }
    }
  }
  Write-Host ("  flushed {0} cmds in {1} job(s)" -f $all.Count, [math]::Ceiling($all.Count / $CHUNK))
  return $results
}

# read one or more slides in a single pure-read batch (savePolicy must be 'none')
function Read-ShapeMaps([int[]]$slides, [switch]$withFormat) {
  $wire = foreach ($s in $slides) {
    $a = @{ slideIndex = $s }
    if ($withFormat) { $a.includeFormat = $true }
    @{ tool = 'ppt_list_shapes'; arguments = $a }
  }
  $data = Invoke-BatchRaw 'none' @($wire)
  $map = @{}
  if (@($data.completed).Count -lt $slides.Count) {
    throw ("Read-ShapeMaps: expected {0} results, got {1}" -f $slides.Count, @($data.completed).Count)
  }
  for ($i = 0; $i -lt $slides.Count; $i++) {
    $c = $data.completed[$i]
    if (-not $c.success -or $null -eq $c.data -or $null -eq $c.data.shapes) {
      throw ("Read-ShapeMaps: slide {0} read failed: {1} {2}" -f $slides[$i], $c.errorCode, $c.message)
    }
    $map[$slides[$i]] = @($c.data.shapes)
  }
  return $map
}

# ---------- command builders (fire into the pending list) ----------
function Add-Text([int]$slide, [int]$id, [string]$content) { Add-Cmd 'ppt_set_shape_text' @{ slideIndex = $slide; shapeId = $id; content = $content } }
function Add-Del([int]$slide, [int]$id) { Add-Cmd 'ppt_delete_shape' @{ slideIndex = $slide; shapeId = $id; confirm = $true } -allowError }
function Add-InsText([int]$slide, [double]$x, [double]$y, [double]$w, [double]$h, [double]$size, [string]$content) {
  Add-Cmd 'ppt_insert_text' @{ slideIndex = $slide; x = $x; y = $y; width = $w; height = $h; fontSize = $size; content = $content }
}
function Add-InsShape([int]$slide, [string]$type, [double]$x, [double]$y, [double]$w, [double]$h) {
  Add-Cmd 'ppt_insert_shape' @{ slideIndex = $slide; shapeType = $type; x = $x; y = $y; width = $w; height = $h }
}
function Add-FmtText([int]$slide, [int]$id, [hashtable]$p) { $p.slideIndex = $slide; $p.shapeId = $id; Add-Cmd 'ppt_format_text' $p }
function Add-FmtShape([int]$slide, [int]$id, [hashtable]$p) { $p.slideIndex = $slide; $p.shapeId = $id; Add-Cmd 'ppt_set_shape_format' $p }
function Add-Move([int]$slide, [int]$id, [double]$x, [double]$y, [double]$w, [double]$h) {
  Add-Cmd 'ppt_move_resize_shape' @{ slideIndex = $slide; shapeId = $id; x = $x; y = $y; width = $w; height = $h }
}
function Add-Notes([int]$slide, [string]$notes) { Add-Cmd 'ppt_add_speaker_notes' @{ slideIndex = $slide; notes = $notes } }
function Add-Read([int]$slide) { Add-Cmd 'ppt_list_shapes' @{ slideIndex = $slide } }
function Clear-AtCoords($shapes, [int]$slide, [object[]]$coords) {
  foreach ($s in $shapes) {
    foreach ($c in $coords) {
      if ([math]::Abs([double]$s.left - [double]$c.x) -lt 2 -and [math]::Abs([double]$s.top - [double]$c.y) -lt 2) {
        Add-Del $slide ([int]$s.id); break
      }
    }
  }
}
function Resolve-New($beforeIds, $shapesNow, [object[]]$expect) {
  $pool = @($shapesNow | Where-Object { $beforeIds -notcontains $_.id })
  $map = @{}
  foreach ($e in $expect) {
    $hit = $pool | Where-Object { [math]::Abs($_.left - $e.x) -lt 2.0 -and [math]::Abs($_.top - $e.y) -lt 2.0 } | Select-Object -First 1
    if ($hit) { $map[$e.tag] = [int]$hit.id; $pool = @($pool | Where-Object { $_.id -ne $hit.id }) }
    else { Write-Host ("    !! unresolved {0} @ ({1},{2})" -f $e.tag, $e.x, $e.y) }
  }
  return $map
}
# pull the shapes returned by a trailing Add-Read in the last flush
function Get-TrailingShapes($results, [int]$expectCount) {
  $reads = @($results | Where-Object { $_.tool -eq 'ppt_list_shapes' })
  return @($reads[$reads.Count - 1].data.shapes)
}

# ============================ snapshots ============================
Write-Host '--- snapshot reads (slides 1,2,3,11) ---'
$snapMaps = Read-ShapeMaps 1, 2, 3, 11
$s1 = $snapMaps[1]; $s2 = $snapMaps[2]; $s3 = $snapMaps[3]; $s11 = $snapMaps[11]
$snap1 = @($s1 | ForEach-Object { $_.id })
$snap2 = @($s2 | ForEach-Object { $_.id })
$snap3 = @($s3 | ForEach-Object { $_.id })
$snap11 = @($s11 | ForEach-Object { $_.id })

# ============================ B1: slides 1+2 ============================
Write-Host '--- slides 1 + 2 ---'
Add-Text 1 27 '人工智能工程师 · 职业规划陈述'
Add-Text 1 31 '求职意向：人工智能工程师（工业视觉方向）　｜　目标城市：南宁'
Clear-AtCoords $s1 1 @(@{ x = 72; y = 423.5 })
Add-InsText 1 72 423.5 533 46 12.5 "一个能把视觉模型从电脑「装进」产线，`n并在现场把问题解决掉的人。"
Add-Cmd 'ppt_format_slide' @{ slideIndex = 2; background = '#0A1F44' }
$recolor2 = @{
   3 = 'FF9E5E';   4 = 'B4BED1';   5 = 'B4BED1';   8 = 'FFFFFF';  11 = 'B4BED1'
  31 = 'FFFFFF';  32 = 'B4BED1';  35 = 'FFFFFF';  36 = 'B4BED1';  39 = 'FFFFFF'
  40 = 'B4BED1';  41 = 'FF9E5E';  59 = 'FF9E5E';  45 = 'FFFFFF';  46 = 'B4BED1'
  49 = 'FFFFFF';  50 = 'B4BED1';  53 = 'FFFFFF';  54 = 'B4BED1';  57 = 'FFFFFF'
  58 = 'B4BED1';  62 = 'FF9E5E';  12 = '8593AD';  13 = '8593AD'
}
foreach ($k in $recolor2.Keys) { Add-FmtText 2 ([int]$k) @{ color = $recolor2[$k] } }
$fills2 = @{
  10 = '3A5488'; 14 = '3A5488'; 43 = '243F72'; 47 = '243F72'; 51 = '243F72'; 55 = '243F72'
  44 = '8593AD'; 60 = '132A55'
}
foreach ($k in $fills2.Keys) { Add-FmtShape 2 ([int]$k) @{ fillColor = $fills2[$k] } }
foreach ($id in 16..28) { Add-FmtShape 2 $id @{ fillColor = '1F3A6B' } }
Add-FmtShape 2 42 @{ lineColor = '243F72' }
Clear-AtCoords $s2 2 @(@{ x = 644.4; y = 396.0 }, @{ x = 663.8; y = 391.7 }, @{ x = 663.8; y = 442.0 })
Add-InsShape 2 'rectangle' 644.4 396.0 3.6 44.6
Add-InsText 2 663.8 391.7 226.8 46 11.5 "「选择工业视觉，`n是因为它把 AI 变成产线上可用的工具。」"
Add-InsText 2 663.8 442.0 226.8 16 8.2 '— 为什么是这个岗位'
Add-Read 1; Add-Read 2           # trailing reads -> resolve inserted ids without extra jobs
$r1 = Flush-Batch
$m = Resolve-New $snap1 (Get-TrailingShapes $r1 1) @(@{ tag = 'bridge'; x = 72; y = 423.5 })
if ($m['bridge']) { Add-FmtText 1 $m['bridge'] @{ color = 'D6DCE8'; fontName = $YAHEI; lineSpacing = 1.45 } }
$m2 = Resolve-New $snap2 (Get-TrailingShapes $r1 2) @(
  @{ tag = 'qbar'; x = 644.4; y = 396.0 }, @{ tag = 'quote'; x = 663.8; y = 391.7 }, @{ tag = 'qattr'; x = 663.8; y = 442.0 })
if ($m2['qbar'])  { Add-FmtShape 2 $m2['qbar']  @{ fillColor = 'F26B21' } }
if ($m2['quote']) { Add-FmtText 2 $m2['quote'] @{ color = 'FFFFFF'; fontName = $YAHEI; lineSpacing = 1.45 } }
if ($m2['qattr']) { Add-FmtText 2 $m2['qattr'] @{ color = '8593AD'; fontName = $YAHEI } }
Add-Notes 1 '开场 0:00–0:40。封面右侧是产线示意（非现场照片）：相机看产线、检出目标——整份 PPT 的视觉线索就是「目标检测」：先看场景（行业），再锁定目标（岗位），最后拿出证据。一句话定位：一个能把视觉模型从电脑装进产线，并在现场把问题解决掉的人。'
Add-Notes 2 '行业认知：需求真实、区域匹配、理解 AI 的边界。本页延续封面的深色场景，表示从封面滑入现场。右侧四段链路的后三段（算法、部署、现场）是我在项目里亲手做过的；右下引言回答为什么选这个岗位。'
Flush-Batch | Out-Null

# 探针：只验证“snapshot 读批次 + 第二个批次（B1）”是否正常结束。
Write-Host '--- probe: stop after B1 ---'
return

# ============================ slide 3 data ============================
$paths3 = @(
  @{ y = 404.6; w = '0–2 年'; r = '人工智能工程师' },
  @{ y = 425.5; w = '2–5 年'; r = '高级工程师 / 项目工程师' },
  @{ y = 446.4; w = '5 年+';  r = '技术主管 / 解决方案' })
$bars = @(
  @{ x = 55.4;  y = 136.8; w = 18.7; h = 2.2 }, @{ x = 55.4;  y = 136.8; w = 2.2; h = 18.7 },
  @{ x = 581.0; y = 136.8; w = 18.7; h = 2.2 }, @{ x = 597.5; y = 136.8; w = 2.2; h = 18.7 },
  @{ x = 55.4;  y = 474.4; w = 18.7; h = 2.2 }, @{ x = 55.4;  y = 457.9; w = 2.2; h = 18.7 },
  @{ x = 581.0; y = 474.4; w = 18.7; h = 2.2 }, @{ x = 597.5; y = 457.9; w = 2.2; h = 18.7 })
$chips = @(
  @{ x = 79.2;  w = 96.0; t = '8–12K · 13 薪' },
  @{ x = 183.8; w = 69.1; t = '大专及以上' },
  @{ x = 261.5; w = 50.4; t = '招 2 人' },
  @{ x = 320.5; w = 61.9; t = '接受应届' })
$duties = @(
  '产线视觉检测、计数、分割算法的应用与迭代：数据采集、标注、训练与评估',
  '模型转换与部署：PyTorch → ONNX → Runtime / TensorRT，推理性能优化',
  '与上位机（C# / C++）、PLC 工程师联调，完成视觉系统与产线集成',
  '现场成像调试：相机、镜头、光源选型与打光测试',
  '编写部署与测试文档，支持验收、培训与售后排障')
$reqs = @(
  @{ ok = $true;  t = '熟练 Python，熟悉 OpenCV；了解 C++ / C#' },
  @{ ok = $false; t = '掌握 YOLO 等检测 / 分割模型，能独立训练、调参与评估' },
  @{ ok = $true;  t = '熟悉 ONNX / TensorRT / OpenVINO 部署，有性能优化经验' },
  @{ ok = $false; t = '了解相机 / 镜头 / 光源选型与 Modbus / Profinet 通信' },
  @{ ok = $false; t = '熟悉 Linux、Git，能阅读英文技术文档' },
  @{ ok = $true;  t = '适应现场调试与短期出差；有 B 端交付经历者优先' })
$expect3 = @(
  @{ tag = 'card'; x = 61.2; y = 142.6 },
  @{ tag = 'pathline'; x = 635.8; y = 375.8 },
  @{ tag = 'pathlabel'; x = 635.8; y = 383.0 },
  @{ tag = 'pw1'; x = 635.8; y = 404.6 }, @{ tag = 'pr1'; x = 685.4; y = 403.0 },
  @{ tag = 'pw2'; x = 635.8; y = 425.5 }, @{ tag = 'pr2'; x = 685.4; y = 423.9 },
  @{ tag = 'pw3'; x = 635.8; y = 446.4 }, @{ tag = 'pr3'; x = 685.4; y = 444.8 },
  @{ tag = 'target'; x = 476.6; y = 132.5 }, @{ tag = 'badge'; x = 79.2; y = 158.4 },
  @{ tag = 'jobtitle'; x = 126.7; y = 156.2 }, @{ tag = 'meta'; x = 126.7; y = 184.3 },
  @{ tag = 'chip1'; x = 79.2; y = 208.8 }, @{ tag = 'chip2'; x = 183.8; y = 208.8 },
  @{ tag = 'chip3'; x = 261.5; y = 208.8 }, @{ tag = 'chip4'; x = 320.5; y = 208.8 },
  @{ tag = 'hdiv'; x = 79.2; y = 237.6 }, @{ tag = 'vdiv'; x = 318.2; y = 244.8 },
  @{ tag = 'lab1'; x = 79.2; y = 244.8 }, @{ tag = 'lab2'; x = 332.6; y = 244.8 })
$i = 0
foreach ($d in $duties) { $expect3 += @{ tag = 'dn{0}' -f $i; x = 79.2; y = (265.0 + $i * 34.6 + 1.5) }; $expect3 += @{ tag = 'dt{0}' -f $i; x = 99.4; y = (265.0 + $i * 34.6) }; $i++ }
$i = 0
foreach ($q in $reqs) { $expect3 += @{ tag = 'rd{0}' -f $i; x = 332.6; y = (265.0 + $i * 31.0 + 2.0) }; $expect3 += @{ tag = 'rt{0}' -f $i; x = 352.8; y = (265.0 + $i * 31.0) }; $i++ }
$expect3 += @{ tag = 'legend'; x = 79.2; y = 440.0 }, @{ tag = 'source'; x = 79.2; y = 456.5 }
foreach ($b in $bars) { $expect3 += @{ tag = 'bar'; x = $b.x; y = $b.y } }

# ============================ B2: slide 3 retext/del/insert ============================
Write-Host '--- slide 3 (build) ---'
Add-Text 3 8 '目标岗位：人工智能工程师（工业视觉方向）'
Add-Text 3 11 '把一份校招 JD 拆开看：任职要求、工作内容、基本流程、发展路径。'
Add-Text 3 64 'JD 样例 · 按公开在招岗位共性整理，已脱敏'
foreach ($id in 29,30,31,32,33,34,35,36,37,38,39,40,41,42,43,44,45,46,63) { Add-Del 3 $id }
Clear-AtCoords $s3 3 $expect3
Add-InsShape 3 'rectangle' 635.8 375.8 242.6 1.8
Add-InsText 3 635.8 383.0 230 17 9.5 '发展路径'
foreach ($p in $paths3) {
  Add-InsText 3 635.8 $p.y 47.5 16 7.8 $p.w
  Add-InsText 3 685.4 ($p.y - 1.6) 200 17 9.8 $p.r
}
Add-InsShape 3 'rectangle' 61.2 142.6 532.8 328.3
foreach ($b in $bars) { Add-InsShape 3 'rectangle' $b.x $b.y $b.w $b.h }
Add-InsShape 3 'roundedRectangle' 476.6 132.5 112.3 17.3
Add-InsShape 3 'roundedRectangle' 79.2 158.4 36 36
foreach ($c in $chips) { Add-InsShape 3 'roundedRectangle' $c.x 208.8 $c.w 18.7 }
Add-InsShape 3 'rectangle' 79.2 237.6 496.8 1.8
Add-InsShape 3 'rectangle' 318.2 244.8 1.8 191.5
Add-InsText 3 79.2 244.8 230 17 9.0 '岗位职责'
Add-InsText 3 332.6 244.8 245 17 9.0 '任职要求'
$dy = 265.0
foreach ($d in $duties) {
  Add-InsText 3 79.2 ($dy + 1.5) 20 17 8.6 ([string](1 + [array]::IndexOf($duties, $d)))
  Add-InsText 3 99.4 $dy 212.4 33 8.9 $d
  $dy += 34.6
}
$ry = 265.0
foreach ($q in $reqs) {
  Add-InsShape 3 'oval' 332.6 ($ry + 2.0) 12.2 12.2
  Add-InsText 3 352.8 $ry 224.6 30 8.9 $q.t
  $ry += 31.0
}
Add-InsText 3 79.2 440.0 490 16 8.3 '✓ 已具备，有项目证据　　△ 差距，补强计划见第 11 页'
Add-InsText 3 79.2 456.5 496.8 14.4 7.4 'JD 来源：企业校招岗位说明（综合整理，按保密口径脱敏）；薪资参考南宁公开招聘数据（2026-11）。'
Add-Read 3
$r2 = Flush-Batch

# ============================ B3: slide 3 formats ============================
Write-Host '--- slide 3 (format) ---'
$m3 = Resolve-New $snap3 (Get-TrailingShapes $r2 3) $expect3
if ($m3['card'])      { Add-FmtShape 3 $m3['card'] @{ fillColor = 'FFFFFF'; lineColor = 'DBE0EA'; lineWidth = 0.75 } }
foreach ($k in $m3.Keys) { if ($k.StartsWith('bar')) { Add-FmtShape 3 $m3[$k] @{ fillColor = 'F26B21' } } }
if ($m3['pathline'])  { Add-FmtShape 3 $m3['pathline'] @{ fillColor = '27406F' } }
if ($m3['hdiv'])      { Add-FmtShape 3 $m3['hdiv'] @{ fillColor = 'DBE0EA' } }
if ($m3['vdiv'])      { Add-FmtShape 3 $m3['vdiv'] @{ fillColor = 'DBE0EA' } }
if ($m3['pathlabel']) { Add-FmtText 3 $m3['pathlabel'] @{ color = 'FF9E5E'; bold = $true; fontName = $YAHEI } }
foreach ($k in @('pw1','pw2','pw3')) { if ($m3[$k]) { Add-FmtText 3 $m3[$k] @{ color = 'FF9E5E'; bold = $true; fontName = 'Bahnschrift' } } }
foreach ($k in @('pr1','pr2','pr3')) { if ($m3[$k]) { Add-FmtText 3 $m3[$k] @{ color = 'FFFFFF'; bold = $true; fontName = $YAHEI } } }
if ($m3['target']) {
  Add-FmtShape 3 $m3['target'] @{ fillColor = 'F26B21'; cornerRadius = 8.6 }
  Add-Text 3 $m3['target'] 'TARGET · 已锁定'
  Add-FmtText 3 $m3['target'] @{ color = 'FFFFFF'; bold = $true; fontSize = 7.6; fontName = 'Bahnschrift'; align = 'center' }
}
if ($m3['badge']) {
  Add-FmtShape 3 $m3['badge'] @{ fillColor = '0A1F44'; cornerRadius = 4 }
  Add-Text 3 $m3['badge'] 'AI'
  Add-FmtText 3 $m3['badge'] @{ color = 'FFFFFF'; bold = $true; fontSize = 13; fontName = 'Bahnschrift'; align = 'center' }
}
if ($m3['jobtitle']) { Add-FmtText 3 $m3['jobtitle'] @{ color = '111A33'; bold = $true; fontName = $YAHEI } }
if ($m3['meta'])     { Add-FmtText 3 $m3['meta'] @{ color = '5F6A7E'; fontName = $YAHEI } }
$ci = 1
foreach ($c in $chips) {
  $id = $m3['chip{0}' -f $ci]
  if ($id) {
    Add-FmtShape 3 $id @{ fillColor = 'FFF1E7'; cornerRadius = 9.3 }
    Add-Text 3 $id $c.t
    Add-FmtText 3 $id @{ color = 'C9511A'; bold = $true; fontSize = 8.5; fontName = $YAHEI; align = 'center' }
  }
  $ci++
}
foreach ($k in @('lab1', 'lab2')) { if ($m3[$k]) { Add-FmtText 3 $m3[$k] @{ color = 'C9511A'; bold = $true; fontName = $YAHEI } } }
$i = 0
foreach ($d in $duties) {
  $idn = $m3['dn{0}' -f $i]; $idt = $m3['dt{0}' -f $i]
  if ($idn) { Add-FmtText 3 $idn @{ color = 'F26B21'; bold = $true; fontSize = 8.6; fontName = 'Bahnschrift' } }
  if ($idt) { Add-FmtText 3 $idt @{ color = '414B60'; fontName = $YAHEI; lineSpacing = 1.28 } }
  $i++
}
$i = 0
foreach ($q in $reqs) {
  $idd = $m3['rd{0}' -f $i]; $idt = $m3['rt{0}' -f $i]
  if ($idd) {
    Add-FmtShape 3 $idd @{ fillColor = $(if ($q.ok) { 'F26B21' } else { 'B4BED1' }) }
    Add-Text 3 $idd $(if ($q.ok) { '✓' } else { '△' })
    Add-FmtText 3 $idd @{ color = $(if ($q.ok) { 'FFFFFF' } else { '111A33' }); bold = $true; fontSize = $(if ($q.ok) { 7 } else { 6.5 }); align = 'center' }
  }
  if ($idt) { Add-FmtText 3 $idt @{ color = $(if ($q.ok) { '111A33' } else { '414B60' }); fontName = $YAHEI; lineSpacing = 1.28 } }
  $i++
}
if ($m3['legend']) { Add-FmtText 3 $m3['legend'] @{ color = '5F6A7E'; fontName = $YAHEI } }
if ($m3['source']) { Add-FmtText 3 $m3['source'] @{ color = '9AA3B6'; fontName = $YAHEI } }
Add-Notes 3 '这一页对应评审标准「深入调研并准确把握目标职业的任职要求、工作内容、基本流程和发展路径」。JD 以实习企业的岗位要求为基础，对照国家大学生就业服务平台等公开在招岗位的共性整理而成，企业名按保密口径脱敏；被问 JD 来源时如实说明。打勾的四条有项目证据；打三角的三条对应第 11 页的补强计划。'
Flush-Batch | Out-Null

# ============================ B4: slides 4 / 5 / 9 ============================
Write-Host '--- slides 4 / 5 / 9 ---'
Add-Text 4 40 '工业互联技术覆盖工业网络、单片机、数据处理，与人工智能工程师（工业视觉）同向。'
Add-Text 4 52 '目标 JD 大专可投；13 个月产线经验，比学历更有说服力。'
Add-Text 4 65 '目标企业'
Add-Text 4 66 "xx泰 · 人工智能工程师`n2027 届校招 / 转正机会"
Add-Text 4 67 '目标 JD 见上页；其余企业是否在南宁、是否招 2027 届专科，投递前逐家核实。'
Add-Notes 4 '职业目标的四个依据：市场需求、专业匹配、能力匹配、现实可行。目标企业是 xx泰 的人工智能工程师岗（JD 见上页），其余企业池逐家核实，不凭空承诺。'
Add-Text 5 29 '江建豪　｜　广西信息职业技术学院 · 工业互联技术 · 2027 届　｜　求职意向：人工智能工程师（工业视觉方向）　｜　目标城市：南宁'
Add-Text 5 44 '专业第 5 · 两项竞赛 · 2027 届校招进行中，目标城市与产业匹配。'
Add-Text 9 56 '现场交付'
Flush-Batch | Out-Null

# ============================ B5: slide 11 ============================
Write-Host '--- slide 11 ---'
Add-Text 11 11 '对照 JD 逐条找差距：发展潜力，先看持续学习的能力。'
Add-Move 11 30 79.2 144.0 205.0 18.7
Add-Text 11 30 'JD 要求（第 3 页）'
Add-Move 11 31 295.2 144.0 90.0 18.7
Add-Text 11 31 '差距'
Clear-AtCoords $s11 11 @(@{ x = 489.6; y = 144.0 }, @{ x = 489.6; y = 188.6 }, @{ x = 489.6; y = 240.5 },
  @{ x = 489.6; y = 292.3 }, @{ x = 489.6; y = 344.2 }, @{ x = 489.6; y = 396.0 })
Add-InsText 11 489.6 144.0 280 17 9.0 '补强动作 · 可验收的产出'
$rows11 = @(
  @{ ida = 33; idb = 34; idd = 35; y = 188.6
     a = '「独立完成模型训练与评估」'; b = '训练闭环只到练习层面，项目偏应用与部署'
     c = '开源数据集跑通 YOLO 训练 → 评估 → 导出 ONNX，沉淀实验记录'; d = '2026-12-31' },
  @{ ida = 37; idb = 38; idd = 39; y = 240.5
     a = '「TensorRT / OpenVINO 推理加速」'; b = '量化与异构加速未实践，部署停在 ONNX Runtime'
     c = 'INT8 量化对比实验：精度 / 速度 / 显存三项指标'; d = '2027-01-31' },
  @{ ida = 41; idb = 42; idd = 43; y = 292.3
     a = '「相机 / 镜头 / 光源选型」'; b = '成像硬件选型缺系统实践，项目偏软件侧'
     c = '实训室完成 1 组打光对比实验，输出选型笔记'; d = '2027-01-31' },
  @{ ida = 45; idb = 46; idd = 47; y = 344.2
     a = '「能阅读英文技术文档」'; b = '英文技术文档阅读量少'
     c = '每周精读 1 篇官方英文文档，积累岗位术语表'; d = '每周 1 篇' },
  @{ ida = 49; idb = 50; idd = 51; y = 396.0
     a = '「相关证书者优先」'; b = '岗位相关证书暂无'
     c = '考取 1–2 项：1+X 视觉 / 工业互联网'; d = '2027-03-31' })
foreach ($r in $rows11) {
  Add-Move 11 $r.ida 79.2 $r.y 205.0 36.0
  Add-Text 11 $r.ida $r.a
  Add-FmtText 11 $r.ida @{ color = 'C9511A'; bold = $true; fontSize = 9.4; fontName = $YAHEI; lineSpacing = 1.25 }
  Add-Move 11 $r.idb 295.2 $r.y 187.0 36.0
  Add-Text 11 $r.idb $r.b
  Add-FmtText 11 $r.idb @{ color = '111A33'; bold = $true; fontSize = 10; fontName = $YAHEI; lineSpacing = 1.28 }
  Add-InsText 11 489.6 $r.y 270.0 36.0 10 $r.c
  Add-Text 11 $r.idd $r.d
}
Add-Read 11
$r11 = Flush-Batch
$m11 = Resolve-New $snap11 (Get-TrailingShapes $r11 11) @(
  @{ tag = 'hdrc'; x = 489.6; y = 144.0 },
  @{ tag = 'c1'; x = 489.6; y = 188.6 }, @{ tag = 'c2'; x = 489.6; y = 240.5 },
  @{ tag = 'c3'; x = 489.6; y = 292.3 }, @{ tag = 'c4'; x = 489.6; y = 344.2 },
  @{ tag = 'c5'; x = 489.6; y = 396.0 })

# ============================ B6: slide 11 formats + slide 12 ============================
Write-Host '--- slide 11 (format) + 12 ---'
foreach ($k in @(@('hdrc', 'FFFFFF', $true, 9.0), @('c1', '414B60', $false, 10.0), @('c2', '414B60', $false, 10.0), @('c3', '414B60', $false, 10.0), @('c4', '414B60', $false, 10.0), @('c5', '414B60', $false, 10.0))) {
  $id = $m11[$k[0]]
  if ($id) { Add-FmtText 11 $id @{ color = $k[1]; bold = $k[2]; fontSize = $k[3]; fontName = $YAHEI; lineSpacing = 1.28 } }
}
Add-Text 11 52 '发展潜力三问：持续学习（本页清单）· 创新精神（下页开源技术栈）· 应对不确定性（下页 Plan B）'
Add-Notes 11 '差距表对照第 3 页 JD 里打三角的任职要求逐条列，每条都有可验收的产出和截止时间。发展潜力评审看三点：持续学习能力（本页清单）、创新精神（下页开源技术栈）、应对不确定性（下页 Plan B）。'
Add-Text 12 8 '入职前，补齐人工智能工程师的开源「三件套」'
Flush-Batch | Out-Null

Write-Host ("DONE  batch calls = {0}" -f $script:n)
