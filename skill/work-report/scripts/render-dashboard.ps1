<#
.SYNOPSIS
  Dựng dashboard HTML có biểu đồ (và PDF) từ file số liệu do work-report.ps1 -DataFile ghi ra.

.DESCRIPTION
  Biểu đồ vẽ bằng SVG ngay trong file HTML: không cần internet, không chạy JavaScript,
  in ra PDF giữ nguyên hình. PDF được in bằng Microsoft Edge hoặc Google Chrome chạy
  headless (có sẵn trên Windows). Script chỉ ghi các file được chỉ định.

.PARAMETER DataFile
  File JSON do work-report.ps1 -DataFile tạo ra.

.PARAMETER SummaryFile
  (Tùy chọn) File Markdown đơn giản chứa phần "Tóm tắt cho manager": dòng "- " là gạch
  đầu dòng, "  - " là gạch đầu dòng con, **đậm** và `code` được hiển thị.

.PARAMETER ScopeFile
  (Tùy chọn) File Markdown cho mục "Nội dung công việc": mỗi tiêu đề "## ..." là một mục con.
  Trong mục có các dòng "- <tên unit>: <mô tả>" (tên khớp khối units:), các dòng đó được ghép
  vào bảng Unit of work. Không có file này thì bảng Unit vẫn hiện, không có cột mô tả.

.PARAMETER HtmlFile
  Đường dẫn file HTML dashboard cần ghi.

.PARAMETER PdfFile
  Đường dẫn file PDF cần ghi (A4 dọc).

.PARAMETER Browser
  Đường dẫn trình duyệt Chromium (Edge/Chrome) dùng để in PDF. Mặc định tự tìm.

.EXAMPLE
  powershell -NoProfile -ExecutionPolicy Bypass -File render-dashboard.ps1 -DataFile "$env:TEMP\work-report-data.json" -HtmlFile "D:\reports\dashboard.html" -PdfFile "D:\reports\dashboard.pdf"
#>
[CmdletBinding()]
param(
  [Parameter(Mandatory = $true)][string]$DataFile,
  [string]$SummaryFile,
  [string]$ScopeFile,
  [string]$HtmlFile,
  [string]$PdfFile,
  [string]$Browser
)

$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch { }
$utf8 = New-Object System.Text.UTF8Encoding($false)
$inv = [System.Globalization.CultureInfo]::InvariantCulture

if (-not $HtmlFile -and -not $PdfFile) { throw 'Cần ít nhất một trong -HtmlFile hoặc -PdfFile.' }
if (-not (Test-Path $DataFile)) { throw "Không tìm thấy file số liệu: $DataFile. Chạy work-report.ps1 với -DataFile trước." }
$d = ConvertFrom-Json ([IO.File]::ReadAllText((Resolve-Path $DataFile).Path, $utf8))
if (-not $d.schema) { throw "File $DataFile không phải số liệu của work-report.ps1." }

# --- Tiện ích ----------------------------------------------------------------
function Esc([string]$s) { return [System.Net.WebUtility]::HtmlEncode($s) }
function N([double]$x) { return $x.ToString('0.##', $inv) }
function Fmt-Min([double]$m) {
  $t = [long][Math]::Round($m)
  $h = [long][Math]::Floor($t / 60); $mm = $t % 60
  if ($h -eq 0) { return "{0}m" -f $mm }
  return "{0}h {1:00}m" -f $h, $mm
}
function Fmt-Hours([double]$m) { return ($m / 60).ToString('0.#', $inv) + ' h' }
function Pct([double]$x, [double]$of) { if ($of -le 0) { return '0%' }; return ($x / $of * 100).ToString('0.0', $inv) + '%' }
function Arr($x) { return @($x | Where-Object { $null -ne $_ }) }
function Get-NiceStep([double]$max, [int]$target) {
  if ($max -le 0) { return 1 }
  $raw = $max / $target
  $mag = [Math]::Pow(10, [Math]::Floor([Math]::Log10($raw)))
  $n = $raw / $mag
  $m = $(if ($n -le 1) { 1 } elseif ($n -le 2) { 2 } elseif ($n -le 5) { 5 } else { 10 })
  return $m * $mag
}
function Parse-Iso([string]$s) { return [DateTime]::ParseExact($s, 'yyyy-MM-dd', $inv) }
# File vừa được công cụ ghi file của agent tạo đôi khi chưa thấy ngay; chờ tối đa 5 giây.
function Wait-File([string]$p) {
  for ($i = 0; $i -lt 20; $i++) { if (Test-Path $p) { return $true }; Start-Sleep -Milliseconds 250 }
  return (Test-Path $p)
}
function Inline([string]$s) {
  $e = Esc $s
  $e = [regex]::Replace($e, '\*\*(.+?)\*\*', '<strong>$1</strong>')
  $e = [regex]::Replace($e, '`([^`]+)`', '<code>$1</code>')
  return $e
}

$PHASE_COLOR = @{
  'initialization' = '#64748b'; 'ideation' = '#7c3aed'; 'inception' = '#2563eb'
  'construction' = '#059669'; 'operation' = '#d97706'; '(ngoài workflow)' = '#9ca3af'
}
function Get-Color([string]$phase) { if ($PHASE_COLOR.ContainsKey($phase)) { return $PHASE_COLOR[$phase] }; return '#6b7280' }
function Get-PhaseLabel([string]$p) {
  if ($p -like '(*') { return $p }
  if (-not $p) { return '' }
  return $p.Substring(0, 1).ToUpperInvariant() + $p.Substring(1)
}
$HUMAN_OP = '1'; $AI_OP = '0.38'

$stages = Arr $d.stages
$phases = Arr $d.phases
$days = Arr $d.days
$intents = Arr $d.intents
$results = Arr $d.results
$total = [double]$d.totalMin; $human = [double]$d.humanMin; $ai = [Math]::Max(0, $total - $human)
function Get-StageTitle($s) {
  if ($d.multiIntent -and $s.intent) { return "$($s.intent) · $($s.name)" }
  return [string]$s.name
}

$sb = New-Object System.Text.StringBuilder
function W([string]$s) { [void]$script:sb.Append($s) }

# --- Biểu đồ: donut theo phase -----------------------------------------------
function Get-DonutSvg {
  $cx = 110; $cy = 110; $r = 95; $ri = 60
  $o = New-Object System.Text.StringBuilder
  [void]$o.Append('<svg viewBox="0 0 220 220" class="donut" role="img" aria-label="Tỷ lệ thời gian theo phase">')
  $sum = 0.0; foreach ($p in $phases) { $sum += [double]$p.min }
  if ($sum -le 0) { [void]$o.Append('</svg>'); return $o.ToString() }
  $a0 = -[Math]::PI / 2
  foreach ($p in $phases) {
    $f = [double]$p.min / $sum
    if ($f -le 0) { continue }
    $c = Get-Color $p.phase
    if ($f -ge 0.9999) {
      [void]$o.Append("<circle cx='$cx' cy='$cy' r='$(N (($r + $ri) / 2))' fill='none' stroke='$c' stroke-width='$(N ($r - $ri))'/>")
      continue
    }
    $a1 = $a0 + $f * 2 * [Math]::PI
    $large = $(if ($f -gt 0.5) { 1 } else { 0 })
    $x0 = $cx + $r * [Math]::Cos($a0); $y0 = $cy + $r * [Math]::Sin($a0)
    $x1 = $cx + $r * [Math]::Cos($a1); $y1 = $cy + $r * [Math]::Sin($a1)
    $x2 = $cx + $ri * [Math]::Cos($a1); $y2 = $cy + $ri * [Math]::Sin($a1)
    $x3 = $cx + $ri * [Math]::Cos($a0); $y3 = $cy + $ri * [Math]::Sin($a0)
    [void]$o.Append("<path d='M $(N $x0) $(N $y0) A $r $r 0 $large 1 $(N $x1) $(N $y1) L $(N $x2) $(N $y2) A $ri $ri 0 $large 0 $(N $x3) $(N $y3) Z' fill='$c' stroke='#fff' stroke-width='2'><title>$(Esc (Get-PhaseLabel $p.phase)): $(Fmt-Min $p.min)</title></path>")
    $a0 = $a1
  }
  [void]$o.Append("<text x='$cx' y='$($cy - 4)' text-anchor='middle' class='donut-big'>$(Esc (Fmt-Min $total))</text>")
  [void]$o.Append("<text x='$cx' y='$($cy + 16)' text-anchor='middle' class='muted-s'>tổng thời gian</text>")
  [void]$o.Append('</svg>')
  return $o.ToString()
}

# --- Biểu đồ: thanh ngang theo stage (có người + AI tự chạy) -----------------
function Get-StageBarsSvg {
  $rows = @($stages)
  if ($rows.Count -eq 0) { return '' }
  $labelW = 190; $barW = 400; $valW = 130; $rowH = 24; $top = 26; $W = $labelW + $barW + $valW
  $Hh = $top + $rows.Count * $rowH + 8
  $max = 0.0; foreach ($s in $rows) { if ([double]$s.min -gt $max) { $max = [double]$s.min } }
  $maxH = [Math]::Max($max / 60, 0.1)
  $step = Get-NiceStep $maxH 5
  $axisMax = [Math]::Ceiling($maxH / $step) * $step
  $o = New-Object System.Text.StringBuilder
  [void]$o.Append("<svg viewBox='0 0 $W $Hh' role='img' aria-label='Thời gian theo stage'>")
  for ($v = 0.0; $v -le $axisMax + 1e-9; $v += $step) {
    $x = $labelW + $v / $axisMax * $barW
    [void]$o.Append("<line x1='$(N $x)' y1='$($top - 6)' x2='$(N $x)' y2='$($Hh - 8)' class='grid'/>")
    [void]$o.Append("<text x='$(N $x)' y='$($top - 10)' text-anchor='middle' class='axis'>$(N $v)h</text>")
  }
  $i = 0
  foreach ($s in $rows) {
    $y = $top + $i * $rowH
    $c = Get-Color $s.phase
    $wH = [double]$s.humanMin / 60 / $axisMax * $barW
    $wA = ([double]$s.min - [double]$s.humanMin) / 60 / $axisMax * $barW
    $title = Get-StageTitle $s
    $cls = $(if ($s.status -eq 'Bỏ qua') { 'label skipped' } else { 'label' })
    [void]$o.Append("<text x='$($labelW - 8)' y='$($y + 16)' text-anchor='end' class='$cls'>$(Esc $title)</text>")
    [void]$o.Append("<rect x='$labelW' y='$($y + 4)' width='$(N ([Math]::Max($wH, 0)))' height='16' fill='$c' opacity='$HUMAN_OP' rx='2'><title>Có người: $(Fmt-Min $s.humanMin)</title></rect>")
    if ($wA -gt 0.1) { [void]$o.Append("<rect x='$(N ($labelW + $wH))' y='$($y + 4)' width='$(N $wA)' height='16' fill='$c' opacity='$AI_OP' rx='2'><title>AI tự chạy: $(Fmt-Min ([double]$s.min - [double]$s.humanMin))</title></rect>") }
    $vx = $labelW + $wH + [Math]::Max($wA, 0) + 6
    $txt = Fmt-Min $s.min
    if ([int]$s.revisions -gt 0) { $txt += "  ↻$($s.revisions)" }
    [void]$o.Append("<text x='$(N $vx)' y='$($y + 16)' class='val'>$(Esc $txt)</text>")
    $i++
  }
  [void]$o.Append('</svg>')
  return $o.ToString()
}

# --- Biểu đồ: timeline (Gantt) stage theo lịch -------------------------------
function Get-TimelineSvg {
  $rows = @($stages | Where-Object { $_.fromIso })
  if ($rows.Count -eq 0 -or -not $d.first) { return '' }
  $start = (Parse-Iso $d.first.Substring(0, 10)).Date
  $end = (Parse-Iso $d.last.Substring(0, 10)).Date
  $nDays = [int]($end - $start).TotalDays + 1
  $labelW = 190; $chartW = 520; $rowH = 22; $top = 30; $W = $labelW + $chartW + 10
  $Hh = $top + $rows.Count * $rowH + 10
  $dayW = $chartW / $nDays
  $o = New-Object System.Text.StringBuilder
  [void]$o.Append("<svg viewBox='0 0 $W $Hh' role='img' aria-label='Timeline các stage'>")
  # Tick: theo ngày (<= 14 ngày), theo tuần thứ Hai (<= 120 ngày), theo tháng.
  for ($k = 0; $k -lt $nDays; $k++) {
    $dt = $start.AddDays($k)
    $tick = $false; $lab = ''
    if ($nDays -le 14) { $tick = $true; $lab = $dt.ToString('dd/MM', $inv) }
    elseif ($nDays -le 120) { if ($dt.DayOfWeek -eq [DayOfWeek]::Monday) { $tick = $true; $lab = $dt.ToString('dd/MM', $inv) } }
    elseif ($dt.Day -eq 1) { $tick = $true; $lab = $dt.ToString('MM/yyyy', $inv) }
    if ($k -eq 0 -and -not $tick) { $lab = $dt.ToString('dd/MM', $inv); $tick = $true }
    if ($tick) {
      $x = $labelW + $k * $dayW
      [void]$o.Append("<line x1='$(N $x)' y1='$($top - 6)' x2='$(N $x)' y2='$($Hh - 10)' class='grid'/>")
      [void]$o.Append("<text x='$(N $x)' y='$($top - 12)' text-anchor='start' class='axis'>$lab</text>")
    }
  }
  $i = 0
  foreach ($s in $rows) {
    $y = $top + $i * $rowH
    $c = Get-Color $s.phase
    $k0 = [int]((Parse-Iso $s.fromIso) - $start).TotalDays
    $k1 = [int]((Parse-Iso $s.toIso) - $start).TotalDays + 1
    $title = Get-StageTitle $s
    [void]$o.Append("<text x='$($labelW - 8)' y='$($y + 15)' text-anchor='end' class='label'>$(Esc $title)</text>")
    [void]$o.Append("<rect x='$(N ($labelW + $k0 * $dayW))' y='$($y + 9)' width='$(N ([Math]::Max(($k1 - $k0) * $dayW, 2)))' height='4' fill='$c' opacity='0.25' rx='2'><title>$(Esc $s.from) – $(Esc $s.to)</title></rect>")
    foreach ($ad in (Arr $s.activeDays)) {
      $k = [int]((Parse-Iso ([string]$ad)) - $start).TotalDays
      [void]$o.Append("<rect x='$(N ($labelW + $k * $dayW + 0.5))' y='$($y + 4)' width='$(N ([Math]::Max($dayW - 1, 2)))' height='14' fill='$c' rx='1.5'><title>$(Esc ((Parse-Iso ([string]$ad)).ToString('dd/MM/yyyy', $inv)))</title></rect>")
    }
    $i++
  }
  [void]$o.Append('</svg>')
  return $o.ToString()
}

# --- Biểu đồ: cột theo ngày + đường lũy kế ------------------------------------
function Get-DailySvg {
  $rows = @($days)
  if ($rows.Count -eq 0) { return '' }
  $W = 720; $Hh = 270; $L = 44; $R = 50; $T = 16; $B = 52
  $cw = $W - $L - $R; $ch = $Hh - $T - $B
  $max = 0.0; $cum = 0.0
  foreach ($row in $rows) { if ([double]$row.min -gt $max) { $max = [double]$row.min }; $cum += [double]$row.min }
  $maxH = [Math]::Max($max / 60, 0.1); $step = Get-NiceStep $maxH 5; $axisMax = [Math]::Ceiling($maxH / $step) * $step
  $cumH = [Math]::Max($cum / 60, 0.1); $cstep = Get-NiceStep $cumH 5; $cumMax = [Math]::Ceiling($cumH / $cstep) * $cstep
  $n = $rows.Count; $slot = $cw / $n; $bw = [Math]::Min($slot * 0.7, 28)
  $o = New-Object System.Text.StringBuilder
  [void]$o.Append("<svg viewBox='0 0 $W $Hh' role='img' aria-label='Thời gian làm việc theo ngày'>")
  for ($v = 0.0; $v -le $axisMax + 1e-9; $v += $step) {
    $y = $T + $ch - $v / $axisMax * $ch
    [void]$o.Append("<line x1='$L' y1='$(N $y)' x2='$($W - $R)' y2='$(N $y)' class='grid'/>")
    [void]$o.Append("<text x='$($L - 6)' y='$(N ($y + 4))' text-anchor='end' class='axis'>$(N $v)h</text>")
  }
  for ($v = 0.0; $v -le $cumMax + 1e-9; $v += $cstep) {
    $y = $T + $ch - $v / $cumMax * $ch
    [void]$o.Append("<text x='$($W - $R + 6)' y='$(N ($y + 4))' class='axis cum'>$(N $v)h</text>")
  }
  $labelEvery = [Math]::Max(1, [int][Math]::Ceiling($n / 30))
  $pts = New-Object System.Collections.Generic.List[string]
  $run = 0.0; $i = 0
  foreach ($row in $rows) {
    $cx = $L + ($i + 0.5) * $slot
    $hH = [double]$row.humanMin / 60 / $axisMax * $ch
    $aH = ([double]$row.min - [double]$row.humanMin) / 60 / $axisMax * $ch
    $base = $T + $ch
    $dt = Parse-Iso $row.date
    $tip = "$($dt.ToString('dd/MM/yyyy', $inv)): $(Fmt-Min $row.min) (có người $(Fmt-Min $row.humanMin))"
    [void]$o.Append("<rect x='$(N ($cx - $bw / 2))' y='$(N ($base - $hH))' width='$(N $bw)' height='$(N $hH)' class='bar-h'><title>$(Esc $tip)</title></rect>")
    if ($aH -gt 0.1) { [void]$o.Append("<rect x='$(N ($cx - $bw / 2))' y='$(N ($base - $hH - $aH))' width='$(N $bw)' height='$(N $aH)' class='bar-a'><title>$(Esc $tip)</title></rect>") }
    if ($i % $labelEvery -eq 0) {
      [void]$o.Append("<text transform='translate($(N ($cx + 3)) $($base + 10)) rotate(-50)' text-anchor='end' class='axis'>$($dt.ToString('dd/MM', $inv))</text>")
    }
    $run += [double]$row.min
    $pts.Add("$(N $cx),$(N ($T + $ch - $run / 60 / $cumMax * $ch))")
    $i++
  }
  [void]$o.Append("<polyline points='$([string]::Join(' ', $pts.ToArray()))' class='cum-line'/>")
  foreach ($p in $pts) { $xy = $p -split ','; [void]$o.Append("<circle cx='$($xy[0])' cy='$($xy[1])' r='2.4' class='cum-dot'/>") }
  [void]$o.Append("<line x1='$L' y1='$($T + $ch)' x2='$($W - $R)' y2='$($T + $ch)' class='axis-line'/>")
  [void]$o.Append('</svg>')
  return $o.ToString()
}

# --- HTML -------------------------------------------------------------------
$css = @'
:root { --ink:#111827; --muted:#6b7280; --line:#e5e7eb; --bg:#f3f4f6; --card:#fff; --accent:#0f766e; }
* { box-sizing: border-box; }
html { -webkit-print-color-adjust: exact; print-color-adjust: exact; }
body { margin:0; background:var(--bg); color:var(--ink); font: 13px/1.45 "Segoe UI", "Helvetica Neue", Arial, sans-serif; }
.page { max-width: 1060px; margin: 0 auto; padding: 24px; }
header.top { display:flex; justify-content:space-between; align-items:flex-end; gap:16px; border-bottom:3px solid var(--accent); padding-bottom:10px; margin-bottom:16px; }
header.top h1 { margin:0; font-size:22px; }
header.top .sub { color:var(--muted); }
header.top .meta { text-align:right; color:var(--muted); font-size:12px; }
.card { background:var(--card); border:1px solid var(--line); border-radius:10px; padding:14px 16px; margin-bottom:14px; break-inside: avoid; page-break-inside: avoid; }
.card h2 { margin:0 0 10px; font-size:15px; }
.card h2 small { font-weight:400; color:var(--muted); font-size:12px; margin-left:6px; }
.kpis { display:grid; grid-template-columns: repeat(3, 1fr); gap:10px; margin-bottom:14px; }
.kpi { background:var(--card); border:1px solid var(--line); border-radius:10px; padding:12px 14px; border-left:4px solid var(--accent); }
.kpi .k { color:var(--muted); font-size:12px; }
.kpi .v { font-size:22px; font-weight:700; margin-top:2px; }
.kpi .s { color:var(--muted); font-size:11.5px; }
.summary ul { margin:0; padding-left:18px; }
.summary li { margin:3px 0; }
.summary li.sub { margin-left:16px; list-style: circle; }
.summary p { margin:4px 0; }
.card.flow { break-inside: auto; page-break-inside: auto; }
.card h3 { font-size:13.5px; margin:12px 0 6px; color:var(--accent); }
.card h3:first-of-type { margin-top:2px; }
.muted-u { color:var(--muted); font-size:10.5px; }
code { background:#f1f5f9; padding:0 3px; border-radius:3px; font-size:12px; }
.status { display:grid; grid-template-columns: repeat(4, 1fr); gap:8px; }
.status div .k { color:var(--muted); font-size:11.5px; }
.status div .v { font-weight:600; }
.progress { height:10px; background:#e5e7eb; border-radius:5px; overflow:hidden; margin-top:10px; }
.progress span { display:block; height:100%; background:var(--accent); }
.row { display:flex; gap:18px; align-items:center; }
.donut { width:200px; height:200px; flex: 0 0 200px; }
.donut-big { font-size:18px; font-weight:700; fill:var(--ink); }
.muted-s { font-size:11px; fill:var(--muted); }
table { width:100%; border-collapse:collapse; font-size:12px; }
th, td { text-align:left; padding:5px 6px; border-bottom:1px solid var(--line); vertical-align:top; }
th { background:#f9fafb; color:#374151; font-weight:600; }
td.num, th.num { text-align:right; white-space:nowrap; } td.nw { white-space:nowrap; }
tr { break-inside: avoid; page-break-inside: avoid; }
.dot { display:inline-block; width:10px; height:10px; border-radius:2px; margin-right:6px; vertical-align:-1px; }
.badge { display:inline-block; white-space:nowrap; padding:1px 7px; border-radius:9px; font-size:11px; background:#e5e7eb; }
.badge.done { background:#d1fae5; color:#065f46; } .badge.doing { background:#dbeafe; color:#1e40af; } .badge.skip { background:#f3f4f6; color:#6b7280; }
.legend { display:flex; gap:16px; flex-wrap:wrap; color:var(--muted); font-size:11.5px; margin-top:6px; }
.legend i { display:inline-block; width:12px; height:10px; margin-right:5px; vertical-align:-1px; border-radius:2px; }
svg { width:100%; height:auto; display:block; }
svg text { font-family: inherit; }
svg .grid { stroke:#eef0f3; stroke-width:1; }
svg .axis { font-size:10px; fill:var(--muted); }
svg .axis.cum { fill:#c2410c; }
svg .axis-line { stroke:#9ca3af; }
svg .label { font-size:11px; fill:var(--ink); }
svg .label.skipped { fill:var(--muted); font-style:italic; }
svg .val { font-size:10.5px; fill:#374151; }
svg .bar-h { fill:var(--accent); }
svg .bar-a { fill:var(--accent); opacity:.35; }
svg .cum-line { fill:none; stroke:#ea580c; stroke-width:1.8; }
svg .cum-dot { fill:#ea580c; }
.results { display:grid; grid-template-columns: repeat(4, 1fr); gap:8px; }
.results > div { border:1px solid var(--line); border-radius:8px; padding:8px 10px; }
.results .v { font-size:18px; font-weight:700; }
.results .k { color:var(--muted); font-size:11.5px; }
.notes { color:var(--muted); font-size:11.5px; }
.notes ul { margin:4px 0 0; padding-left:18px; }
.pb { break-before: page; page-break-before: always; }
@page { size: A4; margin: 11mm 9mm; }
@media print {
  body { background:#fff; font-size:11.5px; }
  .page { max-width:none; padding:0; }
  .card, .kpi { border-color:#d1d5db; }
}
'@

$titleIntent = $(if ($d.intent) { " · $($d.intent)" } else { '' })
W '<!DOCTYPE html><html lang="vi"><head><meta charset="utf-8">'
W "<title>Báo cáo tiến độ: $(Esc $d.project)</title><style>$css</style></head><body><div class='page'>"
W "<header class='top'><div><h1>Báo cáo tiến độ dự án</h1><div class='sub'>$(Esc $d.project)$(Esc $titleIntent) · kỳ báo cáo: $(Esc $d.period)</div></div>"
W "<div class='meta'>Lập lúc $(Esc $d.generatedAt)<br>$(Esc $d.timeZone)</div></header>"

# KPI
$firstTxt = ''; $lastTxt = ''
if ($d.first) {
  $firstTxt = [DateTime]::ParseExact($d.first, 'yyyy-MM-ddTHH:mm', $inv).ToString('dd/MM/yyyy', $inv)
  $lastTxt = [DateTime]::ParseExact($d.last, 'yyyy-MM-ddTHH:mm', $inv).ToString('dd/MM/yyyy', $inv)
}
$doneSum = 0; $totalSum = 0
foreach ($it in $intents) { $a = 0; $b = 0; if ([int]::TryParse([string]$it.completed, [ref]$a) -and [int]::TryParse([string]$it.total, [ref]$b)) { $doneSum += $a; $totalSum += $b } }
$units = 0; $bolts = 0; foreach ($r in $results) { $units += [int]$r.units; $bolts += [int]$r.bolts }
W "<section class='kpis'>"
W "<div class='kpi'><div class='k'>Tổng thời gian làm việc thực tế</div><div class='v'>$(Esc (Fmt-Min $total))</div><div class='s'>$($d.blocks) phiên làm việc</div></div>"
W "<div class='kpi'><div class='k'>Có người tương tác</div><div class='v'>$(Esc (Fmt-Min $human))</div><div class='s'>$(Pct $human $total) tổng thời gian</div></div>"
W "<div class='kpi' style='border-left-color:#5eead4'><div class='k'>AI tự chạy</div><div class='v'>$(Esc (Fmt-Min $ai))</div><div class='s'>$(Pct $ai $total) tổng thời gian</div></div>"
W "<div class='kpi'><div class='k'>Ngày có làm việc</div><div class='v'>$($d.workDays) <span style='font-size:13px;font-weight:400'>/ $($d.spanDays) ngày lịch</span></div><div class='s'>$(Esc $firstTxt) – $(Esc $lastTxt)</div></div>"
if ($totalSum -gt 0) {
  $skipSum = 0; foreach ($it in $intents) { $skipSum += @(Arr $it.skipped).Count }
  $skipTxt = $(if ($skipSum -gt 0) { ", $skipSum bỏ qua" } else { '' })
  W "<div class='kpi'><div class='k'>Stage hoàn thành</div><div class='v'>$doneSum / $totalSum</div><div class='s'>$(Pct $doneSum $totalSum) kế hoạch$skipTxt</div></div>"
} else {
  W "<div class='kpi'><div class='k'>Stage hoàn thành</div><div class='v'>—</div><div class='s'>không đọc được aidlc-state.md</div></div>"
}
W "<div class='kpi'><div class='k'>Unit xong code / Bolt xong</div><div class='v'>$units / $bolts</div><div class='s'>trong kỳ báo cáo</div></div>"
W "</section>"

# Tóm tắt
if ($SummaryFile) {
  if (-not (Wait-File $SummaryFile)) { throw "Không tìm thấy -SummaryFile: $SummaryFile" }
  W "<section class='card summary'><h2>Tóm tắt cho manager</h2><ul>"
  $plain = New-Object System.Collections.Generic.List[string]
  foreach ($line in [IO.File]::ReadAllLines((Resolve-Path $SummaryFile).Path, $utf8)) {
    if ($line -match '^\s*#') { continue }
    if ($line -match '^(\s{2,})[-*]\s+(.*)$') { W "<li class='sub'>$(Inline $Matches[2])</li>" }
    elseif ($line -match '^[-*]\s+(.*)$') { W "<li>$(Inline $Matches[1])</li>" }
    elseif ($line.Trim()) { $plain.Add($line.Trim()) }
  }
  W "</ul>"
  foreach ($p in $plain) { W "<p>$(Inline $p)</p>" }
  W "</section>"
}

# Nội dung công việc: mục tiêu intent, Unit of work, kế hoạch
function Get-UnitTable($unitList, [hashtable]$desc) {
  $o = New-Object System.Text.StringBuilder
  $hasDesc = ($desc.Count -gt 0)
  [void]$o.Append("<table><thead><tr><th>#</th><th>Unit</th>")
  if ($hasDesc) { [void]$o.Append('<th>Nội dung</th>') }
  [void]$o.Append("<th>Phụ thuộc</th><th>Tiến độ</th></tr></thead><tbody>")
  foreach ($u in $unitList) {
    $dsc = ''
    if ($desc.ContainsKey([string]$u.name)) { $dsc = $desc[[string]$u.name] } elseif ($desc.ContainsKey(([string]$u.short).ToLowerInvariant())) { $dsc = $desc[([string]$u.short).ToLowerInvariant()] }
    $dep = @(Arr $u.dependsOn)
    $depTxt = $(if ($dep.Count -gt 0) { Esc ([string]::Join(', ', $dep)) } else { '—' })
    if ($u.codeDone) { $prog = "<span class='badge done'>Code xong $(Esc $u.codeDone)</span>"; if ($u.codeLast) { $prog += "<div class='muted-u'>sửa lại lần cuối $(Esc $u.codeLast)</div>" } }
    elseif ($u.lastStage) { $prog = "<span class='badge doing'>Xong $(Esc $u.lastStage)</span>" }
    else { $prog = "<span class='badge skip'>Chưa bắt đầu</span>" }
    [void]$o.Append("<tr><td class='nw'><b>$(Esc $u.short)</b></td><td class='nw'>$(Esc $u.name)<div class='muted-u'>$(Esc $u.kind)</div></td>")
    if ($hasDesc) { [void]$o.Append("<td>$(Inline $dsc)</td>") }
    [void]$o.Append("<td>$depTxt</td><td class='nw'>$prog</td></tr>")
  }
  [void]$o.Append('</tbody></table>')
  return $o.ToString()
}
function Get-ListHtml($lines) {
  $o = New-Object System.Text.StringBuilder
  $open = $false
  foreach ($line in $lines) {
    if ($line -match '^(\s{2,})[-*]\s+(.*)$') { if (-not $open) { [void]$o.Append('<ul>'); $open = $true }; [void]$o.Append("<li class='sub'>$(Inline $Matches[2])</li>") }
    elseif ($line -match '^[-*]\s+(.*)$') { if (-not $open) { [void]$o.Append('<ul>'); $open = $true }; [void]$o.Append("<li>$(Inline $Matches[1])</li>") }
    elseif ($line.Trim()) { if ($open) { [void]$o.Append('</ul>'); $open = $false }; [void]$o.Append("<p>$(Inline $line.Trim())</p>") }
  }
  if ($open) { [void]$o.Append('</ul>') }
  return $o.ToString()
}
$allUnits = New-Object System.Collections.Generic.List[object]
foreach ($it in $intents) { foreach ($u in (Arr $it.units)) { $allUnits.Add($u) } }
$unitKeys = @{}
foreach ($u in $allUnits) { $unitKeys[[string]$u.name] = $true; $unitKeys[([string]$u.short).ToLowerInvariant()] = $true }
$unitsShown = $false
if ($ScopeFile) {
  if (-not (Wait-File $ScopeFile)) { throw "Không tìm thấy -ScopeFile: $ScopeFile" }
  $sections = New-Object System.Collections.Generic.List[object]
  $cur = [pscustomobject]@{ Title = ''; Lines = (New-Object System.Collections.Generic.List[string]) }
  $sections.Add($cur)
  foreach ($line in [IO.File]::ReadAllLines((Resolve-Path $ScopeFile).Path, $utf8)) {
    if ($line -match '^#{1,3}\s+(.*)$') {
      $cur = [pscustomobject]@{ Title = $Matches[1].Trim(); Lines = (New-Object System.Collections.Generic.List[string]) }
      $sections.Add($cur)
    } else { $cur.Lines.Add($line) }
  }
  W "<section class='card flow summary'><h2>Nội dung công việc</h2>"
  foreach ($sec in $sections) {
    if (-not $sec.Title -and -not (@($sec.Lines | Where-Object { $_.Trim() })).Count) { continue }
    # Mục Unit: các dòng "- <unit>: <mô tả>" khớp tên Unit được ghép vào bảng Unit.
    $desc = @{}; $rest = New-Object System.Collections.Generic.List[string]
    foreach ($line in $sec.Lines) {
      if ($line -match '^[-*]\s+`?([A-Za-z0-9_-]+)`?\s*[:：–-]\s+(.*)$' -and $unitKeys.ContainsKey($Matches[1].ToLowerInvariant())) { $desc[$Matches[1].ToLowerInvariant()] = $Matches[2] }
      else { $rest.Add($line) }
    }
    if ($sec.Title) { W "<h3>$(Inline $sec.Title)</h3>" }
    if ($desc.Count -gt 0) {
      W (Get-ListHtml $rest)
      W (Get-UnitTable $allUnits $desc)
      $unitsShown = $true
    } else { W (Get-ListHtml $rest) }
  }
  W "</section>"
}
if (-not $unitsShown -and $allUnits.Count -gt 0) {
  W "<section class='card flow'><h2>Unit of work<small>$($allUnits.Count) Unit</small></h2>$(Get-UnitTable $allUnits @{})</section>"
}

# Trạng thái
foreach ($it in $intents) {
  W "<section class='card'><h2>Trạng thái hiện tại<small>$(Esc $it.label)</small></h2><div class='status'>"
  W "<div><div class='k'>Scope</div><div class='v'>$(Esc $it.scope)$(if ($it.projectType) { ' (' + (Esc $it.projectType) + ')' })</div></div>"
  W "<div><div class='k'>Phase / stage hiện tại</div><div class='v'>$(Esc $it.phase) / $(Esc $it.stage)</div></div>"
  W "<div><div class='k'>Trạng thái</div><div class='v'>$(Esc $it.status)</div></div>"
  W "<div><div class='k'>Bước tiếp theo</div><div class='v'>$(Esc $it.next)</div></div>"
  W "</div>"
  $a = 0; $b = 0
  if ([int]::TryParse([string]$it.completed, [ref]$a) -and [int]::TryParse([string]$it.total, [ref]$b) -and $b -gt 0) {
    $skList = @(Arr $it.skipped)
    $skTxt = $(if ($skList.Count -gt 0) { " · $($skList.Count) bỏ qua ($(Esc ([string]::Join(', ', $skList))))" } else { '' })
    $wfTxt = $(if ($it.workflow) { " · workflow $(Esc $it.workflow)" } else { '' })
    W "<div class='progress'><span style='width:$(N ($a / $b * 100))%'></span></div><div class='notes' style='margin-top:4px'>$a / $b stage trong kế hoạch đã xong$skTxt$wfTxt</div>"
  }
  W "</section>"
}

# Phase
if ($total -gt 0) {
  W "<section class='card'><h2>Phân bổ thời gian theo phase</h2><div class='row'>$(Get-DonutSvg)<div style='flex:1'><table><thead><tr>"
  if ($d.multiIntent) { W '<th>Intent</th>' }
  W "<th>Phase</th><th>Từ – đến</th><th class='num'>Ngày làm việc</th><th class='num'>Thời gian</th><th class='num'>Có người</th><th class='num'>Tỷ lệ</th></tr></thead><tbody>"
  foreach ($p in $phases) {
    W '<tr>'
    if ($d.multiIntent) { W "<td>$(Esc $p.intent)</td>" }
    W "<td class='nw'><span class='dot' style='background:$(Get-Color $p.phase)'></span>$(Esc (Get-PhaseLabel $p.phase))</td><td class='nw'>$(Esc $p.from) – $(Esc $p.to)</td><td class='num'>$($p.days)</td><td class='num'><b>$(Esc (Fmt-Min $p.min))</b></td><td class='num'>$(Esc (Fmt-Min $p.humanMin))</td><td class='num'>$(Pct $p.min $total)</td></tr>"
  }
  W "</tbody></table></div></div></section>"

  $legendPhases = New-Object System.Collections.Generic.List[string]
  foreach ($p in $phases) { if (-not $legendPhases.Contains([string]$p.phase)) { $legendPhases.Add([string]$p.phase) } }
  $lg = ''
  foreach ($p in $legendPhases) { $lg += "<span><i style='background:$(Get-Color $p)'></i>$(Esc (Get-PhaseLabel $p))</span>" }

  W "<section class='card'><h2>Thời gian theo stage<small>đậm: có người tương tác · nhạt: AI tự chạy · ↻: số vòng sửa ở approval gate</small></h2>$(Get-StageBarsSvg)<div class='legend'>$lg</div></section>"
  W "<section class='card'><h2>Timeline các stage<small>mỗi ô là một ngày có làm việc trên stage; vạch mờ là khoảng từ ngày đầu đến ngày cuối</small></h2>$(Get-TimelineSvg)<div class='legend'>$lg</div></section>"
  W "<section class='card'><h2>Thời gian làm việc theo ngày<small>chỉ các ngày có làm việc</small></h2>$(Get-DailySvg)"
  W "<div class='legend'><span><i style='background:#0f766e'></i>Có người tương tác</span><span><i style='background:#0f766e;opacity:.35'></i>AI tự chạy</span><span><i style='background:#ea580c;height:3px;vertical-align:3px'></i>Lũy kế (trục phải)</span></div></section>"
}

# Kết quả
foreach ($r in $results) {
  W "<section class='card'><h2>Kết quả<small>$(Esc $r.intent)</small></h2><div class='results'>"
  $items = @(
    @('Stage hoàn thành (trừ khởi tạo)', $r.stagesDone), @('Lần duyệt approval gate', $r.gates), @('Vòng sửa', $r.revisions),
    @('Câu hỏi đã trả lời', $r.answered), @('Quyết định ghi nhận', $r.decisions), @('Unit xong code', $r.units),
    @('Bolt xong', $r.bolts), @('Artifact tạo mới', $r.artifacts))
  foreach ($x in $items) { W "<div><div class='v'>$($x[1])</div><div class='k'>$(Esc $x[0])</div></div>" }
  W "</div></section>"
}

# Bảng chi tiết
if ($total -gt 0) {
  W "<section class='card pb'><h2>Chi tiết theo stage</h2><table><thead><tr>"
  if ($d.multiIntent) { W '<th>Intent</th>' }
  W "<th>Phase</th><th>Stage</th><th>Trạng thái</th><th>Từ – đến</th><th class='num'>Ngày</th><th class='num'>Thời gian</th><th class='num'>Có người</th><th class='num'>Tỷ lệ</th><th class='num'>Vòng sửa</th></tr></thead><tbody>"
  foreach ($s in $stages) {
    $bc = switch ($s.status) { 'Hoàn thành' { 'done' } 'Đang làm' { 'doing' } 'Bỏ qua' { 'skip' } default { '' } }
    $st = $(if ($s.status) { "<span class='badge $bc'>$(Esc $s.status)</span>" } else { '' })
    $range = $(if ($s.from) { "$(Esc $s.from) – $(Esc $s.to)" } else { '—' })
    W '<tr>'
    if ($d.multiIntent) { W "<td>$(Esc $s.intent)</td>" }
    W "<td><span class='dot' style='background:$(Get-Color $s.phase)'></span>$(Esc (Get-PhaseLabel $s.phase))</td><td>$(Esc $s.name)</td><td>$st</td><td class='nw'>$range</td><td class='num'>$($s.days)</td><td class='num'><b>$(Esc (Fmt-Min $s.min))</b></td><td class='num'>$(Esc (Fmt-Min $s.humanMin))</td><td class='num'>$(Pct $s.min $total)</td><td class='num'>$($s.revisions)</td></tr>"
  }
  W "</tbody></table></section>"

  $wdn = @('CN', 'T2', 'T3', 'T4', 'T5', 'T6', 'T7')
  W "<section class='card'><h2>Chi tiết theo ngày</h2><table><thead><tr><th>Ngày</th><th>Bắt đầu – kết thúc</th><th class='num'>Phiên</th><th class='num'>Thời gian</th><th class='num'>Có người</th><th>Stage chính</th></tr></thead><tbody>"
  foreach ($r in $days) {
    $dt = Parse-Iso $r.date
    $top = New-Object System.Collections.Generic.List[string]
    foreach ($s in @(Arr $r.stages | Select-Object -First 3)) { $top.Add("$(Esc $s.name) ($(Esc (Fmt-Min $s.min)))") }
    W "<tr><td class='nw'>$($wdn[[int]$dt.DayOfWeek]) $($dt.ToString('dd/MM/yyyy', $inv))</td><td class='nw'>$(Esc $r.start) – $(Esc $r.end)</td><td class='num'>$($r.blocks)</td><td class='num'><b>$(Esc (Fmt-Min $r.min))</b></td><td class='num'>$(Esc (Fmt-Min $r.humanMin))</td><td>$([string]::Join(', ', $top.ToArray()))</td></tr>"
  }
  W "</tbody></table></section>"
}

# Cách tính
W "<section class='card notes'><h2 style='color:var(--ink)'>Cách tính</h2><ul>"
W "<li>Chỉ tính khoảng giữa hai hoạt động liên tiếp (sự kiện audit AI-DLC, tin nhắn và lệnh tool trong phiên chat Kiro hoặc Claude Code) cách nhau không quá $($d.idleMinutes) phút. Khoảng nghỉ dài hơn (qua đêm, ngày không làm, phiên chat mở mà không dùng) bị bỏ.</li>"
W "<li>Chỉ tính trong thời gian workflow của intent (từ lúc bắt đầu đến lúc hoàn thành); việc trước khi bắt đầu và sau khi hoàn thành, kể cả lúc lập báo cáo, không được tính.</li>"
W "<li>Thời gian thuộc stage mà workflow chính đang ở lúc đó. Agent chạy song song chỉ tính một lần theo đồng hồ thực.</li>"
W "<li>&quot;Có người&quot; là phần thời gian trong vòng $($d.idleMinutes) phút trước hoặc sau một lời nhắn của người dùng; phần còn lại là AI tự chạy (chế độ autonomous, sub-agent chạy dài). Một ngày trên 12 giờ thường do AI chạy qua đêm.</li>"
W "<li>&quot;Phiên&quot; là một chuỗi hoạt động liền nhau. &quot;Vòng sửa&quot; là số lần stage bị yêu cầu sửa ở approval gate.</li>"
foreach ($n in (Arr $d.notes)) { W "<li><b>$(Esc $n)</b></li>" }
W "</ul></section>"
W "</div></body></html>"

$html = $sb.ToString()

# --- Ghi HTML ----------------------------------------------------------------
function Ensure-Dir([string]$file) {
  $dir = Split-Path -Parent $file
  if ($dir -and -not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
}
$htmlForPdf = $null
if ($HtmlFile) {
  Ensure-Dir $HtmlFile
  [IO.File]::WriteAllText($HtmlFile, $html, $utf8)
  $HtmlFile = (Resolve-Path $HtmlFile).Path
  $htmlForPdf = $HtmlFile
  Write-Output "Đã ghi dashboard HTML: $HtmlFile"
}

# --- In PDF bằng Edge/Chrome headless ----------------------------------------
if ($PdfFile) {
  if (-not $Browser) {
    $cands = @(
      "${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe",
      "$env:ProgramFiles\Microsoft\Edge\Application\msedge.exe",
      "$env:ProgramFiles\Google\Chrome\Application\chrome.exe",
      "$env:LOCALAPPDATA\Google\Chrome\Application\chrome.exe",
      '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome',
      '/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge'
    )
    foreach ($c in $cands) { if ($c -and (Test-Path $c)) { $Browser = $c; break } }
    if (-not $Browser) {
      foreach ($n in @('msedge', 'microsoft-edge', 'google-chrome', 'chrome', 'chromium', 'chromium-browser')) {
        $cmd = Get-Command $n -ErrorAction SilentlyContinue
        if ($cmd) { $Browser = $cmd.Source; break }
      }
    }
  }
  if (-not $Browser) { throw 'Không tìm thấy Microsoft Edge hoặc Google Chrome để in PDF. Truyền -Browser <đường dẫn> hoặc mở file HTML rồi in ra PDF bằng tay.' }

  $tmpHtml = $null
  if (-not $htmlForPdf) {
    $tmpHtml = Join-Path ([IO.Path]::GetTempPath()) ("work-report-" + [Guid]::NewGuid().ToString('N') + '.html')
    [IO.File]::WriteAllText($tmpHtml, $html, $utf8)
    $htmlForPdf = $tmpHtml
  }
  Ensure-Dir $PdfFile
  $pdfFull = [IO.Path]::GetFullPath($PdfFile)
  if (Test-Path $pdfFull) { Remove-Item $pdfFull -Force }
  $browserProfile = Join-Path ([IO.Path]::GetTempPath()) ("work-report-browser-" + [Guid]::NewGuid().ToString('N'))
  $uri = ([Uri]$htmlForPdf).AbsoluteUri
  $argList = @('--headless=new', '--disable-gpu', '--no-first-run', '--no-default-browser-check', '--disable-extensions',
    "--user-data-dir=`"$browserProfile`"", '--no-pdf-header-footer', '--print-to-pdf-no-header', "--print-to-pdf=`"$pdfFull`"", "`"$uri`"")
  try {
    # Chạy trình duyệt tách khỏi console hiện tại (không kế thừa stdin/stdout), để
    # tiến trình con của nó không giữ terminal của người gọi.
    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = $Browser
    $psi.Arguments = ($argList -join ' ')
    $psi.UseShellExecute = $false
    $psi.CreateNoWindow = $true
    $psi.RedirectStandardInput = $true
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true
    $proc = [System.Diagnostics.Process]::Start($psi)
    $proc.StandardInput.Close()
    $errTask = $proc.StandardError.ReadToEndAsync()
    $outTask = $proc.StandardOutput.ReadToEndAsync()
    if (-not $proc.WaitForExit(180000)) { try { $proc.Kill() } catch { }; throw 'Trình duyệt in PDF quá 3 phút, đã dừng.' }
    [void]$outTask.Wait(5000); [void]$errTask.Wait(5000)
    for ($k = 0; $k -lt 20 -and -not (Test-Path $pdfFull); $k++) { Start-Sleep -Milliseconds 250 }
    if (-not (Test-Path $pdfFull) -or (Get-Item $pdfFull).Length -eq 0) { throw "Trình duyệt không tạo được PDF ($Browser)." }
    Write-Output "Đã ghi PDF: $pdfFull"
  } finally {
    # Dọn tiến trình con còn sót của đúng lần in này (nhận ra qua thư mục profile tạm).
    if ($env:OS -eq 'Windows_NT') {
      try {
        $left = @(Get-CimInstance Win32_Process -Filter "Name='msedge.exe' OR Name='chrome.exe'" -ErrorAction Stop |
          Where-Object { $_.CommandLine -and $_.CommandLine.Contains($browserProfile) })
        foreach ($lp in $left) { Stop-Process -Id $lp.ProcessId -Force -ErrorAction SilentlyContinue }
        if ($left.Count -gt 0) { Start-Sleep -Milliseconds 500 }
      } catch { }
    }
    if ($tmpHtml -and (Test-Path $tmpHtml)) { Remove-Item $tmpHtml -Force -ErrorAction SilentlyContinue }
    if (Test-Path $browserProfile) { Remove-Item $browserProfile -Recurse -Force -ErrorAction SilentlyContinue }
  }
}
