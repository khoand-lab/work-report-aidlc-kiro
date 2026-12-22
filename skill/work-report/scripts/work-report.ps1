<#
.SYNOPSIS
  Báo cáo tiến độ và thời gian làm việc thực tế của một project AI-DLC, theo phase, stage và ngày.

.DESCRIPTION
  Nguồn dữ liệu (chỉ đọc):
    1. Audit log AI-DLC của mọi intent (aidlc/spaces/<space>/intents/<intent>/audit/*.md).
    2. Lịch sử phiên Kiro của project (~/.kiro/sessions/<hash>/<sess>/messages.jsonl và
       sub-executions/*.jsonl): mỗi dòng (tin nhắn, tool call, kết quả tool) có timestamp.
    3. Lịch sử phiên Claude Code của project (~/.claude/projects/<đường-dẫn-mã-hóa>/*.jsonl
       và <sess>/subagents/*.jsonl), cùng cách đọc như phiên Kiro.
    4. aidlc-state.md của từng intent: trạng thái hiện tại.

  Cách tính thời gian làm việc thực tế:
    - Mọi timestamp hoạt động (sự kiện audit + dòng phiên Kiro/Claude Code) được xếp theo thời gian.
    - Hai hoạt động liên tiếp cách nhau không quá -IdleMinutes thì khoảng giữa chúng được
      tính là thời gian làm việc. Khoảng lớn hơn bị bỏ: nghỉ, qua đêm, ngày không làm, hoặc
      phiên chat mở nhưng không dùng.
    - Một chuỗi hoạt động liền nhau là một "phiên làm việc": bắt đầu ở hoạt động đầu, kết
      thúc ở hoạt động cuối của chuỗi.
    - Mỗi khoảng thời gian gán cho intent và stage của sự kiện audit gần nhất trước nó có
      ghi stage. Sau WORKFLOW_COMPLETED (và trước workflow đầu tiên) là "(ngoài workflow)".
    - Agent chạy song song chỉ tính một lần theo đồng hồ thực.
    - Khoảng qua nửa đêm được tách cho từng ngày theo múi giờ -TimeZone.

.PARAMETER ProjectRoot
  Thư mục gốc project. Mặc định là thư mục hiện tại.

.PARAMETER Intent
  Chỉ báo cáo một intent (tên thư mục intent, vd. 261005-room-booking).

.PARAMETER From
  Ngày bắt đầu kỳ báo cáo (yyyy-MM-dd, theo -TimeZone, tính cả ngày đó).

.PARAMETER To
  Ngày kết thúc kỳ báo cáo (yyyy-MM-dd, theo -TimeZone, tính cả ngày đó).

.PARAMETER IdleMinutes
  Khoảng nghỉ tối đa giữa hai hoạt động vẫn tính là đang làm. Mặc định 30.

.PARAMETER TimeZone
  Múi giờ hiển thị và chia ngày. Mặc định múi giờ của máy. Nhận ID Windows
  (vd. "SE Asia Standard Time") hoặc IANA phổ biến (vd. "Asia/Ho_Chi_Minh").

.PARAMETER SessionsDir
  Thư mục lịch sử phiên Kiro. Mặc định ~/.kiro/sessions.

.PARAMETER NoKiroSessions
  Không đọc lịch sử phiên Kiro.

.PARAMETER ClaudeProjectsDir
  Thư mục lịch sử phiên Claude Code. Mặc định ~/.claude/projects.

.PARAMETER NoClaudeSessions
  Không đọc lịch sử phiên Claude Code. Dùng cùng -NoKiroSessions để chỉ dựa vào audit log.

.PARAMETER OutFile
  Ghi báo cáo Markdown ra file (UTF-8), ngoài việc in ra màn hình.

.PARAMETER DataFile
  Ghi số liệu đã tính ra file JSON (UTF-8) để render-dashboard.ps1 dựng dashboard HTML/PDF.

.EXAMPLE
  powershell -NoProfile -ExecutionPolicy Bypass -File work-report.ps1 -ProjectRoot "D:\projects\my-app"

.EXAMPLE
  powershell -NoProfile -ExecutionPolicy Bypass -File work-report.ps1 -From 2026-11-01 -To 2026-11-30 -OutFile "D:\reports\nov.md"
#>
[CmdletBinding()]
param(
  [string]$ProjectRoot = (Get-Location).Path,
  [string]$Intent,
  [string]$From,
  [string]$To,
  [int]$IdleMinutes = 30,
  [string]$TimeZone,
  [string]$SessionsDir,
  [switch]$NoKiroSessions,
  [string]$ClaudeProjectsDir,
  [switch]$NoClaudeSessions,
  [string]$OutFile,
  [string]$DataFile
)

$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch { }
$utf8 = New-Object System.Text.UTF8Encoding($false)
$inv = [System.Globalization.CultureInfo]::InvariantCulture
$utcStyle = [System.Globalization.DateTimeStyles]::AdjustToUniversal -bor [System.Globalization.DateTimeStyles]::AssumeUniversal
$OUTSIDE = '(ngoài workflow)'
$PHASE_ORDER = @('initialization', 'ideation', 'inception', 'construction', 'operation', $OUTSIDE)

if ($IdleMinutes -lt 1) { throw '-IdleMinutes phải lớn hơn 0.' }
$userHome = [Environment]::GetFolderPath('UserProfile')
if (-not $userHome) { $userHome = $HOME }
if (-not $SessionsDir) { $SessionsDir = Join-Path (Join-Path $userHome '.kiro') 'sessions' }
if (-not $ClaudeProjectsDir) {
  $cfg = $env:CLAUDE_CONFIG_DIR
  if (-not $cfg) { $cfg = Join-Path $userHome '.claude' }
  $ClaudeProjectsDir = Join-Path $cfg 'projects'
}
if (-not (Test-Path $ProjectRoot)) { throw "Không tìm thấy project: $ProjectRoot" }
$ProjectRoot = (Resolve-Path $ProjectRoot).Path.TrimEnd('\', '/')

function Read-Text([string]$path) { return [IO.File]::ReadAllText($path, $utf8) }
function ConvertTo-UtcTicks([string]$s) { return [DateTime]::Parse($s, $inv, $utcStyle).Ticks }
function ConvertTo-NormalPath([string]$p) { return $p.Replace('\', '/').TrimEnd('/').ToLowerInvariant() }

# --- Múi giờ ----------------------------------------------------------------
$ianaToWindows = @{
  'asia/ho_chi_minh' = 'SE Asia Standard Time'; 'asia/saigon' = 'SE Asia Standard Time'
  'asia/bangkok' = 'SE Asia Standard Time'; 'asia/jakarta' = 'SE Asia Standard Time'
  'asia/singapore' = 'Singapore Standard Time'; 'asia/tokyo' = 'Tokyo Standard Time'
  'asia/seoul' = 'Korea Standard Time'; 'asia/shanghai' = 'China Standard Time'
  'europe/london' = 'GMT Standard Time'; 'europe/berlin' = 'W. Europe Standard Time'
  'america/new_york' = 'Eastern Standard Time'; 'america/los_angeles' = 'Pacific Standard Time'
  'utc' = 'UTC'; 'etc/utc' = 'UTC'
}
if ($TimeZone) {
  try { $tz = [TimeZoneInfo]::FindSystemTimeZoneById($TimeZone) }
  catch {
    $alt = $ianaToWindows[$TimeZone.ToLowerInvariant()]
    if (-not $alt) { throw "Không nhận ra múi giờ '$TimeZone'. Dùng ID Windows, vd. 'SE Asia Standard Time'." }
    $tz = [TimeZoneInfo]::FindSystemTimeZoneById($alt)
  }
} else { $tz = [TimeZoneInfo]::Local }

function Get-Local([long]$utcTicks) {
  return [TimeZoneInfo]::ConvertTimeFromUtc((New-Object DateTime($utcTicks, [DateTimeKind]::Utc)), $tz)
}
function Get-UtcTicksOfLocal([DateTime]$local) {
  $u = New-Object DateTime($local.Ticks, [DateTimeKind]::Unspecified)
  return [TimeZoneInfo]::ConvertTimeToUtc($u, $tz).Ticks
}
function Format-Date([long]$utcTicks) { return (Get-Local $utcTicks).ToString('dd/MM/yyyy', $inv) }
function Format-Time([long]$utcTicks) { return (Get-Local $utcTicks).ToString('HH:mm', $inv) }
function Format-Dur([long]$ticks) {
  $min = [long][Math]::Round($ticks / 600000000.0)
  $h = [long][Math]::Floor($min / 60); $m = $min % 60
  if ($h -eq 0) { return "{0}m" -f $m }
  return "{0}h {1:00}m" -f $h, $m
}
function Get-Pct([double]$x, [double]$of) {
  if ($of -le 0) { return '0.0%' }
  return ($x / $of * 100).ToString('0.0', $inv) + '%'
}

# --- Kỳ báo cáo -------------------------------------------------------------
$clipStart = [long]::MinValue; $clipEnd = [long]::MaxValue
if ($From) {
  try { $d = [DateTime]::ParseExact($From, 'yyyy-MM-dd', $inv) } catch { throw "-From phải có dạng yyyy-MM-dd: $From" }
  $clipStart = Get-UtcTicksOfLocal $d.Date
}
if ($To) {
  try { $d = [DateTime]::ParseExact($To, 'yyyy-MM-dd', $inv) } catch { throw "-To phải có dạng yyyy-MM-dd: $To" }
  $clipEnd = Get-UtcTicksOfLocal $d.Date.AddDays(1)
}
if ($clipStart -ge $clipEnd) { throw '-From phải trước hoặc bằng -To.' }

# --- Stage -> phase, tên hiển thị, thứ tự ------------------------------------
$phaseOf = @{}; $nameOf = @{}
$defaultStages = @{
  initialization = 'workspace-scaffold workspace-detection state-init'
  ideation       = 'intent-capture market-research feasibility scope-definition team-formation rough-mockups approval-handoff'
  inception      = 'reverse-engineering practices-discovery requirements-analysis user-stories refined-mockups domain-design units-generation contract-design delivery-planning'
  construction   = 'functional-design nfr-requirements nfr-design infrastructure-design code-generation build-and-test ci-pipeline'
  operation      = 'deployment-pipeline environment-provisioning deployment-execution observability-setup incident-response performance-validation feedback-optimization'
}
foreach ($ph in $defaultStages.Keys) { foreach ($s in ($defaultStages[$ph] -split ' ')) { $phaseOf[$s] = $ph } }
foreach ($h in @('.kiro', '.claude', '.aidlc', '.codex', '.cursor')) {
  $gp = Join-Path $ProjectRoot (Join-Path $h 'tools/data/stage-graph.json')
  if (-not (Test-Path $gp)) { continue }
  try {
    # Gán vào biến trước: Windows PowerShell 5.1 trả mảng JSON thành một đối tượng duy nhất.
    $graph = ConvertFrom-Json (Read-Text $gp)
    foreach ($s in $graph) {
      if ($s.slug -and $s.phase) { $phaseOf[[string]$s.slug] = [string]$s.phase }
      if ($s.slug -and $s.name) { $nameOf[[string]$s.slug] = [string]$s.name }
    }
  } catch { Write-Warning "Bỏ qua $gp vì không đọc được: $($_.Exception.Message)" }
  break
}
function Get-StageName([string]$slug) {
  if ($nameOf.ContainsKey($slug)) { return $nameOf[$slug] }
  return $slug
}
function Get-Phase([string]$slug) {
  if ($phaseOf.ContainsKey($slug)) { return $phaseOf[$slug] }
  return $OUTSIDE
}

# --- Đọc audit ---------------------------------------------------------------
$allEvents = New-Object System.Collections.Generic.List[object]
$intentInfo = [ordered]@{}
$seen = New-Object 'System.Collections.Generic.HashSet[string]'
$spacesDir = Join-Path $ProjectRoot 'aidlc/spaces'
$seq = 0
function Get-Field([string]$block, [string]$name) {
  $m = [regex]::Match($block, '\*\*' + [regex]::Escape($name) + '\*\*:[ \t]*([^\r\n]*)')
  if ($m.Success) { return $m.Groups[1].Value.Trim() }
  return ''
}
if (Test-Path $spacesDir) {
  foreach ($sp in (Get-ChildItem $spacesDir -Directory)) {
    $intentsDir = Join-Path $sp.FullName 'intents'
    if (-not (Test-Path $intentsDir)) { continue }
    foreach ($rec in (Get-ChildItem $intentsDir -Directory)) {
      if ($rec.Name.StartsWith('.')) { continue }
      $label = $(if ($sp.Name -eq 'default') { $rec.Name } else { "$($sp.Name)/$($rec.Name)" })
      $files = @()
      $ad = Join-Path $rec.FullName 'audit'
      if (Test-Path $ad) { $files += @(Get-ChildItem $ad -Filter '*.md' -File | Select-Object -ExpandProperty FullName) }
      $legacy = Join-Path $rec.FullName 'audit.md'
      if (Test-Path $legacy) { $files += $legacy }
      if ($files.Count -eq 0) { continue }
      $intentInfo[$label] = [pscustomobject]@{ Label = $label; Dir = $rec.FullName }
      foreach ($f in $files) {
        foreach ($block in [regex]::Split((Read-Text $f), '\r?\n---\r?\n')) {
          $ts = Get-Field $block 'Timestamp'
          $ev = Get-Field $block 'Event'
          if (-not $ts -or -not $ev) { continue }
          try { $ticks = ConvertTo-UtcTicks $ts } catch { continue }
          $stage = ''
          foreach ($fld in @('Stage', 'Stage slug')) {
            $v = (Get-Field $block $fld).Trim('`')
            if ($v -and $phaseOf.ContainsKey($v)) { $stage = $v; break }
          }
          if (-not $stage) {
            $c = Get-Field $block 'Context'
            if ($c) {
              foreach ($tok in ($c -split '\s*>\s*')) {
                if ($phaseOf.ContainsKey($tok.Trim())) { $stage = $tok.Trim(); break }
              }
            }
          }
          $unit = Get-Field $block 'Unit'
          $file = Get-Field $block 'File'
          # Shard gộp từ worktree có thể chép lại cùng một sự kiện: bỏ bản trùng.
          $key = "$label|$ts|$ev|$stage|$unit|$file|" + (Get-Field $block 'Session') + '|' + (Get-Field $block 'Message Id')
          if (-not $seen.Add($key)) { continue }
          $allEvents.Add([pscustomobject]@{
            Ticks = $ticks; Seq = $seq; Intent = $label; Event = $ev; Stage = $stage; Unit = $unit; File = $file
            Single = ((Get-Field $block 'Workflow') -like 'single-stage*'); Origin = (Get-Field $block 'Origin'); Bolt = (Get-Field $block 'Bolt slug')
          })
          $seq++
        }
      }
    }
  }
}
if ($allEvents.Count -eq 0) {
  Write-Output "Không thấy audit log AI-DLC trong $ProjectRoot (aidlc/spaces/*/intents/*/audit). Skill này chỉ dùng cho project AI-DLC."
  return
}
if ($Intent) {
  $match = @($intentInfo.Keys | Where-Object { $_ -eq $Intent -or ($_ -split '/')[-1] -eq $Intent })
  if ($match.Count -eq 0) { throw "Không có intent '$Intent'. Các intent tìm thấy: $([string]::Join(', ', @($intentInfo.Keys)))" }
  $Intent = $match[0]
}
$allEvents = @($allEvents | Sort-Object Ticks, Seq)

# Mốc ngữ cảnh: stage hiện hành của workflow chính. STAGE_STARTED (trừ lượt chạy lẻ
# --single) chuyển con trỏ; WORKFLOW_COMPLETED chuyển sang ngoài workflow. Khi có nhiều
# intent, intent hiện hành là intent của sự kiện audit gần nhất.
$ctxTicks = New-Object System.Collections.Generic.List[long]
$ctxIntent = New-Object System.Collections.Generic.List[string]
$ctxStage = New-Object System.Collections.Generic.List[string]
$pointer = @{}; $curIntent = $null; $lastKey = $null
foreach ($e in $allEvents) {
  if ($e.Event -eq 'STAGE_STARTED' -and $e.Stage -and -not $e.Single) { $pointer[$e.Intent] = $e.Stage }
  elseif ($e.Event -eq 'WORKFLOW_COMPLETED') { $pointer[$e.Intent] = $OUTSIDE }
  $curIntent = $e.Intent
  $stage = $(if ($pointer.ContainsKey($curIntent)) { $pointer[$curIntent] } else { $OUTSIDE })
  $lab = $(if ($stage -eq $OUTSIDE) { '' } else { $curIntent })
  $key = "$lab`t$stage"
  if ($key -ne $lastKey) { $ctxTicks.Add($e.Ticks); $ctxIntent.Add($lab); $ctxStage.Add($stage); $lastKey = $key }
}

# --- Hoạt động: audit + phiên Kiro + phiên Claude Code ------------------------
# Mốc có người: lời nhắn người dùng gõ (HUMAN_TURN không phải do host tự sinh, và
# tin nhắn "user" trong messages.jsonl chính của phiên Kiro).
$activity = New-Object System.Collections.Generic.List[long]
$humanList = New-Object System.Collections.Generic.List[long]
foreach ($e in $allEvents) {
  $activity.Add($e.Ticks)
  if ($e.Event -eq 'HUMAN_TURN' -and $e.Origin -ne 'host') { $humanList.Add($e.Ticks) }
}
$kiroSessions = 0; $kiroFirst = [long]::MaxValue
if (-not $NoKiroSessions -and (Test-Path $SessionsDir)) {
  $rootNorm = ConvertTo-NormalPath $ProjectRoot
  foreach ($hashDir in (Get-ChildItem $SessionsDir -Directory -ErrorAction SilentlyContinue)) {
    foreach ($dir in (Get-ChildItem $hashDir.FullName -Directory -ErrorAction SilentlyContinue)) {
      $sj = Join-Path $dir.FullName 'session.json'
      if (-not (Test-Path $sj)) { continue }
      try { $session = ConvertFrom-Json (Read-Text $sj) } catch { continue }
      $belongs = $false
      foreach ($p in (@($session.workspacePaths) + @($session.rootPaths))) {
        if (-not $p) { continue }
        $pn = ConvertTo-NormalPath ([string]$p)
        if ($pn -eq $rootNorm -or $pn.StartsWith($rootNorm + '/')) { $belongs = $true; break }
      }
      if (-not $belongs) { continue }
      $kiroSessions++
      $files = @()
      $main = Join-Path $dir.FullName 'messages.jsonl'
      if (Test-Path $main) { $files += $main }
      $subDir = Join-Path $dir.FullName 'sub-executions'
      if (Test-Path $subDir) { $files += @(Get-ChildItem $subDir -Filter '*.jsonl' -File | Select-Object -ExpandProperty FullName) }
      foreach ($file in $files) {
        $isMain = ($file -eq $main)
        foreach ($line in [IO.File]::ReadLines($file, $utf8)) {
          $i = $line.IndexOf('"timestamp":"')
          if ($i -lt 0 -or $i -gt 200) { continue }
          $j = $line.IndexOf('"', $i + 13)
          if ($j -lt 0) { continue }
          # session_metadata là số liệu nền (credit, context), không phải thao tác làm việc.
          $head = $line.Substring(0, [Math]::Min($line.Length, $j + 60))
          if ($head.Contains('"type":"session_metadata"')) { continue }
          try { $t = ConvertTo-UtcTicks $line.Substring($i + 13, $j - $i - 13) } catch { continue }
          $activity.Add($t)
          if ($isMain -and $head.Contains('"payload":{"type":"user"')) { $humanList.Add($t) }
          if ($t -lt $kiroFirst) { $kiroFirst = $t }
        }
      }
    }
  }
}

# Phiên Claude Code: ~/.claude/projects/<cwd mã hóa>/<sess>.jsonl và <sess>/subagents/*.jsonl.
# Thư mục được gán cho project theo trường "cwd" ghi trong dòng phiên (nằm trong ProjectRoot,
# kể cả worktree con), không chỉ theo tên thư mục, để không lẫn project có tên gần giống.
$claudeSessions = 0; $claudeFirst = [long]::MaxValue
$ccTsRe = [regex]'"uuid":"[0-9a-fA-F-]{36}","timestamp":"([^"]+)"'
$ccTsAnyRe = [regex]'"timestamp":"(\d{4}-\d\d-\d\dT[0-9:.]+Z?)"'
$ccCwdRe = [regex]'"cwd":"((?:[^"\\]|\\.)*)"'
$ccHumanRe = [regex]'"message":\{"role":"user","content":"(.{0,20})'
function Test-ClaudeDirBelongs([string]$dir, [string]$rootNorm) {
  $files = @(Get-ChildItem $dir -Filter '*.jsonl' -File -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending | Select-Object -First 3)
  foreach ($f in $files) {
    $n = 0
    foreach ($line in [IO.File]::ReadLines($f.FullName, $utf8)) {
      $n++; if ($n -gt 200) { break }
      $m = $ccCwdRe.Match($line)
      if (-not $m.Success) { continue }
      try { $cwd = [string](ConvertFrom-Json ('"' + $m.Groups[1].Value + '"')) } catch { break }
      $cn = ConvertTo-NormalPath $cwd
      return ($cn -eq $rootNorm -or $cn.StartsWith($rootNorm + '/'))
    }
  }
  return $false
}
if (-not $NoClaudeSessions -and (Test-Path $ClaudeProjectsDir)) {
  $rootNorm = ConvertTo-NormalPath $ProjectRoot
  foreach ($pd in (Get-ChildItem $ClaudeProjectsDir -Directory -ErrorAction SilentlyContinue)) {
    if (-not (Test-ClaudeDirBelongs $pd.FullName $rootNorm)) { continue }
    $mains = @(Get-ChildItem $pd.FullName -Filter '*.jsonl' -File -ErrorAction SilentlyContinue)
    $claudeSessions += $mains.Count
    $files = @($mains | Select-Object -ExpandProperty FullName)
    $files += @(Get-ChildItem $pd.FullName -Recurse -Filter '*.jsonl' -File -ErrorAction SilentlyContinue |
      Where-Object { $_.DirectoryName -ne $pd.FullName } | Select-Object -ExpandProperty FullName)
    foreach ($file in $files) {
      $isMain = ([IO.Path]::GetDirectoryName($file) -eq $pd.FullName)
      foreach ($line in [IO.File]::ReadLines($file, $utf8)) {
        if (-not $line.Contains('"timestamp":"')) { continue }
        $m = $ccTsRe.Match($line)
        if (-not $m.Success) { $m = $ccTsAnyRe.Match($line) }
        if (-not $m.Success) { continue }
        try { $t = ConvertTo-UtcTicks $m.Groups[1].Value } catch { continue }
        $activity.Add($t)
        if ($t -lt $claudeFirst) { $claudeFirst = $t }
        # Lời nhắn người dùng gõ: dòng "user" của phiên chính, không phải kết quả tool hay
        # tin nhắn hệ thống tự chèn (isMeta).
        if ($isMain -and $line.Contains('"type":"user"') -and $line.Contains('"isSidechain":false') -and -not $line.Contains('"isMeta":true')) {
          # Bỏ thông báo hệ thống dạng thẻ (<task-notification>, <local-command-stdout>...);
          # giữ lệnh slash người dùng gõ (<command-message>/<command-name>).
          $cm = $ccHumanRe.Match($line)
          $sys = ($cm.Success -and $cm.Groups[1].Value.StartsWith('<') -and -not $cm.Groups[1].Value.StartsWith('<command-'))
          if (-not $sys -and ($line.Contains('"origin":{"kind":"human"') -or $cm.Success)) { $humanList.Add($t) }
        }
      }
    }
  }
}
$sessFirst = [Math]::Min($kiroFirst, $claudeFirst)
$act = $activity.ToArray()
[Array]::Sort($act)
$hum = $humanList.ToArray()
[Array]::Sort($hum)

# --- Ghép phiên làm việc và gán thời gian ------------------------------------
$idle = [long]$IdleMinutes * 600000000L
$byStage = @{}; $byPhase = @{}; $byDay = @{}
$blockIds = New-Object 'System.Collections.Generic.HashSet[int]'
$grandTotal = 0L; $grandHuman = 0L; $periodFirst = [long]::MaxValue; $periodLast = [long]::MinValue

function New-Agg {
  return [pscustomobject]@{ Ticks = 0L; Human = 0L; First = [long]::MaxValue; Last = [long]::MinValue
    Days = (New-Object 'System.Collections.Generic.HashSet[string]')
    Blocks = (New-Object 'System.Collections.Generic.HashSet[int]'); Stages = @{} }
}
function Add-Agg($x, [long]$a, [long]$b, [bool]$human, [string]$day, [int]$block, [string]$stage) {
  $len = $b - $a
  $x.Ticks += $len
  if ($human) { $x.Human += $len }
  if ($a -lt $x.First) { $x.First = $a }
  if ($b -gt $x.Last) { $x.Last = $b }
  [void]$x.Days.Add($day)
  [void]$x.Blocks.Add($block)
  if ($x.Stages.ContainsKey($stage)) { $x.Stages[$stage] += $len } else { $x.Stages[$stage] = $len }
}
function Get-Agg([hashtable]$map, [string]$key) {
  if (-not $map.ContainsKey($key)) { $map[$key] = New-Agg }
  return $map[$key]
}
function Add-Time([long]$a, [long]$b, [string]$intentLabel, [string]$stage, [int]$block, [bool]$human) {
  if ($a -lt $script:clipStart) { $a = $script:clipStart }
  if ($b -gt $script:clipEnd) { $b = $script:clipEnd }
  if ($b -le $a) { return }
  # Chỉ tính thời gian trong workflow của intent: từ WORKFLOW_STARTED đến WORKFLOW_COMPLETED.
  # Trước khi bắt đầu và sau khi hoàn thành (kể cả lúc mở project để lập báo cáo) bị bỏ.
  if ($stage -eq $OUTSIDE) { return }
  if ($Intent -and $intentLabel -ne $Intent) { return }
  $phase = Get-Phase $stage
  while ($a -lt $b) {
    $la = Get-Local $a
    $e = [Math]::Min($b, (Get-UtcTicksOfLocal $la.Date.AddDays(1)))
    $day = $la.ToString('yyyy-MM-dd', $inv)
    Add-Agg (Get-Agg $script:byStage ($intentLabel + "`t" + $stage)) $a $e $human $day $block $stage
    Add-Agg (Get-Agg $script:byPhase ($intentLabel + "`t" + $phase)) $a $e $human $day $block $stage
    Add-Agg (Get-Agg $script:byDay $day) $a $e $human $day $block $stage
    [void]$script:blockIds.Add($block)
    $script:grandTotal += ($e - $a)
    if ($human) { $script:grandHuman += ($e - $a) }
    if ($a -lt $script:periodFirst) { $script:periodFirst = $a }
    if ($e -gt $script:periodLast) { $script:periodLast = $e }
    $a = $e
  }
}

# Một khoảng [t, n] được coi là "có người" nếu nằm trong $IdleMinutes phút sau lời nhắn
# gần nhất của người dùng, hoặc trong $IdleMinutes phút trước lời nhắn kế tiếp (đang đọc,
# đang soạn trả lời). Phần còn lại là AI tự chạy.
$ci = -1; $hi = -1; $block = 0
for ($k = 0; $k -lt $act.Length - 1; $k++) {
  $t = $act[$k]; $n = $act[$k + 1]
  while (($ci + 1) -lt $ctxTicks.Count -and $ctxTicks[$ci + 1] -le $t) { $ci++ }
  while (($hi + 1) -lt $hum.Length -and $hum[$hi + 1] -le $t) { $hi++ }
  if (($n - $t) -gt $idle) { $block++; continue }
  if ($n -eq $t) { continue }
  $lab = ''; $stg = $OUTSIDE
  if ($ci -ge 0) { $lab = $ctxIntent[$ci]; $stg = $ctxStage[$ci] }
  $e1 = $t
  if ($hi -ge 0) { $e1 = [Math]::Max($t, [Math]::Min($n, $hum[$hi] + $idle)) }
  $s2 = $n
  if (($hi + 1) -lt $hum.Length) { $s2 = [Math]::Min($n, [Math]::Max($t, $hum[$hi + 1] - $idle)) }
  if ($s2 -le $e1) {
    Add-Time $t $n $lab $stg $block $true
  } else {
    Add-Time $t $e1 $lab $stg $block $true
    Add-Time $e1 $s2 $lab $stg $block $false
    Add-Time $s2 $n $lab $stg $block $true
  }
}

# --- Trạng thái và kết quả ---------------------------------------------------
function Test-InPeriod([long]$t) { return ($t -ge $clipStart -and $t -lt $clipEnd) }
$statusOf = @{}; $revisions = @{}
foreach ($e in $allEvents) {
  if (-not $e.Stage -or $e.Single) { continue }
  $key = $e.Intent + "`t" + $e.Stage
  switch ($e.Event) {
    'STAGE_STARTED'   { $statusOf[$key] = 'Đang làm' }
    'STAGE_COMPLETED' { $statusOf[$key] = 'Hoàn thành' }
    'STAGE_SKIPPED'   { $statusOf[$key] = 'Bỏ qua' }
    'STAGE_REVISING'  { if (Test-InPeriod $e.Ticks) { if ($revisions.ContainsKey($key)) { $revisions[$key]++ } else { $revisions[$key] = 1 } } }
  }
}

# Khoảng workflow của từng intent: WORKFLOW_STARTED đầu tiên đến WORKFLOW_COMPLETED cuối cùng.
# Nếu sau lần hoàn thành có stage được mở lại (STAGE_STARTED, không phải --single) thì coi là
# đang chạy.
$wfStart = @{}; $wfEnd = @{}
foreach ($e in $allEvents) {
  if ($e.Event -eq 'WORKFLOW_STARTED' -and -not $wfStart.ContainsKey($e.Intent)) { $wfStart[$e.Intent] = $e.Ticks }
  elseif ($e.Event -eq 'WORKFLOW_COMPLETED') { $wfEnd[$e.Intent] = $e.Ticks }
  elseif ($e.Event -eq 'STAGE_STARTED' -and $e.Stage -and -not $e.Single -and $wfEnd.ContainsKey($e.Intent)) { $wfEnd.Remove($e.Intent) }
}
function Format-Workflow([string]$lab) {
  if (-not $wfStart.ContainsKey($lab)) { return '' }
  $s = "từ {0} {1}" -f (Format-Date $wfStart[$lab]), (Format-Time $wfStart[$lab])
  if ($wfEnd.ContainsKey($lab)) { return $s + (" đến {0} {1} (đã hoàn thành)" -f (Format-Date $wfEnd[$lab]), (Format-Time $wfEnd[$lab])) }
  return $s + ' đến nay (đang chạy)'
}

# Danh sách Unit of work: khối YAML `units:` (name, kind, depends_on) trong các file của
# stage units-generation; đây là nguồn engine dùng để dựng thứ tự Unit.
function Read-Units([string]$dir) {
  $list = New-Object System.Collections.Generic.List[object]
  $ug = Join-Path $dir 'inception/units-generation'
  if (-not (Test-Path $ug)) { return , $list.ToArray() }
  $files = @(Get-ChildItem $ug -Filter '*.md' -File | Sort-Object { if ($_.Name -like '*dependency*') { 0 } else { 1 } }, Name)
  foreach ($f in $files) {
    foreach ($fm in [regex]::Matches((Read-Text $f.FullName), '(?s)```ya?ml[^\n]*\n(.*?)```')) {
      $body = $fm.Groups[1].Value
      if ($body -notmatch '(?m)^units:\s*$') { continue }
      $cur = $null
      foreach ($ln in ($body -split '\r?\n')) {
        if ($ln -match '^\s*#') { continue }
        if ($ln -match '^\s*-\s*name:\s*(\S+)') {
          $cur = [ordered]@{ name = $Matches[1].Trim('"', "'"); kind = ''; dependsOn = [string[]]@() }
          $list.Add($cur); continue
        }
        if (-not $cur) { continue }
        if ($ln -match '^\s*kind:\s*(\S+)') { $cur.kind = $Matches[1].Trim('"', "'") }
        elseif ($ln -match '^\s*depends_on:\s*\[(.*)\]') {
          $cur.dependsOn = [string[]]@($Matches[1] -split ',' | ForEach-Object { $_.Trim().Trim('"', "'") } | Where-Object { $_ })
        }
      }
      if ($list.Count -gt 0) { return , $list.ToArray() }
    }
  }
  return , $list.ToArray()
}
function Get-UnitShort([string]$name) {
  if ($name -match '^u(\d+)-') { return 'U' + $Matches[1] }
  return $name
}
# Tiến độ từng Unit qua các stage per-unit: stage xong gần nhất và lúc Code Generation xong.
$UNIT_STAGES = @('functional-design', 'nfr-requirements', 'nfr-design', 'infrastructure-design', 'code-generation')
# "Code xong" là lần đầu code của Unit vào main (WORKTREE_MERGED của Bolt mang tên Unit, hoặc
# UNIT_COMPLETED ở code-generation nếu không có merge); "Sửa lại lần cuối" là lần code-generation
# hoặc merge muộn nhất (vd. loop-back sửa lỗi sau Build and Test).
$unitLast = @{}; $unitCode = @{}; $unitCodeLast = @{}; $unitFirst = @{}
function Add-UnitCode([string]$k, [long]$t) {
  if (-not $script:unitCode.ContainsKey($k) -or $t -lt $script:unitCode[$k]) { $script:unitCode[$k] = $t }
  if (-not $script:unitCodeLast.ContainsKey($k) -or $t -gt $script:unitCodeLast[$k]) { $script:unitCodeLast[$k] = $t }
}
$boltToUnit = @{}
foreach ($lab in $intentInfo.Keys) {
  foreach ($u in (Read-Units $intentInfo[$lab].Dir)) {
    $boltToUnit[$lab + "`t" + $u.name] = $u.name
    if ($u.name -match '^(u\d+)-') { $boltToUnit[$lab + "`tprefix:" + $Matches[1]] = $u.name }
  }
}
foreach ($e in $allEvents) {
  if ($e.Event -eq 'WORKTREE_MERGED' -and $e.Bolt) {
    $un = $boltToUnit[$e.Intent + "`t" + $e.Bolt]
    if (-not $un -and $e.Bolt -match '^(u\d+)-') { $un = $boltToUnit[$e.Intent + "`tprefix:" + $Matches[1]] }
    if ($un) { Add-UnitCode ($e.Intent + "`t" + $un) $e.Ticks }
    continue
  }
  if (-not $e.Unit -or -not $e.Stage) { continue }
  $k = $e.Intent + "`t" + $e.Unit
  if ($e.Event -eq 'UNIT_STARTED' -and -not $unitFirst.ContainsKey($k)) { $unitFirst[$k] = $e.Ticks }
  if ($e.Event -ne 'UNIT_COMPLETED') { continue }
  $i = [Array]::IndexOf($UNIT_STAGES, $e.Stage)
  if ($i -lt 0) { continue }
  if (-not $unitLast.ContainsKey($k) -or $i -ge [Array]::IndexOf($UNIT_STAGES, $unitLast[$k])) { $unitLast[$k] = $e.Stage }
  if ($e.Stage -eq 'code-generation') { Add-UnitCode $k $e.Ticks }
}
function Get-UnitRows([string]$lab) {
  $rows = New-Object System.Collections.Generic.List[object]
  foreach ($u in (Read-Units $intentInfo[$lab].Dir)) {
    $k = $lab + "`t" + $u.name
    $rows.Add([ordered]@{
      name = $u.name; short = (Get-UnitShort $u.name); kind = $u.kind
      dependsOn = [string[]]@($u.dependsOn | ForEach-Object { Get-UnitShort $_ })
      lastStage = $(if ($unitLast.ContainsKey($k)) { Get-StageName $unitLast[$k] } else { '' })
      codeDone = $(if ($unitCode.ContainsKey($k)) { Format-Date $unitCode[$k] } else { '' })
      codeLast = $(if ($unitCodeLast.ContainsKey($k) -and (Format-Date $unitCodeLast[$k]) -ne (Format-Date $unitCode[$k])) { Format-Date $unitCodeLast[$k] } else { '' })
      started = $(if ($unitFirst.ContainsKey($k)) { Format-Date $unitFirst[$k] } else { '' })
    })
  }
  return , $rows.ToArray()
}

function Read-State([string]$dir) {
  $p = Join-Path $dir 'aidlc-state.md'
  $r = @{}
  if (-not (Test-Path $p)) { return $r }
  $txt = Read-Text $p
  foreach ($f in @('Scope', 'Project Type', 'Total Stages', 'Completed', 'Lifecycle Phase', 'Current Stage', 'Status', 'Last Updated', 'Next Action')) {
    $v = Get-Field $txt $f
    if ($v) { $r[$f] = $v }
  }
  # Danh sách "## Stage Progress": "- [x] slug — EXECUTE" là đã xong, "- [S] slug — ..." là bị
  # bỏ qua khi chạy, "- [ ] slug — EXECUTE" là chưa làm; dòng "— SKIP" không thuộc kế hoạch.
  # Stage bỏ qua không tính vào kế hoạch, nên "đã xong / kế hoạch" không bị hụt vì nó.
  $done = 0; $pending = 0; $skipped = New-Object System.Collections.Generic.List[string]
  $sec = [regex]::Match($txt, '(?ms)^## Stage Progress\s*$(.*?)(?=^## |\z)')
  if ($sec.Success) {
    foreach ($m in [regex]::Matches($sec.Groups[1].Value, '(?m)^\s*-\s*\[([ xXsS])\]\s*([a-z0-9-]+)\s*(?:—|-{1,2})\s*([A-Z]+)')) {
      $mark = $m.Groups[1].Value.ToLowerInvariant(); $slug = $m.Groups[2].Value; $plan = $m.Groups[3].Value
      if ($mark -eq 's') { $skipped.Add($slug) }
      elseif ($plan -ne 'EXECUTE') { continue }
      elseif ($mark -eq 'x') { $done++ }
      else { $pending++ }
    }
  }
  if (($done + $pending + $skipped.Count) -gt 0) {
    $r['Done'] = $done; $r['Planned'] = $done + $pending; $r['Skipped'] = $skipped.ToArray()
  } else {
    $a = 0; $b = 0
    if ([int]::TryParse([string]$r['Completed'], [ref]$a) -and [int]::TryParse([string]$r['Total Stages'], [ref]$b)) {
      $r['Done'] = $a; $r['Planned'] = $b; $r['Skipped'] = [string[]]@()
    }
  }
  return $r
}
function Format-Progress($st) {
  if (-not $st.ContainsKey('Planned')) { return '' }
  $s = "$($st['Done']) / $($st['Planned']) đã xong"
  $sk = @($st['Skipped'])
  if ($sk.Count -gt 0) {
    $names = [string]::Join(', ', @($sk | ForEach-Object { Get-StageName $_ }))
    $s += ", $($sk.Count) bỏ qua ($names)"
  }
  return $s
}

# --- In báo cáo --------------------------------------------------------------
$out = New-Object System.Collections.Generic.List[string]
function Add-Line([string]$s) { $script:out.Add($s) }
function Add-Table([string[]]$headers, $rows) {
  Add-Line ('| ' + [string]::Join(' | ', $headers) + ' |')
  Add-Line ('|' + [string]::Join('|', [string[]](@('---') * $headers.Count)) + '|')
  foreach ($r in $rows) {
    $cells = New-Object System.Collections.Generic.List[string]
    foreach ($c in $r) { $cells.Add(([string]$c).Replace('|', '\|')) }
    Add-Line ('| ' + [string]::Join(' | ', $cells.ToArray()) + ' |')
  }
}
function Format-End([long]$utcTicks) {
  $l = Get-Local $utcTicks
  if ($l.TimeOfDay.Ticks -eq 0) { return '24:00' }
  return $l.ToString('HH:mm', $inv)
}
function Format-EndDate([long]$utcTicks) { return Format-Date ($utcTicks - 1) }
function Get-StageLabel([string]$slug) {
  if ($slug -eq $OUTSIDE) { return $OUTSIDE }
  return Get-StageName $slug
}
function Get-TopStages($x) {
  $parts = New-Object System.Collections.Generic.List[string]
  foreach ($s in @($x.Stages.Keys | Sort-Object { - $x.Stages[$_] } | Select-Object -First 3)) {
    $parts.Add("$(Get-StageLabel $s) ($(Format-Dur $x.Stages[$s]))")
  }
  return [string]::Join(', ', $parts.ToArray())
}

$intentsShown = @($(if ($Intent) { $Intent } else { $intentInfo.Keys }))
$multi = (-not $Intent) -and ($intentInfo.Count -gt 1)
$projName = Split-Path $ProjectRoot -Leaf
$periodLabel = 'toàn bộ dự án'
if ($From -or $To) {
  $f = $(if ($From) { [DateTime]::ParseExact($From, 'yyyy-MM-dd', $inv).ToString('dd/MM/yyyy', $inv) } else { 'đầu dự án' })
  $t = $(if ($To) { [DateTime]::ParseExact($To, 'yyyy-MM-dd', $inv).ToString('dd/MM/yyyy', $inv) } else { 'nay' })
  $periodLabel = "$f – $t"
}

Add-Line "# Báo cáo tiến độ: $projName"
Add-Line ''
Add-Line "- Kỳ báo cáo: $periodLabel"
if ($Intent) { Add-Line "- Intent: $Intent" }
Add-Line "- Múi giờ: $($tz.DisplayName)"
if ($grandTotal -le 0) {
  Add-Line ''
  Add-Line 'Không có thời gian làm việc nào trong kỳ này.'
} else {
  $spanDays = [int]((Get-Local ($periodLast - 1)).Date - (Get-Local $periodFirst).Date).TotalDays + 1
  Add-Line ("- Thời gian: từ {0} {1} đến {2} {3} ({4} ngày lịch, {5} ngày có làm việc)" -f (Format-Date $periodFirst), (Format-Time $periodFirst), (Format-EndDate $periodLast), (Format-End $periodLast), $spanDays, $byDay.Count)
  Add-Line ("- Tổng thời gian làm việc thực tế: **{0}** trong {1} phiên làm việc, trung bình {2} mỗi ngày làm việc" -f (Format-Dur $grandTotal), $blockIds.Count, (Format-Dur ([long]($grandTotal / [Math]::Max(1, $byDay.Count)))))
  Add-Line ("  - Có người tương tác: {0} ({1})" -f (Format-Dur $grandHuman), (Get-Pct $grandHuman $grandTotal))
  Add-Line ("  - AI tự chạy (không có lời nhắn nào của người dùng trong {0} phút trước hoặc sau): {1} ({2})" -f $IdleMinutes, (Format-Dur ($grandTotal - $grandHuman)), (Get-Pct ($grandTotal - $grandHuman) $grandTotal))
}

foreach ($lab in $intentsShown) {
  $st = Read-State $intentInfo[$lab].Dir
  if ($st.Count -eq 0) { continue }
  Add-Line ''
  Add-Line "## Trạng thái hiện tại: $lab"
  Add-Line ''
  if ($st['Scope']) {
    $pt = $(if ($st['Project Type']) { " ($($st['Project Type']))" } else { '' })
    Add-Line "- Scope: $($st['Scope'])$pt"
  }
  $wf = Format-Workflow $lab
  if ($wf) { Add-Line "- Thời gian workflow: $wf" }
  $prog = Format-Progress $st
  if ($prog) { Add-Line "- Stage trong kế hoạch: $prog" }
  if ($st['Current Stage']) { Add-Line "- Phase / stage hiện tại: $($st['Lifecycle Phase']) / $(Get-StageName $st['Current Stage']) ($($st['Status']))" }
  if ($st['Next Action']) { Add-Line "- Bước tiếp theo: $($st['Next Action'])" }
  if ($st['Last Updated']) {
    try { $lu = ConvertTo-UtcTicks $st['Last Updated']; Add-Line ("- Cập nhật lần cuối: {0} {1}" -f (Format-Date $lu), (Format-Time $lu)) } catch { }
  }
}

foreach ($lab in $intentsShown) {
  $units = Get-UnitRows $lab
  if ($units.Count -eq 0) { continue }
  $doneU = @($units | Where-Object { $_.codeDone }).Count
  Add-Line ''
  Add-Line "## Unit of work: $lab"
  Add-Line ''
  Add-Line "- $($units.Count) Unit, $doneU Unit đã xong Code Generation (nguồn: khối ``units:`` trong ``inception/units-generation/``)."
  Add-Line ''
  $rows = New-Object System.Collections.Generic.List[object]
  foreach ($u in $units) {
    $dep = $(if (@($u.dependsOn).Count -gt 0) { [string]::Join(', ', @($u.dependsOn)) } else { '—' })
    $ls = $(if ($u.lastStage) { $u.lastStage } else { 'Chưa bắt đầu' })
    $cd = $(if ($u.codeDone) { $u.codeDone } else { '—' })
    $cl = $(if ($u.codeLast) { $u.codeLast } else { '—' })
    $rows.Add(@($u.short, $u.name, $u.kind, $dep, $ls, $cd, $cl))
  }
  Add-Table @('#', 'Unit', 'Kind', 'Phụ thuộc', 'Stage xong gần nhất', 'Code xong ngày', 'Sửa lại lần cuối') $rows
}

if ($grandTotal -gt 0) {
  Add-Line ''
  Add-Line '## Thời gian theo phase'
  Add-Line ''
  $rows = New-Object System.Collections.Generic.List[object]
  $phaseKeys = @($byPhase.Keys | Sort-Object { $i = [Array]::IndexOf($PHASE_ORDER, ($_ -split "`t")[1]); if ($i -lt 0) { 99 } else { $i } }, { $byPhase[$_].First })
  foreach ($key in $phaseKeys) {
    $p = $key -split "`t"; $x = $byPhase[$key]
    $r = New-Object System.Collections.Generic.List[object]
    if ($multi) { $r.Add($(if ($p[0]) { $p[0] } else { '—' })) }
    foreach ($v in @($p[1], (Format-Date $x.First), (Format-EndDate $x.Last), $x.Days.Count, (Format-Dur $x.Ticks), (Format-Dur $x.Human), (Get-Pct $x.Ticks $grandTotal))) { $r.Add($v) }
    $rows.Add($r.ToArray())
  }
  $hdr = @('Phase', 'Từ ngày', 'Đến ngày', 'Ngày làm việc', 'Thời gian', 'Có người', 'Tỷ lệ')
  if ($multi) { $hdr = @('Intent') + $hdr }
  Add-Table $hdr $rows

  Add-Line ''
  Add-Line '## Thời gian theo stage'
  Add-Line ''
  $keys = New-Object 'System.Collections.Generic.HashSet[string]'
  foreach ($k in $byStage.Keys) { [void]$keys.Add($k) }
  if (-not ($From -or $To)) {
    foreach ($k in $statusOf.Keys) {
      $lab = ($k -split "`t")[0]
      if ($statusOf[$k] -eq 'Bỏ qua' -and (-not $Intent -or $lab -eq $Intent)) { [void]$keys.Add($k) }
    }
  }
  $rows = New-Object System.Collections.Generic.List[object]
  foreach ($key in @($keys | Sort-Object { if ($byStage.ContainsKey($_)) { $byStage[$_].First } else { [long]::MaxValue } })) {
    $p = $key -split "`t"
    $r = New-Object System.Collections.Generic.List[object]
    if ($multi) { $r.Add($(if ($p[0]) { $p[0] } else { '—' })) }
    $r.Add((Get-Phase $p[1])); $r.Add((Get-StageLabel $p[1]))
    $r.Add($(if ($statusOf.ContainsKey($key)) { $statusOf[$key] } else { '—' }))
    if ($byStage.ContainsKey($key)) {
      $x = $byStage[$key]
      foreach ($v in @((Format-Date $x.First), (Format-EndDate $x.Last), $x.Days.Count, (Format-Dur $x.Ticks), (Format-Dur $x.Human), (Get-Pct $x.Ticks $grandTotal))) { $r.Add($v) }
    } else { foreach ($v in @('—', '—', 0, '0m', '0m', '0.0%')) { $r.Add($v) } }
    $r.Add($(if ($revisions.ContainsKey($key)) { $revisions[$key] } else { 0 }))
    $rows.Add($r.ToArray())
  }
  $hdr = @('Phase', 'Stage', 'Trạng thái', 'Từ ngày', 'Đến ngày', 'Ngày làm việc', 'Thời gian', 'Có người', 'Tỷ lệ', 'Vòng sửa')
  if ($multi) { $hdr = @('Intent') + $hdr }
  Add-Table $hdr $rows

  Add-Line ''
  Add-Line '## Thời gian theo ngày'
  Add-Line ''
  $rows = New-Object System.Collections.Generic.List[object]
  foreach ($day in @($byDay.Keys | Sort-Object)) {
    $d = $byDay[$day]
    $dt = [DateTime]::ParseExact($day, 'yyyy-MM-dd', $inv)
    $wd = @('CN', 'T2', 'T3', 'T4', 'T5', 'T6', 'T7')[[int]$dt.DayOfWeek]
    $rows.Add(@("$wd $($dt.ToString('dd/MM/yyyy', $inv))", (Format-Time $d.First), (Format-End $d.Last), $d.Blocks.Count, (Format-Dur $d.Ticks), (Format-Dur $d.Human), (Get-TopStages $d)))
  }
  Add-Table @('Ngày', 'Bắt đầu', 'Kết thúc', 'Phiên', 'Thời gian', 'Có người', 'Stage chính') $rows
}

Add-Line ''
Add-Line "## Kết quả $(if ($From -or $To) { 'trong kỳ' } else { 'đến nay' })"
Add-Line ''
$rows = New-Object System.Collections.Generic.List[object]
foreach ($lab in $intentsShown) {
  $ev = @($allEvents | Where-Object { $_.Intent -eq $lab -and (Test-InPeriod $_.Ticks) })
  $doneStages = @($ev | Where-Object { $_.Event -eq 'STAGE_COMPLETED' -and -not $_.Single -and (Get-Phase $_.Stage) -ne 'initialization' } | Select-Object -ExpandProperty Stage -Unique)
  $cgUnits = @($ev | Where-Object { $_.Event -eq 'UNIT_COMPLETED' -and $_.Stage -eq 'code-generation' -and $_.Unit } | Select-Object -ExpandProperty Unit -Unique)
  $artifacts = @($ev | Where-Object { $_.Event -eq 'ARTIFACT_CREATED' -and $_.File } | Select-Object -ExpandProperty File -Unique)
  $cnt = @{}
  foreach ($x in $ev) { if ($cnt.ContainsKey($x.Event)) { $cnt[$x.Event]++ } else { $cnt[$x.Event] = 1 } }
  $vals = New-Object System.Collections.Generic.List[object]
  $vals.Add($lab); $vals.Add($doneStages.Count)
  foreach ($n in @('GATE_APPROVED', 'STAGE_REVISING', 'QUESTION_ANSWERED', 'DECISION_RECORDED')) { $vals.Add($(if ($cnt.ContainsKey($n)) { $cnt[$n] } else { 0 })) }
  $vals.Add($cgUnits.Count)
  $vals.Add($(if ($cnt.ContainsKey('BOLT_COMPLETED')) { $cnt['BOLT_COMPLETED'] } else { 0 }))
  $vals.Add($artifacts.Count)
  $rows.Add($vals.ToArray())
}
$resultRows = $rows.ToArray()
Add-Table @('Intent', 'Stage xong (trừ khởi tạo)', 'Lần duyệt gate', 'Vòng sửa', 'Câu hỏi đã trả lời', 'Quyết định ghi nhận', 'Unit xong code', 'Bolt xong', 'Artifact tạo mới') $rows

Add-Line ''
Add-Line '## Cách tính'
Add-Line ''
Add-Line "- Chỉ tính khoảng giữa hai hoạt động liên tiếp cách nhau không quá $IdleMinutes phút. Khoảng nghỉ dài hơn (qua đêm, ngày không làm, phiên chat mở mà không dùng) bị bỏ."
$src = "$($allEvents.Count) sự kiện audit AI-DLC"
$harn = New-Object System.Collections.Generic.List[string]
if (-not $NoKiroSessions -and $kiroSessions -gt 0) { $harn.Add("$kiroSessions phiên Kiro") }
if (-not $NoClaudeSessions -and $claudeSessions -gt 0) { $harn.Add("$claudeSessions phiên Claude Code") }
if ($harn.Count -gt 0) { $src += " và các tin nhắn, lệnh tool trong " + [string]::Join(', ', $harn.ToArray()) + " của project" }
Add-Line "- Hoạt động gồm $src."
Add-Line '- Chỉ tính trong thời gian workflow của intent (từ WORKFLOW_STARTED đến WORKFLOW_COMPLETED); việc trước khi bắt đầu và sau khi hoàn thành, kể cả lúc lập báo cáo, không được tính.'
Add-Line '- Thời gian thuộc stage mà workflow chính đang ở lúc đó (theo sự kiện STAGE_STARTED gần nhất). Agent chạy song song chỉ tính một lần theo đồng hồ thực.'
Add-Line "- `"Có người`" là phần thời gian trong vòng $IdleMinutes phút trước hoặc sau một lời nhắn của người dùng; phần còn lại là AI tự chạy (chế độ autonomous, sub-agent chạy dài)."
Add-Line '- "Phiên" là một chuỗi hoạt động liền nhau. "Vòng sửa" là số lần stage bị yêu cầu sửa ở approval gate.'
if ($sessFirst -eq [long]::MaxValue) {
  if (-not ($NoKiroSessions -and $NoClaudeSessions)) {
    Add-Line '- Lưu ý: không thấy lịch sử phiên Kiro hay Claude Code nào của project trên máy này; thời gian chỉ dựa vào audit nên có thể thấp hơn thực tế.'
  }
} elseif ($allEvents[0].Ticks -lt $sessFirst) {
  Add-Line ("- Lưu ý: lịch sử phiên chat trên máy này chỉ còn từ {0}; trước đó chỉ dựa vào audit nên thời gian có thể thấp hơn thực tế." -f (Format-Date $sessFirst))
}

# --- Dữ liệu cho dashboard (-DataFile) ---------------------------------------
if ($DataFile) {
  function Get-Min([long]$ticks) { return [Math]::Round($ticks / 600000000.0, 1) }
  function Get-LocalIso([long]$utcTicks) { return (Get-Local $utcTicks).ToString('yyyy-MM-ddTHH:mm', $inv) }
  $data = [ordered]@{
    schema      = 1
    project     = $projName
    projectRoot = $ProjectRoot
    period      = $periodLabel
    intent      = $(if ($Intent) { $Intent } else { '' })
    timeZone    = $tz.DisplayName
    generatedAt = (Get-Local ([DateTime]::UtcNow.Ticks)).ToString('dd/MM/yyyy HH:mm', $inv)
    idleMinutes = $IdleMinutes
    multiIntent = [bool]$multi
    totalMin    = (Get-Min $grandTotal)
    humanMin    = (Get-Min $grandHuman)
    blocks      = $blockIds.Count
    workDays    = $byDay.Count
    first       = $(if ($grandTotal -gt 0) { Get-LocalIso $periodFirst } else { '' })
    last        = $(if ($grandTotal -gt 0) { Get-LocalIso ($periodLast - 1) } else { '' })
    spanDays    = $(if ($grandTotal -gt 0) { [int]((Get-Local ($periodLast - 1)).Date - (Get-Local $periodFirst).Date).TotalDays + 1 } else { 0 })
    intents     = (New-Object System.Collections.Generic.List[object])
    phases      = (New-Object System.Collections.Generic.List[object])
    stages      = (New-Object System.Collections.Generic.List[object])
    days        = (New-Object System.Collections.Generic.List[object])
    results     = (New-Object System.Collections.Generic.List[object])
    notes       = (New-Object System.Collections.Generic.List[string])
  }
  foreach ($lab in $intentsShown) {
    $st = Read-State $intentInfo[$lab].Dir
    $data.intents.Add([ordered]@{
      label = $lab; scope = [string]$st['Scope']; projectType = [string]$st['Project Type']
      completed = $(if ($st.ContainsKey('Done')) { [string]$st['Done'] } else { '' })
      total = $(if ($st.ContainsKey('Planned')) { [string]$st['Planned'] } else { '' })
      skipped = [string[]]@(@($st['Skipped']) | Where-Object { $_ } | ForEach-Object { Get-StageName $_ })
      phase = [string]$st['Lifecycle Phase']
      stage = $(if ($st['Current Stage']) { Get-StageName $st['Current Stage'] } else { '' })
      status = [string]$st['Status']; next = [string]$st['Next Action']
      workflow = (Format-Workflow $lab)
      units = (Get-UnitRows $lab)
      lastUpdated = $(if ($st['Last Updated']) { try { $lu = ConvertTo-UtcTicks $st['Last Updated']; "$(Format-Date $lu) $(Format-Time $lu)" } catch { '' } } else { '' })
    })
  }
  foreach ($key in @($byPhase.Keys | Sort-Object { $i = [Array]::IndexOf($PHASE_ORDER, ($_ -split "`t")[1]); if ($i -lt 0) { 99 } else { $i } }, { $byPhase[$_].First })) {
    $p = $key -split "`t"; $x = $byPhase[$key]
    $data.phases.Add([ordered]@{ intent = $p[0]; phase = $p[1]; from = (Format-Date $x.First); to = (Format-EndDate $x.Last)
      days = $x.Days.Count; min = (Get-Min $x.Ticks); humanMin = (Get-Min $x.Human) })
  }
  $skeys = New-Object 'System.Collections.Generic.HashSet[string]'
  foreach ($k in $byStage.Keys) { [void]$skeys.Add($k) }
  if (-not ($From -or $To)) {
    foreach ($k in $statusOf.Keys) {
      if ($statusOf[$k] -eq 'Bỏ qua' -and (-not $Intent -or ($k -split "`t")[0] -eq $Intent)) { [void]$skeys.Add($k) }
    }
  }
  foreach ($key in @($skeys | Sort-Object { if ($byStage.ContainsKey($_)) { $byStage[$_].First } else { [long]::MaxValue } })) {
    $p = $key -split "`t"
    $has = $byStage.ContainsKey($key)
    $x = $(if ($has) { $byStage[$key] } else { $null })
    $data.stages.Add([ordered]@{
      intent = $p[0]; phase = (Get-Phase $p[1]); slug = $p[1]; name = (Get-StageLabel $p[1])
      status = $(if ($statusOf.ContainsKey($key)) { $statusOf[$key] } else { '' })
      from = $(if ($has) { Format-Date $x.First } else { '' }); to = $(if ($has) { Format-EndDate $x.Last } else { '' })
      fromIso = $(if ($has) { (Get-Local $x.First).ToString('yyyy-MM-dd', $inv) } else { '' })
      toIso = $(if ($has) { (Get-Local ($x.Last - 1)).ToString('yyyy-MM-dd', $inv) } else { '' })
      activeDays = $(if ($has) { [string[]]@($x.Days | Sort-Object) } else { [string[]]@() })
      days = $(if ($has) { $x.Days.Count } else { 0 })
      min = $(if ($has) { Get-Min $x.Ticks } else { 0 }); humanMin = $(if ($has) { Get-Min $x.Human } else { 0 })
      revisions = $(if ($revisions.ContainsKey($key)) { $revisions[$key] } else { 0 })
    })
  }
  foreach ($day in @($byDay.Keys | Sort-Object)) {
    $d = $byDay[$day]
    $parts = New-Object System.Collections.Generic.List[object]
    foreach ($s in @($d.Stages.Keys | Sort-Object { - $d.Stages[$_] })) { $parts.Add([ordered]@{ name = (Get-StageLabel $s); phase = (Get-Phase $s); min = (Get-Min $d.Stages[$s]) }) }
    $data.days.Add([ordered]@{ date = $day; start = (Format-Time $d.First); end = (Format-End $d.Last); blocks = $d.Blocks.Count
      min = (Get-Min $d.Ticks); humanMin = (Get-Min $d.Human); stages = $parts })
  }
  foreach ($r in $resultRows) {
    $data.results.Add([ordered]@{ intent = $r[0]; stagesDone = $r[1]; gates = $r[2]; revisions = $r[3]; answered = $r[4]
      decisions = $r[5]; units = $r[6]; bolts = $r[7]; artifacts = $r[8] })
  }
  foreach ($l in $out) { if ($l -like '- Lưu ý:*') { $data.notes.Add($l.Substring(2)) } }
  $ddir = Split-Path -Parent $DataFile
  if ($ddir -and -not (Test-Path $ddir)) { New-Item -ItemType Directory -Path $ddir -Force | Out-Null }
  [IO.File]::WriteAllText($DataFile, (ConvertTo-Json $data -Depth 8), $utf8)
}

$text = [string]::Join("`n", $out.ToArray())
Write-Output $text
if ($OutFile) {
  $dir = Split-Path -Parent $OutFile
  if ($dir -and -not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
  [IO.File]::WriteAllText($OutFile, $text + "`n", $utf8)
  Write-Output ''
  Write-Output "Đã ghi báo cáo ra $OutFile"
}
