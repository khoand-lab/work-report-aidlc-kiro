<#
.SYNOPSIS
  Cài (hoặc gỡ) skill /work-report cho Kiro và/hoặc Claude Code của người dùng hiện tại.

.DESCRIPTION
  Chép thư mục skill/work-report vào ~/.kiro/skills/work-report (Kiro IDE) và
  ~/.claude/skills/work-report (Claude Code). Cả hai công cụ nạp skill trong các thư mục
  này cho mọi workspace. Chạy lại để cập nhật bản mới.

  Mặc định (-Target auto) cài cho mọi công cụ đã có trên máy, nhận ra qua thư mục
  ~/.kiro hoặc ~/.claude. Nếu chưa có cả hai thì cài cho Kiro.

.PARAMETER Target
  auto (mặc định), kiro, claude hoặc all.

.PARAMETER Uninstall
  Gỡ skill khỏi các công cụ trong -Target (auto: gỡ ở mọi nơi đang có).

.PARAMETER KiroHome
  Thư mục cấu hình Kiro. Mặc định ~/.kiro.

.PARAMETER ClaudeHome
  Thư mục cấu hình Claude Code. Mặc định $env:CLAUDE_CONFIG_DIR, nếu không có thì ~/.claude.

.EXAMPLE
  powershell -NoProfile -ExecutionPolicy Bypass -File install.ps1

.EXAMPLE
  powershell -NoProfile -ExecutionPolicy Bypass -File install.ps1 -Target claude

.EXAMPLE
  powershell -NoProfile -ExecutionPolicy Bypass -File install.ps1 -Uninstall
#>
[CmdletBinding()]
param(
  [ValidateSet('auto', 'kiro', 'claude', 'all')][string]$Target = 'auto',
  [switch]$Uninstall,
  [string]$KiroHome,
  [string]$ClaudeHome
)

$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch { }

$userHome = [Environment]::GetFolderPath('UserProfile')
if (-not $userHome) { $userHome = $HOME }
if (-not $KiroHome) { $KiroHome = Join-Path $userHome '.kiro' }
if (-not $ClaudeHome) { $ClaudeHome = $(if ($env:CLAUDE_CONFIG_DIR) { $env:CLAUDE_CONFIG_DIR } else { Join-Path $userHome '.claude' }) }
$src = Join-Path (Join-Path $PSScriptRoot 'skill') 'work-report'

$tools = [ordered]@{
  kiro   = @{ Name = 'Kiro'; Home = $KiroHome; Hint = 'Mở một phiên chat mới trong Kiro IDE rồi gõ /work-report.' }
  claude = @{ Name = 'Claude Code'; Home = $ClaudeHome; Hint = 'Mở một phiên Claude Code mới trong project rồi gõ /work-report.' }
}
$chosen = switch ($Target) {
  'kiro' { @('kiro') }
  'claude' { @('claude') }
  'all' { @('kiro', 'claude') }
  default {
    if ($Uninstall) {
      @($tools.Keys | Where-Object { Test-Path (Join-Path (Join-Path $tools[$_].Home 'skills') 'work-report') })
    } else {
      $found = @($tools.Keys | Where-Object { Test-Path $tools[$_].Home })
      if ($found.Count -eq 0) { @('kiro') } else { $found }
    }
  }
}

if ($Uninstall) {
  if (@($chosen).Count -eq 0) { Write-Output 'Chưa cài ở đâu: không có ~/.kiro/skills/work-report hay ~/.claude/skills/work-report.'; return }
  foreach ($k in $chosen) {
    $dest = Join-Path (Join-Path $tools[$k].Home 'skills') 'work-report'
    if (Test-Path $dest) { Remove-Item -Recurse -Force $dest; Write-Output "Đã gỡ khỏi $($tools[$k].Name): $dest" }
    else { Write-Output "Chưa cài cho $($tools[$k].Name): không có $dest" }
  }
  return
}

if (-not (Test-Path (Join-Path $src 'SKILL.md'))) { throw "Thiếu $src\SKILL.md; hãy chạy install.ps1 từ thư mục gói." }

foreach ($k in $chosen) {
  $skillsDir = Join-Path $tools[$k].Home 'skills'
  $dest = Join-Path $skillsDir 'work-report'
  New-Item -ItemType Directory -Force -Path $skillsDir | Out-Null
  if (Test-Path $dest) { Remove-Item -Recurse -Force $dest }
  Copy-Item -Path $src -Destination $dest -Recurse
  Write-Output "Đã cài cho $($tools[$k].Name): $dest"
  Write-Output "  $($tools[$k].Hint)"
}
