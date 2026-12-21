<#
.SYNOPSIS
  Cài (hoặc gỡ) skill /work-report vào Kiro của người dùng hiện tại.

.DESCRIPTION
  Chép thư mục skill/work-report vào ~/.kiro/skills/work-report. Kiro IDE nạp
  các skill trong thư mục này cho mọi workspace. Chạy lại để cập nhật bản mới.

.PARAMETER Uninstall
  Gỡ skill khỏi ~/.kiro/skills.

.PARAMETER KiroHome
  Thư mục cấu hình Kiro. Mặc định ~/.kiro.

.EXAMPLE
  powershell -NoProfile -ExecutionPolicy Bypass -File install.ps1

.EXAMPLE
  powershell -NoProfile -ExecutionPolicy Bypass -File install.ps1 -Uninstall
#>
[CmdletBinding()]
param(
  [switch]$Uninstall,
  [string]$KiroHome
)

$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch { }

if (-not $KiroHome) { $KiroHome = Join-Path ([Environment]::GetFolderPath('UserProfile')) '.kiro' }
$skillsDir = Join-Path $KiroHome 'skills'
$dest = Join-Path $skillsDir 'work-report'
$src = Join-Path (Join-Path $PSScriptRoot 'skill') 'work-report'

if ($Uninstall) {
  if (Test-Path $dest) {
    Remove-Item -Recurse -Force $dest
    Write-Output "Đã gỡ $dest"
  } else {
    Write-Output "Chưa cài: không có $dest"
  }
  return
}

if (-not (Test-Path (Join-Path $src 'SKILL.md'))) { throw "Thiếu $src\SKILL.md; hãy chạy install.ps1 từ thư mục gói." }

New-Item -ItemType Directory -Force -Path $skillsDir | Out-Null
if (Test-Path $dest) { Remove-Item -Recurse -Force $dest }
Copy-Item -Path $src -Destination $dest -Recurse

Write-Output "Đã cài skill vào $dest"
Write-Output 'Mở một phiên chat mới trong Kiro IDE rồi gõ /work-report.'
