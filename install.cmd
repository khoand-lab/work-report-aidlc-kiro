@echo off
rem Cai hoac cap nhat skill /work-report cho Kiro IDE va Claude Code.
rem   Bam dup vao file nay de cai hoac cap nhat (cai cho moi cong cu co tren may).
rem   Chi mot cong cu: install.cmd -Target kiro   hoac   install.cmd -Target claude
rem   Go cai dat: install.cmd -Uninstall
setlocal
for /f "tokens=2 delims=:." %%a in ('chcp') do set "OLDCP=%%a"
chcp 65001 >nul

powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0install.ps1" %*
set "RC=%ERRORLEVEL%"

if defined OLDCP chcp %OLDCP% >nul
if not "%RC%"=="0" (
  echo.
  echo Cai dat that bai, ma loi %RC%. Xem thong bao phia tren.
)

rem Giu cua so lai khi mo bang bam dup de doc ket qua.
echo %CMDCMDLINE% | find /i "/c" >nul && (echo. & pause)
exit /b %RC%
