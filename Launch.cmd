@echo off
rem Mo giao dien Office-DQM: xin quyen quan tri (UAC), chon PowerShell 64-bit, chay GUI o che do STA.
rem Ban chua ky so nen dung -ExecutionPolicy Bypass (chi trong tien trinh nay); doi sang AllSigned khi co chung chi.
net session >nul 2>&1
if %errorlevel% neq 0 (
    powershell -NoProfile -Command "Start-Process -FilePath \"%~f0\" -Verb RunAs"
    exit /b
)
set "PS=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"
if exist "%SystemRoot%\Sysnative\WindowsPowerShell\v1.0\powershell.exe" set "PS=%SystemRoot%\Sysnative\WindowsPowerShell\v1.0\powershell.exe"
"%PS%" -NoProfile -STA -ExecutionPolicy Bypass -File "%~dp0Gui\OfficeDQM-Gui.ps1"
