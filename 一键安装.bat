@echo off
setlocal
chcp 936 >nul
title 字体批量修改 WPS 加载项 - 一键安装/更新
echo ============================================
echo   字体批量修改 WPS 表格加载项 - 一键安装/更新
echo   兼容 Win7 / Win10（WPS Office 2019+）
echo ============================================
echo.

set "PSEXE=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"
if not exist "%PSEXE%" set "PSEXE=powershell.exe"

if not exist "%~dp0install.ps1" goto NOPS1

"%PSEXE%" -NoProfile -ExecutionPolicy Bypass -File "%~dp0install.ps1"
if errorlevel 1 goto FAIL
goto END

:NOPS1
echo [错误] 未找到 install.ps1，请保持所有文件在同一目录，
echo        不要单独移动"【一键更新】.bat"。
echo.
pause
exit /b 1

:FAIL
echo.
echo [提示] 安装脚本执行出错，错误信息见上方红字，请截图反馈。
echo.
pause
exit /b 1

:END
endlocal
