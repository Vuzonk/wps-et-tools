@echo off
setlocal
chcp 936 >nul
title 字体批量修改 WPS 加载项 - 一键卸载
echo 正在卸载，请稍候...

set "PSEXE=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"
if not exist "%PSEXE%" set "PSEXE=powershell.exe"

if not exist "%~dp0uninstall.ps1" goto NOPS1

"%PSEXE%" -NoProfile -ExecutionPolicy Bypass -File "%~dp0uninstall.ps1"
if errorlevel 1 goto FAIL
goto END

:NOPS1
echo [错误] 未找到 uninstall.ps1，请保持所有文件在同一目录。
echo.
pause
exit /b 1

:FAIL
echo.
echo [提示] 卸载脚本执行出错，错误信息见上方红字，本窗口不会关闭。
echo.
pause
exit /b 1

:END
endlocal
