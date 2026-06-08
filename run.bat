@echo off
chcp 65001 >nul
cd /d "%~dp0"
python "%~dp0run_gfex_update.py"
echo.
echo 程序已结束，退出码: %ERRORLEVEL%
pause
exit /b %ERRORLEVEL%
pause
