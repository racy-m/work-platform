@echo off
rem ============================================================
rem 石化作业调阅与派工看板 - 一键启动（跨电脑通用）
rem 双击本文件：自动启动本地服务并打开浏览器
rem ============================================================
cd /d "%~dp0"
set "PY="
if exist "%~dp0python\python.exe" set "PY=%~dp0python\python.exe"
if defined PY goto haspy
where py >nul 2>&1
if errorlevel 1 goto trypython
set "PY=py"
goto haspy
:trypython
where python >nul 2>&1
if errorlevel 1 goto nopython
set "PY=python"
:haspy
curl -s --max-time 3 http://127.0.0.1:8765/api/health >nul 2>&1
if errorlevel 1 goto startsrv
goto openpage
:startsrv
start "WorkBoard Server" /min %PY% server.py
timeout /t 4 >nul
:openpage
curl -s --max-time 3 http://127.0.0.1:8765/api/health >nul 2>&1
if errorlevel 1 goto fail
start "" "http://127.0.0.1:8765/index.html"
exit /b 0
:nopython
echo [WorkBoard] 未找到 Python。请先安装 Python 3.8+ 并勾选 Add to PATH。
pause
exit /b 1
:fail
echo [WorkBoard] 本地服务启动失败。请在本目录运行 %PY% server.py 查看报错。
pause
exit /b 1
