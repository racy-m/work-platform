@echo off
rem 首次部署：安装 Python 依赖（只需在一台新电脑上运行一次）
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
echo 正在安装依赖（openpyxl、gmssl）...
%PY% -m pip install -r requirements.txt
echo.
echo 安装完成。现在可以双击 start_board.bat 启动看板。
pause
exit /b 0
:nopython
echo 未找到 Python。请先安装 Python 3.8+ 并勾选 Add to PATH。
pause
exit /b 1
