@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"

set "PY=python"
where python >nul 2>nul
if errorlevel 1 (
  where py >nul 2>nul
  if errorlevel 1 (
    echo 未找到 Python。请先安装 Python 3.11+ 并加入 PATH。
    pause
    exit /b 1
  )
  set "PY=py -3"
)

if not exist "start_workbench.py" (
  echo 当前目录不正确：找不到 start_workbench.py
  pause
  exit /b 1
)

echo.
echo   DataForge · Excel 数据工作台
echo   浏览器会自动打开 http://127.0.0.1:5000
echo   关闭本窗口即停止服务。
echo.
%PY% start_workbench.py
echo.
echo 服务已停止。
pause
