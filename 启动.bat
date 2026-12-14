@echo off
chcp 65001 >nul
cd /d "%~dp0"

set "PY="
where py >nul 2>nul && set "PY=py -3"
if not defined PY (
  where python >nul 2>nul && set "PY=python"
)
if not defined PY (
  echo [错误] 没找到 Python，请先安装 Python 3.9+ 并勾选 Add to PATH。
  pause
  exit /b 1
)

rem 只监听本机，避免在局域网里裸奔；给同事用时请走 分享启动.bat 的隧道。
%PY% -m streamlit run app.py --server.address 127.0.0.1
pause
