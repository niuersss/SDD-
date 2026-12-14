@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"

rem ---------- 1) 找 cloudflared ----------
set "CF=%~dp0bin\cloudflared.exe"
if not exist "%CF%" (
  for %%I in (cloudflared.exe) do if not "%%~$PATH:I"=="" set "CF=%%~$PATH:I"
)
if not exist "%CF%" (
  echo [错误] 没找到 cloudflared.exe
  echo 请先双击运行 tools\下载cloudflared.bat，或把 cloudflared.exe 放到 bin\ 目录。
  pause
  exit /b 1
)

rem ---------- 2) 找 Python ----------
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

echo 正在启动本地服务（仅监听 127.0.0.1:8501，不暴露到局域网）……
start "RPA-SDD 本地服务" cmd /c "%PY% -m streamlit run app.py --server.address 127.0.0.1 --server.port 8501 --server.fileWatcherType none --browser.gatherUsageStats false"

echo 等待服务就绪……
set /a n=0

:wait
powershell -NoProfile -Command "try{(Invoke-WebRequest -UseBasicParsing http://127.0.0.1:8501/_stcore/health -TimeoutSec 2) ^| Out-Null; exit 0}catch{exit 1}" >nul 2>nul
if not errorlevel 1 goto ready
set /a n+=1
if %n% GEQ 40 goto timeout
ping -n 2 127.0.0.1 >nul
goto wait

:timeout
echo [警告] 服务 40 秒内没有起来，请看「RPA-SDD 本地服务」窗口里的报错。
pause
exit /b 1

:ready
echo.
echo ============================================================
echo  本地服务已就绪，正在生成公网链接……
echo  链接出现后（https://xxxx.trycloudflare.com）直接复制发给同事。
echo  关闭此窗口 = 断开分享；你的电脑需要保持开机。
echo ============================================================
echo.
"%CF%" tunnel --url http://127.0.0.1:8501
echo.
echo 隧道已结束。
pause
