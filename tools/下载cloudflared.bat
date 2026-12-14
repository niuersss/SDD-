@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0.."

powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0下载cloudflared.ps1"

if errorlevel 1 (
  echo.
  echo 下载没有成功。也可以手动操作：
  echo   1. 打开 https://github.com/cloudflare/cloudflared/releases/latest
  echo   2. 下载 cloudflared-windows-amd64.exe
  echo   3. 放到本项目的 bin 目录，并改名为 cloudflared.exe
)

echo.
pause