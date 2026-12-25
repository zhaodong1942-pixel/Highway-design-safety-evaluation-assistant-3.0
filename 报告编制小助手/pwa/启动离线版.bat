@echo off
chcp 65001 >nul
title 公路项目安全性评价报告编制小助手（离线版）
cd /d "%~dp0"

rem 优先 Python，其次 py -3，再其次 Node.js；均无则给出提示
set "PYTHON="
where python >nul 2>nul && set "PYTHON=python"
if not defined PYTHON (
  where py >nul 2>nul && set "PYTHON=py -3"
)
if defined PYTHON (
  echo 正在启动本地服务，浏览器将自动打开…
  echo 提示：完全离线可用，不依赖网络。
  %PYTHON% serve.py
  goto :eof
)
where node >nul 2>nul
if %errorlevel%==0 (
  echo 未检测到 Python，改用 Node.js 启动…
  node server.js
  goto :eof
)

echo.
echo [提示] 未检测到 Python 或 Node.js。
echo 请安装 Python 3（https://www.python.org/downloads/）后重新双击本文件，
echo 或联系管理员协助。
echo.
pause
