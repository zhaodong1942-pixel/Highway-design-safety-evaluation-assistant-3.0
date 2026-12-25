@echo off
setlocal
title 公路项目安全性评价报告编制小助手
pushd "%~dp0backend"
if errorlevel 1 (
    echo [错误] 找不到 backend 目录：%~dp0backend
    pause
    exit /b 1
)

set "VENV_PY=%USERPROFILE%\.workbuddy\binaries\python\envs\default\Scripts\python.exe"
echo ============================================================
echo   公路项目安全性评价报告编制小助手
echo   启动后端服务...
echo   浏览器访问: http://127.0.0.1:8016
echo   关闭本窗口即停止服务
echo ============================================================
echo.

if exist "%VENV_PY%" (
    "%VENV_PY%" -m pip show fastapi matplotlib >nul 2>&1
    if errorlevel 1 (
        echo [首次运行] 安装依赖 fastapi/uvicorn/python-docx/openpyxl/pdfplumber ...
        "%VENV_PY%" -m pip install fastapi uvicorn python-multipart python-docx openpyxl pdfplumber pypdf matplotlib -q
    )
    "%VENV_PY%" main.py
) else (
    echo [提示] 未找到托管 Python 环境，尝试使用系统 Python...
    python main.py
)
popd
pause
