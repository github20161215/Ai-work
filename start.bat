@echo off
chcp 65001 >nul
setlocal enabledelayedexpansion
title AI-Work 服务启动器
cd /d "%~dp0"

set PORT=8310
set URL=http://127.0.0.1:%PORT%/admin
set PY=C:/Users/40776/.workbuddy/binaries/python/envs/default/Scripts/python.exe
if not exist "%PY%" set PY=python

echo ============================================
echo   AI-Work  AI办公助手
echo ============================================
echo Python: %PY%
echo 端口:   %PORT%
echo.

rem ---- 1. 检查依赖 ----
"%PY%" -c "import fastapi,uvicorn,pymysql,httpx" >nul 2>&1
if errorlevel 1 (
    echo [1/4] 正在安装依赖, 首次运行稍慢...
    "%PY%" -m pip install -q fastapi "uvicorn[standard]" httpx pymysql pydantic
) else (
    echo [1/4] 依赖已就绪, 跳过安装
)

rem ---- 2. 端口是否已被占用 ----
netstat -ano | findstr ":%PORT%" | findstr "LISTENING" >nul
if not errorlevel 1 (
    echo [2/4] 端口 %PORT% 已有服务在运行, 直接打开界面
    goto OPEN
)

rem ---- 3. 启动服务 ----
echo [2/4] 启动 FastAPI 服务...
start "AI-Work-Server" /B "%PY%" main.py >server.log 2>&1

rem ---- 4. 等待就绪 ----
echo [3/4] 等待服务就绪
set READY=0
for /L %%i in (1,1,40) do (
    if "!READY!"=="0" (
        curl -s -o nul http://127.0.0.1:%PORT%/status
        if not errorlevel 1 (
            set READY=1
        ) else (
            ping -n 2 127.0.0.1 >nul
        )
    )
)
if "!READY!"=="0" (
    echo 服务启动超时, 请查看 server.log
    pause
    exit /b 1
)

:OPEN
echo [4/4] 打开后台管理界面: %URL%
start "" %URL%
echo.
echo 服务已在后台运行 (端口 %PORT%)。
echo 接口文档: http://127.0.0.1:%PORT%/docs
echo 日志文件: %~dp0server.log
echo.
echo 按任意键 停止服务并退出...
pause >nul
for /f "tokens=5" %%p in ('netstat -ano ^| findstr ":%PORT%" ^| findstr "LISTENING"') do taskkill /PID %%p /F >nul 2>&1
echo 服务已停止。
timeout /t 2 >nul
