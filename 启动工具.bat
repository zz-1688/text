@echo off
chcp 65001 >nul
title 污泥报表生成工具

echo.
echo ============================================
echo     污泥报表生成工具
echo ============================================
echo.

:: 自动查找 Node.js
set NODE_PATH=
where node >nul 2>&1
if %ERRORLEVEL% EQU 0 (
    set NODE_PATH=node
) else if exist "C:\Program Files\nodejs\node.exe" (
    set NODE_PATH="C:\Program Files\nodejs\node.exe"
) else if exist "C:\Program Files (x86)\nodejs\node.exe" (
    set NODE_PATH="C:\Program Files (x86)\nodejs\node.exe"
) else (
    echo [错误] 未找到 Node.js，请先安装 Node.js
    echo 下载地址：https://nodejs.org/
    pause
    exit /b 1
)

echo Node.js: %NODE_PATH%
echo 正在启动服务...
echo.

cd /d "%~dp0"

%NODE_PATH% app.js

pause
