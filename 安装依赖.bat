@echo off
chcp 65001 >nul
echo 正在安装依赖，请稍候...
cd /d "%~dp0"
call npm install
echo.
echo 安装完成！请双击启动工具.bat运行。
pause
