@echo off
chcp 65001 >nul
cd /d %~dp0
echo ============================================
echo   自动点检系统 - 停止服务（释放文件夹）
echo ============================================
echo 正在停止所有服务并清理残留进程（含 Excel 重算实例）...
echo.
"python" launcher.py stop
echo.
echo 如果文件夹仍被占用，请同时关闭：
echo   1. 资源管理器中打开的「autodianjian」目录窗口
echo   2. 停在项目目录里的终端 / 命令行窗口
echo   3. VS Code 等编辑器
pause

