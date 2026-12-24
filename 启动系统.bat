@echo off
chcp 65001 >nul
cd /d %~dp0
echo ============================================
echo   自动点检系统 - 一键启动
echo ============================================
"python" launcher.py start
pause
