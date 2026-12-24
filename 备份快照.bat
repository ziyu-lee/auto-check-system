@echo off
chcp 65001 >nul
title 自动点检系统 - 备份快照
cd /d %~dp0
echo ============================================
echo   正在创建修改前快照备份...
echo ============================================
python backup_snapshot.py
echo.
echo 回退方法：把 backup\时间戳\ 里的文件复制回项目对应位置即可。
pause
