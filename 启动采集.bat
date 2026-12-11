@echo off
chcp 65001 >nul
title 58同城二手房采集器 - 零Token脚本
cd /d "%~dp0"

set "PY=C:\Users\Administrator\.workbuddy\binaries\python\versions\3.13.12\python.exe"
if not exist "%PY%" set "PY=python"

echo ==================================================
echo  启动前请确认 config.json 的城市地图已设置好
echo  翻页：结果多于一页时自动翻页（pagination.enabled）
echo  反爬：单线程 / 每页一次 / 随机间隔 / 不狂重试
echo ==================================================
echo.

"%PY%" run.py

echo.
echo 任务结束。若窗口一闪而过，请用命令行运行 run.py 查看错误。
pause
