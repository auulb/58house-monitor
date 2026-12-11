@echo off
chcp 65001 >nul
title GetMultiCity - 生成翻页城市地图（零Token）
cd /d "%~dp0"

set "PY=C:\Users\Administrator\.workbuddy\binaries\python\versions\3.13.12\python.exe"
if not exist "%PY%" set "PY=python"

echo ==================================================
echo  GetMultiCity：筛选搜索结果大于 50 条的城市
echo  为 run.py 翻页采集准备城市地图
echo  默认直接读 ConfigRightCity.json，零网络请求
echo  输出：ConfigMultiPageCity.json
echo ==================================================
echo.

"%PY%" GetMultiCity.py

echo.
echo 任务结束。若窗口一闪而过，请用命令行运行 GetMultiCity.py 查看错误。
pause
