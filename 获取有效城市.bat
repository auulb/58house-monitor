@echo off
chcp 65001 >nul
title GetCity - 生成有效城市地图（零Token）
cd /d "%~dp0"

set "PY=C:\Users\Administrator\.workbuddy\binaries\python\versions\3.13.12\python.exe"
if not exist "%PY%" set "PY=python"

echo ==================================================
echo  GetCity：筛选有搜索结果的城市
echo  条件：总价8万以下 / 精装修 / 普通住宅 / 面积降序 / 第一页
echo  反爬：单线程 / 每城一次 / 随机间隔 / 长休息 / 遇验证立即停
echo  输出：ConfigRightCity.json
echo ==================================================
echo.

"%PY%" GetCity.py

echo.
echo 任务结束。若窗口一闪而过，请用命令行运行 GetCity.py 查看错误。
pause
