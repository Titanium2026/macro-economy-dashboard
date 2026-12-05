@echo off
chcp 65001 >nul
cd /d "%~dp0"
set "PY=C:\Users\tiger\.workbuddy\binaries\python\envs\macro_env\Scripts\python.exe"
if not exist "%PY%" set "PY=python"
echo ============================================================
echo  宏观看板 - 启动本地服务 + 公网隧道
echo  保持此窗口打开，线上即可调用本地"更新月度数据"接口
echo  按 Ctrl+C 可安全关闭
echo ============================================================
echo.
"%PY%" start_tunnel.py
echo.
echo 已退出，按任意键关闭窗口...
pause >nul
