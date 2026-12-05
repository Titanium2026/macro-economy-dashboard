@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo ============================================================
echo  月度宏观数据一键更新
echo  时间: %date% %time%
echo ============================================================
echo.
"C:\Users\tiger\.workbuddy\binaries\python\envs\macro_env\Scripts\python.exe" run_pipeline.py
echo.
echo 更新流程结束，按任意键关闭...
pause >nul
