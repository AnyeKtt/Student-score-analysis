@echo off
chcp 65001 >nul
cd /d "%~dp0"
"C:\Users\33551\AppData\Local\Programs\Python\Python313\python.exe" score_analysis.py
echo.
echo ========================================
echo 运行结束，图表已输出到 charts 目录。
echo ========================================
pause
