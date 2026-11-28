@echo off
chcp 65001 >nul
cd /d "%~dp0"
if exist "成绩分析系统.exe" (
    start "" "成绩分析系统.exe"
    exit /b
)
"C:\Users\33551\AppData\Local\Programs\Python\Python313\python.exe" grade_analyzer_gui.py
if errorlevel 1 pause
