@echo off
chcp 65001 >nul
cd /d "%~dp0"
"C:\Users\33551\AppData\Local\Programs\Python\Python313\python.exe" grade_analyzer_gui.py
if errorlevel 1 pause
