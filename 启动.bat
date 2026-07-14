@echo off
chcp 65001 >nul 2>&1
cd /d "%~dp0"
if exist "%~dp0python_embed\pythonw.exe" (
  "%~dp0python_embed\pythonw.exe" "%~dp0launcher.py"
) else (
  python "%~dp0app.py"
)
