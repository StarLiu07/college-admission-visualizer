@echo off
chcp 65001 >nul
set PYTHONUTF8=1
set PYTHONIOENCODING=utf-8
cd /d "%~dp0"
python generate_map.py
if errorlevel 1 (
  echo Generate failed.
  pause
  exit /b 1
)
echo.
git add -A
git commit -m "update admission data %date% %time%" 2>nul
if errorlevel 1 echo No changes to commit.
echo.
pause
