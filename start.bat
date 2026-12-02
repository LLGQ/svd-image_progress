@echo off
setlocal
chcp 65001 >nul
cd /d "%~dp0"
title SVD Image Compression - experiment / plots / report

echo ============================================================
echo  SVD image compression: experiment -^> plots -^> report
echo  (one command keeps figures, tables and the report in sync)
echo ============================================================
echo.

set "PY=C:\Users\Administrator\miniconda3\envs\yolov8\python.exe"
if not exist "%PY%" set "PY=python"

"%PY%" "%~dp0src\run_all.py" %*
set "CODE=%ERRORLEVEL%"

echo.
if "%CODE%"=="0" echo Done. See results\ and report\ folders for updated outputs.
if not "%CODE%"=="0" echo FAILED with exit code %CODE%. Read the messages above.
echo.
pause
endlocal
