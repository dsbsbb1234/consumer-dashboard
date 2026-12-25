@echo off
chcp 65001 >nul
cd /d "%~dp0"
set "PY=C:\Users\Administrator\.dsh\dsh-runtimes\dsh-primary-runtime\dependencies\python\python.exe"
if not exist "%PY%" set "PY=python"
echo 正在采集全部 24 路免费公开行情与宏观数据，并合并 manual_data.xlsx ...
"%PY%" fetch_data.py
echo.
pause
