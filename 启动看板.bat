@echo off
chcp 65001 >nul
cd /d "%~dp0"
set "PY=C:\Users\Administrator\.dsh\dsh-runtimes\dsh-primary-runtime\dependencies\python\python.exe"
if not exist "%PY%" set "PY=python"
echo 正在启动《消费与宏观数据看板》本地服务 (http://127.0.0.1:8765)...
"%PY%" server.py --port 8765 --open
pause
