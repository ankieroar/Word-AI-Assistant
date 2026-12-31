@echo off
setlocal
cd /d "%~dp0"

set "PY=C:\Users\HP\AppData\Local\Python\bin\pythonw.exe"
if not exist "%PY%" set "PY=C:\Users\HP\AppData\Local\Python\bin\python3.exe"
if not exist "%PY%" set "PY=pythonw"

start "" "%PY%" "%~dp0app.py" %*
