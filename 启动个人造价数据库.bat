@echo off
cd /d "%~dp0"
start "" "http://127.0.0.1:8765"
"C:\Users\35715\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe" app.py
