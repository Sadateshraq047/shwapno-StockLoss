@echo off
cd /d "%~dp0"
set PY=py
where py >nul 2>nul || set PY=python
echo Dashboard server running. Browser opens in a moment. Close this window to stop it.
start "" http://localhost:8000/index.html
%PY% -m http.server 8000
