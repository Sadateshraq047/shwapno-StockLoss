@echo off
cd /d "%~dp0"
set PY=py
where py >nul 2>nul || set PY=python
echo Installing the Python packages (only needed once)...
%PY% -m pip install pandas openpyxl pymysql
echo.
echo Making DEMO data so you can look at the dashboard now...
%PY% make_demo_data.py
echo.
echo DONE. Now double-click open_dashboard.bat
pause
