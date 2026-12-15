@echo off
cd /d "%~dp0"
set PY=py
where py >nul 2>nul || set PY=python
echo Building the real data from Stock Loss CSVs + MySQL + Dim workbook.
echo It asks for the MySQL password (not saved).
%PY% build_stockloss_data.py
if errorlevel 1 (echo BUILD FAILED - take a screenshot of this window and send it to me. & pause & exit /b 1)
echo.
set /p ANS=Publish to GitHub now? (Y/N): 
if /i "%ANS%"=="Y" call publish.bat
pause
