@echo off
cd /d "%~dp0"
git add index.html data
git commit -m "Update stock loss profiling data"
git push
echo.
echo Published. GitHub Pages updates in about 1 minute.
pause
