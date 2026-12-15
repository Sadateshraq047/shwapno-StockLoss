@echo off
cd /d "%~dp0"
echo WARNING: a free GitHub account needs a PUBLIC repository for Pages, so the data in the data folder becomes PUBLIC.
set /p OK=Type YES to continue: 
if /i not "%OK%"=="YES" exit /b
set /p URL=Paste your empty GitHub repo URL (https://github.com/NAME/REPO.git): 
git init
git branch -M main
git add index.html data .gitignore
git commit -m "First publish"
git remote add origin %URL%
git push -u origin main
echo.
echo Now on GitHub: Settings - Pages - Branch main, folder / (root) - Save.
pause
