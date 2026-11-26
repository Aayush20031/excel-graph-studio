@echo off
echo ==========================================
echo  ExcelGraph Studio - Push to GitHub
echo ==========================================
set "PATH=%LOCALAPPDATA%\Microsoft\WinGet\Packages\Git.MinGit_Microsoft.Winget.Source_8wekyb3d8bbwe\cmd;%PATH%"
cd /d "C:\Users\Aayush\.gemini\antigravity\scratch\excel-visualizer"

echo Checking git version...
git --version

echo.
echo [1/2] Pushing 'main' branch to GitHub...
git push -u origin main

echo.
echo [2/2] Pushing 'dev' branch to GitHub...
git push -u origin dev

echo.
echo Done! Both branches are now synchronized with GitHub.
pause
