$gitCmdDir = "$env:LOCALAPPDATA\Microsoft\WinGet\Packages\Git.MinGit_Microsoft.Winget.Source_8wekyb3d8bbwe\cmd"
if (Test-Path $gitCmdDir) {
    $env:Path = "$gitCmdDir;" + $env:Path
}
Set-Location "C:\Users\Aayush\.gemini\antigravity\scratch\excel-visualizer"

Write-Host "==========================================" -ForegroundColor Cyan
Write-Host " ExcelGraph Studio - Push to GitHub" -ForegroundColor Cyan
Write-Host "==========================================" -ForegroundColor Cyan

Write-Host "`n[1/2] Pushing 'main' branch to GitHub..." -ForegroundColor Yellow
git push -u origin main

Write-Host "`n[2/2] Pushing 'dev' branch to GitHub..." -ForegroundColor Yellow
git push -u origin dev

Write-Host "`nSuccessfully pushed main and dev to https://github.com/Aayush20031/excel-graph-studio!" -ForegroundColor Green
