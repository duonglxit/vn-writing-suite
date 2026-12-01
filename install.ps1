param(
    [string]$RepoUrl = "https://github.com/duonglxit/vn-writing-suite.git"
)

$ErrorActionPreference = "Stop"
$TargetDir = Join-Path $env:USERPROFILE ".gemini\config\plugins\vn-writing-suite"

if (Test-Path (Join-Path $TargetDir ".git")) {
    Write-Host "Dang cap nhat vn-writing-suite..." -ForegroundColor Cyan
    git -C $TargetDir pull
} elseif (Test-Path $TargetDir) {
    Write-Error "Thu muc '$TargetDir' da ton tai nhung khong phai Git repo. Hay xoa hoac doi ten truoc khi cai."
} else {
    Write-Host "Dang tai vn-writing-suite ve '$TargetDir'..." -ForegroundColor Cyan
    git clone $RepoUrl $TargetDir
}

$ReqFile = Join-Path $TargetDir "requirements.txt"
if (Test-Path $ReqFile) {
    Write-Host "Dang cai dat thu vien Python..." -ForegroundColor Cyan
    pip install -r $ReqFile
}

Write-Host "Hoan tat! Mo lai Antigravity de su dung/cap nhat plugin." -ForegroundColor Green
