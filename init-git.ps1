# 在目前資料夾初始化 Git repo，並做第一次 commit
# 使用方式：在 PowerShell 以 .\init-git.ps1 執行

param(
    [string]$RepoPath = $PSScriptRoot
)

Set-Location $RepoPath

if (Test-Path ".git") {
    Write-Host "已有 Git repo，跳過 init。" -ForegroundColor Yellow
} else {
    git init
    Write-Host "Git repo 已建立。" -ForegroundColor Green
}

git add .gitignore
if (Test-Path "src") { git add src/ }
git add "*.bas" -ErrorAction SilentlyContinue

$status = git status --short
if ($status) {
    git commit -m "init: 加入 VBATools 匯出匯入巨集"
    Write-Host "初始 commit 完成。" -ForegroundColor Green
} else {
    Write-Host "沒有新檔案需要 commit。" -ForegroundColor Yellow
}
