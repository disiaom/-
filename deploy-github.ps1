# 将 dist 部署到 GitHub Pages
# 用法示例:
#   .\deploy-github.ps1 -GitHubUser "你的用户名" -RepoName "agreement-transfer"
param(
  [Parameter(Mandatory = $true)]
  [string]$GitHubUser,
  [Parameter(Mandatory = $true)]
  [string]$RepoName,
  [switch]$UseMainBranch
)

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$baseUrl = "https://${GitHubUser}.github.io/${RepoName}/"

Write-Host ""
Write-Host "  目标地址: $baseUrl" -ForegroundColor Cyan
Write-Host ""

& (Join-Path $root 'publish.ps1') -BaseUrl $baseUrl | Out-Null

$dist = Join-Path $root 'dist'
Set-Location $dist

if (-not (Test-Path '.git')) {
  git init
  git branch -M main
}

git add -A
$status = git status --porcelain
if ($status) {
  git commit -m "发布 A股多轮协议转让研究库"
} else {
  Write-Host "  无新变更，跳过 commit" -ForegroundColor DarkGray
}

$remote = "https://github.com/${GitHubUser}/${RepoName}.git"
$hasOrigin = git remote get-url origin 2>$null
if (-not $hasOrigin) {
  git remote add origin $remote
} else {
  git remote set-url origin $remote
}

Write-Host ""
Write-Host "  === 接下来在 GitHub 网页完成 ===" -ForegroundColor Yellow
Write-Host "  1. 打开 https://github.com/new"
Write-Host "  2. Repository name 填: $RepoName"
Write-Host "  3. 选 Public，不要勾选 README（保持空仓库）"
Write-Host "  4. 点 Create repository"
Write-Host ""
Write-Host "  === 然后在本窗口执行推送 ===" -ForegroundColor Yellow
Write-Host "  git push -u origin main" -ForegroundColor Cyan
Write-Host ""
Write-Host "  === 开启 GitHub Pages ===" -ForegroundColor Yellow
Write-Host "  5. 仓库 → Settings → Pages"
Write-Host "  6. Build and deployment → Source 选 Deploy from a branch"
Write-Host "  7. Branch 选 main，Folder 选 / (root)，Save"
Write-Host "  8. 等待 1–3 分钟，访问: $baseUrl" -ForegroundColor Green
Write-Host ""
Write-Host "  === 提交搜索引擎 ===" -ForegroundColor Yellow
Write-Host "  百度: ${baseUrl}sitemap.xml"
Write-Host "  Google Search Console: 同上站点地图"
Write-Host ""
