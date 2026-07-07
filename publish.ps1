# 生成可公网部署的静态包，并写入正式 SEO 地址（供搜索引擎收录）
param(
  [Parameter(Mandatory = $true)]
  [string]$BaseUrl,
  [string]$OutDir = ''
)

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
if (-not $OutDir) { $OutDir = Join-Path $root 'dist' }

if ($BaseUrl -notmatch '^https?://') { throw "BaseUrl 须以 http:// 或 https:// 开头" }
$BaseUrl = $BaseUrl.TrimEnd('/') + '/'

Write-Host "发布地址: $BaseUrl" -ForegroundColor Cyan

# 先从 Excel 刷新数据
& (Join-Path $root 'build.ps1') | Out-Null

if (Test-Path $OutDir) { Remove-Item $OutDir -Recurse -Force }
New-Item -ItemType Directory -Path $OutDir -Force | Out-Null

$copyItems = @('index.html', 'favicon.svg', 'robots.txt', 'sitemap.xml', 'site.webmanifest', 'assets')
foreach ($item in $copyItems) {
  $src = Join-Path $root $item
  if (Test-Path $src) {
    Copy-Item $src (Join-Path $OutDir $item) -Recurse -Force
  }
}

# 更新 index.html 中的 canonical / og / schema
$indexPath = Join-Path $OutDir 'index.html'
$html = Get-Content $indexPath -Raw -Encoding UTF8
$html = $html -replace '<link rel="canonical" href="[^"]*"', "<link rel=`"canonical`" href=`"$BaseUrl`""
$html = $html -replace '(<meta property="og:url" content=")[^"]*(")', "`${1}$BaseUrl`${2}"
if ($html -notmatch 'og:url') {
  $html = $html -replace '(<meta property="og:description"[^>]+>)', "`$1`n  <meta property=`"og:url`" content=`"$BaseUrl`" />"
}
$html = $html -replace '"url":\s*"[^"]*"', "`"url`": `"$BaseUrl`""
$html = $html -replace '"target":\s*"[^"]*\{search_term_string\}"', "`"target`": `"${BaseUrl}?q={search_term_string}`""
Set-Content $indexPath $html -Encoding UTF8 -NoNewline

# 更新 sitemap
$sitemapPath = Join-Path $OutDir 'sitemap.xml'
$sitemap = @"
<?xml version="1.0" encoding="UTF-8"?>
<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">
  <url>
    <loc>$BaseUrl</loc>
    <changefreq>weekly</changefreq>
    <priority>1.0</priority>
  </url>
</urlset>
"@
Set-Content $sitemapPath $sitemap -Encoding UTF8

# 更新 robots.txt 中的 Sitemap 绝对地址
$robotsPath = Join-Path $OutDir 'robots.txt'
@"
User-agent: *
Allow: /

Sitemap: ${BaseUrl}sitemap.xml
"@ | Set-Content $robotsPath -Encoding UTF8

# 写入部署配置
@{
  baseUrl = $BaseUrl
  published = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')
} | ConvertTo-Json | Set-Content (Join-Path $OutDir 'assets\data\site-config.json') -Encoding UTF8

Write-Host ""
Write-Host "  已生成公网部署包: $OutDir" -ForegroundColor Green
Write-Host ""
Write-Host "  === 部署方式（任选其一）===" -ForegroundColor Yellow
Write-Host ""
Write-Host "  [A] GitHub Pages（推荐，可被搜索引擎收录）" -ForegroundColor Cyan
Write-Host "      1. 在 GitHub 新建仓库，将 dist 目录内容推送到 gh-pages 分支或 main/docs"
Write-Host "      2. 仓库 Settings → Pages → 选择分支与 /(root)"
Write-Host "      3. 获得地址如 https://你的用户名.github.io/仓库名/"
Write-Host "      4. 用该地址重新运行: .\publish.ps1 -BaseUrl 'https://...'"
Write-Host ""
Write-Host "  [B] 云服务器 / 对象存储" -ForegroundColor Cyan
Write-Host "      将 dist 目录全部文件上传到 Nginx、OSS、COS 等静态托管"
Write-Host ""
Write-Host "  [C] 局域网（仅同一 WiFi，不能被百度/Google 收录）" -ForegroundColor Cyan
Write-Host "      管理员运行 .\setup-public.ps1 后执行 .\serve.ps1 -Public"
Write-Host ""
Write-Host "  === 提交搜索引擎（公网部署后）===" -ForegroundColor Yellow
Write-Host "  百度: https://ziyuan.baidu.com/  → 添加站点 → 提交 sitemap: ${BaseUrl}sitemap.xml"
Write-Host "  Google: https://search.google.com/search-console → 添加资源 → 提交站点地图"
Write-Host ""
Write-Host "  建议搜索关键词测试: A股多轮协议转让 / 两期协议过户 / 控制权变更案例" -ForegroundColor DarkGray
Write-Host ""
