# 一次性配置：允许本机对外提供网站访问（局域网 / 公网 IP）
# 需以管理员身份运行 PowerShell
param([int]$Port = 8780)

$isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if (-not $isAdmin) {
  Write-Host "请以管理员身份运行此脚本。" -ForegroundColor Red
  exit 1
}

$url = "http://+:$Port/"
$existing = netsh http show urlacl | Select-String "http://\+:$Port/"
if (-not $existing) {
  netsh http add urlacl url=$url user=Everyone | Out-Null
  Write-Host "  已注册 URL 监听: $url" -ForegroundColor Green
} else {
  Write-Host "  URL 监听已存在: $url" -ForegroundColor DarkGray
}

$ruleName = "A股多轮协议转让网站-$Port"
$fw = Get-NetFirewallRule -DisplayName $ruleName -ErrorAction SilentlyContinue
if (-not $fw) {
  New-NetFirewallRule -DisplayName $ruleName -Direction Inbound -LocalPort $Port -Protocol TCP -Action Allow | Out-Null
  Write-Host "  已添加防火墙入站规则（端口 $Port）" -ForegroundColor Green
} else {
  Write-Host "  防火墙规则已存在" -ForegroundColor DarkGray
}

Write-Host ""
Write-Host "  下一步：在本目录运行" -ForegroundColor Yellow
Write-Host "    .\serve.ps1 -Public" -ForegroundColor Cyan
Write-Host ""
Write-Host "  同一 WiFi/局域网内的其他电脑，用浏览器打开脚本显示的局域网地址即可访问。" -ForegroundColor DarkGray
Write-Host "  若需被百度/Google 关键词检索，请运行 .\publish.ps1 部署到公网（见脚本说明）。" -ForegroundColor DarkGray
Write-Host ""
