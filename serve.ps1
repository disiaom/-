# 静态站点服务器 · 支持本机与局域网访问
param(
  [int]$Port = 8780,
  [switch]$Public
)

$root = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $root

$mime = @{
  '.html' = 'text/html; charset=utf-8'
  '.htm'  = 'text/html; charset=utf-8'
  '.css'  = 'text/css; charset=utf-8'
  '.js'   = 'application/javascript; charset=utf-8'
  '.json' = 'application/json; charset=utf-8'
  '.xml'  = 'application/xml; charset=utf-8'
  '.txt'  = 'text/plain; charset=utf-8'
  '.svg'  = 'image/svg+xml'
  '.ico'  = 'image/x-icon'
  '.webmanifest' = 'application/manifest+json; charset=utf-8'
}

function Get-Mime([string]$path) {
  $ext = [System.IO.Path]::GetExtension($path).ToLower()
  if ($mime.ContainsKey($ext)) { return $mime[$ext] }
  return 'application/octet-stream'
}

function Resolve-SafePath([string]$rel) {
  if ([string]::IsNullOrWhiteSpace($rel)) { return Join-Path $root 'index.html' }
  $rel = [System.Uri]::UnescapeDataString($rel.TrimStart('/')).Replace('/', '\')
  $full = [System.IO.Path]::GetFullPath((Join-Path $root $rel))
  if (-not $full.StartsWith($root, [StringComparison]::OrdinalIgnoreCase)) { return $null }
  return $full
}

function Get-LanAddresses {
  Get-NetIPAddress -AddressFamily IPv4 -ErrorAction SilentlyContinue |
    Where-Object {
      $_.IPAddress -notlike '127.*' -and
      $_.IPAddress -notlike '169.254.*' -and
      $_.PrefixOrigin -ne 'WellKnown'
    } |
    Select-Object -ExpandProperty IPAddress -Unique
}

$bindHost = if ($Public) { '+' } else { '127.0.0.1' }
$url = "http://${bindHost}:$Port/"

$listener = New-Object System.Net.HttpListener
try {
  $listener.Prefixes.Add($url)
  $listener.Start()
} catch {
  if ($Public) {
    Write-Host ""
    Write-Host "  公网/局域网绑定失败。请以管理员运行：" -ForegroundColor Red
    Write-Host "    .\setup-public.ps1" -ForegroundColor Yellow
    Write-Host ""
    Write-Host "  回退到仅本机访问…" -ForegroundColor DarkGray
    $bindHost = '127.0.0.1'
    $url = "http://${bindHost}:$Port/"
    $listener = New-Object System.Net.HttpListener
    $listener.Prefixes.Add($url)
    $listener.Start()
    $Public = $false
  } else { throw }
}

Write-Host ""
Write-Host "  A股多轮协议转让研究库 · Web 服务" -ForegroundColor Cyan
Write-Host "  本机访问:  http://127.0.0.1:$Port/" -ForegroundColor Green
if ($Public) {
  $ips = @(Get-LanAddresses)
  if ($ips.Count -gt 0) {
    Write-Host "  局域网访问（其他电脑用浏览器打开）:" -ForegroundColor Green
    foreach ($ip in $ips) {
      Write-Host "    http://${ip}:$Port/" -ForegroundColor Green
    }
  } else {
    Write-Host "  局域网:   http://<本机IP>:$Port/" -ForegroundColor Green
  }
  Write-Host "  提示: 其他电脑须在同一局域网；路由器需允许设备互访" -ForegroundColor DarkGray
}
Write-Host "  站点地图: http://127.0.0.1:$Port/sitemap.xml" -ForegroundColor DarkGray
Write-Host "  按 Ctrl+C 停止" -ForegroundColor DarkGray
Write-Host ""

try {
  while ($listener.IsListening) {
    $ctx = $listener.GetContext()
    $req = $ctx.Request
    $res = $ctx.Response
    $bytes = [byte[]]@()

    $path = Resolve-SafePath $req.Url.LocalPath.TrimStart('/')

    if (-not $path -or -not (Test-Path $path)) {
      $res.StatusCode = 404
      $bytes = [Text.Encoding]::UTF8.GetBytes('404 Not Found')
    }
    elseif (Test-Path $path -PathType Container) {
      $index = Join-Path $path 'index.html'
      if (Test-Path $index) { $path = $index }
      else {
        $res.StatusCode = 404
        $bytes = [Text.Encoding]::UTF8.GetBytes('404 Not Found')
        $path = $null
      }
    }

    if ($path -and (Test-Path $path -PathType Leaf)) {
      $bytes = [System.IO.File]::ReadAllBytes($path)
      $res.ContentType = Get-Mime $path
      $res.StatusCode = 200
    }

    $res.AddHeader('Access-Control-Allow-Origin', '*')
    $res.AddHeader('X-Content-Type-Options', 'nosniff')
    $res.ContentLength64 = $bytes.Length
    $res.OutputStream.Write($bytes, 0, $bytes.Length)
    $res.OutputStream.Close()
  }
}
finally {
  $listener.Stop()
  $listener.Close()
}
