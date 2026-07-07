# 从 Excel 重新生成 site.json
# 用法: .\build.ps1
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $root

$xlsx = Get-ChildItem -Filter "*.xlsx" | Where-Object { -not $_.Name.StartsWith('~$') } | Select-Object -First 1
if (-not $xlsx) { throw "未找到 xlsx 数据文件" }

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$wb = $excel.Workbooks.Open($xlsx.FullName)

$headers = @()
$records = @()
$metaLine = ''
$countLine = ''

foreach ($ws in $wb.Worksheets) {
    $used = $ws.UsedRange
    for ($r = 1; $r -le $used.Rows.Count; $r++) {
        $row = @()
        for ($c = 1; $c -le $used.Columns.Count; $c++) {
            $row += [string]$ws.Cells.Item($r, $c).Text
        }
        if ($r -eq 1 -and $row[0] -match '统计') { $metaLine = $row[0] }
        if ($r -eq 2 -and $row[0] -match '共') { $countLine = $row[0] }
        if ($row[0] -eq '股票代码') {
            $headers = $row
            continue
        }
        if ($headers.Count -gt 0 -and $row[0] -match '^\d{6}') {
            $obj = [ordered]@{}
            for ($i = 0; $i -lt $headers.Count; $i++) {
                $key = $headers[$i]
                $val = if ($i -lt $row.Count) { $row[$i] } else { '' }
                switch ($key) {
                    '股票代码' { $obj['code'] = $val }
                    '股票名称' { $obj['name'] = $val }
                    '轮次' { $obj['round'] = [int]$val }
                    '首次披露控股权转让方案时间' { $obj['firstDisclosure'] = $val }
                    '本协议披露/签署时间' { $obj['signDate'] = $val }
                    '过户登记完成时间' { $obj['doneDate'] = $val }
                    '转让方' { $obj['transferor'] = $val }
                    '受让方' { $obj['transferee'] = $val }
                    '部分控制权转让还是控制权转让' { $obj['transferType'] = $val }
                    '变动比例' { $obj['ratio'] = $val }
                    '协议类型' { $obj['agreeType'] = $val }
                    '协议核心内容与目的' { $obj['core'] = $val }
                    '备注' { $obj['note'] = $val }
                    '变更方式' { $obj['method'] = $val }
                    '最后协议转让时间' { $obj['lastProtocol'] = $val }
                    '首次披露至本协议完成天数' {
                        $obj['daysFirstToDone'] = if ($val) { [int]$val } else { $null }
                    }
                    '距上一轮协议间隔天数' {
                        $obj['daysSincePrev'] = if ($val) { [int]$val } else { $null }
                    }
                }
            }
            $records += [pscustomobject]$obj
        }
    }
}

$wb.Close($false)
$excel.Quit()
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null

$companies = $records | Group-Object code | ForEach-Object {
    $items = $_.Group
    $first = $items[0]
  [ordered]@{
        code = $_.Name
        name = $first.name
        rounds = $items.Count
        transferType = ($items | ForEach-Object { $_.transferType } | Select-Object -Unique) -join '→'
        method = ($items | ForEach-Object { $_.method } | Select-Object -Unique) -join ' / '
        firstDisclosure = ($items | Select-Object -First 1).firstDisclosure
        lastDone = ($items | Where-Object { $_.doneDate -notmatch '尚未|未完成' } | Select-Object -Last 1).doneDate
        summary = ($items | Select-Object -Last 1).core
        tags = @('多轮协议')
    }
}

$totalCompanies = ($records | Select-Object -ExpandProperty code -Unique).Count
$out = [ordered]@{
    meta = [ordered]@{
        title = 'A股多轮协议转让研究库 | 两期协议过户案例统计与控制权变更科普'
        shortTitle = 'A股多轮协议转让研究库'
        description = '面向投行、法务与产业投资机构的A股多轮协议转让科普平台。收录分两期协议过户、协议转让+表决权安排等控转案例。'
        keywords = 'A股协议转让,多轮协议转让,两期协议过户,控制权变更,股权转让,表决权放弃,权益变动,协议转让案例'
        generated = (Get-Date -Format 'yyyy-MM-dd')
        period = if ($countLine -match '(\d{4}-\d{2}-\d{2}\s*至\s*\d{4}-\d{2}-\d{2})') { $Matches[1] } else { '2024至今' }
        totalRecords = $records.Count
        totalCompanies = $totalCompanies
        dataSource = $xlsx.Name
    }
    glossary = @(
        @{ term='多轮协议转让'; slug='multi-round'; summary='同一控转方案下通过两次及以上协议分批过户。'; points=@('常见于分期资金与合规安排','可搭配表决权放弃/委托','关注轮次间隔天数') }
        @{ term='协议转让+表决权放弃'; slug='agreement-vote-waiver'; summary='第一期过户同时让渡剩余表决权，提前锁定控制权。'; points=@('典型：10%-15%过户+放弃表决权','第二期再过户至控股','关注要约与一致行动') }
    )
    companies = @($companies)
    records = @($records)
}

$outDir = Join-Path $root 'assets\data'
New-Item -ItemType Directory -Force -Path $outDir | Out-Null
$out | ConvertTo-Json -Depth 10 | Out-File (Join-Path $outDir 'site.json') -Encoding utf8
Write-Host "已生成 assets/data/site.json（$($records.Count) 条记录，$totalCompanies 家公司）"
