#Requires -Version 5.1
# =====================================================================
# s1_volume.ps1  装机量底表 -> 月 x 二级节点（只读源文件）
# 口径：二级产品树 ∈ 白名单(Lecoo 笔记本/台式机/一体机) 且 不含 SMB、不含「来酷系列」，按统计年月求和
# 输出：看板\data_volume.json
# =====================================================================
$ErrorActionPreference = 'Stop'
$Base   = 'D:\来酷项目管理\业务量'
$OutDir = Join-Path $Base '看板'
if (-not (Test-Path -LiteralPath $OutDir)) { New-Item -ItemType Directory -Path $OutDir -Force | Out-Null }
$VolXlsx = Join-Path $Base '主机装机量_出库日期维度_Ex.xlsx'

# ---------- 口径配置 ----------
$IncludeNodes = @('Lecoo一体机','Lecoo台式机','Lecoo台式机DFC','Lecoo一体机DFC','Lecoo笔记本DFC')
$ExcludeNodes = @('来酷系列')      # 名称不含 lecoo，业务要求整体不纳入统计
$ExcludeKeys  = @('smb')
$IncludeKeys  = @('lecoo')

function Conv-Num {
    param($v)
    if ($null -eq $v) { return 0.0 }
    $d = 0.0
    if ([double]::TryParse(([string]$v), [ref]$d)) { return $d }
    return 0.0
}
function Get-Optional {
    param($v)
    if ($null -eq $v) { return '' }
    return ([string]$v).Trim()
}

Write-Host '[s1] 读取装机量底表（只读，39 万行，约 60 秒）...' -ForegroundColor Cyan
$byMonthNode = @{}; $monthTot = @{}; $nodeTot = @{}
$blankByYear = @{}; $allByYear = @{}; $blankQty = 0.0; $blankRows = 0
$extraNodes = @{}; $exRows = 0; $exQty = 0.0; $allRows = 0; $allQty = 0.0
$skipRows = 0; $skipQty = 0.0
$dfcQty = 0.0; $nonDfcQty = 0.0

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false
try {
    $wb = $xl.Workbooks.Open($VolXlsx, 0, $true)
    $ws = $wb.Worksheets.Item(1)
    $n = [int]$ws.UsedRange.Rows.Count
    $a = $ws.Range("A2:A$n").Value2
    $c = $ws.Range("C2:C$n").Value2
    $e = $ws.Range("E2:E$n").Value2
    $rows = $n - 1
    for ($i = 1; $i -le $rows; $i++) {
        $ym   = Get-Optional $a[$i,1]
        $q    = Conv-Num $c[$i,1]
        $node = Get-Optional $e[$i,1]
        $allRows++; $allQty += $q
        $y = ''
        if ($ym.Length -ge 4) { $y = $ym.Substring(0,4) }
        if ($allByYear.ContainsKey($y)) { $allByYear[$y]++ } else { $allByYear[$y] = 1 }

        if ($node -eq '') {
            $blankRows++; $blankQty += $q
            if ($blankByYear.ContainsKey($y)) { $blankByYear[$y]++ } else { $blankByYear[$y] = 1 }
            continue
        }
        $isEx = $false
        foreach ($k in $ExcludeKeys) { if ($node.ToLower().Contains($k)) { $isEx = $true; break } }
        if ($isEx) { $exRows++; $exQty += $q; continue }

        $isSkip = $false
        foreach ($nm in $ExcludeNodes) { if ($node -eq $nm) { $isSkip = $true; break } }
        if ($isSkip) { $skipRows++; $skipQty += $q; continue }

        $hit = $false
        foreach ($nm in $IncludeNodes) { if ($node -eq $nm) { $hit = $true; break } }
        if (-not $hit) {
            foreach ($k in $IncludeKeys) { if ($node.ToLower().Contains($k)) { $hit = $true; break } }
            if ($hit) { if ($extraNodes.ContainsKey($node)) { $extraNodes[$node]++ } else { $extraNodes[$node] = 1 } }
        }
        if (-not $hit) { continue }

        if (-not $byMonthNode.ContainsKey($ym)) { $byMonthNode[$ym] = @{} }
        $cur = $byMonthNode[$ym]
        if ($cur.ContainsKey($node)) { $cur[$node] = $cur[$node] + $q } else { $cur[$node] = $q }
        if ($monthTot.ContainsKey($ym)) { $monthTot[$ym] += $q } else { $monthTot[$ym] = $q }
        if ($nodeTot.ContainsKey($node)) { $nodeTot[$node] += $q } else { $nodeTot[$node] = $q }
        if ($node.ToLower().Contains('dfc')) { $dfcQty += $q } else { $nonDfcQty += $q }
    }
    $wb.Close($false)
}
finally {
    $xl.Quit(); [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}

$months = @($monthTot.Keys | Sort-Object)
$nodes  = @($IncludeNodes | Where-Object { $nodeTot.ContainsKey($_) })
foreach ($nk in $nodeTot.Keys) { if ($nodes -notcontains $nk) { $nodes += $nk } }

$matrix = @{}
foreach ($m in $months) {
    $row = @{}
    foreach ($nd in $nodes) {
        if ($byMonthNode[$m].ContainsKey($nd)) { $row[$nd] = $byMonthNode[$m][$nd] } else { $row[$nd] = 0 }
    }
    $matrix[$m] = $row
}

$lblYears = @{}
foreach ($y in ($allByYear.Keys | Sort-Object)) {
    $b = 0
    if ($blankByYear.ContainsKey($y)) { $b = $blankByYear[$y] }
    $lblYears[$y] = @{ totalRows = $allByYear[$y]; blankRows = $b }
}

$vol = [ordered]@{
    generatedAt = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
    sourceFile  = (Split-Path -Leaf $VolXlsx)
    ruleText    = '二级产品树 ∈ 白名单(Lecoo一体机/台式机/台式机DFC/一体机DFC/笔记本DFC) 且 不含 SMB；指标: 装机量(台)，按统计年月汇总'
    months      = $months
    nodes       = $nodes
    matrix      = $matrix
    monthTotals = $monthTot
    nodeTotals  = $nodeTot
    grandTotal  = (($monthTot.Values | Measure-Object -Sum).Sum)
    grandRows   = $allRows
    dfcQty      = $dfcQty
    nonDfcQty   = $nonDfcQty
    excluded    = @{ rows = $exRows; qty = $exQty; keys = @($ExcludeKeys) }
    excludedNodes = @{ nodes = @($ExcludeNodes); rows = $skipRows; qty = $skipQty }
    outsideWhitelist = $extraNodes
    blankTree   = @{ rows = $blankRows; qty = $blankQty; totalQty = $allQty; byYear = $lblYears }
}
$vol | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath (Join-Path $OutDir 'data_volume.json') -Encoding UTF8
Write-Host ("[s1] 完成: 月份 {0} 个 / 二级节点 {1} 个 / 合计 {2:N0} 台" -f $months.Count, $nodes.Count, $vol.grandTotal) -ForegroundColor Green
if ($skipRows -gt 0) { Write-Host ("[s1] 已排除节点 {0}: 行 {1} / 量 {2:N0} 台（不参与任何统计）" -f (($ExcludeNodes) -join ','), $skipRows, $skipQty) -ForegroundColor Yellow }
if ($extraNodes.Count -gt 0) { Write-Host ("[s1] 提示: 白名单外含关键词被纳入 -> " + (($extraNodes.Keys) -join ', ')) -ForegroundColor Yellow }
