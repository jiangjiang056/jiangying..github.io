#Requires -Version 5.1
# =====================================================================
# s1b_mtm.ps1  MTM 创建量统计（单一数据源）-> 看板\data_mtm.json
#
#   数据源  D:\来酷项目管理\MTM-数据库.xlsx · 查询1
#   第 1 步 按「materialcode」去重（保留首次出现）
#   第 2 步 在去重结果中筛 project_type=来酷 且 material_type=MTM
#   第 3 步 统计 materialcode 个数，并按创建年月归月（s4_created_date，
#           缺失时退回 filled_date），再汇总到年 / 月
#   源表全程只读，不修改任何原始文件。
# =====================================================================
$ErrorActionPreference = 'Stop'
$Base   = 'D:\来酷项目管理\业务量'
$OutDir = Join-Path $Base '看板'
if (-not (Test-Path -LiteralPath $OutDir)) { New-Item -ItemType Directory -Path $OutDir -Force | Out-Null }
$SrcFile  = 'D:\来酷项目管理\MTM-数据库.xlsx'
$SrcSheet = '查询1'
$P2Type   = '来酷'
$P2Mat    = 'MTM'

function Get-Optional {
    param($v)
    if ($null -eq $v) { return '' }
    return ([string]$v).Trim()
}
# 统一把单元格值转成 yyyyMM：支持日期、Excel 序列号、yyyyMM/yyyy-MM 文本、yyyy/m/d 文本
function Conv-YM {
    param($v)
    if ($null -eq $v) { return '' }
    if ($v -is [datetime]) { return $v.ToString('yyyyMM') }
    $s = ([string]$v).Trim()
    if ($s -eq '') { return '' }
    $d = [datetime]::MinValue
    if ([datetime]::TryParse($s, [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::None, [ref]$d)) {
        return $d.ToString('yyyyMM')
    }
    $num = 0.0
    if ([double]::TryParse($s, [ref]$num)) {
        if ($num -ge 20000 -and $num -le 80000) { try { return [datetime]::FromOADate($num).ToString('yyyyMM') } catch { return '' } }
        $i = [int]$num
        if ($i -ge 190001 -and $i -le 210012 -and ($i % 100) -ge 1 -and ($i % 100) -le 12) { return [string]$i }
    }
    return ''
}
# 在表头行按名称定位列（返回 0 = 未找到）
function ColOfRow {
    param($values, $rowIndex, $names)
    $c = $values.GetLength(1)
    foreach ($nm in $names) {
        for ($i = 1; $i -le $c; $i++) {
            if ((Get-Optional $values[$rowIndex, $i]) -eq $nm) { return $i }
        }
    }
    return 0
}

$all   = [ordered]@{}   # 去重后编码 -> @{ type; mat; ymS4; ym }
$codes = [ordered]@{}   # 筛选后编码 -> 归月
$rowsRaw = 0; $blank = 0; $fallback = 0; $noDate = 0; $dataRows = 0

Write-Host ('[s1b] 读取 MTM-数据库.xlsx · ' + $SrcSheet + '（只读）...') -ForegroundColor Cyan
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false
try {
    $wb = $xl.Workbooks.Open($SrcFile, 0, $true)
    $ws = $null
    foreach ($w in $wb.Worksheets) { if ($w.Name -eq $SrcSheet) { $ws = $w } }
    if ($null -eq $ws) { throw ('MTM-数据库.xlsx 缺少工作表「' + $SrcSheet + '」') }
    $n = [int]$ws.UsedRange.Rows.Count
    $c = [int]$ws.UsedRange.Columns.Count
    if ($n -lt 1) { throw '查询1 没有数据行' }
    $dataRows = $n - 1
    $hdr = $ws.Range($ws.Cells(1, 1), $ws.Cells(1, $c)).Value2
    $dCode = ColOfRow $hdr 1 @('materialcode', 'material_code')
    $dType = ColOfRow $hdr 1 @('project_type')
    $dMat  = ColOfRow $hdr 1 @('material_type')
    $dS4   = ColOfRow $hdr 1 @('s4_created_date')
    $dFill = ColOfRow $hdr 1 @('filled_date')
    if ($dCode -le 0 -or $dType -le 0 -or $dMat -le 0) { throw '查询1 缺少必需表头：materialcode / project_type / material_type' }
    Write-Host ("[s1b]   表头: materialcode={0} project_type={1} material_type={2} s4_created_date={3} filled_date={4} 数据行={5}" -f `
            $dCode, $dType, $dMat, $dS4, $dFill, ($n - 1)) -ForegroundColor DarkGray
    $v = $ws.Range($ws.Cells(2, 1), $ws.Cells($n, $c)).Value2
    for ($r = 1; $r -le ($n - 1); $r++) {
        $tp = Get-Optional $v[$r, $dType]
        $mt = Get-Optional $v[$r, $dMat]
        if ($tp -eq $P2Type -and $mt -eq $P2Mat) { $rowsRaw++ }        # 审计：去重前命中行
        $code = Get-Optional $v[$r, $dCode]
        if ($code -eq '') { $blank++; continue }
        if ($all.Contains($code)) { continue }                         # 第 1 步：按 materialcode 去重（保留首次出现）
        $ymS = ''
        if ($dS4 -gt 0) { $ymS = [string](Conv-YM $v[$r, $dS4]) }
        $ymF = ''
        if ($dFill -gt 0) { $ymF = [string](Conv-YM $v[$r, $dFill]) }
        $ym = $ymS
        if ($ym -eq '') { $ym = $ymF }
        $all[$code] = [pscustomobject]@{ type = $tp; mat = $mt; ymS4 = $ymS; ym = $ym }
    }
    $wb.Close($false)
}
finally {
    $xl.Quit(); [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}

# 第 2 步：去重后的编码里筛 project_type=来酷 且 material_type=MTM
foreach ($k in $all.Keys) {
    $o = $all[$k]
    if ($o.type -ne $P2Type -or $o.mat -ne $P2Mat) { continue }
    $codes[$k] = [string]$o.ym
    if ($o.ymS4 -eq '' -and $o.ym -ne '') { $fallback++ }
}
# ---------------- 第 3 步：归月 / 归年 ----------------
$monthCount = [ordered]@{}
foreach ($k in $codes.Keys) {
    $ym = [string]$codes[$k]
    if ($ym -eq '') { $noDate++; continue }
    if (-not $monthCount.Contains($ym)) { $monthCount[$ym] = 0 }
    $monthCount[$ym] = $monthCount[$ym] + 1
}
$months = @($monthCount.Keys | Sort-Object)
$yearMap = [ordered]@{}
foreach ($m in $months) {
    $y = $m.Substring(0, 4)
    if (-not $yearMap.Contains($y)) { $yearMap[$y] = [ordered]@{ n = 0; months = 0 } }
    $yearMap[$y].n += $monthCount[$m]
    $yearMap[$y].months++
}

$ruleText = ('MTM 创建量口径（单一数据源）：仅取「D:\来酷项目管理\MTM-数据库.xlsx · 查询1」，第 1 步按「materialcode」去重（保留首次出现），' +
    '第 2 步在去重结果中筛 project_type=来酷 且 material_type=MTM，第 3 步统计 materialcode 个数；' +
    '年月按该编码的 s4_created_date 归月（缺失时退回 filled_date），再汇总到年 / 月')

$mtm = [ordered]@{
    generatedAt = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
    ruleText    = $ruleText
    source      = [ordered]@{
        file = (Split-Path -Leaf $SrcFile); path = $SrcFile; sheet = $SrcSheet
        filter = ('project_type=' + $P2Type + ' 且 material_type=' + $P2Mat)
        metric = 'materialcode（先去重再筛选）'
        uniqueInFile = $all.Count; dataRows = $dataRows; rowsRaw = $rowsRaw; rows = $codes.Count
        blankCode = $blank; fallback = $fallback; noDate = $noDate
    }
    months   = $months
    monthMap = $monthCount
    yearMap  = $yearMap
    totals   = [ordered]@{
        total = $codes.Count; dataRows = $dataRows; rowsRaw = $rowsRaw; uniqueInFile = $all.Count
        blankCode = $blank; fallback = $fallback; noDate = $noDate
    }
}
$mtm | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath (Join-Path $OutDir 'data_mtm.json') -Encoding UTF8

Write-Host ("[s1b] 完成: MTM 创建量 {0} 个（全表去重后 {1} 个编码，去重前命中 {2} 行），覆盖 {3} 个月" -f `
        $codes.Count, $all.Count, $rowsRaw, $months.Count) -ForegroundColor Green
Write-Host ('[s1b] 年度: ' + ((@($yearMap.Keys) | ForEach-Object { "$_=$($yearMap[$_].n)" }) -join ' ')) -ForegroundColor DarkGray
Write-Host ("[s1b] 归月回退: s4_created_date 缺失改用 filled_date -> {0} 个编码；月份缺失 {1} 个" -f $fallback, $noDate) -ForegroundColor DarkGray
