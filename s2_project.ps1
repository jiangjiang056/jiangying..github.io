#Requires -Version 5.1
# =====================================================================
# s2_project.ps1  来酷项目基础数据.xlsx -> 项目明细（只读源文件）
# 提取：项目名称/项目类型/产品品类/产品系列/ODM厂商/MTM型号/产品描述/
#       备件形式/SS上市日期/项目状态 + 主键(项目ID/序号) + 系统进度字段
# 输出：看板\data_project.json
# =====================================================================
$ErrorActionPreference = 'Stop'
$Base   = 'D:\来酷项目管理\业务量'
$OutDir = Join-Path $Base '看板'
if (-not (Test-Path -LiteralPath $OutDir)) { New-Item -ItemType Directory -Path $OutDir -Force | Out-Null }
$PrjXlsx = Join-Path $Base '来酷项目基础数据.xlsx'

function Conv-Date2 {
    param($v)
    if ($null -eq $v) { return '' }
    if ($v -is [double] -or $v -is [int] -or $v -is [decimal] -or $v -is [Int64]) {
        try { return [DateTime]::FromOADate([double]$v).ToString('yyyy-MM-dd') } catch { return '' }
    }
    return ([string]$v).Trim()
}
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

Write-Host '[s2] 读取项目明细（只读）...' -ForegroundColor Cyan
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false
try {
    $wb = $xl.Workbooks.Open($PrjXlsx, 0, $true)
    $ws = $wb.Worksheets.Item('项目明细')
    $n = [int]$ws.UsedRange.Rows.Count
    $nCol = [int]$ws.UsedRange.Columns.Count
    # ---------- 表头按名称定位（底表表头调整后自动适配，不再依赖固定列号） ----------
    $hdrRaw = $ws.Range($ws.Cells(2,1), $ws.Cells(2,$nCol)).Value2
    $hdr = @{}
    for ($c = 1; $c -le $nCol; $c++) {
        $nm = [string]$hdrRaw[1,$c]
        if ($nm -ne '') { $nm = $nm.Trim(); if (-not $hdr.ContainsKey($nm)) { $hdr[$nm] = $c } }
    }
    function ColOf {
        param($names, $required)
        foreach ($nm in $names) { if ($hdr.ContainsKey($nm)) { return [int]$hdr[$nm] } }
        if ($required) { throw ('项目明细 缺少表头：' + ($names -join ' / ')) }
        return 0
    }
    $cId     = ColOf @('项目ID','项目 ID','项目id') $true
    $cName   = ColOf @('项目名称','项目名') $true
    $cType   = ColOf @('项目类型','类型') $false
    $cCat    = ColOf @('产品品类','品类','商品品类') $false
    $cSeries = ColOf @('产品系列','系列') $false
    $cOdm    = ColOf @('ODM厂商','ODM 厂商','ODM','ODM厂') $false
    $cMtm    = ColOf @('MTM型号','MTM 型号','MTM') $true
    $cDesc   = ColOf @('产品描述','描述') $false
    $cSpare  = ColOf @('备件形式','备件类型') $false
    $cSs     = ColOf @('SS上市日期','SS 上市日期','SS上市时间','上市日期') $false
    $cStat   = ColOf @('项目状态','状态') $false
    $cProg   = ColOf @('整体进度','进度') $false
    $cPm     = ColOf @('PM负责人','PM 负责人','PM','负责人') $false
    $cStage  = ColOf @('阶段完成数') $false
    $cNode   = ColOf @('节点完成数') $false
    $cRate   = ColOf @('节点总进度') $false
    if ($n -ge 3) { $v = $ws.Range($ws.Cells(3,1), $ws.Cells($n,$nCol)).Value2 } else { $v = @() }
    $rows = [math]::Max($n - 2, 0)
    $wb.Close($false)
}
finally {
    $xl.Quit(); [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
function CellOf {
    param($ri, $col)
    if ($col -le 0) { return $null }
    return $v[$ri, $col]
}

$list = New-Object System.Collections.ArrayList
for ($i = 0; $i -lt $rows; $i++) {
    $r = $i + 1
    $o = [ordered]@{
        idx      = $i + 1
        id       = Get-Optional (CellOf $r $cId)
        name     = Get-Optional (CellOf $r $cName)
        type     = Get-Optional (CellOf $r $cType)
        category = Get-Optional (CellOf $r $cCat)
        series   = Get-Optional (CellOf $r $cSeries)
        odm      = Get-Optional (CellOf $r $cOdm)
        mtm      = Get-Optional (CellOf $r $cMtm)
        desc     = Get-Optional (CellOf $r $cDesc)
        spare    = Get-Optional (CellOf $r $cSpare)
        ss       = (Conv-Date2 (CellOf $r $cSs))
        status   = Get-Optional (CellOf $r $cStat)
        progress = (Conv-Num (CellOf $r $cProg))
        pm       = Get-Optional (CellOf $r $cPm)
        stageDone= Get-Optional (CellOf $r $cStage)
        nodeDone = Get-Optional (CellOf $r $cNode)
        nodeRate = Get-Optional (CellOf $r $cRate)
    }
    [void]$list.Add($o)
}
Write-Host ("[s2] 表头定位: 项目ID={0} 项目名称={1} MTM={2} SS={3} 状态={4} (共 {5} 列)" -f $cId, $cName, $cMtm, $cSs, $cStat, $nCol) -ForegroundColor DarkGray

# ---------- MTM 状态：取自底表「项目状态」列（原样取值，不做改写） ----------
$stDist = [ordered]@{}
foreach ($o in $list) {
    $k = [string]$o.status
    if ($k -eq '') { $k = '（未填）' }
    if ($stDist.Contains($k)) { $stDist[$k] = [int]$stDist[$k] + 1 } else { $stDist[$k] = 1 }
}
Write-Host ('[s2] MTM 状态（底表「项目状态」列）: ' + (($stDist.Keys | ForEach-Object { $_ + ' ' + $stDist[$_] }) -join ' / ')) -ForegroundColor DarkGray

$proj = [ordered]@{
    generatedAt  = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
    sourceFile   = (Split-Path -Leaf $PrjXlsx)
    sourceSheet  = '项目明细'
    statusColumn = '项目状态'
    statusDist   = $stDist
    total        = $rows
    projects     = @($list)
}
$proj | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath (Join-Path $OutDir 'data_project.json') -Encoding UTF8
Write-Host ("[s2] 完成: 项目 {0} 个" -f $rows) -ForegroundColor Green
