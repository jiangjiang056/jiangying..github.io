#Requires -Version 5.1
# =====================================================================
# s3_excel.ps1  生成 来酷项目交付进展表.xlsx
#   基础 12 列：从 data_project.json（源=来酷项目基础数据.xlsx/项目明细）取
#   人工  4 列：样机以及SBOM维护 / 首批订单release / 首批订单交付 / 重点关注推进
#               （下拉 = 未开始/进行中/已完成/异常/不适用，也可手写备注；重跑时按项目ID保留）
#   自动  4 列：阶段完成数 / 节点完成数 / 节点总进度 / 整体进度
#   自动  2 列：风险灯 / 风险原因（Excel 公式，随人工列实时变化）
# =====================================================================
$ErrorActionPreference = 'Stop'
$Base    = 'D:\来酷项目管理\业务量'
$OutDir  = Join-Path $Base '看板'
$Json    = Join-Path $OutDir 'data_project.json'
$OldXlsx = Join-Path $Base '来酷项目交付进展表.xlsx'
$BakDir  = Join-Path $OutDir 'backup'
if (-not (Test-Path -LiteralPath $BakDir)) { New-Item -ItemType Directory -Path $BakDir -Force | Out-Null }

$data = [IO.File]::ReadAllText($Json, [Text.Encoding]::UTF8) | ConvertFrom-Json
$projects = @($data.projects)
Write-Host ("[s3] 载入项目 {0} 个" -f $projects.Count) -ForegroundColor Cyan

# ---------- 读取旧表的人工维护列（按 项目ID 保留） ----------
$manual = @{}
if (Test-Path -LiteralPath $OldXlsx) {
    Copy-Item -LiteralPath $OldXlsx -Destination (Join-Path $BakDir ('来酷项目交付进展表_' + (Get-Date).ToString('yyyyMMdd_HHmmss') + '.xlsx')) -Force
    $xl = New-Object -ComObject Excel.Application
    $xl.Visible = $false; $xl.DisplayAlerts = $false
    try {
        $wb = $xl.Workbooks.Open($OldXlsx, 0, $true)
        $ws = $wb.Worksheets.Item(1)
        $n = [int]$ws.UsedRange.Rows.Count
        $c = [int]$ws.UsedRange.Columns.Count
        if ($n -ge 3 -and $c -ge 5) {
            $v = $ws.Range($ws.Cells(1,1), $ws.Cells([math]::Min(6,$n), $c)).Value2
            $hdr = 0
            for ($r = 1; $r -le [math]::Min(6,$n); $r++) {
                for ($cc = 1; $cc -le $c; $cc++) {
                    if (([string]$v[$r,$cc]).Trim() -eq '项目ID') { $hdr = $r; break }
                }
                if ($hdr -gt 0) { break }
            }
            if ($hdr -eq 0) { $hdr = 2 }
            $map = @{}
            for ($cc = 1; $cc -le $c; $cc++) {
                $h = ([string]$v[$hdr,$cc]).Trim()
                if ($h -ne '' -and -not $map.ContainsKey($h)) { $map[$h] = $cc }
            }
            $cId = 0; if ($map.ContainsKey('项目ID')) { $cId = $map['项目ID'] }
            $cMtm = 0; if ($map.ContainsKey('MTM型号')) { $cMtm = $map['MTM型号'] } elseif ($map.ContainsKey('MTM')) { $cMtm = $map['MTM'] }
            $cName = 0; if ($map.ContainsKey('项目名称')) { $cName = $map['项目名称'] }
            $manNames = @('样机以及SBOM维护','首批订单release','首批订单交付','重点关注/推进')
            if ($map.ContainsKey('首批订单') -and -not $map.ContainsKey('首批订单release')) { $manNames[1] = '首批订单' }
            $manCols = @()
            foreach ($mn in $manNames) { if ($map.ContainsKey($mn)) { $manCols += $map[$mn] } else { $manCols += 0 } }
            if ($cId -gt 0 -or $cMtm -gt 0) {
                $full = $ws.Range($ws.Cells($hdr+1,1), $ws.Cells($n,$c)).Value2
                for ($r = 1; $r -le ($n - $hdr); $r++) {
                    $k = ''
                    if ($cId -gt 0) { $k = ([string]$full[$r,$cId]).Trim() }
                    if ($k -eq '' -and $cMtm -gt 0) { $k = 'M:' + ([string]$full[$r,$cMtm]).Trim() }
                    if ($k -eq '' -or $k -eq 'M:') { continue }
                    $vals = @()
                    foreach ($mc in $manCols) { if ($mc -gt 0) { $vals += ([string]$full[$r,$mc]).Trim() } else { $vals += '' } }
                    if (($vals -join '') -ne '') { $manual[$k] = $vals }
                }
            }
        }
        $wb.Close($false)
    }
    finally {
        $xl.Quit(); [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
    }
    Write-Host ("[s3] 从旧表保留人工维护行 {0} 条" -f $manual.Count) -ForegroundColor Green
}

# ---------- 列定义 ----------
$cols = @(
    @{k='idx';        t='序号';              w=6;  g=0},
    @{k='id';         t='项目ID';            w=12; g=0},
    @{k='name';       t='项目名称';          w=11; g=0},
    @{k='type';       t='项目类型';          w=9;  g=0},
    @{k='category';   t='产品品类';          w=12; g=0},
    @{k='series';     t='产品系列';          w=15; g=0},
    @{k='odm';        t='ODM厂商';           w=10; g=0},
    @{k='mtm';        t='MTM型号';           w=12; g=0},
    @{k='desc';       t='产品描述';          w=36; g=0},
    @{k='spare';      t='备件形式';          w=12; g=0},
    @{k='ss';         t='SS上市日期';        w=12; g=0},
    @{k='status';     t='项目状态';          w=10; g=0},
    @{k='m1';         t='样机以及SBOM维护';  w=16; g=1},
    @{k='m2';         t='首批订单release';   w=16; g=1},
    @{k='m3';         t='首批订单交付';      w=14; g=1},
    @{k='m4';         t='重点关注/推进';     w=18; g=1},
    @{k='stageDone';  t='阶段完成数';        w=11; g=2},
    @{k='nodeDone';   t='节点完成数';        w=11; g=2},
    @{k='nodeRate';   t='节点总进度';        w=11; g=2},
    @{k='progress';   t='整体进度';          w=10; g=2},
    @{k='risk';       t='风险灯';            w=8;  g=3},
    @{k='reason';     t='风险原因';          w=38; g=3}
)
$nCol = $cols.Count
$nRow = $projects.Count

# ---------- 生成工作簿 ----------
Write-Host '[s3] 生成 Excel ...' -ForegroundColor Cyan
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false
$xl.ScreenUpdating = $false

# 注意：PowerShell 对 __ComObject 的 Value2 属性存在"类型缓存"，同一进程内先写数字再写字符串会抛
# InvalidCastException。因此全表统一改用 Range.Formula（参数恒为 String）写入：
#   数字/日期 -> 数值字面量（不受区域设置影响）；文本 -> 前置单引号，强制按文本存储（"21/21"、"=SUM()" 等不会被误解析）。
function To-XlFormula {
    param([object]$v)
    if ($null -eq $v) { return '' }
    if ($v -is [datetime]) { return ([double]$v.ToOADate()).ToString('R', [Globalization.CultureInfo]::InvariantCulture) }
    if ($v -is [int] -or $v -is [long] -or $v -is [double] -or $v -is [decimal] -or $v -is [single]) {
        return ([double]$v).ToString('R', [Globalization.CultureInfo]::InvariantCulture)
    }
    $s = [string]$v
    if ($s -eq '') { return '' }
    return "'" + $s
}
try {
    $wb = $xl.Workbooks.Add()
    while ($wb.Worksheets.Count -gt 1) { $wb.Worksheets.Item($wb.Worksheets.Count).Delete() }
    $ws = $wb.Worksheets.Item(1)
    $ws.Name = '交付进展'
    $sw = [System.Diagnostics.Stopwatch]::StartNew()

    # 标题行
    $ws.Range($ws.Cells(1,1), $ws.Cells(1,$nCol)).Merge()
    $ws.Cells(1,1).Value2 = ('来酷项目交付进展表    |    数据源：来酷项目基础数据.xlsx（项目明细）    |    生成时间：' + (Get-Date).ToString('yyyy-MM-dd HH:mm') + '    |    橙色列可编辑，灰色列为系统/公式自动')
    $ws.Cells(1,1).Font.Size = 11
    $ws.Cells(1,1).Font.Bold = $true
    $ws.Cells(1,1).HorizontalAlignment = -4131
    $ws.Cells(1,1).VerticalAlignment = -4108
    $ws.Rows.Item(1).RowHeight = 30

    # 表头
    for ($c = 1; $c -le $nCol; $c++) {
        $cell = $ws.Cells.Item(2,$c)
        $cell.Formula = (To-XlFormula $cols[$c-1].t)
        $cell.Font.Bold = $true
        $cell.Font.Size = 10
        $cell.HorizontalAlignment = -4108
        $cell.VerticalAlignment = -4108
        $cell.WrapText = $true
        $cell.Borders.LineStyle = 1
        switch ($cols[$c-1].g) {
            0 { $cell.Interior.Color = 12419407; $cell.Font.Color = 16777215 }  # 深蓝 基础(自动)
            1 { $cell.Interior.Color = 49407;    $cell.Font.Color = 16777215 }  # 橙色 人工维护
            2 { $cell.Interior.Color = 14277081; $cell.Font.Color = 0 }         # 灰 系统进度
            3 { $cell.Interior.Color = 10079487; $cell.Font.Color = 0 }         # 紫灰 风险
        }
    }
    $ws.Rows.Item(2).RowHeight = 34

    # 数据
    $arr = New-Object 'object[,]' $nRow, $nCol
    for ($i = 0; $i -lt $nRow; $i++) {
        $p = $projects[$i]
        $idx = $i + 1
        $key = [string]$p.id
        if ($key -eq '') { $key = 'M:' + $p.mtm }
        $mv = @('','','','')
        if ($manual.ContainsKey($key)) { $mv = $manual[$key] }

        $arr[$i,0]  = $idx
        $arr[$i,1]  = [string]$p.id
        $arr[$i,2]  = [string]$p.name
        $arr[$i,3]  = [string]$p.type
        $arr[$i,4]  = [string]$p.category
        $arr[$i,5]  = [string]$p.series
        $arr[$i,6]  = [string]$p.odm
        $arr[$i,7]  = [string]$p.mtm
        $arr[$i,8]  = [string]$p.desc
        $arr[$i,9]  = [string]$p.spare
        if (([string]$p.ss) -match '^\d{4}-\d{2}-\d{2}$') {
            $arr[$i,10] = [datetime]::ParseExact([string]$p.ss, 'yyyy-MM-dd', $null)
        } else {
            $arr[$i,10] = [string]$p.ss
        }
        $arr[$i,11] = [string]$p.status
        $arr[$i,12] = [string]$mv[0]
        $arr[$i,13] = [string]$mv[1]
        $arr[$i,14] = [string]$mv[2]
        $arr[$i,15] = [string]$mv[3]
        $arr[$i,16] = [string]$p.stageDone
        $arr[$i,17] = [string]$p.nodeDone
        $arr[$i,18] = [string]$p.nodeRate
        $arr[$i,19] = [double]$p.progress
        $arr[$i,20] = ''
        $arr[$i,21] = ''
    }
    $lastRow = 2 + $nRow
    for ($i = 0; $i -lt $nRow; $i++) {
        $r = $i + 3
        for ($c = 0; $c -lt $nCol; $c++) {
            $f = To-XlFormula $arr[$i, $c]
            if ($f -ne '') { $ws.Cells.Item($r, $c + 1).Formula = $f }
        }
    }
    Write-Host ("[s3]   数据 {0:N1}s" -f $sw.Elapsed.TotalSeconds)

    # 风险灯 / 风险原因 公式
    $fRisk = '=IF($L{r}="已完成","绿",IF(COUNTIF($M{r}:$P{r},"异常")>0,"红",IF(AND(ISNUMBER($K{r}),$K{r}<TODAY()),"红",IF(AND(ISNUMBER($K{r}),$K{r}<=TODAY()+30,COUNTIF($M{r}:$P{r},"已完成")<4),"黄",IF(COUNTA($M{r}:$P{r})=0,"灰","绿")))))'
    $fReason = '=IF($L{r}="已完成","项目已完成",IF(COUNTIF($M{r}:$P{r},"异常")>0,"存在标记为「异常」的环节",IF(AND(ISNUMBER($K{r}),$K{r}<TODAY()),"SS上市已过期但项目未完成",IF(AND(ISNUMBER($K{r}),$K{r}<=TODAY()+30,COUNTIF($M{r}:$P{r},"已完成")<4),"距SS上市不足30天且未收口",IF(COUNTA($M{r}:$P{r})=0,"交付进展未填写","正常")))))'
    $fArr = New-Object 'object[,]' $nRow, 2
    for ($i = 0; $i -lt $nRow; $i++) {
        $rr = ($i + 3).ToString()
        $fArr[$i,0] = $fRisk.Replace('{r}', $rr)
        $fArr[$i,1] = $fReason.Replace('{r}', $rr)
    }
    for ($i = 0; $i -lt $nRow; $i++) {
        $ws.Cells.Item($i + 3, 21).Formula = [string]$fArr[$i,0]
        $ws.Cells.Item($i + 3, 22).Formula = [string]$fArr[$i,1]
    }

    Write-Host ("[s3]   公式 {0:N1}s" -f $sw.Elapsed.TotalSeconds)

    # ---------- 格式 ----------
    for ($c = 1; $c -le $nCol; $c++) { $ws.Columns.Item($c).ColumnWidth = $cols[$c-1].w }
    $body = $ws.Range($ws.Cells(3,1), $ws.Cells($lastRow,$nCol))
    $body.Font.Size = 10
    $body.VerticalAlignment = -4108
    $body.HorizontalAlignment = -4108
    $ws.Range($ws.Cells(3,9), $ws.Cells($lastRow,9)).HorizontalAlignment = -4131
    $ws.Range($ws.Cells(3,22), $ws.Cells($lastRow,22)).HorizontalAlignment = -4131
    $ws.Range($ws.Cells(3,11), $ws.Cells($lastRow,11)).NumberFormat = 'yyyy-mm-dd'
    $ws.Range($ws.Cells(3,20), $ws.Cells($lastRow,20)).NumberFormat = '0%'
    $ws.Range($ws.Cells(3,1), $ws.Cells($lastRow,$nCol)).Borders.LineStyle = 1
    $ws.Range($ws.Cells(3,1), $ws.Cells($lastRow,$nCol)).Borders.Color = 12632256

    # 冻结 + 筛选
    [void]$ws.Activate()
    $xl.ActiveWindow.FreezePanes = $false
    [void]$ws.Range('C3').Select()
    $xl.ActiveWindow.FreezePanes = $true
    $ws.Range($ws.Cells(2,1), $ws.Cells($lastRow,$nCol)).AutoFilter() | Out-Null

    # 人工列：下拉（只提示不拦截，允许手写备注）
    $dvRange = $ws.Range($ws.Cells(3,13), $ws.Cells($lastRow,16))
    $dvRange.Validation.Delete()
    $dvRange.Validation.Add(3, 1, 1, '未开始,进行中,已完成,异常,不适用')
    $dvRange.Validation.IgnoreBlank = $true
    $dvRange.Validation.InCellDropdown = $true
    $dvRange.Validation.ShowError = $false
    $dvRange.Interior.Color = 12648447

    # 条件格式
    $rgRisk = $ws.Range($ws.Cells(3,21), $ws.Cells($lastRow,21))
    $rgRisk.FormatConditions.Delete()
    $c1 = $rgRisk.FormatConditions.Add(1,3,'"红"'); $c1.Interior.Color = 13551615; $c1.Font.Color = 192
    $c2 = $rgRisk.FormatConditions.Add(1,3,'"黄"'); $c2.Interior.Color = 10284031; $c2.Font.Color = 0
    $c3 = $rgRisk.FormatConditions.Add(1,3,'"绿"'); $c3.Interior.Color = 13561798; $c3.Font.Color = 0
    $c4 = $rgRisk.FormatConditions.Add(1,3,'"灰"'); $c4.Interior.Color = 14277081; $c4.Font.Color = 8421504

    $rgMan = $ws.Range($ws.Cells(3,13), $ws.Cells($lastRow,16))
    $rgMan.FormatConditions.Delete()
    $d1 = $rgMan.FormatConditions.Add(1,3,'"异常"'); $d1.Interior.Color = 13551615; $d1.Font.Color = 192; $d1.Font.Bold = $true
    $d2 = $rgMan.FormatConditions.Add(1,3,'"已完成"'); $d2.Interior.Color = 13561798

    $rgSt = $ws.Range($ws.Cells(3,12), $ws.Cells($lastRow,12))
    $rgSt.FormatConditions.Delete()
    $e1 = $rgSt.FormatConditions.Add(1,3,'"已完成"'); $e1.Interior.Color = 13561798
    $e2 = $rgSt.FormatConditions.Add(1,3,'"进行中"'); $e2.Interior.Color = 10284031
    $e3 = $rgSt.FormatConditions.Add(1,3,'"刚创建"'); $e3.Interior.Color = 14277081
    Write-Host ("[s3]   格式/筛选/下拉/条件格式 {0:N1}s" -f $sw.Elapsed.TotalSeconds)

    # ---------- 概览 sheet ----------
    $wsSum = $wb.Worksheets.Add()
    $wsSum.Name = '概览'
    $wsSum.Move([System.Reflection.Missing]::Value, $ws)
    $wsSum.Range('A1:D1').Merge()
    $wsSum.Cells(1,1).Value2 = '来酷项目交付进展 · 汇总'
    $wsSum.Cells(1,1).Font.Size = 14; $wsSum.Cells(1,1).Font.Bold = $true
    $wsSum.Cells(1,1).Interior.Color = 12419407; $wsSum.Cells(1,1).Font.Color = 16777215
    $wsSum.Cells(1,1).HorizontalAlignment = -4108
    $wsSum.Columns.Item(1).ColumnWidth = 28
    $wsSum.Columns.Item(2).ColumnWidth = 12
    $wsSum.Columns.Item(3).ColumnWidth = 12
    $wsSum.Columns.Item(4).ColumnWidth = 80

    $S = '交付进展!'
    $lastR = $lastRow.ToString()
    $rowsSum = @(
        @('指标','数值','占比','说明'),
        @('项目总数', ('=COUNTA(' + $S + '$B$3:$B$' + $lastR + ')'), '', '一条 MTM 一行'),
        @('项目状态＝已完成', ('=COUNTIF(' + $S + '$L$3:$L$' + $lastR + ',"已完成")'), '=IF($B$2=0,"",$B$3/$B$2)', '系统项目状态'),
        @('项目状态＝进行中', ('=COUNTIF(' + $S + '$L$3:$L$' + $lastR + ',"进行中")'), '=IF($B$2=0,"",$B$4/$B$2)', ''),
        @('项目状态＝未开始', ('=COUNTIF(' + $S + '$L$3:$L$' + $lastR + ',"未开始")'), '=IF($B$2=0,"",$B$5/$B$2)', ''),
        @('项目状态＝刚创建', ('=COUNTIF(' + $S + '$L$3:$L$' + $lastR + ',"刚创建")'), '=IF($B$2=0,"",$B$6/$B$2)', ''),
        @('样机及SBOM维护＝已完成', ('=COUNTIF(' + $S + '$M$3:$M$' + $lastR + ',"已完成")'), '=IF($B$2=0,"",$B$7/$B$2)', '人工维护列'),
        @('样机及SBOM维护＝异常', ('=COUNTIF(' + $S + '$M$3:$M$' + $lastR + ',"异常")'), '', '人工维护列'),
        @('首批订单＝已完成', ('=COUNTIF(' + $S + '$N$3:$N$' + $lastR + ',"已完成")'), '=IF($B$2=0,"",$B$9/$B$2)', '人工维护列'),
        @('首批订单＝异常', ('=COUNTIF(' + $S + '$N$3:$N$' + $lastR + ',"异常")'), '', '人工维护列'),
        @('首批订单交付＝已完成', ('=COUNTIF(' + $S + '$O$3:$O$' + $lastR + ',"已完成")'), '=IF($B$2=0,"",$B$11/$B$2)', '人工维护列'),
        @('首批订单交付＝异常', ('=COUNTIF(' + $S + '$O$3:$O$' + $lastR + ',"异常")'), '', '人工维护列'),
        @('重点关注推进＝异常', ('=COUNTIF(' + $S + '$P$3:$P$' + $lastR + ',"异常")'), '', '人工维护列'),
        @('人工列完全未填写', ('=COUNTIFS(' + $S + '$M$3:$M$' + $lastR + ',"",' + $S + '$N$3:$N$' + $lastR + ',"",' + $S + '$O$3:$O$' + $lastR + ',"",' + $S + '$P$3:$P$' + $lastR + ',"")'), '=IF($B$2=0,"",$B$14/$B$2)', '需 PM 补维护'),
        @('风险灯＝红', ('=COUNTIF(' + $S + '$U$3:$U$' + $lastR + ',"红")'), '=IF($B$2=0,"",$B$15/$B$2)', '公式自动'),
        @('风险灯＝黄', ('=COUNTIF(' + $S + '$U$3:$U$' + $lastR + ',"黄")'), '=IF($B$2=0,"",$B$16/$B$2)', '公式自动'),
        @('风险灯＝绿', ('=COUNTIF(' + $S + '$U$3:$U$' + $lastR + ',"绿")'), '=IF($B$2=0,"",$B$17/$B$2)', '公式自动'),
        @('风险灯＝灰（未维护）', ('=COUNTIF(' + $S + '$U$3:$U$' + $lastR + ',"灰")'), '=IF($B$2=0,"",$B$18/$B$2)', '人工列未填写')
    )
    # 占比公式统一按"本行数值 / 项目总数(B3)"重建，避免行号错位
    for ($r = 0; $r -lt $rowsSum.Count; $r++) {
        if ([string]$rowsSum[$r][2] -like '=IF*') {
            $rowsSum[$r][2] = '=IF($B$3=0,"",$B$' + ($r + 2) + '/$B$3)'
        }
    }
    for ($r = 0; $r -lt $rowsSum.Count; $r++) {
        for ($c = 0; $c -lt 4; $c++) {
            $v = [string]$rowsSum[$r][$c]
            if ($v -ne '') { $wsSum.Cells.Item($r + 2, $c + 1).Formula = $v }
        }
    }
    $wsSum.Range('A2:D2').Font.Bold = $true
    $wsSum.Range('A2:D2').Interior.Color = 12419407
    $wsSum.Range('A2:D2').Font.Color = 16777215
    $wsSum.Range(('A2:D' + ($rowsSum.Count + 1))).Borders.LineStyle = 1
    $wsSum.Range(('C3:C' + ($rowsSum.Count + 1))).NumberFormat = '0.0%'

    # ---------- 填写说明 sheet ----------
    $wsNote = $wb.Worksheets.Add()
    $wsNote.Name = '填写说明'
    $wsNote.Move([System.Reflection.Missing]::Value, $wsSum)
    $wsNote.Columns.Item(1).ColumnWidth = 3
    $wsNote.Columns.Item(2).ColumnWidth = 20
    $wsNote.Columns.Item(3).ColumnWidth = 100
    $wsNote.Cells(1,2).Value2 = '填写说明'
    $wsNote.Cells(1,2).Font.Size = 14; $wsNote.Cells(1,2).Font.Bold = $true
    $noteRows = @(
        @('蓝色列','自动生成，请勿修改。数据来源：来酷项目基础数据.xlsx → 项目明细 sheet（只读取值）。'),
        @('橙色列','人工维护区：样机以及SBOM维护 / 首批订单 / 首批订单交付 / 重点关注·推进。'),
        @('','下拉可选：未开始 / 进行中 / 已完成 / 异常 / 不适用；下拉不强制，也可直接手写备注文字。'),
        @('','填「异常」→ 风险灯自动变红；填「已完成」→ 该格自动变绿。'),
        @('灰色列','阶段完成数 / 节点完成数 / 节点总进度 / 整体进度：取自 项目明细，系统自动，勿改。'),
        @('紫色列','风险灯 / 风险原因：Excel 公式自动计算，随橙色列实时刷新，无需重跑脚本。'),
        @('风险规则','项目状态=已完成 → 绿；任一橙色列=异常 → 红；SS上市日期已过且项目未完成 → 红；'),
        @('','距 SS 上市不足 30 天且橙色列未全部完成 → 黄；4 个橙色列全空 → 灰(未维护)；其余 → 绿。'),
        @('合并规则','重新生成时按【项目ID】匹配，橙色列人工内容自动保留；新增项目追加到末尾。'),
        @('','源表已删除的项目不会自动删行（保留历史），如需清理请手工删除。'),
        @('备份','每次生成前，旧表自动备份到 看板\backup\ 目录。'),
        @('刷新','源表更新后，运行 看板\build_all.ps1 即可同步（会重算风险灯与汇总）。')
    )
    for ($r = 0; $r -lt $noteRows.Count; $r++) {
        $wsNote.Cells($r + 3, 2).Value2 = $noteRows[$r][0]
        $wsNote.Cells($r + 3, 3).Value2 = $noteRows[$r][1]
        $wsNote.Cells($r + 3, 2).Font.Bold = $true
        $wsNote.Cells($r + 3, 3).WrapText = $true
        $wsNote.Cells($r + 3, 2).VerticalAlignment = -4160
        $wsNote.Cells($r + 3, 3).VerticalAlignment = -4160
    }

    # ---------- 保存 ----------
    Write-Host ("[s3]   概览+填写说明 {0:N1}s" -f $sw.Elapsed.TotalSeconds)
    [void]$ws.Activate()
    [void]$ws.Range('A3').Select()
    $xl.ScreenUpdating = $true
    if (Test-Path -LiteralPath $OldXlsx) { Remove-Item -LiteralPath $OldXlsx -Force }
    $wb.SaveAs($OldXlsx, 51)
    $wb.Close($false)
    Write-Host ("[s3] 已生成: {0}  ({1} 行 x {2} 列, 用时 {3:N1}s)" -f $OldXlsx, $nRow, $nCol, $sw.Elapsed.TotalSeconds) -ForegroundColor Green
}
finally {
    $xl.ScreenUpdating = $true
    $xl.Quit()
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
