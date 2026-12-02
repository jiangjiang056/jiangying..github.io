#Requires -Version 5.1
# =====================================================================
# build_all.ps1   来酷副牌业务看板 一键构建
#   s1 业务量底表 → data_volume.json
#   s1b MTM 创建量（单一数据源：materialcode 先去重再筛选 来酷+MTM）→ data_mtm.json
#   s2 项目基础数据 → data_project.json
#   s3 生成 来酷项目交付进展表.xlsx
#   s4 生成 lecoo_dashboard.html（单文件离线看板）
#   源表全程只读，不修改任何原始文件。
#   编辑权限白名单 / 审批人 / 授权码密钥：approval_common.ps1（s4 构建时内嵌）
#   审批发码（人工工具，不进本构建链）：s5_approve.ps1 -Email name@lenovo.com [-Approve]
# =====================================================================
$ErrorActionPreference = 'Stop'
$Base = 'D:\来酷项目管理\业务量'
$Dir  = Join-Path $Base '看板'
$PS   = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'

$steps = @(
    @{ n = 's1_volume.ps1';  d = '统计装机量（月 × 二级节点）' },
    @{ n = 's1b_mtm.ps1';    d = '统计 MTM 创建量（仅 MTM-数据库 · 查询1）' },
    @{ n = 's2_project.ps1'; d = '提取项目交付基础数据' },
    @{ n = 's3_excel.ps1';   d = '生成 Excel 交付进展表' },
    @{ n = 's4_html.ps1';    d = '生成离线 HTML 看板' }
)

$t0 = Get-Date
Write-Host ''
Write-Host '==============================================================' -ForegroundColor DarkCyan
Write-Host ('  来酷副牌业务看板 · 一键构建   ' + $t0.ToString('yyyy-MM-dd HH:mm:ss')) -ForegroundColor Cyan
Write-Host '==============================================================' -ForegroundColor DarkCyan

$i = 0
foreach ($s in $steps) {
    $i++
    $file = Join-Path $Dir $s.n
    if (-not (Test-Path -LiteralPath $file)) { throw ('缺少脚本：' + $file) }
    Write-Host ''
    Write-Host ('[{0}/{1}] {2}  ——  {3}' -f $i, $steps.Count, $s.n, $s.d) -ForegroundColor Yellow
    $sw = [Diagnostics.Stopwatch]::StartNew()
    & $PS -NoProfile -ExecutionPolicy Bypass -File $file
    if ($LASTEXITCODE -ne 0) { throw ('{0} 执行失败（exit={1}）' -f $s.n, $LASTEXITCODE) }
    $sw.Stop()
    Write-Host ('        √ 耗时 {0:N1}s' -f $sw.Elapsed.TotalSeconds) -ForegroundColor DarkGray
}

# ---------- 产物校验 ----------
Write-Host ''
Write-Host '---------------- 产物清单 ----------------' -ForegroundColor DarkCyan
$outputs = @(
    (Join-Path $Dir 'data_volume.json'),
    (Join-Path $Dir 'data_mtm.json'),
    (Join-Path $Dir 'data_project.json'),
    (Join-Path $Base '来酷项目交付进展表.xlsx'),
    (Join-Path $Base 'lecoo_dashboard.html')
)
$bad = 0
foreach ($o in $outputs) {
    if (Test-Path -LiteralPath $o) {
        $f = Get-Item -LiteralPath $o
        Write-Host ('  [OK] {0,-28} {1,10:N1} KB   {2}' -f $f.Name, ($f.Length / 1KB), $f.LastWriteTime.ToString('MM-dd HH:mm:ss')) -ForegroundColor Green
    }
    else {
        Write-Host ('  [缺失] ' + $o) -ForegroundColor Red
        $bad++
    }
}
Write-Host ''
if ($bad -gt 0) { Write-Host ('构建结束但有 {0} 项产物缺失。' -f $bad) -ForegroundColor Red; exit 1 }
Write-Host ('构建完成，总耗时 {0:N1}s。双击 lecoo_dashboard.html 即可查看看板。' -f ((Get-Date) - $t0).TotalSeconds) -ForegroundColor Cyan
exit 0
