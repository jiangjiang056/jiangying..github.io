#Requires -Version 5.1
# =====================================================================
# s4_html.ps1   生成单文件离线看板 lecoo_dashboard.html
#   输入：看板\data_volume.json      （s1：月×二级节点 业务量）
#         看板\data_mtm.json         （s1b：MTM 创建量，单一数据源 MTM-数据库）
#         看板\data_project.json     （s2：项目明细）
#         来酷项目交付进展表.xlsx    （s3：人工维护列，可选）
#   输出：D:\来酷项目管理\业务量\lecoo_dashboard.html
#   说明：全部数据内嵌，双击即可离线查看；不依赖网络、不依赖任何 JS 库。
# =====================================================================
$ErrorActionPreference = 'Stop'
$Base    = 'D:\来酷项目管理\业务量'
$OutDir  = Join-Path $Base '看板'
$VolJson = Join-Path $OutDir 'data_volume.json'
$MtmJson = Join-Path $OutDir 'data_mtm.json'
$PrjJson = Join-Path $OutDir 'data_project.json'
$Xlsx    = Join-Path $Base '来酷项目交付进展表.xlsx'
$OutHtml = Join-Path $Base 'lecoo_dashboard.html'

# ---------- 编辑权限：白名单 / 审批人 / 授权码（统一定义在 approval_common.ps1） ----------
#   页面点「编辑」后：已审批名单内的 @lenovo.com 邮箱直接进入；
#   未审批邮箱需「申请权限」→ 审批人用 s5_approve.ps1 发授权码 → 输邮箱 + 授权码进入。
#   说明：校验信息内嵌在 HTML 中，属「防误改」软权限，不是服务器端鉴权。
$Common = Join-Path $PSScriptRoot 'approval_common.ps1'
if (-not (Test-Path -LiteralPath $Common)) { throw ('缺少审批配置：' + $Common) }
. $Common

Write-Host '[s4] 载入 JSON 数据 ...' -ForegroundColor Cyan
$vol = Get-Content -LiteralPath $VolJson -Encoding UTF8 -Raw | ConvertFrom-Json
$prj = Get-Content -LiteralPath $PrjJson -Encoding UTF8 -Raw | ConvertFrom-Json
# MTM 统计（单一数据源：先按 materialcode 去重 → 再筛 来酷 + MTM）：缺失时该板块整体隐藏，其它模块照常渲染
$mtm = $null
if (Test-Path -LiteralPath $MtmJson) {
    $mtm = Get-Content -LiteralPath $MtmJson -Encoding UTF8 -Raw | ConvertFrom-Json
    Write-Host ("[s4] MTM 创建量 {0} 个（全表去重后 {1} 个编码，去重前命中 {2} 行）" -f $mtm.totals.total, $mtm.totals.uniqueInFile, $mtm.totals.rowsRaw) -ForegroundColor Cyan
}
else {
    Write-Host '[s4] 未找到 data_mtm.json，MTM 统计板块将隐藏' -ForegroundColor Yellow
}
# 非 lecoo 产品树已在 s1 整体剔除，仅留 JSON 审计字段，不进页面
if ($vol.PSObject.Properties.Name -contains 'excludedNodes') { $vol.PSObject.Properties.Remove('excludedNodes') }

# ---------- 读取 s3 的人工维护列（只读打开，缺失则降级为系统口径） ----------
$manual = @{}
if (Test-Path -LiteralPath $Xlsx) {
    Write-Host '[s4] 读取人工维护列（只读）...' -ForegroundColor Cyan
    $xl = New-Object -ComObject Excel.Application
    $xl.Visible = $false; $xl.DisplayAlerts = $false
    try {
        $wb = $xl.Workbooks.Open($Xlsx, 0, $true)
        $ws = $wb.Worksheets.Item('交付进展')
        $last = [int]$ws.UsedRange.Rows.Count
        if ($last -ge 3) {
            $v = $ws.Range("A3:P$last").Value2
            for ($i = 1; $i -le ($last - 2); $i++) {
                $id = [string]$v[$i, 2]
                if ($id -ne '') {
                    $manual[$id] = @([string]$v[$i, 13], [string]$v[$i, 14], [string]$v[$i, 15], [string]$v[$i, 16])
                }
            }
        }
        $wb.Close($false)
    }
    finally {
        $xl.Quit(); [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
    }
}
Write-Host ("[s4] 人工维护列 {0} 条" -f $manual.Count) -ForegroundColor Cyan

# ---------- 合并项目字段（风险灯改由页面 JS 按「SS + 人工状态」实时计算） ----------
$today = (Get-Date).Date
$out = New-Object System.Collections.ArrayList
foreach ($p in $prj.projects) {
    $id = [string]$p.id
    $m  = @('', '', '', '')
    if ($manual.ContainsKey($id)) { $m = $manual[$id] }

    $status = [string]$p.status
    $ssTxt  = [string]$p.ss
    $ssDay  = $null
    if ($ssTxt -match '^\d{4}-\d{2}-\d{2}$') { $ssDay = [datetime]::ParseExact($ssTxt, 'yyyy-MM-dd', $null) }

    $ssDays = ''
    if ($null -ne $ssDay) { $ssDays = [int]($ssDay - $today).TotalDays }

    [void]$out.Add([ordered]@{
        id = $id; name = [string]$p.name; type = [string]$p.type; category = [string]$p.category
        series = [string]$p.series; odm = [string]$p.odm; mtm = [string]$p.mtm; desc = [string]$p.desc
        spare = [string]$p.spare; ss = $ssTxt; ssDays = $ssDays; status = $status; progress = $p.progress
        stageDone = [string]$p.stageDone; nodeDone = [string]$p.nodeDone; nodeRate = [string]$p.nodeRate
        pm = [string]$p.pm; m = @($m)
    })
}

# ---------- 打包内嵌数据 ----------
$payload = [ordered]@{
    generatedAt    = (Get-Date).ToString('yyyy-MM-dd HH:mm')
    volGeneratedAt = [string]$vol.generatedAt
    prjGeneratedAt = [string]$prj.generatedAt
    prjSourceFile  = [string]$prj.sourceFile
    prjStatusCol   = [string]$prj.statusColumn
    prjStatusDist  = $prj.statusDist
    manualLoaded   = ($manual.Count -gt 0)
    editors        = @($EditorEmails | Where-Object { $_ -and ([string]$_).Trim() -ne '' } | ForEach-Object { ([string]$_).Trim().ToLower() })
    approverMail   = [string]$ApproverMail
    editSecret     = [string]$ApprovalSecret
    ruleText       = [string]$vol.ruleText
    mtm            = $mtm
    vol            = $vol
    projects       = @($out)
}
$json = ($payload | ConvertTo-Json -Depth 12 -Compress)
$json = $json.Replace('<', '\u003c')   # 防止数据中出现 </script> 破坏脚本块
Write-Host ("[s4] 内嵌数据 {0:N0} 字符；项目 {1} 个" -f $json.Length, $out.Count) -ForegroundColor Cyan
$edTxt = (@($EditorEmails | Where-Object { $_ -and ([string]$_).Trim() -ne '' } | ForEach-Object { ([string]$_).Trim().ToLower() }) -join ', ')
if (-not $edTxt) { $edTxt = '（空：只能凭审批授权码进入编辑）' }
Write-Host ("[s4] 编辑权限：审批人 {0}；已审批名单 {1}" -f $ApproverMail, $edTxt) -ForegroundColor DarkGray

$html = @'
<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>来酷副牌业务看板</title>
<style>
:root{--bg:#f2f5f9;--card:#fff;--line:#e3e9f2;--ink:#1c2536;--sub:#6b7a90;
--blue:#2f6fed;--teal:#00a3a3;--violet:#7c5cff;--amber:#f0a02c;--red:#e05252;--gray:#97a3b6;--green:#2fae6a}
*{box-sizing:border-box}
body{margin:0;background:var(--bg);color:var(--ink);font:14px/1.55 "Microsoft YaHei","PingFang SC",-apple-system,"Segoe UI",sans-serif}
header{position:sticky;top:0;z-index:20;background:linear-gradient(90deg,#16305e,#2f6fed);color:#fff;padding:14px 22px 0;box-shadow:0 2px 10px rgba(16,40,80,.18)}
.brand{display:flex;align-items:baseline;gap:12px;flex-wrap:wrap}
h1{font-size:20px;margin:0;letter-spacing:.5px}
.meta{font-size:12px;opacity:.88}
nav{display:flex;gap:6px;margin-top:12px}
nav button{appearance:none;border:0;background:rgba(255,255,255,.14);color:#fff;padding:9px 18px;border-radius:8px 8px 0 0;font-size:14px;cursor:pointer;font-family:inherit}
nav button.active{background:var(--bg);color:var(--ink);font-weight:700}
main{padding:18px 22px 10px}
.grid{display:grid;gap:14px}
.cards{grid-template-columns:repeat(auto-fit,minmax(190px,1fr))}
.card{background:var(--card);border:1px solid var(--line);border-radius:12px;padding:14px 16px;box-shadow:0 1px 3px rgba(20,40,80,.05)}
.kpi .lab{color:var(--sub);font-size:12px}
.kpi .val{font-size:25px;font-weight:700;letter-spacing:.3px;margin-top:2px}
.kpi .hint{color:var(--sub);font-size:12px;margin-top:4px}
h2{font-size:15px;margin:0 0 12px;display:flex;align-items:center;gap:8px}
h2 i{width:4px;height:15px;border-radius:2px;background:var(--blue);display:inline-block}
.sub{color:var(--sub);font-size:12px}
.two{display:grid;grid-template-columns:1.65fr 1fr;gap:14px}
.three{display:grid;grid-template-columns:repeat(3,1fr);gap:14px}
.kpirow+.kpirow{margin-top:12px}
.rowlab{font-size:12.5px;color:#5b6b82;font-weight:700;margin:0 0 8px 2px;display:flex;align-items:center;gap:8px}
.rowlab b{width:3px;height:13px;border-radius:2px;background:var(--blue);display:inline-block}
.mtm{font-variant-numeric:tabular-nums;font-weight:600;color:#1c2536;letter-spacing:.2px}
.grid>*{min-width:0}
.twoeq{display:grid;grid-template-columns:1fr 1fr;gap:14px}
@media(max-width:1180px){.two,.three,.twoeq{grid-template-columns:1fr}}
table{border-collapse:collapse;width:100%;font-size:13px}
th,td{padding:7px 9px;border-bottom:1px solid var(--line);text-align:left;white-space:nowrap}
th{background:#f7f9fd;color:var(--sub);font-weight:600;position:sticky;top:0;z-index:1;cursor:pointer;user-select:none}
th.sorted:after{content:" ▾";font-size:10px}
td.num,th.num{text-align:right;font-variant-numeric:tabular-nums}
tbody tr:hover{background:#f5f9ff}
.scroll{max-height:520px;overflow:auto;border:1px solid var(--line);border-radius:10px}
.scroll table{width:auto;min-width:100%}
.tag{display:inline-block;padding:1px 8px;border-radius:9px;font-size:12px;line-height:18px;white-space:nowrap}
.t-red{background:#fdecec;color:#c0392b}.t-yel{background:#fdf3e0;color:#a86a10}
.t-grn{background:#e9f8ef;color:#1e7d4b}.t-gray{background:#eef1f6;color:#6b7a90}
.toolbar{display:flex;gap:8px;flex-wrap:wrap;align-items:center;margin-bottom:10px}
select,input[type=search]{font-family:inherit;font-size:13px;padding:6px 9px;border:1px solid var(--line);border-radius:8px;background:#fff;color:var(--ink)}
input[type=search]{min-width:230px}
.pill{font-size:12px;color:var(--sub)}
.legend{display:flex;gap:14px;flex-wrap:wrap;font-size:12px;color:var(--sub);margin-top:8px}
.legend span{display:flex;align-items:center;gap:5px}
.dot{width:10px;height:10px;border-radius:3px;display:inline-block}
footer{color:var(--sub);font-size:12px;padding:8px 22px 26px}
.tip{background:#f7f9fd;border:1px dashed #cfdaea;border-radius:10px;padding:10px 12px;font-size:12.5px;color:#4b5b70}
.hb{display:flex;align-items:center;gap:8px;margin:6px 0;font-size:12.5px}
.hb .nm{width:112px;flex:none;color:#37455c;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.hb .bar{height:14px;border-radius:4px;background:var(--blue);min-width:2px}
.hb .vv{color:var(--sub);font-variant-numeric:tabular-nums;white-space:nowrap}
/* 风险灯（图形化，替代文字） */
.lt{display:inline-block;width:16px;height:16px;border-radius:50%;vertical-align:-3px;
box-shadow:0 0 0 3px rgba(16,40,80,.05),inset -2px -2px 5px rgba(0,0,0,.14)}
.lt-red{background:radial-gradient(circle at 32% 28%,#ff9e9e,#d93b3b 72%)}
.lt-yel{background:radial-gradient(circle at 32% 28%,#ffd88f,#e29512 72%)}
.lt-grn{background:radial-gradient(circle at 32% 28%,#9fe3bb,#1f9c5e 72%)}
.lt-vio{background:radial-gradient(circle at 32% 28%,#cdbcff,#6d4bd8 72%)}
.lt-gry{background:radial-gradient(circle at 32% 28%,#dae1ea,#96a4b7 72%)}
.ltlegend{display:flex;gap:18px;flex-wrap:wrap;font-size:12px;color:var(--sub);margin:2px 0 10px}
.ltlegend span{display:inline-flex;align-items:center;gap:6px}
/* 人工维护开关 */
.mv{appearance:none;font-family:inherit;font-size:12px;line-height:18px;padding:2px 9px;border-radius:9px;
border:1px solid var(--line);background:#fff;color:var(--sub);cursor:pointer;min-width:76px}
.mv:hover{border-color:#9fb3d1;color:#1c2536}
.mv.done{background:#e9f8ef;border-color:#b6e2c9;color:#1e7d4b;font-weight:700}
.mv.pend.late{background:#fdf3e0;border-color:#f0c98c;color:#a86a10}
.mv.pend.over{background:#fdecec;border-color:#eeb4b4;color:#c0392b}
/* 整体进度条 */
.prog{display:inline-block;width:64px;height:8px;border-radius:5px;background:#eef1f6;overflow:hidden;vertical-align:1px;margin-right:6px}
.prog i{display:block;height:100%;border-radius:5px;background:linear-gradient(90deg,#7ba4f2,#2f6fed)}
.pv{font-variant-numeric:tabular-nums;font-size:12px;color:#37455c}
.btn{appearance:none;font-family:inherit;font-size:12.5px;padding:6px 12px;border-radius:8px;border:1px solid var(--line);background:#fff;color:#37455c;cursor:pointer}
.btn:hover{border-color:#9fb3d1;color:#1c2536}
.btn.warn{color:#a86a10;border-color:#f0c98c;background:#fffaf2}
/* 人工维护单元格：默认空白；维护后显示 √，点 √ 查看完成日期，晚于要求时间标红 */
.mic{position:relative;display:inline-flex;align-items:center;gap:2px;min-height:18px;vertical-align:middle}
.mick{appearance:none;border:1px solid transparent;background:none;font-family:inherit;font-size:14px;line-height:16px;
padding:0 4px;border-radius:5px;color:#1f8f52;font-weight:700;cursor:pointer}
.mick:hover{background:#e9f8ef;border-color:#b6e2c9}
.mick.late{color:#c0392b}
.mick.late:hover{background:#fdecec;border-color:#eeb4b4}
.mick.blank{color:#adb9c9;font-weight:400;font-size:12px}
.mick.blank:hover{background:#f2f6fc;border-color:#cdd9ea;color:#4b5b73}
.mix{appearance:none;border:1px solid transparent;background:none;font-family:inherit;font-size:12px;line-height:15px;
padding:0 2px;border-radius:5px;color:#9aa7b9;cursor:pointer}
.mix:hover{background:#fdecec;border-color:#eeb4b4;color:#c0392b}
.mid{font-variant-numeric:tabular-nums;font-size:12px;color:#37455c;white-space:nowrap;padding-left:2px}
.mid.late{color:#c0392b;font-weight:700}
.mid[hidden]{display:none}
.mipick{position:absolute;left:2px;top:2px;width:1px;height:1px;opacity:.01;border:0;padding:0;pointer-events:none}
/* 编辑权限验证弹窗（邮箱 + 授权码 + 申请审批） */
.gate{position:fixed;inset:0;background:rgba(16,40,80,.45);display:flex;align-items:center;justify-content:center;z-index:80}
.gate[hidden]{display:none}
.gatebox{background:#fff;border-radius:12px;padding:18px 20px;width:452px;max-width:92vw;box-shadow:0 12px 40px rgba(16,40,80,.3)}
.gatebox h3{margin:0 0 6px;font-size:15px}
.glab{display:block;margin-top:10px;font-size:12px;color:var(--sub)}
.gatebox input{width:100%;margin-top:4px;font-family:inherit;font-size:13px;padding:8px 10px;border:1px solid var(--line);border-radius:8px}
.gatebox input.code{letter-spacing:1px;text-transform:uppercase}
.gaterr{color:#c0392b;font-size:12px;min-height:16px;margin-top:6px}
.gateinfo{color:#8a5a00;font-size:12px;margin-top:2px}
.gateinfo:empty{display:none}
.gateok{color:#1f8f52;font-size:12px;min-height:16px;margin-top:6px}
.gateact{display:flex;gap:8px;justify-content:flex-end;margin-top:8px;flex-wrap:wrap}
.reqbox{margin-top:10px;padding:10px 12px;border:1px dashed #b8cdf5;border-radius:8px;background:#f5f9ff;font-size:12.5px;color:#37455c;line-height:1.65}
.reqbox[hidden]{display:none}
.reqbox code{background:#e6efff;border-radius:4px;padding:1px 6px;font-size:12.5px;font-weight:700;color:#16305e;letter-spacing:.3px;white-space:nowrap}
.reqbox div{word-break:keep-all}
.reqbox .reqact{display:flex;gap:8px;margin-top:8px;flex-wrap:wrap}
.btn.primary{background:var(--blue);border-color:var(--blue);color:#fff}
.btn.primary:hover{background:#255fd0;color:#fff}
</style>
</head>
<body>
<header>
  <div class="brand"><h1>来酷副牌业务看板</h1><span class="meta" id="metaLine"></span></div>
  <nav>
    <button class="active" data-tab="vol">支持业务量</button>
    <button data-tab="prj">MTM 交付进展与风险</button>
  </nav>
</header>
<main>
  <section id="tab-vol">
    <div id="volKpi"></div>
    <div class="tip" id="volRule" style="margin-top:12px"></div>
    <div class="grid twoeq" style="margin-top:14px">
      <div class="card">
        <h2><i></i>历史装机量年度趋势 · 笔记本产线</h2>
        <div id="trendYearNb"></div>
        <div class="legend" id="trendYearNbLegend"></div>
      </div>
      <div class="card">
        <h2><i></i>历史装机量年度趋势 · 台式产线</h2>
        <div id="trendYearDt"></div>
        <div class="legend" id="trendYearDtLegend"></div>
      </div>
    </div>
    <div class="card" style="margin-top:14px">
      <h2><i></i>产线结构（笔记本 / 台式）</h2>
      <div style="display:flex;gap:24px;flex-wrap:wrap;align-items:center">
        <div style="flex:1 1 340px;min-width:300px" id="lineBars"></div>
        <div style="flex:0 0 auto" id="lineDonut"></div>
      </div>
    </div>
    <div class="card" style="margin-top:14px">
      <h2><i></i>本年度月度装机量趋势（笔记本 / 台式）</h2>
      <div id="trendMonth"></div>
      <div class="legend" id="trendMonthLegend"></div>
    </div>
    <div class="card" style="margin-top:14px">
      <h2><i></i>年度汇总与同比</h2>
      <div id="yearTable"></div>
      <div class="sub" id="yearNote" style="margin-top:10px"></div>
    </div>
    <div class="card" style="margin-top:14px">
      <h2><i></i>月度 × 产线 明细</h2>
      <div class="scroll" id="volTable"></div>
    </div>
    <div id="mtmWrap">
      <div class="card" style="margin-top:14px">
        <h2><i></i>MTM 创建统计（单一数据源：MTM-数据库 · 查询1）</h2>
        <div id="mtmKpi"></div>
        <div class="tip" id="mtmRule" style="margin:12px 0 0"></div>
      </div>
      <div class="grid twoeq" style="margin-top:14px">
        <div class="card">
          <h2><i></i>MTM 年度创建量（柱顶：创建量 · 柱上：同比）</h2>
          <div id="mtmYearChart"></div>
          <div class="legend" id="mtmYearLegend"></div>
        </div>
        <div class="card">
          <h2><i></i>MTM 月度创建量 · 本年度</h2>
          <div id="mtmMonthChart"></div>
          <div class="legend" id="mtmMonthLegend"></div>
        </div>
      </div>
      <div class="card" style="margin-top:14px">
        <h2><i></i>MTM 年度汇总</h2>
        <div id="mtmYearTable"></div>
        <div class="sub" id="mtmYearNote" style="margin-top:10px"></div>
      </div>
      <div class="card" style="margin-top:14px">
        <h2><i></i>MTM 月度明细</h2>
        <div class="scroll" id="mtmMonthTable"></div>
      </div>
    </div>
    <div class="tip" style="margin-top:14px">
      <b>本页三组数据各自独立：</b>装机量（按 <b>统计年月 × 产线</b> 汇总）、
      MTM 创建量（<b>单一数据源</b>：仅取「MTM-数据库.xlsx · 查询1」，按「materialcode」先去重、再筛「project_type=来酷 且 material_type=MTM」后计数，按创建年月汇总）、
      以及「项目交付进展与风险」页签（项目基础数据 + 人工维护表，按 <b>项目ID</b>）。三者源表、主键、口径均不同，
      不存在可一一对应的关联关系，因此本看板刻意保持独立展示，<b>不做联动钻取</b>。
    </div>
  </section>

  <section id="tab-prj" hidden>
    <div class="grid cards" id="prjKpi"></div>
    <div class="grid three" style="margin-top:14px">
      <div class="card"><h2><i></i>整体进度分布</h2><div id="progDonut"></div></div>
      <div class="card"><h2><i></i>ODM 风险分布</h2><div id="odmStack"></div></div>
      <div class="card"><h2><i></i>MTM 状态 / 产品线分布</h2><div id="mixBars"></div></div>
    </div>
    <div class="card" style="margin-top:14px">
      <h2><i></i>风险预警明细 <span class="sub" id="prjSub" style="font-weight:400"></span></h2>
      <div class="ltlegend" id="ltLegend"></div>
      <div class="toolbar">
        <input type="search" id="q" placeholder="搜索 MTM / 项目名称 / 产品线 / ODM / PM">
        <select id="fStatus"><option value="">全部 MTM 状态</option></select>
        <select id="fRisk"><option value="">全部风险灯</option></select>
        <select id="fOdm"><option value="">全部 ODM</option></select>
        <select id="fCat"><option value="">全部产品线</option></select>
        <span class="pill" id="cnt"></span>
        <span style="flex:1"></span>
        <span class="pill" id="editWho"></span>
        <button class="btn" id="btnExport" type="button">导出.xlsx</button>
        <button class="btn" id="btnEdit" type="button">编辑</button>
      </div>
      <div class="tip" id="mvHint" style="margin:0 0 10px"></div>
      <div class="scroll" id="prjTable"></div>
    </div>
    <div class="card" style="margin-top:14px"><div class="tip" id="prjTip"></div></div>
  </section>

  <div class="gate" id="gate" hidden>
    <div class="gatebox">
      <h3>编辑权限验证</h3>
      <div class="sub">仅限 <b>name@lenovo.com</b> 邮箱，且<b>须经看板维护人审批</b>。已审批邮箱输入邮箱即可进入；未审批请点「申请权限」，审批后凭<b>授权码</b>进入。</div>
      <label class="glab" for="gateMail">邮箱（@lenovo.com）</label>
      <input type="email" id="gateMail" placeholder="name@lenovo.com" autocomplete="off" spellcheck="false">
      <label class="glab" for="gateCode">授权码（已在已审批名单内的邮箱可留空）</label>
      <input type="text" class="code" id="gateCode" placeholder="XXXXXXXX-XXXX" autocomplete="off" spellcheck="false">
      <div class="gaterr" id="gateErr"></div>
      <div class="gateinfo" id="gateInfo"></div>
      <div class="reqbox" id="gateReq" hidden></div>
      <div class="gateact">
        <button class="btn" id="gateCancel" type="button">取消</button>
        <button class="btn" id="gateApply" type="button">申请权限</button>
        <button class="btn primary" id="gateOk" type="button">验证并进入编辑</button>
      </div>
    </div>
  </div>

</main>
<footer id="foot"></footer>
<script>const D = __PAYLOAD__;</script>
<script>
'use strict';
const $ = id => document.getElementById(id);
const fmt = n => (n === null || n === undefined || n === '') ? '—' : Number(n).toLocaleString('zh-CN');
const fmt0 = n => (n === null || n === undefined || n === '') ? '—' : Math.round(Number(n)).toLocaleString('zh-CN');
const pctS = (a, b, d) => b ? (a / b * 100).toFixed(d === undefined ? 1 : d) + '%' : '—';
const esc = s => String(s === null || s === undefined ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

const V = D.vol, P = D.projects;
const MTM = D.mtm || null;   /* s1b：MTM 创建量（单一数据源：先去重 → 再筛选 → 按创建年月汇总）；缺失时为 null */
const MONTHS = V.months.slice().sort();
/* 产线口径：源表「二级产品树」节点名含 lecoo 的 Lecoo 节点（剔除 SMB 与其它产品树）；含「笔记本」→笔记本产线，含「台式机/一体机」→台式产线 */
const LINE = {
  nb: { n: '笔记本产线', c: '#2f6fed' },
  dt: { n: '台式产线', c: '#f0a02c' }
};
function lineOfNode(node) {
  const low = String(node).toLowerCase();
  if (low.indexOf('lecoo') < 0 || low.indexOf('smb') >= 0) return '';
  const raw = String(node);
  if (raw.indexOf('笔记本') >= 0) return 'nb';
  if (raw.indexOf('台式机') >= 0 || raw.indexOf('一体机') >= 0) return 'dt';
  return '';
}
const MONTH_LINE = {};
MONTHS.forEach(m => {
  const o = { nb: 0, dt: 0 };
  V.nodes.forEach(n => { const k = lineOfNode(n); if (k) o[k] += (V.matrix[m] && V.matrix[m][n]) || 0; });
  MONTH_LINE[m] = o;
});
const LINE_TOTAL = { nb: 0, dt: 0 };
MONTHS.forEach(m => { const o = MONTH_LINE[m]; LINE_TOTAL.nb += o.nb; LINE_TOTAL.dt += o.dt; });
const LINE_SUM = LINE_TOTAL.nb + LINE_TOTAL.dt;   /* 产线口径合计 */
function lineQtyOf(m) { const o = MONTH_LINE[m]; return o ? o.nb + o.dt : 0; }   /* 单月产线口径 */
const RISK_COLOR = { '红': '#e05252', '黄': '#f0a02c', '绿': '#2fae6a', '灰': '#97a3b6', '紫': '#7c5cff' };
const RISK_TAG = { '红': 't-red', '黄': 't-yel', '绿': 't-grn', '灰': 't-gray' };
const STATUS_COLOR = { '已完成': '#2fae6a', '进行中': '#2f6fed', '未开始': '#f0a02c', '刚创建': '#97a3b6' };
/* 状态显示名（仅页面显示用，取值仍为底表原值）：进行中 → NPI准备中；已完成 → NPI已完成 */
const ST_LABEL = { '进行中': 'NPI准备中', '已完成': 'NPI已完成' };
const stLabel = k => ST_LABEL[k] || k;

function card(lab, val, hint) {
  return `<div class="card kpi"><div class="lab">${esc(lab)}</div><div class="val">${val}</div><div class="hint">${hint || ''}</div></div>`;
}

/* 通用可排序表格 */
function sortableTable(box, cols, rows, initKey, initDir) {
  let sk = initKey || cols[0].k, dir = initDir || -1;
  function render() {
    const rr = rows.slice().sort((a, b) => {
      const x = a[sk], y = b[sk];
      if (typeof x === 'number' && typeof y === 'number') return (x - y) * dir;
      return String(x === null ? '' : x).localeCompare(String(y === null ? '' : y), 'zh') * dir;
    });
    let h = '<table><thead><tr>' + cols.map(c =>
      `<th class="${c.num ? 'num' : ''}${c.k === sk ? ' sorted' : ''}" data-k="${c.k}">${esc(c.label)}</th>`).join('') + '</tr></thead><tbody>';
    for (const r of rr) {
      h += '<tr>' + cols.map(c => `<td class="${c.num ? 'num' : ''}">${c.f ? c.f(r[c.k], r) : esc(r[c.k])}</td>`).join('') + '</tr>';
    }
    box.innerHTML = h + '</tbody></table>';
    box.querySelectorAll('th').forEach(th => th.onclick = () => {
      const k = th.dataset.k;
      if (k === sk) dir = -dir; else { sk = k; dir = cols.find(c => c.k === k).num ? -1 : 1; }
      render();
    });
  }
  render();
}

/* 环形图 */
function donut(box, items, centerLabel) {
  const total = items.reduce((s, i) => s + i.v, 0) || 1;
  const R = 74, r = 48, cx = 96, cy = 96;
  let a = -Math.PI / 2, paths = '';
  const valid = items.filter(i => i.v > 0);
  if (valid.length === 1) {
    paths = `<circle cx="${cx}" cy="${cy}" r="${(R + r) / 2}" fill="none" stroke="${valid[0].c}" stroke-width="${R - r}"><title>${esc(valid[0].n)}: ${fmt(valid[0].v)}</title></circle>`;
  } else {
    for (const it of valid) {
      const ang = it.v / total * Math.PI * 2, a2 = a + ang, big = ang > Math.PI ? 1 : 0;
      const px = (rad, q) => [cx + rad * Math.cos(q), cy + rad * Math.sin(q)];
      const p1 = px(R, a), p2 = px(R, a2), p3 = px(r, a2), p4 = px(r, a);
      paths += `<path d="M${p1[0].toFixed(2)} ${p1[1].toFixed(2)} A${R} ${R} 0 ${big} 1 ${p2[0].toFixed(2)} ${p2[1].toFixed(2)} `
        + `L${p3[0].toFixed(2)} ${p3[1].toFixed(2)} A${r} ${r} 0 ${big} 0 ${p4[0].toFixed(2)} ${p4[1].toFixed(2)} Z" fill="${it.c}">`
        + `<title>${esc(it.n)}: ${fmt(it.v)}（${pctS(it.v, total)}）</title></path>`;
      a = a2;
    }
  }
  const legend = items.map(i => `<span><i class="dot" style="background:${i.c}"></i>${esc(i.n)} ${fmt(i.v)} · ${pctS(i.v, total)}</span>`).join('');
  box.innerHTML = `<div style="display:flex;gap:16px;align-items:center;flex-wrap:wrap">
    <svg viewBox="0 0 192 192" style="width:172px;height:172px;flex:none">${paths}
      <text x="${cx}" y="${cy - 4}" text-anchor="middle" font-size="11" fill="#6b7a90">${esc(centerLabel || '合计')}</text>
      <text x="${cx}" y="${cy + 16}" text-anchor="middle" font-size="16" font-weight="700" fill="#1c2536">${fmt(total)}</text>
    </svg><div class="legend" style="flex-direction:column;gap:6px;margin:0">${legend}</div></div>`;
}

/* 横向条形 */
function hbars(box, items, total, unit) {
  const max = Math.max.apply(null, items.map(i => i.v).concat([1]));
  box.innerHTML = items.map(i => `<div class="hb"><span class="nm" title="${esc(i.n)}">${esc(i.n)}</span>
    <span class="bar" style="width:${Math.max(i.v / max * 68, i.v > 0 ? 1 : 0).toFixed(1)}%;background:${i.c || '#2f6fed'}"></span>
    <span class="vv">${fmt(i.v)}${unit || ''}${total ? ' · ' + pctS(i.v, total) : ''}</span></div>`).join('');
}
/* 单系列年度柱图：柱顶 = 年度值，柱上 = 年比年增长（YoY）；opt.unit / opt.capTop 可自定义单位与脚注 */
function barsYoY(box, cats, vals, color, opt) {
  const o = opt || {};
  const U = o.unit || '台';
  const capTop = o.capTop || '柱顶：年度装机量　柱上：年比年增长';
  const W = o.W || 620, H = o.H || 300, ml = 58, mr = 16, mt = 44, mb = 38;
  const pw = W - ml - mr, ph = H - mt - mb;
  const maxY = Math.max.apply(null, vals.concat([1]));
  const rawTop = maxY / 4, mag = Math.pow(10, Math.floor(Math.log10(rawTop)));
  const top = Math.ceil(rawTop / (mag / 2)) * (mag / 2) * 4 || 4;
  const slot = pw / cats.length, bw = Math.min(slot * 0.46, 76);
  let s = `<svg viewBox="0 0 ${W} ${H}" style="width:100%;height:auto;display:block">`;
  for (let i = 0; i <= 4; i++) {
    const y = mt + ph - ph * i / 4;
    s += `<line x1="${ml}" y1="${y.toFixed(1)}" x2="${W - mr}" y2="${y.toFixed(1)}" stroke="#e9eef6"/>`;
    s += `<text x="${ml - 8}" y="${(y + 4).toFixed(1)}" text-anchor="end" font-size="10" fill="#8b98ad">${fmt0(top * i / 4)}</text>`;
  }
  cats.forEach((c, i) => {
    const v = vals[i] || 0, hh = v / top * ph;
    const x = ml + slot * i + (slot - bw) / 2, y = mt + ph - hh;
    s += `<rect x="${x.toFixed(1)}" y="${y.toFixed(1)}" width="${bw.toFixed(1)}" height="${hh.toFixed(1)}" rx="3" fill="${color}">` +
      `<title>${esc(c)}：${fmt(v)} ${U}</title></rect>`;
    s += `<text x="${(x + bw / 2).toFixed(1)}" y="${(y - 8).toFixed(1)}" text-anchor="middle" font-size="11" font-weight="700" fill="#37455c">${fmt0(v)}</text>`;
    const pv = (i > 0 && vals[i - 1]) ? (v - vals[i - 1]) / vals[i - 1] : null;
    const yoyTxt = pv === null ? '—' : (pv >= 0 ? '+' : '') + (pv * 100).toFixed(1) + '%';
    const yoyClr = pv === null ? '#b3bdcc' : (pv >= 0 ? '#2fae6a' : '#e05252');
    s += `<text x="${(x + bw / 2).toFixed(1)}" y="${(y - 22).toFixed(1)}" text-anchor="middle" font-size="10" font-weight="700" fill="${yoyClr}">${yoyTxt}</text>`;
    s += `<text x="${(x + bw / 2).toFixed(1)}" y="${(H - mb + 18).toFixed(1)}" text-anchor="middle" font-size="11" fill="#5b6b82">${esc(c)}</text>`;
  });
  s += `<text x="${ml}" y="${H - 4}" font-size="10" fill="#b3bdcc">单位：${U}　${capTop}</text></svg>`;
  box.innerHTML = s;
}

/* 双折线趋势（按产线 / 按来源）；opt.unit 可自定义单位 */
function lineTrend(box, cats, series, opt) {
  const o = opt || {};
  const U = o.unit || '台';
  const W = o.W || 880, H = o.H || 320, ml = 62, mr = 76, mt = 22, mb = 44;
  const pw = W - ml - mr, ph = H - mt - mb;
  let maxY = 1;
  cats.forEach((c, i) => series.forEach(sr => { maxY = Math.max(maxY, sr.vals[i] || 0); }));
  const rawTop = maxY / 4, mag = Math.pow(10, Math.floor(Math.log10(rawTop)));
  const top = Math.ceil(rawTop / (mag / 2)) * (mag / 2) * 4 || 4;
  const X = i => ml + (cats.length <= 1 ? pw / 2 : pw * i / (cats.length - 1));
  const Y = v => mt + ph - (v / top) * ph;
  let s = `<svg viewBox="0 0 ${W} ${H}" style="width:100%;height:auto;display:block">`;
  for (let i = 0; i <= 4; i++) {
    const y = mt + ph - ph * i / 4;
    s += `<line x1="${ml}" y1="${y.toFixed(1)}" x2="${W - mr}" y2="${y.toFixed(1)}" stroke="#e9eef6"/>`;
    s += `<text x="${ml - 8}" y="${(y + 4).toFixed(1)}" text-anchor="end" font-size="10" fill="#8b98ad">${fmt0(top * i / 4)}</text>`;
  }
  series.forEach(sr => {
    const pts = sr.vals.map((v, i) => `${X(i).toFixed(1)},${Y(v || 0).toFixed(1)}`).join(' ');
    s += `<polyline points="${pts}" fill="none" stroke="${sr.c}" stroke-width="2" stroke-linejoin="round" stroke-linecap="round"/>`;
    sr.vals.forEach((v, i) => {
      s += `<circle cx="${X(i).toFixed(1)}" cy="${Y(v || 0).toFixed(1)}" r="3.4" fill="#fff" stroke="${sr.c}" stroke-width="2"><title>${esc(cats[i])}　${esc(sr.n)}：${fmt(v)} ${U}</title></circle>`;
    });
    const li = sr.vals.length - 1;
    s += `<text x="${(X(li) + 8).toFixed(1)}" y="${(Y(sr.vals[li] || 0) + 4).toFixed(1)}" font-size="10.5" font-weight="700" fill="${sr.c}">${fmt0(sr.vals[li])}</text>`;
  });
  cats.forEach((c, i) => {
    const t = String(c);
    s += `<text x="${X(i).toFixed(1)}" y="${(H - mb + 20).toFixed(1)}" text-anchor="middle" font-size="10" fill="#8b98ad">${t.length >= 6 ? t.slice(2, 4) + '-' + t.slice(4) : esc(t)}</text>`;
  });
  s += `<text x="${ml}" y="${H - 6}" font-size="10" fill="#b3bdcc">单位：${U}　鼠标悬停查看明细</text></svg>`;
  box.innerHTML = s;
}
/* ---------------- 页签①：支持业务量 ---------------- */
function renderVol() {
  const first = MONTHS[0], last = MONTHS[MONTHS.length - 1];
  const lastQty = lineQtyOf(last);
  const yoyKey = String(Number(last) - 100);
  const yoyQty = lineQtyOf(yoyKey);
  const curY = last.slice(0, 4);
  const curMs = MONTHS.filter(m => m.slice(0, 4) === curY);

  const lastNb = MONTH_LINE[last] ? MONTH_LINE[last].nb : 0;
  const lastDt = MONTH_LINE[last] ? MONTH_LINE[last].dt : 0;
  const yoyNb = MONTH_LINE[yoyKey] ? MONTH_LINE[yoyKey].nb : 0;
  const yoyDt = MONTH_LINE[yoyKey] ? MONTH_LINE[yoyKey].dt : 0;
  const dlt = (a, b) => b ? (a >= b ? '+' : '') + pctS(a - b, b) : '无同期数据';
  const lastTxt = last.slice(0, 4) + '-' + last.slice(4);

  /* ---- 装机量统计：第一行「累计装机量」、第二行「月度装机量」，各含 TTL / 笔记本 / 台式 ---- */
  $('volKpi').innerHTML =
    `<div class="kpirow"><div class="rowlab"><b></b>累计装机量（${first} ~ ${last}，共 ${MONTHS.length} 个月）</div>` +
    `<div class="grid cards">` +
    card('TTL（台）', fmt(LINE_SUM), '笔记本 + 台式，产线口径合计') +
    card('笔记本（台）', fmt(LINE_TOTAL.nb), `占 TTL ${pctS(LINE_TOTAL.nb, LINE_SUM)}（Lecoo笔记本DFC）`) +
    card('台式（台）', fmt(LINE_TOTAL.dt), `占 TTL ${pctS(LINE_TOTAL.dt, LINE_SUM)}（台式机 + 一体机）`) +
    `</div></div>` +
    `<div class="kpirow"><div class="rowlab"><b></b>月度装机量（${lastTxt}）</div>` +
    `<div class="grid cards">` +
    card('TTL（台）', fmt(lastQty), `同比 ${dlt(lastQty, yoyQty)}（${yoyKey}：${fmt(yoyQty)} 台）`) +
    card('笔记本（台）', fmt(lastNb), `同比 ${dlt(lastNb, yoyNb)}（${yoyKey}：${fmt(yoyNb)} 台）`) +
    card('台式（台）', fmt(lastDt), `同比 ${dlt(lastDt, yoyDt)}（${yoyKey}：${fmt(yoyDt)} 台）`) +
    `</div></div>`;

  $('volRule').innerHTML =
    `<b>产线口径：</b>取源表「二级产品树」<b>名称含 “lecoo” 字样</b>的 Lecoo 笔记本 / 台式机 / 一体机节点（已排除 “lecoo（SMB）”，其它产品树一律不计）：` +
    `名称含「笔记本」计入<b>笔记本产线</b>，含「台式机」或「一体机」计入<b>台式产线</b>；` +
    `笔记本 + 台式 = <b>${fmt(LINE_SUM)}</b> 台。`;

  /* ① 历史装机量年度趋势：笔记本 / 台式 各一图，柱顶为年度装机量、其上方为年比年增长 */
  const years = Array.from(new Set(MONTHS.map(m => m.slice(0, 4)))).sort();
  const yAgg = years.map(y => {
    const ms = MONTHS.filter(m => m.slice(0, 4) === y);
    const o = { nb: 0, dt: 0, months: ms.length };
    ms.forEach(m => { const q = MONTH_LINE[m]; o.nb += q.nb; o.dt += q.dt; });
    o.tot = o.nb + o.dt;
    return o;
  });
  barsYoY($('trendYearNb'), years, yAgg.map(o => o.nb), LINE.nb.c);
  barsYoY($('trendYearDt'), years, yAgg.map(o => o.dt), LINE.dt.c);
  const tailNote = `<span>${years[years.length - 1]} 年含 ${yAgg[yAgg.length - 1].months} 个月</span>`;
  $('trendYearNbLegend').innerHTML =
    `<span><i class="dot" style="background:${LINE.nb.c}"></i>笔记本产线累计 ${fmt(LINE_TOTAL.nb)} 台</span>` + tailNote;
  $('trendYearDtLegend').innerHTML =
    `<span><i class="dot" style="background:${LINE.dt.c}"></i>台式产线累计 ${fmt(LINE_TOTAL.dt)} 台</span>` + tailNote;

  /* ② 本年度月度趋势（笔记本 / 台式双折线） */
  const curAgg = { nb: 0, dt: 0 };
  curMs.forEach(m => { curAgg.nb += MONTH_LINE[m].nb; curAgg.dt += MONTH_LINE[m].dt; });
  lineTrend($('trendMonth'), curMs, [
    { n: LINE.nb.n, c: LINE.nb.c, vals: curMs.map(m => MONTH_LINE[m].nb) },
    { n: LINE.dt.n, c: LINE.dt.c, vals: curMs.map(m => MONTH_LINE[m].dt) }
  ], { W: 1320, H: 300 });
  $('trendMonthLegend').innerHTML = ['nb', 'dt'].map(k =>
    `<span><i class="dot" style="background:${LINE[k].c}"></i>${esc(LINE[k].n)} ${fmt(curAgg[k])} 台 · ${pctS(curAgg[k], curAgg.nb + curAgg.dt)}</span>`).join('') +
    `<span>${curY} 年 ${curMs.length} 个月，产线合计 ${fmt(curAgg.nb + curAgg.dt)} 台</span>`;

  /* ③ 产线结构（笔记本 / 台式） */
  hbars($('lineBars'), [
    { n: LINE.nb.n, v: LINE_TOTAL.nb, c: LINE.nb.c },
    { n: LINE.dt.n, v: LINE_TOTAL.dt, c: LINE.dt.c }
  ], LINE_SUM, ' 台');
  donut($('lineDonut'), [
    { n: LINE.nb.n, v: LINE_TOTAL.nb, c: LINE.nb.c },
    { n: LINE.dt.n, v: LINE_TOTAL.dt, c: LINE.dt.c }
  ], '产线合计');

  /* ④ 年度汇总与同比（按产线） */
  const yRows = years.map((y, i) => {
    const a = yAgg[i], prev = i > 0 ? yAgg[i - 1] : null;
    return {
      y: y, nb: a.nb, dt: a.dt, tot: a.tot, months: a.months,
      avg: a.tot / a.months,
      dtRate: (a.nb + a.dt) ? a.dt / (a.nb + a.dt) : 0,
      yoy: (prev && prev.tot) ? (a.tot - prev.tot) / prev.tot : null
    };
  });
  sortableTable($('yearTable'), [
    { k: 'y', label: '年度' },
    { k: 'nb', label: '笔记本产线（台）', num: true, f: v => fmt(v) },
    { k: 'dt', label: '台式产线（台）', num: true, f: v => fmt(v) },
    { k: 'tot', label: '合计（台）', num: true, f: v => fmt(v) },
    { k: 'avg', label: '月均（台）', num: true, f: v => fmt0(v) },
    { k: 'dtRate', label: '台式占比', num: true, f: v => (v * 100).toFixed(1) + '%' },
    { k: 'yoy', label: '同比', num: true, f: v => v === null ? '—' : (v >= 0 ? '+' : '') + (v * 100).toFixed(1) + '%' }
  ], yRows, 'y', 1);
  const peak = yRows.slice().sort((a, b) => b.tot - a.tot)[0];
  const lastY = yRows[yRows.length - 1], prevY = yRows[yRows.length - 2];
  $('yearNote').innerHTML = `峰值年度 <b>${peak.y}</b>（${fmt(peak.tot)} 台）· ${lastY.y} 年仅含 ${lastY.months} 个月` +
    (prevY && prevY.tot ? `，其同比为 ${lastY.months} 个月对 ${prevY.y} 年 12 个月的<b>非等长对比</b>` : '') + '。';

  /* ⑤ 月度 × 产线 明细（含环比） */
  const monthRows = MONTHS.map((m, i) => {
    const q = MONTH_LINE[m];
    const prev = i > 0 ? MONTH_LINE[MONTHS[i - 1]] : null;
    const tot = q.nb + q.dt;
    const pTot = prev ? prev.nb + prev.dt : 0;
    return {
      m: m, nb: q.nb, dt: q.dt, tot: tot,
      nbRate: tot ? q.nb / tot : 0,
      mom: pTot ? (tot - pTot) / pTot : null
    };
  });
  sortableTable($('volTable'), [
    { k: 'm', label: '统计年月' },
    { k: 'nb', label: '笔记本产线（台）', num: true, f: v => fmt(v) },
    { k: 'dt', label: '台式产线（台）', num: true, f: v => fmt(v) },
    { k: 'tot', label: '合计（台）', num: true, f: v => fmt(v) },
    { k: 'nbRate', label: '笔记本占比', num: true, f: v => (v * 100).toFixed(1) + '%' },
    { k: 'mom', label: '环比', num: true, f: v => v === null ? '—' : (v >= 0 ? '+' : '') + (v * 100).toFixed(1) + '%' }
  ], monthRows, 'm', -1);
}

/* ---------------- 页签①：MTM 创建统计（单一数据源：MTM-数据库.xlsx · 查询1） ----------------
   第 1 步 按「materialcode」去重（保留首次出现）
   第 2 步 在去重结果中筛 project_type=来酷 且 material_type=MTM
   第 3 步 统计 materialcode 个数，按 s4_created_date 归月（缺失退回 filled_date），汇总到年 / 月 */
const MTM_COLOR = '#2f6fed';
function renderMtm() {
  if (!MTM) { $('mtmWrap').hidden = true; return; }
  const tm = MTM.totals || { total: 0, rowsRaw: 0, uniqueInFile: 0, blankCode: 0, fallback: 0, noDate: 0 };
  const src = MTM.source || {};
  const bym = MTM.monthMap || {}, byy = MTM.yearMap || {};
  const months = (MTM.months || []).slice().sort();
  const lastM = months.length ? months[months.length - 1] : '';
  const lastY = lastM ? lastM.slice(0, 4) : '';
  const curMs = months.filter(m => m.slice(0, 4) === lastY);
  const prevM = months.length > 1 ? months[months.length - 2] : '';
  const mv = m => bym[m] || 0;
  const yv = (y, k) => (byy[y] && byy[y][k]) || 0;
  const years = Object.keys(byy).sort();
  const dlt = (a, b) => b ? (a >= b ? '+' : '') + pctS(a - b, b) : '无同期数据';
  const mTxt = lastM ? lastM.slice(0, 4) + '-' + lastM.slice(4) : '—';
  const allKeys = Object.keys(bym).sort();
  const peakM = allKeys.length ? allKeys.slice().sort((a, b) => bym[b] - bym[a])[0] : '';

  /* ---- KPI ---- */
  const mCur = mv(lastM), mPrev = prevM ? mv(prevM) : 0;
  const yCur = yv(lastY, 'n'), yPrev = yv(String(Number(lastY) - 1), 'n');
  const yMonths = yv(lastY, 'months') || 1;
  $('mtmKpi').innerHTML =
    `<div class="kpirow"><div class="rowlab"><b></b>MTM 创建量（${months.length ? months[0].slice(0, 4) + '-' + months[0].slice(4) : '—'} ~ ${mTxt}，共 ${months.length} 个月）</div>` +
    `<div class="grid cards">` +
    card('MTM 创建量合计（个）', fmt(tm.total), `materialcode 去重；去重前命中 ${fmt(tm.rowsRaw || 0)} 行`) +
    card(`${lastY} 年累计`, fmt(yCur), `同比 ${dlt(yCur, yPrev)}`) +
    card(`${mTxt} 当月`, fmt(mCur), `环比 ${prevM ? dlt(mCur, mPrev) : '无上月数据'}（${prevM ? prevM.slice(0, 4) + '-' + prevM.slice(4) : '—'}：${fmt(mPrev)} 个）`) +
    card(`${lastY} 年月均`, fmt0(yCur / yMonths), `${yMonths} 个月平均`) +
    card('单月最高', fmt(peakM ? bym[peakM] : 0), peakM ? peakM.slice(0, 4) + '-' + peakM.slice(4) : '—') +
    `</div></div>`;

  /* ---- 口径说明 ---- */
  $('mtmRule').innerHTML =
    `<b>MTM 口径（单一数据源：仅「${esc(src.file || 'MTM-数据库.xlsx')} · ${esc(src.sheet || '查询1')}」，不含其它底表）：</b>` +
    `<b>第 1 步 去重：</b>按「materialcode」去重（保留首次出现），全表 ${fmt(tm.dataRows || 0)} 行 → <b>${fmt(tm.uniqueInFile || 0)} 个编码</b>` +
    (tm.blankCode ? `（另有空编码 ${fmt(tm.blankCode)} 行已剔除）` : '') + '；' +
    `<b>第 2 步 筛选：</b>在去重结果中筛 <b>${esc(src.filter || '')}</b>，得 <b>${fmt(tm.total)} 个 materialcode</b>（去重前命中 ${fmt(tm.rowsRaw || 0)} 行）。` +
    `<b>第 3 步 归月：</b>按 s4_created_date 归月，缺失时退回 filled_date（本次 ${fmt(tm.fallback || 0)} 个编码回退），再汇总到年 / 月` +
    (tm.noDate ? `；另有 ${fmt(tm.noDate)} 个编码无日期，已计入合计但无法归月。` : '。');

  /* ---- 年度柱图（柱顶合计 / 柱上同比） ---- */
  barsYoY($('mtmYearChart'), years, years.map(y => yv(y, 'n')), MTM_COLOR,
    { W: 620, H: 300, unit: '个', capTop: '柱顶：年度 MTM 创建量　柱上：年比年增长' });
  $('mtmYearLegend').innerHTML =
    `<span><i class="dot" style="background:${MTM_COLOR}"></i>年度 MTM 创建量合计 ${fmt(tm.total)} 个</span>` +
    `<span>${lastY} 年含 ${curMs.length} 个月</span>`;

  /* ---- 本年度月度折线 ---- */
  lineTrend($('mtmMonthChart'), curMs, [{
    n: 'MTM 创建量（个）', c: MTM_COLOR, vals: curMs.map(m => mv(m))
  }], { W: 880, H: 320, unit: '个' });
  $('mtmMonthLegend').innerHTML =
    `<span><i class="dot" style="background:${MTM_COLOR}"></i>${lastY} 年 MTM 创建 ${fmt(yCur)} 个 · 月均 ${fmt0(yCur / yMonths)} 个</span>` +
    `<span>单月最高 ${fmt(peakM ? bym[peakM] : 0)} 个（${peakM ? peakM.slice(0, 4) + '-' + peakM.slice(4) : '—'}）</span>`;

  /* ---- 年度汇总表 ---- */
  const yRows = years.map((y, i) => {
    const t = yv(y, 'n'), prev = i > 0 ? yv(years[i - 1], 'n') : 0;
    const ms = (byy[y] && byy[y].months) || 1;
    return {
      y: y, n: t, months: ms, avg: t / ms,
      yoy: (i > 0 && prev) ? (t - prev) / prev : null
    };
  });
  sortableTable($('mtmYearTable'), [
    { k: 'y', label: '年度' },
    { k: 'n', label: 'MTM 创建量（个）', num: true, f: v => fmt(v) },
    { k: 'months', label: '月数', num: true, f: v => fmt(v) },
    { k: 'avg', label: '月均（个）', num: true, f: v => fmt0(v) },
    { k: 'yoy', label: '同比', num: true, f: v => v === null ? '—' : (v >= 0 ? '+' : '') + (v * 100).toFixed(1) + '%' }
  ], yRows, 'y', 1);
  const peakY = yRows.slice().sort((a, b) => b.n - a.n)[0];
  const lastRow = yRows[yRows.length - 1], prevRow = yRows[yRows.length - 2];
  $('mtmYearNote').innerHTML =
    `峰值年度 <b>${peakY ? peakY.y : '—'}</b>（${fmt(peakY ? peakY.n : 0)} 个）· ${lastY} 年仅含 ${lastRow ? lastRow.months : 0} 个月` +
    (prevRow && prevRow.n ? `，其同比为 ${lastRow.months} 个月对 ${prevRow.y} 年 ${prevRow.months} 个月的<b>非等长对比</b>` : '') +
    `。全年合计 ${fmt(tm.total)} 个 = 各年度相加；年度创建量按 materialcode 去重后计入其创建月份所属年度。`;

  /* ---- 月度明细（创建量 + 环比） ---- */
  const mRows = months.map((m, i) => {
    const t = mv(m), p = i > 0 ? mv(months[i - 1]) : 0;
    return { m: m, n: t, mom: (i > 0 && p) ? (t - p) / p : null };
  });
  sortableTable($('mtmMonthTable'), [
    { k: 'm', label: '创建年月' },
    { k: 'n', label: 'MTM 创建量（个）', num: true, f: v => fmt(v) },
    { k: 'mom', label: '环比', num: true, f: v => v === null ? '—' : (v >= 0 ? '+' : '') + (v * 100).toFixed(1) + '%' }
  ], mRows, 'm', -1);
}

/* 通用分组 */
function groupBy(arr, keyFn) {
  const m = new Map();
  arr.forEach(o => { const k = keyFn(o); if (!m.has(k)) m.set(k, []); m.get(k).push(o); });
  return m;
}

/* ---------------- 页签②：项目交付进展与风险 ----------------
   风险识别：以 SS 上市日期为基准做日期核算
   ① 样机以及SBOM维护 ≤ SS−4 周　② 首批订单release ≤ SS−3 周　③ 首批订单交付 ≤ SS+1 周
   人工维护「完成 / pending」后，红黄绿与整体进度在本页实时重算；已完成 → 紫且不进明细；未开始 / 刚创建 → 灰 */
const MI = [
  { k: 'sbom',  n: '样机以及SBOM维护', off: -28, rule: 'SS 上市 − 4 周' },
  { k: 'rel',   n: '首批订单release',  off: -21, rule: 'SS 上市 − 3 周' },
  { k: 'ship',  n: '首批订单交付',     off: 7,   rule: 'SS 上市 + 1 周' },
  { k: 'focus', n: '重点关注/推进',    off: null, rule: '管理关注项，不参与日期核算' }
];
const MS_KEY = 'lecoo_prj_manual_v1';
const DAYMS = 86400000;
function parseDay(s) {
  const m = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(String(s || '').trim());
  return m ? new Date(+m[1], +m[2] - 1, +m[3]) : null;
}
const dayStr = d => d ? d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0') : '';
const addDays = (d, n) => d ? new Date(d.getTime() + n * DAYMS) : null;
const TODAY = (() => { const t = new Date(); return new Date(t.getFullYear(), t.getMonth(), t.getDate()); })();
const LIGHT_CLS = { '红': 'red', '黄': 'yel', '绿': 'grn', '紫': 'vio', '灰': 'gry' };
const RISK_RANK = { '红': 5, '黄': 4, '绿': 3, '灰': 2, '紫': 1 };
const LK = ['红', '黄', '绿', '灰', '紫'];
let MS = {};

/* 人工维护：只记录「完成日期」（yyyy-mm-dd）。无日期=未维护，页面显示空白；
   由授权人员（邮箱验证）维护后该单元格只显示「√」，点「√」可展开完成日期；
   完成日期晚于节点要求日 → 该字段「√」标红 */
function loadMS() {
  let saved = null;
  try { saved = JSON.parse(localStorage.getItem(MS_KEY) || 'null'); } catch (e) { saved = null; }
  MS = {};
  P.forEach(p => {
    const s = {};
    MI.forEach(it => { s[it.k + 'At'] = ''; });
    MS[p.id] = s;
  });
  if (saved) Object.keys(saved).forEach(id => { if (MS[id]) MS[id] = Object.assign(MS[id], saved[id]); });
}
function saveMS() { try { localStorage.setItem(MS_KEY, JSON.stringify(MS)); } catch (e) { } }
const miAt = (id, k) => (MS[id] && MS[id][k + 'At']) || '';
const miDone = (id, k) => !!miAt(id, k);
const miCount = id => MI.filter(it => miDone(id, it.k)).length;
const dueOf = (p, it) => it.off === null ? null : addDays(parseDay(p.ss), it.off);
const isLate = (p, it) => {
  const due = dueOf(p, it), at = parseDay(miAt(p.id, it.k));
  return !!(due && at && at.getTime() > due.getTime());
};
const PBYID = {};
P.forEach(p => { PBYID[p.id] = p; });
/* 四项各 25%：1 项=25%，四项=100%；项目状态已完成的项目整体进度视为 100% */
const progressOf = id => {
  const p = PBYID[id];
  if (p && p.status === '已完成') return 1;
  return miCount(id) / MI.length;
};
const progLabel = id => Math.round(progressOf(id) * 100) + '%';

/* 单节点灯：完成且早于/等于要求日 → 绿；逾期未完成 或 逾期后才完成 → 黄；到达或超过 SS 上市日仍未完成（或 SS 之后才完成）→ 红 */
function itemLevel(p, it) {
  const done = miDone(p.id, it.k), at = parseDay(miAt(p.id, it.k)), ss = parseDay(p.ss);
  if (it.off === null) return done ? '绿' : '灰';
  if (!ss) return '灰';
  const due = addDays(ss, it.off);
  if (done) {
    if (!at) return '绿';
    if (at.getTime() >= ss.getTime()) return '红';
    return at.getTime() > due.getTime() ? '黄' : '绿';
  }
  if (TODAY.getTime() >= ss.getTime()) return '红';
  return TODAY.getTime() > due.getTime() ? '黄' : '绿';
}
const NSHORT = { sbom: '样机SBOM', rel: 'release', ship: '交付' };
/* 预警原因：简写 */
function riskOf(p) {
  if (p.status === '已完成') return { lv: '紫', reason: 'NPI已完成' };
  if (p.status !== '进行中') return { lv: '灰', reason: '尚未进入日期核算' };
  const ss = parseDay(p.ss);
  if (!ss) return { lv: '灰', reason: 'SS 上市时间缺失' };
  const bad = MI.filter(it => it.off !== null)
    .map(it => ({ it: it, lv: itemLevel(p, it), done: miDone(p.id, it.k) }))
    .filter(o => o.lv === '红' || o.lv === '黄')
    .sort((a, b) => RISK_RANK[b.lv] - RISK_RANK[a.lv]);
  if (!bad.length) return { lv: '绿', reason: '节点均在要求时间内' };
  const over = bad.filter(o => !o.done).map(o => NSHORT[o.it.k]);
  const latt = bad.filter(o => o.done).map(o => NSHORT[o.it.k]);
  const part = [];
  if (over.length) part.push(over.length === 1 && over[0] === '样机SBOM' ? '未及时完成NPI' : '超出节点要求时间：' + over.join('、'));
  if (latt.length) part.push('完成时间超期：' + latt.join('、'));
  return { lv: bad[0].lv, reason: part.join('；') };
}
/* ---------------- 编辑权限：@lenovo.com 邮箱 + 审批授权码 ----------------
   已审批名单 = 看板\approval_common.ps1 的 $EditorEmails（构建时内嵌为 D.editors），名单内邮箱输入邮箱即进入；
   未审批邮箱在弹窗点「申请权限」→ 审批人（D.approverMail）运行 s5_approve.ps1 签发授权码 → 填邮箱 + 授权码进入。
   校验内容内嵌在 HTML 中，属「防误改」软权限，不是服务器端鉴权。 */
const EDIT_KEY = 'lecoo_editor_v1';
const EDIT_CODE_KEY = 'lecoo_editor_code_v1';
const REQ_KEY = 'lecoo_edit_req_v1';
const APPROVER = String(D.approverMail || 'jiangying6@lenovo.com');
const MAIL_RE = /^[a-z0-9._%+\-]+@lenovo\.com$/;
const SECRET = String(D.editSecret || '');
const EMAILS = (D.editors || []).map(e => String(e || '').trim().toLowerCase()).filter(Boolean);
let EDIT = false, EDITOR = '';
function normMail(v) { const m = String(v || '').trim().toLowerCase(); return MAIL_RE.test(m) ? m : ''; }
/* FNV-1a 32 位：与 approval_common.ps1 的 Get-Fnv1a32 完全一致（按 UTF-8 字节） */
function fnv1a(str) {
  const b = new TextEncoder().encode(String(str));
  let h = 2166136261 >>> 0;
  for (let i = 0; i < b.length; i++) { h = (h ^ b[i]) >>> 0; h = Math.imul(h, 16777619) >>> 0; }
  return h >>> 0;
}
function hexPad(n, w) { let s = (n >>> 0).toString(16).toUpperCase(); while (s.length < w) s = '0' + s; return s; }
/* 授权码：由审批人 s5_approve.ps1 签发，只对该邮箱有效 */
function editCode(mail) {
  const m = normMail(mail);
  if (!m || !SECRET) return '';
  const h1 = fnv1a('LECO-EDIT|' + SECRET + '|' + m);
  const h2 = fnv1a('LECO-EDIT2|' + SECRET + '|' + m);
  return hexPad(h1, 8) + '-' + hexPad(h2 & 0xffff, 4);
}
function codeOk(mail, code) {
  const want = editCode(mail);
  const c = String(code || '').replace(/[\s\-]/g, '').toUpperCase();
  return !!want && c !== '' && c === want.replace('-', '');
}
function unlockEditor(m) {
  EDIT = true; EDITOR = m;
  try {
    localStorage.setItem(EDIT_KEY, m);
    localStorage.setItem(EDIT_CODE_KEY, editCode(m) || '');
    const r = loadReq();                    /* 只有本邮箱自己的申请才算「已获批」，不清别人的待审批 */
    if (r && r.m === m) localStorage.removeItem(REQ_KEY);
  } catch (x) { }
}
function tryUnlock(mail, code) {
  const raw = String(mail || '').trim();
  if (!raw) return '请输入邮箱地址（name@lenovo.com）';
  const m = normMail(raw);
  if (!m) return '邮箱格式不符合要求：仅支持联想邮箱 name@lenovo.com';
  if (EMAILS.indexOf(m) >= 0) { unlockEditor(m); return ''; }
  if (String(code || '').trim() !== '') {
    if (!SECRET) return '本看板未启用授权码校验，请让维护人把你的邮箱加入已审批名单';
    if (!codeOk(m, code)) return '授权码不正确或与邮箱不匹配：请核对维护人发来的授权码';
    unlockEditor(m); return '';
  }
  return '该邮箱尚未获批：点「申请权限」发给维护人审批，审批后凭授权码进入';
}
function loadReq() {
  try { return JSON.parse(localStorage.getItem(REQ_KEY) || 'null'); } catch (e) { return null; }
}
function copyText(txt) {
  try {
    if (navigator.clipboard && navigator.clipboard.writeText) { navigator.clipboard.writeText(txt); return; }
  } catch (x) { }
  try {
    const ta = document.createElement('textarea');
    ta.value = txt; ta.style.position = 'fixed'; ta.style.opacity = '0';
    document.body.appendChild(ta); ta.select(); document.execCommand('copy'); document.body.removeChild(ta);
  } catch (x) { }
}
function restoreEdit() {
  try {
    const e = String(localStorage.getItem(EDIT_KEY) || '').trim().toLowerCase();
    if (!normMail(e)) return;
    const code = editCode(e);
    const okCode = !!code && localStorage.getItem(EDIT_CODE_KEY) === code;
    if (EMAILS.indexOf(e) >= 0 || okCode) { EDIT = true; EDITOR = e; }
  } catch (x) { }
}

/* ---------------- 离线 XLSX 生成（ZIP store + OOXML，纯本地，无任何外部库） ---------------- */
const TE = new TextEncoder();
const CRC_T = (function () {
  const t = new Uint32Array(256);
  for (let i = 0; i < 256; i++) { let c = i; for (let k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1); t[i] = c >>> 0; }
  return t;
})();
function crc32(u8) {
  let c = 0xFFFFFFFF;
  for (let i = 0; i < u8.length; i++) c = CRC_T[(c ^ u8[i]) & 0xFF] ^ (c >>> 8);
  return (c ^ 0xFFFFFFFF) >>> 0;
}
function zipStore(list) {
  const chunks = [], central = [];
  let off = 0;
  list.forEach(f => {
    const nb = TE.encode(f.name), data = TE.encode(f.text), crc = crc32(data), n = data.length;
    const lh = new Uint8Array(30 + nb.length), lv = new DataView(lh.buffer);
    lv.setUint32(0, 0x04034b50, true); lv.setUint16(4, 20, true); lv.setUint16(6, 0x0800, true);
    lv.setUint32(14, crc, true); lv.setUint32(18, n, true); lv.setUint32(22, n, true);
    lv.setUint16(26, nb.length, true);
    lh.set(nb, 30);
    chunks.push(lh, data);
    const ch = new Uint8Array(46 + nb.length), cv = new DataView(ch.buffer);
    cv.setUint32(0, 0x02014b50, true); cv.setUint16(4, 20, true); cv.setUint16(6, 20, true);
    cv.setUint16(8, 0x0800, true); cv.setUint32(16, crc, true); cv.setUint32(20, n, true);
    cv.setUint32(24, n, true); cv.setUint16(28, nb.length, true); cv.setUint32(42, off, true);
    ch.set(nb, 46);
    central.push(ch);
    off += lh.length + n;
  });
  const cdSize = central.reduce((s, c) => s + c.length, 0);
  const eo = new Uint8Array(22), ev = new DataView(eo.buffer);
  ev.setUint32(0, 0x06054b50, true); ev.setUint16(8, list.length, true); ev.setUint16(10, list.length, true);
  ev.setUint32(12, cdSize, true); ev.setUint32(16, off, true);
  return new Blob(chunks.concat(central, [eo]), { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
}
const XESC = v => String(v === undefined || v === null ? '' : v)
  .replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&apos;' }[c]));
function xlsxBlob(rows) {
  const cl = i => { let s = '', n = i + 1; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };
  let sd = '';
  rows.forEach((row, ri) => {
    sd += '<row r="' + (ri + 1) + '">';
    row.forEach((v, ci) => {
      sd += '<c r="' + cl(ci) + (ri + 1) + '" t="inlineStr"><is><t xml:space="preserve">' + XESC(v) + '</t></is></c>';
    });
    sd += '</row>';
  });
  const H = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
  const NS = 'http://schemas.openxmlformats.org/';
  return zipStore([
    { name: '[Content_Types].xml', text: H + '<Types xmlns="' + NS + 'package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>' },
    { name: '_rels/.rels', text: H + '<Relationships xmlns="' + NS + 'package/2006/relationships"><Relationship Id="rId1" Type="' + NS + 'officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>' },
    { name: 'xl/workbook.xml', text: H + '<workbook xmlns="' + NS + 'spreadsheetml/2006/main" xmlns:r="' + NS + 'officeDocument/2006/relationships"><sheets><sheet name="交付进展" sheetId="1" r:id="rId1"/></sheets></workbook>' },
    { name: 'xl/_rels/workbook.xml.rels', text: H + '<Relationships xmlns="' + NS + 'package/2006/relationships"><Relationship Id="rId1" Type="' + NS + 'officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>' },
    { name: 'xl/worksheets/sheet1.xml', text: H + '<worksheet xmlns="' + NS + 'spreadsheetml/2006/main"><sheetData>' + sd + '</sheetData></worksheet>' }
  ]);
}
function dlBlob(blob, name) {
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = name;
  document.body.appendChild(a);
  a.click();
  setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1500);
}


const lightHTML = (lv, title) => `<span class="lt lt-${LIGHT_CLS[lv] || 'gry'}" title="${esc(title || lv + '灯')}"></span>`;
function renderPrj() {
  /* ---- 顶部统计：MTM 总数 + 按「MTM 状态」分类计数（状态取自底表「项目状态」列，不按灯统计） ---- */
  const STATUS_ORDER = ['进行中', '未开始', '刚创建', '已完成'];
  const stSet = Array.from(new Set(P.map(p => p.status || '（未填）')));
  const others = stSet.filter(s => STATUS_ORDER.indexOf(s) < 0);
  const stAll = STATUS_ORDER.concat(others.sort());
  const cntSt = k => P.filter(p => (p.status || '（未填）') === k).length;
  const needCnt = k => stSet.indexOf(k) >= 0 || cntSt(k) > 0;
  const stHint = {
    '进行中': '做日期核算，识别红/黄/绿灯',
    '未开始': '尚未启动，灰灯待核',
    '刚创建': '尚未启动，灰灯待核',
    '已完成': '紫灯，不列入下方明细'
  };
  const stSrc = D.prjStatusCol || '项目状态';
  $('prjKpi').innerHTML =
    card('MTM 总数', P.length, '数据截止 ' + String(D.prjGeneratedAt || '').slice(0, 10) +
      '　状态列：底表「' + stSrc + '」') +
    stAll.filter(needCnt).map(k => card('MTM 状态 · ' + stLabel(k), cntSt(k),
      `占全部 ${pctS(cntSt(k), P.length)} · ${stHint[k] || '其它状态'}`)).join('');

  /* ---- 整体进度分布（人工维护实时联动） ---- */
  const progBuckets = [0, 25, 50, 75, 100].map(v => ({
    n: v + '%',
    v: P.filter(p => Math.round(progressOf(p.id) * 100) === v).length,
    c: v === 100 ? '#2fae6a' : (v >= 50 ? '#4c8bf5' : (v > 0 ? '#f0a02c' : '#c3ccda'))
  }));
  donut($('progDonut'), progBuckets, 'MTM 数');

  /* ---- ODM 风险分布（红/黄/绿/灰/紫 堆叠） ---- */
  const odms = Array.from(groupBy(P, p => p.odm || '（未填写）').entries()).map(e => {
    const o = { n: e[0], v: e[1].length, r: {} };
    LK.forEach(k => o.r[k] = 0);
    e[1].forEach(p => { const lv = riskOf(p).lv; o.r[lv] = (o.r[lv] || 0) + 1; });
    return o;
  }).sort((a, b) => b.v - a.v);
  const maxOdm = Math.max.apply(null, odms.map(o => o.v).concat([1]));
  $('odmStack').innerHTML = odms.map(o => {
    let seg = '';
    LK.forEach(k => {
      if (!o.r[k]) return;
      seg += `<span title="${esc(o.n)} · ${k}灯 ${o.r[k]} 个" style="display:block;height:14px;width:${(o.r[k] / maxOdm * 100).toFixed(2)}%;background:${RISK_COLOR[k]}"></span>`;
    });
    let txt = o.v + ' 个';
    if (o.r['红']) txt += ` · <b style="color:#c0392b">红 ${o.r['红']}</b>`;
    if (o.r['黄']) txt += ` · <b style="color:#a86a10">黄 ${o.r['黄']}</b>`;
    return `<div class="hb"><span class="nm" title="${esc(o.n)}">${esc(o.n)}</span>
      <span style="display:inline-flex;width:190px;height:14px;border-radius:4px;overflow:hidden;gap:1px;flex:none">${seg}</span>
      <span class="vv">${txt}</span></div>`;
  }).join('') + `<div class="legend" style="margin-top:8px">${LK.map(k => `<span><i class="dot" style="background:${RISK_COLOR[k]}"></i>${k}灯</span>`).join('')}</div>`;

  /* 状态 / 产品线 分布 */
  const stItems = Array.from(groupBy(P, p => p.status || '（未填）').entries())
    .map(e => ({ n: e[0], lbl: stLabel(e[0]), v: e[1].length, c: STATUS_COLOR[e[0]] || '#97a3b6' })).sort((a, b) => b.v - a.v);
  const catItems = Array.from(groupBy(P, p => p.category || '（空）').entries())
    .map(e => ({ n: e[0], v: e[1].length, c: '#2f6fed' })).sort((a, b) => b.v - a.v);
  const bar = i => `<div class="hb"><span class="nm">${esc(i.lbl || i.n)}</span>
    <span class="bar" style="width:${(i.v / P.length * 68).toFixed(1)}%;background:${i.c}"></span>
    <span class="vv">${i.v} · ${pctS(i.v, P.length)}</span></div>`;
  $('mixBars').innerHTML = `<div class="sub" style="margin:2px 0 6px">MTM 状态（底表「${esc(stSrc)}」列）</div>` + stItems.map(bar).join('') +
    `<div class="sub" style="margin:14px 0 6px">产品线</div>` + catItems.map(bar).join('');

  /* ---- 下拉选项（每次重绘重建，避免重复项；value 仍为底表原值，仅文字用显示名） ---- */
  const fillSel = (id, vals, lab) => {
    const node = $(id), cur = node.value;
    while (node.options.length > 1) node.remove(1);
    vals.forEach(v => {
      const o = document.createElement('option');
      o.value = v; o.textContent = lab ? lab(v) : v; node.appendChild(o);
    });
    node.value = vals.indexOf(cur) >= 0 ? cur : '';
  };
  fillSel('fStatus', stAll, stLabel);
  fillSel('fRisk', LK);
  fillSel('fOdm', Array.from(new Set(P.map(p => p.odm || '（未填写）'))).sort());
  fillSel('fCat', Array.from(new Set(P.map(p => p.category || '（空）'))).sort());

  /* ---- 灯图例（图形化） ---- */
  $('ltLegend').innerHTML = [
    ['红', '到达/超过 SS 仍有节点未完成'],
    ['黄', '节点逾期未完成（或逾期后才完成）'],
    ['绿', '节点按期推进'],
    ['紫', 'MTM NPI已完成，不列入明细'],
    ['灰', '未开始 / 刚创建，尚未进入核算']
  ].map(x => `<span>${lightHTML(x[0])}${x[0]}灯 · ${esc(x[1])}</span>`).join('');

  /* ---- 风险预警明细（按 MTM 列示；四个字段默认空白，授权人员维护后显示 √，只读时点 √ 展开完成日期） ---- */
  const mvCell = (r, it) => {
    const at = miAt(r.id, it.k), due = dueOf(r, it), late = isLate(r, it);
    const tip = it.n + (it.off === null ? '（管理关注项，不参与日期核算）'
      : '（要求 ' + it.rule + '，即 ' + dayStr(due) + '）') +
      (at ? '　完成日期 ' + at + (late ? '，已晚于要求时间' : '，在要求时间内') : '　未维护') +
      (EDIT ? '　→ 点「√ / ＋」选择完成日期，点「×」清空即视为未完成'
        : (at ? '　→ 点「√」查看完成日期' : '　→ 需授权邮箱验证后才能维护'));
    const idk = ` data-id="${esc(r.id)}" data-k="${it.k}"`;
    const pick = `<input type="date" class="mipick"${idk} value="${esc(at)}" tabindex="-1">`;
    const chip = `<span class="mid${late ? ' late' : ''}"${idk}` +
      (EDIT ? ' title="点此修改完成日期"' : ` title="${esc(tip)}"`) + ` hidden>${esc(at)}</span>`;
    if (!at) {
      if (!EDIT) return '';                       /* 未维护 → 空白；编辑态给一个淡色「＋」入口 */
      return `<span class="mic"><button type="button" class="mick blank"${idk} title="${esc(tip)}">＋</button>${pick}</span>`;
    }
    const mark = `<button type="button" class="mick${late ? ' late' : ''}"${idk} title="${esc(tip)}">√</button>`;
    if (!EDIT) return `<span class="mic">${mark}${chip}</span>`;
    return `<span class="mic">${mark}` +
      `<button type="button" class="mix"${idk} title="清空完成日期（视为未完成）">×</button>` +
      `${pick}${chip}</span>`;
  };
  const progCell = r => `<span class="prog"><i style="width:${Math.round(progressOf(r.id) * 100)}%"></i></span><span class="pv">${progLabel(r.id)}</span>`;
  const stTag = v => {
    const c = STATUS_COLOR[v] || '#97a3b6';
    return `<span class="tag" style="background:${c}1f;color:${c}" title="底表取值：${esc(v || '—')}">${esc(stLabel(v) || '—')}</span>`;
  };
  const cols = [
    { k: 'mtm', label: 'MTM', f: v => `<span class="mtm">${esc(v || '—')}</span>` },
    { k: 'type', label: '项目类型', f: v => esc(v || '—') },
    { k: 'status', label: '项目状态', f: v => stTag(v) },
    { k: 'category', label: '产品线', f: v => esc(v || '—') },
    { k: 'odm', label: 'ODM', f: v => esc(v || '—') },
    { k: 'spare', label: '备件形式', f: v => esc(v || '—') },
    { k: 'ss', label: 'SS上市时间', f: v => v ? esc(v) : '<span class="sub">待定</span>' },
    { k: '_sbom', label: '样机以及SBOM维护', f: (v, r) => mvCell(r, MI[0]) },
    { k: '_rel', label: '首批订单release', f: (v, r) => mvCell(r, MI[1]) },
    { k: '_ship', label: '首批订单交付', f: (v, r) => mvCell(r, MI[2]) },
    { k: '_focus', label: '重点关注/推进', f: (v, r) => mvCell(r, MI[3]) },
    { k: '_prog', label: '整体进度', num: true, f: (v, r) => progCell(r) },
    { k: '_riskRank', label: '风险', num: true, f: (v, r) => lightHTML(r._risk, r._risk + '灯 · ' + r._reason) },
    { k: '_reason', label: '预警原因', f: v => `<span class="sub" style="white-space:normal;display:block;min-width:220px">${esc(v)}</span>` }
  ];
  function redraw() {
    const q = $('q').value.trim().toLowerCase();
    const fs = $('fStatus').value, fr = $('fRisk').value, fo = $('fOdm').value, fc = $('fCat').value;
    const rows = P.filter(p => p.status !== '已完成')          /* 已完成 MTM 不列入明细 */
      .map(p => {
        const rk = riskOf(p);
        return Object.assign({}, p, {
          _risk: rk.lv, _riskRank: RISK_RANK[rk.lv], _reason: rk.reason,
          _prog: Math.round(progressOf(p.id) * 100),
          _sbom: miDone(p.id, 'sbom') ? 1 : 0,
          _rel: miDone(p.id, 'rel') ? 1 : 0,
          _ship: miDone(p.id, 'ship') ? 1 : 0,
          _focus: miDone(p.id, 'focus') ? 1 : 0
        });
      })
      .filter(p => {
        if (fs && (p.status || '（未填）') !== fs) return false;
        if (fr && p._risk !== fr) return false;
        if (fo && (p.odm || '（未填写）') !== fo) return false;
        if (fc && (p.category || '（空）') !== fc) return false;
        if (q) {
          const hay = [p.name, p.type, p.category, p.odm, p.mtm, p.pm, p.id, p.series].join(' ').toLowerCase();
          if (hay.indexOf(q) < 0) return false;
        }
        return true;
      });
    const open = P.filter(p => p.status !== '已完成').length;
    const doneN = P.filter(p => p.status === '已完成').length;
    $('prjSub').textContent = `（按 MTM 列示：仅未完成 ${open} 个，「NPI已完成」的 ${doneN} 个不展示；状态取自底表「${stSrc}」列）`;
    $('cnt').textContent = `显示 ${rows.length} / ${open} 个 MTM`;
    sortableTable($('prjTable'), cols, rows, '_riskRank', -1);
  }
  redraw();
  $('q').oninput = redraw;
  ['fStatus', 'fRisk', 'fOdm', 'fCat'].forEach(id => $(id).onchange = redraw);

  /* 完成日期维护：只读点 √ 展开日期；编辑态点 √ 展开、点「＋」或日期选日期、点「×」清空 */
  const openPick = inp => {
    try { if (inp.showPicker) inp.showPicker(); else { inp.focus(); inp.click(); } }
    catch (x) { try { inp.focus(); } catch (y) { } }
  };
  $('prjTable').onclick = e => {
    const t = e.target;
    if (!t || !t.classList) return;
    const mic = t.parentNode;
    if (!mic || !mic.classList || !mic.classList.contains('mic')) return;
    const inp = mic.querySelector('input.mipick');
    const chip = mic.querySelector('.mid');
    const id = t.dataset.id, k = t.dataset.k;
    if (t.classList.contains('mix')) {              /* 清空 = 视为未完成 */
      if (!EDIT || !id || !k || !MS[id]) return;
      MS[id][k + 'At'] = '';
      saveMS(); renderPrj();
      return;
    }
    if (t.classList.contains('mid')) {              /* 编辑态点日期 → 修改；只读态点日期 → 收起 */
      if (EDIT && inp) openPick(inp);
      else if (!EDIT && chip) chip.hidden = true;
      return;
    }
    if (!t.classList.contains('mick')) return;
    if (chip) chip.hidden = !chip.hidden;           /* 点击 √ / ＋ 展开或收起完成日期 */
    if (EDIT && inp && !miAt(id, k)) openPick(inp); /* 空白「＋」→ 直接打开日期选择器 */
  };
  $('prjTable').onchange = e => {
    const t = e.target;
    if (!t || !t.classList || !t.classList.contains('mipick') || !EDIT) return;
    const id = t.dataset.id, k = t.dataset.k, v = parseDay(t.value) ? t.value : '';
    if (!id || !k) return;
    const s = MS[id] || (MS[id] = {});
    s[k + 'At'] = v;
    saveMS();
    renderPrj();
  };

  /* 编辑状态（按钮文字 / 当前编辑人 / 维护说明 / 清空按钮）：验证通过或退出编辑后都需刷新 */
  const renderEditState = () => {
    $('btnEdit').textContent = EDIT ? '退出编辑' : '编辑';
    $('editWho').textContent = EDIT ? '编辑中：' + EDITOR : '';
    const pendReq = loadReq();
    $('mvHint').innerHTML = `<b>人工维护：</b>「样机以及SBOM维护 / 首批订单release / 首批订单交付 / 重点关注/推进」默认显示为空白；` +
      `点右上角 <b>编辑</b> → 输入你的 <b>name@lenovo.com</b> 邮箱：已在已审批名单内直接进入，未审批的点「申请权限」提交给审批人 <b>${esc(APPROVER)}</b>，审批通过后凭<b>授权码</b>进入；` +
      `进入后点单元格里的 <b>＋</b>（已有值点 <b>√</b>）选择 <b>完成日期</b>，点 <b>×</b> 清空（清空即视为未完成）；` +
      `维护后该字段只显示 <b>√</b>，点 <b>√</b> 可展开 / 收起完成日期；完成日期晚于节点要求时间的，<b style="color:#c0392b">√ 显示为红色</b>。` +
      `维护结果保存在本机浏览器（localStorage），整体进度、风险灯与上方统计即时重算；` +
      `换电脑 / 换文件路径 / 清浏览器数据后需重新维护，建议维护完点「导出.xlsx」留档。` +
      (EDIT ? `<div style="margin-top:8px"><button class="btn" id="btnClearAll" type="button">清空全部维护值</button></div>`
        : (pendReq ? ` <span style="color:#8a5a00"><b>待审批：</b>${esc(pendReq.m)}（申请号 ${esc(pendReq.id)}，审批通过后凭授权码进入）</span>` : ''));
    const ca = $('btnClearAll');
    if (ca) ca.onclick = () => {
      if (!confirm('将清除本机保存的全部完成日期（恢复为空白），确定继续？')) return;
      try { localStorage.removeItem(MS_KEY); } catch (e) { }
      loadMS();
      renderPrj();
    };
  };
  renderEditState();

  /* 导出人工维护结果（离线生成真正的 .xlsx：ZIP + OOXML，全部本地完成，不联网） */
  $('btnExport').onclick = () => {
    const head = ['MTM', '项目类型', '项目状态', 'MTM状态', '产品线', 'ODM', '备件形式', 'SS上市时间',
      '样机以及SBOM维护', '首批订单release', '首批订单交付', '重点关注/推进', '整体进度', '风险', '预警原因', '项目名称', '项目ID'];
    const rows = [head];
    P.forEach(p => {
      const rk = riskOf(p);
      rows.push([p.mtm, p.type, p.status, stLabel(p.status), p.category, p.odm, p.spare, p.ss,
        miAt(p.id, 'sbom'), miAt(p.id, 'rel'), miAt(p.id, 'ship'), miAt(p.id, 'focus'),
        progLabel(p.id), rk.lv + '灯', rk.reason, p.name, p.id]);
    });
    dlBlob(xlsxBlob(rows), '来酷项目交付进展_' + dayStr(TODAY) + '.xlsx');
  };

  /* 编辑权限：仅 @lenovo.com 邮箱 + 须经审批（白名单/密钥在 approval_common.ps1，发码工具 s5_approve.ps1） */
  const openGate = () => {
    $('gateErr').textContent = '';
    $('gateInfo').textContent = '';
    $('gateReq').hidden = true;
    $('gateReq').innerHTML = '';
    $('gateCode').value = '';
    const pend = loadReq();
    $('gateMail').value = pend ? pend.m : '';
    $('gate').hidden = false;
    if (pend) {
      $('gateInfo').textContent = '待审批：' + pend.m + '（申请号 ' + pend.id + '，提交于 ' + (pend.t2 || '—') + '）';
    }
    setTimeout(() => { try { (pend ? $('gateCode') : $('gateMail')).focus(); } catch (e) { } }, 30);
  };
  $('btnEdit').onclick = () => {
    if (EDIT) {
      EDIT = false; EDITOR = '';
      try { localStorage.removeItem(EDIT_KEY); localStorage.removeItem(EDIT_CODE_KEY); } catch (e) { }
      renderEditState();
      renderPrj();
      return;
    }
    openGate();
  };
  $('gateCancel').onclick = () => { $('gate').hidden = true; };
  $('gateOk').onclick = () => {
    const err = tryUnlock($('gateMail').value, $('gateCode').value);
    if (err) { $('gateErr').textContent = err; $('gateInfo').textContent = ''; return; }
    $('gate').hidden = true;
    renderEditState();
    renderPrj();
  };
  /* 申请权限：生成申请号 + 申请内容，复制或邮件发给审批人；审批后凭授权码进入 */
  $('gateApply').onclick = () => {
    const m = normMail($('gateMail').value);
    $('gateInfo').textContent = '';
    if (!m) { $('gateErr').textContent = '邮箱格式不符合要求：仅支持联想邮箱 name@lenovo.com'; return; }
    $('gateErr').textContent = '';
    if (EMAILS.indexOf(m) >= 0) {
      $('gateReq').hidden = false;
      $('gateReq').innerHTML = `<b>${esc(m)}</b> 已在已审批名单内，直接点「验证并进入编辑」即可。`;
      return;
    }
    const now = new Date();
    const req = {
      m: m,
      id: 'REQ-' + hexPad(fnv1a('LECO-REQ|' + m + '|' + now.toISOString()), 6),
      v: String(D.generatedAt || ''),
      t2: now.toLocaleString('zh-CN', { hour12: false })
    };
    const body = [
      '【看板编辑权限申请】',
      '邮箱：' + m,
      '申请号：' + req.id,
      '看板版本：' + (req.v || '—'),
      '申请时间：' + req.t2,
      '',
      '请审批并回复授权码（授权码只对该邮箱有效）。'
    ].join('\r\n');
    try { localStorage.setItem(REQ_KEY, JSON.stringify(req)); } catch (e) { }
    renderEditState();
    $('gateReq').hidden = false;
    $('gateReq').innerHTML =
      `<div>申请号 <code>${esc(req.id)}</code></div>` +
      `<div>邮箱 <code>${esc(m)}</code></div>` +
      `<div>看板版本 ${esc(req.v || '—')}　申请时间 ${esc(req.t2)}</div>` +
      `<div class="reqact">` +
      `<button class="btn" id="gateCopy" type="button">复制申请</button>` +
      `<button class="btn" id="gateMailSend" type="button">邮件发给审批人</button>` +
      `</div>` +
      `<div class="sub" style="margin-top:6px">审批人：<b>${esc(APPROVER)}</b>。审批通过后，把该邮箱与授权码填入上方两个输入框即可进入编辑；本机已记为「待审批」。</div>`;
    $('gateCopy').onclick = () => {
      copyText(body);
      const b = $('gateCopy');
      if (!b) return;
      b.textContent = '已复制';
      setTimeout(() => { if ($('gateCopy')) $('gateCopy').textContent = '复制申请'; }, 1600);
    };
    $('gateMailSend').onclick = () => {
      const href = 'mailto:' + APPROVER +
        '?subject=' + encodeURIComponent('【看板编辑权限申请】' + m) +
        '&body=' + encodeURIComponent(body);
      try { location.href = href; } catch (e) { }
    };
  };
  $('gateMail').oninput = () => { $('gateErr').textContent = ''; };
  $('gateCode').oninput = () => { $('gateErr').textContent = ''; };
  $('gateMail').onkeydown = e => { if (e.key === 'Enter') { try { $('gateCode').focus(); } catch (x) { } } };
  $('gateCode').onkeydown = e => { if (e.key === 'Enter') $('gateOk').click(); };
  $('gate').onclick = e => { if (e.target === $('gate')) $('gate').hidden = true; };

  $('prjTip').innerHTML =
    `<b>风险识别口径（仅「NPI准备中」MTM 做日期核算，基准为 SS 上市日期）：</b>` +
    `① 样机以及SBOM维护 ≤ SS−4 周；② 首批订单release ≤ SS−3 周；③ 首批订单交付 ≤ SS+1 周。` +
    `节点按期（未到期，或已在要求日之前标记完成）→ <b>绿灯</b>；超过要求日仍未完成、或逾期后才标记完成 → <b>黄灯</b>；` +
    `到达 / 超过 SS 上市日期仍未完成、或 SS 之后才标记完成 → <b>红灯</b>。` +
    `<br><b>状态显示名（取值仍为底表「${esc(stSrc)}」列原值）：</b>「进行中」→ <b>NPI准备中</b>；「已完成」→ <b>NPI已完成</b>；「未开始 / 刚创建」原样显示。` +
    `<br><b>其它状态：</b>「NPI已完成」→ <b>紫灯</b>且不列入明细；「未开始 / 刚创建」→ <b>灰灯</b>（尚未进入交付核算）；SS 上市日期缺失 → 灰灯。` +
    `<br><b>整体进度：</b>样机以及SBOM维护 / 首批订单release / 首批订单交付 / 重点关注/推进 四项各 25%（维护 1 项 = 25%，四项全完成 = 100%）；「NPI已完成」的整体进度按 100% 计。` +
    `<br><b>字段维护：</b>四个字段默认空白；<b>编辑权限需审批</b> —— 仅 <b>name@lenovo.com</b> 邮箱，已审批名单内的邮箱点「编辑」输入邮箱即可，未审批邮箱需在弹窗内「申请权限」并经看板维护人（${esc(APPROVER)}）审批后凭授权码进入；进入后可选填 <b>完成日期</b>，维护后该字段显示 <b>√</b>（点 √ 可展开完成日期，编辑态点日期或「＋」可改、点「×」清空），完成日期晚于节点要求时间的 <b style="color:#c0392b">√ 标红</b>。` +
    `<br><b>预警原因（简写）：</b>未及时完成NPI / 超出节点要求时间：样机SBOM、release、交付 / 完成时间超期：… ；无异常显示「节点均在要求时间内」。` +
    `<br><b>列示口径：</b>明细以 <b>MTM 型号</b> 作为行标识（一个 MTM 一行；来源「项目名称」在导出文件末列备查）。` +
    `<br><span style="color:#6b7a90">本页与「支持业务量」为两部分独立数据（源表 / 主键 / 口径均不同），看板不做关联钻取。</span>`;
}
/* ---------------- 启动 ---------------- */
(function init() {
  try {
    const first = MONTHS[0], last = MONTHS[MONTHS.length - 1];
    $('metaLine').textContent =
      `业务量截止 ${last.slice(0, 4)}-${last.slice(4)}（${first.slice(0, 4)}-${first.slice(4)} 起 ${MONTHS.length} 个月，产线合计 ${fmt(LINE_SUM)} 台） · MTM ${P.length} 个 · MTM 创建 ${MTM ? fmt(MTM.totals.total) : '—'} 个 · 生成于 ${D.generatedAt}`;
    $('foot').innerHTML =
      `数据来源：<b>${esc(V.sourceFile || '')}</b>（业务量）、<b>${esc(D.prjSourceFile || '')}</b>（项目交付）` +
      (MTM ? `、<b>${esc((MTM.source && MTM.source.file) || 'MTM-数据库.xlsx')}</b>（MTM 创建量 = ${fmt(MTM.totals.total)} 个）` : '') + `。` +
      `取数口径：${esc(D.ruleText || '')}` +
      (MTM ? ` MTM 口径：${esc(MTM.ruleText || '')}` : '') + `。` +
      `展示口径：仅统计 <b>笔记本产线 / 台式产线</b> —— 产品树节点名称含 lecoo 的 Lecoo 笔记本 / 台式机 / 一体机（不含 SMB），` +
      `含「笔记本」为笔记本产线，含「台式机 / 一体机」为台式产线；其它产品树一律不计入本页装机量统计。` +
      `MTM 创建量<b>只取 MTM-数据库 · 查询1</b> 这一张底表（按 materialcode 先去重、再筛 project_type=来酷 且 material_type=MTM），与装机量、项目交付均不做关联。` +
      `编辑权限：仅 <b>name@lenovo.com</b> 邮箱且须经审批（审批人 ${esc(APPROVER)}）—— 已审批名单内邮箱直接进入，其余需「申请权限」并凭审批后签发的授权码进入；` +
      `完成日期等维护结果只存在本机浏览器，不会回写底表。本看板为单文件离线版本，数据已内嵌，可直接分发给他人查看（无需联网、无需 Excel）。`;

    document.querySelectorAll('nav button').forEach(b => b.onclick = () => {
      document.querySelectorAll('nav button').forEach(x => x.classList.toggle('active', x === b));
      $('tab-vol').hidden = b.dataset.tab !== 'vol';
      $('tab-prj').hidden = b.dataset.tab !== 'prj';
      window.scrollTo(0, 0);
    });

    renderVol();
    renderMtm();
    loadMS();
    restoreEdit();
    renderPrj();
  } catch (e) {
    const box = document.createElement('div');
    box.style.cssText = 'margin:20px;padding:16px;border:1px solid #e05252;border-radius:10px;background:#fdecec;color:#c0392b;font-size:13px;white-space:pre-wrap';
    box.textContent = '看板渲染出错：' + (e && e.stack ? e.stack : e);
    document.body.insertBefore(box, document.body.firstChild);
  }
})();

</script>
</body>
</html>
'@
# ---------- 写出离线 HTML ----------
$html = $html.Replace('__PAYLOAD__', $json)
$utf8 = New-Object System.Text.UTF8Encoding($false)
[System.IO.File]::WriteAllText($OutHtml, $html, $utf8)

$kb = [math]::Round((Get-Item -LiteralPath $OutHtml).Length / 1KB, 1)
Write-Host '[s4] 完成' -ForegroundColor Green
Write-Host ("     输出：{0}（{1} KB）" -f $OutHtml, $kb) -ForegroundColor Green
$stMap = @{ '进行中' = 'NPI准备中'; '已完成' = 'NPI已完成' }
$stTxt = (@($out | ForEach-Object { [string]$_.status } | Group-Object | Sort-Object Count -Descending |
    ForEach-Object { $nm = if ($stMap.ContainsKey($_.Name)) { $stMap[$_.Name] } else { $_.Name }; $nm + ' ' + $_.Count }) -join ' / ')
Write-Host ("     MTM 状态（底表「项目状态」列）：{0}（合计 {1} 个）" -f $stTxt, $out.Count) -ForegroundColor Green
Write-Host '     风险灯 / 整体进度由页面按「SS 上市日期 + 人工维护状态」实时计算，可在页面上直接维护。' -ForegroundColor DarkGray
Write-Host '     双击 HTML 即可离线查看（数据已内嵌）。' -ForegroundColor DarkGray
