#Requires -Version 5.1
# =====================================================================
# s5_approve.ps1   看板编辑权限 · 审批发码（人工工具，不进 build_all 构建链）
#
#   审批人（$ApproverMail）收到申请人从页面「申请权限」发来的邮箱/申请号后，
#   运行本脚本生成「授权码」，申请人把授权码填进页面「编辑权限验证」弹窗即可。
#
#   用法：
#     .\s5_approve.ps1 -Email zhangsan@lenovo.com            # 只签发授权码
#     .\s5_approve.ps1 -Email zhangsan@lenovo.com -Approve   # 同时加入已审批名单
#     .\s5_approve.ps1 -List                                 # 查看当前已审批名单
#
#   说明：授权码只对该邮箱有效、可重复使用，改 $ApprovalSecret 后全部失效。
#         加入名单（-Approve）后需重新运行 s4_html.ps1（或 build_all.ps1）才生效。
# =====================================================================
param(
    [string[]]$Email = @(),
    [switch]$Approve,
    [switch]$List
)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'approval_common.ps1')

# 支持 powershell -File 传参（逗号/分号/空格分隔也可一次审批多人）
$Email = @($Email | ForEach-Object { ([string]$_) -split '[,;，；\s]+' } | Where-Object { $_ -ne '' })

$Common = Join-Path $PSScriptRoot 'approval_common.ps1'

# 把邮箱追加到 approval_common.ps1 的 $EditorEmails 名单（返回 $true = 已新增）
function Add-ApprovedEmail {
    param([string]$Mail, [string]$Path)
    $txt = [System.IO.File]::ReadAllText($Path, [System.Text.Encoding]::UTF8)
    $lines = New-Object System.Collections.ArrayList
    foreach ($l in ($txt -split "`r?`n")) { [void]$lines.Add($l) }
    $start = -1
    for ($i = 0; $i -lt $lines.Count; $i++) { if ($lines[$i] -match '^\s*\$EditorEmails\s*=\s*@\(') { $start = $i; break } }
    if ($start -lt 0) { throw '未在 approval_common.ps1 中找到「$EditorEmails = @(」定义' }
    $end = -1
    for ($i = $start + 1; $i -lt $lines.Count; $i++) { if ($lines[$i] -match '^\s*\)\s*$') { $end = $i; break } }
    if ($end -lt 0) { throw '$EditorEmails 定义缺少右括号' }
    $pat = "'" + [regex]::Escape($Mail) + "'"
    for ($i = $start + 1; $i -lt $end; $i++) { if ($lines[$i] -match $pat) { return $false } }
    $stamp = (Get-Date).ToString('yyyy-MM-dd')
    $lines.Insert($end, ("    '{0}',   # 审批 {1}" -f $Mail, $stamp))
    Copy-Item -LiteralPath $Path -Destination ($Path + '.bak') -Force
    [System.IO.File]::WriteAllText($Path, ($lines -join "`r`n"), (New-Object System.Text.UTF8Encoding($true)))
    return $true
}

Write-Host ''
Write-Host '==============================================================' -ForegroundColor DarkCyan
Write-Host '  看板编辑权限 · 审批发码' -ForegroundColor Cyan
Write-Host ('  审批人：' + $ApproverMail + '    ' + (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')) -ForegroundColor DarkCyan
Write-Host '==============================================================' -ForegroundColor DarkCyan

if ($List -or $Email.Count -eq 0) {
    Write-Host ''
    Write-Host '当前已审批名单（输入邮箱即可进入编辑模式）：' -ForegroundColor Yellow
    if (@($EditorEmails).Count -eq 0) { Write-Host '  （空）— 任何人只能凭授权码进入' -ForegroundColor DarkGray }
    foreach ($e in @($EditorEmails)) {
        if (-not ([string]$e).Trim()) { continue }
        $m = ConvertTo-EditMail $e
        if ($m) { Write-Host ('  · {0}   授权码 {1}' -f $m, (Get-EditCode $m)) -ForegroundColor Green }
        else { Write-Host ('  · {0}   [格式不合法，已忽略]' -f $e) -ForegroundColor Red }
    }
    Write-Host ''
    Write-Host '签发授权码：s5_approve.ps1 -Email name@lenovo.com [-Approve]' -ForegroundColor DarkGray
    if ($Email.Count -eq 0) { return }
}

$changed = $false
foreach ($raw in $Email) {
    $m = ConvertTo-EditMail $raw
    Write-Host ''
    if (-not $m) {
        Write-Host ('[跳过] 邮箱格式不符合要求（需为 name@lenovo.com）：' + $raw) -ForegroundColor Red
        continue
    }
    $inList = @($EditorEmails | ForEach-Object { ([string]$_).Trim().ToLower() }) -contains $m
    $code = Get-EditCode $m
    Write-Host ('  邮箱        : ' + $m) -ForegroundColor White
    Write-Host ('  已在白名单  : ' + $(if ($inList) { '是（输入邮箱即可进入）' } else { '否（需授权码，或加入白名单）' })) -ForegroundColor Gray
    Write-Host ('  授权码      : ' + $code) -ForegroundColor Green
    if ($Approve) {
        if ($inList) { Write-Host '  -Approve    : 已在名单内，无需重复添加' -ForegroundColor DarkGray }
        elseif (Add-ApprovedEmail -Mail $m -Path $Common) { $changed = $true; Write-Host '  -Approve    : 已加入 approval_common.ps1 的 $EditorEmails（原文件备份为 .bak）' -ForegroundColor Yellow }
        else { Write-Host '  -Approve    : 名单内已存在同名条目，未改动' -ForegroundColor DarkGray }
    }
}

Write-Host ''
Write-Host '--------------------------------------------------------------' -ForegroundColor DarkCyan
Write-Host ' ① 把「授权码」发给申请人：页面「编辑」→ 填邮箱 + 授权码 → 验证并进入编辑。' -ForegroundColor Gray
Write-Host '    授权码只对该邮箱有效，可重复使用（换电脑 / 清浏览器后重新输入即可）。' -ForegroundColor DarkGray
Write-Host ' ② 若希望该邮箱以后免输授权码：加 -Approve 重跑本脚本，' -ForegroundColor Gray
Write-Host '    然后重新运行 s4_html.ps1（或 build_all.ps1）并分发新的 HTML。' -ForegroundColor DarkGray
Write-Host ' ③ 改动 approval_common.ps1 中的 $ApprovalSecret 会让所有旧授权码失效。' -ForegroundColor DarkGray
if ($changed) { Write-Host ' ※ 你刚修改了白名单，请记得重跑 s4_html.ps1（或 build_all.ps1）。' -ForegroundColor Yellow }
Write-Host ''
