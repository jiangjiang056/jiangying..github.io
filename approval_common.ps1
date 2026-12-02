#Requires -Version 5.1
# =====================================================================
# approval_common.ps1   看板编辑权限：白名单 / 审批人 / 授权码算法（唯一来源）
#   被 s4_html.ps1（构建时内嵌）与 s5_approve.ps1（审批发码）共同引用，
#   两处算法必须一致，因此只在这里定义一次。
#
#   ★ 修改 $ApprovalSecret 后：之前发出的所有授权码立即失效，
#     且必须重新运行 s4_html.ps1（或 build_all.ps1）后再分发 HTML。
# =====================================================================

# 审批人邮箱：所有编辑权限申请都发到这里，由该邮箱持有人审批
$ApproverMail = 'jiangying6@lenovo.com'

# 邮箱格式：仅接受联想企业邮箱 name@lenovo.com（不区分大小写）
$MailPattern = '^[a-z0-9._%+\-]+@lenovo\.com$'

# 已审批名单：列在这里的邮箱属于「已批准」，在页面输入邮箱即可进入编辑模式
#   留空 = 只能凭授权码进入；多个邮箱用逗号分隔；不区分大小写。
$EditorEmails = @(
    'jiangying6@lenovo.com'   # 看板维护人本人（审批人）
)

# 授权码密钥：s5_approve.ps1 用它签发，页面用同值校验
$ApprovalSecret = 'Lecoo-BJ-2026#Edit'

# 规范化邮箱：格式合法返回小写邮箱，否则返回 $null
function ConvertTo-EditMail {
    param([string]$Email)
    $m = ([string]$Email).Trim().ToLower()
    if ($m -eq '') { return $null }
    if ($m -notmatch $MailPattern) { return $null }
    return $m
}

# FNV-1a 32 位（与页面 JS 中的 fnv1a 完全一致，按 UTF-8 字节计算）
function Get-Fnv1a32 {
    param([string]$Text)
    $mask = [uint64]4294967295                      # 注意：不能用 0xFFFFFFFF（PS 5.1 会当成 -1）
    $h = [uint64]2166136261
    foreach ($b in [System.Text.Encoding]::UTF8.GetBytes([string]$Text)) {
        $h = ($h -bxor [uint64]$b) -band $mask
        $h = ($h * [uint64]16777619) -band $mask
    }
    return [uint32]$h
}

# 生成授权码：XXXXXXXX-XXXX（对该邮箱唯一、可重复使用、不随看板版本变化）
function Get-EditCode {
    param([string]$Email)
    $m = ConvertTo-EditMail $Email
    if (-not $m) { throw ('邮箱格式不符合要求（需为 name@lenovo.com）：' + $Email) }
    $h1 = Get-Fnv1a32 ('LECO-EDIT|' + $ApprovalSecret + '|' + $m)
    $h2 = Get-Fnv1a32 ('LECO-EDIT2|' + $ApprovalSecret + '|' + $m)
    return ('{0:X8}-{1:X4}' -f $h1, ($h2 -band 0xFFFF))
}
