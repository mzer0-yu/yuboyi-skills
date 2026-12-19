#requires -Version 5.1

<#
.SYNOPSIS
在技能所在机器追加一次本地反馈，或按版本只读汇总。
.DESCRIPTION
支持 Windows PowerShell 5.1 和 PowerShell 7。按已有证据填写，不为反馈重跑测试。
Checks、Refactor、Cleanup 和 Rules 已检查且无异常用 ok，不适用用 na，未评估可省略（unknown）。
脚本按项目路径或显式标识的哈希区分项目，按 SKILL.md 的哈希区分版本。
首次有效写入时在技能库旁创建 skill-feedback/optimize-project-for-agents.jsonl。
只读任务不追加。写入失败不阻塞项目交付。禁止上传反馈数据。
.PARAMETER Result
追加记录时传 done（完成）、partial（部分完成）或 blocked（受阻）。
.PARAMETER ProjectId
可选。省略时从本地项目根目录运行。远程项目可在本地任意目录传入稳定、非敏感的项目别名。
首尾空白忽略，区分大小写，不解析路径或连接远端。不同远端项目使用不同别名，同一项目复用同一别名。
记录仅保存标识的哈希。汇总仍覆盖全部项目。
.PARAMETER Scope
full 表示全面优化（默认），focused 表示专项。
.PARAMETER Checks
验收负担过重用 slow。可用 check_s 和 repeats 记录依据。
.PARAMETER Refactor
无益的重构、改名、移动或合并用 unnecessary。
.PARAMETER Cleanup
误判用 misclassified，漏清用 missed，旧产物再生用 regenerated，误删用 deleted。
.PARAMETER Rules
规则冲突用 conflict，遗漏用 gap，妨碍执行用 obstacle。区分项目特例与共性问题。
.PARAMETER Critical
标记严重问题，如数据损坏或错误验收。误删自动标记。另行立即告知用户。
.PARAMETER Metrics
仅填实测的非负数，缺数据时省略。键名区分大小写。
单值为 elapsed_s（总耗时，秒）、check_s（验收耗时，秒）、repeats（重复验证次数）、
renames（改名数）、moves（移动数）、merges（合并数）。
以下指标传同口径的两个值，顺序为优化前、优化后。
tokens（任务上下文）、calls（工具调用）、rounds（交互轮次）、reads（读取次数）、
ms（任务耗时，毫秒）、throughput（吞吐量）、ram_mb（内存）、disk_mb（硬盘占用）、
write_mb（窗口内写入量）、writes_s（每秒写入次数）、flushes_s（每秒强制同步次数）。
.PARAMETER Finding
已脱敏的现象和证据，最多 160 字符。两项备注均禁止项目名、路径、凭据、代码、原始日志和用户内容。
.PARAMETER Suggestion
可行的改进建议，最多 160 字符。无建议时省略。技能修订由用户决定。
.PARAMETER Summary
按版本汇总任务结果、问题、测量覆盖和指标变化。允许旧记录缺少可选字段。严重标记须为布尔值，任务结果、范围和评价须符合写入时的取值规则。异常记录整条跳过，计入 skipped。只读，不创建存储。仅在用户要求时使用。
trends 按任务结果、指标和方向计数，如 done.ms.down。up、down、same 表示上升、下降、持平。
结合任务完成情况、测量波动和资源取舍判断效果。
.OUTPUTS
追加成功返回 recorded。异常备注被过滤时返回 recorded_without_unsafe_notes。
未记录返回 feedback_skipped 及阶段。汇总返回 JSON。
.EXAMPLE
./feedback.ps1 -Result done -Scope focused -Checks ok -Refactor ok -Cleanup na -Rules ok
.EXAMPLE
./feedback.ps1 -Result partial -Checks slow -Metrics @{check_s=24; repeats=2; calls=6,4; ms=145,92} -Finding '重复构建两次'
.EXAMPLE
./feedback.ps1 -Result done -ProjectId bench01-export -Scope focused
.EXAMPLE
./feedback.ps1 -Summary
#>
[CmdletBinding()]
param(
    [switch]$Summary,
    [ValidateSet('done','partial','blocked')][string]$Result,
    [ValidateSet('full','focused')][string]$Scope = 'full',
    [ValidateSet('unknown','na','ok','slow')][string]$Checks = 'unknown',
    [ValidateSet('unknown','na','ok','unnecessary')][string]$Refactor = 'unknown',
    [ValidateSet('unknown','na','ok','misclassified','missed','regenerated','deleted')][string]$Cleanup = 'unknown',
    [ValidateSet('unknown','na','ok','conflict','gap','obstacle')][string]$Rules = 'unknown',
    [switch]$Critical,
    [hashtable]$Metrics = @{},
    [string]$Finding,
    [string]$Suggestion,
    [string]$ProjectId
)

$ErrorActionPreference = 'Stop'
function Get-FeedbackId([string]$Value) {
    $bytes = [Text.Encoding]::UTF8.GetBytes($Value)
    $sha = [Security.Cryptography.SHA256]::Create()
    try { [BitConverter]::ToString($sha.ComputeHash($bytes),0,8).Replace('-','') }
    finally { $sha.Dispose() }
}

function Test-FeedbackLink([IO.FileSystemInfo]$Item) {
    try { return ([IO.File]::GetAttributes($Item.FullName) -band [IO.FileAttributes]::ReparsePoint) -ne 0 }
    catch [IO.FileNotFoundException] { return $false }
    catch [IO.DirectoryNotFoundException] { return $false }
}

function Resolve-FeedbackDirectory([IO.DirectoryInfo]$Directory) {
    for ($depth = 0; $depth -lt 40; $depth++) {
        if (!(Test-FeedbackLink $Directory)) { return $Directory }
        $target = @((Get-Item -LiteralPath $Directory.FullName -Force).Target)[0]
        if (!$target) { throw 'Cannot resolve skill directory' }
        $Directory = [IO.DirectoryInfo]::new([IO.Path]::Combine($Directory.Parent.FullName, $target))
    }
    throw 'Too many directory links'
}

function ConvertTo-FeedbackMap($Object) {
    if ($Object -isnot [pscustomobject]) { throw 'Expected JSON object' }
    $map = @{}
    foreach ($property in $Object.psobject.Properties) {
        $map[$property.Name] = $property.Value
    }
    return $map
}

function Assert-FeedbackMetrics($Metrics) {
    if ($Metrics -isnot [Collections.IDictionary]) { throw 'Expected metric map' }
    # Only measured scalar counts/times and comparable [before, after] pairs.
    $single = 'elapsed_s','check_s','repeats','renames','moves','merges'
    $pairs = 'tokens','calls','rounds','reads','ms','throughput','ram_mb','disk_mb','write_mb','writes_s','flushes_s'
    foreach ($key in $Metrics.psbase.Keys) {
        $values = @($Metrics[$key])
        if ($key -cin $single) { $n = 1 }
        elseif ($key -cin $pairs) { $n = 2 }
        else { throw 'Unknown metric' }
        if ($values.Count -ne $n) { throw 'Wrong measurement shape' }
        foreach ($x in $values) {
            if (($x -isnot [int] -and $x -isnot [long] -and $x -isnot [double] -and $x -isnot [decimal]) -or
                [double]::IsNaN($x) -or [double]::IsInfinity($x) -or $x -lt 0) { throw 'Expected finite nonnegative metric' }
        }
    }
}

# Never use the project working directory as a log destination.
$stage = 'storage'
try {
    $skill = Resolve-FeedbackDirectory ([IO.DirectoryInfo]::new($PSScriptRoot).Parent)
    # Keep history beside the installed skill collection, regardless of its name.
    $library = Resolve-FeedbackDirectory $skill.Parent
    $base = $library.Parent
    if (!$base -or !$base.Exists) { throw 'No local storage parent' }
    $dir = [IO.DirectoryInfo]::new([IO.Path]::Combine($base.FullName, 'skill-feedback'))
    $file = [IO.FileInfo]::new([IO.Path]::Combine($dir.FullName, 'optimize-project-for-agents.jsonl'))
    if ((Test-FeedbackLink $dir) -or (Test-FeedbackLink $file) -or [IO.File]::Exists($dir.FullName) -or
        [IO.Directory]::Exists($file.FullName)) { throw 'Unexpected feedback path' }

    if ($Summary) {
        $stats = @{}
        $bad = 0
        if (!(Test-Path -LiteralPath $file.FullName -ErrorAction Stop)) {
            return (@{versions=$stats; skipped=$bad} | ConvertTo-Json -Compress)
        }
        # Reuse the writer's accepted values, once per summary.
        $allowed = @{}
        foreach ($field in 'result','scope','checks','refactor','cleanup','rules') {
            $rule = $PSCmdlet.MyInvocation.MyCommand.Parameters[$field].Attributes |
                Where-Object { $_ -is [System.Management.Automation.ValidateSetAttribute] }
            $allowed[$field] = $rule.ValidValues
        }
        foreach ($line in [IO.File]::ReadLines($file.FullName)) {
            # Check the entire record before updating any counters.
            try {
                if ($line -notmatch '^\s*\{') { throw 'Expected record' }
                $row = ConvertTo-FeedbackMap (ConvertFrom-Json -InputObject $line -ErrorAction Stop)
                if ($row -isnot [Collections.IDictionary] -or
                    ($row.schema -isnot [int] -and $row.schema -isnot [long]) -or $row.schema -ne 1 -or
                    $row.version -isnot [string] -or $row.version -notmatch '^[0-9A-F]{16}\z' -or
                    ($row.Contains('critical') -and $row.critical -isnot [bool])) {
                    throw 'Invalid feedback record'
                }
                foreach ($field in $allowed.Keys) {
                    if (!$row.Contains($field)) { continue }
                    if ($row[$field] -isnot [string] -or $row[$field] -notin $allowed[$field]) {
                        throw "Invalid feedback field $field"
                    }
                }
                if ($row.Contains('metrics')) {
                    $row.metrics = ConvertTo-FeedbackMap $row.metrics
                    Assert-FeedbackMetrics $row.metrics
                }
            } catch { $bad++; continue }
            $v = $row.version
            if (!$stats[$v]) { $stats[$v] = @{runs=0; critical=0; results=@{}; issues=@{}; measured=@{}; trends=@{}} }
            $group = $stats[$v]
            $group.runs++
            $outcome = if ($row.Contains('result')) { $row.result.ToLowerInvariant() } else { 'unknown' }
            $group.results[$outcome]++
            if ($row.critical) { $group.critical++ }
            foreach ($field in 'checks','refactor','cleanup','rules') {
                $value = $row[$field]
                if ($value -in 'unknown','na',$null) { continue }
                $group.measured[$field]++
                if ($value -ne 'ok') { $group.issues["$field.$value"]++ }
            }
            foreach ($field in $row.metrics.Keys) {
                $group.measured[$field]++
                $pair = @($row.metrics[$field])
                if ($pair.Count -ne 2) { continue }
                $change = $pair[1] - $pair[0]
                $trend = if ($change -lt 0) { 'down' } elseif ($change -gt 0) { 'up' } else { 'same' }
                $group.trends["$outcome.$field.$trend"]++
            }
        }
        return (@{versions=$stats; skipped=$bad} | ConvertTo-Json -Compress -Depth 6)
    }

    $stage = 'input'
    if (!$Result) { throw 'Missing result' }
    Assert-FeedbackMetrics $Metrics
    # Only supply anonymous observations. Drop suspicious notes instead of logging raw input.
    $notes = @{}
    $dropped = $false
    foreach ($key in 'finding','suggestion') {
        $note = if ($key -eq 'finding') { $Finding } else { $Suggestion }
        if (!$note) { continue }
        if ($note.Length -gt 160 -or $note -match '[\\/@:=\p{Cc}]|[a-z0-9_-]{20,}|\b(?:\d+\.){3}\d+\b|password|secret|bearer|api.?key|密码|密钥|令牌') {
            $dropped = $true
        } else { $notes[$key] = $note }
    }
    $stage = 'metadata'
    $version = (Get-FileHash -LiteralPath (Join-Path $skill.FullName 'SKILL.md') -Algorithm SHA256).Hash.Substring(0,16)
    if ($PSBoundParameters.ContainsKey('ProjectId')) {
        if ([string]::IsNullOrWhiteSpace($ProjectId)) { return 'feedback_skipped:input' }
        $root = 'id:' + $ProjectId.Trim()
    } else {
        $root = (Get-Location).ProviderPath
        if (!$root) { throw 'No project root' }
        if ([IO.Path]::DirectorySeparatorChar -eq '\') { $root = $root.ToLowerInvariant() }
    }
    $record = [ordered]@{
        schema=1; utc=[datetime]::UtcNow.ToString('o'); version=$version; project=(Get-FeedbackId $root)
        scope=$Scope; result=$Result; critical=($Critical.IsPresent -or $Cleanup -eq 'deleted')
        checks=$Checks; refactor=$Refactor; cleanup=$Cleanup; rules=$Rules
        metrics=$Metrics; notes=$notes
    }
    $bytes = [Text.Encoding]::UTF8.GetBytes((ConvertTo-Json -InputObject $record -Depth 5 -Compress) + [char]10)
    # Initialize only for a valid write. A summary must never create storage.
    $stage = 'storage'
    if (!$dir.Exists) {
        if (!$base.Parent) { throw 'Refusing to create a directory at the filesystem root' }
        $dir.Create()
    }
    $dir.Refresh()
    $file.Refresh()
    if (!$dir.Exists -or (Test-FeedbackLink $dir) -or (Test-FeedbackLink $file)) { throw 'Unexpected feedback path' }

    $stage = 'append'
    $stream = [IO.File]::Open($file.FullName, 'Append', 'Write', 'Read')
    try { $stream.Write($bytes,0,$bytes.Length) } finally { $stream.Dispose() }
    if ($dropped) { 'recorded_without_unsafe_notes' } else { 'recorded' }
} catch {
    "feedback_skipped:$stage"
}
