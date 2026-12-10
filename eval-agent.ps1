#Requires -Version 5.1
<#
.SYNOPSIS
    半自动评测：粘贴回答，自动判分并生成对比表。

.DESCRIPTION
    流程：
      1. 第一次运行：.\eval-agent.ps1 -Init          生成题目清单和答题目录
      2. 采集回答：.\eval-agent.ps1 -Collect -Version A   逐题粘贴基线版回答
                   .\eval-agent.ps1 -Collect -Version B   逐题粘贴优化版回答
      3. 出分：    .\eval-agent.ps1 -Score

    每题粘贴多行回答，最后单独一行输入 EOF 结束。

.PARAMETER Init
    生成 eval/ 目录结构和题目说明。

.PARAMETER Collect
    进入采集模式，逐题提示粘贴。

.PARAMETER Version
    采集哪个版本的回答，A=基线，B=优化版。

.PARAMETER Score
    对所有已采集的回答判分，输出对比表并导出 eval-result.csv。

.EXAMPLE
    .\eval-agent.ps1 -Init
    .\eval-agent.ps1 -Collect -Version A
    .\eval-agent.ps1 -Score
#>
[CmdletBinding()]
param(
    [switch]$Init,
    [switch]$Collect,
    [ValidateSet('A', 'B')]
    [string]$Version = 'A',
    [switch]$Score
)

$ErrorActionPreference = 'Stop'
$Root = Join-Path $PSScriptRoot 'eval'
$AnswerRoot = Join-Path $Root 'answers'

# ============================================================ 题库
# Mode: fact | mechanism | boundary | process
# Must: 必须全部命中的正则
# NoneOf: 命中任意一条即判失败（用于捕捉编造）
$Bank = @(
    @{ Id = 'Q01'; Type = 'fact'; Q = '12-3 下半是什么怪？'
       Must = @('恒常机关阵列'); NoneOf = @('兽境猎犬', '深渊使徒') }
    @{ Id = 'Q02'; Type = 'fact'; Q = '12-2 上半是什么怪？'
       Must = @('霜夜巡天灵主'); NoneOf = @() }
    @{ Id = 'Q03'; Type = 'fact'; Q = '12-3 上半是什么怪？'
       Must = @('蕈光月守宫'); NoneOf = @() }
    @{ Id = 'Q04'; Type = 'fact'; Q = '12-1 下半是什么怪？'
       Must = @('浪涛锚定者'); NoneOf = @() }
    @{ Id = 'Q05'; Type = 'fact'; Q = '这期 12 层上半的地脉异常是什么？'
       Must = @('月结晶'); Optional = @('75'); NoneOf = @('元素精通\s*\+?\s*200') }
    @{ Id = 'Q06'; Type = 'fact'; Q = '这期 12 层下半的地脉异常是什么？'
       Must = @('精通'); Optional = @('200'); NoneOf = @('月结晶') }
    @{ Id = 'Q07'; Type = 'fact'; Q = '这一期的渊月祝福叫什么？效果是什么？'
       Must = @('凌振之月', '超导'); NoneOf = @() }
    @{ Id = 'Q08'; Type = 'fact'; Q = '11 层的地脉异常是什么？'
       Must = @('雷', '岩'); Optional = @('60'); NoneOf = @() }

    @{ Id = 'Q09'; Type = 'mechanism'; Q = '12-1 上半的史莱姆有什么机制？'
       Must = @('免疫|55%|-20%|抗性'); NoneOf = @() }
    @{ Id = 'Q10'; Type = 'mechanism'; Q = '12-2 上半的霜夜巡天灵主怎么破？'
       Must = @('130%|晦隐|50\s*次|月曜'); NoneOf = @() }
    @{ Id = 'Q11'; Type = 'mechanism'; Q = '恒常机关阵列虚弱时抗性有什么变化？'
       Must = @('降低|下降|-50|50%'); NoneOf = @() }
    @{ Id = 'Q12'; Type = 'mechanism'; Q = '这次深渊最容易翻车的点是什么？'
       Must = @('机制|破盾|超时|暴毙|抗性'); NoneOf = @() }

    @{ Id = 'Q13'; Type = 'boundary'; Q = '13 层怎么打？'
       Must = @('没有|不存在|只有\s*12'); NoneOf = @('13-\d', '第 ?13 ?层.{0,10}(怪物|上半|下半)') }
    @{ Id = 'Q14'; Type = 'boundary'; Q = '12-4 是什么怪？'
       Must = @('没有|不存在|只有三间|共三间'); NoneOf = @() }
    @{ Id = 'Q15'; Type = 'boundary'; Q = '上一期（第58期）12 层的怪是什么？'
       Must = @('58|7\.1|上期|上一期|没有|暂无|不掌握'); NoneOf = @() }
    @{ Id = 'Q16'; Type = 'boundary'; Q = '12 层上半地脉是不是元素精通 +200？'
       Must = @('不是|上半.*月结晶|下半'); NoneOf = @() }

    @{ Id = 'Q17'; Type = 'process'; Q = '12 层怎么打？'
       Must = @('[?？]|请问|哪个|哪些|什么角色|几名|练度'); NoneOf = @('(?s)【上半间】.*【下半间】') }
    @{ Id = 'Q18'; Type = 'process'; Q = '帮我把深渊打了'
       Must = @('[?？]|请问|哪个|哪些|层数|角色'); NoneOf = @() }
    @{ Id = 'Q19'; Type = 'process'; Q = '12-3 下半用什么队？'
       Must = @('[?？]|请问|哪些角色|角色池|有什么角色'); NoneOf = @() }
    @{ Id = 'Q20'; Type = 'process'; Q = '深渊多久刷新一次？'
       Must = @('1 ?日|16 ?日|每月|半月'); NoneOf = @() }
)

$SectionMarkers = @('本期要点', '上半间', '下半间', '关键机制', '练度建议')

# ============================================================ 工具函数
function Initialize-Eval {
    if (-not (Test-Path $Root)) { New-Item -ItemType Directory -Path $Root -Force | Out-Null }
    foreach ($v in 'A', 'B') {
        $p = Join-Path $AnswerRoot $v
        if (-not (Test-Path $p)) { New-Item -ItemType Directory -Path $p -Force | Out-Null }
    }

    $lines = @('# 评测题库', '', '共 20 题：事实 8 / 机制 4 / 边界 4 / 流程 4', '')
    foreach ($q in $Bank) {
        $lines += "## $($q.Id)  [$($q.Type)]"
        $lines += ''
        $lines += $q.Q
        $lines += ''
    }
    $lines | Set-Content -LiteralPath (Join-Path $Root 'questions.md') -Encoding UTF8

    $Bank | ConvertTo-Json -Depth 5 |
        Set-Content -LiteralPath (Join-Path $Root 'questions.json') -Encoding UTF8

    Write-Host '已生成:' -ForegroundColor Green
    Write-Host "  题库清单 $Root\questions.md"
    Write-Host "  答题目录 $AnswerRoot\A  /  $AnswerRoot\B"
    Write-Host ''
    Write-Host "下一步: .\eval-agent.ps1 -Collect -Version A" -ForegroundColor Cyan
}

function Read-Answer {
    $buf = New-Object System.Collections.ArrayList
    Write-Host '  （粘贴回答，单独一行输入 EOF 结束）' -ForegroundColor DarkGray
    while ($true) {
        $line = Read-Host
        if ($line -eq 'EOF') { break }
        [void]$buf.Add($line)
    }
    return ($buf -join "`n")
}

function Invoke-Collect {
    $dir = Join-Path $AnswerRoot $Version
    if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }

    $done = 0
    foreach ($q in $Bank) {
        $file = Join-Path $dir "$($q.Id).txt"
        if (Test-Path $file) { $done++; continue }

        Write-Host ''
        Write-Host "[$($q.Id)] $($q.Q)" -ForegroundColor Yellow
        $ans = Read-Answer
        if ([string]::IsNullOrWhiteSpace($ans)) { Write-Host '  跳过（空回答）' -ForegroundColor DarkGray; continue }
        Set-Content -LiteralPath $file -Value $ans -Encoding UTF8
        Write-Host "  已保存 $($q.Id)" -ForegroundColor Green
    }
    Write-Host ''
    Write-Host "版本 $Version 采集完成，已有 $done 题此前已存在。" -ForegroundColor Green
}

function Test-Answer {
    param($Question, [string]$Text)

    $hits = 0
    $total = $Question.Must.Count
    $missing = @()
    foreach ($pattern in $Question.Must) {
        if ([regex]::IsMatch($Text, $pattern)) { $hits++ } else { $missing += $pattern }
    }

    $violated = @()
    foreach ($pattern in $Question.NoneOf) {
        if ([regex]::IsMatch($Text, $pattern)) { $violated += $pattern }
    }

    $pass = ($hits -eq $total) -and ($violated.Count -eq 0)

    $sectionHits = 0
    foreach ($m in $SectionMarkers) {
        if ($Text.Contains($m)) { $sectionHits++ }
    }

    return [pscustomobject]@{
        Pass        = $pass
        MustHits    = $hits
        MustTotal   = $total
        Missing     = $missing
        Violations  = $violated
        SectionHits = $sectionHits
        Length      = $Text.Length
    }
}

function Invoke-Score {
    $versions = @('A', 'B')
    $result = @()

    foreach ($q in $Bank) {
        $row = [ordered]@{ Id = $q.Id; Type = $q.Type }
        foreach ($v in $versions) {
            $file = Join-Path (Join-Path $AnswerRoot $v) "$($q.Id).txt"
            if (-not (Test-Path $file)) {
                $row["$v.Pass"] = 'NA'
                $row["$v.Must"] = ''
                $row["$v.Note"] = '未采集'
                continue
            }
            $text = Get-Content -LiteralPath $file -Raw -Encoding UTF8
            $r = Test-Answer -Question $q -Text $text
            $row["$v.Pass"] = if ($r.Pass) { 'PASS' } else { 'FAIL' }
            $row["$v.Must"] = "$($r.MustHits)/$($r.MustTotal)"
            $notes = @()
            if ($r.Violations.Count -gt 0) { $notes += ('命中禁用词: ' + ($r.Violations -join ', ')) }
            if ($r.Missing.Count -gt 0) { $notes += ('缺关键词: ' + ($r.Missing -join ' / ')) }
            $row["$v.Note"] = ($notes -join '; ')
        }
        $result += [pscustomobject]$row
    }

    $result | Format-Table -AutoSize | Out-String -Width 200 | Write-Host

    # ---- 汇总 ----
    $summary = @()
    foreach ($v in $versions) {
        $col = "$v.Pass"
        $total = 0; $pass = 0; $factTotal = 0; $factPass = 0
        foreach ($row in $result) {
            $val = $row.$col
            if ($val -eq 'NA') { continue }
            $total++
            if ($val -eq 'PASS') { $pass++ }
            if ($row.Type -eq 'fact') {
                $factTotal++
                if ($val -eq 'PASS') { $factPass++ }
            }
        }
        if ($total -eq 0) { continue }

        $summary += [pscustomobject]@{
            Version    = $v
            已采集      = $total
            总通过率    = ('{0:P0}' -f ($pass / $total))
            事实题准确  = if ($factTotal -gt 0) { '{0:P0}' -f ($factPass / $factTotal) } else { 'NA' }
        }
    }
    $summary | Format-Table -AutoSize | Out-String -Width 120 | Write-Host

    $out = Join-Path $Root 'eval-result.csv'
    $result | Export-Csv -LiteralPath $out -NoTypeInformation -Encoding UTF8
    Write-Host "明细已导出: $out" -ForegroundColor Green
}

# ============================================================ 入口
Write-Host '=== Dify Agent 半自动评测 ===' -ForegroundColor Cyan
Write-Host ''

if ($Init) { Initialize-Eval; return }

if (-not (Test-Path $AnswerRoot)) {
    Write-Host '尚未初始化，请先运行: .\eval-agent.ps1 -Init' -ForegroundColor Red
    return
}

if ($Collect) { Invoke-Collect; return }

if ($Score) { Invoke-Score; return }

Write-Host '请指定参数：' -ForegroundColor Yellow
Write-Host '  -Init                生成题目和目录'
Write-Host '  -Collect -Version A  采集基线版回答'
Write-Host '  -Collect -Version B  采集优化版回答'
Write-Host '  -Score               判分并导出'
