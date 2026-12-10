#Requires -Version 5.1
<#
.SYNOPSIS
    全自动评测：直接调用 Dify 应用 API，跑完 20 题并判分。

.DESCRIPTION
    需要 Dify 应用的 API Key（应用 → 访问 API → API 密钥 → 创建）。

    流程：
      .\eval-auto.ps1 -Version A -Key app-xxxxx
      .\eval-auto.ps1 -Version B -Key app-yyyyy
      .\eval-agent.ps1 -Score

.PARAMETER Version
    目标版本标记，A=基线，B=优化版。决定回答存到哪个目录。

.PARAMETER Key
    Dify 应用 API Key，形如 app-xxxxxxxx。

.PARAMETER BaseUrl
    Dify API 根地址，默认 http://localhost/v1。

.PARAMETER DelayMs
    每题之间的间隔毫秒，默认 800，避免触发限流。

.PARAMETER ScoreAfter
    跑完后自动调用判分。
#>
[CmdletBinding()]
param(
    [ValidateSet('A', 'B')]
    [string]$Version = 'B',

    [Parameter(Mandatory = $true)]
    [string]$Key,

    [string]$BaseUrl = 'http://localhost/v1',
    [int]$DelayMs = 800,
    [switch]$ScoreAfter
)

$ErrorActionPreference = 'Stop'
$Root = Join-Path $PSScriptRoot 'eval'
$QFile = Join-Path $Root 'questions.json'
$AnswerDir = Join-Path $Root "answers\$Version"

if (-not (Test-Path $QFile)) {
    Write-Host "找不到 $QFile" -ForegroundColor Red
    Write-Host '请先运行: .\eval-agent.ps1 -Init' -ForegroundColor Yellow
    return
}
if (-not (Test-Path $AnswerDir)) { New-Item -ItemType Directory -Path $AnswerDir -Force | Out-Null }

$bank = Get-Content -LiteralPath $QFile -Raw -Encoding UTF8 | ConvertFrom-Json
$uri = ($BaseUrl.TrimEnd('/')) + '/chat-messages'
$headers = @{ Authorization = "Bearer $Key" }

Write-Host "=== 自动评测 版本 $Version ===" -ForegroundColor Cyan
Write-Host "接口: $uri"
Write-Host "题目: $($bank.Count) 条"
Write-Host ''

$ok = 0; $fail = 0; $idx = 0

foreach ($q in $bank) {
    $idx++
    $outFile = Join-Path $AnswerDir "$($q.Id).txt"

    $payload = @{
        inputs        = @{}
        query         = $q.Q
        response_mode = 'blocking'
        user          = "eval-$Version"
    } | ConvertTo-Json -Depth 5 -Compress

    $bytes = [Text.Encoding]::UTF8.GetBytes($payload)

    Write-Host ("[{0}/{1}] {2} {3}" -f $idx, $bank.Count, $q.Id, $q.Q) -ForegroundColor Yellow -NoNewline

    try {
        $resp = Invoke-RestMethod -Uri $uri -Method Post -Headers $headers -Body $bytes `
            -ContentType 'application/json; charset=utf-8' -TimeoutSec 180
        $answer = $resp.answer
        if ([string]::IsNullOrWhiteSpace($answer)) {
            Write-Host '  -> 空回答' -ForegroundColor DarkYellow
            $fail++
        }
        else {
            Set-Content -LiteralPath $outFile -Value $answer -Encoding UTF8
            Write-Host "  -> 已保存 ($($answer.Length) 字)" -ForegroundColor Green
            $ok++
        }
    }
    catch {
        $code = $_.Exception.Response.StatusCode.value__
        $msg = $_.Exception.Message
        Write-Host "  -> 失败 HTTP $code" -ForegroundColor Red
        if ($code -eq 401) {
            Write-Host '     API Key 无效或已删除，检查是否复制完整' -ForegroundColor Red
            break
        }
        if ($code -eq 404) {
            Write-Host '     应用不存在，或 BaseUrl 路径不对' -ForegroundColor Red
            break
        }
        Write-Host "     $msg" -ForegroundColor DarkGray
        $fail++
    }

    Start-Sleep -Milliseconds $DelayMs
}

Write-Host ''
Write-Host "完成：成功 $ok / 失败 $fail" -ForegroundColor Cyan

if ($ScoreAfter -and $ok -gt 0) {
    Write-Host ''
    & (Join-Path $PSScriptRoot 'eval-agent.ps1') -Score
}
