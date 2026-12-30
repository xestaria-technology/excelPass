<#
.SYNOPSIS
    自分が所有する Excel ブックの「開くパスワード」を総当たり/辞書で回復する。

.DESCRIPTION
    Excel COM オートメーションで候補パスワードを順に試し、開けたら成功。
    - 辞書モード : テキストファイル(1行1パスワード)を順に試す
    - 総当たりモード : 指定文字種・長さ範囲で全組合せ生成
    Excel デスクトップ版(Microsoft Excel)がインストールされた Windows で動作する。

.NOTES
    自分が正当な権利を持つファイルにのみ使うこと。
    COM 方式は Excel 本体の検証を使うため確実だが遅い(数十〜数百 pwd/秒)。
    長く複雑なパスワードは現実的時間で解けない点に注意。

.EXAMPLE
    # 辞書攻撃
    .\Crack-ExcelPassword.ps1 -FilePath "C:\book.xlsx" -Dictionary "C:\words.txt"

.EXAMPLE
    # 総当たり: 数字のみ 4〜6桁
    .\Crack-ExcelPassword.ps1 -FilePath "C:\book.xlsx" -BruteForce -Charset Digits -MinLength 4 -MaxLength 6
#>

[CmdletBinding(DefaultParameterSetName = 'Dictionary')]
param(
    [Parameter(Mandatory)]
    [string]$FilePath,

    # --- 辞書モード ---
    [Parameter(ParameterSetName = 'Dictionary', Mandatory)]
    [string]$Dictionary,

    # --- 総当たりモード ---
    [Parameter(ParameterSetName = 'BruteForce', Mandatory)]
    [switch]$BruteForce,

    [Parameter(ParameterSetName = 'BruteForce')]
    [ValidateSet('Digits', 'Lower', 'Upper', 'Alpha', 'AlphaNum', 'All')]
    [string]$Charset = 'AlphaNum',

    [Parameter(ParameterSetName = 'BruteForce')]
    [int]$MinLength = 1,

    [Parameter(ParameterSetName = 'BruteForce')]
    [int]$MaxLength = 4,

    # 任意の追加文字(総当たりの文字集合に足す)
    [Parameter(ParameterSetName = 'BruteForce')]
    [string]$ExtraChars = '',

    # 途中経過を何件ごとに表示するか
    [int]$ReportEvery = 200
)

# ---- ファイル存在確認 ----
if (-not (Test-Path -LiteralPath $FilePath)) {
    Write-Error "ファイルが見つからない: $FilePath"
    return
}
$FilePath = (Resolve-Path -LiteralPath $FilePath).Path

# ---- 文字集合定義 ----
function Get-CharsetString {
    param([string]$Name, [string]$Extra)
    $digits = '0123456789'
    $lower  = 'abcdefghijklmnopqrstuvwxyz'
    $upper  = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'
    $symbol = '!@#$%^&*()-_=+[]{};:,.<>?/'
    $set = switch ($Name) {
        'Digits'   { $digits }
        'Lower'    { $lower }
        'Upper'    { $upper }
        'Alpha'    { $lower + $upper }
        'AlphaNum' { $lower + $upper + $digits }
        'All'      { $lower + $upper + $digits + $symbol }
    }
    return ($set + $Extra).ToCharArray() | Select-Object -Unique
}

# ---- 総当たり候補ジェネレータ(遅延評価・メモリ節約) ----
function Get-BruteForceCandidates {
    param([char[]]$Chars, [int]$Min, [int]$Max)
    $base = $Chars.Count
    for ($len = $Min; $len -le $Max; $len++) {
        $total = [math]::Pow($base, $len)
        for ([long]$i = 0; $i -lt $total; $i++) {
            $n = $i
            $sb = New-Object System.Text.StringBuilder
            for ($p = 0; $p -lt $len; $p++) {
                [void]$sb.Insert(0, $Chars[$n % $base])
                $n = [math]::Floor($n / $base)
            }
            $sb.ToString()
        }
    }
}

# ---- Excel 起動 ----
Write-Host "Excel 起動中..." -ForegroundColor Cyan
try {
    $excel = New-Object -ComObject Excel.Application
} catch {
    Write-Error "Excel COM を生成できない。デスクトップ版 Excel がインストールされているか確認。"
    return
}
$excel.Visible = $false
$excel.DisplayAlerts = $false
# マクロ由来のダイアログ抑止
$excel.AutomationSecurity = 3  # msoAutomationSecurityForceDisable

# ---- 1パスワード試行関数 ----
function Test-ExcelPassword {
    param($App, [string]$Path, [string]$Pwd)
    try {
        $wb = $App.Workbooks.Open(
            $Path,
            0,             # UpdateLinks
            $true,         # ReadOnly
            [Type]::Missing,
            $Pwd,          # Password (開くパスワード)
            $Pwd,          # WriteResPassword
            $true,         # IgnoreReadOnlyRecommended
            [Type]::Missing, [Type]::Missing, [Type]::Missing,
            [Type]::Missing, [Type]::Missing, [Type]::Missing,
            [Type]::Missing, [Type]::Missing
        )
        # 開けた → 成功
        $wb.Close($false)
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb) | Out-Null
        return $true
    } catch {
        # パスワード不一致は例外になる
        return $false
    }
}

# ---- 候補列挙 ----
if ($PSCmdlet.ParameterSetName -eq 'Dictionary') {
    if (-not (Test-Path -LiteralPath $Dictionary)) {
        Write-Error "辞書ファイルが見つからない: $Dictionary"
        $excel.Quit(); return
    }
    Write-Host "辞書モード: $Dictionary" -ForegroundColor Cyan
    $candidates = Get-Content -LiteralPath $Dictionary
} else {
    $chars = Get-CharsetString -Name $Charset -Extra $ExtraChars
    Write-Host ("総当たりモード: 文字種=[{0}] ({1}種) 長さ={2}〜{3}" -f `
        ($chars -join ''), $chars.Count, $MinLength, $MaxLength) -ForegroundColor Cyan
    $candidates = Get-BruteForceCandidates -Chars $chars -Min $MinLength -Max $MaxLength
}

# ---- 試行ループ ----
$found = $null
$count = 0
$sw = [System.Diagnostics.Stopwatch]::StartNew()

foreach ($pwd in $candidates) {
    if ($null -eq $pwd) { continue }
    $count++

    if (Test-ExcelPassword -App $excel -Path $FilePath -Pwd $pwd) {
        $found = $pwd
        break
    }

    if ($count % $ReportEvery -eq 0) {
        $rate = [math]::Round($count / $sw.Elapsed.TotalSeconds, 1)
        Write-Host ("  試行 {0} 件 / {1}秒 ({2} pwd/s) 直近候補: '{3}'" -f `
            $count, [math]::Round($sw.Elapsed.TotalSeconds,1), $rate, $pwd)
    }
}

$sw.Stop()

# ---- 後始末 ----
$excel.Quit()
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
[GC]::Collect(); [GC]::WaitForPendingFinalizers()

# ---- 結果 ----
Write-Host ""
if ($found -ne $null) {
    Write-Host "=== パスワード発見 ===" -ForegroundColor Green
    Write-Host "パスワード: $found" -ForegroundColor Green
    Write-Host ("試行 {0} 件 / {1} 秒" -f $count, [math]::Round($sw.Elapsed.TotalSeconds,1))
} else {
    Write-Host "=== 発見できず ===" -ForegroundColor Yellow
    Write-Host ("試行 {0} 件 / {1} 秒。辞書拡張または長さ・文字種を広げて再実行。" -f `
        $count, [math]::Round($sw.Elapsed.TotalSeconds,1))
}
