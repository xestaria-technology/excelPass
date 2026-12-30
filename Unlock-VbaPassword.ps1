<#
.SYNOPSIS
    自分が所有する .xlsm の VBA プロジェクトパスワードを解除(バイパス)する。

.DESCRIPTION
    VBA のコードは暗号化されていない。パスワードは「閲覧ロックフラグ」に過ぎず、
    vbaProject.bin 内の "DPB=" を "DPx=" に書き換えると Excel がパース失敗して
    パスワードを無視する。本スクリプトは総当たりせず、この定番バイパスを自動化する。

    処理:
      1. 元ファイルをバックアップ
      2. .xlsm(ZIP) を一時展開
      3. xl/vbaProject.bin 内の "DPB=" を "DPx=" にバイト置換
      4. ZIP に再梱包して出力

    出力ファイルを Excel で開き、VBE(Alt+F11) を開くとエラーが1回出るが
    「OK/はい」で進める → プロジェクトプロパティ(保護タブ)でパスワードを
    空に再設定すれば完全解除。

.NOTES
    自分が正当な権利を持つファイルにのみ使うこと。
    .xlsm / .xlsb / .xlam が対象(OpenXML+ZIP)。旧 .xls には非対応。

.EXAMPLE
    .\Unlock-VbaPassword.ps1 -FilePath "C:\book.xlsm"

.EXAMPLE
    .\Unlock-VbaPassword.ps1 -FilePath "C:\book.xlsm" -OutPath "C:\book_unlocked.xlsm"
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [string]$FilePath,

    # 出力先。省略時は "<元ファイル名>_unlocked.xlsm"
    [string]$OutPath,

    # バックアップを作らない
    [switch]$NoBackup
)

$ErrorActionPreference = 'Stop'

# ---- 入力確認 ----
if (-not (Test-Path -LiteralPath $FilePath)) {
    Write-Error "ファイルが見つからない: $FilePath"
    return
}
$FilePath = (Resolve-Path -LiteralPath $FilePath).Path
$dir  = [System.IO.Path]::GetDirectoryName($FilePath)
$name = [System.IO.Path]::GetFileNameWithoutExtension($FilePath)
$ext  = [System.IO.Path]::GetExtension($FilePath)

if ($ext -notin '.xlsm', '.xlsb', '.xlam') {
    Write-Warning "拡張子が $ext。本スクリプトは .xlsm/.xlsb/.xlam 向け。続行するが注意。"
}

if (-not $OutPath) {
    $OutPath = Join-Path $dir ("{0}_unlocked{1}" -f $name, $ext)
}

# ---- バックアップ ----
if (-not $NoBackup) {
    $bak = Join-Path $dir ("{0}_backup_{1}{2}" -f $name, (Get-Date -Format 'yyyyMMdd_HHmmss'), $ext)
    Copy-Item -LiteralPath $FilePath -Destination $bak
    Write-Host "バックアップ作成: $bak" -ForegroundColor DarkGray
}

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

# ---- 作業フォルダ ----
$work = Join-Path ([System.IO.Path]::GetTempPath()) ("vbaunlock_" + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $work | Out-Null

try {
    Write-Host "展開中..." -ForegroundColor Cyan
    [System.IO.Compression.ZipFile]::ExtractToDirectory($FilePath, $work)

    # ---- vbaProject.bin 探索 ----
    $binPath = Join-Path $work 'xl\vbaProject.bin'
    if (-not (Test-Path -LiteralPath $binPath)) {
        # 念のため再帰検索
        $found = Get-ChildItem -LiteralPath $work -Recurse -Filter 'vbaProject.bin' -File |
                 Select-Object -First 1
        if (-not $found) {
            Write-Error "vbaProject.bin が見つからない。このブックに VBA プロジェクトは無い可能性。"
            return
        }
        $binPath = $found.FullName
    }
    Write-Host "対象: $binPath" -ForegroundColor DarkGray

    # ---- バイト置換: "DPB=" -> "DPx=" ----
    $bytes = [System.IO.File]::ReadAllBytes($binPath)

    # 検索対象(ASCII)
    $search  = [System.Text.Encoding]::ASCII.GetBytes('DPB=')
    $replace = [System.Text.Encoding]::ASCII.GetBytes('DPx=')

    $patched = 0
    for ($i = 0; $i -le $bytes.Length - $search.Length; $i++) {
        $match = $true
        for ($j = 0; $j -lt $search.Length; $j++) {
            if ($bytes[$i + $j] -ne $search[$j]) { $match = $false; break }
        }
        if ($match) {
            for ($j = 0; $j -lt $replace.Length; $j++) {
                $bytes[$i + $j] = $replace[$j]
            }
            $patched++
            $i += $search.Length - 1
        }
    }

    if ($patched -eq 0) {
        Write-Warning "'DPB=' が見つからなかった。VBA にパスワードが設定されていない可能性がある。"
    } else {
        Write-Host ("'DPB=' を {0} 箇所 'DPx=' に書き換え。" -f $patched) -ForegroundColor Green
        [System.IO.File]::WriteAllBytes($binPath, $bytes)
    }

    # ---- 再梱包 ----
    if (Test-Path -LiteralPath $OutPath) { Remove-Item -LiteralPath $OutPath -Force }
    Write-Host "再梱包中..." -ForegroundColor Cyan
    [System.IO.Compression.ZipFile]::CreateFromDirectory(
        $work, $OutPath,
        [System.IO.Compression.CompressionLevel]::Optimal,
        $false   # ルートフォルダを含めない
    )

    Write-Host ""
    Write-Host "=== 完了 ===" -ForegroundColor Green
    Write-Host "出力: $OutPath"
    Write-Host ""
    Write-Host "次の手順:" -ForegroundColor Yellow
    Write-Host "  1. 出力ファイルを Excel で開く"
    Write-Host "  2. Alt+F11 で VBE を開く(エラーが出たら OK / はい で進める)"
    Write-Host "  3. プロジェクト右クリック → プロパティ → 保護タブ"
    Write-Host "     → パスワードのチェックを外す or 空にして保存"
}
finally {
    # ---- 一時フォルダ掃除 ----
    if (Test-Path -LiteralPath $work) {
        Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue
    }
}
