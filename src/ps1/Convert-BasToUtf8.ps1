#requires -Version 5.1
<#
.SYNOPSIS
    VBAモジュール（.bas / .cls）を Shift-JIS から UTF-8（BOMなし）へ一括変換します。

.DESCRIPTION
    GitHub公開・管理用に、Excelからエクスポートされた Shift-JIS の .bas / .cls ファイルを
    UTF-8（BOMなし / CRLF）へ一括変換するスクリプトです。
    すでにUTF-8になっているファイルは二重変換による文字化けを防ぎ、BOM除去のみ行います。

    既定では元ファイルを保護するため、別フォルダ（既定: <SourceDir>\_utf8）へ出力します。
    アップロード用の作業コピーフォルダ内を直接上書きしたい場合は -InPlace を指定してください。

.PARAMETER SourceDir
    変換元の .bas / .cls が格納されたフォルダパス（既定: C:\work\_config\excel\bas）。

.PARAMETER OutputDir
    変換後ファイルの出力先フォルダパス。未指定かつ -InPlace 無効時は <SourceDir>\_utf8 に出力します。

.PARAMETER InPlace
    指定すると別フォルダへコピーせず、SourceDir 内のファイルを直接 UTF-8（BOMなし）で上書きします。

.PARAMETER Recurse
    指定するとサブフォルダ配下の .bas / .cls も対象にします（_old / _utf8 フォルダは自動除外）。

.PARAMETER Exclude
    変換対象から除外するファイル名（例: @('Test.bas', 'フォーマット.bas')）。

.EXAMPLE
    .\Convert-BasToUtf8.ps1
    # C:\work\_config\excel\bas 直下の .bas / .cls を C:\work\_config\excel\bas\_utf8 へ変換出力

.EXAMPLE
    .\Convert-BasToUtf8.ps1 -SourceDir "C:\work\sandbox\upload\src\bas" -InPlace
    # 作業コピーフォルダ内の .bas / .cls をその場で UTF-8（BOMなし）へ上書き変換

.EXAMPLE
    .\Convert-BasToUtf8.ps1 -SourceDir "C:\work\_config\excel\bas" -OutputDir "C:\work\sandbox\upload\src\bas" -Exclude @('Test.bas')
    # テスト用ファイルを除外しつつ、指定フォルダへ変換出力
#>
[CmdletBinding()]
param(
    [Parameter(Position = 0)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Container })]
    [string]$SourceDir = 'C:\work\_config\excel\bas',

    [Parameter(Position = 1)]
    [string]$OutputDir = '',

    [switch]$InPlace,

    [switch]$Recurse,

    [string[]]$Exclude = @()
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# パス正規化
$resolvedSourceDir = (Resolve-Path -LiteralPath $SourceDir).ProviderPath.TrimEnd('\')

if ($InPlace) {
    $resolvedOutputDir = $resolvedSourceDir
}
elseif ([string]::IsNullOrWhiteSpace($OutputDir)) {
    $resolvedOutputDir = Join-Path $resolvedSourceDir '_utf8'
}
else {
    $resolvedOutputDir = $OutputDir.TrimEnd('\')
}

$targetExtensions = @('.bas', '.cls')
$ignoredDirNames  = @('_old', '_utf8')

# 対象ファイル収集
$gciParams = @{
    LiteralPath = $resolvedSourceDir
    File        = $true
}
if ($Recurse) {
    $gciParams['Recurse'] = $true
}

$targetFiles = @(
    Get-ChildItem @gciParams |
        Where-Object {
            $extMatch = $targetExtensions -contains $_.Extension.ToLowerInvariant()
            $notExcluded = $Exclude -notcontains $_.Name

            # サブフォルダ内の _old / _utf8 を除外
            $relPath = $_.FullName.Substring($resolvedSourceDir.Length).TrimStart('\')
            $segments = $relPath -split '\\'
            $inIgnoredDir = $false
            if ($segments.Length -gt 1) {
                for ($i = 0; $i -lt ($segments.Length - 1); $i++) {
                    if ($ignoredDirNames -contains $segments[$i].ToLowerInvariant()) {
                        $inIgnoredDir = $true
                        break
                    }
                }
            }

            $extMatch -and $notExcluded -and (-not $inIgnoredDir)
        } |
        Sort-Object FullName
)

if ($targetFiles.Count -eq 0) {
    Write-Warning "対象の .bas / .cls ファイルが見つかりませんでした: $resolvedSourceDir"
    return
}

# エンコーディング定義
$encSjis       = [System.Text.Encoding]::GetEncoding(932)
$encUtf8Strict = New-Object System.Text.UTF8Encoding($false, $true)  # 不正バイト列で例外を投げる厳格UTF-8
$encUtf8NoBom  = New-Object System.Text.UTF8Encoding($false)

$convertedCount   = 0
$alreadyUtf8Count = 0

Write-Host "変換元: $resolvedSourceDir" -ForegroundColor Cyan
Write-Host "出力先: $resolvedOutputDir" -ForegroundColor Cyan

foreach ($file in $targetFiles) {
    $bytes = [System.IO.File]::ReadAllBytes($file.FullName)

    # BOM判定（UTF-8 BOM: EF BB BF）
    $hasUtf8Bom = ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF)

    $isUtf8 = $false
    $rawContent = ''

    if ($hasUtf8Bom) {
        $isUtf8 = $true
        $rawContent = $encUtf8Strict.GetString($bytes, 3, $bytes.Length - 3)
    }
    else {
        try {
            $rawContent = $encUtf8Strict.GetString($bytes)
            $isUtf8 = $true
        }
        catch [System.Text.DecoderFallbackException] {
            # UTF-8として不正なバイト列が含まれる場合は Shift-JIS としてデコード
            $rawContent = $encSjis.GetString($bytes)
            $isUtf8 = $false
        }
    }

    # 改行コードを CRLF に統一
    $normalized = ($rawContent -replace "`r`n", "`n" -replace "`r", "`n") -replace "`n", "`r`n"

    # 出力先パス決定（サブフォルダ構造を維持）
    $relPath = $file.FullName.Substring($resolvedSourceDir.Length).TrimStart('\')
    $destPath = Join-Path $resolvedOutputDir $relPath
    $destParent = Split-Path -Path $destPath -Parent
    if (-not (Test-Path -LiteralPath $destParent)) {
        New-Item -ItemType Directory -Path $destParent -Force | Out-Null
    }

    [System.IO.File]::WriteAllText($destPath, $normalized, $encUtf8NoBom)

    if ($isUtf8) {
        $alreadyUtf8Count++
        Write-Host "  [UTF-8維持] $relPath" -ForegroundColor DarkGray
    }
    else {
        $convertedCount++
        Write-Host "  [SJIS→UTF-8] $relPath" -ForegroundColor Green
    }
}

Write-Host "`n完了しました (合計 $($targetFiles.Count) 件 / SJIS変換: $convertedCount 件 / 既UTF-8: $alreadyUtf8Count 件)" -ForegroundColor Cyan
Write-Host "出力先: $resolvedOutputDir" -ForegroundColor Gray
