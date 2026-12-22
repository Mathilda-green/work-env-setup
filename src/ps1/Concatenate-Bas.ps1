#requires -Version 5.1
[CmdletBinding()]
param(
    [Parameter(Position = 0)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Container })]
    [string]$SourceDir = 'C:\work\_config\excel\bas',

    [Parameter(Position = 1)]
    [string]$OutputFile = (Join-Path $SourceDir 'bas_concatenate.txt'),

    [ValidateSet('SJIS', 'UTF8')]
    [string]$InputEncoding = 'SJIS',

    [string[]]$Exclude = @()
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$targetExtensions = @('.bas', '.cls')

# 指定フォルダ直下の .bas / .cls のみ取得（サブフォルダ除外・ファイル名昇順）
$targetFiles = @(
    Get-ChildItem -LiteralPath $SourceDir -File |
        Where-Object {
            ($targetExtensions -contains $_.Extension) -and
            ($Exclude -notcontains $_.Name)
        } |
        Sort-Object Name
)

if ($targetFiles.Count -eq 0) {
    Write-Warning "対象の .bas / .cls ファイルが見つかりませんでした: $SourceDir"
    return
}

$utf8NoBom = New-Object System.Text.UTF8Encoding($false)
$readEnc   = if ($InputEncoding -eq 'SJIS') { [System.Text.Encoding]::GetEncoding(932) } else { $utf8NoBom }
$sb        = New-Object System.Text.StringBuilder

foreach ($file in $targetFiles) {
    # UTF8指定時はBOMを自動検出して除去しつつ読み込み
    $reader = New-Object System.IO.StreamReader($file.FullName, $readEnc, ($InputEncoding -eq 'UTF8'))
    try {
        $rawContent = $reader.ReadToEnd()
    }
    finally {
        $reader.Dispose()
    }

    # 改行コードを CRLF に統一し、末尾の余計な改行を整理
    $normalized = ($rawContent -replace "`r`n", "`n" -replace "`r", "`n").TrimEnd("`n") -replace "`n", "`r`n"

    [void]$sb.AppendLine("<<<FILE:$($file.Name)>>>")
    if ($normalized.Length -gt 0) {
        [void]$sb.AppendLine($normalized)
    }

    Write-Host "  [連結] $($file.Name)" -ForegroundColor Green
}

$outDir = Split-Path -Path $OutputFile -Parent
if (-not [string]::IsNullOrWhiteSpace($outDir) -and -not (Test-Path -LiteralPath $outDir)) {
    New-Item -ItemType Directory -Path $outDir -Force | Out-Null
}

[System.IO.File]::WriteAllText($OutputFile, $sb.ToString(), $utf8NoBom)
Write-Host "`n出力完了 ($($targetFiles.Count) 件): $OutputFile" -ForegroundColor Cyan