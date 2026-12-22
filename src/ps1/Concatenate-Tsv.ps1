#requires -Version 5.1
[CmdletBinding()]
param(
    [Parameter(Position = 0)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Container })]
    [string]$SourceDir = 'C:\work\_config\excel\tsv',

    [Parameter(Position = 1)]
    [string]$OutputFile = (Join-Path $SourceDir 'tsv_concatenate.txt'),

    [ValidateSet('UTF8', 'SJIS')]
    [string]$InputEncoding = 'UTF8',

    [string[]]$Exclude = @()
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# 指定フォルダ直下の .tsv のみ取得（サブフォルダ除外・ファイル名昇順）
$tsvFiles = @(
    Get-ChildItem -LiteralPath $SourceDir -Filter '*.tsv' -File |
        Where-Object { $Exclude -notcontains $_.Name } |
        Sort-Object Name
)

if ($tsvFiles.Count -eq 0) {
    Write-Warning "対象の .tsv ファイルが見つかりませんでした: $SourceDir"
    return
}

$utf8NoBom = New-Object System.Text.UTF8Encoding($false)
$readEnc   = if ($InputEncoding -eq 'SJIS') { [System.Text.Encoding]::GetEncoding(932) } else { $utf8NoBom }
$sb        = New-Object System.Text.StringBuilder

foreach ($file in $tsvFiles) {
    # UTF8指定時はBOMを自動検出して除去しつつ読み込み
    $reader = New-Object System.IO.StreamReader($file.FullName, $readEnc, ($InputEncoding -eq 'UTF8'))
    try {
        $rawContent = $reader.ReadToEnd()
    }
    finally {
        $reader.Dispose()
    }

    # タブ文字はそのまま保持し、改行コードのみ CRLF に統一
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
Write-Host "`n出力完了 ($($tsvFiles.Count) 件): $OutputFile" -ForegroundColor Cyan