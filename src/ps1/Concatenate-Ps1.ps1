#requires -Version 5.1
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true, Position = 0)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Container })]
    [string]$SourceDir = 'C:\work\scripts',

    [Parameter(Position = 1)]
    [string]$OutputFile = (Join-Path $SourceDir 'ps1_concatenate.txt'),

    [string[]]$Exclude = @('InitialSetup.ps1')
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$targetExtensions = @('.ps1', '.psd1')

# 指定フォルダ直下の .ps1 / .psd1 のみ取得（サブフォルダ除外・ファイル名昇順）
$targetFiles = @(
    Get-ChildItem -LiteralPath $SourceDir -File |
        Where-Object {
            ($targetExtensions -contains $_.Extension) -and
            ($Exclude -notcontains $_.Name)
        } |
        Sort-Object Name
)

if ($targetFiles.Count -eq 0) {
    Write-Warning "対象の .ps1 / .psd1 ファイルが見つかりませんでした: $SourceDir"
    return
}

$utf8NoBom = New-Object System.Text.UTF8Encoding($false)
$sb = New-Object System.Text.StringBuilder

foreach ($file in $targetFiles) {
    # BOMを自動検出して除去しつつUTF-8で読み込み
    $reader = New-Object System.IO.StreamReader($file.FullName, $utf8NoBom, $true)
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

# 出力先フォルダが無ければ作成
$outDir = Split-Path -Path $OutputFile -Parent
if (-not [string]::IsNullOrWhiteSpace($outDir) -and -not (Test-Path -LiteralPath $outDir)) {
    New-Item -ItemType Directory -Path $outDir -Force | Out-Null
}

[System.IO.File]::WriteAllText($OutputFile, $sb.ToString(), $utf8NoBom)
Write-Host "`n出力完了 ($($targetFiles.Count) 件): $OutputFile" -ForegroundColor Cyan