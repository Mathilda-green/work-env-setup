#requires -Version 5.1
[CmdletBinding()]
param(
    [Parameter(Position = 0)]
    [string]$FilePath = ''
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$DefaultExpuiDir = 'C:\work\_config\excel\expui'
$OfficeDir       = Join-Path $env:LOCALAPPDATA 'Microsoft\Office'
$OfficeUiPath    = Join-Path $OfficeDir 'Excel.officeUI'
$EncUtf8NoBom    = New-Object System.Text.UTF8Encoding($false)

# 1. Excel 起動チェック（起動中はエラー終了）
if (Get-Process -Name 'EXCEL' -ErrorAction SilentlyContinue) {
    throw 'Excel が起動中です。すべての Excel を閉じてから再実行してください。'
}

# 2. インポート対象ファイルの決定
if (-not [string]::IsNullOrWhiteSpace($FilePath)) {
    if (-not (Test-Path -LiteralPath $FilePath -PathType Leaf)) {
        throw "指定されたファイルが見つかりません: $FilePath"
    }
    $srcPath = (Resolve-Path -LiteralPath $FilePath).ProviderPath
}
else {
    if (-not (Test-Path -LiteralPath $DefaultExpuiDir -PathType Container)) {
        throw "既定フォルダが見つかりません: $DefaultExpuiDir"
    }
    $srcFile = Get-ChildItem -LiteralPath $DefaultExpuiDir -Filter '*.exportedUI' -File |
        Sort-Object -Property Name -Descending |
        Select-Object -First 1

    if ($null -eq $srcFile) {
        throw "exportedUI ファイルが見つかりません: $DefaultExpuiDir"
    }
    $srcPath = $srcFile.FullName
}

# 3. .exportedUI 読み込み & <mso:cmd ... /> メタデータタグ除去 + XML 検証
$rawXml = [System.IO.File]::ReadAllText($srcPath, $EncUtf8NoBom).TrimStart([char]0xFEFF)
$cleanXml = [regex]::Replace(
    $rawXml,
    '<mso:cmd\b[^>]*/>\s*',
    '',
    [System.Text.RegularExpressions.RegexOptions]::IgnoreCase
).Trim()

if ($cleanXml -notmatch '<mso:customUI\b') {
    throw "有効な customUI 定義が見つかりません: $srcPath"
}

try {
    $null = [xml]$cleanXml
}
catch {
    throw "XML の構文検証に失敗しました ($srcPath): $($_.Exception.Message)"
}

# 4. 反映先フォルダ作成 & 既存ファイルバックアップ
if (-not (Test-Path -LiteralPath $OfficeDir -PathType Container)) {
    New-Item -ItemType Directory -Path $OfficeDir -Force | Out-Null
}

if (Test-Path -LiteralPath $OfficeUiPath -PathType Leaf) {
    $backupPath = Join-Path $OfficeDir ("Excel.officeUI.bak_{0}" -f (Get-Date -Format 'yyyyMMdd_HHmmss'))
    Copy-Item -LiteralPath $OfficeUiPath -Destination $backupPath -Force
    Write-Host "  [バックアップ] $backupPath" -ForegroundColor Yellow
}

# 5. Excel.officeUI として書き出し（UTF-8 BOMなし・読み取り専用で保護）
if (Test-Path -LiteralPath $OfficeUiPath -PathType Leaf) {
    Set-ItemProperty -LiteralPath $OfficeUiPath -Name IsReadOnly -Value $false
}
[System.IO.File]::WriteAllText($OfficeUiPath, $cleanXml, $EncUtf8NoBom)
Set-ItemProperty -LiteralPath $OfficeUiPath -Name IsReadOnly -Value $true
Write-Host "  [インポート完了] $srcPath -> $OfficeUiPath (読み取り専用に設定)" -ForegroundColor Green