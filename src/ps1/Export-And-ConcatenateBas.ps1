#requires -Version 5.1
[CmdletBinding()]
param(
    [Parameter(Position = 0)]
    [string]$ExportDir = 'C:\work\_config\bas',

    [Parameter(Position = 1)]
    [string]$OutputFile = 'C:\work\bas_concatenate.txt',

    [string]$PersonalPath = (Join-Path $env:APPDATA 'Microsoft\Excel\XLSTART\PERSONAL.xlsb')
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

if (-not (Test-Path -LiteralPath $PersonalPath)) {
    throw "PERSONAL.xlsb が見つかりません: $PersonalPath"
}

if (-not (Test-Path -LiteralPath $ExportDir)) {
    New-Item -ItemType Directory -Path $ExportDir -Force | Out-Null
}

$encSjis      = [System.Text.Encoding]::GetEncoding(932)
$encUtf8NoBom = New-Object System.Text.UTF8Encoding($false)

# ==============================================================================
# 1. PERSONAL.xlsb から標準モジュール (Type = 1) を .bas としてエクスポート
# ==============================================================================
$exportedPaths = New-Object System.Collections.Generic.List[string]
$excel = $null
$wb    = $null

try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false

    # すでにXLSTARTから自動読込済みか確認し、無ければ読み取り専用で開く
    $targetLeaf = Split-Path -Path $PersonalPath -Leaf
    foreach ($openWb in $excel.Workbooks) {
        if ($openWb.Name -ieq $targetLeaf) {
            $wb = $openWb
            break
        }
    }
    if ($null -eq $wb) {
        $wb = $excel.Workbooks.Open($PersonalPath, 0, $true)
    }

    try {
        $vbComponents = $wb.VBProject.VBComponents
    }
    catch {
        throw "VBProject にアクセスできません。Excel のトラストセンターで「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」が有効か確認してください。詳細: $($_.Exception.Message)"
    }

    # Type = 1 (vbext_ct_StdModule: 標準モジュール) のみ対象
    foreach ($comp in $vbComponents) {
        if ($comp.Type -eq 1) {
            $basPath = Join-Path $ExportDir "$($comp.Name).bas"
            $comp.Export($basPath)
            $exportedPaths.Add($basPath)
            Write-Host "  [エクスポート] $($comp.Name).bas" -ForegroundColor Green
        }
    }
}
finally {
    if ($null -ne $wb) {
        try { $wb.Close($false) } catch {}
        $null = [System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb)
    }
    if ($null -ne $excel) {
        try { $excel.Quit() } catch {}
        $null = [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

if ($exportedPaths.Count -eq 0) {
    Write-Warning "エクスポート対象の標準モジュールが見つかりませんでした。"
    return
}

# ==============================================================================
# 2. エクスポートした .bas を InitialSetup.ps1 形式で連結（.bas は削除しない）
# ==============================================================================
$sortedPaths = @($exportedPaths | Sort-Object { Split-Path -Path $_ -Leaf })
$sb = New-Object System.Text.StringBuilder

foreach ($basPath in $sortedPaths) {
    $fileName = Split-Path -Path $basPath -Leaf
    $rawContent = [System.IO.File]::ReadAllText($basPath, $encSjis)
    $normalized = ($rawContent -replace "`r`n", "`n" -replace "`r", "`n").TrimEnd("`n") -replace "`n", "`r`n"

    [void]$sb.AppendLine("<<<FILE:$fileName>>>")
    if ($normalized.Length -gt 0) {
        [void]$sb.AppendLine($normalized)
    }

    Write-Host "  [連結] $fileName" -ForegroundColor Cyan
}

$outDir = Split-Path -Path $OutputFile -Parent
if (-not [string]::IsNullOrWhiteSpace($outDir) -and -not (Test-Path -LiteralPath $outDir)) {
    New-Item -ItemType Directory -Path $outDir -Force | Out-Null
}

[System.IO.File]::WriteAllText($OutputFile, $sb.ToString(), $encUtf8NoBom)

Write-Host "`n完了しました ($($sortedPaths.Count) 件)" -ForegroundColor Cyan
Write-Host "  bas 保存先 : $ExportDir" -ForegroundColor Gray
Write-Host "  連結ファイル: $OutputFile" -ForegroundColor Gray