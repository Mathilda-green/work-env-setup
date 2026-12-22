#requires -Version 5.1
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# ==============================================================================
# 定数・設定
# ==============================================================================
$WorkRoot             = 'C:\work'
$ConfigDir            = Join-Path $WorkRoot '_config'
$ScriptsDir           = Join-Path $WorkRoot 'scripts'
$BasDir               = Join-Path $ConfigDir 'excel\bas'
$TsvDir               = Join-Path $ConfigDir 'excel\tsv'
$ExpuiDir             = Join-Path $ConfigDir 'excel\expui'
$PsConfigDir          = Join-Path $ConfigDir 'powershell'

$StructureFileName    = 'work-structure.psd1'
$Ps1ConcatFile        = Join-Path $WorkRoot 'ps1_concatenate.txt'
$BasConcatFile        = Join-Path $WorkRoot 'bas_concatenate.txt'
$TsvConcatFile        = Join-Path $WorkRoot 'tsv_concatenate.txt'

$ProfileTargetPath    = Join-Path $PsConfigDir 'profile.ps1'
$InitVbaProcedure     = 'modInitialSetup.subInitialSetup'

# PERSONAL.xlsbへの取込対象外
$ExcludeVbaPatterns   = @(
    '*Cfg*'
    '*WrkActions*'
    '*WrkCore*'
)

$script:OverwriteAll  = $false

# エンコーディング定義
$EncUtf8Bom           = New-Object System.Text.UTF8Encoding($true)
$EncUtf8NoBom         = New-Object System.Text.UTF8Encoding($false)
$EncSjis              = [System.Text.Encoding]::GetEncoding(932)

# ==============================================================================
# ヘルパー関数
# ==============================================================================
function Write-Step {
    param([string]$Message)
    Write-Host "`n=== $Message ===" -ForegroundColor Cyan
}

function Confirm-Overwrite {
    param([string]$TargetPath)

    if (-not (Test-Path -LiteralPath $TargetPath)) {
        return $true
    }
    if ($script:OverwriteAll) {
        return $true
    }

    while ($true) {
        $ans = Read-Host "既存ファイルがあります: $TargetPath`n上書きしますか？ [Y] 上書き / [A] 以降すべて上書き / [N] スキップ"
        switch ($ans.Trim().ToUpper()) {
            'Y' { return $true }
            'A' { $script:OverwriteAll = $true; return $true }
            'N' { return $false }
            default { Write-Host "Y, A, N のいずれかを入力してください。" -ForegroundColor Yellow }
        }
    }
}

function Split-ConcatenatedFile {
    param(
        [Parameter(Mandatory)] [string]$SourcePath,
        [Parameter(Mandatory)] [string]$DefaultDestDir,
        [Parameter(Mandatory)] [System.Text.Encoding]$OutputEncoding,
        [hashtable]$SpecialDestMap = @{}
    )

    if (-not (Test-Path -LiteralPath $SourcePath)) {
        Write-Warning "連結ファイルが見つからないためスキップします: $SourcePath"
        return 0
    }

    # BOMあり/なし両対応でUTF-8読み込み
    $lines = [System.IO.File]::ReadAllLines($SourcePath, $EncUtf8NoBom)
    $markerRegex = '^\s*<<<FILE:(.+?)>>>\s*$'

    $currentFile = $null
    $buffer = New-Object System.Collections.Generic.List[string]
    $writtenCount = 0

    $flushAction = {
        if ([string]::IsNullOrWhiteSpace($currentFile)) { return }

        $leafName = Split-Path -Path $currentFile -Leaf
        $destDir = $DefaultDestDir
        foreach ($key in $SpecialDestMap.Keys) {
            if ($leafName -ieq $key) {
                $destDir = $SpecialDestMap[$key]
                break
            }
        }

        $destPath = Join-Path $destDir $currentFile
        $parentDir = Split-Path -Path $destPath -Parent
        if (-not (Test-Path -LiteralPath $parentDir)) {
            New-Item -ItemType Directory -Path $parentDir -Force | Out-Null
        }

        if (Confirm-Overwrite -TargetPath $destPath) {
            $content = [string]::Join("`r`n", $buffer)
            if ($content.Length -gt 0) {
                $content += "`r`n"
            }
            [System.IO.File]::WriteAllText($destPath, $content, $OutputEncoding)
            Write-Host "  [出力] $destPath" -ForegroundColor Green
            $script:writtenCountTemp++
        }
        else {
            Write-Host "  [スキップ] $destPath" -ForegroundColor DarkGray
        }
    }

    $script:writtenCountTemp = 0
    foreach ($line in $lines) {
        if ($line -match $markerRegex) {
            & $flushAction
            $currentFile = $Matches[1].Trim()
            $buffer.Clear()
        }
        else {
            if ($null -ne $currentFile) {
                $buffer.Add($line)
            }
        }
    }
    & $flushAction

    $writtenCount = $script:writtenCountTemp
    return $writtenCount
}

Start-Transcript -Path 'C:\work\InitialSetup.log' -Force
try {

# ==============================================================================
# Step 1: ExecutionPolicy 設定 (CurrentUser)
# ==============================================================================
    Write-Step "1. PowerShell 実行ポリシー設定"
    try {
        $currentPolicy = Get-ExecutionPolicy -Scope CurrentUser
        if ($currentPolicy -notin @('RemoteSigned', 'Unrestricted', 'Bypass')) {
            Set-ExecutionPolicy -Scope CurrentUser -ExecutionPolicy RemoteSigned -Force
            Write-Host "  CurrentUser の ExecutionPolicy を RemoteSigned に設定しました。" -ForegroundColor Green
        }
        else {
            Write-Host "  現在のポリシー ($currentPolicy) のまま続行します。" -ForegroundColor DarkGray
        }
    }
    catch {
        Write-Warning "ExecutionPolicy の変更に失敗しました（グループポリシー制限の可能性）: $($_.Exception.Message)"
        Write-Warning "このまま処理を続行します。"
    }

# ==============================================================================
# Step 2: work-structure.psd1 読み込み & フォルダ構築
# ==============================================================================
    Write-Step "2. work フォルダ構成の構築"
    $rootPsd1Path   = Join-Path $WorkRoot $StructureFileName
    $movedPsd1Path  = Join-Path $PsConfigDir $StructureFileName
    $activePsd1Path = if (Test-Path -LiteralPath $rootPsd1Path) { $rootPsd1Path } elseif (Test-Path -LiteralPath $movedPsd1Path) { $movedPsd1Path } else { $null }

    if (-not $activePsd1Path) {
        throw "定義ファイルが見つかりません: $rootPsd1Path"
    }

    $structure = Import-PowerShellDataFile -Path $activePsd1Path
    $baseDir   = $structure.Root
    if (-not (Test-Path -LiteralPath $baseDir)) {
        New-Item -ItemType Directory -Path $baseDir -Force | Out-Null
    }

    foreach ($relDir in @($structure.Directories)) {
        $fullPath = Join-Path $baseDir $relDir
        if (-not (Test-Path -LiteralPath $fullPath)) {
            New-Item -ItemType Directory -Path $fullPath -Force | Out-Null
            Write-Host "  [作成] $fullPath" -ForegroundColor Green
        }
    }
    Write-Host "  フォルダ構成の構築が完了しました。" -ForegroundColor Green

# ==============================================================================
# Step 3: 連結テキストの分割・配置
# ==============================================================================
    Write-Step "3. 連結テキストの分割・配置"

    Write-Host "-- ps1_concatenate.txt (UTF-8 BOM付)"
    $null = Split-ConcatenatedFile `
        -SourcePath $Ps1ConcatFile `
        -DefaultDestDir $ScriptsDir `
        -OutputEncoding $EncUtf8Bom `
        -SpecialDestMap @{ 'profile.ps1' = $PsConfigDir }

    Write-Host "-- bas_concatenate.txt (Shift-JIS)"
    $null = Split-ConcatenatedFile `
        -SourcePath $BasConcatFile `
        -DefaultDestDir $BasDir `
        -OutputEncoding $EncSjis

    Write-Host "-- tsv_concatenate.txt (UTF-8 BOMなし)"
    $null = Split-ConcatenatedFile `
        -SourcePath $TsvConcatFile `
        -DefaultDestDir $TsvDir `
        -OutputEncoding $EncUtf8NoBom

    # expuiのショートカットリンクをドキュメントへ
    $TargetPath = "C:\work\_config\excel\expui"
    $OutputPath = [Environment]::GetFolderPath('MyDocuments')
    try {
        & (Join-Path $ScriptsDir 'New-ShortcutLink.ps1') -TargetPath $TargetPath -OutputPath $OutputPath
    }
    catch {
        Write-Warning "ショートカット作成をスキップしました: $($_.Exception.Message)"
    }

# ==============================================================================
# Step 4: $PROFILE 作成（ドットソース設定）
# ==============================================================================
    Write-Step "4. PowerShell `$PROFILE 設定"
    $dotSourceLine = ". `"$ProfileTargetPath`""
    $profileDir    = Split-Path -Path $PROFILE -Parent

    if (-not (Test-Path -LiteralPath $profileDir)) {
        New-Item -ItemType Directory -Path $profileDir -Force | Out-Null
    }

    if (-not (Test-Path -LiteralPath $PROFILE)) {
        [System.IO.File]::WriteAllText($PROFILE, "$dotSourceLine`r`n", $EncUtf8Bom)
        Write-Host "  [作成] $PROFILE" -ForegroundColor Green
    }
    else {
        $existingProfile = [System.IO.File]::ReadAllText($PROFILE, $EncUtf8NoBom)
        if ($existingProfile -match [regex]::Escape($ProfileTargetPath)) {
            Write-Host "  `$PROFILE はすでに設定済みです。" -ForegroundColor DarkGray
        }
        else {
            while ($true) {
                $ans = Read-Host "既存の `$PROFILE があります: $PROFILE`n対応を選択してください [A] 末尾に追記 / [O] 上書き / [S] スキップ"
                switch ($ans.Trim().ToUpper()) {
                    'A' {
                        $newContent = $existingProfile.TrimEnd("`r", "`n") + "`r`n`r`n" + $dotSourceLine + "`r`n"
                        [System.IO.File]::WriteAllText($PROFILE, $newContent, $EncUtf8Bom)
                        Write-Host "  [追記] $PROFILE" -ForegroundColor Green
                        break
                    }
                    'O' {
                        [System.IO.File]::WriteAllText($PROFILE, "$dotSourceLine`r`n", $EncUtf8Bom)
                        Write-Host "  [上書き] $PROFILE" -ForegroundColor Green
                        break
                    }
                    'S' {
                        Write-Host "  [スキップ] $PROFILE" -ForegroundColor DarkGray
                        break
                    }
                    default {
                        Write-Host "A, O, S のいずれかを入力してください。" -ForegroundColor Yellow
                        continue
                    }
                }
                break
            }
        }
    }

# ==============================================================================
# Step 5: ユーザー環境変数 PATH に C:\work\scripts を追加
# ==============================================================================
    Write-Step "5. ユーザー環境変数 PATH 設定"
    $userPath = [Environment]::GetEnvironmentVariable('Path', 'User')
    $pathEntries = @()
    if (-not [string]::IsNullOrWhiteSpace($userPath)) {
        $pathEntries = @($userPath -split ';' | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
    }

    $normalizedTarget = $ScriptsDir.TrimEnd('\')
    $alreadyInPath = $false
    foreach ($entry in $pathEntries) {
        if ($entry.Trim().TrimEnd('\') -ieq $normalizedTarget) {
            $alreadyInPath = $true
            break
        }
    }

    if (-not $alreadyInPath) {
        $newUserPath = (@($pathEntries) + $ScriptsDir) -join ';'
        [Environment]::SetEnvironmentVariable('Path', $newUserPath, 'User')
        $env:Path = "$env:Path;$ScriptsDir"
        Write-Host "  ユーザー PATH に追加しました: $ScriptsDir" -ForegroundColor Green
    }
    else {
        Write-Host "  すでにユーザー PATH に登録されています: $ScriptsDir" -ForegroundColor DarkGray
    }

# ==============================================================================
# Step 6: Excel トラストセンター設定 (AccessVBOM = 1)
# ==============================================================================
    Write-Step "6. Excel トラストセンター設定 (AccessVBOM)"
    $excelSecKey = 'HKCU:\Software\Microsoft\Office\16.0\Excel\Security'
    try {
        if (-not (Test-Path -LiteralPath $excelSecKey)) {
            New-Item -Path $excelSecKey -Force | Out-Null
        }
        New-ItemProperty -Path $excelSecKey -Name 'AccessVBOM' -Value 1 -PropertyType DWord -Force | Out-Null
        Write-Host "  AccessVBOM = 1 を設定しました ($excelSecKey)" -ForegroundColor Green
    }
    catch {
        Write-Warning "レジストリの変更に失敗しました: $($_.Exception.Message)"
        Write-Host "  Excel を手動で開き、[オプション] > [トラストセンター] > [マクロの設定] で" -ForegroundColor Yellow
        Write-Host "  「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」を ON にしてから閉じてください。" -ForegroundColor Yellow
        $null = Read-Host "設定完了後、Enter を押して続行してください"
    }

# ==============================================================================
# Step 7: PERSONAL.xlsb 作成・.bas 取込・初期セットアップVBA 実行
# ==============================================================================
    Write-Step "7. PERSONAL.xlsb 作成 & $InitVbaProcedure 実行"

    # 既存Excelプロセスの確認（XLSTARTロック防止）
    $runningExcel = @(Get-Process -Name 'EXCEL' -ErrorAction SilentlyContinue)
    if ($runningExcel.Count -gt 0) {
        Write-Warning "Excel が起動中です。PERSONAL.xlsb がロックされる可能性があります。"
        $null = Read-Host "すべての Excel を閉じてから Enter を押してください（そのまま続行も可）"
    }

    $xlStartDir   = Join-Path $env:APPDATA 'Microsoft\Excel\XLSTART'
    $personalPath = Join-Path $xlStartDir 'PERSONAL.xlsb'

    if (-not (Test-Path -LiteralPath $xlStartDir)) {
        New-Item -ItemType Directory -Path $xlStartDir -Force | Out-Null
    }

    $shouldCreatePersonal = $true
    if (Test-Path -LiteralPath $personalPath) {
        while ($true) {
            $ans = Read-Host "既存の PERSONAL.xlsb があります: $personalPath`n[B] バックアップして再作成 / [S] スキップ"
            switch ($ans.Trim().ToUpper()) {
                'B' {
                    $stamp = Get-Date -Format 'yyyyMMddHHmmss'
                    $backupPath = "$personalPath.$stamp.bak"
                    Move-Item -LiteralPath $personalPath -Destination $backupPath -Force
                    Write-Host "  [退避] $backupPath" -ForegroundColor Yellow
                    break
                }
                'S' {
                    $shouldCreatePersonal = $false
                    Write-Host "  [スキップ] PERSONAL.xlsb の作成とVBA実行をスキップします。" -ForegroundColor DarkGray
                    break
                }
                default {
                    Write-Host "B または S を入力してください。" -ForegroundColor Yellow
                    continue
                }
            }
            break
        }
    }

    if ($shouldCreatePersonal) {
        $basFiles = @(
            Get-ChildItem -LiteralPath $BasDir -File -ErrorAction SilentlyContinue |
                Where-Object {
                    $file = $_
                    $file.Extension -in @('.bas', '.cls') -and
                    -not ($ExcludeVbaPatterns | Where-Object { $file.BaseName -like $_ })
                } |
                Sort-Object Name
        )
        if ($basFiles.Count -eq 0) {
            Write-Warning "取込対象の .bas / .cls ファイルが $BasDir に見つかりませんでした。"
        }

        $excel = $null
        $wb    = $null
        try {
            $excel = New-Object -ComObject Excel.Application
            $excel.Visible = $false
            $excel.DisplayAlerts = $false

            $wb = $excel.Workbooks.Add()

            foreach ($bas in $basFiles) {
                $null = $wb.VBProject.VBComponents.Import($bas.FullName)
                Write-Host "  [VBA取込] $($bas.Name)" -ForegroundColor Green
            }

            # PERSONAL.xlsb は非表示ウィンドウとして保存（FileFormat 50 = xlExcel12）
            $excel.Windows.Item($wb.Name).Visible = $false
            $wb.SaveAs($personalPath, 50)
            Write-Host "  [保存] $personalPath" -ForegroundColor Green

            # 初期セットアップVBA実行
            Write-Host "  [VBA実行] $InitVbaProcedure を開始します..." -ForegroundColor Cyan
            $excel.Run("'$($wb.Name)'!$InitVbaProcedure")
            $wb.Save()
            Write-Host "  [完了] $InitVbaProcedure の実行が完了しました。" -ForegroundColor Green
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
    }

    # Excel exportedUI インポート（名前降順の先頭1件を適用）
    # Step 7 の Excel COM 終了を最大10秒待機
    for ($i = 0; $i -lt 20; $i++) {
        if (-not (Get-Process -Name 'EXCEL' -ErrorAction SilentlyContinue)) { break }
        Start-Sleep -Milliseconds 500
    }

    try {
        & (Join-Path $ScriptsDir 'Import-exportedUI.ps1')
    }
    catch {
        Write-Warning "exportedUI のインポートをスキップしました: $($_.Exception.Message)"
    }

# ==============================================================================
# Step 8: 後片付け（psd1移動・連結txt削除）
# ==============================================================================
    Write-Step "8. 後片付け"

    if (Test-Path -LiteralPath $rootPsd1Path) {
        if (Confirm-Overwrite -TargetPath $movedPsd1Path) {
            Move-Item -LiteralPath $rootPsd1Path -Destination $movedPsd1Path -Force
            Write-Host "  [移動] $rootPsd1Path -> $movedPsd1Path" -ForegroundColor Green
        }
    }

    $concatMoveMap = @(
        @{ Source = $Ps1ConcatFile; DestDir = $ScriptsDir }
        @{ Source = $BasConcatFile; DestDir = $BasDir }
        @{ Source = $TsvConcatFile; DestDir = $TsvDir }
    )

    foreach ($item in $concatMoveMap) {
        if (Test-Path -LiteralPath $item.Source) {
            $destPath = Join-Path $item.DestDir (Split-Path -Path $item.Source -Leaf)
            if (Confirm-Overwrite -TargetPath $destPath) {
                Move-Item -LiteralPath $item.Source -Destination $destPath -Force
                Write-Host "  [移動] $($item.Source) -> $destPath" -ForegroundColor Green
            }
        }
    }

    Write-Host "`nすべての初期セットアップが完了しました。" -ForegroundColor Cyan
    Write-Host "新しい PowerShell ウィンドウを開くと `$PROFILE と PATH が反映されます。" -ForegroundColor Gray

}
finally {
    Stop-Transcript
}