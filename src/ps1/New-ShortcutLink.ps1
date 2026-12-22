<# ショートカットリンクを作成
    引数：対象のフォルダ/ファイルのフルパス、作成先のフォルダ #>

#requires -Version 5.1
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true, Position = 0)]
    [ValidateScript({ Test-Path -LiteralPath $_ })]
    [string]$TargetPath,

    [Parameter(Mandatory = $true, Position = 1)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Container })]
    [string]$OutputPath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# パス解決(相対パスを絶対パスに変換)
$TargetPath = (Resolve-Path -LiteralPath $TargetPath).ProviderPath

# 絶対パスから最下層の子フォルダを取得(=リンクを作りたいフォルダ)
$TargetName = Split-Path -Path $TargetPath.TrimEnd('\') -Leaf

# 作成するリンクの絶対パス
$ShortcutPath = Join-Path -Path $OutputPath -ChildPath ($TargetName + '.lnk')

# 
if (Test-Path -LiteralPath $ShortcutPath) {
    throw "既にショートカットが存在します: $ShortcutPath"
}

$WshShell = $null
$Shortcut = $null

try {
    $WshShell = New-Object -ComObject WScript.Shell

    $Shortcut = $WshShell.CreateShortcut($ShortcutPath)
    $Shortcut.TargetPath = $TargetPath
    $Shortcut.Save()
}
finally {
    if ($null -ne $Shortcut) {
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($Shortcut)
    }

    if ($null -ne $WshShell) {
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($WshShell)
    }
}