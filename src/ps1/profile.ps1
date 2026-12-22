# ==========================================
# 1. 仮想ドライブの登録（cd pj: 等で移動可能）
# ==========================================
New-PSDrive -Name "pj" -PSProvider FileSystem -Root "C:\work\pj" -ErrorAction SilentlyContinue | Out-Null
New-PSDrive -Name "sc" -PSProvider FileSystem -Root "C:\work\scripts" -ErrorAction SilentlyContinue | Out-Null
New-PSDrive -Name "tl" -PSProvider FileSystem -Root "C:\work\tools" -ErrorAction SilentlyContinue | Out-Null

# ==========================================
# 2. よく使うフォルダへの一発移動コマンド
# ==========================================
function cdpj { Set-Location "C:\work\pj" }
function cdsc { Set-Location "C:\work\scripts" }
function cdtl { Set-Location "C:\work\tools" }
function cdsb { Set-Location "C:\work\sandbox" }

# ==========================================
# 3. 便利ショートカット関数
# ==========================================
# 今いるフォルダをエクスプローラーで開く（ex と打つだけ）
function ex { Invoke-Item . }

# Excelの XLSTART フォルダを開く
function Open-Xlstart {
    $path = "$env:APPDATA\Microsoft\Excel\XLSTART"
    if (Test-Path $path) {
        Invoke-Item $path
    } else {
        Write-Warning "XLSTARTフォルダが見つかりません: $path"
    }
}

# Excelの AddIns フォルダを開く
function Open-AddIns {
    $path = "$env:APPDATA\Microsoft\AddIns"
    if (Test-Path $path) {
        Invoke-Item $path
    } else {
        Write-Warning "AddInsフォルダが見つかりません: $path"
    }
}

# Excelの Office フォルダを開く
function Open-Office {
    $path = "$env:LOCALAPPDATA\Microsoft\Office"
    if (Test-Path $path) {
        Invoke-Item $path
    } else {
        Write-Warning "Officeフォルダが見つかりません: $path"
    }
}

# ==========================================
# 4. Tab補完と履歴検索の強化（PSReadLine）
# ==========================================
# Tabキーで候補を一覧表示し、矢印キーで選べるようにする
Set-PSReadLineKeyHandler -Key Tab -Function MenuComplete

# 入力途中の文字に一致するコマンド履歴を ↑ / ↓ キーで遡る
Set-PSReadLineKeyHandler -Key UpArrow -Function HistorySearchBackward
Set-PSReadLineKeyHandler -Key DownArrow -Function HistorySearchForward

# 過去のコマンド履歴から予測候補を表示する
Set-PSReadLineOption -PredictionSource History

# 表示スタイル（InlineView: 1行で薄く表示 / ListView: 下に一覧表示）
Set-PSReadLineOption -PredictionViewStyle InlineView

# ==========================================
# X. その他
# ==========================================
# ホームフォルダ（C:\Users\ユーザー名）で起動したときだけ C:\work へ移動
if ($PWD.Path -eq $HOME) {
    Set-Location "C:\work"
}
