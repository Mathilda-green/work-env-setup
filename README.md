# work-env-setup

Windows 作業PCの初期環境（`C:\work` フォルダ構成、PowerShell プロファイル・スクリプト、Excel `PERSONAL.xlsb` / 各種管理ブック / リボン設定）を一括構築するためのセットアップリポジトリです。

単一の `.bas` / `.cls` / `.ps1` / `.tsv` ファイルを `src/` 配下で管理し、GitHub Actions により `dist/` 配下の連結テキストを自動生成しています。

## 動作環境・前提条件

- **OS**: Windows 10 / 11
- **PowerShell**: Windows PowerShell 5.1
- **Office**: Microsoft Excel（デスクトップ版）
- **権限**: 一般ユーザー権限で実行可能（管理者権限不要）

## ディレクトリ構成

~~~text
work-env-setup/
├── .github/
│   └── workflows/
│       └── build-concat.yml      # src/ 更新時に dist/ の連結テキストを自動生成
├── InitialSetup.ps1              # 初期環境セットアップ本体
├── work-structure.psd1           # C:\work 配下のフォルダ構成定義
├── src/
│   ├── bas/                      # Excel VBA モジュール（.bas / .cls、UTF-8管理）
│   ├── ps1/                      # PowerShell スクリプト群（profile.ps1 含む）
│   └── tsv/                      # Excel 設定シート用初期データ（.tsv）
└── dist/                         # 【自動生成】GitHub Actions が出力する連結テキスト
    ├── bas_concatenate.txt
    ├── ps1_concatenate.txt
    └── tsv_concatenate.txt
~~~

## 新規PCでのセットアップ手順

### 1. 事前確認
- Excel が起動している場合はすべて閉じてください（`PERSONAL.xlsb` のロック防止のため）。

### 2. 必要ファイルのダウンロードと実行（Git 不要）
Windows PowerShell を開き、以下のコマンドを貼り付けて実行します。`C:\work` フォルダを作成し、GitHub から最新ファイルを取得して `InitialSetup.ps1` を起動します。

~~~powershell
$workDir = 'C:\work'
$baseUrl = 'https://raw.githubusercontent.com/Mathilda-green/work-env-setup/main'

New-Item -ItemType Directory -Path $workDir -Force | Out-Null

$files = @(
    @{ Url = "$baseUrl/InitialSetup.ps1";             Dest = "$workDir\InitialSetup.ps1" }
    @{ Url = "$baseUrl/work-structure.psd1";          Dest = "$workDir\work-structure.psd1" }
    @{ Url = "$baseUrl/dist/ps1_concatenate.txt";     Dest = "$workDir\ps1_concatenate.txt" }
    @{ Url = "$baseUrl/dist/bas_concatenate.txt";     Dest = "$workDir\bas_concatenate.txt" }
    @{ Url = "$baseUrl/dist/tsv_concatenate.txt";     Dest = "$workDir\tsv_concatenate.txt" }
)

foreach ($f in $files) {
    Invoke-WebRequest -Uri $f.Url -OutFile $f.Dest -UseBasicParsing
}

Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass -Force
& C:\work\InitialSetup.ps1
~~~

※会社のネットワーク制限等で `Invoke-WebRequest` が使えない場合は、ブラウザで各ファイルを `C:\work` 直下へ手動ダウンロードしたうえで、最後の2行を実行してください。

### 3. セットアップで自動実行される内容

| Step | 処理内容 |
| :--- | :--- |
| 1 | PowerShell 実行ポリシー（`CurrentUser`）を `RemoteSigned` に設定 |
| 2 | `work-structure.psd1` に基づき `C:\work` 配下のフォルダ構成を作成 |
| 3 | `dist/` の連結テキストを分割配置（`.ps1` は UTF-8 BOM付、`.bas`/`.cls` は Shift-JIS、`.tsv` は UTF-8 BOMなし）し、ドキュメントフォルダへ `expui` ショートカットを作成 |
| 4 | PowerShell `$PROFILE` に `C:\work\_config\powershell\profile.ps1` の読み込み設定を追加 |
| 5 | ユーザー環境変数 `PATH` に `C:\work\scripts` を追加 |
| 6 | レジストリ（`HKCU:\Software\Microsoft\Office\16.0\Excel\Security\AccessVBOM`）を有効化 |
| 7 | `PERSONAL.xlsb` を作成して VBA モジュールを取り込み、`modInitialSetup.subInitialSetup` を実行（`configuration.xlsm` / `work.xlsm` / `memo.xlsx` の生成、および `exportedUI` の適用） |
| 8 | 後片付け（`work-structure.psd1` や連結テキストを所定のフォルダへ移動） |

実行ログは `C:\work\InitialSetup.log` に保存されます。完了後、新しい PowerShell ウィンドウを開くと `$PROFILE` と `PATH` が反映されます。

## 更新・メンテナンス手順（自分用メモ）

1. **単一ファイルのみ編集する**：`dist/` 配下のファイルは GitHub Actions が自動生成するため、手動で編集しないでください。
2. **`.bas` / `.cls` の文字コード**：Excel からエクスポートしたファイルは Shift-JIS のため、アップロード前に UTF-8（BOMなし）へ変換してから `src/bas/` へ配置します。
3. **ブラウザからの再アップロード**：
   - 個別ファイル更新：対象のフォルダ（例：`src/bas`）を開き、「Add file」→「Upload files」からドラッグ＆ドロップ。
   - `src` フォルダ丸ごと更新：リポジトリのトップ画面から「Add file」→「Upload files」で `src` フォルダをドラッグ＆ドロップ。
   - ※ブラウザアップロードでは `.gitignore` が効かないため、不要ファイル（`_old` やテスト用ファイル）や実パスワードが含まれないことを確認してからアップロードしてください。
4. **自動連結の確認**：コミット後、上部の **「Actions」** タブで「Build Concatenated Files」が緑のチェックマークになれば、`dist/` の更新完了です。

## 注意事項

- 本リポジトリは個人用セットアップスクリプトの公開版です。利用される場合は内容を確認のうえ、自己責任でご使用ください。
- `src/tsv/FixedValue.tsv` にはダミー値のみを格納しています。実際のパスワード等の機密情報はリポジトリにコミットしないでください。
- 実行時にレジストリ（Excel の VBA プロジェクトアクセス設定）、`$PROFILE`、ユーザー環境変数 `PATH` を変更します。企業ポリシーにより変更が制限されている環境では、画面の案内に従って手動設定を行ってください。
