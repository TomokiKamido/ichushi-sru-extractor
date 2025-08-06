@echo off
REM ===============================================================================
REM 医中誌SRU業績抽出システム - セットアップ支援スクリプト
REM ===============================================================================

echo.
echo =====================================================================
echo 医中誌SRU業績抽出システム セットアップ支援
echo =====================================================================
echo.

REM 管理者権限チェック
net session >nul 2>&1
if %errorLevel% neq 0 (
    echo [エラー] このスクリプトは管理者権限で実行する必要があります。
    echo 右クリックして「管理者として実行」を選択してください。
    pause
    exit /b 1
)

REM 現在のディレクトリ確認
if not exist "vba-modules" (
    echo [エラー] vba-modules フォルダが見つかりません。
    echo 正しいディレクトリでスクリプトを実行してください。
    pause
    exit /b 1
)

echo [情報] セットアップを開始します...
echo.

REM Step 1: Excelプロセス終了確認
echo Step 1: Excelプロセス確認...
tasklist /FI "IMAGENAME eq excel.exe" 2>NUL | find /I "excel.exe" >NUL
if %errorLevel% == 0 (
    echo [警告] Excelが実行中です。
    echo Excelを終了してから続行してください。
    choice /C YN /M "Excelを強制終了しますか？"
    if errorlevel 2 (
        echo セットアップを中断しました。
        pause
        exit /b 1
    )
    taskkill /IM excel.exe /F 2>NUL
    timeout /t 3 >NUL
)
echo [OK] Excel終了確認完了
echo.

REM Step 2: 必要ファイル確認
echo Step 2: 必要ファイル確認...
set FILES_OK=1

if not exist "vba-modules\Module_APIConnection.bas" (
    echo [エラー] Module_APIConnection.bas が見つかりません
    set FILES_OK=0
)

if not exist "vba-modules\Module_XMLParser.bas" (
    echo [エラー] Module_XMLParser.bas が見つかりません
    set FILES_OK=0
)

if not exist "vba-modules\Module_DataProcessor.bas" (
    echo [エラー] Module_DataProcessor.bas が見つかりません
    set FILES_OK=0
)

if not exist "vba-modules\Module_UI.bas" (
    echo [エラー] Module_UI.bas が見つかりません
    set FILES_OK=0
)

if %FILES_OK% == 0 (
    echo [エラー] 必要なVBAモジュールファイルが不足しています。
    pause
    exit /b 1
)
echo [OK] 必要ファイル確認完了
echo.

REM Step 3: 作業ディレクトリ作成
echo Step 3: 作業ディレクトリ準備...
if not exist "deployment" mkdir deployment
copy "vba-modules\*.bas" "deployment\" >NUL
copy "*.md" "deployment\" >NUL
if exist "sample-data" (
    if not exist "deployment\sample-data" mkdir "deployment\sample-data"
    copy "sample-data\*" "deployment\sample-data\" >NUL
)
echo [OK] 作業ディレクトリ準備完了
echo.

REM Step 4: Excel設定確認
echo Step 4: Excel設定確認...
reg query "HKEY_CURRENT_USER\Software\Microsoft\Office" >NUL 2>&1
if %errorLevel% neq 0 (
    echo [警告] Excelがインストールされていない可能性があります
) else (
    echo [OK] Excel設定確認完了
)
echo.

REM Step 5: セットアップガイド表示
echo Step 5: セットアップガイド準備...
echo.
echo =====================================================================
echo セットアップ手順
echo =====================================================================
echo.
echo 1. Excel 2016以降を起動
echo 2. 新規ワークブック作成
echo 3. マクロ有効形式(.xlsm)で保存：
echo    ファイル名: ichushi-academic-extractor.xlsm
echo.
echo 4. 開発タブを有効化：
echo    ファイル → オプション → リボンのユーザー設定 → 開発 ✓
echo.
echo 5. VBA Editor起動 (Alt + F11)
echo.
echo 6. 参照設定追加：
echo    ツール → 参照設定 → 以下にチェック
echo    ✓ Microsoft XML, v6.0
echo    ✓ Microsoft Scripting Runtime
echo    ✓ Microsoft WinHTTP Services, version 5.1
echo.
echo 7. VBAモジュール追加：
echo    - Module_APIConnection
echo    - Module_XMLParser
echo    - Module_DataProcessor
echo    - Module_UI
echo.
echo 8. シート構成作成：
echo    - 設定シート
echo    - 検索結果シート
echo    - 統計シート
echo    - 操作パネルシート
echo.
echo =====================================================================
echo 詳細手順は以下のファイルを参照してください：
echo =====================================================================
echo.
echo - README.md            : システム概要
echo - setup-guide.md       : 詳細インストール手順
echo - excel-setup-guide.md : Excelワークブック構築手順
echo - excel-workbook-template.md : 完全な作成手順書
echo.

REM Step 6: 自動化オプション
echo.
choice /C YN /M "詳細なセットアップガイドをテキストエディタで開きますか？"
if errorlevel 2 goto :manual

echo.
echo [情報] セットアップガイドを開いています...

REM テキストエディタでガイドを開く
start notepad "setup-guide.md"
timeout /t 2 >NUL
start notepad "excel-workbook-template.md"

:manual
echo.
echo =====================================================================
echo セットアップスクリプト完了
echo =====================================================================
echo.
echo 次の手順:
echo 1. 上記の手順に従ってExcelワークブックを作成
echo 2. VBAモジュールをインポート
echo 3. 設定シートで認証情報設定
echo 4. テスト環境で動作確認
echo.
echo 問題が発生した場合:
echo - setup-guide.md のトラブルシューティングセクションを参照
echo - GitHub Issues で問題報告
echo.
echo deployment フォルダに必要ファイルをコピーしました。
echo.

pause
exit /b 0