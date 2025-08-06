REM ============================================================================
REM 医中誌SRU API業績抽出システム - VBAプロジェクト作成スクリプト
REM ============================================================================

REM このスクリプトは、VBAプロジェクトのモジュールをExcelファイルに
REM インポートするためのバッチファイルです

@echo off
chcp 65001 > nul
echo VBAプロジェクト作成スクリプト
echo ===============================

REM 必要なファイルの存在確認
echo [1/3] ファイル確認中...

set VBA_DIR=src\vba
if not exist "%VBA_DIR%" (
    echo エラー: VBAディレクトリが見つかりません: %VBA_DIR%
    pause
    exit /b 1
)

REM VBAファイルリスト
set VBA_FILES=Module_APIConnection.bas Module_XMLParser.bas Module_DataProcessor.bas Module_UI.bas Module_Common.bas

for %%f in (%VBA_FILES%) do (
    if not exist "%VBA_DIR%\%%f" (
        echo エラー: VBAファイルが見つかりません: %%f
        pause
        exit /b 1
    ) else (
        echo ✓ %%f
    )
)

echo [2/3] Excel作成準備...

REM Excelワークブック作成の指示
echo.
echo 次の手順でExcelワークブックを作成してください:
echo.
echo 1. Microsoft Excelを起動
echo 2. 新しいワークブック（.xlsm形式）を作成
echo 3. 以下の名前でワークシートを作成・名前変更:
echo    - "操作パネル"
echo    - "設定シート" 
echo    - "検索結果シート"
echo    - "統計分析シート"
echo.
echo 4. 開発者タブ → Visual Basic を開く
echo 5. VBAエディターで各.basファイルをインポート:
echo.

for %%f in (%VBA_FILES%) do (
    echo    - ファイル → インポート → %VBA_DIR%\%%f
)

echo.
echo 6. 必要な参照設定を追加:
echo    - Microsoft XML v6.0
echo    - Microsoft Scripting Runtime
echo.
echo 7. ファイル名を "ichushi-sru-extractor.xlsm" として保存
echo.

echo [3/3] 設定ガイド表示
echo.
echo ワークシート設定については以下を参照してください:
echo - src\excel-workbook-specification.md
echo.
echo VBAコード実装については以下のファイルを参照してください:
for %%f in (%VBA_FILES%) do (
    echo - %VBA_DIR%\%%f
)

echo.
echo 作成完了後、以下をテストしてください:
echo 1. マクロが有効化されていること
echo 2. API接続テストが成功すること  
echo 3. 設定シートの初期化が動作すること
echo 4. 基本的な検索処理が動作すること
echo.

pause
echo スクリプト終了