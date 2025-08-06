@echo off
chcp 65001 > nul
echo ====================================================
echo 医中誌SRU API業績抽出システム - セットアップスクリプト
echo ====================================================
echo.

echo [1/5] 環境チェック中...
echo.

:: Excelのバージョンチェック
reg query "HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Office\ClickToRun\Configuration" /v ProductReleaseIds > nul 2>&1
if %errorlevel% equ 0 (
    echo ✓ Microsoft Office (Click-to-Run) が検出されました
) else (
    reg query "HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Office" > nul 2>&1
    if %errorlevel% equ 0 (
        echo ✓ Microsoft Office が検出されました
    ) else (
        echo ✗ Microsoft Officeが見つかりません
        echo   Excel 2016以降をインストールしてください
        pause
        exit /b 1
    )
)

:: インターネット接続チェック
echo [2/5] インターネット接続チェック中...
ping -n 1 google.com > nul 2>&1
if %errorlevel% equ 0 (
    echo ✓ インターネット接続が確認されました
) else (
    echo ✗ インターネット接続を確認できません
    echo   ネットワーク設定を確認してください
)
echo.

:: インストールディレクトリの作成
echo [3/5] インストールディレクトリを準備中...
set INSTALL_DIR=C:\IchushiSRU
if not exist "%INSTALL_DIR%" (
    mkdir "%INSTALL_DIR%" 2>nul
    if %errorlevel% equ 0 (
        echo ✓ インストールディレクトリを作成しました: %INSTALL_DIR%
    ) else (
        echo ✗ ディレクトリの作成に失敗しました
        echo   管理者権限で実行してください
        pause
        exit /b 1
    )
) else (
    echo ✓ インストールディレクトリが既に存在します: %INSTALL_DIR%
)
echo.

:: ファイルのコピー
echo [4/5] ファイルをコピー中...
if exist "ichushi-sru-extractor.xlsm" (
    copy "ichushi-sru-extractor.xlsm" "%INSTALL_DIR%\" > nul 2>&1
    if %errorlevel% equ 0 (
        echo ✓ メインファイルをコピーしました
    ) else (
        echo ✗ ファイルのコピーに失敗しました
    )
) else (
    echo ! ichushi-sru-extractor.xlsm が見つかりません
    echo   後でファイルを手動でコピーしてください
)

if exist "examples" (
    xcopy "examples" "%INSTALL_DIR%\examples\" /E /I /Q > nul 2>&1
    if %errorlevel% equ 0 (
        echo ✓ サンプルファイルをコピーしました
    )
)

if exist "docs" (
    xcopy "docs" "%INSTALL_DIR%\docs\" /E /I /Q > nul 2>&1
    if %errorlevel% equ 0 (
        echo ✓ ドキュメントをコピーしました
    )
)
echo.

:: 一時ディレクトリの作成
echo [5/5] システム設定中...
if not exist "C:\temp" (
    mkdir "C:\temp" 2>nul
    if %errorlevel% equ 0 (
        echo ✓ 一時ディレクトリを作成しました
    )
) else (
    echo ✓ 一時ディレクトリが既に存在します
)

:: レジストリ設定（オプション）
echo ✓ システム設定が完了しました
echo.

:: 完了メッセージ
echo ====================================================
echo セットアップが完了しました！
echo ====================================================
echo.
echo 次の手順:
echo 1. Excel でマクロを有効化してください
echo 2. %INSTALL_DIR%\ichushi-sru-extractor.xlsm を開いてください
echo 3. 設定シートでAPI設定を確認してください
echo.
echo 詳細な手順は以下のドキュメントを参照してください:
echo - インストールガイド: %INSTALL_DIR%\docs\installation-guide.md
echo - ユーザーマニュアル: %INSTALL_DIR%\docs\user-manual.md
echo.

:: Excelファイルを開く選択
set /p OPEN_EXCEL="Excelファイルを開きますか？ (y/n): "
if /i "%OPEN_EXCEL%"=="y" (
    if exist "%INSTALL_DIR%\ichushi-sru-extractor.xlsm" (
        start "" "%INSTALL_DIR%\ichushi-sru-extractor.xlsm"
        echo Excelファイルを開いています...
    ) else (
        echo Excelファイルが見つかりません
    )
)

echo.
echo セットアップスクリプトを終了します。
pause