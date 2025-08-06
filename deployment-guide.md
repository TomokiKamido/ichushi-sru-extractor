# デプロイメント・利用開始ガイド

## システム概要

**医中誌SRU API業績抽出システム** は、医学中央雑誌のSRU APIを使用して学術論文データを自動抽出・分析するExcelベースのシステムです。

## 提供ファイル一覧

### 1. メインシステム（手動作成が必要）
- `ichushi-sru-extractor.xlsm` - メインExcelファイル（*要作成）

### 2. VBAソースコード
- `src/vba/Module_APIConnection.bas` - API通信機能
- `src/vba/Module_XMLParser.bas` - XML解析機能
- `src/vba/Module_DataProcessor.bas` - データ処理機能
- `src/vba/Module_UI.bas` - ユーザーインターフェース
- `src/vba/Module_Common.bas` - 共通ユーティリティ
- `src/vba/Test_IntegrationSuite.bas` - 統合テストスイート

### 3. 仕様書・ガイド
- `src/excel-workbook-specification.md` - Excelワークブック仕様書
- `src/vba-development-guide.md` - VBA開発・デバッグガイド
- `src/create-vba-project.bat` - VBAプロジェクト作成支援

### 4. ドキュメント
- `docs/installation-guide.md` - インストールガイド
- `docs/user-manual.md` - ユーザーマニュアル
- `docs/api-specification.md` - API仕様書

### 5. サポートファイル
- `setup.bat` - 自動セットアップスクリプト
- `examples/` - サンプルクエリ・設定例・テストデータ

## Excelファイル作成手順

### 1. 基本ワークブック作成

```
1. Microsoft Excelを起動
2. 新しいワークブック作成
3. ファイル → 名前を付けて保存 → "ichushi-sru-extractor.xlsm" (Excelマクロ有効ブック)
```

### 2. ワークシート設定

以下の名前でワークシートを作成・名前変更：

- **操作パネル** (Sheet1) - メインUI
- **設定シート** (Sheet2) - API・システム設定
- **検索結果シート** (Sheet3) - データ表示
- **統計分析シート** (Sheet4) - グラフ・統計表示

### 3. VBAモジュールインポート

```
1. 開発者タブ → Visual Basic (Alt+F11)
2. VBAエディターで:
   - ファイル → インポート → Module_APIConnection.bas
   - ファイル → インポート → Module_XMLParser.bas
   - ファイル → インポート → Module_DataProcessor.bas
   - ファイル → インポート → Module_UI.bas
   - ファイル → インポート → Module_Common.bas
   - ファイル → インポート → Test_IntegrationSuite.bas
```

### 4. 参照設定追加

```
VBAエディターで:
1. ツール → 参照設定
2. 以下にチェック:
   ☑ Microsoft XML, v6.0
   ☑ Microsoft Scripting Runtime
3. OK
```

### 5. 初期化コード追加

```vba
' ThisWorkbookオブジェクトに追加
Private Sub Workbook_Open()
    Call Module_Common.InitializeSystem
End Sub
```

### 6. ワークシート詳細設計

`src/excel-workbook-specification.md` を参照して各ワークシートの詳細レイアウトを設定してください。

## 動作確認手順

### 1. 基本動作テスト

```vba
' VBAエディターの即座実行ウィンドウで実行
Call Module_Common.InitializeSystem
Call Module_APIConnection.TestConnection
```

### 2. 統合テスト実行

```vba
' 統合テストスイートの実行
Call Test_IntegrationSuite.RunAllTests
```

### 3. 手動機能テスト

1. **操作パネル**で接続テストボタンクリック
2. テスト検索実行（小さなデータセット）
3. 結果表示確認
4. CSV出力機能確認
5. 統計分析機能確認

## 本格運用手順

### 1. 環境設定

#### API設定確認
```
設定シート で以下を確認・調整:
- SRU_ENDPOINT: https://api.jamas.or.jp/sru
- REQUEST_INTERVAL: 1000 (1秒)
- MAX_RECORDS_PER_REQUEST: 50
- MAX_TOTAL_RECORDS: 1000
```

#### プロキシ設定（必要に応じて）
```
組織内プロキシ使用時:
- PROXY_SERVER: プロキシサーバーアドレス
- PROXY_PORT: ポート番号
- PROXY_USER: ユーザー名（必要に応じて）
- PROXY_PASS: パスワード（必要に応じて）
```

### 2. 検索実行

#### 基本的な検索
```
操作パネル で入力:
- 機関名/部門名: "東京大学医学部"
- 開始年: 2020
- 終了年: 2023
- 著者名フィルター: (オプション)
```

#### 詳細検索
```
詳細条件も併用:
- 主題・キーワード: "心筋梗塞"
- 雑誌名フィルター: "循環器"
- 言語: "ja" (日本語のみ)
```

### 3. 結果分析

#### データ確認
- **検索結果シート**: 生データ確認・フィルター適用
- **統計分析シート**: グラフ・集計データ確認

#### 出力・活用
- CSV出力で他システムに連携
- グラフを報告書に活用
- 統計データで業績分析

## トラブルシューティング

### よくある問題と対処法

#### 1. API接続エラー
```
症状: 「API接続テストが失敗しました」
対処:
- インターネット接続確認
- プロキシ設定確認
- 医中誌APIサービス状況確認
- ファイアウォール・セキュリティソフト確認
```

#### 2. マクロ実行エラー
```
症状: 「マクロを実行できません」
対処:
- マクロセキュリティ設定確認・変更
- 信頼できる場所への配置
- 参照設定の確認・再設定
```

#### 3. メモリ不足・処理遅延
```
症状: 処理が遅い・停止する
対処:
- 検索期間を短く区切って実行
- MAX_TOTAL_RECORDSを調整（例:500件）
- 他アプリケーション終了
- Excelファイル保存・再起動
```

#### 4. データ取得できない
```
症状: 「該当するレコードが見つかりませんでした」
対処:
- 機関名表記確認（略称・正式名称）
- 検索期間拡張
- フィルター条件緩和
- サンプルクエリで動作確認
```

### デバッグ手順

#### ログファイル確認
```
場所: C:\temp\
ファイル:
- ichushi_process.log (処理ログ)
- ichushi_error.log (エラーログ)
```

#### VBAデバッグ
```
VBAエディターで:
1. 表示 → 即座実行ウィンドウ
2. ブレークポイント設定（F9）
3. ステップ実行（F8）
4. 変数ウォッチ追加
```

## 運用時の注意事項

### 1. API利用制限

- **1日あたり**: 10,000リクエスト以内
- **同時接続**: 5接続以下  
- **リクエスト間隔**: 1秒以上
- **1回あたり取得**: 100件以下

### 2. データ管理

- 定期的なバックアップ実施
- ファイルサイズ管理（大量データ時）
- 古い検索結果の定期削除

### 3. メンテナンス

- 月次でのログファイル整理
- 設定値の定期見直し
- システム更新時のバックアップ

## システム更新・バージョンアップ

### 新バージョン適用手順

1. **現在データのバックアップ**
   - Excelファイル全体をコピー
   - 重要な検索結果をCSV出力

2. **新しいVBAコードの適用**
   - VBAモジュールを個別にエクスポート・インポート
   - または新しい.xlsxファイルを作成してデータ移行

3. **設定の移行**
   - 設定シートの内容をメモ・コピー
   - 新システムで設定を復元

4. **動作確認**
   - 統合テスト実行
   - 基本機能動作確認

## サポート・問い合わせ

### 技術サポート情報

システム使用時の問題については、以下の情報と併せてお問い合わせください：

- システムバージョン
- Excel バージョン・OS情報
- エラーメッセージの詳細
- ログファイルの内容
- 実行手順・条件

### 関連資料

- **ユーザーマニュアル**: `docs/user-manual.md`
- **API仕様書**: `docs/api-specification.md`
- **開発ガイド**: `src/vba-development-guide.md`
- **システム検証**: `verification-checklist.md`

## ライセンス・利用条件

このシステムはMITライセンスの下で提供されています。
医中誌SRU APIの利用については、JAMAS（日本医学図書館協会）の利用規約に従ってください。

---

**医中誌SRU API業績抽出システム v1.0.0**
**完全実装版デプロイメントガイド**