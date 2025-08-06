# VBA開発・デバッグガイド

## 開発環境セットアップ

### 1. Excel設定

#### マクロ設定
- **ファイル** → **オプション** → **トラストセンター** → **トラストセンターの設定**
- **マクロの設定** → **すべてのマクロを有効にする**（開発時のみ）
- **VBA プロジェクト オブジェクト モデルへのアクセスを信頼する** をチェック

#### 開発者タブの表示
- **ファイル** → **オプション** → **リボンのユーザー設定**
- **開発者** にチェックを入れる

### 2. VBA参照設定

VBAエディターで **ツール** → **参照設定** から以下を追加：

```
☑ Microsoft Excel 16.0 Object Library （標準）
☑ Microsoft Office 16.0 Object Library （標準）
☑ Microsoft XML, v6.0
☑ Microsoft Scripting Runtime
```

### 3. プロジェクト構造

```
VBAProject (ichushi-sru-extractor.xlsm)
├─ Microsoft Excel Objects
│  ├─ ThisWorkbook
│  ├─ 操作パネル (Sheet1)
│  ├─ 設定シート (Sheet2)
│  ├─ 検索結果シート (Sheet3)
│  └─ 統計分析シート (Sheet4)
└─ Modules
   ├─ Module_APIConnection
   ├─ Module_XMLParser
   ├─ Module_DataProcessor
   ├─ Module_UI
   └─ Module_Common
```

## 開発手順

### 1. 初期セットアップ

```vba
' ThisWorkbook に追加
Private Sub Workbook_Open()
    Call Module_Common.InitializeSystem
End Sub
```

### 2. デバッグ設定

#### 即座実行ウィンドウの活用
```vba
' デバッグ出力例
Debug.Print "API Endpoint: " & GetSettingValue("SRU_ENDPOINT")
Debug.Print "Current Time: " & Now

' 変数の内容確認
Dim testDict As Dictionary
Set testDict = CreateDictionary()
testDict("key1") = "value1"
Debug.Print "Dict size: " & testDict.Count
```

#### エラーハンドリングのテスト
```vba
Sub TestErrorHandling()
    On Error GoTo ErrorHandler
    
    ' 意図的にエラーを発生
    Err.Raise 1000, "TestProc", "Test error message"
    
    Exit Sub
ErrorHandler:
    Call LogError("TestErrorHandling", "Testing error handling")
End Sub
```

### 3. 単体テスト関数

#### API接続テスト
```vba
Sub TestAPIConnection()
    Dim result As Boolean
    result = Module_APIConnection.TestConnection()
    Debug.Print "API Connection Test: " & IIf(result, "Success", "Failed")
End Sub
```

#### XML解析テスト
```vba
Sub TestXMLParser()
    ' テストXMLファイルを読み込んで解析テスト
    Dim xmlFile As String
    xmlFile = ThisWorkbook.Path & "\examples\test-response.xml"
    
    ' ファイル読み込み処理
    ' 解析処理のテスト
    ' 結果の検証
End Sub
```

## デバッグのベストプラクティス

### 1. ログ出力の活用

```vba
' 各処理の開始・終了をログに記録
Call WriteLog("Starting data processing...", "INFO")
Call WriteLog("Processing completed. Records: " & recordCount, "INFO")

' 重要な変数値をログに記録
Call WriteLog("Search query: " & searchQuery, "DEBUG")
Call WriteLog("API response length: " & Len(xmlResponse), "DEBUG")
```

### 2. 段階的テスト

#### APIレスポンス確認
```vba
Sub TestAPIResponse()
    Dim query As String
    query = "dc.title = ""test"""
    
    Dim response As String
    response = Module_APIConnection.SendSearchRequest(query, 1, 1)
    
    Debug.Print "Response length: " & Len(response)
    Debug.Print "Response preview: " & Left(response, 200)
End Sub
```

#### データ処理テスト
```vba
Sub TestDataProcessing()
    ' 小量のテストデータで処理テスト
    Dim testRecords As Collection
    Set testRecords = CreateTestRecords()
    
    Dim cleanedRecords As Collection
    Set cleanedRecords = Module_DataProcessor.CleanseRecords(testRecords)
    
    Debug.Print "Original: " & testRecords.Count & ", Cleaned: " & cleanedRecords.Count
End Sub
```

### 3. エラー再現・修正

#### 一般的なエラーパターン

**XML解析エラー**
```vba
' 原因: 不正なXML形式
' 対策: XMLの事前検証
If Not Module_XMLParser.ValidateXMLFormat(xmlResponse) Then
    Call WriteLog("Invalid XML format detected", "WARNING")
    Exit Function
End If
```

**メモリ不足エラー**
```vba
' 原因: 大量データ処理
' 対策: 分割処理とメモリ管理
If recordCount > MAX_RECORDS_BATCH Then
    Call ProcessInBatches(records, BATCH_SIZE)
End If
```

**API制限エラー**
```vba
' 原因: リクエスト頻度制限
' 対策: 適切な待機時間
Private Sub WaitForRateLimit()
    Application.Wait Now + TimeSerial(0, 0, 2)  ' 2秒待機
End Sub
```

## パフォーマンス最適化

### 1. 画面更新制御

```vba
Sub OptimizedProcessing()
    ' 画面更新を無効化してパフォーマンス向上
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False
    
    Try:
        ' 処理実行
        Call MainProcessing()
    Finally:
        ' 設定復元
        Application.ScreenUpdating = True
        Application.Calculation = xlCalculationAutomatic
        Application.EnableEvents = True
    End Try
End Sub
```

### 2. メモリ効率

```vba
Sub EfficientDataHandling()
    Dim records As Collection
    Set records = New Collection
    
    ' 処理中に定期的にメモリクリア
    Dim processedCount As Long
    For i = 1 To totalCount
        ' データ処理
        processedCount = processedCount + 1
        
        ' 100件ごとにメモリクリア
        If processedCount Mod 100 = 0 Then
            DoEvents
            Call Module_Common.CleanupMemory()
        End If
    Next i
End Sub
```

## トラブルシューティング

### 1. よくある問題

#### 「オブジェクトが見つかりません」エラー
```vba
' 原因: 参照設定不備またはオブジェクトの不適切な使用
' 対策: 適切な参照設定とエラーハンドリング
Dim xmlDoc As Object
Set xmlDoc = CreateObject("MSXML2.DOMDocument")

If xmlDoc Is Nothing Then
    Call WriteLog("Failed to create XML document object", "ERROR")
    Exit Function
End If
```

#### 「型が一致しません」エラー
```vba
' 原因: 変数型の不一致
' 対策: 適切な型変換と検証
Dim yearValue As Long
If IsNumeric(inputValue) Then
    yearValue = CLng(inputValue)
Else
    Call WriteLog("Invalid year format: " & inputValue, "WARNING")
    yearValue = 0
End If
```

### 2. デバッグ支援機能

#### ブレークポイント活用
```vba
Sub DebuggingWithBreakpoints()
    ' F9でブレークポイント設定
    Dim testVar As String
    testVar = "test value"
    
    ' この行でブレークポイントを設定
    Debug.Print testVar  ' <- ここでF9を押す
    
    ' F5で続行、F8で1行実行
End Sub
```

#### ウォッチウィンドウ
```vba
' 変数をウォッチウィンドウに追加して監視
' VBAエディターで デバッグ → ウォッチウィンドウ
Sub WatchVariables()
    Dim collection As Collection
    Set collection = New Collection
    
    collection.Add "item1"
    collection.Add "item2"
    
    ' collection変数をウォッチに追加して内容を監視
End Sub
```

## コードレビューチェックリスト

### 1. 基本チェック項目

- [ ] すべての関数にエラーハンドリングが実装されている
- [ ] ログ出力が適切に配置されている
- [ ] リソース（ファイル、オブジェクト）が適切に解放されている
- [ ] 変数の初期化が適切に行われている
- [ ] コメントが十分に記載されている

### 2. パフォーマンスチェック

- [ ] ループ内で不要な処理が実行されていない
- [ ] 画面更新制御が適切に実装されている
- [ ] メモリ使用量が考慮されている
- [ ] API呼び出し頻度が制限に準拠している

### 3. セキュリティチェック

- [ ] 入力値の検証が実装されている
- [ ] SQLインジェクション等の脆弱性対策
- [ ] 認証情報の適切な取り扱い
- [ ] エラーメッセージで機密情報が漏洩しない

## デプロイ前チェック

### 1. 機能テスト

```vba
Sub ComprehensiveTest()
    Call WriteLog("=== Comprehensive Testing Started ===", "INFO")
    
    ' 各モジュールのテスト
    Call TestAPIConnection()
    Call TestXMLParser()
    Call TestDataProcessor()
    Call TestUIFunctions()
    
    Call WriteLog("=== Comprehensive Testing Completed ===", "INFO")
End Sub
```

### 2. パフォーマンステスト

```vba
Sub PerformanceTest()
    Dim startTime As Double
    startTime = Timer
    
    ' 大量データでの処理テスト
    Call ProcessLargeDataSet()
    
    Dim elapsedTime As Double
    elapsedTime = Timer - startTime
    
    Call WriteLog("Performance test completed in " & Format(elapsedTime, "0.0") & " seconds", "INFO")
End Sub
```

### 3. エラー処理テスト

```vba
Sub ErrorHandlingTest()
    ' 各種エラー状況での動作確認
    Call TestNetworkError()
    Call TestInvalidXML()
    Call TestMemoryLimits()
End Sub
```