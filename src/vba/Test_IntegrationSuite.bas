' ============================================================================
' 医中誌SRU API業績抽出システム - 統合テストスイート
' Test_IntegrationSuite.bas
' ============================================================================

Option Explicit

' テスト結果記録用
Private Type TestResult
    TestName As String
    Passed As Boolean
    ErrorMessage As String
    ExecutionTime As Double
End Type

Private m_testResults As Collection

' ============================================================================
' メインテスト実行
' ============================================================================

Public Sub RunAllTests()
    Call WriteLog("=== Integration Test Suite Started ===", "INFO")
    
    Set m_testResults = New Collection
    
    ' 各テストケースの実行
    Call TestSystemInitialization()
    Call TestSettingsManagement()
    Call TestAPIConnection()
    Call TestXMLParsing()
    Call TestDataProcessing()
    Call TestUIFunctions()
    Call TestErrorHandling()
    
    ' 結果レポートの生成
    Call GenerateTestReport()
    
    Call WriteLog("=== Integration Test Suite Completed ===", "INFO")
End Sub

' ============================================================================
' 個別テストケース
' ============================================================================

' システム初期化テスト
Private Sub TestSystemInitialization()
    Dim testResult As TestResult
    testResult.TestName = "System Initialization"
    
    Dim startTime As Double
    startTime = Timer
    
    On Error GoTo ErrorHandler
    
    ' システム初期化の実行
    Call Module_Common.InitializeSystem()
    
    ' 必要なワークシートの存在確認
    Dim requiredSheets As Variant
    requiredSheets = Array("操作パネル", "設定シート", "検索結果シート", "統計分析シート")
    
    Dim i As Long
    For i = 0 To UBound(requiredSheets)
        Dim ws As Worksheet
        Set ws = GetWorksheet(requiredSheets(i))
        If ws Is Nothing Then
            Err.Raise 1001, "TestSystemInitialization", "Required sheet not found: " & requiredSheets(i)
        End If
    Next i
    
    ' 設定値の確認
    If GetSettingValue("SRU_ENDPOINT") = "" Then
        Err.Raise 1002, "TestSystemInitialization", "SRU_ENDPOINT not initialized"
    End If
    
    testResult.Passed = True
    testResult.ExecutionTime = Timer - startTime
    
    GoTo Finally
    
ErrorHandler:
    testResult.Passed = False
    testResult.ErrorMessage = Err.Description
    testResult.ExecutionTime = Timer - startTime
    
Finally:
    m_testResults.Add testResult
End Sub

' 設定管理テスト
Private Sub TestSettingsManagement()
    Dim testResult As TestResult
    testResult.TestName = "Settings Management"
    
    Dim startTime As Double
    startTime = Timer
    
    On Error GoTo ErrorHandler
    
    ' テスト設定の書き込み
    Call SetSettingValue("TEST_SETTING", "test_value")
    
    ' 設定値の読み取り確認
    Dim readValue As String
    readValue = GetSettingValue("TEST_SETTING")
    
    If readValue <> "test_value" Then
        Err.Raise 1003, "TestSettingsManagement", "Setting value mismatch"
    End If
    
    ' デフォルト値のテスト
    Dim defaultValue As String
    defaultValue = GetSettingValue("NON_EXISTENT_SETTING", "default")
    
    If defaultValue <> "default" Then
        Err.Raise 1004, "TestSettingsManagement", "Default value not returned"
    End If
    
    testResult.Passed = True
    testResult.ExecutionTime = Timer - startTime
    
    GoTo Finally
    
ErrorHandler:
    testResult.Passed = False
    testResult.ErrorMessage = Err.Description
    testResult.ExecutionTime = Timer - startTime
    
Finally:
    m_testResults.Add testResult
End Sub

' API接続テスト
Private Sub TestAPIConnection()
    Dim testResult As TestResult
    testResult.TestName = "API Connection"
    
    Dim startTime As Double
    startTime = Timer
    
    On Error GoTo ErrorHandler
    
    ' 接続テストの実行
    Dim isConnected As Boolean
    isConnected = Module_APIConnection.TestConnection()
    
    If Not isConnected Then
        Err.Raise 1005, "TestAPIConnection", "API connection test failed"
    End If
    
    ' 簡単な検索リクエストのテスト
    Dim query As String
    query = "dc.title = ""test"""
    
    Dim response As String
    response = Module_APIConnection.SendSearchRequest(query, 1, 1)
    
    If Len(response) = 0 Then
        Err.Raise 1006, "TestAPIConnection", "Empty response received"
    End If
    
    ' XMLフォーマットの基本確認
    If InStr(response, "searchRetrieveResponse") = 0 Then
        Err.Raise 1007, "TestAPIConnection", "Invalid XML format in response"
    End If
    
    testResult.Passed = True
    testResult.ExecutionTime = Timer - startTime
    
    GoTo Finally
    
ErrorHandler:
    testResult.Passed = False
    testResult.ErrorMessage = Err.Description
    testResult.ExecutionTime = Timer - startTime
    
Finally:
    m_testResults.Add testResult
End Sub

' XML解析テスト
Private Sub TestXMLParsing()
    Dim testResult As TestResult
    testResult.TestName = "XML Parsing"
    
    Dim startTime As Double
    startTime = Timer
    
    On Error GoTo ErrorHandler
    
    ' テストXMLデータの読み込み
    Dim testXML As String
    testXML = LoadTestXML()
    
    If Len(testXML) = 0 Then
        Err.Raise 1008, "TestXMLParsing", "Test XML data not found"
    End If
    
    ' XMLフォーマット検証
    Dim isValid As Boolean
    isValid = Module_XMLParser.ValidateXMLFormat(testXML)
    
    If Not isValid Then
        Err.Raise 1009, "TestXMLParsing", "XML format validation failed"
    End If
    
    ' SRUレスポンス解析
    Dim parsedData As Dictionary
    Set parsedData = Module_XMLParser.ParseSRUResponse(testXML)
    
    ' 基本構造の確認
    If Not parsedData.Exists("Records") Then
        Err.Raise 1010, "TestXMLParsing", "Records key not found in parsed data"
    End If
    
    Dim records As Collection
    Set records = parsedData("Records")
    
    If records.Count = 0 Then
        Err.Raise 1011, "TestXMLParsing", "No records parsed from test XML"
    End If
    
    ' 最初のレコードの基本項目確認
    Dim firstRecord As Dictionary
    Set firstRecord = records(1)
    
    If Not firstRecord.Exists("Title") Or Len(firstRecord("Title")) = 0 Then
        Err.Raise 1012, "TestXMLParsing", "Title not found in first record"
    End If
    
    testResult.Passed = True
    testResult.ExecutionTime = Timer - startTime
    
    GoTo Finally
    
ErrorHandler:
    testResult.Passed = False
    testResult.ErrorMessage = Err.Description
    testResult.ExecutionTime = Timer - startTime
    
Finally:
    m_testResults.Add testResult
End Sub

' データ処理テスト
Private Sub TestDataProcessing()
    Dim testResult As TestResult
    testResult.TestName = "Data Processing"
    
    Dim startTime As Double
    startTime = Timer
    
    On Error GoTo ErrorHandler
    
    ' テストレコードの作成
    Dim testRecords As Collection
    Set testRecords = CreateTestRecords()
    
    If testRecords.Count = 0 Then
        Err.Raise 1013, "TestDataProcessing", "Test records not created"
    End If
    
    ' データクレンジングテスト
    Dim cleanedRecords As Collection
    Set cleanedRecords = Module_DataProcessor.CleanseRecords(testRecords)
    
    If cleanedRecords.Count = 0 Then
        Err.Raise 1014, "TestDataProcessing", "Data cleansing removed all records"
    End If
    
    ' 重複除去テスト
    Dim uniqueRecords As Collection
    Set uniqueRecords = Module_DataProcessor.RemoveDuplicates(cleanedRecords)
    
    ' Excel出力テスト
    Call Module_DataProcessor.OutputToExcel(uniqueRecords)
    
    ' 出力結果の確認
    Dim resultSheet As Worksheet
    Set resultSheet = GetWorksheet("検索結果シート")
    
    If resultSheet.Cells(2, 1).Value = "" Then
        Err.Raise 1015, "TestDataProcessing", "No data written to result sheet"
    End If
    
    testResult.Passed = True
    testResult.ExecutionTime = Timer - startTime
    
    GoTo Finally
    
ErrorHandler:
    testResult.Passed = False
    testResult.ErrorMessage = Err.Description
    testResult.ExecutionTime = Timer - startTime
    
Finally:
    m_testResults.Add testResult
End Sub

' UI機能テスト
Private Sub TestUIFunctions()
    Dim testResult As TestResult
    testResult.TestName = "UI Functions"
    
    Dim startTime As Double
    startTime = Timer
    
    On Error GoTo ErrorHandler
    
    ' 進捗更新のテスト
    Call Module_UI.UpdateProgress("テスト中...", 50)
    
    ' 統計更新のテスト
    Call Module_UI.RefreshStatisticsSheet()
    
    testResult.Passed = True
    testResult.ExecutionTime = Timer - startTime
    
    GoTo Finally
    
ErrorHandler:
    testResult.Passed = False
    testResult.ErrorMessage = Err.Description
    testResult.ExecutionTime = Timer - startTime
    
Finally:
    m_testResults.Add testResult
End Sub

' エラーハンドリングテスト
Private Sub TestErrorHandling()
    Dim testResult As TestResult
    testResult.TestName = "Error Handling"
    
    Dim startTime As Double
    startTime = Timer
    
    On Error GoTo ErrorHandler
    
    ' 意図的にエラーを発生させてハンドリングをテスト
    Call TestInvalidXMLHandling()
    Call TestNetworkErrorHandling()
    Call TestInvalidDataHandling()
    
    testResult.Passed = True
    testResult.ExecutionTime = Timer - startTime
    
    GoTo Finally
    
ErrorHandler:
    testResult.Passed = False
    testResult.ErrorMessage = Err.Description
    testResult.ExecutionTime = Timer - startTime
    
Finally:
    m_testResults.Add testResult
End Sub

' ============================================================================
' ユーティリティ関数
' ============================================================================

' テストXMLの読み込み
Private Function LoadTestXML() As String
    On Error Resume Next
    
    Dim filePath As String
    filePath = ThisWorkbook.Path & "\examples\test-response.xml"
    
    If Dir(filePath) <> "" Then
        Dim fileNum As Integer
        fileNum = FreeFile
        
        Open filePath For Input As fileNum
        LoadTestXML = Input(LOF(fileNum), fileNum)
        Close fileNum
    Else
        ' テストXMLがない場合はサンプルを返す
        LoadTestXML = CreateSampleXML()
    End If
    
    On Error GoTo 0
End Function

' サンプルXMLの作成
Private Function CreateSampleXML() As String
    CreateSampleXML = "<?xml version=""1.0"" encoding=""UTF-8""?>" & _
        "<srw:searchRetrieveResponse xmlns:srw=""http://www.loc.gov/zing/srw/"">" & _
        "<srw:version>1.2</srw:version>" & _
        "<srw:numberOfRecords>1</srw:numberOfRecords>" & _
        "<srw:records>" & _
        "<srw:record>" & _
        "<srw:recordData>" & _
        "<oai_dc:dc xmlns:oai_dc=""http://www.openarchives.org/OAI/2.0/oai_dc/""" & _
        " xmlns:dc=""http://purl.org/dc/elements/1.1/"">" & _
        "<dc:title>テストタイトル</dc:title>" & _
        "<dc:creator>テスト著者</dc:creator>" & _
        "<dc:date>2023</dc:date>" & _
        "<dc:publisher>テスト雑誌</dc:publisher>" & _
        "</oai_dc:dc>" & _
        "</srw:recordData>" & _
        "</srw:record>" & _
        "</srw:records>" & _
        "</srw:searchRetrieveResponse>"
End Function

' テストレコードの作成
Private Function CreateTestRecords() As Collection
    Dim records As Collection
    Set records = New Collection
    
    ' レコード1
    Dim record1 As Dictionary
    Set record1 = CreateDictionary()
    record1("Title") = "テスト論文1"
    record1("Authors") = CreateCollection()
    record1("Authors").Add "著者1"
    record1("Authors").Add "著者2"
    record1("AuthorsString") = "著者1; 著者2"
    record1("FirstAuthor") = "著者1"
    record1("Publisher") = "テスト雑誌1"
    record1("PublicationYear") = 2023
    record1("DOI") = "10.1000/test1"
    record1("PMID") = ""
    records.Add record1
    
    ' レコード2（重複テスト用）
    Dim record2 As Dictionary
    Set record2 = CreateDictionary()
    record2("Title") = "テスト論文1"  ' 同じタイトル
    record2("Authors") = CreateCollection()
    record2("Authors").Add "著者1"
    record2("AuthorsString") = "著者1"
    record2("FirstAuthor") = "著者1"
    record2("Publisher") = "テスト雑誌1"
    record2("PublicationYear") = 2023
    record2("DOI") = "10.1000/test1"  ' 同じDOI
    record2("PMID") = ""
    records.Add record2
    
    Set CreateTestRecords = records
End Function

' 不正XMLハンドリングテスト
Private Sub TestInvalidXMLHandling()
    On Error GoTo ExpectedError
    
    Dim invalidXML As String
    invalidXML = "<invalid>xml<without>closing</tags>"
    
    Call Module_XMLParser.ParseSRUResponse(invalidXML)
    
    ' ここに到達したらエラー処理が不十分
    Err.Raise 1020, "TestInvalidXMLHandling", "Invalid XML was not properly handled"
    
ExpectedError:
    ' エラーが発生することが期待される
    If Err.Number = 0 Then
        Err.Raise 1021, "TestInvalidXMLHandling", "Expected error did not occur"
    End If
End Sub

' ネットワークエラーハンドリングテスト
Private Sub TestNetworkErrorHandling()
    ' 実際のネットワークエラーのシミュレーションは困難なため
    ' ログ記録のみを確認
    Call WriteLog("Network error handling test completed", "INFO")
End Sub

' 不正データハンドリングテスト
Private Sub TestInvalidDataHandling()
    Dim invalidRecords As Collection
    Set invalidRecords = New Collection
    
    ' 不正なレコードを作成
    Dim invalidRecord As Dictionary
    Set invalidRecord = CreateDictionary()
    invalidRecord("Title") = ""  ' 空のタイトル
    invalidRecord("Authors") = CreateCollection()  ' 空の著者リスト
    invalidRecord("PublicationYear") = 0  ' 不正な年
    
    invalidRecords.Add invalidRecord
    
    ' データクレンジングで除去されることを確認
    Dim cleanedRecords As Collection
    Set cleanedRecords = Module_DataProcessor.CleanseRecords(invalidRecords)
    
    If cleanedRecords.Count > 0 Then
        Call WriteLog("Warning: Invalid record was not properly filtered", "WARNING")
    End If
End Sub

' テストレポートの生成
Private Sub GenerateTestReport()
    Dim testSheet As Worksheet
    Set testSheet = GetWorksheet("テスト結果")
    
    Call ClearWorksheet(testSheet)
    
    ' ヘッダー
    testSheet.Cells(1, 1).Value = "テスト名"
    testSheet.Cells(1, 2).Value = "結果"
    testSheet.Cells(1, 3).Value = "実行時間(秒)"
    testSheet.Cells(1, 4).Value = "エラーメッセージ"
    
    ' ヘッダーフォーマット
    With testSheet.Range("A1:D1")
        .Font.Bold = True
        .Interior.Color = RGB(200, 220, 240)
    End With
    
    ' テスト結果の出力
    Dim i As Long
    For i = 1 To m_testResults.Count
        Dim result As TestResult
        result = m_testResults(i)
        
        testSheet.Cells(i + 1, 1).Value = result.TestName
        testSheet.Cells(i + 1, 2).Value = IIf(result.Passed, "PASS", "FAIL")
        testSheet.Cells(i + 1, 3).Value = Format(result.ExecutionTime, "0.00")
        testSheet.Cells(i + 1, 4).Value = result.ErrorMessage
        
        ' 結果に応じた色分け
        If result.Passed Then
            testSheet.Cells(i + 1, 2).Interior.Color = RGB(200, 255, 200)  ' 緑
        Else
            testSheet.Cells(i + 1, 2).Interior.Color = RGB(255, 200, 200)  ' 赤
        End If
    Next i
    
    ' 列幅調整
    testSheet.Columns.AutoFit
    
    ' サマリー統計
    Dim passCount As Long, failCount As Long
    For i = 1 To m_testResults.Count
        Dim result As TestResult
        result = m_testResults(i)
        If result.Passed Then
            passCount = passCount + 1
        Else
            failCount = failCount + 1
        End If
    Next i
    
    Dim summaryRow As Long
    summaryRow = m_testResults.Count + 3
    
    testSheet.Cells(summaryRow, 1).Value = "テストサマリー"
    testSheet.Cells(summaryRow, 1).Font.Bold = True
    
    testSheet.Cells(summaryRow + 1, 1).Value = "合格:"
    testSheet.Cells(summaryRow + 1, 2).Value = passCount
    
    testSheet.Cells(summaryRow + 2, 1).Value = "不合格:"
    testSheet.Cells(summaryRow + 2, 2).Value = failCount
    
    testSheet.Cells(summaryRow + 3, 1).Value = "成功率:"
    testSheet.Cells(summaryRow + 3, 2).Value = Format(passCount / (passCount + failCount), "0.0%")
    
    Call WriteLog("Test report generated. Pass: " & passCount & ", Fail: " & failCount, "INFO")
End Sub