Attribute VB_Name = "Module_Common"
Option Explicit

' ============================================================================
' 医中誌SRU API業績抽出システム
' Module_Common - 共通ユーティリティ関数
' ============================================================================

' システム情報
Public Const SYSTEM_NAME As String = "医中誌SRU API業績抽出システム"
Public Const SYSTEM_VERSION As String = "1.0.0"

' ============================================================================
' ワークシート管理
' ============================================================================

' 指定されたワークシートを取得（存在しない場合は作成）
Public Function GetWorksheet(sheetName As String) As Worksheet
    Dim ws As Worksheet
    
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(sheetName)
    On Error GoTo 0
    
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Sheets.Add
        ws.Name = sheetName
        Call WriteLog("Created new worksheet: " & sheetName, "INFO")
    End If
    
    Set GetWorksheet = ws
End Function

' ワークシートのクリア
Public Sub ClearWorksheet(ws As Worksheet)
    On Error Resume Next
    
    ws.Cells.Clear
    ws.Cells.ClearFormats
    ws.Cells.ClearComments
    
    ' オートフィルターの削除
    If ws.AutoFilterMode Then
        ws.AutoFilterMode = False
    End If
    
    On Error GoTo 0
End Sub

' ============================================================================
' 設定管理
' ============================================================================

' 設定値の取得
Public Function GetSettingValue(key As String, Optional defaultValue As Variant = "") As Variant
    On Error GoTo UseDefault
    
    Dim settingsSheet As Worksheet
    Set settingsSheet = GetWorksheet("設定シート")
    
    ' 設定テーブルから値を検索
    Dim lastRow As Long
    lastRow = settingsSheet.Cells(Rows.Count, 1).End(xlUp).Row
    
    Dim i As Long
    For i = 2 To lastRow  ' ヘッダー行をスキップ
        If UCase(Trim(settingsSheet.Cells(i, 1).Value)) = UCase(Trim(key)) Then
            GetSettingValue = settingsSheet.Cells(i, 2).Value
            Exit Function
        End If
    Next i
    
UseDefault:
    GetSettingValue = defaultValue
End Function

' 設定値の保存
Public Sub SetSettingValue(key As String, value As Variant)
    On Error GoTo ErrorHandler
    
    Dim settingsSheet As Worksheet
    Set settingsSheet = GetWorksheet("設定シート")
    
    ' 既存の設定を検索
    Dim lastRow As Long
    lastRow = settingsSheet.Cells(Rows.Count, 1).End(xlUp).Row
    
    Dim i As Long
    For i = 2 To lastRow
        If UCase(Trim(settingsSheet.Cells(i, 1).Value)) = UCase(Trim(key)) Then
            settingsSheet.Cells(i, 2).Value = value
            Call WriteLog("Updated setting: " & key & " = " & value, "INFO")
            Exit Sub
        End If
    Next i
    
    ' 新しい設定を追加
    Dim newRow As Long
    newRow = lastRow + 1
    settingsSheet.Cells(newRow, 1).Value = key
    settingsSheet.Cells(newRow, 2).Value = value
    
    Call WriteLog("Added new setting: " & key & " = " & value, "INFO")
    Exit Sub
    
ErrorHandler:
    Call WriteLog("Error setting value: " & key & " - " & Err.Description, "ERROR")
End Sub

' デフォルト設定の初期化
Public Sub InitializeDefaultSettings()
    On Error GoTo ErrorHandler
    
    Dim settingsSheet As Worksheet
    Set settingsSheet = GetWorksheet("設定シート")
    
    Call ClearWorksheet(settingsSheet)
    
    ' ヘッダー行
    settingsSheet.Cells(1, 1).Value = "設定項目"
    settingsSheet.Cells(1, 2).Value = "設定値"
    settingsSheet.Cells(1, 3).Value = "説明"
    
    ' デフォルト設定値
    Dim settings As Variant
    settings = Array( _
        Array("SRU_ENDPOINT", "https://api.jamas.or.jp/sru", "SRU APIエンドポイントURL"), _
        Array("RECORD_SCHEMA", "oai_dc", "レコードスキーマ"), _
        Array("MAX_RECORDS_PER_REQUEST", 50, "1リクエストあたりの最大取得件数"), _
        Array("MAX_TOTAL_RECORDS", 1000, "総最大取得件数"), _
        Array("REQUEST_INTERVAL", 1000, "リクエスト間隔（ミリ秒）"), _
        Array("API_TIMEOUT", 30000, "APIタイムアウト（ミリ秒）"), _
        Array("MAX_RETRIES", 3, "最大リトライ回数"), _
        Array("DUPLICATE_RULE", "DOI+Title", "重複除去ルール"), _
        Array("LOG_LEVEL", "INFO", "ログレベル"), _
        Array("PROXY_SERVER", "", "プロキシサーバー"), _
        Array("PROXY_PORT", "", "プロキシポート"), _
        Array("PROXY_USER", "", "プロキシユーザー"), _
        Array("PROXY_PASS", "", "プロキシパスワード") _
    )
    
    Dim i As Long
    For i = 0 To UBound(settings)
        settingsSheet.Cells(i + 2, 1).Value = settings(i)(0)
        settingsSheet.Cells(i + 2, 2).Value = settings(i)(1)
        settingsSheet.Cells(i + 2, 3).Value = settings(i)(2)
    Next i
    
    ' フォーマット設定
    With settingsSheet
        .Columns("A:C").AutoFit
        .Range("A1:C1").Font.Bold = True
        .Range("A1:C1").Interior.Color = RGB(200, 220, 240)
        .Range("A1:C" & (UBound(settings) + 2)).Borders.LineStyle = xlContinuous
    End With
    
    Call WriteLog("Default settings initialized", "INFO")
    Exit Sub
    
ErrorHandler:
    Call WriteLog("Error initializing default settings: " & Err.Description, "ERROR")
End Sub

' ============================================================================
' ログ管理
' ============================================================================

' ログメッセージの出力
Public Sub WriteLog(message As String, Optional level As String = "INFO")
    On Error Resume Next
    
    ' コンソール出力（即座実行ウィンドウ）
    Debug.Print Format(Now, "yyyy-mm-dd hh:mm:ss") & " [" & level & "] " & message
    
    ' ファイル出力
    Call WriteLogToFile(message, level)
    
    On Error GoTo 0
End Sub

' ログファイルへの出力
Private Sub WriteLogToFile(message As String, level As String)
    On Error Resume Next
    
    Dim logLevel As String
    logLevel = GetSettingValue("LOG_LEVEL", "INFO")
    
    ' ログレベルチェック
    If Not ShouldLog(level, logLevel) Then Exit Sub
    
    Dim logDir As String
    logDir = "C:\temp"
    
    ' ディレクトリの作成
    If Dir(logDir, vbDirectory) = "" Then
        MkDir logDir
    End If
    
    Dim logFile As String
    Select Case level
        Case "ERROR"
            logFile = logDir & "\ichushi_error.log"
        Case Else
            logFile = logDir & "\ichushi_process.log"
    End Select
    
    Dim fileNum As Integer
    fileNum = FreeFile
    
    Open logFile For Append As fileNum
    Print #fileNum, Format(Now, "yyyy-mm-dd hh:mm:ss.fff") & " [" & level & "] " & message
    Close fileNum
    
    On Error GoTo 0
End Sub

' ログレベルの判定
Private Function ShouldLog(messageLevel As String, systemLevel As String) As Boolean
    Dim messageLevelNum As Integer
    Dim systemLevelNum As Integer
    
    messageLevelNum = GetLogLevelNumber(messageLevel)
    systemLevelNum = GetLogLevelNumber(systemLevel)
    
    ShouldLog = (messageLevelNum >= systemLevelNum)
End Function

' ログレベル番号の取得
Private Function GetLogLevelNumber(level As String) As Integer
    Select Case UCase(level)
        Case "DEBUG": GetLogLevelNumber = 1
        Case "INFO": GetLogLevelNumber = 2
        Case "WARNING", "WARN": GetLogLevelNumber = 3
        Case "ERROR": GetLogLevelNumber = 4
        Case "FATAL": GetLogLevelNumber = 5
        Case Else: GetLogLevelNumber = 2  ' デフォルトはINFO
    End Select
End Function

' ============================================================================
' データ型ユーティリティ
' ============================================================================

' Dictionary型の作成（後方互換性のため）
Public Function CreateDictionary() As Dictionary
    Set CreateDictionary = New Dictionary
End Function

' Collection型の作成
Public Function CreateCollection() As Collection
    Set CreateCollection = New Collection
End Function

' 安全な文字列取得
Public Function SafeString(value As Variant) As String
    If IsNull(value) Then
        SafeString = ""
    ElseIf IsEmpty(value) Then
        SafeString = ""
    Else
        SafeString = CStr(value)
    End If
End Function

' 安全な数値取得
Public Function SafeLong(value As Variant, Optional defaultValue As Long = 0) As Long
    On Error GoTo UseDefault
    
    If IsNumeric(value) Then
        SafeLong = CLng(value)
    Else
        SafeLong = defaultValue
    End If
    
    Exit Function
    
UseDefault:
    SafeLong = defaultValue
End Function

' ============================================================================
' 文字列処理ユーティリティ
' ============================================================================

' 文字列の安全な比較（大文字小文字無視）
Public Function SafeCompare(str1 As Variant, str2 As Variant) As Boolean
    SafeCompare = (UCase(Trim(SafeString(str1))) = UCase(Trim(SafeString(str2))))
End Function

' 複数の置換処理
Public Function MultiReplace(text As String, ParamArray replacements() As Variant) As String
    Dim result As String
    result = text
    
    Dim i As Long
    For i = 0 To UBound(replacements) Step 2
        If i + 1 <= UBound(replacements) Then
            result = Replace(result, CStr(replacements(i)), CStr(replacements(i + 1)))
        End If
    Next i
    
    MultiReplace = result
End Function

' 文字列の切り詰め
Public Function TruncateString(text As String, maxLength As Long, Optional appendEllipsis As Boolean = True) As String
    If Len(text) <= maxLength Then
        TruncateString = text
    Else
        If appendEllipsis And maxLength > 3 Then
            TruncateString = Left(text, maxLength - 3) & "..."
        Else
            TruncateString = Left(text, maxLength)
        End If
    End If
End Function

' ============================================================================
' 日付・時刻ユーティリティ
' ============================================================================

' 実行時間の測定開始
Public Function StartTimer() As Double
    StartTimer = Timer
End Function

' 実行時間の測定終了
Public Function EndTimer(startTime As Double) As String
    Dim elapsedTime As Double
    elapsedTime = Timer - startTime
    
    If elapsedTime < 60 Then
        EndTimer = Format(elapsedTime, "0.0") & "秒"
    ElseIf elapsedTime < 3600 Then
        EndTimer = Format(elapsedTime \ 60, "0") & "分" & Format(elapsedTime Mod 60, "0") & "秒"
    Else
        Dim hours As Long, minutes As Long, seconds As Long
        hours = elapsedTime \ 3600
        minutes = (elapsedTime Mod 3600) \ 60
        seconds = elapsedTime Mod 60
        EndTimer = hours & "時間" & minutes & "分" & seconds & "秒"
    End If
End Function

' ============================================================================
' エラーハンドリング
' ============================================================================

' エラー情報の取得
Public Function GetErrorInfo() As String
    GetErrorInfo = "Error " & Err.Number & ": " & Err.Description & " (Source: " & Err.Source & ")"
End Function

' エラーの詳細ログ出力
Public Sub LogError(procedureName As String, Optional additionalInfo As String = "")
    Dim errorMsg As String
    errorMsg = "Error in " & procedureName & ": " & GetErrorInfo()
    
    If Len(additionalInfo) > 0 Then
        errorMsg = errorMsg & " | Additional Info: " & additionalInfo
    End If
    
    Call WriteLog(errorMsg, "ERROR")
End Sub

' ============================================================================
' システム情報
' ============================================================================

' システムバージョン情報の取得
Public Function GetSystemInfo() As Dictionary
    Dim info As Dictionary
    Set info = CreateDictionary()
    
    info("SystemName") = SYSTEM_NAME
    info("SystemVersion") = SYSTEM_VERSION
    info("ExcelVersion") = Application.Version
    info("OSVersion") = Environ("OS")
    info("ComputerName") = Environ("COMPUTERNAME")
    info("UserName") = Environ("USERNAME")
    info("CurrentDate") = Format(Now, "yyyy-mm-dd hh:mm:ss")
    
    Set GetSystemInfo = info
End Function

' システム情報をログに出力
Public Sub LogSystemInfo()
    Dim info As Dictionary
    Set info = GetSystemInfo()
    
    Dim keys As Variant
    keys = info.Keys
    
    Call WriteLog("=== System Information ===", "INFO")
    
    Dim i As Long
    For i = 0 To UBound(keys)
        Call WriteLog(keys(i) & ": " & info(keys(i)), "INFO")
    Next i
    
    Call WriteLog("=== End System Information ===", "INFO")
End Sub

' ============================================================================
' メモリ管理
' ============================================================================

' メモリ使用量の確認（概算）
Public Sub CheckMemoryUsage(Optional logOutput As Boolean = True)
    On Error Resume Next
    
    ' Excelのメモリ使用量の概算チェック
    Dim memoryInfo As String
    memoryInfo = "Memory check - Active workbooks: " & Application.Workbooks.Count
    
    If logOutput Then
        Call WriteLog(memoryInfo, "INFO")
    End If
    
    On Error GoTo 0
End Sub

' ガベージコレクション（VBAには明示的なGCはないが、参照のクリア）
Public Sub CleanupMemory()
    On Error Resume Next
    
    ' 不要な参照をクリア
    Application.CutCopyMode = False
    Application.Calculation = xlCalculationAutomatic
    
    ' ステータスバーのクリア
    Application.StatusBar = False
    
    Call WriteLog("Memory cleanup performed", "INFO")
    
    On Error GoTo 0
End Sub

' ============================================================================
' 初期化処理
' ============================================================================

' システム全体の初期化
Public Sub InitializeSystem()
    On Error GoTo ErrorHandler
    
    Call WriteLog("=== System Initialization Started ===", "INFO")
    Call LogSystemInfo()
    
    ' デフォルト設定の確認・初期化
    If GetSettingValue("SRU_ENDPOINT") = "" Then
        Call InitializeDefaultSettings()
        Call WriteLog("Default settings initialized", "INFO")
    End If
    
    ' ワークシートの初期化
    Call InitializeWorksheets()
    
    Call WriteLog("=== System Initialization Completed ===", "INFO")
    Exit Sub
    
ErrorHandler:
    Call LogError("InitializeSystem")
    MsgBox "システムの初期化中にエラーが発生しました。" & vbCrLf & GetErrorInfo(), vbCritical, "初期化エラー"
End Sub

' ワークシートの初期化
Private Sub InitializeWorksheets()
    ' 必要なワークシートの存在確認・作成
    Call GetWorksheet("操作パネル")
    Call GetWorksheet("設定シート")
    Call GetWorksheet("検索結果シート")
    Call GetWorksheet("統計分析シート")
    
    Call WriteLog("Worksheets initialized", "INFO")
End Sub