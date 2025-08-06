Attribute VB_Name = "Module_APIConnection"
Option Explicit

' ============================================================================
' 医中誌SRU API業績抽出システム
' Module_APIConnection - SRU API通信機能
' ============================================================================

' 定数定義
Private Const DEFAULT_ENDPOINT As String = "https://api.jamas.or.jp/sru"
Private Const DEFAULT_USER_AGENT As String = "IchushiSRUExtractor/1.0"
Private Const DEFAULT_TIMEOUT As Long = 30000    ' 30秒
Private Const DEFAULT_REQUEST_INTERVAL As Long = 1000  ' 1秒

' グローバル変数
Private m_lastRequestTime As Date
Private m_requestCount As Long

' ============================================================================
' 公開関数
' ============================================================================

' SRU API検索リクエストを送信
Public Function SendSearchRequest(query As String, startRecord As Long, maxRecords As Long) As String
    On Error GoTo ErrorHandler
    
    ' リクエスト間隔の制御
    Call WaitForRequestInterval
    
    ' URLの構築
    Dim requestUrl As String
    requestUrl = BuildRequestURL(query, startRecord, maxRecords)
    
    ' HTTPリクエストの送信
    Dim responseXML As String
    responseXML = SendHTTPRequest(requestUrl)
    
    ' リクエストカウンターの更新
    m_requestCount = m_requestCount + 1
    m_lastRequestTime = Now
    
    ' ログ出力
    Call WriteLog("API Request successful. Query: " & Left(query, 50) & "...", "INFO")
    
    SendSearchRequest = responseXML
    Exit Function
    
ErrorHandler:
    Call WriteLog("API Request failed. Error: " & Err.Description & " (Query: " & query & ")", "ERROR")
    Err.Raise Err.Number, "SendSearchRequest", Err.Description
End Function

' サーバー情報を取得（explain操作）
Public Function GetServerInfo() As String
    On Error GoTo ErrorHandler
    
    Call WaitForRequestInterval
    
    Dim requestUrl As String
    requestUrl = GetSettingValue("SRU_ENDPOINT") & "?operation=explain&version=1.2"
    
    GetServerInfo = SendHTTPRequest(requestUrl)
    Exit Function
    
ErrorHandler:
    Call WriteLog("Server info request failed. Error: " & Err.Description, "ERROR")
    Err.Raise Err.Number, "GetServerInfo", Err.Description
End Function

' API接続テスト
Public Function TestConnection() As Boolean
    On Error GoTo ErrorHandler
    
    Call WriteLog("Testing API connection...", "INFO")
    
    ' 簡単な検索クエリでテスト
    Dim testQuery As String
    testQuery = "dc.title = " & Chr(34) & "test" & Chr(34)
    
    Dim response As String
    response = SendSearchRequest(testQuery, 1, 1)
    
    ' レスポンスの基本的な検証
    If InStr(response, "searchRetrieveResponse") > 0 Then
        TestConnection = True
        Call WriteLog("API connection test successful", "INFO")
    Else
        TestConnection = False
        Call WriteLog("API connection test failed - Invalid response", "WARNING")
    End If
    
    Exit Function
    
ErrorHandler:
    TestConnection = False
    Call WriteLog("API connection test failed. Error: " & Err.Description, "ERROR")
End Function

' ============================================================================
' 内部関数
' ============================================================================

' HTTPリクエストを送信
Private Function SendHTTPRequest(url As String) As String
    On Error GoTo ErrorHandler
    
    Dim http As Object
    Set http = CreateObject("MSXML2.XMLHTTP")
    
    ' プロキシ設定の適用
    Call ApplyProxySettings(http)
    
    ' リクエストの送信
    http.Open "GET", url, False
    http.setRequestHeader "User-Agent", DEFAULT_USER_AGENT
    http.setRequestHeader "Accept", "application/xml, text/xml"
    http.setRequestHeader "Accept-Charset", "UTF-8"
    
    ' タイムアウト設定
    http.timeout = GetSettingValue("API_TIMEOUT", DEFAULT_TIMEOUT)
    
    http.send
    
    ' レスポンスの処理
    Select Case http.Status
        Case 200
            SendHTTPRequest = http.responseText
        Case 429
            ' レート制限エラー
            Call WriteLog("Rate limit exceeded (429). Waiting...", "WARNING")
            Application.Wait Now + TimeSerial(0, 0, 5)  ' 5秒待機
            Err.Raise vbObjectError + 429, "SendHTTPRequest", "Rate limit exceeded"
        Case 400
            Err.Raise vbObjectError + 400, "SendHTTPRequest", "Bad Request: " & http.responseText
        Case 404
            Err.Raise vbObjectError + 404, "SendHTTPRequest", "API endpoint not found"
        Case 500 To 599
            Err.Raise vbObjectError + 500, "SendHTTPRequest", "Server error: " & http.Status
        Case Else
            Err.Raise vbObjectError + 999, "SendHTTPRequest", "HTTP Error: " & http.Status
    End Select
    
    Set http = Nothing
    Exit Function
    
ErrorHandler:
    Set http = Nothing
    Err.Raise Err.Number, "SendHTTPRequest", "HTTP Request failed: " & Err.Description
End Function

' リクエストURLを構築
Private Function BuildRequestURL(query As String, startRecord As Long, maxRecords As Long) As String
    Dim baseUrl As String
    baseUrl = GetSettingValue("SRU_ENDPOINT", DEFAULT_ENDPOINT)
    
    Dim params As String
    params = "?operation=searchRetrieve"
    params = params & "&version=1.2"
    params = params & "&query=" & URLEncode(query)
    params = params & "&startRecord=" & CStr(startRecord)
    params = params & "&maximumRecords=" & CStr(maxRecords)
    params = params & "&recordSchema=" & GetSettingValue("RECORD_SCHEMA", "oai_dc")
    params = params & "&recordPacking=xml"
    
    ' ソート設定（オプション）
    Dim sortKeys As String
    sortKeys = GetSettingValue("SORT_KEYS", "")
    If Len(sortKeys) > 0 Then
        params = params & "&sortKeys=" & URLEncode(sortKeys)
    End If
    
    BuildRequestURL = baseUrl & params
End Function

' URL エンコード
Private Function URLEncode(text As String) As String
    Dim i As Integer
    Dim result As String
    
    For i = 1 To Len(text)
        Dim char As String
        char = Mid(text, i, 1)
        
        Select Case Asc(char)
            Case 48 To 57, 65 To 90, 97 To 122, 45, 46, 95, 126
                ' 英数字と一部の記号はそのまま
                result = result & char
            Case 32
                ' スペースは%20に変換
                result = result & "%20"
            Case Else
                ' その他の文字は%エンコード
                result = result & "%" & Right("00" & Hex(Asc(char)), 2)
        End Select
    Next i
    
    URLEncode = result
End Function

' リクエスト間隔の制御
Private Sub WaitForRequestInterval()
    If m_lastRequestTime > 0 Then
        Dim interval As Long
        interval = GetSettingValue("REQUEST_INTERVAL", DEFAULT_REQUEST_INTERVAL)
        
        Dim elapsed As Long
        elapsed = DateDiff("n", m_lastRequestTime, Now) * 60000
        
        If elapsed < interval Then
            Application.Wait Now + TimeSerial(0, 0, (interval - elapsed) / 1000)
        End If
    End If
End Sub

' プロキシ設定の適用
Private Sub ApplyProxySettings(http As Object)
    Dim proxyServer As String
    Dim proxyPort As String
    
    proxyServer = GetSettingValue("PROXY_SERVER", "")
    proxyPort = GetSettingValue("PROXY_PORT", "")
    
    If Len(proxyServer) > 0 And Len(proxyPort) > 0 Then
        http.SetProxy 2, proxyServer & ":" & proxyPort
        
        ' プロキシ認証
        Dim proxyUser As String
        Dim proxyPass As String
        proxyUser = GetSettingValue("PROXY_USER", "")
        proxyPass = GetSettingValue("PROXY_PASS", "")
        
        If Len(proxyUser) > 0 And Len(proxyPass) > 0 Then
            http.SetProxyCredentials proxyUser, proxyPass
        End If
    End If
End Sub

' エラーハンドリングとリトライ機能
Public Function SendRequestWithRetry(query As String, startRecord As Long, maxRecords As Long) As String
    Dim retryCount As Integer
    Dim maxRetries As Integer
    maxRetries = GetSettingValue("MAX_RETRIES", 3)
    
    For retryCount = 1 To maxRetries
        On Error GoTo RetryHandler
        
        SendRequestWithRetry = SendSearchRequest(query, startRecord, maxRecords)
        Exit Function
        
RetryHandler:
        If retryCount < maxRetries Then
            Call WriteLog("Request failed, retrying... (attempt " & retryCount & "/" & maxRetries & ")", "WARNING")
            Application.Wait Now + TimeSerial(0, 0, retryCount * 2)  ' 指数バックオフ
        Else
            Call WriteLog("Request failed after " & maxRetries & " attempts", "ERROR")
            Err.Raise Err.Number, "SendRequestWithRetry", "Maximum retry attempts exceeded: " & Err.Description
        End If
    Next retryCount
End Function

' ============================================================================
' ユーティリティ関数
' ============================================================================

' 統計情報の取得
Public Function GetConnectionStats() As Dictionary
    Dim stats As Dictionary
    Set stats = New Dictionary
    
    stats("RequestCount") = m_requestCount
    stats("LastRequestTime") = m_lastRequestTime
    
    Set GetConnectionStats = stats
End Function

' 接続のリセット
Public Sub ResetConnection()
    m_requestCount = 0
    m_lastRequestTime = 0
    Call WriteLog("Connection statistics reset", "INFO")
End Sub