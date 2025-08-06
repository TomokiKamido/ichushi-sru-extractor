Attribute VB_Name = "Module_APIConnection"
'===============================================================================
' Module_APIConnection
' 医中誌SRU API接続・認証処理モジュール
'===============================================================================

Option Explicit

' API環境設定
Public Const TEST_LOGIN_URL As String = "https://ui-stg1.jamas.or.jp/api/login"
Public Const TEST_SRU_URL As String = "https://ui-stg1.jamas.or.jp/api/sru"
Public Const TEST_LOGOUT_URL As String = "https://ui-stg1.jamas.or.jp/api/logout"

Public Const PROD_LOGIN_URL As String = "https://search.jamas.or.jp/api/login"
Public Const PROD_SRU_URL As String = "https://search.jamas.or.jp/api/sru"
Public Const PROD_LOGOUT_URL As String = "https://search.jamas.or.jp/api/logout"

' セッション管理用変数
Public g_SessionCookie As String
Public g_IsLoggedIn As Boolean
Public g_IsTestEnvironment As Boolean

'===============================================================================
' API認証処理
'===============================================================================
Public Function AuthenticateAPI(userId As String, password As String, useTestEnv As Boolean) As Boolean
    On Error GoTo ErrorHandler
    
    Dim http As Object
    Dim loginUrl As String
    Dim postData As String
    Dim response As String
    
    ' 環境設定
    g_IsTestEnvironment = useTestEnv
    If useTestEnv Then
        loginUrl = TEST_LOGIN_URL
    Else
        loginUrl = PROD_LOGIN_URL
    End If
    
    ' HTTPオブジェクト作成
    Set http = CreateObject("MSXML2.XMLHTTP.6.0")
    
    ' ログインデータ準備
    postData = "userid=" & userId & "&password=" & password
    
    ' HTTP POST リクエスト送信
    http.Open "POST", loginUrl, False
    http.setRequestHeader "Content-Type", "application/x-www-form-urlencoded"
    http.setRequestHeader "User-Agent", "Excel VBA Ichushi Extractor 1.0"
    http.send postData
    
    ' レスポンス確認
    If http.Status = 200 Then
        ' セッションCookie取得
        Dim headers As String
        headers = http.getAllResponseHeaders
        g_SessionCookie = ExtractSessionCookie(headers)
        
        If g_SessionCookie <> "" Then
            g_IsLoggedIn = True
            AuthenticateAPI = True
            LogMessage "認証成功: セッション確立"
        Else
            AuthenticateAPI = False
            LogMessage "認証失敗: セッションCookie取得失敗"
        End If
    Else
        AuthenticateAPI = False
        LogMessage "認証失敗: HTTP Status " & http.Status & " - " & http.StatusText
    End If
    
    Set http = Nothing
    Exit Function
    
ErrorHandler:
    AuthenticateAPI = False
    LogMessage "認証エラー: " & Err.Description
    Set http = Nothing
End Function

'===============================================================================
' SRU検索実行
'===============================================================================
Public Function ExecuteSRUSearch(query As String, startRecord As Long, maxRecords As Long) As String
    On Error GoTo ErrorHandler
    
    If Not g_IsLoggedIn Then
        LogMessage "エラー: 未認証状態です"
        ExecuteSRUSearch = ""
        Exit Function
    End If
    
    Dim http As Object
    Dim sruUrl As String
    Dim requestXML As String
    Dim response As String
    
    ' URL設定
    If g_IsTestEnvironment Then
        sruUrl = TEST_SRU_URL
    Else
        sruUrl = PROD_SRU_URL
    End If
    
    ' SRU検索リクエストXML構築
    requestXML = BuildSRURequest(query, startRecord, maxRecords)
    
    ' HTTPオブジェクト作成
    Set http = CreateObject("MSXML2.XMLHTTP.6.0")
    
    ' HTTP POST リクエスト送信
    http.Open "POST", sruUrl, False
    http.setRequestHeader "Content-Type", "application/xml; charset=utf-8"
    http.setRequestHeader "Cookie", g_SessionCookie
    http.setRequestHeader "User-Agent", "Excel VBA Ichushi Extractor 1.0"
    http.send requestXML
    
    ' レスポンス確認
    If http.Status = 200 Then
        ExecuteSRUSearch = http.responseText
        LogMessage "SRU検索成功: " & Len(http.responseText) & " 文字のレスポンス取得"
    Else
        ExecuteSRUSearch = ""
        LogMessage "SRU検索失敗: HTTP Status " & http.Status & " - " & http.StatusText
    End If
    
    Set http = Nothing
    Exit Function
    
ErrorHandler:
    ExecuteSRUSearch = ""
    LogMessage "SRU検索エラー: " & Err.Description
    Set http = Nothing
End Function

'===============================================================================
' ログアウト処理
'===============================================================================
Public Function LogoutAPI() As Boolean
    On Error GoTo ErrorHandler
    
    If Not g_IsLoggedIn Then
        LogoutAPI = True
        Exit Function
    End If
    
    Dim http As Object
    Dim logoutUrl As String
    
    ' URL設定
    If g_IsTestEnvironment Then
        logoutUrl = TEST_LOGOUT_URL
    Else
        logoutUrl = PROD_LOGOUT_URL
    End If
    
    ' HTTPオブジェクト作成
    Set http = CreateObject("MSXML2.XMLHTTP.6.0")
    
    ' HTTP POST リクエスト送信
    http.Open "POST", logoutUrl, False
    http.setRequestHeader "Cookie", g_SessionCookie
    http.setRequestHeader "User-Agent", "Excel VBA Ichushi Extractor 1.0"
    http.send ""
    
    ' セッション情報クリア
    g_SessionCookie = ""
    g_IsLoggedIn = False
    
    If http.Status = 200 Then
        LogoutAPI = True
        LogMessage "ログアウト成功"
    Else
        LogoutAPI = False
        LogMessage "ログアウト失敗: HTTP Status " & http.Status
    End If
    
    Set http = Nothing
    Exit Function
    
ErrorHandler:
    LogoutAPI = False
    LogMessage "ログアウトエラー: " & Err.Description
    Set http = Nothing
End Function

'===============================================================================
' SRU検索リクエストXML構築
'===============================================================================
Private Function BuildSRURequest(query As String, startRecord As Long, maxRecords As Long) As String
    Dim xml As String
    
    xml = "<?xml version=""1.0"" encoding=""UTF-8""?>" & vbCrLf
    xml = xml & "<searchRetrieveRequest>" & vbCrLf
    xml = xml & "  <version>1.2</version>" & vbCrLf
    xml = xml & "  <query>" & EscapeXML(query) & "</query>" & vbCrLf
    xml = xml & "  <startRecord>" & CStr(startRecord) & "</startRecord>" & vbCrLf
    xml = xml & "  <maximumRecords>" & CStr(maxRecords) & "</maximumRecords>" & vbCrLf
    xml = xml & "  <recordSchema>prism2.1</recordSchema>" & vbCrLf
    xml = xml & "</searchRetrieveRequest>"
    
    BuildSRURequest = xml
End Function

'===============================================================================
' セッションCookie抽出
'===============================================================================
Private Function ExtractSessionCookie(headers As String) As String
    Dim lines() As String
    Dim i As Long
    Dim line As String
    Dim cookieStart As Long
    Dim cookieEnd As Long
    
    lines = Split(headers, vbCrLf)
    
    For i = 0 To UBound(lines)
        line = lines(i)
        If InStr(1, line, "Set-Cookie:", vbTextCompare) > 0 Then
            If InStr(1, line, "JamasSecInfo=", vbTextCompare) > 0 Then
                cookieStart = InStr(line, "JamasSecInfo=")
                cookieEnd = InStr(cookieStart, line, ";")
                If cookieEnd = 0 Then cookieEnd = Len(line) + 1
                
                ExtractSessionCookie = Mid(line, cookieStart, cookieEnd - cookieStart)
                Exit Function
            End If
        End If
    Next i
    
    ExtractSessionCookie = ""
End Function

'===============================================================================
' XML文字列エスケープ
'===============================================================================
Private Function EscapeXML(text As String) As String
    Dim result As String
    result = text
    result = Replace(result, "&", "&amp;")
    result = Replace(result, "<", "&lt;")
    result = Replace(result, ">", "&gt;")
    result = Replace(result, """", "&quot;")
    result = Replace(result, "'", "&apos;")
    EscapeXML = result
End Function

'===============================================================================
' ログ出力
'===============================================================================
Private Sub LogMessage(message As String)
    Dim ws As Worksheet
    Dim lastRow As Long
    
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("操作パネル")
    If Not ws Is Nothing Then
        lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row + 1
        If lastRow > 100 Then lastRow = 10 ' ログ行数制限
        
        ws.Cells(lastRow, 1).Value = Format(Now, "yyyy/mm/dd hh:nn:ss")
        ws.Cells(lastRow, 2).Value = message
    End If
    On Error GoTo 0
    
    Debug.Print Format(Now, "yyyy/mm/dd hh:nn:ss") & " - " & message
End Sub