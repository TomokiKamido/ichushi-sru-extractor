Attribute VB_Name = "Module_XMLParser"
'===============================================================================
' Module_XMLParser
' XML(PRISM2.1)レスポンス解析モジュール
'===============================================================================

Option Explicit

' 論文データ構造体
Public Type PaperRecord
    Title As String
    Authors As String
    Journal As String
    PublicationYear As String
    Volume As String
    Issue As String
    Pages As String
    DOI As String
    PMID As String
    Abstract As String
    Keywords As String
    Affiliation As String
    RecordID As String
End Type

'===============================================================================
' SRUレスポンス解析メイン関数
'===============================================================================
Public Function ParseSRUResponse(xmlResponse As String) As PaperRecord()
    On Error GoTo ErrorHandler
    
    Dim xmlDoc As Object
    Dim recordNodes As Object
    Dim papers() As PaperRecord
    Dim paperCount As Long
    Dim i As Long
    
    ' XMLDocument作成
    Set xmlDoc = CreateObject("MSXML2.DOMDocument.6.0")
    xmlDoc.async = False
    xmlDoc.validateOnParse = False
    
    ' XML読み込み
    If Not xmlDoc.loadXML(xmlResponse) Then
        LogMessage "XMLパースエラー: " & xmlDoc.parseError.reason
        ParseSRUResponse = papers
        Exit Function
    End If
    
    ' 名前空間設定
    xmlDoc.setProperty "SelectionNamespaces", _
        "xmlns:srw=""http://www.loc.gov/zing/srw/"" " & _
        "xmlns:prism=""http://prismstandard.org/namespaces/1.2/basic/""" & _
        "xmlns:dc=""http://purl.org/dc/elements/1.1/"""
    
    ' レコードノード取得
    Set recordNodes = xmlDoc.selectNodes("//srw:record")
    paperCount = recordNodes.Length
    
    If paperCount = 0 Then
        LogMessage "検索結果なし"
        ParseSRUResponse = papers
        Exit Function
    End If
    
    ' 配列初期化
    ReDim papers(0 To paperCount - 1)
    
    ' 各レコードを解析
    For i = 0 To paperCount - 1
        papers(i) = ParseSingleRecord(recordNodes.Item(i))
        LogMessage "レコード解析完了: " & (i + 1) & "/" & paperCount
    Next i
    
    ParseSRUResponse = papers
    LogMessage "XMLレスポンス解析完了: " & paperCount & "件"
    
    Set xmlDoc = Nothing
    Set recordNodes = Nothing
    Exit Function
    
ErrorHandler:
    LogMessage "XMLパースエラー: " & Err.Description
    ParseSRUResponse = papers
    Set xmlDoc = Nothing
    Set recordNodes = Nothing
End Function

'===============================================================================
' 単一レコード解析
'===============================================================================
Private Function ParseSingleRecord(recordNode As Object) As PaperRecord
    On Error GoTo ErrorHandler
    
    Dim paper As PaperRecord
    Dim dataNode As Object
    Dim metadataNode As Object
    
    ' レコードデータ部分取得
    Set dataNode = recordNode.selectSingleNode(".//srw:recordData")
    If dataNode Is Nothing Then
        ParseSingleRecord = paper
        Exit Function
    End If
    
    ' メタデータノード取得
    Set metadataNode = dataNode.firstChild
    If metadataNode Is Nothing Then
        ParseSingleRecord = paper
        Exit Function
    End If
    
    ' 各フィールド解析
    With paper
        .Title = GetElementText(metadataNode, "dc:title")
        .Authors = GetElementText(metadataNode, "dc:creator")
        .Journal = GetElementText(metadataNode, "prism:publicationName")
        .PublicationYear = GetElementText(metadataNode, "prism:publicationDate")
        .Volume = GetElementText(metadataNode, "prism:volume")
        .Issue = GetElementText(metadataNode, "prism:number")
        .Pages = GetElementText(metadataNode, "prism:startingPage") & GetEndingPage(metadataNode)
        .DOI = GetElementText(metadataNode, "prism:doi")
        .PMID = GetElementText(metadataNode, "dc:identifier")
        .Abstract = GetElementText(metadataNode, "dc:description")
        .Keywords = GetElementText(metadataNode, "dc:subject")
        .Affiliation = GetElementText(metadataNode, "dc:contributor")
        .RecordID = GetElementText(recordNode, ".//srw:recordIdentifier")
    End With
    
    ' データクリーンアップ
    CleanupPaperData paper
    
    ParseSingleRecord = paper
    Exit Function
    
ErrorHandler:
    LogMessage "レコード解析エラー: " & Err.Description
    ParseSingleRecord = paper
End Function

'===============================================================================
' 要素テキスト取得
'===============================================================================
Private Function GetElementText(parentNode As Object, xpath As String) As String
    On Error GoTo ErrorHandler
    
    Dim node As Object
    Dim nodes As Object
    Dim result As String
    Dim i As Long
    
    ' 複数の要素が存在する可能性を考慮
    Set nodes = parentNode.selectNodes(".//" & xpath)
    
    If nodes.Length > 0 Then
        For i = 0 To nodes.Length - 1
            If i > 0 Then result = result & "; "
            result = result & Trim(nodes.Item(i).Text)
        Next i
    End If
    
    GetElementText = result
    Exit Function
    
ErrorHandler:
    GetElementText = ""
End Function

'===============================================================================
' 終了ページ取得（開始ページと組み合わせ）
'===============================================================================
Private Function GetEndingPage(metadataNode As Object) As String
    On Error GoTo ErrorHandler
    
    Dim endPage As String
    endPage = GetElementText(metadataNode, "prism:endingPage")
    
    If endPage <> "" Then
        GetEndingPage = "-" & endPage
    Else
        GetEndingPage = ""
    End If
    
    Exit Function
    
ErrorHandler:
    GetEndingPage = ""
End Function

'===============================================================================
' 論文データクリーンアップ
'===============================================================================
Private Sub CleanupPaperData(ByRef paper As PaperRecord)
    On Error Resume Next
    
    With paper
        ' 年度情報抽出（YYYY形式）
        .PublicationYear = ExtractYear(.PublicationYear)
        
        ' DOI正規化
        .DOI = NormalizeDOI(.DOI)
        
        ' PMID抽出
        .PMID = ExtractPMID(.PMID)
        
        ' 著者名整理
        .Authors = CleanupAuthors(.Authors)
        
        ' 所属機関情報整理
        .Affiliation = CleanupAffiliation(.Affiliation)
        
        ' 特殊文字除去
        .Title = CleanupText(.Title)
        .Abstract = CleanupText(.Abstract)
        .Keywords = CleanupText(.Keywords)
    End With
End Sub

'===============================================================================
' 年度抽出
'===============================================================================
Private Function ExtractYear(dateStr As String) As String
    On Error GoTo ErrorHandler
    
    Dim regex As Object
    Dim matches As Object
    
    Set regex = CreateObject("VBScript.RegExp")
    regex.Pattern = "\b(19|20)\d{2}\b"
    regex.Global = False
    
    Set matches = regex.Execute(dateStr)
    
    If matches.Count > 0 Then
        ExtractYear = matches.Item(0).Value
    Else
        ExtractYear = ""
    End If
    
    Exit Function
    
ErrorHandler:
    ExtractYear = ""
End Function

'===============================================================================
' DOI正規化
'===============================================================================
Private Function NormalizeDOI(doiStr As String) As String
    On Error GoTo ErrorHandler
    
    Dim cleanDOI As String
    cleanDOI = Trim(doiStr)
    
    ' DOI形式チェック
    If InStr(cleanDOI, "10.") > 0 Then
        Dim doiStart As Long
        doiStart = InStr(cleanDOI, "10.")
        cleanDOI = Mid(cleanDOI, doiStart)
        
        ' 不要な文字除去
        cleanDOI = Split(cleanDOI, " ")(0)
        cleanDOI = Split(cleanDOI, ",")(0)
        cleanDOI = Split(cleanDOI, ";")(0)
    End If
    
    NormalizeDOI = cleanDOI
    Exit Function
    
ErrorHandler:
    NormalizeDOI = doiStr
End Function

'===============================================================================
' PMID抽出
'===============================================================================
Private Function ExtractPMID(identifierStr As String) As String
    On Error GoTo ErrorHandler
    
    Dim regex As Object
    Dim matches As Object
    
    Set regex = CreateObject("VBScript.RegExp")
    regex.Pattern = "\bPMID:?\s*(\d+)\b"
    regex.Global = False
    regex.IgnoreCase = True
    
    Set matches = regex.Execute(identifierStr)
    
    If matches.Count > 0 Then
        ExtractPMID = matches.Item(0).SubMatches(0)
    Else
        ExtractPMID = ""
    End If
    
    Exit Function
    
ErrorHandler:
    ExtractPMID = ""
End Function

'===============================================================================
' 著者名整理
'===============================================================================
Private Function CleanupAuthors(authorStr As String) As String
    On Error GoTo ErrorHandler
    
    Dim cleanStr As String
    cleanStr = Trim(authorStr)
    
    ' セミコロン区切りをカンマ区切りに統一
    cleanStr = Replace(cleanStr, "; ", ", ")
    cleanStr = Replace(cleanStr, ";", ", ")
    
    ' 連続カンマ除去
    Do While InStr(cleanStr, ", ,") > 0
        cleanStr = Replace(cleanStr, ", ,", ", ")
    Loop
    
    CleanupAuthors = cleanStr
    Exit Function
    
ErrorHandler:
    CleanupAuthors = authorStr
End Function

'===============================================================================
' 所属機関情報整理
'===============================================================================
Private Function CleanupAffiliation(affiliationStr As String) As String
    On Error GoTo ErrorHandler
    
    Dim cleanStr As String
    cleanStr = Trim(affiliationStr)
    
    ' 大阪公立大学関連情報抽出
    If InStr(1, cleanStr, "大阪公立大学", vbTextCompare) > 0 Or _
       InStr(1, cleanStr, "Osaka Metropolitan University", vbTextCompare) > 0 Then
        ' 関連部門情報保持
        CleanupAffiliation = cleanStr
    Else
        CleanupAffiliation = cleanStr
    End If
    
    Exit Function
    
ErrorHandler:
    CleanupAffiliation = affiliationStr
End Function

'===============================================================================
' テキストクリーンアップ
'===============================================================================
Private Function CleanupText(text As String) As String
    On Error GoTo ErrorHandler
    
    Dim cleanStr As String
    cleanStr = Trim(text)
    
    ' 改行文字を空白に変換
    cleanStr = Replace(cleanStr, vbCrLf, " ")
    cleanStr = Replace(cleanStr, vbCr, " ")
    cleanStr = Replace(cleanStr, vbLf, " ")
    
    ' 連続空白除去
    Do While InStr(cleanStr, "  ") > 0
        cleanStr = Replace(cleanStr, "  ", " ")
    Loop
    
    CleanupText = cleanStr
    Exit Function
    
ErrorHandler:
    CleanupText = text
End Function

'===============================================================================
' 検索結果件数取得
'===============================================================================
Public Function GetSearchResultCount(xmlResponse As String) As Long
    On Error GoTo ErrorHandler
    
    Dim xmlDoc As Object
    Dim countNode As Object
    
    ' XMLDocument作成
    Set xmlDoc = CreateObject("MSXML2.DOMDocument.6.0")
    xmlDoc.async = False
    xmlDoc.validateOnParse = False
    
    ' XML読み込み
    If Not xmlDoc.loadXML(xmlResponse) Then
        GetSearchResultCount = 0
        Exit Function
    End If
    
    ' 名前空間設定
    xmlDoc.setProperty "SelectionNamespaces", _
        "xmlns:srw=""http://www.loc.gov/zing/srw/"""
    
    ' 検索結果件数取得
    Set countNode = xmlDoc.selectSingleNode("//srw:numberOfRecords")
    If Not countNode Is Nothing Then
        GetSearchResultCount = CLng(countNode.Text)
    Else
        GetSearchResultCount = 0
    End If
    
    Set xmlDoc = Nothing
    Exit Function
    
ErrorHandler:
    LogMessage "検索結果件数取得エラー: " & Err.Description
    GetSearchResultCount = 0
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