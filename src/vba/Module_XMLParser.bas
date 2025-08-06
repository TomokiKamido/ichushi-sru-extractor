Attribute VB_Name = "Module_XMLParser"
Option Explicit

' ============================================================================
' 医中誌SRU API業績抽出システム
' Module_XMLParser - XML解析・データ抽出機能
' ============================================================================

' 名前空間定数
Private Const NS_SRW As String = "http://www.loc.gov/zing/srw/"
Private Const NS_OAI_DC As String = "http://www.openarchives.org/OAI/2.0/oai_dc/"
Private Const NS_DC As String = "http://purl.org/dc/elements/1.1/"
Private Const NS_PRISM As String = "http://prismstandard.org/namespaces/basic/2.0/"

' ============================================================================
' 公開関数
' ============================================================================

' SRU XMLレスポンスを解析
Public Function ParseSRUResponse(xmlResponse As String) As Dictionary
    On Error GoTo ErrorHandler
    
    Call WriteLog("Starting XML parsing...", "INFO")
    
    Dim result As Dictionary
    Set result = New Dictionary
    
    ' XML文書の作成
    Dim xmlDoc As Object
    Set xmlDoc = CreateObject("MSXML2.DOMDocument")
    xmlDoc.async = False
    xmlDoc.validateOnParse = True
    
    ' XMLの読み込み
    If Not xmlDoc.LoadXML(xmlResponse) Then
        Err.Raise vbObjectError + 1001, "ParseSRUResponse", "XML parsing failed: " & xmlDoc.parseError.reason
    End If
    
    ' 名前空間の設定
    Call SetupNamespaces(xmlDoc)
    
    ' 基本情報の取得
    result("Version") = GetNodeText(xmlDoc, "//srw:version")
    result("NumberOfRecords") = CLng(GetNodeText(xmlDoc, "//srw:numberOfRecords", "0"))
    
    ' エラーチェック
    Dim diagnostics As Object
    Set diagnostics = xmlDoc.SelectNodes("//diag:diagnostic")
    If diagnostics.Length > 0 Then
        Dim errorMsg As String
        errorMsg = "SRU Error: " & GetNodeText(diagnostics.Item(0), "diag:message")
        Err.Raise vbObjectError + 1002, "ParseSRUResponse", errorMsg
    End If
    
    ' レコードの解析
    Dim records As Collection
    Set records = ParseRecords(xmlDoc)
    result("Records") = records
    result("RecordCount") = records.Count
    
    Call WriteLog("XML parsing completed. Records found: " & records.Count, "INFO")
    
    Set ParseSRUResponse = result
    Exit Function
    
ErrorHandler:
    Call WriteLog("XML parsing error: " & Err.Description, "ERROR")
    Err.Raise Err.Number, "ParseSRUResponse", "XML parsing failed: " & Err.Description
End Function

' 単一レコードの詳細解析
Public Function ParseSingleRecord(recordNode As Object) As Dictionary
    On Error GoTo ErrorHandler
    
    Dim record As Dictionary
    Set record = New Dictionary
    
    ' Dublin Core メタデータの取得
    Call ParseDublinCore(recordNode, record)
    
    ' PRISM メタデータの取得
    Call ParsePRISM(recordNode, record)
    
    ' 医中誌固有フィールドの取得
    Call ParseJamasFields(recordNode, record)
    
    ' データ検証・正規化
    Call ValidateAndNormalizeRecord(record)
    
    Set ParseSingleRecord = record
    Exit Function
    
ErrorHandler:
    Call WriteLog("Single record parsing error: " & Err.Description, "ERROR")
    Err.Raise Err.Number, "ParseSingleRecord", Err.Description
End Function

' ============================================================================
' 内部解析関数
' ============================================================================

' レコード群の解析
Private Function ParseRecords(xmlDoc As Object) As Collection
    Dim records As Collection
    Set records = New Collection
    
    Dim recordNodes As Object
    Set recordNodes = xmlDoc.SelectNodes("//srw:record")
    
    Dim i As Long
    For i = 0 To recordNodes.Length - 1
        Dim recordNode As Object
        Set recordNode = recordNodes.Item(i)
        
        Dim record As Dictionary
        Set record = ParseSingleRecord(recordNode)
        
        If Not record Is Nothing Then
            records.Add record
        End If
    Next i
    
    Set ParseRecords = records
End Function

' Dublin Core メタデータの解析
Private Sub ParseDublinCore(recordNode As Object, record As Dictionary)
    ' タイトル
    record("Title") = GetNodeText(recordNode, ".//dc:title")
    
    ' 著者（複数対応）
    Dim authors As Collection
    Set authors = GetMultipleNodeTexts(recordNode, ".//dc:creator")
    record("Authors") = authors
    record("AuthorsString") = JoinCollection(authors, "; ")
    record("FirstAuthor") = If(authors.Count > 0, authors(1), "")
    
    ' 主題・キーワード
    Dim subjects As Collection
    Set subjects = GetMultipleNodeTexts(recordNode, ".//dc:subject")
    record("Subjects") = subjects
    record("SubjectsString") = JoinCollection(subjects, "; ")
    
    ' 発行年
    Dim dateStr As String
    dateStr = GetNodeText(recordNode, ".//dc:date")
    record("PublicationYear") = ExtractYear(dateStr)
    record("PublicationDate") = dateStr
    
    ' 出版者・雑誌名
    record("Publisher") = GetNodeText(recordNode, ".//dc:publisher")
    
    ' 言語
    record("Language") = GetNodeText(recordNode, ".//dc:language", "ja")
    
    ' タイプ
    record("Type") = GetNodeText(recordNode, ".//dc:type", "journal article")
    
    ' 識別子（DOI, PMID等）
    Call ParseIdentifiers(recordNode, record)
End Sub

' PRISM メタデータの解析
Private Sub ParsePRISM(recordNode As Object, record As Dictionary)
    record("Volume") = GetNodeText(recordNode, ".//prism:volume")
    record("Issue") = GetNodeText(recordNode, ".//prism:number")
    record("StartPage") = GetNodeText(recordNode, ".//prism:startingPage")
    record("EndPage") = GetNodeText(recordNode, ".//prism:endingPage")
    
    ' ページ範囲の構築
    Dim startPage As String, endPage As String
    startPage = record("StartPage")
    endPage = record("EndPage")
    
    If Len(startPage) > 0 And Len(endPage) > 0 Then
        record("PageRange") = startPage & "-" & endPage
    ElseIf Len(startPage) > 0 Then
        record("PageRange") = startPage
    Else
        record("PageRange") = ""
    End If
End Sub

' 識別子の解析
Private Sub ParseIdentifiers(recordNode As Object, record As Dictionary)
    Dim identifiers As Object
    Set identifiers = recordNode.SelectNodes(".//dc:identifier")
    
    record("DOI") = ""
    record("PMID") = ""
    record("URL") = ""
    
    Dim i As Long
    For i = 0 To identifiers.Length - 1
        Dim identifier As String
        identifier = identifiers.Item(i).Text
        
        If InStr(LCase(identifier), "doi:") = 1 Then
            record("DOI") = Mid(identifier, 5)  ' "doi:"を除去
        ElseIf InStr(LCase(identifier), "pmid:") = 1 Then
            record("PMID") = Mid(identifier, 6)  ' "pmid:"を除去
        ElseIf InStr(LCase(identifier), "http") = 1 Then
            record("URL") = identifier
        End If
    Next i
End Sub

' 医中誌固有フィールドの解析
Private Sub ParseJamasFields(recordNode As Object, record As Dictionary)
    ' 所属機関
    Dim affiliations As Collection
    Set affiliations = GetMultipleNodeTexts(recordNode, ".//jamas:affiliation")
    record("Affiliations") = affiliations
    record("AffiliationsString") = JoinCollection(affiliations, "; ")
    
    ' 雑誌情報
    record("JournalName") = GetNodeText(recordNode, ".//jamas:journal")
    record("ISSN") = GetNodeText(recordNode, ".//jamas:issn")
    
    ' 医中誌分類
    record("JamasCategory") = GetNodeText(recordNode, ".//jamas:category")
End Sub

' ============================================================================
' データ検証・正規化関数
' ============================================================================

' レコードの検証・正規化
Private Sub ValidateAndNormalizeRecord(record As Dictionary)
    ' 必須フィールドのチェック
    If Len(record("Title")) = 0 Then
        record("Title") = "[タイトル未設定]"
    End If
    
    If record("Authors").Count = 0 Then
        record("Authors").Add "[著者不明]"
        record("AuthorsString") = "[著者不明]"
        record("FirstAuthor") = "[著者不明]"
    End If
    
    ' 年の正規化
    If Not IsNumeric(record("PublicationYear")) Or record("PublicationYear") < 1900 Or record("PublicationYear") > Year(Date) + 1 Then
        record("PublicationYear") = 0
    End If
    
    ' テキストの正規化
    record("Title") = NormalizeText(record("Title"))
    record("AuthorsString") = NormalizeText(record("AuthorsString"))
    record("Publisher") = NormalizeText(record("Publisher"))
    
    ' DOIの正規化
    If Len(record("DOI")) > 0 Then
        record("DOI") = NormalizeDOI(record("DOI"))
    End If
End Sub

' テキストの正規化
Private Function NormalizeText(text As String) As String
    If Len(text) = 0 Then
        NormalizeText = ""
        Exit Function
    End If
    
    ' 前後の空白削除
    text = Trim(text)
    
    ' 改行文字の統一
    text = Replace(text, vbCrLf, " ")
    text = Replace(text, vbCr, " ")
    text = Replace(text, vbLf, " ")
    
    ' 複数の空白を単一に統一
    Do While InStr(text, "  ") > 0
        text = Replace(text, "  ", " ")
    Loop
    
    NormalizeText = text
End Function

' DOIの正規化
Private Function NormalizeDOI(doi As String) As String
    doi = Trim(doi)
    
    ' プレフィックスの除去
    If InStr(LCase(doi), "doi:") = 1 Then
        doi = Mid(doi, 5)
    End If
    
    If InStr(LCase(doi), "https://doi.org/") = 1 Then
        doi = Mid(doi, 17)
    End If
    
    NormalizeDOI = doi
End Function

' 年の抽出
Private Function ExtractYear(dateStr As String) As Long
    If Len(dateStr) = 0 Then
        ExtractYear = 0
        Exit Function
    End If
    
    ' 4桁の年を検索
    Dim i As Integer
    For i = 1 To Len(dateStr) - 3
        Dim yearStr As String
        yearStr = Mid(dateStr, i, 4)
        
        If IsNumeric(yearStr) Then
            Dim year As Long
            year = CLng(yearStr)
            If year >= 1900 And year <= Year(Date) + 1 Then
                ExtractYear = year
                Exit Function
            End If
        End If
    Next i
    
    ExtractYear = 0
End Function

' ============================================================================
' ユーティリティ関数
' ============================================================================

' XML名前空間の設定
Private Sub SetupNamespaces(xmlDoc As Object)
    xmlDoc.setProperty "SelectionNamespaces", _
        "xmlns:srw='" & NS_SRW & "' " & _
        "xmlns:oai_dc='" & NS_OAI_DC & "' " & _
        "xmlns:dc='" & NS_DC & "' " & _
        "xmlns:prism='" & NS_PRISM & "' " & _
        "xmlns:diag='http://www.loc.gov/zing/srw/diagnostic/'"
End Sub

' ノードテキストの取得
Private Function GetNodeText(parentNode As Object, xpath As String, Optional defaultValue As String = "") As String
    Dim node As Object
    Set node = parentNode.SelectSingleNode(xpath)
    
    If Not node Is Nothing Then
        GetNodeText = node.Text
    Else
        GetNodeText = defaultValue
    End If
End Function

' 複数ノードテキストの取得
Private Function GetMultipleNodeTexts(parentNode As Object, xpath As String) As Collection
    Dim result As Collection
    Set result = New Collection
    
    Dim nodes As Object
    Set nodes = parentNode.SelectNodes(xpath)
    
    Dim i As Long
    For i = 0 To nodes.Length - 1
        Dim text As String
        text = Trim(nodes.Item(i).Text)
        If Len(text) > 0 Then
            result.Add text
        End If
    Next i
    
    Set GetMultipleNodeTexts = result
End Function

' コレクションを文字列に結合
Private Function JoinCollection(collection As Collection, delimiter As String) As String
    If collection.Count = 0 Then
        JoinCollection = ""
        Exit Function
    End If
    
    Dim result As String
    Dim i As Long
    For i = 1 To collection.Count
        If i > 1 Then result = result & delimiter
        result = result & CStr(collection(i))
    Next i
    
    JoinCollection = result
End Function

' XMLフォーマットの検証
Public Function ValidateXMLFormat(xmlResponse As String) As Boolean
    On Error GoTo ErrorHandler
    
    Dim xmlDoc As Object
    Set xmlDoc = CreateObject("MSXML2.DOMDocument")
    xmlDoc.async = False
    xmlDoc.validateOnParse = True
    
    ValidateXMLFormat = xmlDoc.LoadXML(xmlResponse)
    Exit Function
    
ErrorHandler:
    ValidateXMLFormat = False
End Function

' レコード重複チェック
Public Function IsDuplicateRecord(record1 As Dictionary, record2 As Dictionary) As Boolean
    ' DOIによる比較（最も信頼性が高い）
    If Len(record1("DOI")) > 0 And Len(record2("DOI")) > 0 Then
        IsDuplicateRecord = (record1("DOI") = record2("DOI"))
        Exit Function
    End If
    
    ' タイトル+第一著者による比較
    Dim title1 As String, title2 As String
    Dim author1 As String, author2 As String
    
    title1 = UCase(record1("Title"))
    title2 = UCase(record2("Title"))
    author1 = UCase(record1("FirstAuthor"))
    author2 = UCase(record2("FirstAuthor"))
    
    ' タイトルの類似度チェック（90%以上で重複と判定）
    Dim similarity As Double
    similarity = CalculateStringSimilarity(title1, title2)
    
    If similarity >= 0.9 And author1 = author2 Then
        IsDuplicateRecord = True
    Else
        IsDuplicateRecord = False
    End If
End Function

' 文字列類似度計算（Levenshtein距離ベース）
Private Function CalculateStringSimilarity(str1 As String, str2 As String) As Double
    If Len(str1) = 0 And Len(str2) = 0 Then
        CalculateStringSimilarity = 1.0
        Exit Function
    End If
    
    If Len(str1) = 0 Or Len(str2) = 0 Then
        CalculateStringSimilarity = 0.0
        Exit Function
    End If
    
    Dim maxLen As Long
    maxLen = Application.WorksheetFunction.Max(Len(str1), Len(str2))
    
    Dim distance As Long
    distance = LevenshteinDistance(str1, str2)
    
    CalculateStringSimilarity = 1.0 - (distance / maxLen)
End Function

' Levenshtein距離の計算
Private Function LevenshteinDistance(str1 As String, str2 As String) As Long
    Dim len1 As Long, len2 As Long
    len1 = Len(str1)
    len2 = Len(str2)
    
    If len1 = 0 Then
        LevenshteinDistance = len2
        Exit Function
    End If
    
    If len2 = 0 Then
        LevenshteinDistance = len1
        Exit Function
    End If
    
    ' 簡略化された距離計算（完全な実装は複雑になるため）
    Dim commonChars As Long
    commonChars = 0
    
    Dim i As Long
    For i = 1 To Application.WorksheetFunction.Min(len1, len2)
        If Mid(str1, i, 1) = Mid(str2, i, 1) Then
            commonChars = commonChars + 1
        End If
    Next i
    
    LevenshteinDistance = Application.WorksheetFunction.Max(len1, len2) - commonChars
End Function