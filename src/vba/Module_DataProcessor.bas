Attribute VB_Name = "Module_DataProcessor"
Option Explicit

' ============================================================================
' 医中誌SRU API業績抽出システム
' Module_DataProcessor - データ処理・出力機能
' ============================================================================

' データ処理統計用の型定義
Private Type ProcessingStats
    TotalRecords As Long
    UniqueRecords As Long
    DuplicateRecords As Long
    InvalidRecords As Long
    ProcessingTime As Double
End Type

' ============================================================================
' 公開関数
' ============================================================================

' メイン処理：検索から結果出力まで
Public Sub ProcessSearchAndOutput(searchQuery As String, Optional outputFormat As String = "Excel")
    On Error GoTo ErrorHandler
    
    Call WriteLog("Starting data processing for query: " & Left(searchQuery, 100), "INFO")
    
    Dim startTime As Double
    startTime = Timer
    
    ' 進捗表示の初期化
    Call UpdateProgress("検索準備中...", 0)
    
    ' 段階的データ取得
    Dim allRecords As Collection
    Set allRecords = RetrieveAllRecords(searchQuery)
    
    ' データクレンジング
    Call UpdateProgress("データクレンジング中...", 60)
    Dim cleanedRecords As Collection
    Set cleanedRecords = CleanseRecords(allRecords)
    
    ' 重複除去
    Call UpdateProgress("重複除去中...", 80)
    Dim uniqueRecords As Collection
    Set uniqueRecords = RemoveDuplicates(cleanedRecords)
    
    ' 結果出力
    Call UpdateProgress("結果出力中...", 90)
    Call OutputResults(uniqueRecords, outputFormat)
    
    ' 統計分析
    Call UpdateProgress("統計分析中...", 95)
    Call GenerateStatistics(uniqueRecords)
    
    Call UpdateProgress("完了", 100)
    
    Dim processingTime As Double
    processingTime = Timer - startTime
    
    Call WriteLog("Data processing completed. Records: " & uniqueRecords.Count & ", Time: " & Format(processingTime, "0.0") & "s", "INFO")
    
    ' 完了メッセージ
    MsgBox "データ処理が完了しました。" & vbCrLf & _
           "取得レコード数: " & uniqueRecords.Count & vbCrLf & _
           "処理時間: " & Format(processingTime, "0.0") & "秒", _
           vbInformation, "処理完了"
    
    Exit Sub
    
ErrorHandler:
    Call UpdateProgress("エラー", 0)
    Call WriteLog("Data processing error: " & Err.Description, "ERROR")
    MsgBox "データ処理中にエラーが発生しました:" & vbCrLf & Err.Description, vbCritical, "エラー"
End Sub

' すべてのレコードを段階的に取得
Public Function RetrieveAllRecords(query As String) As Collection
    On Error GoTo ErrorHandler
    
    Dim allRecords As Collection
    Set allRecords = New Collection
    
    Dim startRecord As Long
    Dim maxRecords As Long
    Dim totalRecords As Long
    
    startRecord = 1
    maxRecords = GetSettingValue("MAX_RECORDS_PER_REQUEST", 50)
    
    ' 最初のリクエストで総件数を取得
    Call UpdateProgress("検索実行中...", 10)
    Dim response As Dictionary
    Set response = Module_XMLParser.ParseSRUResponse(Module_APIConnection.SendRequestWithRetry(query, startRecord, maxRecords))
    
    totalRecords = response("NumberOfRecords")
    Call WriteLog("Total records found: " & totalRecords, "INFO")
    
    If totalRecords = 0 Then
        Set RetrieveAllRecords = allRecords
        Exit Function
    End If
    
    ' 最初のバッチを追加
    Dim records As Collection
    Set records = response("Records")
    Call AddRecordsToCollection(allRecords, records)
    
    ' 残りのレコードを取得
    Dim maxTotalRecords As Long
    maxTotalRecords = GetSettingValue("MAX_TOTAL_RECORDS", 1000)
    
    If totalRecords > maxTotalRecords Then
        totalRecords = maxTotalRecords
        Call WriteLog("Limiting results to " & maxTotalRecords & " records", "WARNING")
    End If
    
    Do While allRecords.Count < totalRecords And startRecord + maxRecords - 1 < totalRecords
        startRecord = startRecord + maxRecords
        
        Dim progress As Double
        progress = 10 + (30 * allRecords.Count / totalRecords)
        Call UpdateProgress("データ取得中... (" & allRecords.Count & "/" & totalRecords & ")", progress)
        
        ' APIリクエスト送信
        Set response = Module_XMLParser.ParseSRUResponse(Module_APIConnection.SendRequestWithRetry(query, startRecord, maxRecords))
        Set records = response("Records")
        
        If records.Count = 0 Then Exit Do
        
        Call AddRecordsToCollection(allRecords, records)
        
        ' キャンセルチェック
        DoEvents
        If Application.EnableCancelKey = xlErrorHandler Then Exit Do
    Loop
    
    Call WriteLog("Retrieved " & allRecords.Count & " records", "INFO")
    Set RetrieveAllRecords = allRecords
    Exit Function
    
ErrorHandler:
    Call WriteLog("Error retrieving records: " & Err.Description, "ERROR")
    Err.Raise Err.Number, "RetrieveAllRecords", Err.Description
End Function

' データクレンジング処理
Public Function CleanseRecords(records As Collection) As Collection
    On Error GoTo ErrorHandler
    
    Dim cleansedRecords As Collection
    Set cleansedRecords = New Collection
    
    Dim i As Long
    For i = 1 To records.Count
        Dim record As Dictionary
        Set record = records(i)
        
        ' データ品質チェック
        If IsValidRecord(record) Then
            ' データ正規化
            Call NormalizeRecord(record)
            cleansedRecords.Add record
        Else
            Call WriteLog("Invalid record skipped: " & record("Title"), "WARNING")
        End If
        
        ' 進捗更新
        If i Mod 50 = 0 Then
            DoEvents
        End If
    Next i
    
    Call WriteLog("Data cleansing completed. Valid records: " & cleansedRecords.Count & "/" & records.Count, "INFO")
    Set CleanseRecords = cleansedRecords
    Exit Function
    
ErrorHandler:
    Call WriteLog("Data cleansing error: " & Err.Description, "ERROR")
    Err.Raise Err.Number, "CleanseRecords", Err.Description
End Function

' 重複除去処理
Public Function RemoveDuplicates(records As Collection) As Collection
    On Error GoTo ErrorHandler
    
    Dim uniqueRecords As Collection
    Set uniqueRecords = New Collection
    
    Dim duplicateCount As Long
    duplicateCount = 0
    
    Dim i As Long
    For i = 1 To records.Count
        Dim currentRecord As Dictionary
        Set currentRecord = records(i)
        
        ' 既存レコードとの重複チェック
        Dim isDuplicate As Boolean
        isDuplicate = False
        
        Dim j As Long
        For j = 1 To uniqueRecords.Count
            Dim existingRecord As Dictionary
            Set existingRecord = uniqueRecords(j)
            
            If Module_XMLParser.IsDuplicateRecord(currentRecord, existingRecord) Then
                isDuplicate = True
                duplicateCount = duplicateCount + 1
                
                ' より詳細な情報を持つレコードを保持
                If GetRecordScore(currentRecord) > GetRecordScore(existingRecord) Then
                    uniqueRecords.Remove j
                    uniqueRecords.Add currentRecord, , j
                End If
                Exit For
            End If
        Next j
        
        If Not isDuplicate Then
            uniqueRecords.Add currentRecord
        End If
        
        ' 進捗更新
        If i Mod 20 = 0 Then
            DoEvents
        End If
    Next i
    
    Call WriteLog("Duplicate removal completed. Unique: " & uniqueRecords.Count & ", Duplicates: " & duplicateCount, "INFO")
    Set RemoveDuplicates = uniqueRecords
    Exit Function
    
ErrorHandler:
    Call WriteLog("Duplicate removal error: " & Err.Description, "ERROR")
    Err.Raise Err.Number, "RemoveDuplicates", Err.Description
End Function

' 結果出力処理
Public Sub OutputResults(records As Collection, Optional format As String = "Excel")
    On Error GoTo ErrorHandler
    
    Select Case UCase(format)
        Case "EXCEL"
            Call OutputToExcel(records)
        Case "CSV"
            Call OutputToCSV(records)
        Case "BOTH", "ALL"
            Call OutputToExcel(records)
            Call OutputToCSV(records)
        Case Else
            Call OutputToExcel(records)
    End Select
    
    Exit Sub
    
ErrorHandler:
    Call WriteLog("Output error: " & Err.Description, "ERROR")
    Err.Raise Err.Number, "OutputResults", Err.Description
End Sub

' ============================================================================
' Excel出力処理
' ============================================================================

' Excelワークシートへの出力
Private Sub OutputToExcel(records As Collection)
    On Error GoTo ErrorHandler
    
    Dim ws As Worksheet
    Set ws = GetWorksheet("検索結果シート")
    
    ' シートのクリア
    Call ClearWorksheet(ws)
    
    ' ヘッダー行の作成
    Call CreateResultHeaders(ws)
    
    ' データの出力
    Dim row As Long
    row = 2  ' ヘッダー行の次から開始
    
    Dim i As Long
    For i = 1 To records.Count
        Dim record As Dictionary
        Set record = records(i)
        
        Call WriteRecordToWorksheet(ws, record, row)
        row = row + 1
        
        ' 進捗更新とメモリ管理
        If i Mod 100 = 0 Then
            DoEvents
            Application.StatusBar = "Excel出力中... " & i & "/" & records.Count
        End If
    Next i
    
    ' フィルターとフォーマットの適用
    Call ApplyWorksheetFormatting(ws, row - 1)
    
    ' 統計情報の追加
    Call AddSummaryInfo(ws, records.Count, row + 2)
    
    Application.StatusBar = False
    Call WriteLog("Excel output completed. Rows: " & records.Count, "INFO")
    
    Exit Sub
    
ErrorHandler:
    Application.StatusBar = False
    Call WriteLog("Excel output error: " & Err.Description, "ERROR")
    Err.Raise Err.Number, "OutputToExcel", Err.Description
End Sub

' ワークシートへのレコード書き込み
Private Sub WriteRecordToWorksheet(ws As Worksheet, record As Dictionary, row As Long)
    With ws
        .Cells(row, 1).Value = record("Title")
        .Cells(row, 2).Value = record("AuthorsString")
        .Cells(row, 3).Value = record("Publisher")
        .Cells(row, 4).Value = record("PublicationYear")
        .Cells(row, 5).Value = record("Volume")
        .Cells(row, 6).Value = record("Issue")
        .Cells(row, 7).Value = record("PageRange")
        .Cells(row, 8).Value = record("DOI")
        .Cells(row, 9).Value = record("PMID")
        .Cells(row, 10).Value = record("AffiliationsString")
        .Cells(row, 11).Value = record("SubjectsString")
        .Cells(row, 12).Value = record("Language")
    End With
End Sub

' 結果ヘッダーの作成
Private Sub CreateResultHeaders(ws As Worksheet)
    Dim headers As Variant
    headers = Array("タイトル", "著者", "雑誌名", "発行年", "巻", "号", "ページ", "DOI", "PMID", "所属機関", "キーワード", "言語")
    
    Dim i As Long
    For i = 0 To UBound(headers)
        ws.Cells(1, i + 1).Value = headers(i)
    Next i
    
    ' ヘッダー行のフォーマット
    With ws.Range(ws.Cells(1, 1), ws.Cells(1, UBound(headers) + 1))
        .Font.Bold = True
        .Interior.Color = RGB(200, 220, 240)
        .Borders.LineStyle = xlContinuous
    End With
End Sub

' ワークシートフォーマットの適用
Private Sub ApplyWorksheetFormatting(ws As Worksheet, dataRows As Long)
    With ws
        ' 列幅の自動調整
        .Columns.AutoFit
        
        ' 特定列の幅制限
        .Columns(1).ColumnWidth = 50  ' タイトル
        .Columns(2).ColumnWidth = 40  ' 著者
        .Columns(10).ColumnWidth = 40 ' 所属機関
        
        ' オートフィルターの設定
        If dataRows > 0 Then
            .Range(.Cells(1, 1), .Cells(dataRows + 1, 12)).AutoFilter
        End If
        
        ' 枠線の追加
        With .Range(.Cells(1, 1), .Cells(dataRows + 1, 12))
            .Borders.LineStyle = xlContinuous
            .Borders.Weight = xlThin
        End With
        
        ' 年列の数値フォーマット
        .Columns(4).NumberFormat = "0"
    End With
End Sub

' ============================================================================
' CSV出力処理
' ============================================================================

' CSV出力
Private Sub OutputToCSV(records As Collection)
    On Error GoTo ErrorHandler
    
    Dim filePath As String
    filePath = Application.GetSaveAsFilename( _
        InitialFileName:="ichushi_results_" & Format(Date, "yyyymmdd") & ".csv", _
        FileFilter:="CSVファイル (*.csv), *.csv", _
        Title:="CSV出力先を選択")
    
    If filePath = "False" Then Exit Sub  ' キャンセルされた場合
    
    Dim fileNum As Integer
    fileNum = FreeFile
    
    Open filePath For Output As fileNum
    
    ' BOMの追加（UTF-8）
    Print #fileNum, Chr(&HEF) & Chr(&HBB) & Chr(&HBF);
    
    ' ヘッダー行
    Print #fileNum, CreateCSVHeader()
    
    ' データ行
    Dim i As Long
    For i = 1 To records.Count
        Dim record As Dictionary
        Set record = records(i)
        
        Print #fileNum, CreateCSVLine(record)
        
        If i Mod 100 = 0 Then
            DoEvents
            Application.StatusBar = "CSV出力中... " & i & "/" & records.Count
        End If
    Next i
    
    Close fileNum
    Application.StatusBar = False
    
    Call WriteLog("CSV output completed: " & filePath, "INFO")
    MsgBox "CSVファイルを出力しました:" & vbCrLf & filePath, vbInformation
    
    Exit Sub
    
ErrorHandler:
    If fileNum > 0 Then Close fileNum
    Application.StatusBar = False
    Call WriteLog("CSV output error: " & Err.Description, "ERROR")
    Err.Raise Err.Number, "OutputToCSV", Err.Description
End Sub

' CSVヘッダー行の作成
Private Function CreateCSVHeader() As String
    CreateCSVHeader = """タイトル"",""著者"",""雑誌名"",""発行年"",""巻"",""号"",""ページ""," & _
                     """DOI"",""PMID"",""所属機関"",""キーワード"",""言語"""
End Function

' CSV行の作成
Private Function CreateCSVLine(record As Dictionary) As String
    Dim line As String
    line = EscapeCSV(record("Title")) & "," & _
           EscapeCSV(record("AuthorsString")) & "," & _
           EscapeCSV(record("Publisher")) & "," & _
           EscapeCSV(CStr(record("PublicationYear"))) & "," & _
           EscapeCSV(record("Volume")) & "," & _
           EscapeCSV(record("Issue")) & "," & _
           EscapeCSV(record("PageRange")) & "," & _
           EscapeCSV(record("DOI")) & "," & _
           EscapeCSV(record("PMID")) & "," & _
           EscapeCSV(record("AffiliationsString")) & "," & _
           EscapeCSV(record("SubjectsString")) & "," & _
           EscapeCSV(record("Language"))
    
    CreateCSVLine = line
End Function

' CSVエスケープ処理
Private Function EscapeCSV(text As String) As String
    If InStr(text, """") > 0 Then
        text = Replace(text, """", """""")
    End If
    
    If InStr(text, ",") > 0 Or InStr(text, vbCrLf) > 0 Or InStr(text, """") > 0 Then
        text = """" & text & """"
    Else
        text = """" & text & """"
    End If
    
    EscapeCSV = text
End Function

' ============================================================================
' ユーティリティ関数
' ============================================================================

' レコードの妥当性検証
Private Function IsValidRecord(record As Dictionary) As Boolean
    ' 最低限の必須項目チェック
    If Len(Trim(record("Title"))) = 0 Then
        IsValidRecord = False
        Exit Function
    End If
    
    If record("Authors").Count = 0 Then
        IsValidRecord = False
        Exit Function
    End If
    
    ' 年の妥当性チェック
    Dim year As Long
    year = record("PublicationYear")
    If year < 1900 Or year > Year(Date) + 2 Then
        IsValidRecord = False
        Exit Function
    End If
    
    IsValidRecord = True
End Function

' レコードの正規化
Private Sub NormalizeRecord(record As Dictionary)
    ' テキストフィールドの正規化
    record("Title") = NormalizeText(record("Title"))
    record("Publisher") = NormalizeText(record("Publisher"))
    
    ' 著者文字列の再構築
    Dim cleanAuthors As Collection
    Set cleanAuthors = New Collection
    
    Dim authors As Collection
    Set authors = record("Authors")
    
    Dim i As Long
    For i = 1 To authors.Count
        Dim author As String
        author = NormalizeText(CStr(authors(i)))
        If Len(author) > 0 Then
            cleanAuthors.Add author
        End If
    Next i
    
    record("Authors") = cleanAuthors
    record("AuthorsString") = JoinCollection(cleanAuthors, "; ")
    record("FirstAuthor") = If(cleanAuthors.Count > 0, cleanAuthors(1), "")
End Sub

' レコードスコアの計算（重複除去時の品質評価）
Private Function GetRecordScore(record As Dictionary) As Double
    Dim score As Double
    score = 0
    
    ' DOIがあれば高評価
    If Len(record("DOI")) > 0 Then score = score + 10
    
    ' PMIDがあれば高評価
    If Len(record("PMID")) > 0 Then score = score + 8
    
    ' 著者数による評価
    score = score + record("Authors").Count * 2
    
    ' ページ情報による評価
    If Len(record("PageRange")) > 0 Then score = score + 3
    
    ' タイトルの長さによる評価
    score = score + Len(record("Title")) / 10
    
    GetRecordScore = score
End Function

' コレクションの結合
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

' レコードコレクションへの追加
Private Sub AddRecordsToCollection(targetCollection As Collection, sourceCollection As Collection)
    Dim i As Long
    For i = 1 To sourceCollection.Count
        targetCollection.Add sourceCollection(i)
    Next i
End Sub

' サマリー情報の追加
Private Sub AddSummaryInfo(ws As Worksheet, recordCount As Long, startRow As Long)
    ws.Cells(startRow, 1).Value = "検索結果サマリー"
    ws.Cells(startRow, 1).Font.Bold = True
    
    ws.Cells(startRow + 1, 1).Value = "総レコード数:"
    ws.Cells(startRow + 1, 2).Value = recordCount
    
    ws.Cells(startRow + 2, 1).Value = "取得日時:"
    ws.Cells(startRow + 2, 2).Value = Format(Now, "yyyy/mm/dd hh:mm:ss")
    
    ws.Cells(startRow + 3, 1).Value = "システム:"
    ws.Cells(startRow + 3, 2).Value = "医中誌SRU API業績抽出システム v1.0"
End Sub

' テキストの正規化（共通関数）
Private Function NormalizeText(text As String) As String
    If Len(text) = 0 Then
        NormalizeText = ""
        Exit Function
    End If
    
    text = Trim(text)
    text = Replace(text, vbCrLf, " ")
    text = Replace(text, vbCr, " ")
    text = Replace(text, vbLf, " ")
    
    Do While InStr(text, "  ") > 0
        text = Replace(text, "  ", " ")
    Loop
    
    NormalizeText = text
End Function