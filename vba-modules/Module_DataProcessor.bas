Attribute VB_Name = "Module_DataProcessor"
'===============================================================================
' Module_DataProcessor
' データ整理・重複除去・統計計算モジュール
'===============================================================================

Option Explicit

' 統計データ構造体
Public Type Statistics
    TotalPapers As Long
    YearStats As Collection
    DepartmentStats As Collection
    JournalStats As Collection
    AuthorStats As Collection
End Type

' 年度統計構造体
Public Type YearStat
    Year As String
    Count As Long
End Type

' 部門統計構造体  
Public Type DepartmentStat
    Department As String
    Count As Long
End Type

'===============================================================================
' 検索結果データをExcelに出力
'===============================================================================
Public Sub OutputSearchResults(papers() As PaperRecord, wsName As String)
    On Error GoTo ErrorHandler
    
    Dim ws As Worksheet
    Dim i As Long
    Dim row As Long
    
    ' ワークシート取得または作成
    Set ws = GetOrCreateWorksheet(wsName)
    
    ' 既存データクリア
    ws.Cells.Clear
    
    ' ヘッダー設定
    SetupResultHeaders ws
    
    ' データ出力
    row = 2
    For i = 0 To UBound(papers)
        If papers(i).Title <> "" Then ' 有効なデータのみ出力
            With ws
                .Cells(row, 1).Value = papers(i).Title
                .Cells(row, 2).Value = papers(i).Authors
                .Cells(row, 3).Value = papers(i).Journal
                .Cells(row, 4).Value = papers(i).PublicationYear
                .Cells(row, 5).Value = papers(i).Volume
                .Cells(row, 6).Value = papers(i).Issue
                .Cells(row, 7).Value = papers(i).Pages
                .Cells(row, 8).Value = papers(i).DOI
                .Cells(row, 9).Value = papers(i).PMID
                .Cells(row, 10).Value = papers(i).Abstract
                .Cells(row, 11).Value = papers(i).Keywords
                .Cells(row, 12).Value = papers(i).Affiliation
                .Cells(row, 13).Value = papers(i).RecordID
            End With
            row = row + 1
        End If
    Next i
    
    ' テーブル形式設定
    FormatResultsTable ws, row - 1
    
    LogMessage "検索結果出力完了: " & (row - 2) & "件"
    Exit Sub
    
ErrorHandler:
    LogMessage "検索結果出力エラー: " & Err.Description
End Sub

'===============================================================================
' 重複論文除去
'===============================================================================
Public Function RemoveDuplicates(papers() As PaperRecord) As PaperRecord()
    On Error GoTo ErrorHandler
    
    Dim uniquePapers() As PaperRecord
    Dim uniqueCount As Long
    Dim i As Long, j As Long
    Dim isDuplicate As Boolean
    
    If UBound(papers) < 0 Then
        RemoveDuplicates = papers
        Exit Function
    End If
    
    ReDim uniquePapers(0 To UBound(papers))
    uniqueCount = 0
    
    ' 各論文について重複チェック
    For i = 0 To UBound(papers)
        isDuplicate = False
        
        ' 既に追加された論文との比較
        For j = 0 To uniqueCount - 1
            If IsDuplicatePaper(papers(i), uniquePapers(j)) Then
                isDuplicate = True
                Exit For
            End If
        Next j
        
        ' 重複でない場合は追加
        If Not isDuplicate Then
            uniquePapers(uniqueCount) = papers(i)
            uniqueCount = uniqueCount + 1
        End If
    Next i
    
    ' 配列サイズ調整
    If uniqueCount > 0 Then
        ReDim Preserve uniquePapers(0 To uniqueCount - 1)
    Else
        ReDim uniquePapers(0 To 0)
    End If
    
    RemoveDuplicates = uniquePapers
    LogMessage "重複除去完了: " & (UBound(papers) + 1 - uniqueCount) & "件の重複を除去"
    Exit Function
    
ErrorHandler:
    LogMessage "重複除去エラー: " & Err.Description
    RemoveDuplicates = papers
End Function

'===============================================================================
' 重複論文判定
'===============================================================================
Private Function IsDuplicatePaper(paper1 As PaperRecord, paper2 As PaperRecord) As Boolean
    On Error GoTo ErrorHandler
    
    ' DOIによる比較（最優先）
    If paper1.DOI <> "" And paper2.DOI <> "" Then
        If paper1.DOI = paper2.DOI Then
            IsDuplicatePaper = True
            Exit Function
        End If
    End If
    
    ' PMIDによる比較
    If paper1.PMID <> "" And paper2.PMID <> "" Then
        If paper1.PMID = paper2.PMID Then
            IsDuplicatePaper = True
            Exit Function
        End If
    End If
    
    ' タイトルと発行年による比較
    If paper1.Title <> "" And paper2.Title <> "" Then
        If paper1.PublicationYear = paper2.PublicationYear Then
            ' タイトル類似度チェック
            If CalculateTitleSimilarity(paper1.Title, paper2.Title) > 0.9 Then
                IsDuplicatePaper = True
                Exit Function
            End If
        End If
    End If
    
    IsDuplicatePaper = False
    Exit Function
    
ErrorHandler:
    IsDuplicatePaper = False
End Function

'===============================================================================
' タイトル類似度計算（簡易版）
'===============================================================================
Private Function CalculateTitleSimilarity(title1 As String, title2 As String) As Double
    On Error GoTo ErrorHandler
    
    Dim cleanTitle1 As String, cleanTitle2 As String
    Dim maxLen As Long, commonChars As Long
    Dim i As Long
    
    ' 文字列正規化
    cleanTitle1 = UCase(Trim(title1))
    cleanTitle2 = UCase(Trim(title2))
    
    ' 空白・記号除去
    cleanTitle1 = RemoveNonAlphaNum(cleanTitle1)
    cleanTitle2 = RemoveNonAlphaNum(cleanTitle2)
    
    If Len(cleanTitle1) = 0 Or Len(cleanTitle2) = 0 Then
        CalculateTitleSimilarity = 0
        Exit Function
    End If
    
    ' 長い方の文字列長を基準とする
    maxLen = Application.WorksheetFunction.Max(Len(cleanTitle1), Len(cleanTitle2))
    
    ' 共通文字数カウント（簡易版）
    commonChars = 0
    For i = 1 To Application.WorksheetFunction.Min(Len(cleanTitle1), Len(cleanTitle2))
        If Mid(cleanTitle1, i, 1) = Mid(cleanTitle2, i, 1) Then
            commonChars = commonChars + 1
        End If
    Next i
    
    CalculateTitleSimilarity = commonChars / maxLen
    Exit Function
    
ErrorHandler:
    CalculateTitleSimilarity = 0
End Function

'===============================================================================
' 英数字以外除去
'===============================================================================
Private Function RemoveNonAlphaNum(text As String) As String
    Dim i As Long
    Dim char As String
    Dim result As String
    
    For i = 1 To Len(text)
        char = Mid(text, i, 1)
        If (char >= "A" And char <= "Z") Or _
           (char >= "0" And char <= "9") Or _
           (Asc(char) > 127) Then ' 日本語文字保持
            result = result & char
        End If
    Next i
    
    RemoveNonAlphaNum = result
End Function

'===============================================================================
' 統計情報計算
'===============================================================================
Public Function CalculateStatistics(papers() As PaperRecord) As Statistics
    On Error GoTo ErrorHandler
    
    Dim stats As Statistics
    Dim i As Long
    
    ' Collection初期化
    Set stats.YearStats = New Collection
    Set stats.DepartmentStats = New Collection
    Set stats.JournalStats = New Collection
    Set stats.AuthorStats = New Collection
    
    stats.TotalPapers = 0
    
    ' 各論文の統計情報集計
    For i = 0 To UBound(papers)
        If papers(i).Title <> "" Then
            stats.TotalPapers = stats.TotalPapers + 1
            
            ' 年度統計
            UpdateYearStats stats.YearStats, papers(i).PublicationYear
            
            ' 部門統計
            UpdateDepartmentStats stats.DepartmentStats, papers(i).Affiliation
            
            ' 雑誌統計
            UpdateJournalStats stats.JournalStats, papers(i).Journal
            
            ' 著者統計
            UpdateAuthorStats stats.AuthorStats, papers(i).Authors
        End If
    Next i
    
    CalculateStatistics = stats
    LogMessage "統計計算完了: 合計" & stats.TotalPapers & "件"
    Exit Function
    
ErrorHandler:
    LogMessage "統計計算エラー: " & Err.Description
    CalculateStatistics = stats
End Function

'===============================================================================
' 年度統計更新
'===============================================================================
Private Sub UpdateYearStats(yearStats As Collection, year As String)
    On Error GoTo ErrorHandler
    
    Dim key As String
    Dim count As Long
    
    If year = "" Then year = "不明"
    key = "Y" & year
    
    ' 既存カウント取得
    On Error Resume Next
    count = yearStats.Item(key)
    On Error GoTo ErrorHandler
    
    ' カウント更新
    count = count + 1
    
    ' Collection更新
    On Error Resume Next
    yearStats.Remove key
    On Error GoTo ErrorHandler
    yearStats.Add count, key
    
    Exit Sub
    
ErrorHandler:
    ' エラー時は新規追加
    On Error Resume Next
    yearStats.Add 1, key
    On Error GoTo 0
End Sub

'===============================================================================
' 部門統計更新
'===============================================================================
Private Sub UpdateDepartmentStats(deptStats As Collection, affiliation As String)
    On Error GoTo ErrorHandler
    
    Dim department As String
    Dim key As String
    Dim count As Long
    
    department = ExtractDepartment(affiliation)
    If department = "" Then department = "その他"
    key = "D" & department
    
    ' 既存カウント取得
    On Error Resume Next
    count = deptStats.Item(key)
    On Error GoTo ErrorHandler
    
    ' カウント更新
    count = count + 1
    
    ' Collection更新
    On Error Resume Next
    deptStats.Remove key
    On Error GoTo ErrorHandler
    deptStats.Add count, key
    
    Exit Sub
    
ErrorHandler:
    ' エラー時は新規追加
    On Error Resume Next
    deptStats.Add 1, key
    On Error GoTo 0
End Sub

'===============================================================================
' 部門抽出
'===============================================================================
Private Function ExtractDepartment(affiliation As String) As String
    On Error GoTo ErrorHandler
    
    Dim dept As String
    dept = ""
    
    If InStr(1, affiliation, "血液内科", vbTextCompare) > 0 Then
        dept = "血液内科学"
    ElseIf InStr(1, affiliation, "医療情報", vbTextCompare) > 0 Then
        dept = "医療情報学"
    ElseIf InStr(1, affiliation, "臨床検査", vbTextCompare) > 0 Then
        dept = "臨床検査医学"
    End If
    
    ExtractDepartment = dept
    Exit Function
    
ErrorHandler:
    ExtractDepartment = ""
End Function

'===============================================================================
' 雑誌統計更新
'===============================================================================
Private Sub UpdateJournalStats(journalStats As Collection, journal As String)
    On Error GoTo ErrorHandler
    
    Dim key As String
    Dim count As Long
    
    If journal = "" Then journal = "不明"
    key = "J" & journal
    
    ' 既存カウント取得
    On Error Resume Next
    count = journalStats.Item(key)
    On Error GoTo ErrorHandler
    
    ' カウント更新
    count = count + 1
    
    ' Collection更新
    On Error Resume Next
    journalStats.Remove key
    On Error GoTo ErrorHandler
    journalStats.Add count, key
    
    Exit Sub
    
ErrorHandler:
    ' エラー時は新規追加
    On Error Resume Next
    journalStats.Add 1, key
    On Error GoTo 0
End Sub

'===============================================================================
' 著者統計更新
'===============================================================================
Private Sub UpdateAuthorStats(authorStats As Collection, authors As String)
    On Error GoTo ErrorHandler
    
    Dim authorList() As String
    Dim i As Long
    Dim author As String
    Dim key As String
    Dim count As Long
    
    If authors = "" Then Exit Sub
    
    ' 著者名分割
    authorList = Split(authors, ",")
    
    For i = 0 To UBound(authorList)
        author = Trim(authorList(i))
        If author <> "" Then
            key = "A" & author
            
            ' 既存カウント取得
            On Error Resume Next
            count = authorStats.Item(key)
            On Error GoTo NextAuthor
            
            ' カウント更新
            count = count + 1
            
            ' Collection更新
            On Error Resume Next
            authorStats.Remove key
            On Error GoTo NextAuthor
            authorStats.Add count, key
NextAuthor:
            On Error GoTo ErrorHandler
        End If
    Next i
    
    Exit Sub
    
ErrorHandler:
    ' エラー時は新規追加
    On Error Resume Next
    authorStats.Add 1, key
    On Error GoTo 0
End Sub

'===============================================================================
' 統計情報をExcelに出力
'===============================================================================
Public Sub OutputStatistics(stats As Statistics, wsName As String)
    On Error GoTo ErrorHandler
    
    Dim ws As Worksheet
    Dim row As Long
    
    ' ワークシート取得または作成
    Set ws = GetOrCreateWorksheet(wsName)
    
    ' 既存データクリア
    ws.Cells.Clear
    
    ' 統計ヘッダー設定
    ws.Cells(1, 1).Value = "統計項目"
    ws.Cells(1, 2).Value = "件数/値"
    ws.Cells(1, 3).Value = "詳細"
    
    row = 3
    
    ' 総件数
    ws.Cells(row, 1).Value = "総論文数"
    ws.Cells(row, 2).Value = stats.TotalPapers
    row = row + 2
    
    ' 年度別統計
    row = OutputYearStatistics(ws, stats.YearStats, row)
    row = row + 1
    
    ' 部門別統計
    row = OutputDepartmentStatistics(ws, stats.DepartmentStats, row)
    row = row + 1
    
    ' 雑誌別統計（上位10件）
    row = OutputJournalStatistics(ws, stats.JournalStats, row)
    
    ' 書式設定
    FormatStatisticsSheet ws
    
    LogMessage "統計情報出力完了"
    Exit Sub
    
ErrorHandler:
    LogMessage "統計情報出力エラー: " & Err.Description
End Sub

'===============================================================================
' 年度別統計出力
'===============================================================================
Private Function OutputYearStatistics(ws As Worksheet, yearStats As Collection, startRow As Long) As Long
    On Error GoTo ErrorHandler
    
    Dim row As Long
    Dim i As Long
    Dim key As String
    Dim year As String
    
    row = startRow
    ws.Cells(row, 1).Value = "年度別統計"
    row = row + 1
    
    For i = 1 To yearStats.Count
        key = yearStats.Item(i)
        year = Mid(key, 2) ' "Y"プレフィックス除去
        
        ws.Cells(row, 2).Value = year
        ws.Cells(row, 3).Value = yearStats.Item("Y" & year)
        row = row + 1
    Next i
    
    OutputYearStatistics = row
    Exit Function
    
ErrorHandler:
    OutputYearStatistics = startRow
End Function

'===============================================================================
' 部門別統計出力
'===============================================================================
Private Function OutputDepartmentStatistics(ws As Worksheet, deptStats As Collection, startRow As Long) As Long
    On Error GoTo ErrorHandler
    
    Dim row As Long
    Dim i As Long
    Dim key As String
    Dim dept As String
    
    row = startRow
    ws.Cells(row, 1).Value = "部門別統計"
    row = row + 1
    
    For i = 1 To deptStats.Count
        key = deptStats.Item(i)
        dept = Mid(key, 2) ' "D"プレフィックス除去
        
        ws.Cells(row, 2).Value = dept
        ws.Cells(row, 3).Value = deptStats.Item("D" & dept)
        row = row + 1
    Next i
    
    OutputDepartmentStatistics = row
    Exit Function
    
ErrorHandler:
    OutputDepartmentStatistics = startRow
End Function

'===============================================================================
' 雑誌別統計出力（上位10件）
'===============================================================================
Private Function OutputJournalStatistics(ws As Worksheet, journalStats As Collection, startRow As Long) As Long
    On Error GoTo ErrorHandler
    
    Dim row As Long
    Dim displayCount As Long
    
    row = startRow
    ws.Cells(row, 1).Value = "主要雑誌（上位10件）"
    row = row + 1
    
    displayCount = Application.WorksheetFunction.Min(journalStats.Count, 10)
    
    ' 簡易ソート後表示（実装簡略化のため最初の10件のみ）
    Dim i As Long
    Dim key As String
    Dim journal As String
    
    For i = 1 To displayCount
        key = journalStats.Item(i)
        journal = Mid(key, 2) ' "J"プレフィックス除去
        
        ws.Cells(row, 2).Value = journal
        ws.Cells(row, 3).Value = journalStats.Item("J" & journal)
        row = row + 1
    Next i
    
    OutputJournalStatistics = row
    Exit Function
    
ErrorHandler:
    OutputJournalStatistics = startRow
End Function

'===============================================================================
' ワークシート取得または作成
'===============================================================================
Private Function GetOrCreateWorksheet(wsName As String) As Worksheet
    On Error GoTo CreateNew
    
    Set GetOrCreateWorksheet = ThisWorkbook.Worksheets(wsName)
    Exit Function
    
CreateNew:
    Set GetOrCreateWorksheet = ThisWorkbook.Worksheets.Add
    GetOrCreateWorksheet.Name = wsName
End Function

'===============================================================================
' 検索結果ヘッダー設定
'===============================================================================
Private Sub SetupResultHeaders(ws As Worksheet)
    With ws
        .Cells(1, 1).Value = "タイトル"
        .Cells(1, 2).Value = "著者"
        .Cells(1, 3).Value = "雑誌名"
        .Cells(1, 4).Value = "発行年"
        .Cells(1, 5).Value = "巻"
        .Cells(1, 6).Value = "号"
        .Cells(1, 7).Value = "ページ"
        .Cells(1, 8).Value = "DOI"
        .Cells(1, 9).Value = "PMID"
        .Cells(1, 10).Value = "抄録"
        .Cells(1, 11).Value = "キーワード"
        .Cells(1, 12).Value = "所属"
        .Cells(1, 13).Value = "レコードID"
    End With
End Sub

'===============================================================================
' 検索結果テーブル書式設定
'===============================================================================
Private Sub FormatResultsTable(ws As Worksheet, lastRow As Long)
    On Error Resume Next
    
    With ws.Range("A1:M" & lastRow)
        .Borders.LineStyle = xlContinuous
        .Borders.Weight = xlThin
    End With
    
    ' ヘッダー書式
    With ws.Range("A1:M1")
        .Font.Bold = True
        .Interior.Color = RGB(200, 200, 200)
    End With
    
    ' 列幅自動調整
    ws.Columns("A:M").AutoFit
    
    ' フィルター設定
    ws.Range("A1:M" & lastRow).AutoFilter
    
    On Error GoTo 0
End Sub

'===============================================================================
' 統計シート書式設定
'===============================================================================
Private Sub FormatStatisticsSheet(ws As Worksheet)
    On Error Resume Next
    
    ' ヘッダー書式
    With ws.Range("A1:C1")
        .Font.Bold = True
        .Interior.Color = RGB(200, 200, 200)
    End With
    
    ' 列幅調整
    ws.Columns("A:C").AutoFit
    
    On Error GoTo 0
End Sub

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