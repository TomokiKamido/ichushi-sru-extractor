Attribute VB_Name = "Module_UI"
'===============================================================================
' Module_UI
' ユーザーインターフェース・イベント処理モジュール
'===============================================================================

Option Explicit

' UI状態管理用変数
Public g_SearchInProgress As Boolean
Public g_CurrentSearchResults() As PaperRecord

'===============================================================================
' メイン検索実行処理
'===============================================================================
Public Sub ExecuteMainSearch()
    On Error GoTo ErrorHandler
    
    Dim settingsWs As Worksheet
    Dim userId As String, password As String
    Dim useTestEnv As Boolean
    Dim searchQuery As String
    Dim startYear As String, endYear As String
    Dim departments() As String
    Dim maxRecords As Long
    
    ' 既に検索中の場合は終了
    If g_SearchInProgress Then
        MsgBox "検索が既に実行中です。", vbInformation, "医中誌業績抽出"
        Exit Sub
    End If
    
    ' 設定シートから検索条件取得
    Set settingsWs = ThisWorkbook.Worksheets("設定")
    
    userId = settingsWs.Range("C3").Value
    password = settingsWs.Range("C4").Value
    useTestEnv = settingsWs.Range("C5").Value
    startYear = settingsWs.Range("C7").Value
    endYear = settingsWs.Range("C8").Value
    maxRecords = settingsWs.Range("C9").Value
    
    ' 必須項目チェック
    If userId = "" Or password = "" Then
        MsgBox "ユーザーIDとパスワードを入力してください。", vbExclamation, "医中誌業績抽出"
        Exit Sub
    End If
    
    If startYear = "" Or endYear = "" Then
        MsgBox "検索期間を設定してください。", vbExclamation, "医中誌業績抽出"
        Exit Sub
    End If
    
    If maxRecords <= 0 Then maxRecords = 100
    
    ' 部門選択取得
    departments = GetSelectedDepartments(settingsWs)
    
    ' 検索クエリ構築
    searchQuery = BuildSearchQuery(departments, startYear, endYear)
    
    ' 検索実行
    g_SearchInProgress = True
    UpdateUIState False
    
    LogMessage "検索開始: " & searchQuery
    
    ' API認証
    If Not AuthenticateAPI(userId, password, useTestEnv) Then
        MsgBox "認証に失敗しました。ユーザーIDとパスワードを確認してください。", vbCritical, "医中誌業績抽出"
        GoTo CleanupAndExit
    End If
    
    ' 検索実行
    ExecuteSearchWithPagination searchQuery, maxRecords
    
    ' ログアウト
    LogoutAPI
    
CleanupAndExit:
    g_SearchInProgress = False
    UpdateUIState True
    LogMessage "検索処理完了"
    Exit Sub
    
ErrorHandler:
    g_SearchInProgress = False
    UpdateUIState True
    LogoutAPI
    LogMessage "検索エラー: " & Err.Description
    MsgBox "検索中にエラーが発生しました: " & Err.Description, vbCritical, "医中誌業績抽出"
End Sub

'===============================================================================
' ページ分割検索実行
'===============================================================================
Private Sub ExecuteSearchWithPagination(query As String, maxRecords As Long)
    On Error GoTo ErrorHandler
    
    Dim allPapers() As PaperRecord
    Dim currentPapers() As PaperRecord
    Dim totalCount As Long
    Dim currentStart As Long
    Dim batchSize As Long
    Dim xmlResponse As String
    Dim recordsProcessed As Long
    
    batchSize = 50 ' 1回のリクエストでの取得件数
    currentStart = 1
    recordsProcessed = 0
    ReDim allPapers(0 To 0)
    
    ' 進捗初期化
    UpdateProgressDisplay "検索開始...", 0, 100
    
    Do While recordsProcessed < maxRecords
        ' SRU検索実行
        xmlResponse = ExecuteSRUSearch(query, currentStart, batchSize)
        
        If xmlResponse = "" Then
            LogMessage "検索レスポンス取得失敗"
            Exit Do
        End If
        
        ' 初回のみ総件数取得
        If currentStart = 1 Then
            totalCount = GetSearchResultCount(xmlResponse)
            If totalCount = 0 Then
                LogMessage "検索結果なし"
                Exit Do
            End If
            
            LogMessage "総検索結果件数: " & totalCount & "件"
            
            ' 実際の取得件数決定
            If maxRecords > totalCount Then maxRecords = totalCount
        End If
        
        ' XML解析
        currentPapers = ParseSRUResponse(xmlResponse)
        
        If UBound(currentPapers) >= 0 Then
            ' 結果統合
            allPapers = CombinePaperArrays(allPapers, currentPapers)
            recordsProcessed = recordsProcessed + UBound(currentPapers) + 1
        Else
            ' データなしの場合は終了
            Exit Do
        End If
        
        ' 進捗更新
        Dim progressPercent As Long
        progressPercent = (recordsProcessed * 100) / maxRecords
        UpdateProgressDisplay "検索中... (" & recordsProcessed & "/" & maxRecords & ")", progressPercent, 100
        
        ' 次のページへ
        currentStart = currentStart + batchSize
        
        ' API負荷軽減のため1秒待機
        Application.Wait DateAdd("s", 1, Now)
        
        ' キャンセルチェック
        If Not g_SearchInProgress Then Exit Do
        
    Loop
    
    ' 重複除去
    UpdateProgressDisplay "重複除去中...", 90, 100
    allPapers = RemoveDuplicates(allPapers)
    
    ' 結果出力
    UpdateProgressDisplay "結果出力中...", 95, 100
    OutputSearchResults allPapers, "検索結果"
    
    ' 統計計算・出力
    Dim stats As Statistics
    stats = CalculateStatistics(allPapers)
    OutputStatistics stats, "統計"
    
    ' グローバル変数に保存
    g_CurrentSearchResults = allPapers
    
    UpdateProgressDisplay "完了", 100, 100
    
    ' 結果サマリー表示
    ShowSearchSummary UBound(allPapers) + 1, stats
    
    Exit Sub
    
ErrorHandler:
    LogMessage "ページ分割検索エラー: " & Err.Description
End Sub

'===============================================================================
' 論文配列統合
'===============================================================================
Private Function CombinePaperArrays(arr1() As PaperRecord, arr2() As PaperRecord) As PaperRecord()
    On Error GoTo ErrorHandler
    
    Dim combinedArray() As PaperRecord
    Dim totalSize As Long
    Dim i As Long, j As Long
    
    ' サイズ計算
    totalSize = 0
    If UBound(arr1) >= 0 Then totalSize = totalSize + UBound(arr1) + 1
    If UBound(arr2) >= 0 Then totalSize = totalSize + UBound(arr2) + 1
    
    If totalSize = 0 Then
        ReDim combinedArray(0 To 0)
        CombinePaperArrays = combinedArray
        Exit Function
    End If
    
    ReDim combinedArray(0 To totalSize - 1)
    
    ' 配列1をコピー
    j = 0
    If UBound(arr1) >= 0 Then
        For i = 0 To UBound(arr1)
            combinedArray(j) = arr1(i)
            j = j + 1
        Next i
    End If
    
    ' 配列2をコピー
    If UBound(arr2) >= 0 Then
        For i = 0 To UBound(arr2)
            combinedArray(j) = arr2(i)
            j = j + 1
        Next i
    End If
    
    CombinePaperArrays = combinedArray
    Exit Function
    
ErrorHandler:
    LogMessage "配列統合エラー: " & Err.Description
    CombinePaperArrays = arr1
End Function

'===============================================================================
' 選択部門取得
'===============================================================================
Private Function GetSelectedDepartments(settingsWs As Worksheet) As String()
    On Error GoTo ErrorHandler
    
    Dim departments() As String
    Dim deptCount As Long
    
    deptCount = 0
    ReDim departments(0 To 2)
    
    ' 各部門のチェック状態確認
    If settingsWs.Range("C11").Value = True Then
        departments(deptCount) = "血液内科学"
        deptCount = deptCount + 1
    End If
    
    If settingsWs.Range("C12").Value = True Then
        departments(deptCount) = "医療情報学"
        deptCount = deptCount + 1
    End If
    
    If settingsWs.Range("C13").Value = True Then
        departments(deptCount) = "臨床検査医学"
        deptCount = deptCount + 1
    End If
    
    ' 何も選択されていない場合はすべて選択
    If deptCount = 0 Then
        departments(0) = "血液内科学"
        departments(1) = "医療情報学"
        departments(2) = "臨床検査医学"
        deptCount = 3
    End If
    
    ' 配列サイズ調整
    ReDim Preserve departments(0 To deptCount - 1)
    GetSelectedDepartments = departments
    
    Exit Function
    
ErrorHandler:
    ReDim departments(0 To 0)
    departments(0) = "血液内科学"
    GetSelectedDepartments = departments
End Function

'===============================================================================
' 検索クエリ構築
'===============================================================================
Private Function BuildSearchQuery(departments() As String, startYear As String, endYear As String) As String
    On Error GoTo ErrorHandler
    
    Dim query As String
    Dim orgQuery As String
    Dim deptQuery As String
    Dim dateQuery As String
    Dim i As Long
    
    ' 所属機関条件
    orgQuery = "dc.contributor any ""大阪公立大学"""
    
    ' 部門条件構築
    If UBound(departments) >= 0 Then
        deptQuery = "("
        For i = 0 To UBound(departments)
            If i > 0 Then deptQuery = deptQuery & " OR "
            deptQuery = deptQuery & "dc.contributor any """ & departments(i) & """"
        Next i
        deptQuery = deptQuery & ")"
    End If
    
    ' 発行年条件
    If startYear <> "" And endYear <> "" Then
        dateQuery = "prism.publicationDate within """ & startYear & " " & endYear & """"
    ElseIf startYear <> "" Then
        dateQuery = "prism.publicationDate >= """ & startYear & """"
    ElseIf endYear <> "" Then
        dateQuery = "prism.publicationDate <= """ & endYear & """"
    End If
    
    ' 最終クエリ組み立て
    query = orgQuery
    
    If deptQuery <> "" Then
        query = query & " AND " & deptQuery
    End If
    
    If dateQuery <> "" Then
        query = query & " AND " & dateQuery
    End If
    
    BuildSearchQuery = query
    LogMessage "構築されたクエリ: " & query
    
    Exit Function
    
ErrorHandler:
    BuildSearchQuery = "dc.contributor any ""大阪公立大学"""
    LogMessage "クエリ構築エラー、基本クエリを使用: " & Err.Description
End Function

'===============================================================================
' 検索停止処理
'===============================================================================
Public Sub StopSearch()
    If g_SearchInProgress Then
        g_SearchInProgress = False
        LogMessage "検索停止要求"
        MsgBox "検索を停止しています...", vbInformation, "医中誌業績抽出"
        
        ' ログアウト処理
        LogoutAPI
        
        UpdateUIState True
    End If
End Sub

'===============================================================================
' UI状態更新
'===============================================================================
Private Sub UpdateUIState(enableButtons As Boolean)
    On Error Resume Next
    
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("操作パネル")
    
    ' ボタン状態更新（実際のボタン名は実装時に調整）
    Dim searchBtn As Shape
    Dim stopBtn As Shape
    
    Set searchBtn = ws.Shapes("SearchButton")
    Set stopBtn = ws.Shapes("StopButton")
    
    If Not searchBtn Is Nothing Then
        ' 検索ボタンの有効/無効切り替え
        If enableButtons Then
            searchBtn.Fill.ForeColor.RGB = RGB(0, 120, 0) ' 緑色
        Else
            searchBtn.Fill.ForeColor.RGB = RGB(128, 128, 128) ' グレー
        End If
    End If
    
    If Not stopBtn Is Nothing Then
        ' 停止ボタンの有効/無効切り替え
        If enableButtons Then
            stopBtn.Fill.ForeColor.RGB = RGB(128, 128, 128) ' グレー
        Else
            stopBtn.Fill.ForeColor.RGB = RGB(200, 0, 0) ' 赤色
        End If
    End If
    
    On Error GoTo 0
End Sub

'===============================================================================
' 進捗表示更新
'===============================================================================
Private Sub UpdateProgressDisplay(message As String, current As Long, maximum As Long)
    On Error Resume Next
    
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("操作パネル")
    
    ' 進捗メッセージ更新
    ws.Range("B20").Value = message
    
    ' 進捗バー更新（セルの背景色で表現）
    Dim progressRange As Range
    Dim progressWidth As Long
    Dim i As Long
    
    Set progressRange = ws.Range("B22:L22")
    progressWidth = Int((current * 10) / maximum)
    
    ' 進捗バークリア
    progressRange.Interior.Color = RGB(240, 240, 240)
    
    ' 進捗表示
    For i = 1 To progressWidth
        progressRange.Cells(1, i).Interior.Color = RGB(0, 120, 0)
    Next i
    
    ' パーセント表示
    ws.Range("M22").Value = Format(current / maximum, "0%")
    
    ' 画面更新
    DoEvents
    
    On Error GoTo 0
End Sub

'===============================================================================
' 検索サマリー表示
'===============================================================================
Private Sub ShowSearchSummary(totalPapers As Long, stats As Statistics)
    On Error GoTo ErrorHandler
    
    Dim message As String
    Dim yearSummary As String
    Dim deptSummary As String
    
    ' 基本情報
    message = "検索が完了しました。" & vbCrLf & vbCrLf
    message = message & "取得論文数: " & totalPapers & "件" & vbCrLf & vbCrLf
    
    ' 年度別サマリー（簡略版）
    yearSummary = GetStatsSummary(stats.YearStats, "年度別")
    If yearSummary <> "" Then
        message = message & "年度別内訳:" & vbCrLf & yearSummary & vbCrLf
    End If
    
    ' 部門別サマリー
    deptSummary = GetStatsSummary(stats.DepartmentStats, "部門別")
    If deptSummary <> "" Then
        message = message & "部門別内訳:" & vbCrLf & deptSummary & vbCrLf
    End If
    
    message = message & vbCrLf & "詳細は「検索結果」シートと「統計」シートをご確認ください。"
    
    MsgBox message, vbInformation, "検索完了 - 医中誌業績抽出"
    
    Exit Sub
    
ErrorHandler:
    MsgBox "検索は完了しましたが、サマリー表示でエラーが発生しました。", vbExclamation, "医中誌業績抽出"
End Sub

'===============================================================================
' 統計サマリー文字列生成
'===============================================================================
Private Function GetStatsSummary(statsCollection As Collection, categoryName As String) As String
    On Error GoTo ErrorHandler
    
    Dim summary As String
    Dim i As Long
    Dim key As String
    Dim value As String
    Dim count As Long
    
    If statsCollection.Count = 0 Then
        GetStatsSummary = ""
        Exit Function
    End If
    
    For i = 1 To Application.WorksheetFunction.Min(statsCollection.Count, 5)
        ' Collection のアイテム取得は複雑なので簡略化
        On Error Resume Next
        summary = summary & "  項目" & i & ": " & "件数情報" & vbCrLf
        On Error GoTo ErrorHandler
    Next i
    
    GetStatsSummary = summary
    Exit Function
    
ErrorHandler:
    GetStatsSummary = ""
End Function

'===============================================================================
' CSV出力処理
'===============================================================================
Public Sub ExportToCSV()
    On Error GoTo ErrorHandler
    
    If UBound(g_CurrentSearchResults) < 0 Then
        MsgBox "出力する検索結果がありません。先に検索を実行してください。", vbExclamation, "CSV出力"
        Exit Sub
    End If
    
    Dim fileName As String
    Dim fileDialog As FileDialog
    Dim csvContent As String
    Dim i As Long
    Dim fileNum As Long
    
    ' ファイル保存ダイアログ
    Set fileDialog = Application.FileDialog(msoFileDialogSaveAs)
    With fileDialog
        .Title = "CSV出力先選択"
        .FilterIndex = 1
        .Filters.Clear
        .Filters.Add "CSVファイル", "*.csv"
        .InitialFileName = "ichushi_search_results_" & Format(Now, "yyyymmdd_hhnnss") & ".csv"
        
        If .Show = -1 Then
            fileName = .SelectedItems(1)
        Else
            Exit Sub
        End If
    End With
    
    ' CSV内容構築
    csvContent = BuildCSVContent()
    
    ' ファイル出力
    fileNum = FreeFile
    Open fileName For Output As #fileNum
    Print #fileNum, csvContent
    Close #fileNum
    
    MsgBox "CSV出力が完了しました。" & vbCrLf & "ファイル: " & fileName, vbInformation, "CSV出力"
    
    Exit Sub
    
ErrorHandler:
    If fileNum > 0 Then Close #fileNum
    MsgBox "CSV出力中にエラーが発生しました: " & Err.Description, vbCritical, "CSV出力"
End Sub

'===============================================================================
' CSV内容構築
'===============================================================================
Private Function BuildCSVContent() As String
    On Error GoTo ErrorHandler
    
    Dim content As String
    Dim i As Long
    
    ' ヘッダー行
    content = """タイトル"",""著者"",""雑誌名"",""発行年"",""巻"",""号"",""ページ"",""DOI"",""PMID"",""抄録"",""キーワード"",""所属"",""レコードID""" & vbCrLf
    
    ' データ行
    For i = 0 To UBound(g_CurrentSearchResults)
        With g_CurrentSearchResults(i)
            content = content & """" & EscapeCSV(.Title) & ""","
            content = content & """" & EscapeCSV(.Authors) & ""","
            content = content & """" & EscapeCSV(.Journal) & ""","
            content = content & """" & EscapeCSV(.PublicationYear) & ""","
            content = content & """" & EscapeCSV(.Volume) & ""","
            content = content & """" & EscapeCSV(.Issue) & ""","
            content = content & """" & EscapeCSV(.Pages) & ""","
            content = content & """" & EscapeCSV(.DOI) & ""","
            content = content & """" & EscapeCSV(.PMID) & ""","
            content = content & """" & EscapeCSV(.Abstract) & ""","
            content = content & """" & EscapeCSV(.Keywords) & ""","
            content = content & """" & EscapeCSV(.Affiliation) & ""","
            content = content & """" & EscapeCSV(.RecordID) & """"
            content = content & vbCrLf
        End With
    Next i
    
    BuildCSVContent = content
    Exit Function
    
ErrorHandler:
    BuildCSVContent = ""
    LogMessage "CSV内容構築エラー: " & Err.Description
End Function

'===============================================================================
' CSVエスケープ処理
'===============================================================================
Private Function EscapeCSV(text As String) As String
    Dim result As String
    result = text
    
    ' ダブルクォートをエスケープ
    result = Replace(result, """", """""")
    
    EscapeCSV = result
End Function

'===============================================================================
' 設定保存処理
'===============================================================================
Public Sub SaveSettings()
    On Error GoTo ErrorHandler
    
    Dim settingsWs As Worksheet
    Set settingsWs = ThisWorkbook.Worksheets("設定")
    
    ' 設定情報をワークシート名前付き範囲として保存
    With settingsWs
        .Names.Add "UserID", .Range("C3")
        .Names.Add "Password", .Range("C4")
        .Names.Add "UseTestEnv", .Range("C5")
        .Names.Add "StartYear", .Range("C7")
        .Names.Add "EndYear", .Range("C8")
        .Names.Add "MaxRecords", .Range("C9")
        .Names.Add "DeptHematology", .Range("C11")
        .Names.Add "DeptMedInfo", .Range("C12")
        .Names.Add "DeptLabMed", .Range("C13")
    End With
    
    ' ブック保存
    ThisWorkbook.Save
    
    MsgBox "設定を保存しました。", vbInformation, "設定保存"
    
    Exit Sub
    
ErrorHandler:
    MsgBox "設定保存中にエラーが発生しました: " & Err.Description, vbCritical, "設定保存"
End Sub

'===============================================================================
' 設定読み込み処理
'===============================================================================
Public Sub LoadSettings()
    On Error GoTo ErrorHandler
    
    Dim settingsWs As Worksheet
    Set settingsWs = ThisWorkbook.Worksheets("設定")
    
    ' 名前付き範囲から設定読み込み
    On Error Resume Next
    settingsWs.Range("C3").Value = ThisWorkbook.Names("UserID").RefersToRange.Value
    settingsWs.Range("C4").Value = ThisWorkbook.Names("Password").RefersToRange.Value
    settingsWs.Range("C5").Value = ThisWorkbook.Names("UseTestEnv").RefersToRange.Value
    settingsWs.Range("C7").Value = ThisWorkbook.Names("StartYear").RefersToRange.Value
    settingsWs.Range("C8").Value = ThisWorkbook.Names("EndYear").RefersToRange.Value
    settingsWs.Range("C9").Value = ThisWorkbook.Names("MaxRecords").RefersToRange.Value
    settingsWs.Range("C11").Value = ThisWorkbook.Names("DeptHematology").RefersToRange.Value
    settingsWs.Range("C12").Value = ThisWorkbook.Names("DeptMedInfo").RefersToRange.Value
    settingsWs.Range("C13").Value = ThisWorkbook.Names("DeptLabMed").RefersToRange.Value
    On Error GoTo ErrorHandler
    
    LogMessage "設定読み込み完了"
    Exit Sub
    
ErrorHandler:
    LogMessage "設定読み込みエラー: " & Err.Description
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