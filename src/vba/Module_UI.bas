Attribute VB_Name = "Module_UI"
Option Explicit

' ============================================================================
' 医中誌SRU API業績抽出システム
' Module_UI - ユーザーインターフェース・イベント処理
' ============================================================================

' 進捗表示用の変数
Private m_progressForm As Object
Private m_isProcessing As Boolean

' ============================================================================
' 公開関数・イベントハンドラー
' ============================================================================

' メイン検索実行ボタンのイベントハンドラー
Public Sub ExecuteSearch()
    On Error GoTo ErrorHandler
    
    If m_isProcessing Then
        MsgBox "処理中です。しばらくお待ちください。", vbInformation
        Exit Sub
    End If
    
    m_isProcessing = True
    
    ' 検索条件の取得
    Dim searchConditions As Dictionary
    Set searchConditions = GetSearchConditions()
    
    ' 入力検証
    If Not ValidateSearchConditions(searchConditions) Then
        m_isProcessing = False
        Exit Sub
    End If
    
    ' CQLクエリの構築
    Dim cqlQuery As String
    cqlQuery = BuildCQLQuery(searchConditions)
    
    Call WriteLog("Starting search execution. Query: " & cqlQuery, "INFO")
    
    ' UIの無効化
    Call DisableUI()
    
    ' プログレスバーの初期化
    Call InitializeProgress()
    
    Try:
        ' メイン処理の実行
        Call Module_DataProcessor.ProcessSearchAndOutput(cqlQuery)
        
        ' 統計分析シートの更新
        Call RefreshStatisticsSheet()
        
        ' 結果表示
        Call ShowResults()
        
    Finally:
        ' UIの有効化
        Call EnableUI()
        Call FinalizeProgress()
        m_isProcessing = False
    End Try
    
    Exit Sub
    
ErrorHandler:
    Call EnableUI()
    Call FinalizeProgress()
    m_isProcessing = False
    
    Call WriteLog("Search execution error: " & Err.Description, "ERROR")
    MsgBox "検索実行中にエラーが発生しました:" & vbCrLf & Err.Description, vbCritical, "エラー"
End Sub

' 接続テストボタンのイベントハンドラー
Public Sub TestAPIConnection()
    On Error GoTo ErrorHandler
    
    Call ShowMessage("API接続をテストしています...", "情報")
    
    Dim isConnected As Boolean
    isConnected = Module_APIConnection.TestConnection()
    
    If isConnected Then
        Call ShowMessage("API接続テストが成功しました。", "成功")
    Else
        Call ShowMessage("API接続テストが失敗しました。設定を確認してください。", "警告")
    End If
    
    Exit Sub
    
ErrorHandler:
    Call WriteLog("API connection test error: " & Err.Description, "ERROR")
    MsgBox "接続テスト中にエラーが発生しました:" & vbCrLf & Err.Description, vbCritical, "エラー"
End Sub

' CSV出力ボタンのイベントハンドラー
Public Sub ExportToCSV()
    On Error GoTo ErrorHandler
    
    Dim ws As Worksheet
    Set ws = GetWorksheet("検索結果シート")
    
    ' データの存在確認
    If ws.Cells(2, 1).Value = "" Then
        MsgBox "出力するデータがありません。先に検索を実行してください。", vbInformation
        Exit Sub
    End If
    
    ' データをコレクションに変換してCSV出力
    Dim records As Collection
    Set records = ConvertWorksheetToRecords(ws)
    
    Call Module_DataProcessor.OutputToCSV(records)
    
    Exit Sub
    
ErrorHandler:
    Call WriteLog("CSV export error: " & Err.Description, "ERROR")
    MsgBox "CSV出力中にエラーが発生しました:" & vbCrLf & Err.Description, vbCritical, "エラー"
End Sub

' グラフ更新ボタンのイベントハンドラー
Public Sub RefreshCharts()
    On Error GoTo ErrorHandler
    
    Call ShowMessage("グラフを更新しています...", "情報")
    Call RefreshStatisticsSheet()
    Call ShowMessage("グラフの更新が完了しました。", "完了")
    
    Exit Sub
    
ErrorHandler:
    Call WriteLog("Chart refresh error: " & Err.Description, "ERROR")
    MsgBox "グラフ更新中にエラーが発生しました:" & vbCrLf & Err.Description, vbCritical, "エラー"
End Sub

' 設定リセットボタンのイベントハンドラー
Public Sub ResetSettings()
    If MsgBox("設定をデフォルト値にリセットしますか？", vbQuestion + vbYesNo, "設定リセット") = vbYes Then
        Call InitializeDefaultSettings()
        MsgBox "設定がリセットされました。", vbInformation
    End If
End Sub

' ============================================================================
' 検索条件処理
' ============================================================================

' 検索条件の取得
Private Function GetSearchConditions() As Dictionary
    Dim conditions As Dictionary
    Set conditions = New Dictionary
    
    Dim controlSheet As Worksheet
    Set controlSheet = GetWorksheet("操作パネル")
    
    With controlSheet
        ' 基本検索条件
        conditions("InstitutionName") = Trim(.Range("B3").Value)
        conditions("StartYear") = Trim(.Range("B4").Value)
        conditions("EndYear") = Trim(.Range("B5").Value)
        conditions("AuthorFilter") = Trim(.Range("B6").Value)
        
        ' 詳細条件（オプション）
        conditions("SubjectFilter") = Trim(.Range("B8").Value)
        conditions("JournalFilter") = Trim(.Range("B9").Value)
        conditions("LanguageFilter") = Trim(.Range("B10").Value)
    End With
    
    Set GetSearchConditions = conditions
End Function

' 検索条件の検証
Private Function ValidateSearchConditions(conditions As Dictionary) As Boolean
    ' 機関名の必須チェック
    If Len(conditions("InstitutionName")) = 0 Then
        MsgBox "機関名を入力してください。", vbExclamation, "入力エラー"
        ValidateSearchConditions = False
        Exit Function
    End If
    
    ' 年の妥当性チェック
    Dim startYear As Long, endYear As Long
    
    If IsNumeric(conditions("StartYear")) Then
        startYear = CLng(conditions("StartYear"))
    Else
        MsgBox "開始年は数値で入力してください。", vbExclamation, "入力エラー"
        ValidateSearchConditions = False
        Exit Function
    End If
    
    If IsNumeric(conditions("EndYear")) Then
        endYear = CLng(conditions("EndYear"))
    Else
        MsgBox "終了年は数値で入力してください。", vbExclamation, "入力エラー"
        ValidateSearchConditions = False
        Exit Function
    End If
    
    ' 年の範囲チェック
    If startYear < 1900 Or startYear > Year(Date) + 1 Then
        MsgBox "開始年は1900年から" & (Year(Date) + 1) & "年の間で入力してください。", vbExclamation, "入力エラー"
        ValidateSearchConditions = False
        Exit Function
    End If
    
    If endYear < 1900 Or endYear > Year(Date) + 1 Then
        MsgBox "終了年は1900年から" & (Year(Date) + 1) & "年の間で入力してください。", vbExclamation, "入力エラー"
        ValidateSearchConditions = False
        Exit Function
    End If
    
    If startYear > endYear Then
        MsgBox "開始年は終了年より前の年を入力してください。", vbExclamation, "入力エラー"
        ValidateSearchConditions = False
        Exit Function
    End If
    
    ' 検索期間の範囲チェック（パフォーマンス考慮）
    If endYear - startYear > 10 Then
        If MsgBox("検索期間が10年を超えています。処理に時間がかかる可能性がありますが続行しますか？", _
                  vbQuestion + vbYesNo, "確認") = vbNo Then
            ValidateSearchConditions = False
            Exit Function
        End If
    End If
    
    ValidateSearchConditions = True
End Function

' CQLクエリの構築
Private Function BuildCQLQuery(conditions As Dictionary) As String
    Dim queryParts As Collection
    Set queryParts = New Collection
    
    ' 機関名条件
    Dim institutionQuery As String
    institutionQuery = "jamas.affiliation all """ & EscapeCQL(conditions("InstitutionName")) & """"
    queryParts.Add institutionQuery
    
    ' 期間条件
    If conditions("StartYear") = conditions("EndYear") Then
        queryParts.Add "dc.date = """ & conditions("StartYear") & """"
    Else
        queryParts.Add "dc.date >= """ & conditions("StartYear") & """ AND dc.date <= """ & conditions("EndYear") & """"
    End If
    
    ' 著者フィルター
    If Len(conditions("AuthorFilter")) > 0 Then
        queryParts.Add "dc.creator all """ & EscapeCQL(conditions("AuthorFilter")) & """"
    End If
    
    ' 主題フィルター
    If Len(conditions("SubjectFilter")) > 0 Then
        queryParts.Add "dc.subject any """ & EscapeCQL(conditions("SubjectFilter")) & """"
    End If
    
    ' 雑誌フィルター
    If Len(conditions("JournalFilter")) > 0 Then
        queryParts.Add "dc.publisher all """ & EscapeCQL(conditions("JournalFilter")) & """"
    End If
    
    ' 言語フィルター
    If Len(conditions("LanguageFilter")) > 0 And conditions("LanguageFilter") <> "全て" Then
        queryParts.Add "dc.language = """ & conditions("LanguageFilter") & """"
    End If
    
    ' クエリの結合
    Dim finalQuery As String
    Dim i As Long
    For i = 1 To queryParts.Count
        If i > 1 Then finalQuery = finalQuery & " AND "
        finalQuery = finalQuery & "(" & queryParts(i) & ")"
    Next i
    
    BuildCQLQuery = finalQuery
End Function

' CQL文字列のエスケープ
Private Function EscapeCQL(text As String) As String
    ' CQLで特別な意味を持つ文字をエスケープ
    text = Replace(text, """", """""")
    text = Replace(text, "\", "\\")
    EscapeCQL = text
End Function

' ============================================================================
' UI制御関数
' ============================================================================

' UIの無効化
Private Sub DisableUI()
    Dim controlSheet As Worksheet
    Set controlSheet = GetWorksheet("操作パネル")
    
    ' ボタンの無効化
    Call SetButtonEnabled(controlSheet, "ExecuteButton", False)
    Call SetButtonEnabled(controlSheet, "TestButton", False)
    Call SetButtonEnabled(controlSheet, "ExportButton", False)
    
    ' 入力フィールドの無効化
    controlSheet.Protect Password:="", DrawingObjects:=False, Contents:=True, Scenarios:=False, _
                        UserInterfaceOnly:=True, AllowFormattingCells:=True, AllowFormattingRows:=True
    
    Application.ScreenUpdating = False
End Sub

' UIの有効化
Private Sub EnableUI()
    Dim controlSheet As Worksheet
    Set controlSheet = GetWorksheet("操作パネル")
    
    ' 保護の解除
    controlSheet.Unprotect
    
    ' ボタンの有効化
    Call SetButtonEnabled(controlSheet, "ExecuteButton", True)
    Call SetButtonEnabled(controlSheet, "TestButton", True)
    Call SetButtonEnabled(controlSheet, "ExportButton", True)
    
    Application.ScreenUpdating = True
End Sub

' ボタンの有効/無効切り替え
Private Sub SetButtonEnabled(ws As Worksheet, buttonName As String, enabled As Boolean)
    On Error Resume Next
    Dim btn As Shape
    Set btn = ws.Shapes(buttonName)
    If Not btn Is Nothing Then
        btn.OnAction = IIf(enabled, btn.OnAction, "")
        ' ボタンの色で視覚的に有効/無効を表現
        If enabled Then
            btn.Fill.ForeColor.RGB = RGB(79, 129, 189)  ' 青色
        Else
            btn.Fill.ForeColor.RGB = RGB(150, 150, 150) ' グレー
        End If
    End If
    On Error GoTo 0
End Sub

' ============================================================================
' 進捗表示関数
' ============================================================================

' 進捗表示の初期化
Private Sub InitializeProgress()
    Dim controlSheet As Worksheet
    Set controlSheet = GetWorksheet("操作パネル")
    
    ' 進捗バーの表示エリアを初期化
    controlSheet.Range("B12").Value = "準備中..."
    controlSheet.Range("C12").Value = "0%"
    
    ' 進捗バーの描画（簡易版）
    Call DrawProgressBar(controlSheet, 0)
End Sub

' 進捗の更新
Public Sub UpdateProgress(message As String, percentage As Double)
    On Error Resume Next
    
    Dim controlSheet As Worksheet
    Set controlSheet = GetWorksheet("操作パネル")
    
    controlSheet.Range("B12").Value = message
    controlSheet.Range("C12").Value = Format(percentage / 100, "0%")
    
    Call DrawProgressBar(controlSheet, percentage)
    
    Application.StatusBar = message & " - " & Format(percentage / 100, "0%")
    
    DoEvents
    On Error GoTo 0
End Sub

' 進捗表示の終了
Private Sub FinalizeProgress()
    On Error Resume Next
    
    Dim controlSheet As Worksheet
    Set controlSheet = GetWorksheet("操作パネル")
    
    controlSheet.Range("B12").Value = "待機中"
    controlSheet.Range("C12").Value = ""
    
    Application.StatusBar = False
    On Error GoTo 0
End Sub

' 簡易進捗バーの描画
Private Sub DrawProgressBar(ws As Worksheet, percentage As Double)
    On Error Resume Next
    
    ' 進捗バー用のセル範囲
    Dim progressRange As Range
    Set progressRange = ws.Range("D12:M12")
    
    ' 全体をクリア
    progressRange.Interior.Color = RGB(240, 240, 240)
    
    ' 進捗部分を青色で塗りつぶし
    If percentage > 0 Then
        Dim fillCells As Long
        fillCells = Int((percentage / 100) * progressRange.Cells.Count)
        
        If fillCells > 0 Then
            ws.Range(progressRange.Cells(1, 1), progressRange.Cells(1, fillCells)).Interior.Color = RGB(79, 129, 189)
        End If
    End If
    
    On Error GoTo 0
End Sub

' ============================================================================
' 結果表示・統計分析
' ============================================================================

' 検索結果の表示
Private Sub ShowResults()
    Dim resultSheet As Worksheet
    Set resultSheet = GetWorksheet("検索結果シート")
    
    ' 結果シートをアクティブにする
    resultSheet.Activate
    resultSheet.Range("A1").Select
    
    ' 結果サマリーの表示
    Dim recordCount As Long
    recordCount = resultSheet.Cells(Rows.Count, 1).End(xlUp).Row - 1  ' ヘッダー行を除く
    
    If recordCount > 0 Then
        MsgBox recordCount & "件のレコードが取得されました。" & vbCrLf & _
               "検索結果シートで詳細を確認してください。", _
               vbInformation, "検索完了"
    Else
        MsgBox "該当するレコードが見つかりませんでした。" & vbCrLf & _
               "検索条件を変更して再度実行してください。", _
               vbInformation, "検索完了"
    End If
End Sub

' 統計分析シートの更新
Public Sub RefreshStatisticsSheet()
    On Error GoTo ErrorHandler
    
    Dim statsSheet As Worksheet
    Set statsSheet = GetWorksheet("統計分析シート")
    
    Dim resultSheet As Worksheet
    Set resultSheet = GetWorksheet("検索結果シート")
    
    ' データの存在確認
    If resultSheet.Cells(2, 1).Value = "" Then
        Call ClearStatisticsSheet(statsSheet)
        Exit Sub
    End If
    
    ' 統計データの生成
    Call GenerateYearlyStatistics(resultSheet, statsSheet)
    Call GenerateAuthorStatistics(resultSheet, statsSheet)
    Call GenerateJournalStatistics(resultSheet, statsSheet)
    Call GenerateAffiliationStatistics(resultSheet, statsSheet)
    
    ' グラフの更新
    Call UpdateStatisticsCharts(statsSheet)
    
    Exit Sub
    
ErrorHandler:
    Call WriteLog("Statistics refresh error: " & Err.Description, "ERROR")
    MsgBox "統計分析の更新中にエラーが発生しました:" & vbCrLf & Err.Description, vbCritical, "エラー"
End Sub

' 年別統計の生成
Private Sub GenerateYearlyStatistics(resultSheet As Worksheet, statsSheet As Worksheet)
    Dim yearData As Dictionary
    Set yearData = New Dictionary
    
    ' データの集計
    Dim lastRow As Long
    lastRow = resultSheet.Cells(Rows.Count, 4).End(xlUp).Row  ' 発行年列
    
    Dim i As Long
    For i = 2 To lastRow  ' ヘッダー行をスキップ
        Dim year As String
        year = CStr(resultSheet.Cells(i, 4).Value)  ' 発行年
        
        If IsNumeric(year) And Len(year) = 4 Then
            If yearData.Exists(year) Then
                yearData(year) = yearData(year) + 1
            Else
                yearData.Add year, 1
            End If
        End If
    Next i
    
    ' 統計シートへの出力
    Call WriteStatisticsToSheet(statsSheet, yearData, "A2", "年別発表件数")
End Sub

' 著者別統計の生成（上位10位）
Private Sub GenerateAuthorStatistics(resultSheet As Worksheet, statsSheet As Worksheet)
    Dim authorData As Dictionary
    Set authorData = New Dictionary
    
    Dim lastRow As Long
    lastRow = resultSheet.Cells(Rows.Count, 2).End(xlUp).Row  ' 著者列
    
    Dim i As Long
    For i = 2 To lastRow
        Dim authorsStr As String
        authorsStr = CStr(resultSheet.Cells(i, 2).Value)  ' 著者
        
        ' セミコロンで分割して各著者をカウント
        Dim authors As Variant
        authors = Split(authorsStr, ";")
        
        Dim j As Long
        For j = 0 To UBound(authors)
            Dim author As String
            author = Trim(authors(j))
            
            If Len(author) > 0 Then
                If authorData.Exists(author) Then
                    authorData(author) = authorData(author) + 1
                Else
                    authorData.Add author, 1
                End If
            End If
        Next j
    Next i
    
    ' 上位10位の抽出
    Dim topAuthors As Dictionary
    Set topAuthors = GetTopNFromDictionary(authorData, 10)
    
    Call WriteStatisticsToSheet(statsSheet, topAuthors, "E2", "著者別発表件数（上位10位）")
End Sub

' 雑誌別統計の生成
Private Sub GenerateJournalStatistics(resultSheet As Worksheet, statsSheet As Worksheet)
    Dim journalData As Dictionary
    Set journalData = New Dictionary
    
    Dim lastRow As Long
    lastRow = resultSheet.Cells(Rows.Count, 3).End(xlUp).Row  ' 雑誌名列
    
    Dim i As Long
    For i = 2 To lastRow
        Dim journal As String
        journal = Trim(CStr(resultSheet.Cells(i, 3).Value))
        
        If Len(journal) > 0 Then
            If journalData.Exists(journal) Then
                journalData(journal) = journalData(journal) + 1
            Else
                journalData.Add journal, 1
            End If
        End If
    Next i
    
    ' 上位10位の抽出
    Dim topJournals As Dictionary
    Set topJournals = GetTopNFromDictionary(journalData, 10)
    
    Call WriteStatisticsToSheet(statsSheet, topJournals, "I2", "雑誌別発表件数（上位10位）")
End Sub

' 所属機関別統計の生成
Private Sub GenerateAffiliationStatistics(resultSheet As Worksheet, statsSheet As Worksheet)
    Dim affiliationData As Dictionary
    Set affiliationData = New Dictionary
    
    Dim lastRow As Long
    lastRow = resultSheet.Cells(Rows.Count, 10).End(xlUp).Row  ' 所属機関列
    
    Dim i As Long
    For i = 2 To lastRow
        Dim affiliationsStr As String
        affiliationsStr = CStr(resultSheet.Cells(i, 10).Value)
        
        ' セミコロンで分割
        Dim affiliations As Variant
        affiliations = Split(affiliationsStr, ";")
        
        Dim j As Long
        For j = 0 To UBound(affiliations)
            Dim affiliation As String
            affiliation = Trim(affiliations(j))
            
            If Len(affiliation) > 0 Then
                If affiliationData.Exists(affiliation) Then
                    affiliationData(affiliation) = affiliationData(affiliation) + 1
                Else
                    affiliationData.Add affiliation, 1
                End If
            End If
        Next j
    Next i
    
    Dim topAffiliations As Dictionary
    Set topAffiliations = GetTopNFromDictionary(affiliationData, 10)
    
    Call WriteStatisticsToSheet(statsSheet, topAffiliations, "M2", "所属機関別発表件数（上位10位）")
End Sub

' ============================================================================
' ユーティリティ関数
' ============================================================================

' メッセージの表示
Private Sub ShowMessage(message As String, title As String)
    Dim controlSheet As Worksheet
    Set controlSheet = GetWorksheet("操作パネル")
    
    controlSheet.Range("B13").Value = Format(Now, "hh:mm:ss") & " - " & message
    DoEvents
End Sub

' ワークシートからレコードコレクションへの変換
Private Function ConvertWorksheetToRecords(ws As Worksheet) As Collection
    Dim records As Collection
    Set records = New Collection
    
    Dim lastRow As Long
    lastRow = ws.Cells(Rows.Count, 1).End(xlUp).Row
    
    Dim i As Long
    For i = 2 To lastRow  ' ヘッダー行をスキップ
        Dim record As Dictionary
        Set record = New Dictionary
        
        record("Title") = ws.Cells(i, 1).Value
        record("AuthorsString") = ws.Cells(i, 2).Value
        record("Publisher") = ws.Cells(i, 3).Value
        record("PublicationYear") = ws.Cells(i, 4).Value
        record("Volume") = ws.Cells(i, 5).Value
        record("Issue") = ws.Cells(i, 6).Value
        record("PageRange") = ws.Cells(i, 7).Value
        record("DOI") = ws.Cells(i, 8).Value
        record("PMID") = ws.Cells(i, 9).Value
        record("AffiliationsString") = ws.Cells(i, 10).Value
        record("SubjectsString") = ws.Cells(i, 11).Value
        record("Language") = ws.Cells(i, 12).Value
        
        records.Add record
    Next i
    
    Set ConvertWorksheetToRecords = records
End Function

' 辞書から上位N項目を取得
Private Function GetTopNFromDictionary(dict As Dictionary, n As Long) As Dictionary
    ' 簡易的な実装（完全なソートではない）
    Dim result As Dictionary
    Set result = New Dictionary
    
    Dim keys As Variant
    keys = dict.Keys
    
    Dim values As Variant
    values = dict.Items
    
    ' バブルソート（小規模データ用）
    Dim i As Long, j As Long
    For i = 0 To UBound(keys) - 1
        For j = i + 1 To UBound(keys)
            If CLng(values(i)) < CLng(values(j)) Then
                ' 値の交換
                Dim tempValue As Variant
                tempValue = values(i)
                values(i) = values(j)
                values(j) = tempValue
                
                ' キーの交換
                Dim tempKey As Variant
                tempKey = keys(i)
                keys(i) = keys(j)
                keys(j) = tempKey
            End If
        Next j
    Next i
    
    ' 上位N項目を取得
    Dim count As Long
    count = Application.WorksheetFunction.Min(n, UBound(keys) + 1)
    
    For i = 0 To count - 1
        result.Add keys(i), values(i)
    Next i
    
    Set GetTopNFromDictionary = result
End Function

' 統計データをシートに書き込み
Private Sub WriteStatisticsToSheet(ws As Worksheet, data As Dictionary, startCell As String, title As String)
    Dim startRow As Long, startCol As Long
    startRow = ws.Range(startCell).Row
    startCol = ws.Range(startCell).Column
    
    ' タイトル
    ws.Cells(startRow - 1, startCol).Value = title
    ws.Cells(startRow - 1, startCol).Font.Bold = True
    
    ' ヘッダー
    ws.Cells(startRow, startCol).Value = "項目"
    ws.Cells(startRow, startCol + 1).Value = "件数"
    
    ' データ
    Dim keys As Variant
    keys = data.Keys
    
    Dim i As Long
    For i = 0 To UBound(keys)
        ws.Cells(startRow + 1 + i, startCol).Value = keys(i)
        ws.Cells(startRow + 1 + i, startCol + 1).Value = data(keys(i))
    Next i
End Sub

' 統計シートのクリア
Private Sub ClearStatisticsSheet(ws As Worksheet)
    ws.Cells.Clear
    
    ' 基本的な見出しを追加
    ws.Cells(1, 1).Value = "統計分析結果"
    ws.Cells(1, 1).Font.Bold = True
    ws.Cells(1, 1).Font.Size = 14
    
    ws.Cells(3, 1).Value = "検索結果データがありません。"
    ws.Cells(3, 1).Font.Italic = True
End Sub

' グラフの更新
Private Sub UpdateStatisticsCharts(ws As Worksheet)
    On Error Resume Next
    
    ' 既存のグラフを削除
    Dim chart As ChartObject
    For Each chart In ws.ChartObjects
        chart.Delete
    Next chart
    
    ' 年別統計グラフの作成
    Call CreateYearlyChart(ws)
    
    On Error GoTo 0
End Sub

' 年別統計グラフの作成
Private Sub CreateYearlyChart(ws As Worksheet)
    On Error Resume Next
    
    ' データ範囲の確認
    Dim dataRange As Range
    Set dataRange = ws.Range("A2:B20")  ' 最大20年分
    
    If ws.Cells(2, 1).Value <> "" Then
        ' グラフの作成
        Dim chartObj As ChartObject
        Set chartObj = ws.ChartObjects.Add(Left:=50, Top:=200, Width:=400, Height:=250)
        
        With chartObj.chart
            .SetSourceData dataRange
            .ChartType = xlColumnClustered
            .HasTitle = True
            .ChartTitle.Text = "年別発表件数"
            .Axes(xlCategory).HasTitle = True
            .Axes(xlCategory).AxisTitle.Text = "年"
            .Axes(xlValue).HasTitle = True
            .Axes(xlValue).AxisTitle.Text = "件数"
        End With
    End If
    
    On Error GoTo 0
End Sub