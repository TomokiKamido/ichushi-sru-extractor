# API仕様書

## 医中誌SRU API概要

### SRU（Search/Retrieve via URL）について

SRUは、Z39.50のウェブサービス版として開発された、検索・取得プロトコルです。医中誌（医学中央雑誌）では、このSRU APIを通じて書誌データを検索・取得することができます。

### エンドポイント

```
https://api.jamas.or.jp/sru
```

### サポートされている操作

| 操作 | 説明 |
|------|------|
| `searchRetrieve` | 検索とレコード取得 |
| `explain` | サーバー情報・設定の取得 |

## CQLクエリ仕様

### CQL（Contextual Query Language）基本構文

医中誌SRU APIでは、CQLを使用して検索条件を指定します。

#### 基本的な検索構文

```cql
field relation term
```

例：
```cql
dc.title = "心筋梗塞"
```

#### 演算子

| 演算子 | 説明 | 例 |
|--------|------|-----|
| `AND` | 論理積 | `dc.title = "心筋梗塞" AND dc.creator = "田中"` |
| `OR` | 論理和 | `dc.title = "心筋梗塞" OR dc.title = "狭心症"` |
| `NOT` | 否定 | `dc.title = "心筋梗塞" NOT dc.title = "動物"` |

#### 関係演算子

| 関係演算子 | 説明 | 使用例 |
|------------|------|---------|
| `=` | 完全一致 | `dc.creator = "田中太郎"` |
| `exact` | 完全一致（明示的） | `dc.title exact "心筋梗塞の治療"` |
| `all` | すべての語を含む | `dc.title all "心筋梗塞 治療"` |
| `any` | いずれかの語を含む | `dc.title any "心筋梗塞 狭心症"` |

### 検索フィールド

#### Dublin Coreフィールド

| フィールド | 説明 | 例 |
|------------|------|-----|
| `dc.title` | タイトル | `dc.title = "心筋梗塞"` |
| `dc.creator` | 著者 | `dc.creator = "田中"` |
| `dc.subject` | 主題・キーワード | `dc.subject = "循環器"` |
| `dc.date` | 発行日 | `dc.date = "2023"` |
| `dc.publisher` | 出版者・雑誌名 | `dc.publisher = "日本循環器学会誌"` |
| `dc.identifier` | 識別子（DOI等） | `dc.identifier = "10.1000/example"` |

#### 医中誌固有フィールド

| フィールド | 説明 | 例 |
|------------|------|-----|
| `jamas.affiliation` | 著者所属 | `jamas.affiliation = "東京大学"` |
| `jamas.journal` | 雑誌名 | `jamas.journal = "日本内科学会雑誌"` |
| `jamas.volume` | 巻 | `jamas.volume = "112"` |
| `jamas.issue` | 号 | `jamas.issue = "3"` |
| `jamas.pages` | ページ | `jamas.pages = "123-130"` |

### 高度な検索例

#### 期間指定検索
```cql
dc.date >= "2020" AND dc.date <= "2023"
```

#### 機関指定検索
```cql
jamas.affiliation all "東京大学 医学部"
```

#### 複合条件検索
```cql
dc.title any "心筋梗塞 狭心症" AND 
jamas.affiliation = "東京大学" AND 
dc.date >= "2020"
```

## リクエスト仕様

### HTTPメソッド

```
GET https://api.jamas.or.jp/sru
```

### リクエストパラメーター

#### 必須パラメーター

| パラメーター | 説明 | 例 |
|--------------|------|-----|
| `operation` | 実行する操作 | `searchRetrieve` |
| `version` | SRUバージョン | `1.2` |
| `query` | CQLクエリ文字列 | `dc.title = "心筋梗塞"` |

#### オプションパラメーター

| パラメーター | 説明 | デフォルト値 | 例 |
|--------------|------|-------------|-----|
| `startRecord` | 開始レコード番号 | 1 | `1` |
| `maximumRecords` | 最大取得レコード数 | 10 | `100` |
| `recordSchema` | レコードスキーマ | `dc` | `oai_dc` |
| `recordPacking` | レコード形式 | `xml` | `xml` |
| `sortKeys` | ソートキー | なし | `dc.date/sort.descending` |

### リクエスト例

```http
GET https://api.jamas.or.jp/sru?operation=searchRetrieve&version=1.2&query=dc.title%20=%20%22心筋梗塞%22&startRecord=1&maximumRecords=50&recordSchema=oai_dc
```

## レスポンス仕様

### XMLスキーマ

医中誌SRU APIは、以下のXMLスキーマでレスポンスを返します：

- **SRU Response Schema**: 標準SRUレスポンス形式
- **OAIDC Schema**: Dublin Core メタデータ形式
- **PRISM Schema**: 雑誌記事メタデータ拡張形式

### レスポンス構造

```xml
<?xml version="1.0" encoding="UTF-8"?>
<srw:searchRetrieveResponse 
    xmlns:srw="http://www.loc.gov/zing/srw/">
    <srw:version>1.2</srw:version>
    <srw:numberOfRecords>156</srw:numberOfRecords>
    <srw:records>
        <srw:record>
            <srw:recordSchema>oai_dc</srw:recordSchema>
            <srw:recordPacking>xml</srw:recordPacking>
            <srw:recordData>
                <oai_dc:dc xmlns:oai_dc="http://www.openarchives.org/OAI/2.0/oai_dc/"
                          xmlns:dc="http://purl.org/dc/elements/1.1/">
                    <dc:title>心筋梗塞の早期診断と治療</dc:title>
                    <dc:creator>田中 太郎</dc:creator>
                    <dc:creator>佐藤 花子</dc:creator>
                    <dc:subject>心筋梗塞</dc:subject>
                    <dc:subject>早期診断</dc:subject>
                    <dc:date>2023</dc:date>
                    <dc:publisher>日本循環器学会誌</dc:publisher>
                    <dc:identifier>doi:10.1000/example123</dc:identifier>
                </oai_dc:dc>
            </srw:recordData>
        </srw:record>
    </srw:records>
</srw:searchRetrieveResponse>
```

### メタデータフィールド詳細

#### Dublin Core要素

| 要素 | 説明 | 出現頻度 | 例 |
|------|------|----------|-----|
| `dc:title` | 論文タイトル | 必須 | `心筋梗塞の早期診断と治療` |
| `dc:creator` | 著者名 | 必須 | `田中 太郎` |
| `dc:subject` | キーワード・主題 | オプション | `心筋梗塞` |
| `dc:date` | 発行年 | 必須 | `2023` |
| `dc:publisher` | 雑誌名 | 必須 | `日本循環器学会誌` |
| `dc:identifier` | DOI・PMID等 | オプション | `doi:10.1000/example123` |
| `dc:language` | 言語 | オプション | `ja` |
| `dc:type` | 文献タイプ | オプション | `journal article` |

#### 拡張メタデータ（PRISM）

PRISM（Publishing Requirements for Industry Standard Metadata）要素も利用可能：

| 要素 | 説明 | 例 |
|------|------|-----|
| `prism:volume` | 巻 | `112` |
| `prism:number` | 号 | `3` |
| `prism:startingPage` | 開始ページ | `123` |
| `prism:endingPage` | 終了ページ | `130` |

## API制限・制約

### 利用制限

| 項目 | 制限値 | 説明 |
|------|--------|------|
| **1回あたりの最大取得件数** | 100件 | `maximumRecords` の上限 |
| **1日あたりのリクエスト数** | 10,000回 | IP単位での制限 |
| **同時接続数** | 5接続 | 同一IPからの並行リクエスト |
| **リクエスト間隔** | 最低1秒 | 連続リクエストの最小間隔 |

### タイムアウト

| 項目 | 時間 |
|------|------|
| **接続タイムアウト** | 30秒 |
| **読み取りタイムアウト** | 60秒 |

## エラーハンドリング

### HTTPステータスコード

| コード | 説明 | 対処方法 |
|--------|------|----------|
| `200` | 成功 | - |
| `400` | 不正なリクエスト | クエリ構文を確認 |
| `429` | レート制限超過 | リクエスト間隔を空ける |
| `500` | サーバーエラー | 時間をおいて再試行 |
| `503` | サービス利用不可 | メンテナンス中の可能性 |

### SRUエラーレスポンス

```xml
<srw:searchRetrieveResponse>
    <srw:version>1.2</srw:version>
    <srw:diagnostics>
        <diag:diagnostic>
            <diag:code>10</diag:code>
            <diag:message>Query syntax error</diag:message>
            <diag:details>Invalid CQL query</diag:details>
        </diag:diagnostic>
    </srw:diagnostics>
</srw:searchRetrieveResponse>
```

### 主要エラーコード

| コード | メッセージ | 説明 | 対処方法 |
|--------|------------|------|----------|
| `1` | General system error | システムエラー | 管理者に連絡 |
| `10` | Query syntax error | クエリ構文エラー | CQL構文を確認 |
| `15` | Unsupported combination | 非対応の組み合わせ | パラメーター組み合わせを確認 |
| `16` | Unsupported index | 非対応インデックス | 使用可能フィールドを確認 |
| `61` | First record position out of range | 開始位置が範囲外 | `startRecord` を調整 |

## VBA実装ガイド

### HTTP通信の実装

```vba
' API通信用の関数
Public Function SendSRURequest(query As String, startRecord As Integer, maxRecords As Integer) As String
    Dim http As Object
    Set http = CreateObject("MSXML2.XMLHTTP")
    
    Dim url As String
    url = "https://api.jamas.or.jp/sru"
    url = url & "?operation=searchRetrieve"
    url = url & "&version=1.2"
    url = url & "&query=" & URLEncode(query)
    url = url & "&startRecord=" & startRecord
    url = url & "&maximumRecords=" & maxRecords
    url = url & "&recordSchema=oai_dc"
    
    On Error GoTo ErrorHandler
    
    http.Open "GET", url, False
    http.setRequestHeader "User-Agent", "IchushiSRUExtractor/1.0"
    http.send
    
    If http.Status = 200 Then
        SendSRURequest = http.responseText
    Else
        Err.Raise vbObjectError + 1000, "SendSRURequest", "HTTP Error: " & http.Status
    End If
    
    Set http = Nothing
    Exit Function
    
ErrorHandler:
    Set http = Nothing
    Err.Raise Err.Number, Err.Source, Err.Description
End Function
```

### XML解析の実装

```vba
' XML解析用の関数
Public Function ParseSRUResponse(xmlResponse As String) As Collection
    Dim xmlDoc As Object
    Set xmlDoc = CreateObject("MSXML2.DOMDocument")
    
    xmlDoc.LoadXML xmlResponse
    
    Dim records As Collection
    Set records = New Collection
    
    Dim recordNodes As Object
    Set recordNodes = xmlDoc.SelectNodes("//srw:record")
    
    Dim i As Integer
    For i = 0 To recordNodes.Length - 1
        Dim record As Dictionary
        Set record = New Dictionary
        
        Dim recordNode As Object
        Set recordNode = recordNodes.Item(i)
        
        ' タイトル取得
        Dim titleNode As Object
        Set titleNode = recordNode.SelectSingleNode(".//dc:title")
        If Not titleNode Is Nothing Then
            record("title") = titleNode.Text
        End If
        
        ' 著者取得
        Dim authorNodes As Object
        Set authorNodes = recordNode.SelectNodes(".//dc:creator")
        Dim authors As String
        Dim j As Integer
        For j = 0 To authorNodes.Length - 1
            If j > 0 Then authors = authors & "; "
            authors = authors & authorNodes.Item(j).Text
        Next j
        record("authors") = authors
        
        records.Add record
    Next i
    
    Set ParseSRUResponse = records
End Function
```

## トラブルシューティング

### 一般的な問題

#### 1. 接続エラー

**症状**: HTTP接続エラーが発生
**考えられる原因**:
- インターネット接続の問題
- プロキシ設定の問題
- APIサーバーのメンテナンス

**対処方法**:
```vba
' プロキシ設定を含むHTTP通信
http.SetProxy 2, "proxy.example.com:8080"
```

#### 2. 文字化け

**症状**: 日本語が正しく表示されない
**原因**: 文字エンコーディングの問題
**対処方法**:
```vba
' UTF-8でのレスポンス処理
http.responseText
```

#### 3. パフォーマンスの問題

**症状**: 大量データの処理が遅い
**対処方法**:
- バッチ処理の実装
- 進捗表示の追加
- メモリ使用量の最適化

### デバッグ用ツール

#### ログ出力の実装

```vba
Public Sub WriteLog(message As String)
    Dim logFile As String
    logFile = "C:\temp\ichushi_debug.log"
    
    Open logFile For Append As #1
    Print #1, Format(Now, "yyyy-mm-dd hh:mm:ss") & " - " & message
    Close #1
End Sub
```

## 参考資料

### 外部リンク

- [SRU Protocol Specification](http://www.loc.gov/standards/sru/)
- [CQL Specification](http://www.loc.gov/standards/sru/cql/)
- [Dublin Core Metadata Element Set](https://dublincore.org/specifications/dublin-core/dces/)
- [医学中央雑誌公式サイト](https://www.jamas.or.jp/)

### 関連仕様書

- Z39.50 Protocol Specification
- OAI-PMH Protocol Specification  
- PRISM Metadata Specification

このAPI仕様書は、医中誌SRU APIの効果的な活用を支援するため、継続的に更新されます。