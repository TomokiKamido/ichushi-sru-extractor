# 医中誌SRU API仕様参考書

## API概要

医中誌WebのSRU（Search/Retrieve via URL）APIは、標準化された検索・取得プロトコルを通じて医学文献データベースにプログラマティックにアクセスする機能を提供します。

## 🔐 認証システム

### HTTP認証フロー

1. **ログイン認証**
   ```
   POST /api/login
   Content-Type: application/x-www-form-urlencoded
   
   userid=[ユーザーID]&password=[パスワード]
   ```

2. **セッション管理**
   - 成功時: `Set-Cookie: JamasSecInfo=[セッションID]`
   - セッション有効期間: 10分
   - アクティビティで自動延長

3. **ログアウト**
   ```
   POST /api/logout
   Cookie: JamasSecInfo=[セッションID]
   ```

### 環境別エンドポイント

#### テスト環境
```
ベースURL: https://ui-stg1.jamas.or.jp
ログイン: /api/login
SRU検索: /api/sru  
ログアウト: /api/logout
```

#### 本番環境
```
ベースURL: https://search.jamas.or.jp
ログイン: /api/login
SRU検索: /api/sru
ログアウト: /api/logout
```

## 🔍 SRU検索仕様

### 基本リクエスト形式

```xml
<?xml version="1.0" encoding="UTF-8"?>
<searchRetrieveRequest>
    <version>1.2</version>
    <query>[CQL検索クエリ]</query>
    <startRecord>[開始レコード番号]</startRecord>
    <maximumRecords>[最大取得件数]</maximumRecords>
    <recordSchema>prism2.1</recordSchema>
</searchRetrieveRequest>
```

### CQL検索クエリ構文

#### 基本構文
```cql
field operator "value" [boolean] field operator "value"
```

#### 主要フィールド
| フィールド名 | 説明 | 例 |
|------------|------|-----|
| `dc.title` | タイトル | `dc.title any "cancer"` |
| `dc.creator` | 著者 | `dc.creator any "田中"` |
| `dc.contributor` | 所属機関 | `dc.contributor any "大阪大学"` |
| `dc.subject` | キーワード | `dc.subject any "糖尿病"` |
| `prism.publicationName` | 雑誌名 | `prism.publicationName any "循環器学"` |
| `prism.publicationDate` | 発行日 | `prism.publicationDate within "2020 2024"` |
| `dc.date` | 作成日 | `dc.date >= "2020"` |

#### 演算子
| 演算子 | 説明 | 例 |
|--------|------|-----|
| `any` | 部分一致 | `dc.title any "heart"` |
| `all` | 完全一致 | `dc.creator all "山田太郎"` |
| `exact` | 正確一致 | `dc.identifier exact "PMID12345"` |
| `within` | 範囲指定 | `dc.date within "2020 2023"` |
| `>=`, `<=` | 比較演算 | `dc.date >= "2020"` |

#### 論理演算子
```cql
AND    # 論理積
OR     # 論理和  
NOT    # 論理否定
()     # グループ化
```

### 検索クエリ例

#### 1. 基本検索（所属機関指定）
```cql
dc.contributor any "大阪公立大学"
```

#### 2. 複数部門検索
```cql
dc.contributor any "大阪公立大学" AND 
(dc.contributor any "血液内科" OR 
 dc.contributor any "医療情報学" OR 
 dc.contributor any "臨床検査医学")
```

#### 3. 期間指定検索
```cql
dc.contributor any "大阪公立大学" AND 
prism.publicationDate within "2020 2024"
```

#### 4. 複合条件検索
```cql
dc.contributor any "大阪公立大学" AND
(dc.contributor any "血液内科" OR dc.contributor any "医療情報学") AND
prism.publicationDate within "2022 2024" AND
dc.title any "治療"
```

#### 5. 著者名指定検索
```cql
dc.contributor any "大阪公立大学" AND
dc.creator any "田中" AND
prism.publicationDate >= "2020"
```

## 📄 レスポンス形式（PRISM 2.1）

### 基本レスポンス構造

```xml
<?xml version="1.0" encoding="UTF-8"?>
<searchRetrieveResponse xmlns="http://www.loc.gov/zing/srw/">
    <version>1.2</version>
    <numberOfRecords>[総件数]</numberOfRecords>
    <records>
        <record>
            <recordSchema>prism2.1</recordSchema>
            <recordIdentifier>[レコードID]</recordIdentifier>
            <recordData>
                [PRISMメタデータ]
            </recordData>
        </record>
        <!-- 繰り返し -->
    </records>
    <nextRecordPosition>[次のレコード位置]</nextRecordPosition>
</searchRetrieveResponse>
```

### PRISMメタデータ要素

#### Dublin Core要素
```xml
<dc:title>論文タイトル</dc:title>
<dc:creator>著者1; 著者2; 著者3</dc:creator>
<dc:contributor>所属機関1; 所属機関2</dc:contributor>
<dc:subject>キーワード1; キーワード2</dc:subject>
<dc:description>抄録テキスト</dc:description>
<dc:identifier>PMID:12345678</dc:identifier>
<dc:date>2024</dc:date>
```

#### PRISM固有要素
```xml
<prism:publicationName>雑誌名</prism:publicationName>
<prism:publicationDate>2024</prism:publicationDate>
<prism:volume>45</prism:volume>
<prism:number>3</prism:number>
<prism:startingPage>123</prism:startingPage>
<prism:endingPage>130</prism:endingPage>
<prism:doi>10.1000/journal.2024.123</prism:doi>
```

### レスポンス例

```xml
<?xml version="1.0" encoding="UTF-8"?>
<searchRetrieveResponse xmlns="http://www.loc.gov/zing/srw/"
                       xmlns:dc="http://purl.org/dc/elements/1.1/"
                       xmlns:prism="http://prismstandard.org/namespaces/1.2/basic/">
    <version>1.2</version>
    <numberOfRecords>150</numberOfRecords>
    <records>
        <record>
            <recordSchema>prism2.1</recordSchema>
            <recordIdentifier>ICHUSHI-2024001234</recordIdentifier>
            <recordData>
                <metadata>
                    <dc:title>大阪公立大学血液内科における白血病治療の現状</dc:title>
                    <dc:creator>田中一郎; 山田花子; 佐藤次郎</dc:creator>
                    <dc:contributor>大阪公立大学血液内科学; 大阪公立大学医学部</dc:contributor>
                    <dc:subject>白血病; 化学療法; 造血幹細胞移植</dc:subject>
                    <dc:description>本研究では、2020年から2023年にかけて当科で治療を行った白血病患者の治療成績について検討した...</dc:description>
                    <dc:identifier>PMID:38123456</dc:identifier>
                    <dc:date>2024</dc:date>
                    <prism:publicationName>血液学雑誌</prism:publicationName>
                    <prism:publicationDate>2024</prism:publicationDate>
                    <prism:volume>85</prism:volume>
                    <prism:number>2</prism:number>
                    <prism:startingPage>45</prism:startingPage>
                    <prism:endingPage>52</prism:endingPage>
                    <prism:doi>10.11406/rinketsu.85.45</prism:doi>
                </metadata>
            </recordData>
        </record>
        <!-- 他のレコード... -->
    </records>
    <nextRecordPosition>26</nextRecordPosition>
</searchRetrieveResponse>
```

## ⚡ パフォーマンス・制限事項

### API制限
- **同時接続数**: 1セッションあたり1接続
- **リクエスト頻度**: 1秒間に1リクエスト推奨
- **セッション時間**: 10分（アクティビティで延長）
- **1回の最大取得件数**: 100件推奨

### ページング処理
```xml
<!-- 1回目: 1-50件取得 -->
<startRecord>1</startRecord>
<maximumRecords>50</maximumRecords>

<!-- 2回目: 51-100件取得 -->
<startRecord>51</startRecord>
<maximumRecords>50</maximumRecords>
```

### 最適化指針
1. **適切なバッチサイズ**: 25-50件/回
2. **リクエスト間隔**: 1-2秒
3. **セッション管理**: 定期的なアクティビティ
4. **エラー処理**: 自動リトライ機能

## 🚨 エラーハンドリング

### HTTPステータスコード
| コード | 意味 | 対処法 |
|--------|------|--------|
| 200 | 成功 | 正常処理 |
| 401 | 認証失敗 | 認証情報確認 |
| 403 | アクセス拒否 | 権限確認 |
| 429 | レート制限 | 待機後リトライ |
| 500 | サーバーエラー | 時間をおいてリトライ |

### SRUエラーレスポンス
```xml
<searchRetrieveResponse>
    <version>1.2</version>
    <diagnostics>
        <diagnostic>
            <message>Query syntax error</message>
            <details>Invalid field name: dc.invalid</details>
        </diagnostic>
    </diagnostics>
</searchRetrieveResponse>
```

### よくあるエラー
1. **Query syntax error**: CQL構文エラー
2. **Session timeout**: セッションタイムアウト
3. **Rate limit exceeded**: リクエスト頻度制限
4. **Invalid credentials**: 認証情報不正

## 🔍 データ品質・重複処理

### 論文識別子
1. **DOI**: 最優先の重複判定キー
2. **PMID**: 医学文献の標準識別子
3. **タイトル+発行年**: 補助的な重複判定

### データクリーンアップ
- **著者名正規化**: セミコロン区切りの統一
- **年度抽出**: YYYY形式への統一
- **所属機関統一**: 表記揺れの吸収
- **特殊文字処理**: XML/CSV出力対応

## 📊 統計・分析指針

### 集計軸
1. **年度別**: 発行年による集計
2. **部門別**: 所属機関情報による集計  
3. **雑誌別**: インパクトファクター分析
4. **著者別**: 研究者業績分析

### 品質指標
- **重複除去率**: データクリーンアップ効果
- **データ完整性**: 必須フィールド充足率
- **検索精度**: 意図された結果との適合率

## 🔒 セキュリティ考慮事項

### 認証情報保護
- **暗号化保存**: Excel内暗号化オプション
- **セッション管理**: 適切なログアウト処理
- **アクセスログ**: 操作履歴の記録

### データ保護
- **個人情報**: 著者情報の取り扱い注意
- **著作権**: 抄録・本文の利用制限
- **輸出管理**: 研究データの取り扱い

## 📞 サポート・問い合わせ

### 医中誌Webサポート
- **Webサイト**: https://www.jamas.or.jp/
- **サポートセンター**: 平日9:00-17:00
- **技術的問い合わせ**: APIアカウント担当者経由

### 関連リソース
- **SRUプロトコル仕様**: http://www.loc.gov/standards/sru/
- **Dublin Core仕様**: http://dublincore.org/
- **PRISM仕様**: http://www.prismstandard.org/

---

このAPI仕様書は医中誌WebのSRU APIの効果的な活用を支援するために作成されました。実際の利用時は最新の公式仕様書もあわせてご確認ください。