# サンプル検索クエリ集

## 基本的な検索例

### 1. 機関名での検索
```cql
jamas.affiliation = "東京大学"
```

### 2. 期間を限定した検索
```cql
dc.date >= "2020" AND dc.date <= "2023"
```

### 3. タイトルでの検索
```cql
dc.title all "心筋梗塞 治療"
```

### 4. 著者名での検索
```cql
dc.creator = "田中"
```

## 複合条件の検索例

### 5. 機関名と期間の組み合わせ
```cql
jamas.affiliation = "東京大学" AND dc.date >= "2020"
```

### 6. 複数キーワードの検索
```cql
dc.subject any "循環器 心臓病 不整脈"
```

### 7. 雑誌名を指定した検索
```cql
jamas.journal = "日本循環器学会誌" AND dc.date = "2023"
```

## 高度な検索例

### 8. 部門を限定した検索
```cql
jamas.affiliation all "東京大学 医学部"
```

### 9. 除外条件を含む検索
```cql
dc.title = "がん" NOT dc.title = "動物実験"
```

### 10. 複数機関の検索
```cql
jamas.affiliation = "東京大学" OR jamas.affiliation = "京都大学"
```

## 実際の使用例

### 研究業績調査（年次報告書用）
```cql
jamas.affiliation all "○○大学 医学部" AND dc.date >= "2023" AND dc.date <= "2023"
```

### 特定分野の動向調査
```cql
dc.subject any "再生医療 幹細胞 組織工学" AND dc.date >= "2020"
```

### 共同研究の調査
```cql
jamas.affiliation = "東京大学" AND jamas.affiliation = "理化学研究所"
```

## クエリ作成のコツ

1. **機関名の表記**: 略称と正式名称の両方を試す
2. **キーワード**: 同義語・類義語を含める
3. **期間設定**: 広めに設定してから絞り込む
4. **段階的検索**: 条件を徐々に追加して精度を向上

## エラーになりやすいクエリ例

### 避けるべきパターン

```cql
# NG例1: 括弧の不一致
dc.title = "心筋梗塞" AND (dc.date >= "2020"

# NG例2: 不正な演算子
dc.title == "心筋梗塞"

# NG例3: 存在しないフィールド
invalid.field = "test"
```

### 修正例

```cql
# OK例1: 正しい括弧の使用
dc.title = "心筋梗塞" AND (dc.date >= "2020" AND dc.date <= "2023")

# OK例2: 正しい演算子
dc.title = "心筋梗塞"

# OK例3: 存在するフィールドを使用
dc.title = "test"
```