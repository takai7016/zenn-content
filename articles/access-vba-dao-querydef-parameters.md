---
title: "Access VBA中級：文字列連結のSQLをやめる - DAOのQueryDefパラメータ"
emoji: "🧩"
type: "tech"
topics: ["access", "vba", "dao", "sql"]
published: false
---

## はじめに

第1回ではDAOでよくある「動くけど危ない」コード、第2回ではADOでパラメータを使ってSQL Serverに問い合わせる方法を取り上げました。

- 第1回：https://zenn.dev/（第1回のURL）
- 第2回：https://zenn.dev/（第2回のURL）

第2回で「値は文字列連結ではなく、パラメータで渡す」と書きました。これはADOだけの話ではありません。**DAOでも、QueryDefのパラメータを使えば同じことができます**。

ところが、DAOのコードでは文字列連結でSQLを組み立てる書き方が非常に多く見られます。この記事では、それをパラメータに置き換える方法を説明します。

---

## 1. 文字列連結のSQLは何が問題か

### よくある書き方

```vb
Dim strSQL As String
strSQL = "SELECT * FROM T_受注 " & _
         "WHERE 得意先名 = '" & Me.txt得意先名 & "' " & _
         "AND 受注日 >= #" & Me.txt開始日 & "# " & _
         "AND 数量 >= " & Me.txt数量
Set rs = db.OpenRecordset(strSQL, dbOpenSnapshot)
```

### 何が問題か

**1. 値に `'` が入るとSQLが壊れる**

得意先名が `O'Brien商会` だと、SQLは `WHERE 得意先名 = 'O'Brien商会'` になり、構文エラーになります。

**2. 日付の解釈がずれる**

Access SQLの `#...#` の中の日付は、**`mm/dd/yyyy`（米国形式）として解釈されるのが原則**です。`#2026/11/05#` のような年が先頭の形式は正しく解釈されますが、テキストボックスの表示形式やPCの地域設定によっては、`#05/11/2026#` のような形になり、5月11日と解釈されることがあります。

**3. 空欄で壊れる**

数量が空欄だと `AND 数量 >= ` で終わり、構文エラーになります。

**4. 読みにくい**

`'`、`#`、`"` が入り混じり、どこからどこまでがSQLなのか追いにくくなります。

`Replace` でエスケープしたり、`Format` で日付を整えたりして対処しているコードも多いですが、**すべての箇所で漏れなく書く**必要があり、保守のたびに不具合の原因になります。

---

## 2. 保存済みクエリにパラメータを宣言する

まず、クエリの側でパラメータを宣言します。クエリをSQLビューで開き、先頭に `PARAMETERS` 句を書きます。

```sql
PARAMETERS
    p得意先名 Text ( 100 ),
    p開始日 DateTime,
    p数量 Long;
SELECT 受注番号, 得意先名, 受注日, 品番, 数量
FROM T_受注
WHERE 得意先名 = [p得意先名]
  AND 受注日 >= [p開始日]
  AND 数量 >= [p数量];
```

これを `Q_受注検索` という名前で保存します。

デザインビューの「パラメーター」ボタン（クエリデザインタブ）からも同じ設定ができます。

:::message
`PARAMETERS` 句を書かなくても、`[p得意先名]` のようにテーブルにない名前を書けばパラメータとして扱われます。ただし、その場合は型が決まらないので、日付や数値が文字列として比較されることがあります。**型は必ず宣言しておく**のがおすすめです。
:::

### 主な型

| PARAMETERS句の型 | 用途 |
|---|---|
| `Text ( n )` | 短いテキスト |
| `Long` | 長整数型 |
| `Double` | 倍精度浮動小数点型 |
| `Currency` | 通貨型 |
| `DateTime` | 日付/時刻型 |
| `Bit` | Yes/No型 |

---

## 3. VBAからパラメータを渡す

```vb
Public Sub 受注検索()
    Dim db As DAO.Database
    Dim qdf As DAO.QueryDef
    Dim rs As DAO.Recordset

    On Error GoTo ErrHandler

    Set db = CurrentDb
    Set qdf = db.QueryDefs("Q_受注検索")

    qdf.Parameters("p得意先名").Value = Me.txt得意先名
    qdf.Parameters("p開始日").Value = Me.txt開始日
    qdf.Parameters("p数量").Value = Me.txt数量

    Set rs = qdf.OpenRecordset(dbOpenSnapshot)

    Do Until rs.EOF
        Debug.Print rs!受注番号, rs!得意先名, rs!受注日
        rs.MoveNext
    Loop

ExitProc:
    If Not rs Is Nothing Then rs.Close
    If Not qdf Is Nothing Then qdf.Close
    Set rs = Nothing
    Set qdf = Nothing
    Set db = Nothing
    Exit Sub

ErrHandler:
    MsgBox Err.Number & ": " & Err.Description, vbExclamation
    Resume ExitProc
End Sub
```

1章のコードと比べると、次の点が変わっています。

- `'` や `#` で値を囲む必要がない
- `O'Brien商会` もそのまま渡せる
- 日付は日付型として渡されるので、表示形式や地域設定の影響を受けない
- SQLはクエリ側にあるので、VBAのコードには「どの値を渡すか」だけが残る

---

## 4. クエリを保存せずに使う（一時QueryDef）

検索条件ごとにクエリを保存していくと、クエリの数が増えすぎます。`CreateQueryDef` の名前を空文字にすると、**保存されない一時的なQueryDef**を作れます。

```vb
Dim strSQL As String

strSQL = _
    "PARAMETERS p得意先名 Text(100), p開始日 DateTime; " & _
    "SELECT 受注番号, 得意先名, 受注日 " & _
    "FROM T_受注 " & _
    "WHERE 得意先名 = [p得意先名] AND 受注日 >= [p開始日] " & _
    "ORDER BY 受注日;"

Set qdf = db.CreateQueryDef("", strSQL)
qdf.Parameters("p得意先名").Value = Me.txt得意先名
qdf.Parameters("p開始日").Value = Me.txt開始日

Set rs = qdf.OpenRecordset(dbOpenSnapshot)
```

SQLの文字列はVBAの中にありますが、**値は文字列に含まれていない**のがポイントです。SQLの形は固定で、値だけが別に渡されます。

:::message
一時QueryDefは `qdf.Close` で破棄されます。名前を付けて `CreateQueryDef("Q_一時", strSQL)` とすると、ナビゲーションウィンドウにクエリが保存されてしまい、同じ名前で2回実行するとエラー（3012：オブジェクトは既に存在します）になります。使い捨てなら名前は空にしておきます。
:::

---

## 5. 更新クエリもパラメータで実行する

追加・更新・削除のクエリも、同じようにパラメータを使えます。実行は `Execute` で、第1回で紹介した `dbFailOnError` を忘れずに付けます。

```vb
strSQL = _
    "PARAMETERS p状態 Text(10), p受注番号 Long; " & _
    "UPDATE T_受注 SET 状態 = [p状態] " & _
    "WHERE 受注番号 = [p受注番号];"

Set qdf = db.CreateQueryDef("", strSQL)
qdf.Parameters("p状態").Value = "出荷済"
qdf.Parameters("p受注番号").Value = lng受注番号

qdf.Execute dbFailOnError

If qdf.RecordsAffected = 0 Then
    MsgBox "対象の受注が見つかりませんでした"
End If
```

更新件数は `qdf.RecordsAffected` で取得できます。

---

## 6. 空欄の条件は「指定なし」として扱う

検索画面でよくあるのが、「入力された項目だけで絞り込む」処理です。文字列連結だと、`If` で条件を足したり足さなかったりするコードになりがちです。

```vb
' よくある書き方
strWhere = ""
If Not IsNull(Me.txt得意先名) Then
    strWhere = strWhere & " AND 得意先名 = '" & Me.txt得意先名 & "'"
End If
If Not IsNull(Me.txt開始日) Then
    strWhere = strWhere & " AND 受注日 >= #" & Format(Me.txt開始日, "yyyy/mm/dd") & "#"
End If
' ……条件が増えるほど長くなる
```

パラメータを使う場合は、**パラメータが `Null` なら条件を無視する**ようにSQLを書きます。

```sql
PARAMETERS p得意先名 Text ( 100 ), p開始日 DateTime;
SELECT 受注番号, 得意先名, 受注日
FROM T_受注
WHERE ([p得意先名] Is Null Or 得意先名 = [p得意先名])
  AND ([p開始日] Is Null Or 受注日 >= [p開始日]);
```

VBAからは、テキストボックスの値をそのまま渡すだけです。空欄なら `Null` が渡り、その条件は無視されます。

```vb
qdf.Parameters("p得意先名").Value = Me.txt得意先名   ' 空欄なら Null
qdf.Parameters("p開始日").Value = Me.txt開始日
```

部分一致にしたい場合は、Access SQLのワイルドカード `*` とつなげます。

```sql
WHERE ([p得意先名] Is Null Or 得意先名 Like "*" & [p得意先名] & "*")
```

:::message
この書き方は、条件の数が少ないうちは便利です。ただし、条件が非常に多い場合や、データ量が多くインデックスを確実に使いたい場合は、`If` で条件を組み立てるほうが速いこともあります。その場合でも、**値は文字列連結せずパラメータで渡す**ようにします。
:::

---

## 7. フォームを参照するクエリとエラー3061

### よくある状況

既存アプリでは、クエリの条件に直接フォームの値を書いていることがよくあります。

```sql
SELECT * FROM T_受注
WHERE 得意先名 = [Forms]![F_受注検索]![txt得意先名];
```

このクエリは、フォームが開いていればデータシートでも、フォームのレコードソースとしても正しく動きます。ところが、**VBAから `OpenRecordset` で開くとエラーになります**。

```vb
Set rs = db.OpenRecordset("Q_受注検索_フォーム参照", dbOpenSnapshot)
' → 実行時エラー 3061「パラメーターが少なすぎます。1 を指定してください。」
```

### 原因

`[Forms]![F_受注検索]![txt得意先名]` を解決しているのは、Accessの画面側（Access本体）です。DAOはデータベースエンジンを直接呼ぶので、フォームの値を知りません。そのため、DAOからは**値の決まっていないパラメータ**に見えます。

### 直し方

QueryDefのパラメータを回して、`Eval` でフォームの値を評価して渡します。

```vb
Dim prm As DAO.Parameter

Set qdf = db.QueryDefs("Q_受注検索_フォーム参照")
For Each prm In qdf.Parameters
    prm.Value = Eval(prm.Name)
Next prm

Set rs = qdf.OpenRecordset(dbOpenSnapshot)
```

`prm.Name` には `[Forms]![F_受注検索]![txt得意先名]` という文字列が入っているので、`Eval` で評価するとフォームの値が取得できます。

既存のクエリを書き換えずに済むので、改修の第一歩としては便利です。ただし、クエリが特定のフォームに依存している状態は変わりません。新しく作るクエリは、2章のように `PARAMETERS` 句で宣言し、VBAから値を渡す形にしておくと、別のフォームやバッチ処理からも同じクエリを使い回せます。

---

## 8. リンクテーブルでも使える

QueryDefのパラメータは、Accessのデータベースエンジン（ACE）で処理されます。そのため、**SQL Serverなどへのリンクテーブルに対するクエリでも使えます**。

ただし、第2回で書いたとおり、パススルークエリにはパラメータがありません。SQL Serverに直接SQLを送ってパラメータを使いたい場合は、ADOを使います。

| クエリの種類 | パラメータ |
|---|---|
| ローカルテーブルへのクエリ | ○ |
| リンクテーブル（Access・SQL Server）へのクエリ | ○ |
| パススルークエリ | × → ADOを使う |

---

## まとめ

- 文字列連結のSQLは、`'` や日付の書式、空欄で壊れやすく、読みにくい
- クエリには `PARAMETERS` 句で、パラメータの名前と型を宣言する
- VBAからは `qdf.Parameters("名前").Value` で値を渡す
- 使い捨てのクエリは `CreateQueryDef("", SQL)` で作る
- 空欄の条件は `([p] Is Null Or 項目 = [p])` で「指定なし」として扱える
- フォームを参照するクエリのエラー3061は、`Eval(prm.Name)` で解決できる

---

## 次回予告：コードを短くする

パラメータを使うと、SQLは安全で読みやすくなります。一方で、**VBAのコード自体は長くなった**と感じた方もいると思います。3章の例でも、実際の処理は数行なのに、変数の宣言、QueryDefの作成、エラー処理、後始末で、全体は30行近くになっています。

これを毎回、すべてのフォームで書くのは大変ですし、後始末の書き忘れも起きます。

次回は、ここまでの処理（`CurrentDb` の取得、パラメータ付きクエリの実行、`dbFailOnError`、トランザクション、後始末）をクラスにまとめます。呼び出し側のコードは、たとえば次のくらいまで短くなります。

```vb
Dim dao As New clsDaoHelper
Set rs = dao.OpenQuery("Q_受注検索", _
                       "p得意先名", Me.txt得意先名, _
                       "p開始日", Me.txt開始日)
```

第1回からの「直し方」を、毎回書かなくても自然に守られる仕組みにしていきます。
