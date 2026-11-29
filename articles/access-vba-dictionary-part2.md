---
title: "Access VBA中級：Dictionaryで遅いループを直す（パート2：配列・クラス・集計・定義の比較）"
emoji: "📚"
type: "tech"
topics: ["access", "vba", "dictionary", "リファクタリング"]
published: false
---

## はじめに

パート1では、Dictionaryの基本操作とハマりどころを説明し、ループの中の `DLookup` を置き換えました。

https://zenn.dev/（パート1のURL）

パート2では、Dictionaryをさらに使いこなします。

1. 値に**配列**を入れて、1つのキーで複数の項目を引く
2. 値に**クラス**を入れて、読みやすく、書き換えやすくする
3. **キーごとに集計**する（テーブルに取り込まずにCSVを集計する）
4. **2つのファイルの定義を比べる**（第6回の解析の続き）
5. **処理時間を計測**して、効果を数字で確かめる

パート1のハマりどころ（読む前に `Exists`、キーは `CStr` でそろえる、`.Value` を付ける）は、ここでもすべて前提にしています。

---

## 1. 値に配列を入れる

### 1-1. 1つのキーで複数の項目を引きたい

パート1では「品番 → 単価」の辞書を作りました。実務では、品番から品名も単価も仕入先も引きたい、ということがよくあります。

項目ごとに辞書を3つ作ることもできますが、**値に配列を入れれば、1つの辞書で済みます**。

```vb
Private Function 品目の辞書_配列版(ByVal db As clsDaoHelper) As Scripting.Dictionary
    Dim 辞書 As Scripting.Dictionary
    Dim rs As DAO.Recordset

    Set 辞書 = New Scripting.Dictionary
    Set rs = db.OpenQuery( _
        "SELECT 品番, 品名, 単価, 仕入先 FROM M_品目 WHERE 品番 Is Not Null;")

    Do Until rs.EOF
        辞書.Add Trim$(CStr(rs!品番.Value)), _
                 Array(rs!品名.Value, rs!単価.Value, rs!仕入先.Value)
        rs.MoveNext
    Loop
    rs.Close

    Set 品目の辞書_配列版 = 辞書
End Function
```

取り出すときは、いったん変数に受けてから、配列の番号で読みます。

```vb
Dim 品目 As Variant

If 辞書.Exists(キー) Then
    品目 = 辞書(キー)
    Debug.Print 品目(0)   ' 品名
    Debug.Print 品目(1)   ' 単価
    Debug.Print 品目(2)   ' 仕入先
End If
```

### 1-2. 番号に名前を付ける

`品目(1)` が単価だ、と覚えておくのは大変ですし、項目を追加して順番が変わると、すべての箇所を直す必要があります。`Enum` で番号に名前を付けておくと、読みやすくなります。

```vb
' モジュールの先頭に書く
Private Enum 品目列
    列_品名 = 0
    列_単価 = 1
    列_仕入先 = 2
End Enum
```

```vb
品目 = 辞書(キー)
Debug.Print 品目(列_品名), 品目(列_単価)
```

### 1-3. 注意：辞書の中の配列は、直接は書き換えられない

配列を入れたときの最大のハマりどころがこれです。

```vb
辞書("A-1001")(列_単価) = 9999   ' ← 辞書の中の単価は書き換わらない
```

`辞書("A-1001")` で取り出した配列は、**辞書の中身そのものではなく、コピー**です。コピーを書き換えても、辞書の中の配列は変わりません。

書き換えたい場合は、取り出して、書き換えて、入れ直します。

```vb
Dim 品目 As Variant
品目 = 辞書("A-1001")        ' 取り出す（コピー）
品目(列_単価) = 9999         ' コピーを書き換える
辞書("A-1001") = 品目        ' 入れ直す
```

読むだけなら配列で十分ですが、**値を書き換えながら使うなら、次のクラスのほうが向いています**。

---

## 2. 値にクラスを入れる

### 2-1. 値を入れるためのクラスを作る

クラスモジュールを追加し、名前を `clsItem` にして、次のように書きます。

```vb
Option Compare Database
Option Explicit

' 品目1件分の情報
Public 品番 As String
Public 品名 As String
Public 単価 As Currency
Public 仕入先 As String
```

第4回の `clsDaoHelper` は処理をまとめるクラスでしたが、こちらは**データの入れ物としてのクラス**です。`Public` の変数を並べるだけで作れます。

### 2-2. 辞書を作る

```vb
Private Function 品目の辞書(ByVal db As clsDaoHelper) As Scripting.Dictionary
    Dim 辞書 As Scripting.Dictionary
    Dim rs As DAO.Recordset
    Dim 品目 As clsItem

    Set 辞書 = New Scripting.Dictionary
    Set rs = db.OpenQuery( _
        "SELECT 品番, 品名, 単価, 仕入先 FROM M_品目 WHERE 品番 Is Not Null;")

    Do Until rs.EOF
        Set 品目 = New clsItem          ' ← ループの中で毎回 New する
        品目.品番 = Trim$(CStr(rs!品番.Value))
        品目.品名 = Nz(rs!品名.Value, "")
        品目.単価 = Nz(rs!単価.Value, 0)
        品目.仕入先 = Nz(rs!仕入先.Value, "")

        辞書.Add 品目.品番, 品目
        rs.MoveNext
    Loop
    rs.Close

    Set 品目の辞書 = 辞書
End Function
```

### 2-3. 取り出す

```vb
Dim 品目 As clsItem

If 辞書.Exists(キー) Then
    Set 品目 = 辞書(キー)              ' オブジェクトなので Set が必要
    Debug.Print 品目.品名, 品目.単価, 品目.仕入先
End If
```

`品目(1)` ではなく `品目.単価` と書けるので、**コードを読むだけで何の値かがわかります**。`品目.` と打てば、項目名の候補も表示されます。

### 2-4. クラスなら、そのまま書き換えられる

配列と違い、クラスは辞書の中で書き換えられます。

```vb
辞書("A-1001").単価 = 9999
Debug.Print 辞書("A-1001").単価   ' → 9999
```

辞書に入っているのは、クラスのオブジェクトの**コピーではなく、そのオブジェクトへの参照**だからです。取り出したオブジェクトを書き換えれば、辞書の中身も変わります。この性質は、次の3章の集計で活躍します。

### 2-5. 注意：New はループの中で毎回する

クラスを入れるときのハマりどころです。

```vb
' よくない書き方
Set 品目 = New clsItem           ' ← ループの外で1回だけ New
Do Until rs.EOF
    品目.品番 = Trim$(CStr(rs!品番.Value))
    品目.品名 = Nz(rs!品名.Value, "")
    辞書.Add 品目.品番, 品目
    rs.MoveNext
Loop
' → 全部のキーが「同じ1つのオブジェクト」を指す。中身は最後のレコードの値
```

2-4で書いたとおり、辞書に入るのはオブジェクトへの参照です。`New` が1回だけだと、オブジェクトは1つしかなく、全部のキーがそれを指してしまいます。

次の書き方も、同じ問題が起きます。

```vb
Do Until rs.EOF
    Dim 品目 As New clsItem   ' ← ループの中に書いても、New されるのは最初の1回だけ
    ' ……
Loop
```

VBAの `Dim` は、ループの中に書いても**ループのたびに実行されるわけではありません**。第4回でも書いたとおり `As New` は使わず、**ループの中で `Set 品目 = New clsItem` と書く**のが確実です。

### 2-6. 配列とクラスの使い分け

| | 配列 | クラス |
|---|---|---|
| 準備 | 不要 | クラスモジュールが必要 |
| 読みやすさ | `品目(1)`（Enumで改善できる） | `品目.単価` |
| 辞書の中で書き換え | できない（取り出して入れ直す） | できる |
| 向いている用途 | 読むだけ、項目が少ない | 書き換える、項目が多い、あちこちで使う |

---

## 3. キーごとに集計する

### 3-1. テーブルに取り込まずに、CSVを集計する

Accessで集計といえば、`GROUP BY` のクエリです。ただし、そのためには**データをいったんテーブルに取り込む**必要があります。

「外部から届いたCSVの中身を、取り込む前に得意先ごとに確認したい」という場合、一時テーブルを作って、取り込んで、集計して、消して……と手間がかかります。Dictionaryを使えば、**ファイルを1行ずつ読みながら、その場で集計できます**。

CSVは次の形とします。

```text
得意先コード,受注日,金額
C001,2026/11/01,12000
C002,2026/11/01,8500
C001,2026/11/02,4300
```

### 3-2. 集計用のクラス

1つの得意先について、件数と合計金額を持つクラスです。クラスモジュール `cls集計` を作ります。

```vb
Option Compare Database
Option Explicit

Public キー As String
Public 件数 As Long
Public 合計 As Currency
```

### 3-3. 集計する

```vb
Public Sub CSVを得意先別に集計(ByVal パス As String)
    Dim 集計 As Scripting.Dictionary
    Dim 行 As cls集計
    Dim ff As Integer
    Dim テキスト As String
    Dim 列 As Variant
    Dim キー As String
    Dim k As Variant

    Set 集計 = New Scripting.Dictionary

    ff = FreeFile
    Open パス For Input As #ff
    Line Input #ff, テキスト   ' 見出しの行を読み飛ばす

    Do Until EOF(ff)
        Line Input #ff, テキスト
        If Len(Trim$(テキスト)) > 0 Then
            列 = Split(テキスト, ",")
            キー = Trim$(列(0))

            ' 初めて出てきた得意先なら、集計用のオブジェクトを作って辞書に入れる
            If Not 集計.Exists(キー) Then
                Set 行 = New cls集計
                行.キー = キー
                集計.Add キー, 行
            End If

            ' 辞書の中のオブジェクトに足し込む
            Set 行 = 集計(キー)
            行.件数 = 行.件数 + 1
            行.合計 = 行.合計 + CCur(列(2))
        End If
    Loop
    Close #ff

    For Each k In 集計.Keys
        Set 行 = 集計(k)
        Debug.Print 行.キー, 行.件数 & "件", Format$(行.合計, "#,##0") & "円"
    Next k
End Sub
```

ポイントは、**`Set 行 = 集計(キー)` で取り出したオブジェクトに足し込むと、辞書の中身も変わる**ことです（2-4の性質）。配列だと、毎回取り出して入れ直す必要があります。

:::message
この例では、CSVの文字コードがShift_JIS、改行がCRLFで、値の中にカンマを含まない前提にしています。

- UTF-8のファイルは `Line Input` では文字化けするので、`ADODB.Stream` で読みます
- 改行がLFだけのファイルは、`Line Input` で全体が1行として読まれてしまいます
- `"株式会社A,B"` のように、ダブルクォートで囲んだ値の中にカンマがある場合は、`Split` では正しく分割できません

実務で使うときは、届くファイルの形式を必ず確認してください。
:::

### 3-4. 「ないキーを読むと追加される」を利用する書き方について

合計だけなら、次のように書くこともできます。

```vb
合計(キー) = 合計(キー) + 金額
```

パート1の5-1で説明したとおり、ないキーを読むと `Empty` で追加されます。`Empty + 金額` は `金額` になるので、`Exists` を書かなくても集計できてしまいます。

短く書けるので、ネットではよく見かける書き方です。ですが、この記事では**あえて `Exists` を書く書き方**をおすすめします。

- 「ないキーを読むと追加される」性質を知らない人が読むと、なぜ動くのかわからない
- 同じ辞書で別の場所に「マスタにあるか」の判定を書いたとき、意図せずキーが増えている
- 件数と合計のように、複数の値を持たせたくなったときに書き換えが必要になる

「読む前に必ず `Exists`」というルールに例外を作らないほうが、コードを読む人も安心できます。

### 3-5. キーの順に並べたい

Dictionaryのキーは**追加した順**に並びます。キーの順に表示したい場合は、キーの配列を並べ替えます。

```vb
' 文字列の配列を昇順に並べ替える（件数が数千件までなら十分速い）
Private Sub 並べ替え(ByRef 配列 As Variant)
    Dim i As Long, j As Long
    Dim 値 As Variant

    For i = LBound(配列) + 1 To UBound(配列)
        値 = 配列(i)
        j = i - 1
        Do While j >= LBound(配列)
            If 配列(j) <= 値 Then Exit Do
            配列(j + 1) = 配列(j)
            j = j - 1
        Loop
        配列(j + 1) = 値
    Next i
End Sub
```

```vb
Dim キー一覧 As Variant
キー一覧 = 集計.Keys
並べ替え キー一覧

For Each k In キー一覧
    Set 行 = 集計(k)
    Debug.Print 行.キー, 行.件数, 行.合計
Next k
```

元のデータがテーブルにある場合は、辞書を作るときのSQLに `ORDER BY` を付けておけば、最初からキーの順に追加されます。

### 3-6. GROUP BYとの使い分け

テーブルに入っているデータを、そのまま集計するだけなら、**`GROUP BY` のクエリのほうが速くて簡単**です。Dictionaryの集計が向いているのは、次のような場合です。

- テーブルに取り込む前のファイル（CSV、テキスト）を集計したい
- 集計のキーを、VBAの関数でしか作れない（品番の体系を判定する自作関数など）
- 複数のファイルやテーブルのデータを合わせて集計したい

---

## 4. 2つのファイルの定義を比べる

### 4-1. 何に使うか

第6回では、Accessアプリのテーブル定義を書き出しました。次によくある作業が、**2つのファイルの比較**です。

- 本番のバックエンドと、検証用のバックエンドで、定義がずれていないか
- 改修前と改修後で、どのテーブルに項目を足したか
- **拠点や部署ごとに改造されたアプリ**を比べて、どこが違うか

特に最後は、同じアプリを複数の拠点に配って、それぞれで改造が進んだ結果、「元は同じなのに中身がバラバラ」になってしまったケースです。1本にまとめ直す前に、まず違いを一覧にする必要があります。

この比較は、Dictionaryがいちばん力を発揮する場面の1つです。

### 4-2. 考え方

1. ファイルAの全フィールドを、「テーブル名|フィールド名」をキーにした辞書に入れる。値は「型 / サイズ / 必須」の文字列
2. ファイルBも同じように辞書にする
3. Aの辞書のキーを順に見て、Bにあるかを `Exists` で調べる
   - Bにない → **Aのみ**
   - Bにあるが、値が違う → **相違**
4. Bの辞書のキーを順に見て、Aにないもの → **Bのみ**

クエリで書こうとすると、2つのファイルのテーブル定義をいったんテーブルに書き出し、外部結合のクエリを2本書いて……となりますが、辞書なら**キーを突き合わせるだけ**です。

### 4-3. 定義を辞書にする

```vb
' ファイル内の全フィールドを「テーブル名|フィールド名」→「型 / サイズ / 必須」の辞書にする
Private Function フィールド定義の辞書(ByVal dbTarget As DAO.Database) As Scripting.Dictionary
    Dim 辞書 As Scripting.Dictionary
    Dim tdf As DAO.TableDef
    Dim fld As DAO.Field

    Set 辞書 = New Scripting.Dictionary

    For Each tdf In dbTarget.TableDefs
        If 比較対象か(tdf) Then
            For Each fld In tdf.Fields
                辞書.Add tdf.Name & "|" & fld.Name, _
                         型名(fld) & " / " & fld.Size & IIf(fld.Required, " / 必須", "")
            Next fld
        End If
    Next tdf

    Set フィールド定義の辞書 = 辞書
End Function

Private Function 比較対象か(ByVal tdf As DAO.TableDef) As Boolean
    If (tdf.Attributes And dbSystemObject) <> 0 Then Exit Function
    If Left$(tdf.Name, 4) = "MSys" Then Exit Function
    If Left$(tdf.Name, 1) = "~" Then Exit Function
    比較対象か = True
End Function
```

`型名` 関数は、第6回のものをそのまま使います。

値を「型 / サイズ / 必須」という**1つの文字列**にしているのがポイントです。比べるときは、文字列が同じかどうかを見るだけで済み、違っていたときはその文字列をそのまま表示できます。

:::message
辞書に入れているのは文字列（値）だけなので、辞書を作った後にファイルを閉じても問題ありません。パート1の5-4で、`.Value` を付けずにフィールドのオブジェクトを入れると、Recordsetを閉じた後に読めなくなると書きました。**辞書には値を入れる**という原則を守っておけば、元のデータを閉じた後も安心して使えます。
:::

### 4-4. 比べる

```vb
Public Sub 定義を比較(ByVal ファイルA As String, ByVal ファイルB As String)
    Dim dbA As DAO.Database
    Dim dbB As DAO.Database
    Dim 定義A As Scripting.Dictionary
    Dim 定義B As Scripting.Dictionary
    Dim k As Variant
    Dim 件数 As Long

    ' 読み取り専用で開いて、辞書にしたらすぐ閉じる
    Set dbA = DBEngine.OpenDatabase(ファイルA, False, True)
    Set 定義A = フィールド定義の辞書(dbA)
    dbA.Close

    Set dbB = DBEngine.OpenDatabase(ファイルB, False, True)
    Set 定義B = フィールド定義の辞書(dbB)
    dbB.Close

    Debug.Print "A: " & ファイルA
    Debug.Print "B: " & ファイルB
    Debug.Print String(60, "-")

    ' Aを基準に見る：Aのみ、相違
    For Each k In 定義A.Keys
        If Not 定義B.Exists(k) Then
            Debug.Print "Aのみ", k, 定義A(k)
            件数 = 件数 + 1
        ElseIf 定義A(k) <> 定義B(k) Then
            Debug.Print "相違", k, "A: " & 定義A(k), "B: " & 定義B(k)
            件数 = 件数 + 1
        End If
    Next k

    ' Bを基準に見る：Bのみ
    For Each k In 定義B.Keys
        If Not 定義A.Exists(k) Then
            Debug.Print "Bのみ", k, 定義B(k)
            件数 = 件数 + 1
        End If
    Next k

    Debug.Print String(60, "-")
    Debug.Print "差異: " & 件数 & " 件"
End Sub
```

実行例です。

```vb
定義を比較 "D:\解析\本社\生産管理_be.accdb", "D:\解析\A工場\生産管理_be.accdb"
```

```text
A: D:\解析\本社\生産管理_be.accdb
B: D:\解析\A工場\生産管理_be.accdb
------------------------------------------------------------
相違          T_受注|備考           A: 短いテキスト / 100      B: 長いテキスト / 0
Aのみ         T_受注|納期回答日     日付/時刻型 / 8
Bのみ         T_受注|工場メモ       短いテキスト / 255
Bのみ         T_検査記録|検査日     日付/時刻型 / 8 / 必須
Bのみ         T_検査記録|判定       短いテキスト / 10
------------------------------------------------------------
差異: 5 件
```

この例からは、次のことが読み取れます。

- A工場では、`T_受注` の `備考` を長いテキストに変えている
- 本社で追加した `納期回答日` が、A工場には入っていない
- A工場は独自に `工場メモ` と、テーブル `T_検査記録` を追加している

### 4-5. 複数の拠点をまとめて比べる

基準のファイル（本社版など）と、各拠点のファイルを順に比べれば、**拠点ごとの改造の一覧**が作れます。

```vb
Public Sub 全拠点と比較()
    Dim 拠点 As Variant

    For Each 拠点 In Array("A工場", "B工場", "C工場", "D工場")
        定義を比較 "D:\解析\本社\生産管理_be.accdb", _
                   "D:\解析\" & 拠点 & "\生産管理_be.accdb"
        Debug.Print
    Next 拠点
End Sub
```

結果をExcelにまとめたい場合は、`Debug.Print` の代わりに、第6回と同じように結果をテーブルに書き込み、`TransferSpreadsheet` で出力します。

:::message
キーの「テーブル名|フィールド名」は、大文字と小文字を区別します。Accessのテーブル名やフィールド名は大文字と小文字を区別しないので、拠点によって `Bikou` と `BIKOU` のように表記がゆれている場合は、「Aのみ」「Bのみ」として別々に出てきます。気になる場合は、キーを作るときに `UCase$` でそろえてください。
:::

---

## 5. 処理時間を計測する

最後に、パート1の取込チェックを、3つの方法で比べてみます。

### 5-1. 比べる3つの方法

- **DLookup**：パート1の6-2（Before）
- **FindFirst**：マスタのRecordsetを開いておき、1行ごとに `FindFirst`
- **Dictionary**：パート1の6-3（After）

FindFirst版は、次のようなコードです。

```vb
Public Sub 取込チェック_FindFirst()
    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Dim rsMaster As DAO.Recordset

    Set db = CurrentDb
    Set rsMaster = db.OpenRecordset("SELECT 品番, 単価 FROM M_品目", dbOpenSnapshot)
    Set rs = db.OpenRecordset("SELECT * FROM T_取込 ORDER BY 行番号", dbOpenDynaset)

    Do Until rs.EOF
        rsMaster.FindFirst "品番 = '" & Replace(rs!品番, "'", "''") & "'"

        rs.Edit
        If rsMaster.NoMatch Then
            rs!エラー = "品番がマスタにありません"
        Else
            rs!金額 = rs!数量 * rsMaster!単価
        End If
        rs.Update

        rs.MoveNext
    Loop

    rs.Close
    rsMaster.Close
End Sub
```

### 5-2. 計測用のコード

```vb
Public Sub 速度比較()
    Dim t As Single

    t = Timer
    取込チェック_Before
    Debug.Print "DLookup   :", Format$(Timer - t, "0.00") & " 秒"

    t = Timer
    取込チェック_FindFirst
    Debug.Print "FindFirst :", Format$(Timer - t, "0.00") & " 秒"

    t = Timer
    取込チェック
    Debug.Print "Dictionary:", Format$(Timer - t, "0.00") & " 秒"
End Sub
```

Dictionary版の時間には、**辞書を作る時間（マスタを全件読む時間）も含まれています**。それでも、ループの中でテーブルを探しに行かないぶん、件数が増えるほど差が開きます。

### 5-3. 計測結果

（※ ここに実際の計測結果を入れてください）

| 取込件数 | マスタ件数 | バックエンド | DLookup | FindFirst | Dictionary |
|---|---|---|---|---|---|
| 1,000 | 5,000 | ローカル | 秒 | 秒 | 秒 |
| 10,000 | 5,000 | ローカル | 秒 | 秒 | 秒 |
| 10,000 | 5,000 | ネットワーク | 秒 | 秒 | 秒 |

計測するときのコツです。

- 1回目はファイルのキャッシュの影響を受けるので、**何回か実行して、2回目以降の値**を見る
- 毎回同じ条件になるように、計測の前に `T_取込` の `金額` と `エラー` を空に戻しておく
- バックエンドがネットワーク上にある場合とローカルにある場合では、差の出方が大きく変わるので、両方測ると説得力が出る

---

## まとめ

- **配列**を値に入れると、1つのキーで複数の項目を引ける。ただし辞書の中の配列は直接書き換えられない
- **クラス**を値に入れると、`品目.単価` のように読みやすく書け、辞書の中で書き換えもできる
- クラスを入れるときは、**ループの中で毎回 `New`** する
- **集計**は、キーごとに集計用のオブジェクトを作って足し込む。テーブルに取り込まずにCSVを集計できる
- **2つのファイルの比較**は、キーを `Exists` で突き合わせるだけで「Aのみ」「Bのみ」「相違」が出せる
- 「ないキーを読むと追加される」性質は、集計で使えば短く書けるが、**`Exists` を書くルールに例外を作らない**ほうが読みやすい

Dictionaryは、SQLの代わりではありません。ですが、**ループで書かざるを得ない処理**や、**テーブルに入っていないデータとの突き合わせ**では、クエリや一時テーブルを作るよりずっと簡単に、速く書けます。

既存のアプリを解析して、ループの中の `DLookup` や `FindFirst` を見つけたら、まずはDictionaryへの置き換えを検討してみてください。
