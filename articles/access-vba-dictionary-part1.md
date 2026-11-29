---
title: "Access VBA中級：Dictionaryで遅いループを直す（パート1：基本とDLookupの置き換え）"
emoji: "📖"
type: "tech"
topics: ["access", "vba", "dictionary", "リファクタリング"]
published: false
---

## はじめに

前回は、既存のAccessアプリを丸ごと書き出して解析する方法を紹介しました。

https://zenn.dev/（第6回のURL）

解析を進めると、「この処理、なぜこんなに遅いのか」という箇所がいくつも見つかります。特によく見かけるのが、**ループの中で何度もテーブルを探している**コードです。

```vb
Do Until rs.EOF
    単価 = DLookup("単価", "M_品目", "品番 = '" & rs!品番 & "'")
    ' ……
    rs.MoveNext
Loop
```

この記事では、こうした処理を **Dictionary（ディクショナリ、辞書）** を使って書き直します。量が多いので、2回に分けます。

- **パート1（この記事）**：Dictionaryの基本操作とハマりどころ、`DLookup` の置き換え
- **パート2**：値に配列やクラスを入れる応用、キーごとの集計、2つのファイルの定義の比較、処理時間の計測

Dictionaryは、Access VBAの入門書ではあまり扱われませんが、覚えておくと**クエリや一時テーブルを作らずに済む場面が一気に増える**道具です。基本から順に説明します。

---

## 1. なぜループの中のDLookupは遅いのか

### 1-1. DLookupは1回ごとにクエリを実行している

`DLookup` は便利な関数ですが、中では**呼ぶたびにSQLを組み立てて、テーブルを検索しています**。

取込データが1万行あれば、ループの中の `DLookup` は1万回、つまり1万回のクエリが実行されます。マスタがネットワーク上のバックエンドにあれば、その1万回すべてがネットワーク越しです。

### 1-2. FindFirstも毎回探している

`DLookup` の代わりに、マスタのRecordsetを開いておいて `FindFirst` で探すコードもよく見かけます。

```vb
Set rsMaster = db.OpenRecordset("M_品目", dbOpenDynaset)
Do Until rs.EOF
    rsMaster.FindFirst "品番 = '" & rs!品番 & "'"
    If Not rsMaster.NoMatch Then 単価 = rsMaster!単価
    rs.MoveNext
Loop
```

クエリの回数は減りますが、`FindFirst` は**条件に合うレコードを探して、Recordsetの中を順に見ていきます**。マスタが大きいほど、1回の検索に時間がかかります。

### 1-3. 解決策：最初に1回だけ読んで、手元に索引を作る

どちらも、「同じマスタを何度も探しに行く」ことが遅さの原因です。

そこで、**最初にマスタを1回だけ全部読んで、「品番 → 単価」の対応表をメモリ上に作っておく**ことを考えます。あとは、その対応表で品番を引けば、テーブルを見に行く必要はありません。

この「対応表」を作る道具が、Dictionaryです。

---

## 2. Dictionaryとは

### 2-1. 「キー」で「値」を引く入れ物

Dictionaryは、**キー（見出し）と値（中身）を組にして入れておく入れ物**です。国語辞典で、見出し語から意味を引くのと同じ形です。

| キー（見出し） | 値（中身） |
|---|---|
| A-1001 | 1200 |
| A-1002 | 850 |
| B-2001 | 3400 |

`辞書("A-1002")` と書けば、`850` が返ってきます。

### 2-2. なぜ速いのか

Dictionaryは、キーから「どこにしまったか」をすぐに計算できる仕組み（ハッシュ）で値を管理しています。そのため、**中身が10件でも10万件でも、1回の検索はほぼ一瞬**です。

`FindFirst` が「本を1ページ目から順にめくって探す」動きだとすれば、Dictionaryは「索引から一発でページを開く」動きです。

### 2-3. Collectionとの違い

VBAには、似た入れ物として `Collection` もあります。Dictionaryとの違いは次のとおりです。

| | Collection | Dictionary |
|---|---|---|
| キーがあるか調べる | できない（エラーで判定するしかない） | `Exists` で調べられる |
| キーの一覧を取り出す | できない | `Keys` で取り出せる |
| 値の上書き | できない（削除して追加し直す） | `辞書(キー) = 値` で上書きできる |
| 大文字と小文字の区別 | 区別しない | 選べる |
| 参照設定 | 不要（VBAに標準で入っている） | Microsoft Scripting Runtime |

キーで引く用途なら、Dictionaryのほうが圧倒的に使いやすいです。

---

## 3. 準備：2つの書き方

Dictionaryは、Windowsに標準で入っている **Microsoft Scripting Runtime** というライブラリの機能です。使い方は2通りあります。

### 3-1. 参照設定をする（事前バインディング）

VBEの「ツール」→「参照設定」で、**Microsoft Scripting Runtime** にチェックを入れます。

```vb
Dim 辞書 As Scripting.Dictionary
Set 辞書 = New Scripting.Dictionary
```

`辞書.` と打つと、使えるメソッドやプロパティの候補が表示されるので、**覚えるまではこちらがおすすめ**です。この記事のサンプルも、こちらの書き方で書きます。

### 3-2. 参照設定をしない（遅延バインディング）

```vb
Dim 辞書 As Object
Set 辞書 = CreateObject("Scripting.Dictionary")
```

参照設定が不要なので、配布先のPCで参照設定のエラーが出る心配がありません。前回までの記事で `CreateObject("Scripting.Dictionary")` と書いていたのは、こちらの書き方です。

使える機能はどちらも同じです。開発中は事前バインディングで書いて、配布前に遅延バインディングに切り替える、という使い方もできます。

:::message
2024年に、MicrosoftがWindowsのVBScriptを段階的に廃止すると発表しました。「Dictionaryも使えなくなるのでは」と心配する声がありましたが、廃止の対象はVBScript本体（vbscript.dll）で、Dictionaryを含むScripting Runtime（scrrun.dll）は対象外だとMicrosoftが説明しています。影響を受けるのは、`VBScript.RegExp`（正規表現）を参照しているコードです。
:::

---

## 4. 基本操作

ここからは、イミディエイトウィンドウで試しながら読んでみてください。標準モジュールに次のプロシージャを書いて、1行ずつ動かすと理解が早いです。

### 4-1. 追加する：Add

```vb
Dim 辞書 As Scripting.Dictionary
Set 辞書 = New Scripting.Dictionary

辞書.Add "A-1001", 1200
辞書.Add "A-1002", 850
辞書.Add "B-2001", 3400

Debug.Print 辞書.Count   ' → 3
```

`Add キー, 値` の順です。**同じキーをもう一度 `Add` すると、エラーになります**。

```vb
辞書.Add "A-1001", 9999
' → 実行時エラー 457「このキーは既にこのコレクションの要素に割り当てられています。」
```

### 4-2. 追加または上書きする：辞書(キー) = 値

`Add` の代わりに、次のように書くこともできます。

```vb
辞書("A-1001") = 1300   ' 既にあるキー → 値が上書きされる
辞書("C-3001") = 500    ' ないキー → 追加される
```

| 書き方 | キーがないとき | キーがあるとき |
|---|---|---|
| `辞書.Add キー, 値` | 追加 | **エラー** |
| `辞書(キー) = 値` | 追加 | **上書き** |

どちらを使うかは、「同じキーが来たらどうしたいか」で選びます。

- 同じキーが来るのはおかしい（マスタの主キーなど）→ `Add` でエラーにして気づく
- 後から来た値で上書きしたい → `辞書(キー) = 値`

### 4-3. 値を取り出す：辞書(キー)

```vb
Debug.Print 辞書("A-1002")        ' → 850
Debug.Print 辞書.Item("A-1002")   ' → 850（同じ意味）
```

`Item` は省略できるので、普通は `辞書("A-1002")` と書きます。

### 4-4. キーがあるか調べる：Exists

```vb
Debug.Print 辞書.Exists("A-1002")   ' → True
Debug.Print 辞書.Exists("Z-9999")   ' → False
```

**値を取り出す前に、必ず `Exists` で確かめます**。理由は次の5章で説明しますが、Dictionaryでいちばん大事なルールです。

```vb
If 辞書.Exists(品番) Then
    単価 = 辞書(品番)
Else
    ' マスタにない品番
End If
```

### 4-5. 削除する：Remove、RemoveAll

```vb
辞書.Remove "C-3001"   ' 1件削除（ないキーを指定するとエラー）
辞書.RemoveAll         ' 全件削除
```

### 4-6. 全件を順に処理する：Keys、Items

```vb
Dim キー As Variant

For Each キー In 辞書.Keys
    Debug.Print キー, 辞書(キー)
Next キー
```

`Keys` はキーの一覧、`Items` は値の一覧を、配列で返します。

```vb
Dim キー一覧 As Variant
キー一覧 = 辞書.Keys
Debug.Print キー一覧(0)   ' → 最初に追加したキー（配列は 0 から始まる）
```

ポイントは次の2つです。

- `For Each` の変数は `Variant` 型にする（`String` 型ではエラーになる）
- 順番は**追加した順**。キーの順に並べ替えた順番ではない

### 4-7. よく使うメンバーのまとめ

| メンバー | 内容 |
|---|---|
| `Add キー, 値` | 追加（同じキーがあるとエラー） |
| `辞書(キー) = 値` | 追加または上書き |
| `辞書(キー)` | 値を取り出す |
| `Exists(キー)` | キーがあるか（True / False） |
| `Remove キー` | 1件削除 |
| `RemoveAll` | 全件削除 |
| `Count` | 件数 |
| `Keys` | キーの一覧（配列） |
| `Items` | 値の一覧（配列） |
| `CompareMode` | キーの大文字と小文字を区別するか |

---

## 5. ハマりどころ

Dictionaryは便利ですが、知らないと見つけにくい不具合を生む性質がいくつかあります。ここはしっかり押さえてください。

### 5-1. ないキーを読むと、キーが追加される

いちばん大事な点です。次のコードを試してみてください。

```vb
Set 辞書 = New Scripting.Dictionary
辞書.Add "A-1001", 1200

Debug.Print 辞書.Count            ' → 1
Debug.Print 辞書("Z-9999")        ' → 何も表示されない（エラーにならない）
Debug.Print 辞書.Count            ' → 2 ！
Debug.Print 辞書.Exists("Z-9999") ' → True ！
```

存在しないキーを `辞書(キー)` で読むと、**エラーにならず、そのキーが中身の空（Empty）の状態で追加されます**。

その結果、次のような不具合が起きます。

- マスタにない品番なのに、単価が `Empty`（計算では 0 扱い）になって、そのまま処理が進む
- 一度読んだだけで `Exists` が `True` を返すようになり、「マスタにない」判定ができなくなる
- `Count` や `Keys` に、マスタにないキーが紛れ込む

**値を読む前には、必ず `Exists` で確かめる**。これを習慣にしてください。

### 5-2. キーの型が違うと、別のキーになる

```vb
Set 辞書 = New Scripting.Dictionary
辞書.Add 1, "数値の1"
辞書.Add "1", "文字列の1"   ' エラーにならない＝別のキー

Debug.Print 辞書.Count       ' → 2
Debug.Print 辞書.Exists(1)   ' → True
Debug.Print 辞書.Exists("1") ' → True
```

画面で見ると同じ `1` でも、**数値の `1` と文字列の `"1"` は、別のキー**として扱われます。

Accessでは、これが次のような形で起きます。

- 辞書は、マスタの `得意先コード`（数値型）をそのままキーにして作った
- 検索するときは、テキストボックスの値（文字列）で引いた
- → 同じコードなのに `Exists` が `False` になる

対策は、**キーは必ず `CStr` で文字列にそろえる**ことです。辞書を作るときも、引くときも、同じルールにします。

```vb
' 作るとき
辞書.Add CStr(rs!得意先コード.Value), rs!得意先名.Value

' 引くとき
If 辞書.Exists(CStr(Me.txt得意先コード)) Then ...
```

### 5-3. Nullはキーにできない（CStrでエラーになる）

5-2のルールで `CStr` を使うと、フィールドの値が `Null` のときにエラーになります。

```vb
辞書.Add CStr(rs!品番.Value), ...
' 品番が Null だと → 実行時エラー 94「Null の使い方が不正です。」
```

キーにするフィールドに `Null` が入る可能性があるなら、`Null` を飛ばすか、`Nz` で置き換えます。

```vb
If Not IsNull(rs!品番.Value) Then
    辞書(CStr(rs!品番.Value)) = rs!単価.Value
End If
```

### 5-4. Recordsetのフィールドは .Value を付けて入れる

意外と見落としやすいのがこれです。

```vb
' よくない書き方
Do Until rs.EOF
    辞書.Add CStr(rs!品番.Value), rs!単価   ' ← .Value がない
    rs.MoveNext
Loop
rs.Close

Debug.Print 辞書("A-1001")   ' → エラー、または最後のレコードの値
```

`rs!単価` は、厳密には「単価の値」ではなく、**「単価フィールドというオブジェクト」**です。`Add` の値にそのまま渡すと、値ではなくフィールドのオブジェクト自体が辞書に入ります。

その結果、

- `MoveNext` するたびに、辞書の中の値がすべて「今のレコードの単価」に変わって見える
- `rs.Close` の後に読むとエラーになる

ということが起きます。**Recordsetの値を辞書に入れるときは、必ず `.Value` を付けます**。

```vb
辞書.Add CStr(rs!品番.Value), rs!単価.Value
```

:::message
`変数 = rs!単価` のように普通の変数に代入するときは、自動的に値が取り出されるので `.Value` がなくても動きます。辞書やCollectionの `Add` のように、**オブジェクトをそのまま受け取れる場所に渡すとき**だけ問題になります。迷ったら、いつも `.Value` を付けておけば安全です。
:::

### 5-5. 大文字と小文字：CompareMode

既定では、キーの大文字と小文字は**区別されます**。

```vb
Set 辞書 = New Scripting.Dictionary
辞書.Add "abc-001", 100
Debug.Print 辞書.Exists("ABC-001")   ' → False
```

区別したくない場合は、`CompareMode` を `vbTextCompare` にします。

```vb
Set 辞書 = New Scripting.Dictionary
辞書.CompareMode = vbTextCompare   ' ← 何か追加する前に設定する
辞書.Add "abc-001", 100
Debug.Print 辞書.Exists("ABC-001")   ' → True
```

`CompareMode` は、**辞書が空のうちにしか変更できません**。1件でも追加した後に設定しようとするとエラーになります。

:::message alert
日本語の環境で `vbTextCompare` にすると、大文字と小文字だけでなく、**全角と半角、ひらがなとカタカナなどの違いも同じとみなされる**ことがあります。品番やコードのように、文字の違いをきちんと区別すべきキーでは、意図しない一致が起きないか、実際のデータで確認してから使ってください。迷ったら、既定のまま（区別する）にして、キーを作るときに `UCase` や `Trim` でそろえるほうが安全です。
:::

### 5-6. 前後の空白

テキストファイルやExcelから取り込んだデータでは、`"A-1001 "` のように、後ろに空白が付いていることがあります。これも別のキーになります。取込データをキーにするときは、`Trim` も合わせて使うのがおすすめです。

```vb
キー = Trim$(CStr(rs!品番.Value))
```

### ハマりどころのまとめ

| ハマりどころ | 対策 |
|---|---|
| ないキーを読むと追加される | 読む前に必ず `Exists` |
| 数値と文字列で別のキーになる | キーは `CStr` でそろえる |
| `Null` はキーにできない | `IsNull` で飛ばすか `Nz` |
| フィールドのオブジェクトが入る | `.Value` を付ける |
| 大文字と小文字が区別される | `CompareMode`（空のうちに設定） |
| 前後の空白で一致しない | `Trim` |

---

## 6. 実践：DLookupをDictionaryに置き換える

### 6-1. 題材

テキストファイルから取り込んだ発注データ（`T_取込`）を1行ずつチェックし、品目マスタ（`M_品目`）から単価を引いて金額を計算する処理です。

**T_取込**

| 行番号 | 品番 | 数量 | 金額 | エラー |
|---|---|---|---|---|
| 1 | A-1001 | 10 | | |
| 2 | A-1002 | 5 | | |
| 3 | Z-9999 | 3 | | |

**M_品目**

| 品番 | 品名 | 単価 |
|---|---|---|
| A-1001 | ボルトM6 | 1200 |
| A-1002 | ナットM6 | 850 |

### 6-2. Before：ループの中でDLookup

```vb
Public Sub 取込チェック_Before()
    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Dim 単価 As Variant

    Set db = CurrentDb
    Set rs = db.OpenRecordset("SELECT * FROM T_取込 ORDER BY 行番号", dbOpenDynaset)

    Do Until rs.EOF
        単価 = DLookup("単価", "M_品目", "品番 = '" & rs!品番 & "'")

        rs.Edit
        If IsNull(単価) Then
            rs!エラー = "品番がマスタにありません"
        Else
            rs!金額 = rs!数量 * 単価
        End If
        rs.Update

        rs.MoveNext
    Loop

    rs.Close
End Sub
```

問題点は次のとおりです。

- 取込データの行数だけ `DLookup`（＝クエリ）が実行される
- `DLookup` の条件が文字列連結なので、品番に `'` が入ると壊れる（第3回の話）
- 後始末やエラー処理がない（第1回の話）

### 6-3. After：最初に辞書を作って、ループの中では辞書を引く

まず、品目マスタから「品番 → 単価」の辞書を作る関数を用意します。第4回の `clsDaoHelper` を使います。

```vb
' 品目マスタを1回だけ読んで、品番 → 単価 の辞書を作る
Private Function 品目単価の辞書(ByVal db As clsDaoHelper) As Scripting.Dictionary
    Dim 辞書 As Scripting.Dictionary
    Dim rs As DAO.Recordset

    Set 辞書 = New Scripting.Dictionary
    Set rs = db.OpenQuery("SELECT 品番, 単価 FROM M_品目 WHERE 品番 Is Not Null;")

    Do Until rs.EOF
        辞書.Add Trim$(CStr(rs!品番.Value)), rs!単価.Value
        rs.MoveNext
    Loop
    rs.Close

    Set 品目単価の辞書 = 辞書
End Function
```

5章のハマりどころの対策を、ここにまとめて入れています。

- `Null` の品番は、SQLの `WHERE 品番 Is Not Null` で最初から除いておく
- キーは `Trim$(CStr(...))` でそろえる
- 値は `.Value` を付ける
- マスタの品番が重複していたら、`Add` がエラーになって気づける

チェック処理の本体は、次のようになります。

```vb
Public Sub 取込チェック()
    Dim db As clsDaoHelper
    Dim 単価表 As Scripting.Dictionary
    Dim rs As DAO.Recordset
    Dim キー As String

    On Error GoTo ErrHandler

    Set db = New clsDaoHelper
    Set 単価表 = 品目単価の辞書(db)   ' マスタを読むのはここの1回だけ

    Set rs = db.OpenQueryForEdit( _
        "SELECT 行番号, 品番, 数量, 金額, エラー FROM T_取込 ORDER BY 行番号;")

    db.BeginTrans

    Do Until rs.EOF
        キー = Trim$(Nz(rs!品番.Value, ""))

        rs.Edit
        If 単価表.Exists(キー) Then
            rs!金額 = rs!数量 * 単価表(キー)
            rs!エラー = Null
        Else
            rs!金額 = Null
            rs!エラー = "品番がマスタにありません"
        End If
        rs.Update

        rs.MoveNext
    Loop

    db.CommitTrans

ExitProc:
    If Not rs Is Nothing Then rs.Close
    Exit Sub

ErrHandler:
    db.Rollback
    MsgBox Err.Number & ": " & Err.Description, vbExclamation
    Resume ExitProc
End Sub
```

### 6-4. 何が変わったか

| | Before | After |
|---|---|---|
| マスタを読む回数 | 取込の行数だけ | **1回** |
| 品番に `'` が入ったとき | SQLが壊れる | 問題なし（SQLを組み立てていない） |
| マスタにない品番の判定 | `IsNull(DLookup(...))` | `Exists` |
| 更新のまとめ方 | 1件ずつ確定 | トランザクションでまとめて確定 |

ループの中から、テーブルへの問い合わせが完全になくなりました。処理時間がどれくらい変わるかは、パート2で実際に計測します。

---

## 7. もう1つの定番：重複チェック

Dictionaryは「キーがあるか」をすぐに調べられるので、**重複チェック**にも向いています。

取込データの中に、同じ品番が2回以上出てきていないかを調べる例です。

```vb
Public Sub 取込の重複チェック()
    Dim db As clsDaoHelper
    Dim 出現 As Scripting.Dictionary
    Dim rs As DAO.Recordset
    Dim キー As String

    Set db = New clsDaoHelper
    Set 出現 = New Scripting.Dictionary

    Set rs = db.OpenQuery("SELECT 行番号, 品番 FROM T_取込 ORDER BY 行番号;")

    Do Until rs.EOF
        キー = Trim$(Nz(rs!品番.Value, ""))

        If 出現.Exists(キー) Then
            Debug.Print "重複: " & キー & _
                        "（" & 出現(キー) & "行目と" & rs!行番号.Value & "行目）"
        Else
            出現.Add キー, rs!行番号.Value   ' 最初に出てきた行番号を覚えておく
        End If

        rs.MoveNext
    Loop
    rs.Close
End Sub
```

値として「最初に出てきた行番号」を入れておくと、**どの行と重複しているか**まで表示できます。

SQLで `GROUP BY 品番 HAVING Count(*) > 1` と書いても重複している品番はわかりますが、「何行目と何行目か」まで出そうとすると、クエリが複雑になります。1行ずつ読みながら判定できるのが、Dictionaryの強みです。

---

## 8. SQLで済むなら、SQLで書く

ここまで読むと、「全部Dictionaryで書けばいい」と思うかもしれません。ですが、第1回で書いたとおり、**全件に同じ処理をするなら、まずSQLにできないか考える**のが基本です。

たとえば6章の処理は、「マスタにない品番のエラー表示」が不要で、金額の計算だけなら、更新クエリ1本でも書けます。

```sql
UPDATE T_取込 INNER JOIN M_品目 ON T_取込.品番 = M_品目.品番
SET T_取込.金額 = T_取込.数量 * M_品目.単価;
```

使い分けの目安は次のとおりです。

| 場面 | おすすめ |
|---|---|
| 全件に同じ計算・更新をする | **SQL**（更新クエリ） |
| 1行ごとにVBAでしか書けない判定やメッセージがある | **Dictionary** |
| 別のファイル、Excel、テキストファイルのデータと突き合わせる | **Dictionary** |
| 同じマスタを何度も引く（ループの中のDLookupやFindFirst） | **Dictionary** |
| 「何行目と何行目が重複」のように、順番や前後関係を使う | **Dictionary** |

Dictionaryは、SQLの代わりではありません。**ループで書かざるを得ない処理を、速く、読みやすくする道具**です。

---

## まとめ

- ループの中の `DLookup` や `FindFirst` は、同じマスタを何度も探しに行くので遅い
- Dictionaryに最初に1回だけ読み込めば、あとはキーで一瞬で引ける
- 基本操作は `Add`、`辞書(キー)`、`Exists`、`Remove`、`Keys`、`Count`
- ハマりどころは次の6つ
  - ないキーを読むと追加される → **読む前に必ず `Exists`**
  - 数値と文字列で別のキーになる → `CStr` でそろえる
  - `Null` はキーにできない
  - Recordsetのフィールドは `.Value` を付けて入れる
  - 大文字と小文字は既定で区別される
  - 前後の空白に注意
- 全件に同じ処理をするならSQL、ループが必要ならDictionary

---

## 次回予告（パート2）

パート2では、Dictionaryをさらに使いこなします。

- **値に配列やクラスを入れる**：品番で、品名・単価・仕入先などをまとめて引く
- **キーごとに集計する**：得意先別の合計金額や件数を、クエリを作らずに出す
- **2つのファイルの定義を比べる**：前回の解析結果を使って、「片方にしかない項目」「型が違う項目」を一覧にする。拠点ごとに改造されて枝分かれしたアプリを、1本にまとめる前の調査に使えます
- **処理時間を計測する**：DLookup、FindFirst、Dictionaryで、どれくらい差が出るか
