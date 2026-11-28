---
title: "Access VBA中級：DAOで「動くけど危ない」コードを直す"
emoji: "🗃️"
type: "tech"
topics: ["access", "vba", "dao", "database"]
published: false
---

## はじめに

Access VBAで `OpenRecordset` を開いてループを回す。ここまでは書ける人が多いと思います。

ただ、既存アプリの改修をしていると、**「動いてはいるけど、遅い」「たまにおかしなデータになる」**というコードによく出会います。この記事では、DAOでよく見かける書き方を取り上げて、何が問題か、どう直すかをビフォーアフターで説明します。

### 想定している読者

- Recordsetを開いてループする処理は書ける
- `CurrentDb` や `Execute` を、なんとなく使っている
- 既存アプリの保守・改修をしている

VBEの使い方やDAOの基本構文の説明は省きます。

---

## 1. 型は `DAO.` を付けて宣言する

### よくある書き方

```vb
Dim db As Database
Dim rs As Recordset
```

### 何が問題か

参照設定にADO（Microsoft ActiveX Data Objects）も入っていると、`Recordset` がDAOとADOのどちらを指すかは**参照設定の優先順位で決まります**。別のPCや別のファイルに持っていったときに、`型が一致しません` が出る原因になります。

### 直し方

```vb
Dim db As DAO.Database
Dim rs As DAO.Recordset
```

ライブラリ名を付けておけば、参照設定の順番に影響されません。ADOを使う場合も `ADODB.Recordset` と書く習慣にしておくと安全です。

---

## 2. `CurrentDb` は呼ぶたびに別物になる

### よくある書き方

```vb
CurrentDb.Execute "UPDATE T_受注 SET 状態 = '出荷済' WHERE 出荷日 IS NOT NULL", dbFailOnError
Debug.Print CurrentDb.RecordsAffected   ' → 0 になる
```

### 何が問題か

`CurrentDb` は呼び出すたびに、**新しい `Database` オブジェクトを作って返します**。1行目と2行目の `CurrentDb` は別のインスタンスなので、2行目では1行目の結果が取れません。

次のコードも同じ理由でエラーになります。

```vb
Dim tdf As DAO.TableDef
Set tdf = CurrentDb.TableDefs("T_受注")
Debug.Print tdf.Name   ' → 実行時エラー 3420「オブジェクトが無効か、設定されていません」
```

`CurrentDb` で作られた `Database` は、行が終わった時点で参照がなくなり破棄されます。その配下の `TableDef` も使えなくなります。

### 直し方

変数に入れて、処理の間はそれを使い回します。

```vb
Dim db As DAO.Database
Set db = CurrentDb

db.Execute "UPDATE T_受注 SET 状態 = '出荷済' WHERE 出荷日 IS NOT NULL", dbFailOnError
Debug.Print db.RecordsAffected   ' → 更新件数が取れる

Dim tdf As DAO.TableDef
Set tdf = db.TableDefs("T_受注")
Debug.Print tdf.Name             ' → 正常に動く
```

ループの中で `CurrentDb` を何度も呼ぶと、そのたびにオブジェクトが作られるので遅くもなります。

:::message
`DBEngine(0)(0)` も現在のデータベースを返し、`CurrentDb` より速いです。ただし、コレクション（`TableDefs` など）が最新の状態に更新されていないことがあります。特別な理由がなければ、`CurrentDb` を変数に入れて使う方法で十分です。
:::

---

## 3. `Execute` には必ず `dbFailOnError` を付ける

### よくある書き方

```vb
db.Execute "INSERT INTO T_出荷 SELECT * FROM T_出荷_一時"
```

### 何が問題か

`dbFailOnError` を付けないと、**キー重複や入力規則違反のレコードは、エラーも出ずに飛ばされます**。
100件追加したつもりが実は95件しか入っていなかった、ということが起きても気づけません。

### 直し方

```vb
db.Execute "INSERT INTO T_出荷 SELECT * FROM T_出荷_一時", dbFailOnError
```

`dbFailOnError` を付けると、エラーが発生した時点で実行時エラーになり、そのSQLによる更新は取り消されます。エラー処理で拾えるので、「黙って一部だけ失敗する」状態を防げます。

:::message alert
`DoCmd.RunSQL` も同じように使えますが、確認メッセージが出るので `DoCmd.SetWarnings False` と組み合わせて使われがちです。`SetWarnings` を戻し忘れると、ほかの処理の警告まで出なくなります。VBAから更新SQLを流すなら `db.Execute ... , dbFailOnError` に統一するのがおすすめです。
:::

---

## 4. 1件ずつ更新するループは、SQL 1本にできないか考える

### よくある書き方

```vb
Set rs = db.OpenRecordset("SELECT * FROM T_受注 WHERE 出荷日 IS NOT NULL", dbOpenDynaset)
Do Until rs.EOF
    rs.Edit
    rs!状態 = "出荷済"
    rs.Update
    rs.MoveNext
Loop
```

### 何が問題か

動きますが、レコードの数だけ `Edit` → `Update` が実行されます。件数が多い場合や、リンクテーブル（特にネットワーク越しのバックエンド）では、目に見えて遅くなります。

### 直し方

条件が同じなら、更新クエリ1本で済みます。

```vb
db.Execute "UPDATE T_受注 SET 状態 = '出荷済' WHERE 出荷日 IS NOT NULL", dbFailOnError
```

ループが必要なのは、**1件ごとに前のレコードの値を使う計算**（累計、採番、前回値との比較など）や、VBAの関数でしか書けない判定がある場合です。「全件に同じ処理をしている」なら、まずSQLにできないか考えます。

---

## 5. Recordsetの種類を選ぶ

`OpenRecordset` の第2引数を省略していませんか。省略すると、ローカルテーブルなら `dbOpenTable`、リンクテーブルやクエリなら `dbOpenDynaset` になります。

| 種類 | 更新 | 主な用途 |
|---|---|---|
| `dbOpenTable` | ○ | ローカルテーブルだけ。インデックスを使った `Seek` ができる |
| `dbOpenDynaset` | ○ | 読み書きの標準。リンクテーブルでも使える |
| `dbOpenSnapshot` | × | 読むだけのとき。結果をまとめて取得する |
| `dbOpenForwardOnly` | × | 先頭から1回読むだけのとき。`MovePrevious` などはできない |

読むだけの処理なら `dbOpenSnapshot` や `dbOpenForwardOnly` にしておくと、**書き込みを意図していないことがコードから読み取れます**。うっかり `Edit` を書いてもエラーになるので、事故防止にもなります。

```vb
' マスタを読んでコンボの候補を作るだけ
Set rs = db.OpenRecordset("SELECT 品番, 品名 FROM M_品目 ORDER BY 品番", dbOpenSnapshot)
```

---

## 6. `RecordCount` は件数とは限らない

### よくある書き方

```vb
Set rs = db.OpenRecordset("SELECT * FROM T_受注 WHERE 状態 = '未出荷'", dbOpenDynaset)
If rs.RecordCount = 0 Then
    MsgBox "対象データがありません"
    Exit Sub
End If
MsgBox rs.RecordCount & " 件を処理します"   ' → 1 と表示されることがある
```

### 何が問題か

`dbOpenDynaset` や `dbOpenSnapshot` の `RecordCount` は、**それまでに読み込んだレコードの数**です。開いた直後は、データがあれば1、なければ0になっていることが多いです。

### 直し方

「0件かどうか」だけ知りたいなら、`EOF` を見るのが確実です。

```vb
If rs.EOF Then
    MsgBox "対象データがありません"
    Exit Sub
End If
```

正確な件数が必要なら、`MoveLast` してから `RecordCount` を読みます。

```vb
rs.MoveLast
lngCount = rs.RecordCount
rs.MoveFirst
```

ただし、件数を知るためだけに全件を読むのは無駄です。件数だけが目的なら `SELECT Count(*) ...` を投げるか、`DCount` を使う方が軽く済みます。

---

## 7. まとめて更新するならトランザクションで包む

### よくある書き方

```vb
db.Execute "INSERT INTO T_出荷 SELECT ... FROM T_受注 WHERE ...", dbFailOnError
db.Execute "UPDATE T_受注 SET 状態 = '出荷済' WHERE ...", dbFailOnError
db.Execute "DELETE FROM T_出荷_一時", dbFailOnError
```

### 何が問題か

2本目でエラーが出ると、1本目の追加だけが残ります。**出荷データはあるのに受注は未出荷のまま**、という整合しない状態になります。

### 直し方

`Workspace` のトランザクションで、まとめて成功するか、まとめて取り消すかにします。

```vb
Public Sub 出荷確定()
    Dim ws As DAO.Workspace
    Dim db As DAO.Database
    Dim inTrans As Boolean

    On Error GoTo ErrHandler

    Set ws = DBEngine.Workspaces(0)
    Set db = CurrentDb

    ws.BeginTrans
    inTrans = True

    db.Execute "INSERT INTO T_出荷 SELECT ... FROM T_受注 WHERE ...", dbFailOnError
    db.Execute "UPDATE T_受注 SET 状態 = '出荷済' WHERE ...", dbFailOnError
    db.Execute "DELETE FROM T_出荷_一時", dbFailOnError

    ws.CommitTrans
    inTrans = False

ExitProc:
    Set db = Nothing
    Set ws = Nothing
    Exit Sub

ErrHandler:
    If inTrans Then ws.Rollback
    MsgBox "出荷確定でエラーが発生しました。" & vbCrLf & _
           Err.Number & ": " & Err.Description, vbExclamation
    Resume ExitProc
End Sub
```

ポイントは次の3つです。

- `inTrans` フラグで、トランザクション中かどうかを管理する（`BeginTrans` 前のエラーで `Rollback` するとエラーになるため）
- エラー処理では、先に `Rollback` してからメッセージを出す
- 後始末は `ExitProc` にまとめ、正常終了でもエラーでも必ず通るようにする

---

## 8. Recordsetの後始末をエラー時も通す

### よくある書き方

```vb
Set rs = db.OpenRecordset("...", dbOpenDynaset)
Do Until rs.EOF
    ' 処理（ここでエラーが出ると…）
    rs.MoveNext
Loop
rs.Close
Set rs = Nothing
```

### 何が問題か

ループの途中でエラーが出ると、`rs.Close` を通らずに抜けます。開きっぱなしのRecordsetが残ると、レコードのロックが残ったり、テーブルのデザイン変更ができなくなったりします。

### 直し方

トランザクションの例と同じく、後始末を出口にまとめます。

```vb
Public Sub 単価チェック()
    Dim db As DAO.Database
    Dim rs As DAO.Recordset

    On Error GoTo ErrHandler

    Set db = CurrentDb
    Set rs = db.OpenRecordset("SELECT 品番, 単価 FROM M_品目", dbOpenSnapshot)

    Do Until rs.EOF
        If Nz(rs!単価, 0) <= 0 Then
            Debug.Print "単価未設定: " & rs!品番
        End If
        rs.MoveNext
    Loop

ExitProc:
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing
    Set db = Nothing
    Exit Sub

ErrHandler:
    MsgBox Err.Number & ": " & Err.Description, vbExclamation
    Resume ExitProc
End Sub
```

`OpenRecordset` の前でエラーになった場合、`rs` は `Nothing` のままなので、`If Not rs Is Nothing` で確認してから `Close` します。

---

## まとめ

| よくある書き方 | 直し方 |
|---|---|
| `Dim rs As Recordset` | `Dim rs As DAO.Recordset` |
| `CurrentDb` を何度も呼ぶ | 変数に入れて使い回す |
| `Execute` にオプションなし | `dbFailOnError` を付ける |
| 全件同じ更新をループで | 更新クエリ1本にする |
| `OpenRecordset` の種類を省略 | 読むだけなら `dbOpenSnapshot` など |
| `RecordCount` で件数判定 | 0件判定は `EOF`、件数は `Count(*)` |
| 複数の更新をそのまま実行 | トランザクションで包む |
| 後始末がエラー時に通らない | 出口にまとめて必ず通す |

どれも、書いた直後は問題なく動きます。問題が出るのは、データが増えたとき、別のPCに配布したとき、想定外のデータが入ったときです。既存アプリを改修するときは、まずこのあたりを確認してみてください。

次回は、DAOでは足りなくなる場面と、ADOでSQL Serverに接続する方法を扱う予定です。
