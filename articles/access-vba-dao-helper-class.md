---
title: "Access VBA中級：DAOの定型処理をクラスにまとめて、呼び出し側を半分にする"
emoji: "📦"
type: "tech"
topics: ["access", "vba", "dao", "クラス"]
published: false
---

## はじめに

これまでの記事で、DAOを安全に使うための書き方をいくつか紹介してきました。

- 第1回：`DAO.` を付けた型宣言、`CurrentDb` を変数に入れる、`dbFailOnError`、トランザクション、後始末
  https://zenn.dev/（第1回のURL）
- 第3回：文字列連結をやめて、QueryDefのパラメータで値を渡す
  https://zenn.dev/（第3回のURL）

どれも大事なことですが、**毎回すべてを正しく書くのは大変**です。実際、第3回のサンプルは、検索して結果を表示するだけで30行近くありました。フォームが10個あれば、同じようなコードが10か所に並びます。書き忘れも、修正漏れも起きます。

この記事では、これらの処理を1つのクラスにまとめます。目的は2つです。

- **呼び出し側のコードを短くして、読みやすくする**
- **正しい書き方を、意識しなくても守られる仕組みにする**

---

## 1. 完成形：呼び出し側はこうなる

先に、クラスを使った後のコードを見てください。第3回の検索処理です。

### Before（第3回のコード）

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

### After（クラスを使ったコード）

```vb
Public Sub 受注検索()
    Dim db As clsDaoHelper
    Dim rs As DAO.Recordset

    On Error GoTo ErrHandler

    Set db = New clsDaoHelper
    Set rs = db.OpenQuery("Q_受注検索", _
                          "p得意先名", Me.txt得意先名, _
                          "p開始日", Me.txt開始日, _
                          "p数量", Me.txt数量)

    Do Until rs.EOF
        Debug.Print rs!受注番号, rs!得意先名, rs!受注日
        rs.MoveNext
    Loop

ExitProc:
    If Not rs Is Nothing Then rs.Close
    Exit Sub

ErrHandler:
    MsgBox Err.Number & ": " & Err.Description, vbExclamation
    Resume ExitProc
End Sub
```

QueryDefの作成、パラメータの設定、Recordsetの種類の指定、QueryDefの後始末が、呼び出し側から消えました。残っているのは、**どのクエリに、どの値を渡して、結果をどう使うか**だけです。

:::message
第3回の予告では変数名を `dao` としていましたが、ライブラリ名の `DAO` と大文字小文字が違うだけで紛らわしいので、この記事では `db` にしています。
:::

---

## 2. クラスの全体

クラスモジュールを追加し、名前を `clsDaoHelper` にして、次のコードを貼り付けます。

```vb
Option Compare Database
Option Explicit

'==============================================================
' clsDaoHelper
'   DAOの定型処理（クエリ実行・パラメータ・トランザクション）をまとめたクラス
'==============================================================

Private Const CLASS_NAME As String = "clsDaoHelper"

Private m_ws As DAO.Workspace
Private m_db As DAO.Database
Private m_inTrans As Boolean

'--------------------------------------------------------------
' 生成・破棄
'--------------------------------------------------------------
Private Sub Class_Initialize()
    Set m_ws = DBEngine.Workspaces(0)
    Set m_db = CurrentDb
End Sub

Private Sub Class_Terminate()
    On Error Resume Next
    ' コミットされずに破棄された場合は取り消す（安全装置）
    Rollback
    Set m_db = Nothing
    Set m_ws = Nothing
End Sub

'--------------------------------------------------------------
' プロパティ
'--------------------------------------------------------------
' クラスにない処理をしたいとき用
Public Property Get Database() As DAO.Database
    Set Database = m_db
End Property

Public Property Get InTransaction() As Boolean
    InTransaction = m_inTrans
End Property

'--------------------------------------------------------------
' 読み取り
'--------------------------------------------------------------
' 読み取り専用で開く（dbOpenSnapshot）
Public Function OpenQuery(ByVal nameOrSql As String, _
                          ParamArray params() As Variant) As DAO.Recordset
    Dim args As Variant
    args = params
    Set OpenQuery = OpenCore(nameOrSql, args, dbOpenSnapshot)
End Function

' 更新用に開く（dbOpenDynaset）
Public Function OpenQueryForEdit(ByVal nameOrSql As String, _
                                 ParamArray params() As Variant) As DAO.Recordset
    Dim args As Variant
    args = params
    Set OpenQueryForEdit = OpenCore(nameOrSql, args, dbOpenDynaset)
End Function

' 先頭行・先頭列の値を1つだけ返す（なければ Null）
Public Function Scalar(ByVal nameOrSql As String, _
                       ParamArray params() As Variant) As Variant
    Dim rs As DAO.Recordset
    Dim args As Variant
    args = params

    Set rs = OpenCore(nameOrSql, args, dbOpenForwardOnly)
    If rs.EOF Then
        Scalar = Null
    Else
        Scalar = rs.Fields(0).Value
    End If
    rs.Close
End Function

'--------------------------------------------------------------
' 更新
'--------------------------------------------------------------
' 追加・更新・削除クエリを実行し、影響件数を返す
Public Function Execute(ByVal nameOrSql As String, _
                        ParamArray params() As Variant) As Long
    Dim qdf As DAO.QueryDef
    Dim args As Variant
    args = params

    Set qdf = GetQueryDef(nameOrSql)
    ApplyParams qdf, args
    qdf.Execute dbFailOnError
    Execute = qdf.RecordsAffected
End Function

'--------------------------------------------------------------
' トランザクション
'--------------------------------------------------------------
Public Sub BeginTrans()
    If m_inTrans Then
        Err.Raise vbObjectError + 1001, CLASS_NAME, _
                  "トランザクションは既に開始されています。"
    End If
    m_ws.BeginTrans
    m_inTrans = True
End Sub

Public Sub CommitTrans()
    If Not m_inTrans Then
        Err.Raise vbObjectError + 1002, CLASS_NAME, _
                  "トランザクションが開始されていません。"
    End If
    m_ws.CommitTrans
    m_inTrans = False
End Sub

' トランザクション中でなければ何もしない（エラー処理から気軽に呼べるように）
Public Sub Rollback()
    If m_inTrans Then
        m_ws.Rollback
        m_inTrans = False
    End If
End Sub

'--------------------------------------------------------------
' 内部処理
'--------------------------------------------------------------
Private Function OpenCore(ByVal nameOrSql As String, _
                          ByVal args As Variant, _
                          ByVal rsType As DAO.RecordsetTypeEnum) As DAO.Recordset
    Dim qdf As DAO.QueryDef

    Set qdf = GetQueryDef(nameOrSql)
    ApplyParams qdf, args
    Set OpenCore = qdf.OpenRecordset(rsType)
End Function

' SQL文なら一時QueryDefを作り、そうでなければ保存済みクエリを返す
Private Function GetQueryDef(ByVal nameOrSql As String) As DAO.QueryDef
    If IsSqlText(nameOrSql) Then
        Set GetQueryDef = m_db.CreateQueryDef("", nameOrSql)
    Else
        Set GetQueryDef = m_db.QueryDefs(nameOrSql)
    End If
End Function

Private Function IsSqlText(ByVal s As String) As Boolean
    Dim pos As Long
    Dim firstWord As String

    s = Replace(Replace(Replace(s, vbCr, " "), vbLf, " "), vbTab, " ")
    s = LTrim$(s)

    pos = InStr(s, " ")
    If pos = 0 Then
        firstWord = s
    Else
        firstWord = Left$(s, pos - 1)
    End If

    Select Case UCase$(firstWord)
        Case "SELECT", "PARAMETERS", "INSERT", "UPDATE", "DELETE", "TRANSFORM", _
             "CREATE", "ALTER", "DROP"
            IsSqlText = True
        Case Else
            IsSqlText = False
    End Select
End Function

' 「名前, 値, 名前, 値, ...」の配列をパラメータに設定する
Private Sub ApplyParams(ByVal qdf As DAO.QueryDef, ByVal args As Variant)
    Dim i As Long
    Dim prm As DAO.Parameter
    Dim v As Variant

    ' 引数なし：フォーム参照などのパラメータを Eval で解決する
    If UBound(args) < LBound(args) Then
        For Each prm In qdf.Parameters
            prm.Value = Eval(prm.Name)
        Next prm
        Exit Sub
    End If

    If (UBound(args) - LBound(args) + 1) Mod 2 <> 0 Then
        Err.Raise vbObjectError + 1003, CLASS_NAME, _
                  "パラメータは「名前, 値」の組で指定してください。"
    End If

    For i = LBound(args) To UBound(args) Step 2
        ' テキストボックスなどのコントロールが渡されたら、その値を使う
        If IsObject(args(i + 1)) Then
            v = args(i + 1).Value
        Else
            v = args(i + 1)
        End If
        qdf.Parameters(CStr(args(i))).Value = v
    Next i
End Sub
```

120行ほどありますが、**一度書けば、あとは呼び出すだけ**です。以下、設計のポイントを順に説明します。

---

## 3. 設計のポイント

### 3-1. `CurrentDb` はクラスの中で1回だけ取る

第1回で、`CurrentDb` は呼ぶたびに別のオブジェクトになると書きました。このクラスでは `Class_Initialize` で1回だけ取得し、`m_db` に持っておきます。呼び出し側は `CurrentDb` を意識する必要がなくなります。

### 3-2. 名前とSQLのどちらでも受け付ける

`GetQueryDef` で、渡された文字列が `SELECT` や `UPDATE` などで始まっていればSQL文、そうでなければ保存済みクエリの名前として扱います。

```vb
' 保存済みクエリ
Set rs = db.OpenQuery("Q_受注検索", "p得意先名", Me.txt得意先名)

' SQL文（一時QueryDefになる）
Set rs = db.OpenQuery( _
    "PARAMETERS p品番 Text(20); " & _
    "SELECT * FROM M_品目 WHERE 品番 = [p品番];", _
    "p品番", strHinban)
```

SQL文の場合は、第3回で紹介した `CreateQueryDef("", SQL)` で一時QueryDefを作るので、クエリが保存されて増えていくことはありません。

### 3-3. パラメータは「名前, 値」の組で渡す

`ParamArray` を使って、パラメータを何組でも渡せるようにしています。

```vb
db.OpenQuery "Q_受注検索", "p得意先名", Me.txt得意先名, "p開始日", Me.txt開始日
```

名前と値の数が合わない場合は、エラーにしています。

`ApplyParams` では、値がオブジェクト（テキストボックスなどのコントロール）だった場合に `.Value` を取り出しています。`Me.txt得意先名` をそのまま渡しても、`Me.txt得意先名.Value` と書いても、同じように動きます。

:::message
`ParamArray` の配列は、そのまま別のプロシージャに渡せません。そのため、各メソッドの先頭で `args = params` として、いったん `Variant` 型の変数に入れてから渡しています。
:::

### 3-4. パラメータを渡さなければ、フォーム参照を自動で解決する

パラメータを1つも渡さなかった場合は、第3回で紹介した `Eval(prm.Name)` で、すべてのパラメータを解決します。

```vb
' クエリの条件に [Forms]![F_受注検索]![txt得意先名] が書かれている既存クエリ
Set rs = db.OpenQuery("Q_受注検索_フォーム参照")
```

既存のクエリを書き換えなくても、エラー3061が出なくなります。

### 3-5. 読み取りはSnapshotを既定にする

`OpenQuery` は `dbOpenSnapshot`（読み取り専用）で開きます。更新したい場合は、明示的に `OpenQueryForEdit` を使います。

**メソッド名を見るだけで、そのRecordsetを更新するつもりかどうかがわかる**ようにするためです。読み取りのつもりのコードでうっかり `Edit` を書いても、エラーで気づけます。

:::message
`ParamArray` は引数の最後に置く必要があり、`Optional` 引数と一緒には使えません。そのため、Recordsetの種類を引数で指定する形ではなく、メソッドを分けています。
:::

### 3-6. `Execute` には必ず `dbFailOnError` が付く

第1回で「`Execute` には必ず `dbFailOnError` を付ける」と書きました。クラスの `Execute` は常に `dbFailOnError` を付けて実行するので、**付け忘れが起きません**。戻り値で影響件数も返します。

### 3-7. トランザクションの状態はクラスが管理する

第1回では、`inTrans` フラグを呼び出し側で管理していました。このクラスでは、トランザクション中かどうかをクラスの中で管理します。

- `Rollback` は、トランザクション中でなければ何もしない。エラー処理から、状態を気にせず呼べる
- `Class_Terminate` で、コミットされていなければ自動で取り消す

2つ目は安全装置です。エラー処理で `Rollback` を書き忘れても、クラスの変数が破棄されたときに取り消されます。

### 3-8. クラスの中ではメッセージを出さない

クラスの中には `MsgBox` を書いていません。エラーが起きたら、**そのまま呼び出し側に伝えます**。

エラーをどう見せるか（メッセージを出す、ログに書く、無視して次に進む）は、画面から使うのか、夜間のバッチ処理から使うのかで変わります。クラスの中でメッセージを出してしまうと、バッチ処理の途中で止まってしまいます。判断は呼び出し側に任せます。

クラスの中のQueryDefなどのローカル変数は、エラーでプロシージャを抜けたときにも自動で解放されるので、クラス側にエラー処理を書く必要はありません。

---

## 4. 使い方の例

### 4-1. 値を1つだけ取得する（DLookupの代わり）

```vb
Dim db As clsDaoHelper
Set db = New clsDaoHelper

Dim 単価 As Variant
単価 = db.Scalar( _
    "PARAMETERS p品番 Text(20); SELECT 単価 FROM M_品目 WHERE 品番 = [p品番];", _
    "p品番", strHinban)

If IsNull(単価) Then
    MsgBox "品目が見つかりません"
End If
```

`DLookup` でも同じことはできますが、条件を文字列で組み立てる必要があります。`Scalar` なら、パラメータで値を渡せます。

ループの中で何度も呼ぶ場合も、`CurrentDb` を毎回取得しないぶん、`DLookup` より軽く動きます。

### 4-2. 更新して件数を確認する

```vb
Dim 件数 As Long

件数 = db.Execute( _
    "PARAMETERS p受注番号 Long; " & _
    "UPDATE T_受注 SET 状態 = '出荷済' WHERE 受注番号 = [p受注番号];", _
    "p受注番号", lng受注番号)

If 件数 = 0 Then
    MsgBox "対象の受注が見つかりませんでした"
End If
```

### 4-3. トランザクション

第1回の出荷確定処理を書き換えます。

**Before（第1回のコード）**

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

**After**

```vb
Public Sub 出荷確定()
    Dim db As clsDaoHelper

    On Error GoTo ErrHandler

    Set db = New clsDaoHelper
    db.BeginTrans

    db.Execute "INSERT INTO T_出荷 SELECT ... FROM T_受注 WHERE ..."
    db.Execute "UPDATE T_受注 SET 状態 = '出荷済' WHERE ..."
    db.Execute "DELETE FROM T_出荷_一時"

    db.CommitTrans
    Exit Sub

ErrHandler:
    db.Rollback
    MsgBox "出荷確定でエラーが発生しました。" & vbCrLf & _
           Err.Number & ": " & Err.Description, vbExclamation
End Sub
```

`Workspace` の取得、`inTrans` フラグ、`dbFailOnError`、後始末のラベルがなくなりました。処理の流れ（開始 → 3つの更新 → 確定）がそのまま読めます。

:::message alert
`ErrHandler` で `db.Rollback` を呼んでいますが、`Set db = New clsDaoHelper` より前でエラーが起きると `db` が `Nothing` のままなので、`Rollback` の呼び出しでエラーになります。このサンプルでは `Set` の前に処理がないので問題ありませんが、前に処理を足す場合は `If Not db Is Nothing Then db.Rollback` としてください。
:::

---

## 5. どれくらい短くなったか

| 処理 | Before | After |
|---|---|---|
| パラメータ付きの検索（第3回） | 約30行 | 約20行 |
| トランザクションで3つの更新（第1回） | 約30行 | 約17行 |
| 値を1つ取得（DLookup相当） | 約20行（QueryDefで書いた場合） | 3行 |

行数以上に大きいのは、**呼び出し側に残っているのが「業務の処理」だけになった**ことです。

- `CurrentDb` を何度も呼んでしまう
- `dbFailOnError` を付け忘れる
- 読み取りなのに `dbOpenDynaset` で開く
- トランザクションのフラグ管理を間違える
- QueryDefの後始末を忘れる

第1回で取り上げたこうしたミスは、クラスを使う限り、**呼び出し側のコードには書く場所がなくなります**。

---

## 6. 使うときの注意

### `Dim db As New clsDaoHelper` は使わない

```vb
Dim db As New clsDaoHelper   ' おすすめしない
```

`As New` で宣言すると、変数が初めて使われたときに自動でインスタンスが作られます。一見便利ですが、`Set db = Nothing` の後に `db` に触れると、**新しいインスタンスがこっそり作られます**。トランザクションの状態を持つクラスでは、思わぬ動きの原因になります。`Dim` と `Set ... = New` は分けて書きます。

### インスタンスは処理ごとに作る

アプリ全体で1つのインスタンスを `Public` 変数に持ち続ける作りもできますが、おすすめしません。トランザクションの状態が処理をまたいで残ってしまうことがあるためです。**処理（プロシージャ）ごとに `New` して、終わったら破棄する**のが基本です。

### クラスにない処理は `Database` プロパティで

テーブル定義の操作など、クラスにない処理をしたい場合は、`db.Database` で中の `DAO.Database` を取り出して使えます。

```vb
Dim tdf As DAO.TableDef
For Each tdf In db.Database.TableDefs
    Debug.Print tdf.Name
Next tdf
```

---

## まとめ

- 第1回・第3回の「正しい書き方」を、`clsDaoHelper` クラスにまとめた
- 呼び出し側は「どのクエリに、どの値を渡して、結果をどう使うか」だけを書けばよくなった
- `dbFailOnError`、Snapshotでの読み取り、トランザクションの管理は、クラスが自動で守る
- クラスの中ではメッセージを出さず、エラーの扱いは呼び出し側に任せる

---

## 次回以降

次回からは、このクラスを使いながら、実務でよくある処理を取り上げていきます。

最初のテーマは、**リンクテーブルの再リンク**です。バックエンドの場所が変わったとき、本番と検証を切り替えるとき、配布先のPCごとにリンクを張り直すときの処理を、起動時に自動で行う方法を紹介します。
