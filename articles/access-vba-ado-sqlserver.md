---
title: "Access VBA中級：DAOでは足りなくなる場面と、ADOでSQL Serverにつなぐ方法"
emoji: "🔌"
type: "tech"
topics: ["access", "vba", "ado", "sqlserver"]
published: false
---

## はじめに

前回は、DAOでよく見かける「動くけど危ない」コードを取り上げました。

https://zenn.dev/（前回記事のURL）

Accessのテーブルや、リンクテーブルを扱うだけならDAOで十分です。ただ、バックエンドをSQL Serverに移すと、**DAOだけでは書きにくい処理**が出てきます。

この記事では、まず「DAOのままでいい場面」と「ADOを使ったほうがいい場面」を整理します。そのうえで、ADOでSQL Serverに接続し、パラメータ付きのSQLやストアドプロシージャを実行する方法を説明します。

### 想定している読者

- DAOでRecordsetの読み書きは書ける
- バックエンドがSQL Server、またはSQL Serverへの移行を検討している
- リンクテーブルやパススルークエリを使ったことがある

---

## 1. DAOのままでいい場面

最初に強調しておくと、**SQL Serverを使うなら必ずADO、というわけではありません**。次のような場合は、DAOのままで問題ありません。

- **リンクテーブル**経由で、フォームやレポートにデータを表示・入力する
- 単純な抽出や更新を、リンクテーブルに対するクエリで行う
- 固定のSQLを**パススルークエリ**でSQL Serverに直接流す

フォームのレコードソースにリンクテーブルを使う構成は、Accessらしい作り方で、無理にADOへ書き換える必要はありません。

---

## 2. DAOでは足りなくなる場面

### 2-1. ユーザーの入力値を使ってSQLを組み立てたい

DAOでSQL Serverに直接SQLを流すにはパススルークエリを使いますが、**パススルークエリにはパラメータがありません**。そのため、入力値を文字列連結でSQLに埋め込むことになります。

```vb
' よくある書き方（DAOのパススルー）
Dim qdf As DAO.QueryDef
Set qdf = CurrentDb.CreateQueryDef("")
qdf.Connect = "ODBC;Driver={ODBC Driver 18 for SQL Server};Server=SV-DB01;" & _
              "Database=生産管理;Trusted_Connection=Yes;"
qdf.SQL = "SELECT * FROM dbo.得意先 WHERE 得意先名 LIKE '%" & Me.txt検索 & "%'"
qdf.ReturnsRecords = True
Set rs = qdf.OpenRecordset(dbOpenSnapshot)
```

この書き方には、次の問題があります。

- 入力に `'`（シングルクォート）が含まれるとSQLが壊れる（例：`O'Brien商会`）
- 悪意のある入力でSQLを書き換えられる（SQLインジェクション）
- 日付の書式（`#2026/11/29#` と `'2026-11-29'`）をAccessとSQL Serverで書き分ける必要がある

`Replace(値, "'", "''")` でエスケープする対処もありますが、すべての箇所で漏れなく書くのは大変です。

### 2-2. ストアドプロシージャの戻り値や出力パラメータを受け取りたい

パススルークエリでも `EXEC` でストアドプロシージャは呼べます。ただし、**戻り値（RETURN）や出力パラメータ（OUTPUT）を素直に受け取る方法がありません**。「処理結果のコード」や「採番した番号」をVBA側で受け取りたい場合は、ADOのほうが自然に書けます。

### 2-3. リンクテーブルが遅い

リンクテーブルに対するクエリで、SQL Serverが解釈できない条件（VBAの関数やフォームの値を含む式など）があると、Access側に大量のデータを取得してから絞り込むことがあります。件数が増えると極端に遅くなります。SQL Server側で絞り込んだ結果だけを受け取りたい場合も、ADOでSQLを直接送るのが有効です。

### 2-4. リンクテーブルを持ちたくない

テーブルのリンク情報はAccessファイルの中に保存されます。接続先の切り替え（本番と検証など）や、配布先ごとの再リンクが面倒な場合、**接続文字列だけで完結する**ADOのほうが管理しやすくなります。

### 使い分けのまとめ

| やりたいこと | DAO | ADO |
|---|---|---|
| フォーム・レポートへの表示、入力 | ◎ リンクテーブル | △ |
| 固定のSQLをSQL Serverに流す | ○ パススルー | ○ |
| 入力値を使ったSQL | △ 文字列連結になる | ◎ パラメータ |
| ストアドの戻り値・出力パラメータ | × | ◎ |
| Excel VBAなど他のOfficeと共通化 | △ | ◎ |

---

## 3. 準備：ドライバと参照設定

### OLE DBドライバ

ADOからSQL Serverにつなぐには、OLE DBプロバイダが必要です。現在は **Microsoft OLE DB Driver for SQL Server（MSOLEDBSQL）** を使います。

:::message alert
古い記事でよく見かける `Provider=SQLOLEDB` は、Windowsに標準で入っている古いプロバイダです。新しいデータ型や暗号化への対応が不十分なので、新しく書くコードでは `MSOLEDBSQL` を使います。
:::

ドライバはMicrosoftのサイトからダウンロードして、**Accessを使う各PCにインストール**します。バージョンによってプロバイダ名が変わるので注意してください。

| バージョン | プロバイダ名 |
|---|---|
| 18.x | `MSOLEDBSQL` |
| 19.x | `MSOLEDBSQL19` |

### 参照設定

VBEの「ツール」→「参照設定」で、**Microsoft ActiveX Data Objects 6.1 Library** にチェックを入れます。

前回も書いたとおり、DAOとADOの両方に `Recordset` があるので、型は必ず `ADODB.Recordset` のようにライブラリ名を付けて宣言します。

---

## 4. 接続する

### 接続文字列

```vb
Private Const CONN_STR As String = _
    "Provider=MSOLEDBSQL19;" & _
    "Data Source=SV-DB01;" & _
    "Initial Catalog=生産管理;" & _
    "Integrated Security=SSPI;" & _
    "DataTypeCompatibility=80;" & _
    "Use Encryption for Data=Mandatory;" & _
    "Trust Server Certificate=True;"
```

| 項目 | 意味 |
|---|---|
| `Data Source` | サーバー名（名前付きインスタンスなら `SV-DB01\SQLEXPRESS`） |
| `Initial Catalog` | データベース名 |
| `Integrated Security=SSPI` | Windows認証。SQL Server認証なら `User ID=...;Password=...;` |
| `DataTypeCompatibility=80` | ADOが扱えないSQL Serverの新しい型を、互換性のある型に変換する |
| `Use Encryption for Data` | 通信の暗号化。バージョン19では既定で必須 |
| `Trust Server Certificate` | サーバー証明書の検証を省略する |

:::message
バージョン19のドライバは、既定で通信の暗号化が必須になりました。社内のSQL Serverが自己署名証明書のままだと、証明書エラーで接続できません。その場合の暫定対応が `Trust Server Certificate=True` です。本来はサーバーに正式な証明書を入れるのが望ましいので、インフラ担当と相談してください。
:::

:::message alert
SQL Server認証のパスワードを、VBAのコードに直接書くのは避けてください。Accessファイルを開ける人なら誰でも読めてしまいます。社内であれば、Windows認証を使うのがおすすめです。
:::

### 接続を開く関数

接続処理は、標準モジュールに1か所だけ書いておきます。

```vb
Public Function OpenConnection() As ADODB.Connection
    Dim cn As ADODB.Connection
    Set cn = New ADODB.Connection

    cn.ConnectionTimeout = 15   ' 接続待ち（秒）
    cn.CommandTimeout = 30      ' SQL実行待ち（秒）
    cn.Open CONN_STR

    Set OpenConnection = cn
End Function
```

### 接続は開きっぱなしにしない

アプリ起動時に接続を開いて、終了まで持ち続ける作りを見かけますが、おすすめしません。ネットワークが一瞬切れたり、サーバーが再起動したりすると、その接続は使えなくなります。

**処理の直前に開いて、終わったらすぐ閉じる**のが基本です。OLE DBには接続プール（一度開いた接続を内部で再利用する仕組み）があるので、毎回開いても大きな負担にはなりません。

---

## 5. パラメータ付きでSELECTする

2-1の検索処理を、ADOの `Command` と `Parameters` で書き直します。

```vb
Public Sub 得意先検索(ByVal 検索文字 As String)
    Dim cn As ADODB.Connection
    Dim cmd As ADODB.Command
    Dim rs As ADODB.Recordset

    On Error GoTo ErrHandler

    Set cn = OpenConnection()

    Set cmd = New ADODB.Command
    Set cmd.ActiveConnection = cn
    cmd.CommandType = adCmdText
    cmd.CommandText = _
        "SELECT 得意先コード, 得意先名 " & _
        "FROM dbo.得意先 " & _
        "WHERE 得意先名 LIKE ? " & _
        "ORDER BY 得意先コード"

    cmd.Parameters.Append _
        cmd.CreateParameter("得意先名", adVarWChar, adParamInput, 100, "%" & 検索文字 & "%")

    Set rs = cmd.Execute

    Do Until rs.EOF
        Debug.Print rs!得意先コード, rs!得意先名
        rs.MoveNext
    Loop

ExitProc:
    If Not rs Is Nothing Then
        If rs.State = adStateOpen Then rs.Close
    End If
    If Not cn Is Nothing Then
        If cn.State = adStateOpen Then cn.Close
    End If
    Set rs = Nothing
    Set cmd = Nothing
    Set cn = Nothing
    Exit Sub

ErrHandler:
    MsgBox Err.Number & ": " & Err.Description, vbExclamation
    Resume ExitProc
End Sub
```

ポイントは次のとおりです。

- SQLの中の値を入れる場所は `?` にする
- `?` の順番どおりに `Parameters.Append` する（`CreateParameter` の名前は説明用で、位置で対応します）
- 値はSQL文字列とは別に渡されるので、`'` が含まれていても壊れない。SQLインジェクションも防げる
- 日付も `Date` 型のまま渡せるので、書式を気にする必要がない

### よく使うデータ型

| SQL Serverの型 | ADOの型定数 |
|---|---|
| `nvarchar` | `adVarWChar` |
| `int` | `adInteger` |
| `bigint` | `adBigInt` |
| `decimal` | `adDecimal`（`Precision` と `NumericScale` も設定） |
| `date` | `adDBDate` |
| `datetime` / `datetime2` | `adDBTimeStamp` |
| `bit` | `adBoolean` |

日付を条件にする例です。

```vb
cmd.CommandText = "SELECT * FROM dbo.受注 WHERE 得意先コード = ? AND 受注日 >= ?"
cmd.Parameters.Append cmd.CreateParameter("得意先コード", adVarWChar, adParamInput, 10, strCode)
cmd.Parameters.Append cmd.CreateParameter("受注日", adDBDate, adParamInput, , dteFrom)
```

:::message
`Null` を渡したい場合は、値に `Null` を指定します。テキストボックスが空のときに `""` ではなく `Null` を渡したい場合は、`IIf(Len(Me.txt備考 & "") = 0, Null, Me.txt備考)` のように変換してから渡します。
:::

---

## 6. 更新系のSQLを実行する

更新・追加・削除は、`Execute` の引数で影響件数を受け取れます。

```vb
Dim lngCount As Long

cmd.CommandText = "UPDATE dbo.受注 SET 状態 = ? WHERE 受注番号 = ?"
cmd.Parameters.Append cmd.CreateParameter("状態", adVarWChar, adParamInput, 10, "出荷済")
cmd.Parameters.Append cmd.CreateParameter("受注番号", adInteger, adParamInput, , lng受注番号)

cmd.Execute lngCount, , adExecuteNoRecords

If lngCount = 0 Then
    MsgBox "対象の受注が見つかりませんでした"
End If
```

`adExecuteNoRecords` を付けると、結果セットを返さないSQLであることをADOに伝えられ、無駄なRecordsetが作られません。

DAOの `dbFailOnError` に相当するオプションはありません。ADOでは、**SQL Server側でエラーが起きると、そのままVBAの実行時エラーになります**。

---

## 7. ストアドプロシージャを呼ぶ

2-2の「戻り値や出力パラメータを受け取る」例です。SQL Server側に、次のようなストアドプロシージャがあるとします。

```sql
CREATE PROCEDURE dbo.usp_出荷確定
    @受注番号 int,
    @出荷番号 int OUTPUT
AS
BEGIN
    SET NOCOUNT ON;

    IF NOT EXISTS (SELECT 1 FROM dbo.受注 WHERE 受注番号 = @受注番号 AND 状態 = N'未出荷')
        RETURN 1;   -- 対象なし

    INSERT INTO dbo.出荷 (受注番号, 出荷日)
    VALUES (@受注番号, CAST(GETDATE() AS date));

    SET @出荷番号 = SCOPE_IDENTITY();

    UPDATE dbo.受注 SET 状態 = N'出荷済' WHERE 受注番号 = @受注番号;

    RETURN 0;       -- 正常
END
```

:::message
ストアドプロシージャの先頭には `SET NOCOUNT ON` を書いておきます。これがないと、INSERTやUPDATEのたびに「n行処理されました」というメッセージが返り、ADO側で結果セットや出力パラメータがうまく受け取れない原因になります。
:::

VBAからは次のように呼びます。

```vb
Public Function 出荷確定(ByVal 受注番号 As Long) As Long
    Dim cn As ADODB.Connection
    Dim cmd As ADODB.Command
    Dim lngRet As Long

    On Error GoTo ErrHandler

    Set cn = OpenConnection()

    Set cmd = New ADODB.Command
    Set cmd.ActiveConnection = cn
    cmd.CommandType = adCmdStoredProc
    cmd.CommandText = "dbo.usp_出荷確定"

    ' 戻り値は必ず最初に追加する
    cmd.Parameters.Append cmd.CreateParameter("@RETURN_VALUE", adInteger, adParamReturnValue)
    cmd.Parameters.Append cmd.CreateParameter("@受注番号", adInteger, adParamInput, , 受注番号)
    cmd.Parameters.Append cmd.CreateParameter("@出荷番号", adInteger, adParamOutput)

    cmd.Execute , , adExecuteNoRecords

    lngRet = cmd.Parameters("@RETURN_VALUE").Value

    If lngRet = 0 Then
        出荷確定 = cmd.Parameters("@出荷番号").Value
    Else
        出荷確定 = 0   ' 対象なし
    End If

ExitProc:
    If Not cn Is Nothing Then
        If cn.State = adStateOpen Then cn.Close
    End If
    Set cmd = Nothing
    Set cn = Nothing
    Exit Function

ErrHandler:
    出荷確定 = 0
    MsgBox Err.Number & ": " & Err.Description, vbExclamation
    Resume ExitProc
End Function
```

注意点は次のとおりです。

- パラメータは**ストアドプロシージャの定義と同じ順番**で追加する（既定では名前ではなく位置で対応します）
- 戻り値（`adParamReturnValue`）は先頭に置く
- ストアドプロシージャが結果セットも返す場合、**Recordsetを閉じてからでないと出力パラメータの値は取れない**

INSERT・UPDATEのように複数の更新を1つの処理にまとめたい場合は、このようにSQL Server側のストアドプロシージャに寄せると、Access側のコードがシンプルになります。

---

## 8. トランザクション

VBA側で複数のSQLをまとめて実行したい場合は、`Connection` のトランザクションを使います。考え方は前回のDAOと同じです。

```vb
Public Sub 受注取消(ByVal 受注番号 As Long)
    Dim cn As ADODB.Connection
    Dim cmd As ADODB.Command
    Dim inTrans As Boolean

    On Error GoTo ErrHandler

    Set cn = OpenConnection()
    cn.BeginTrans
    inTrans = True

    Set cmd = New ADODB.Command
    Set cmd.ActiveConnection = cn
    cmd.CommandType = adCmdText

    cmd.CommandText = "DELETE FROM dbo.受注明細 WHERE 受注番号 = ?"
    cmd.Parameters.Append cmd.CreateParameter("受注番号", adInteger, adParamInput, , 受注番号)
    cmd.Execute , , adExecuteNoRecords

    ' 同じパラメータのまま、SQLだけ差し替える
    cmd.CommandText = "DELETE FROM dbo.受注 WHERE 受注番号 = ?"
    cmd.Execute , , adExecuteNoRecords

    cn.CommitTrans
    inTrans = False

ExitProc:
    If Not cn Is Nothing Then
        If cn.State = adStateOpen Then cn.Close
    End If
    Set cmd = Nothing
    Set cn = Nothing
    Exit Sub

ErrHandler:
    If inTrans Then cn.RollbackTrans
    MsgBox "受注取消でエラーが発生しました。" & vbCrLf & _
           Err.Number & ": " & Err.Description, vbExclamation
    Resume ExitProc
End Sub
```

DAOとの違いは、取り消しのメソッド名が `Rollback` ではなく `RollbackTrans` になる点です。

---

## 9. ADOのRecordsetでハマりやすいところ

### `RecordCount` が -1 になる

`cmd.Execute` で取得したRecordsetは、既定で**前方スクロール専用**です。この場合 `RecordCount` は件数がわからないことを示す `-1` になります。

件数が必要なら、クライアント側カーソルで開きます。

```vb
Set rs = New ADODB.Recordset
rs.CursorLocation = adUseClient
rs.Open cmd, , adOpenStatic, adLockReadOnly

Debug.Print rs.RecordCount   ' → 正しい件数
```

`adUseClient` は結果をすべてクライアントに読み込むので、件数が多い場合は `SELECT COUNT(*)` を別に投げるほうが軽く済みます。DAOと同じく、0件かどうかの判定だけなら `rs.EOF` で十分です。

### フォームのレコードソースにしたい

ADOのRecordsetは、`Set Me.Recordset = rs` でフォームに設定できます。ただし、更新できる条件が厳しく、思ったとおりに動かないことが多いです。**入力用のフォームはリンクテーブル、検索や集計の結果表示はADO**、と役割を分けるのが現実的です。

---

## 10. 事前バインディングと遅延バインディング

ここまでのコードは、参照設定を使う**事前バインディング**です。入力補完が効き、`adVarWChar` などの定数もそのまま使えるので、開発中はこちらが便利です。

配布先のPCでADOのバージョンが違うなどの理由で参照設定のエラーが出る場合は、**遅延バインディング**に切り替えます。

```vb
Dim cn As Object
Dim cmd As Object

Set cn = CreateObject("ADODB.Connection")
Set cmd = CreateObject("ADODB.Command")
```

遅延バインディングでは参照設定がないので、`adVarWChar` などの定数が使えません。自分で定数を定義する必要があります。

```vb
' ADO定数（遅延バインディング用）
Public Const adCmdText As Long = 1
Public Const adCmdStoredProc As Long = 4
Public Const adParamInput As Long = 1
Public Const adParamOutput As Long = 2
Public Const adParamReturnValue As Long = 4
Public Const adInteger As Long = 3
Public Const adVarWChar As Long = 202
Public Const adDBDate As Long = 133
Public Const adDBTimeStamp As Long = 135
Public Const adExecuteNoRecords As Long = 128
Public Const adStateOpen As Long = 1
```

:::message
定数の名前を参照設定のものと同じにしておくと、事前バインディングと遅延バインディングをコードの書き換えなしで切り替えやすくなります。ただし、参照設定がある状態でこの定数を定義すると名前が重複するので、切り替えるときは参照設定を外してください。
:::

---

## まとめ

- 表示・入力はリンクテーブル、固定のSQLはパススルークエリで、**DAOのままで十分な場面は多い**
- **入力値を使うSQL**、**ストアドの戻り値・出力パラメータ**、**リンクテーブルの遅さ**が、ADOを使う主な理由になる
- プロバイダは `SQLOLEDB` ではなく `MSOLEDBSQL`。バージョン19は暗号化の設定に注意
- 値は文字列連結ではなく、`?` と `Parameters` で渡す
- 接続は処理の直前に開いて、終わったらすぐ閉じる
- 複数の更新は、トランザクションか、SQL Server側のストアドプロシージャにまとめる

DAOとADOは、どちらかを選ぶものではなく、**場面によって使い分けるもの**です。既存のAccessアプリをSQL Serverに移行するときも、まずはリンクテーブルで動かし、問題の出た処理からADOに置き換えていくと、無理なく進められます。
