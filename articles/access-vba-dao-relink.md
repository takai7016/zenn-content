---
title: "Access VBA中級：リンクテーブルの再リンクを起動時に自動化する"
emoji: "🔗"
type: "tech"
topics: ["access", "vba", "dao", "sqlserver"]
published: false
---

## はじめに

前回は、DAOの定型処理を `clsDaoHelper` クラスにまとめました。

https://zenn.dev/（第4回のURL）

今回からは、このクラスを使って実務でよくある処理を書いていきます。最初のテーマは**リンクテーブルの再リンク**です。

フロントエンド（画面とコード）とバックエンド（データ）を分けたAccessアプリを運用していると、次のような場面に必ず出会います。

- ファイルサーバーの移行で、バックエンドの場所が変わった
- 本番のデータを壊さないように、検証用のバックエンドで動作確認したい
- 配布先のPCで、ドライブの割り当てが違うためにリンクが切れる
- バックエンドの一部をSQL Serverに移行した

そのたびに「外部データ」→「リンクテーブルマネージャー」で手作業で張り直すのは大変です。配布先が多いと、作業漏れも起きます。

この記事では、**起動時にリンクを確認し、必要なら自動で張り直す仕組み**を作ります。

---

## 1. リンク情報はどこにあるか

リンクテーブルは、フロントエンドの中に「接続先」と「元のテーブル名」だけを持っているテーブルです。DAOでは `TableDef` の2つのプロパティで確認できます。

```vb
Dim tdf As DAO.TableDef
For Each tdf In CurrentDb.TableDefs
    If Len(tdf.Connect) > 0 Then
        Debug.Print tdf.Name, tdf.SourceTableName, tdf.Connect
    End If
Next tdf
```

| プロパティ | 内容 |
|---|---|
| `Connect` | 接続先。ローカルテーブルは空文字 |
| `SourceTableName` | 接続先でのテーブル名 |

`Connect` の中身は、接続先によって次のようになります。

```text
' Accessのバックエンド
;DATABASE=\\SV-FILE01\生産管理\生産管理_be.accdb

' SQL Server（ODBC）
ODBC;DRIVER={ODBC Driver 18 for SQL Server};SERVER=SV-DB01;DATABASE=生産管理;Trusted_Connection=Yes;...
```

**再リンクとは、この `Connect` を書き換えて、`RefreshLink` を呼ぶこと**です。

```vb
tdf.Connect = ";DATABASE=\\SV-FILE02\生産管理\生産管理_be.accdb"
tdf.RefreshLink
```

これだけで再リンクできます。あとは、「どのテーブルを」「どこに」張り直すかを決める仕組みを作ります。

---

## 2. 接続先を設定テーブルで管理する

接続先をコードに直接書くと、場所が変わるたびにコードの修正と再配布が必要になります。接続先は**フロントエンドのローカルテーブル**で管理します。

:::message alert
設定テーブルは、必ずフロントエンドの**ローカルテーブル**にしてください。リンクテーブルにしてしまうと、リンクが切れているときに設定を読めず、再リンクできなくなります。
:::

### T_設定

アプリ全体の設定を、項目名と値で持つテーブルです。

| 項目（短いテキスト・主キー） | 値（短いテキスト） |
|---|---|
| 環境 | 本番 |
| リンク済み環境 | 本番 |

- **環境**：今どちらの環境で動かすか（本番・検証）
- **リンク済み環境**：最後に再リンクしたときの環境。プログラムが書き込む

### T_接続先

環境ごとの接続先です。

| 環境 | キー | 接続文字列 |
|---|---|---|
| 本番 | 生産管理_be.accdb | `;DATABASE=\\SV-FILE01\生産管理\生産管理_be.accdb` |
| 本番 | ODBC | `ODBC;DRIVER={ODBC Driver 18 for SQL Server};SERVER=SV-DB01;DATABASE=生産管理;Trusted_Connection=Yes;Encrypt=Yes;TrustServerCertificate=Yes;` |
| 検証 | 生産管理_be.accdb | `;DATABASE=\\SV-FILE01\生産管理_検証\生産管理_be.accdb` |
| 検証 | ODBC | `ODBC;DRIVER={ODBC Driver 18 for SQL Server};SERVER=SV-DB01;DATABASE=生産管理_検証;Trusted_Connection=Yes;Encrypt=Yes;TrustServerCertificate=Yes;` |

主キーは「環境」と「キー」の組み合わせにします。

**キー**は、各リンクテーブルが「どのバックエンドにつながっているか」を表します。

- Accessのバックエンドなら、**ファイル名**（フォルダは含めない）
- SQL Serverなら、`ODBC`

ファイル名をキーにしておくと、**フォルダが変わってもファイル名が同じなら、同じ設定で張り直せます**。バックエンドが複数のファイルに分かれていても、ファイル名ごとに行を足すだけで対応できます。

:::message
接続先のパスは、`Z:\生産管理\...` のようなドライブ文字ではなく、`\\SV-FILE01\生産管理\...` のような**UNCパス**で書くのがおすすめです。ドライブの割り当てはPCごとに違うことがあり、リンク切れの原因になります。
:::

---

## 3. 設定の読み書き：クラスで3行になる

まず、`T_設定` を読み書きする関数を作ります。

クラスを使わずに書くと、QueryDefを作り、パラメータを設定し、Recordsetを開き、0件の判定をして、後始末をする、と15行ほどになります。前回の `clsDaoHelper` の `Scalar` を使えば、次のとおりです。

```vb
Private Function 設定値取得(ByVal db As clsDaoHelper, ByVal 項目 As String) As Variant
    設定値取得 = db.Scalar( _
        "PARAMETERS p項目 Text(50); SELECT 値 FROM T_設定 WHERE 項目 = [p項目];", _
        "p項目", 項目)
End Function
```

書き込みは、更新して0件なら追加します。

```vb
Private Sub 設定値更新(ByVal db As clsDaoHelper, ByVal 項目 As String, ByVal 値 As String)
    If db.Execute( _
        "PARAMETERS p値 Text(255), p項目 Text(50); " & _
        "UPDATE T_設定 SET 値 = [p値] WHERE 項目 = [p項目];", _
        "p値", 値, "p項目", 項目) = 0 Then

        db.Execute _
            "PARAMETERS p項目 Text(50), p値 Text(255); " & _
            "INSERT INTO T_設定 (項目, 値) VALUES ([p項目], [p値]);", _
            "p項目", 項目, "p値", 値
    End If
End Sub
```

:::message
VBAには、レジストリを読む `GetSetting` という組み込み関数があります。同じ名前の関数を作ると紛らわしいので、ここでは日本語の名前にしています。
:::

---

## 4. 再リンクの処理

標準モジュールを追加し、名前を `modLink` にします。全体のコードは次のとおりです。

```vb
Option Compare Database
Option Explicit

'==============================================================
' modLink
'   起動時のリンク確認と再リンク
'==============================================================

Private Const 起動フォーム As String = "F_メニュー"

'--------------------------------------------------------------
' 起動時に呼ぶ（AutoExecマクロから呼べるように Function にしている）
'--------------------------------------------------------------
Public Function 起動時処理() As Boolean
    Dim db As clsDaoHelper
    Dim 環境 As String
    Dim 失敗 As String

    On Error GoTo ErrHandler

    Set db = New clsDaoHelper

    環境 = Nz(設定値取得(db, "環境"), "")
    If Len(環境) = 0 Then
        Err.Raise vbObjectError + 2001, , "T_設定に「環境」が設定されていません。"
    End If

    ' 前回と同じ環境で、リンクも正常なら何もしない
    If Nz(設定値取得(db, "リンク済み環境"), "") = 環境 Then
        If リンク確認(db) Then GoTo OpenMenu
    End If

    失敗 = 再リンク(db, 環境)
    If Len(失敗) > 0 Then
        MsgBox "次のテーブルを再リンクできませんでした。" & vbCrLf & vbCrLf & 失敗 & vbCrLf & _
               "T_接続先の設定と、ネットワークの接続を確認してください。", vbCritical
        Exit Function
    End If

    設定値更新 db, "リンク済み環境", 環境

OpenMenu:
    DoCmd.OpenForm 起動フォーム
    起動時処理 = True
    Exit Function

ErrHandler:
    MsgBox "起動処理でエラーが発生しました。" & vbCrLf & _
           Err.Number & ": " & Err.Description, vbCritical
End Function

'--------------------------------------------------------------
' リンクが生きているか確認する（バックエンドごとに1テーブルだけ）
'--------------------------------------------------------------
Private Function リンク確認(ByVal db As clsDaoHelper) As Boolean
    Dim tdf As DAO.TableDef
    Dim 確認済み As Object
    Dim キー As String

    Set 確認済み = CreateObject("Scripting.Dictionary")

    For Each tdf In db.Database.TableDefs
        If IsLinkedTable(tdf) Then
            キー = GetBackendKey(tdf.Connect)
            If Not 確認済み.Exists(キー) Then
                If Not テーブルを開けるか(db, tdf.Name) Then Exit Function   ' False を返す
                確認済み.Add キー, True
            End If
        End If
    Next tdf

    リンク確認 = True
End Function

Private Function テーブルを開けるか(ByVal db As clsDaoHelper, ByVal テーブル名 As String) As Boolean
    Dim rs As DAO.Recordset

    On Error GoTo NG
    ' 0件を返すSQLで、接続できるかだけを確かめる
    Set rs = db.OpenQuery("SELECT * FROM [" & テーブル名 & "] WHERE False;")
    rs.Close
    テーブルを開けるか = True
    Exit Function
NG:
    テーブルを開けるか = False
End Function

'--------------------------------------------------------------
' 再リンクする。失敗したテーブル名を改行区切りで返す（全部成功なら空文字）
'--------------------------------------------------------------
Private Function 再リンク(ByVal db As clsDaoHelper, ByVal 環境 As String) As String
    Dim tdf As DAO.TableDef
    Dim キー As String
    Dim 接続 As Variant
    Dim 失敗 As String
    Dim 開いたBE As Object
    Dim k As Variant

    Set 開いたBE = CreateObject("Scripting.Dictionary")

    DoCmd.Hourglass True
    SysCmd acSysCmdSetStatus, "リンクを更新しています..."

    For Each tdf In db.Database.TableDefs
        If IsLinkedTable(tdf) Then
            キー = GetBackendKey(tdf.Connect)
            接続 = db.Scalar( _
                "PARAMETERS p環境 Text(20), pキー Text(255); " & _
                "SELECT 接続文字列 FROM T_接続先 WHERE 環境 = [p環境] AND キー = [pキー];", _
                "p環境", 環境, "pキー", キー)

            ' T_接続先に設定のないリンク（Excelなど）は対象外
            If Not IsNull(接続) Then
                If Not RelinkOne(tdf, CStr(接続), 開いたBE) Then
                    失敗 = 失敗 & tdf.Name & vbCrLf
                End If
            End If
        End If
    Next tdf

    ' 高速化のために開いていたバックエンドを閉じる
    For Each k In 開いたBE.Keys
        開いたBE(k).Close
    Next k

    db.Database.TableDefs.Refresh

    SysCmd acSysCmdClearStatus
    DoCmd.Hourglass False

    再リンク = 失敗
End Function

Private Function RelinkOne(ByVal tdf As DAO.TableDef, _
                           ByVal 接続 As String, _
                           ByVal 開いたBE As Object) As Boolean
    Dim path As String

    On Error GoTo NG

    ' Accessのバックエンドは、先に開いたままにしておくと再リンクが速くなる
    path = GetAccessPath(接続)
    If Len(path) > 0 Then
        If Not 開いたBE.Exists(path) Then
            開いたBE.Add path, DBEngine.OpenDatabase(path, False, True)
        End If
    End If

    tdf.Connect = 接続
    tdf.RefreshLink
    RelinkOne = True
    Exit Function
NG:
    Debug.Print "再リンク失敗: " & tdf.Name & " / " & Err.Number & ": " & Err.Description
    RelinkOne = False
End Function

'--------------------------------------------------------------
' 補助関数
'--------------------------------------------------------------
' システムテーブルや一時テーブルを除いた、リンクテーブルか
Private Function IsLinkedTable(ByVal tdf As DAO.TableDef) As Boolean
    If Len(tdf.Connect) = 0 Then Exit Function
    If (tdf.Attributes And dbSystemObject) <> 0 Then Exit Function
    If Left$(tdf.Name, 1) = "~" Then Exit Function
    IsLinkedTable = True
End Function

' 接続文字列から T_接続先 のキーを作る
Private Function GetBackendKey(ByVal 接続 As String) As String
    Dim path As String

    If UCase$(Left$(接続, 5)) = "ODBC;" Then
        GetBackendKey = "ODBC"
        Exit Function
    End If

    path = GetDatabaseValue(接続)
    GetBackendKey = Mid$(path, InStrRev(path, "\") + 1)   ' ファイル名だけ
End Function

' Accessのバックエンドなら、そのパスを返す（ODBCなら空文字）
Private Function GetAccessPath(ByVal 接続 As String) As String
    If UCase$(Left$(接続, 5)) = "ODBC;" Then Exit Function
    GetAccessPath = GetDatabaseValue(接続)
End Function

' 接続文字列の DATABASE= の値を取り出す
Private Function GetDatabaseValue(ByVal 接続 As String) As String
    Dim pos As Long
    Dim value As String

    pos = InStr(1, 接続, "DATABASE=", vbTextCompare)
    If pos = 0 Then Exit Function

    value = Mid$(接続, pos + Len("DATABASE="))
    pos = InStr(value, ";")
    If pos > 0 Then value = Left$(value, pos - 1)

    GetDatabaseValue = value
End Function

' T_設定の読み書き（3章のとおり）
Private Function 設定値取得(ByVal db As clsDaoHelper, ByVal 項目 As String) As Variant
    設定値取得 = db.Scalar( _
        "PARAMETERS p項目 Text(50); SELECT 値 FROM T_設定 WHERE 項目 = [p項目];", _
        "p項目", 項目)
End Function

Private Sub 設定値更新(ByVal db As clsDaoHelper, ByVal 項目 As String, ByVal 値 As String)
    If db.Execute( _
        "PARAMETERS p値 Text(255), p項目 Text(50); " & _
        "UPDATE T_設定 SET 値 = [p値] WHERE 項目 = [p項目];", _
        "p値", 値, "p項目", 項目) = 0 Then

        db.Execute _
            "PARAMETERS p項目 Text(50), p値 Text(255); " & _
            "INSERT INTO T_設定 (項目, 値) VALUES ([p項目], [p値]);", _
            "p項目", 項目, "p値", 値
    End If
End Sub
```

---

## 5. 処理の流れとポイント

```text
起動
 └ 起動時処理()
    ├ T_設定から「環境」を読む
    ├ 「リンク済み環境」と同じ？
    │   └ 同じ → リンク確認()
    │       └ 正常 → メニューを開いて終了（再リンクしない）
    ├ 再リンク()
    │   └ リンクテーブルごとに
    │       ├ 接続文字列からキーを作る
    │       ├ T_接続先から、環境とキーで新しい接続先を探す
    │       └ Connect を書き換えて RefreshLink
    ├ 「リンク済み環境」を更新
    └ メニューを開く
```

### 5-1. 毎回は再リンクしない

`RefreshLink` は、テーブルの数が多いと時間がかかります。起動のたびに全テーブルを張り直すと、起動が遅くなります。

そこで、**前回と同じ環境で、リンクも生きているなら何もしない**ようにしています。再リンクが走るのは、次のどちらかの場合だけです。

- `T_設定` の「環境」を切り替えた
- バックエンドに接続できない（場所が変わった、ネットワークが切れているなど）

### 5-2. リンクの確認はバックエンドごとに1回

リンクが生きているかは、実際にテーブルを開いて確かめます。ただし、全テーブルを開くと時間がかかるので、**キー（バックエンド）ごとに1テーブルだけ**確認しています。同じバックエンドの別のテーブルは、同じように開けると判断します。

確認には `WHERE False` を付けて、0件を返すSQLを使います。データを読まずに、接続できるかどうかだけがわかります。

:::message
`テーブルを開けるか` では、テーブル名を文字列連結でSQLに入れています。第3回で「文字列連結はやめる」と書きましたが、パラメータで渡せるのは**値**だけで、テーブル名は渡せません。ここでのテーブル名は `TableDefs` から取ったもので、ユーザーの入力ではないので問題ありません。名前に空白や記号が含まれても動くように `[ ]` で囲んでいます。
:::

### 5-3. バックエンドを開いたままにすると速くなる

Accessのバックエンドに対して `RefreshLink` を繰り返すと、テーブルごとにバックエンドのファイルを開いて閉じる動きになり、ネットワーク越しだと遅くなります。

`RelinkOne` では、バックエンドを `DBEngine.OpenDatabase` で**先に開いたままにしておき**、全テーブルの再リンクが終わってから閉じています。テーブル数が多い場合、これだけで再リンクの時間が大きく変わります。

### 5-4. 設定がないリンクは触らない

`T_接続先` にキーが見つからないリンク（Excelファイルへのリンクなど）は、対象外にしています。**知らないものは触らない**方が安全だからです。

### 5-5. ここでもクラスが効いている

`T_接続先` から接続先を探す処理は、次の4行です。

```vb
接続 = db.Scalar( _
    "PARAMETERS p環境 Text(20), pキー Text(255); " & _
    "SELECT 接続文字列 FROM T_接続先 WHERE 環境 = [p環境] AND キー = [pキー];", _
    "p環境", 環境, "pキー", キー)
```

クラスがなければ、ここにQueryDefの作成、2つのパラメータの設定、Recordsetのオープン、0件の判定、後始末が並び、再リンクの処理の流れが埋もれてしまいます。**「何をしているか」だけが残っている**ので、ループの中身が読みやすくなっています。

---

## 6. 起動時に呼び出す

### AutoExecマクロ

`AutoExec` という名前のマクロを作ると、ファイルを開いたときに自動で実行されます。

1. 「作成」→「マクロ」で新しいマクロを作る
2. アクションに「プロシージャの実行」を追加する
3. プロシージャ名に `起動時処理()` と入力する
4. `AutoExec` という名前で保存する

`起動時処理` を `Sub` ではなく `Function` にしているのは、マクロの「プロシージャの実行」からは `Function` しか呼べないためです。

### 起動時に開くフォームの設定を外す

「ファイル」→「オプション」→「現在のデータベース」の「フォームの表示」は、**（なし）**にしておきます。

リンクテーブルをレコードソースにしたフォームを起動フォームに設定していると、再リンクより先にフォームが開こうとして、エラーになります。メニューフォームは、`起動時処理` の最後で、再リンクが終わってから開くようにしています。

---

## 7. 本番と検証を切り替える

切り替えは、`T_設定` の「環境」を書き換えて、ファイルを開き直すだけです。

| 項目 | 値 |
|---|---|
| 環境 | 本番 → **検証** |

次に起動したとき、「リンク済み環境」（本番）と「環境」（検証）が違うので、検証用のバックエンドに張り直されます。

:::message alert
検証環境で動かしているときに、本番のつもりでデータを入力してしまう事故を防ぐため、メニューフォームに今の環境を表示しておくのがおすすめです。検証のときは背景色を変える、タイトルに「【検証】」と付ける、などです。

```vb
Private Sub Form_Load()
    Dim db As clsDaoHelper
    Set db = New clsDaoHelper

    If Nz(db.Scalar("SELECT 値 FROM T_設定 WHERE 項目 = '環境';"), "") = "検証" Then
        Me.Caption = "【検証】" & Me.Caption
        Me.Section(acDetail).BackColor = RGB(255, 235, 200)
    End If
End Sub
```

この例のように、値が固定でユーザーの入力が混ざらない場合は、パラメータなしでSQLを書いても問題ありません。
:::

---

## 8. 注意点

### SQL Serverのリンクで主キーが失われる場合

ODBCのリンクテーブルは、通常は `Connect` を書き換えて `RefreshLink` すれば張り直せます。ただし、**主キーのないビュー**にリンクしている場合などは、再リンク後にAccessが主キーを認識できず、テーブルが更新できなくなることがあります。

その場合は、リンクテーブルを削除して `CreateTableDef` で作り直し、`CREATE INDEX` で主キー（疑似インデックス）を指定し直す必要があります。この方法は、別の記事で取り上げる予定です。

### パスワード付きのバックエンド

バックエンドにパスワードを設定している場合、`Connect` は `;PWD=パスワード;DATABASE=パス` の形になり、`T_接続先` にもパスワードを書くことになります。フロントエンドを開ける人なら誰でも読めてしまうので、パスワードは**フォルダのアクセス権の代わりにはならない**と考えてください。アクセス制限は、ファイルサーバーのフォルダ権限で行うのが基本です。

### SQL Serverの接続文字列にパスワードを書かない

ODBCの接続文字列も同じです。SQL Server認証のパスワードを `T_接続先` に書くのは避け、Windows認証（`Trusted_Connection=Yes`）を使います。

---

## まとめ

- 再リンクは、`TableDef` の `Connect` を書き換えて `RefreshLink` を呼ぶだけ
- 接続先は、フロントエンドの**ローカルテーブル**（`T_接続先`）で、環境とキーごとに管理する
- キーはAccessならファイル名、SQL Serverなら `ODBC` にすると、フォルダが変わっても同じ設定で対応できる
- 毎回は張り直さず、**環境が変わったときと、リンクが切れているときだけ**再リンクする
- Accessのバックエンドは、先に開いたままにしておくと再リンクが速くなる
- 設定の読み書きは、`clsDaoHelper` の `Scalar` と `Execute` で数行になる

フロントエンドを配布するときは、`T_設定` と `T_接続先` さえ正しければ、配布先で手作業の再リンクは不要になります。複数の拠点や部署に同じアプリを配っている場合ほど、効果が大きい仕組みです。

---

## 次回予告

次回は、既存アプリの解析をテーマにします。仕様書のないAccessアプリを引き継いだとき、**テーブル定義とクエリのSQLを、DAOで一括して書き出す**方法を紹介します。
