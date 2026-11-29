---
title: "Access VBA中級：仕様書のないAccessアプリを、DAOで丸ごと書き出して解析する"
emoji: "🔍"
type: "tech"
topics: ["access", "vba", "dao", "リファクタリング"]
published: false
---

## はじめに

前回は、`clsDaoHelper` クラスを使って、リンクテーブルの再リンクを自動化しました。

https://zenn.dev/（第5回のURL）

今回は、**既存のAccessアプリの解析**をテーマにします。

Accessアプリの改修を頼まれたとき、最初に困るのは「中がどうなっているかわからない」ことです。

- 仕様書がない、あっても何年も前のまま
- 作った人はもう異動・退職している
- テーブルが数十個、クエリが数百個あり、どれが使われているのかわからない
- 「このテーブルの項目を変えたら、どこに影響するか」を誰も答えられない

画面を1つずつ開いて確認していくと、それだけで何日もかかります。この記事では、**テーブル定義、リレーション、クエリのSQLを、DAOで一括してExcelに書き出す**方法を紹介します。後半では、フォームやVBAも含めてアプリ全体をテキストにする方法も取り上げます。

---

## 1. 方針：解析対象のファイルには手を入れない

解析用のコードは、**解析対象のファイルとは別の「解析ツール」用のAccessファイル**に書きます。

```text
解析ツール.accdb        ← この記事のコードを入れる
  ↓ DAOで読み取り専用で開く
生産管理.accdb（コピー） ← 解析対象のフロントエンド
生産管理_be.accdb（コピー） ← 解析対象のバックエンド
```

理由は3つあります。

- **解析対象を書き換えずに済む**：お客さまや他部署から預かったファイルに、解析用のモジュールを追加したくない
- **起動時の処理が動かない**：DAOの `OpenDatabase` で開いた場合、`AutoExec` マクロや起動フォームは実行されない
- **何本でも同じツールで解析できる**

:::message alert
解析対象は、必ず**コピー**を使ってください。読み取り専用で開くとはいえ、運用中のファイルを開くとロックファイル（.laccdb）が作られ、利用者の操作に影響することがあります。
:::

---

## 2. 使うクラス

第4回の `clsDaoHelper` をそのまま使います。この記事では書き出し先のテーブルを `CREATE TABLE` で作りますが、`clsDaoHelper` の `IsSqlText` は `CREATE`、`ALTER`、`DROP` で始まる文字列もSQLとして判定するので、`db.Execute` でそのまま実行できます。

---

## 3. 書き出し先のテーブルを用意する

解析結果は、いったん解析ツール側のテーブルに書き込み、最後にExcelへ出力します。テーブルに入れておけば、Accessのクエリで絞り込みや検索もできます。

```vb
Private Sub 出力テーブル準備(ByVal db As clsDaoHelper)

    テーブル作成または空にする db, "T_解析_フィールド", _
        "CREATE TABLE T_解析_フィールド (" & _
        "対象ファイル TEXT(255), テーブル名 TEXT(255), 種類 TEXT(20), 接続先 MEMO, " & _
        "順番 LONG, フィールド名 TEXT(255), 型 TEXT(50), サイズ LONG, " & _
        "必須 YESNO, 主キー YESNO, 説明 MEMO);"

    テーブル作成または空にする db, "T_解析_リレーション", _
        "CREATE TABLE T_解析_リレーション (" & _
        "対象ファイル TEXT(255), 親テーブル TEXT(255), 親フィールド TEXT(255), " & _
        "子テーブル TEXT(255), 子フィールド TEXT(255), " & _
        "整合性 YESNO, 連鎖更新 YESNO, 連鎖削除 YESNO);"

    テーブル作成または空にする db, "T_解析_クエリ", _
        "CREATE TABLE T_解析_クエリ (" & _
        "対象ファイル TEXT(255), クエリ名 TEXT(255), 種類 TEXT(30), " & _
        "埋め込み YESNO, SQL文 MEMO);"

    db.Database.TableDefs.Refresh
End Sub

Private Sub テーブル作成または空にする(ByVal db As clsDaoHelper, _
                                ByVal テーブル名 As String, _
                                ByVal 作成SQL As String)
    If テーブル存在(db, テーブル名) Then
        db.Execute "DELETE FROM [" & テーブル名 & "];"
    Else
        db.Execute 作成SQL
    End If
End Sub

Private Function テーブル存在(ByVal db As clsDaoHelper, ByVal テーブル名 As String) As Boolean
    Dim tdf As DAO.TableDef
    On Error Resume Next
    Set tdf = db.Database.TableDefs(テーブル名)
    テーブル存在 = (Err.Number = 0)
End Function
```

---

## 4. テーブル定義を書き出す

### 4-1. 本体

テーブルごとに、フィールド名、型、サイズ、必須かどうか、主キーかどうか、説明を書き出します。

```vb
Private Sub テーブル定義を出力(ByVal db As clsDaoHelper, ByVal dbTarget As DAO.Database)
    Dim rs As DAO.Recordset
    Dim tdf As DAO.TableDef
    Dim fld As DAO.Field
    Dim 主キー As Object

    Set rs = db.OpenQueryForEdit("SELECT * FROM T_解析_フィールド WHERE False;")

    For Each tdf In dbTarget.TableDefs
        If 対象テーブルか(tdf) Then
            Set 主キー = 主キーのフィールド(tdf)

            For Each fld In tdf.Fields
                rs.AddNew
                rs!対象ファイル = ファイル名(dbTarget.Name)
                rs!テーブル名 = tdf.Name
                rs!種類 = IIf(Len(tdf.Connect) > 0, "リンク", "ローカル")
                rs!接続先 = IIf(Len(tdf.Connect) > 0, tdf.Connect, Null)
                rs!順番 = fld.OrdinalPosition + 1
                rs!フィールド名 = fld.Name
                rs!型 = 型名(fld)
                rs!サイズ = fld.Size
                rs!必須 = fld.Required
                rs!主キー = 主キー.Exists(fld.Name)
                rs!説明 = プロパティ値(fld, "Description")
                rs.Update
            Next fld
        End If
    Next tdf

    rs.Close
End Sub
```

`OpenQueryForEdit` に `WHERE False` のSQLを渡すと、**0件の更新可能なRecordset**が開けます。追加専用として、`AddNew` で行を足していきます。

:::message
第4回で、`OpenQuery`（読み取り専用）と `OpenQueryForEdit`（更新用）を分けた効果がここで出ています。コードを読むだけで、「このRecordsetには書き込む」ことがわかります。
:::

### 4-2. 補助関数

```vb
' システムテーブル、一時テーブル、解析結果のテーブルを除く
Private Function 対象テーブルか(ByVal tdf As DAO.TableDef) As Boolean
    If (tdf.Attributes And dbSystemObject) <> 0 Then Exit Function
    If Left$(tdf.Name, 4) = "MSys" Then Exit Function
    If Left$(tdf.Name, 1) = "~" Then Exit Function
    If Left$(tdf.Name, 6) = "T_解析_" Then Exit Function
    対象テーブルか = True
End Function

' 主キーを構成するフィールド名を Dictionary で返す
Private Function 主キーのフィールド(ByVal tdf As DAO.TableDef) As Object
    Dim d As Object
    Dim idx As DAO.Index
    Dim fld As DAO.Field

    Set d = CreateObject("Scripting.Dictionary")

    For Each idx In tdf.Indexes
        If idx.Primary Then
            For Each fld In idx.Fields
                d(fld.Name) = True
            Next fld
        End If
    Next idx

    Set 主キーのフィールド = d
End Function

' フィールドの型を、テーブルのデザインビューと同じ名前にする
Private Function 型名(ByVal fld As DAO.Field) As String
    Select Case fld.Type
        Case dbText:       型名 = "短いテキスト"
        Case dbMemo:       型名 = "長いテキスト"
        Case dbLong
            If (fld.Attributes And dbAutoIncrField) <> 0 Then
                型名 = "オートナンバー型"
            Else
                型名 = "長整数型"
            End If
        Case dbInteger:    型名 = "整数型"
        Case dbByte:       型名 = "バイト型"
        Case dbSingle:     型名 = "単精度浮動小数点型"
        Case dbDouble:     型名 = "倍精度浮動小数点型"
        Case dbDecimal:    型名 = "十進型"
        Case dbCurrency:   型名 = "通貨型"
        Case dbDate:       型名 = "日付/時刻型"
        Case dbBoolean:    型名 = "Yes/No型"
        Case dbGUID:       型名 = "レプリケーションID型"
        Case dbLongBinary: 型名 = "OLEオブジェクト型"
        Case dbBigInt:     型名 = "大きい数値"
        Case dbAttachment: 型名 = "添付ファイル"
        Case Else:         型名 = "その他(" & fld.Type & ")"
    End Select
End Function

' プロパティがなければ Null を返す（説明が未入力のフィールドには Description プロパティがない）
Private Function プロパティ値(ByVal obj As Object, ByVal 名前 As String) As Variant
    On Error Resume Next
    プロパティ値 = Null
    プロパティ値 = obj.Properties(名前).Value
End Function

Private Function ファイル名(ByVal パス As String) As String
    ファイル名 = Mid$(パス, InStrRev(パス, "\") + 1)
End Function
```

ポイントは `プロパティ値` です。テーブルのデザインビューで「説明」を一度も入力していないフィールドには、`Description` プロパティ自体が存在しません。そのまま `fld.Properties("Description")` を読むとエラーになるので、エラーを無視して `Null` を返すようにしています。

### 4-3. リンクテーブルは、バックエンドも解析する

フロントエンドのリンクテーブルからも、フィールドの名前と型は読めます。ただし、**説明やインデックスなどの情報は、バックエンドを直接開いたほうが確実**です。この記事のコードでは、フロントエンドとバックエンドの両方を解析し、「対象ファイル」の列で区別できるようにしています。

---

## 5. リレーションを書き出す

```vb
Private Sub リレーションを出力(ByVal db As clsDaoHelper, ByVal dbTarget As DAO.Database)
    Dim rs As DAO.Recordset
    Dim rel As DAO.Relation
    Dim fld As DAO.Field

    Set rs = db.OpenQueryForEdit("SELECT * FROM T_解析_リレーション WHERE False;")

    For Each rel In dbTarget.Relations
        If Left$(rel.Name, 4) <> "MSys" Then
            For Each fld In rel.Fields
                rs.AddNew
                rs!対象ファイル = ファイル名(dbTarget.Name)
                rs!親テーブル = rel.Table
                rs!親フィールド = fld.Name
                rs!子テーブル = rel.ForeignTable
                rs!子フィールド = fld.ForeignName
                rs!整合性 = ((rel.Attributes And dbRelationDontEnforce) = 0)
                rs!連鎖更新 = ((rel.Attributes And dbRelationUpdateCascade) <> 0)
                rs!連鎖削除 = ((rel.Attributes And dbRelationDeleteCascade) <> 0)
                rs.Update
            Next fld
        End If
    Next rel

    rs.Close
End Sub
```

「連鎖削除」が付いているリレーションは、親のレコードを消すと子のレコードも消えます。改修でデータを削除する処理を書く前に、必ず確認しておきたい項目です。

:::message
古いAccessアプリでは、リレーションシップがまったく設定されていないことも珍しくありません。その場合は、テーブル定義の「フィールド名」が同じ項目（`得意先コード` など）を並べて、関係を推測していくことになります。Excelに出しておけば、フィールド名で並べ替えるだけで見当がつきます。
:::

---

## 6. クエリのSQLを書き出す

```vb
Private Sub クエリを出力(ByVal db As clsDaoHelper, ByVal dbTarget As DAO.Database)
    Dim rs As DAO.Recordset
    Dim qdf As DAO.QueryDef

    Set rs = db.OpenQueryForEdit("SELECT * FROM T_解析_クエリ WHERE False;")

    For Each qdf In dbTarget.QueryDefs
        rs.AddNew
        rs!対象ファイル = ファイル名(dbTarget.Name)
        rs!クエリ名 = qdf.Name
        rs!種類 = クエリ種類名(qdf.Type)
        rs!埋め込み = (Left$(qdf.Name, 1) = "~")
        rs!SQL文 = qdf.SQL
        rs.Update
    Next qdf

    rs.Close
End Sub

Private Function クエリ種類名(ByVal t As Long) As String
    Select Case t
        Case dbQSelect:         クエリ種類名 = "選択"
        Case dbQCrosstab:       クエリ種類名 = "クロス集計"
        Case dbQAppend:         クエリ種類名 = "追加"
        Case dbQUpdate:         クエリ種類名 = "更新"
        Case dbQDelete:         クエリ種類名 = "削除"
        Case dbQMakeTable:      クエリ種類名 = "テーブル作成"
        Case dbQDDL:            クエリ種類名 = "データ定義"
        Case dbQSQLPassThrough: クエリ種類名 = "パススルー"
        Case dbQSetOperation:   クエリ種類名 = "ユニオン"
        Case Else:              クエリ種類名 = "その他(" & t & ")"
    End Select
End Function
```

### 「~sq_」で始まるクエリに注目する

`QueryDefs` を回すと、ナビゲーションウィンドウには表示されない、`~sq_` で始まる名前のクエリが出てきます。これは、**フォームやレポート、コンボボックスに直接書かれたSQL**を、Accessが内部で保存しているものです。

| 名前の例 | 中身 |
|---|---|
| `~sq_fF_受注入力` | フォーム `F_受注入力` のレコードソースに書かれたSQL |
| `~sq_rR_出荷一覧` | レポート `R_出荷一覧` のレコードソースに書かれたSQL |
| `~sq_cF_受注入力~sq_ccbo得意先` | フォーム `F_受注入力` のコンボボックス `cbo得意先` の値集合ソース |

フォームを1つずつデザインビューで開かなくても、**画面に埋め込まれたSQLまで一覧にできる**のが、この方法の大きな利点です。ただし、レコードソースにテーブル名や保存済みクエリの名前を指定している場合は、`~sq_` のクエリは作られません。それらは8章の方法で調べます。

---

## 7. まとめて実行してExcelに出力する

```vb
Public Sub Access解析(ByVal フロントエンド As String, _
                      Optional ByVal バックエンド As String = "")
    Dim db As clsDaoHelper
    Dim dbFE As DAO.Database
    Dim dbBE As DAO.Database
    Dim 出力先 As String

    On Error GoTo ErrHandler

    Set db = New clsDaoHelper
    出力テーブル準備 db

    ' 読み取り専用で開く（AutoExecや起動フォームは動かない）
    Set dbFE = DBEngine.OpenDatabase(フロントエンド, False, True)
    If Len(バックエンド) > 0 Then
        Set dbBE = DBEngine.OpenDatabase(バックエンド, False, True)
    End If

    DoCmd.Hourglass True
    db.BeginTrans   ' 大量の AddNew をまとめて確定すると速い

    テーブル定義を出力 db, dbFE
    クエリを出力 db, dbFE
    リレーションを出力 db, dbFE

    If Not dbBE Is Nothing Then
        テーブル定義を出力 db, dbBE
        リレーションを出力 db, dbBE
    End If

    db.CommitTrans
    DoCmd.Hourglass False

    出力先 = CurrentProject.Path & "\解析_" & _
             Replace(ファイル名(フロントエンド), ".accdb", "") & "_" & _
             Format$(Now, "yyyymmdd_hhnnss") & ".xlsx"

    DoCmd.TransferSpreadsheet acExport, acSpreadsheetTypeExcel12Xml, "T_解析_フィールド", 出力先, True
    DoCmd.TransferSpreadsheet acExport, acSpreadsheetTypeExcel12Xml, "T_解析_リレーション", 出力先, True
    DoCmd.TransferSpreadsheet acExport, acSpreadsheetTypeExcel12Xml, "T_解析_クエリ", 出力先, True

    MsgBox "解析結果を出力しました。" & vbCrLf & 出力先, vbInformation

ExitProc:
    On Error Resume Next
    DoCmd.Hourglass False
    If Not dbBE Is Nothing Then dbBE.Close
    If Not dbFE Is Nothing Then dbFE.Close
    Exit Sub

ErrHandler:
    If Not db Is Nothing Then db.Rollback
    MsgBox "解析中にエラーが発生しました。" & vbCrLf & _
           Err.Number & ": " & Err.Description, vbExclamation
    Resume ExitProc
End Sub
```

イミディエイトウィンドウから、次のように呼び出します。

```vb
Access解析 "D:\解析\生産管理.accdb", "D:\解析\生産管理_be.accdb"
```

同じExcelファイルに3回 `TransferSpreadsheet` すると、テーブルごとに別のシートとして追加されます。

### Excelで見るときのコツ

- 「T_解析_フィールド」シートにフィルターを付け、**型が「長いテキスト」や「OLEオブジェクト型」の項目**を確認する。SQL Serverへの移行時に注意が必要な型
- **説明が空のフィールド**を絞り込むと、ドキュメントが足りない部分がわかる
- 「T_解析_クエリ」シートで**種類が「削除」「テーブル作成」のクエリ**を確認する。データを消したり作り直したりする処理なので、改修時の影響が大きい

---

## 8. 「どこで使われているか」を探す

### 8-1. クエリから探す

解析結果は解析ツール側のテーブルに残っているので、Accessのクエリでそのまま検索できます。たとえば「`T_受注` を使っているクエリ」は、次のように探せます。

```vb
Public Sub 使用クエリを探す(ByVal 名前 As String)
    Dim db As clsDaoHelper
    Dim rs As DAO.Recordset

    Set db = New clsDaoHelper
    Set rs = db.OpenQuery( _
        "PARAMETERS p名前 Text(255); " & _
        "SELECT クエリ名, 種類 FROM T_解析_クエリ " & _
        "WHERE SQL文 Like '*' & [p名前] & '*' " & _
        "ORDER BY クエリ名;", _
        "p名前", 名前)

    Do Until rs.EOF
        Debug.Print rs!クエリ名, rs!種類
        rs.MoveNext
    Loop
    rs.Close
End Sub
```

検索語はパラメータで渡しているので、`'` を含むフィールド名でも問題ありません。

:::message
単純な部分一致なので、`T_受注` で検索すると `T_受注明細` を使っているクエリも見つかります。候補を絞り込むための検索と割り切り、最後は目で確認してください。
:::

### 8-2. クエリからクエリへの依存も追える

Accessでは、クエリの中で別のクエリを参照することがよくあります。`Q_出荷一覧` が `Q_受注_未出荷` を参照し、`Q_受注_未出荷` が `T_受注` を参照している、という形です。

`T_受注` で検索して見つかったクエリ名で、もう一度検索すると、**間接的に `T_受注` を使っているクエリ**がわかります。これを繰り返せば、テーブルの項目を変更したときの影響範囲をたどれます。

---

## 9. フォーム、レポート、VBAまで含めてテキストにする

DAOで取れるのは、テーブルとクエリまでです。フォームのレコードソースやコントロールの設定、VBAのコードまで調べたい場合は、`Application.SaveAsText` を使います。

```vb
Public Sub 全オブジェクトをテキスト出力(ByVal 出力フォルダ As String)
    Dim obj As AccessObject

    If Right$(出力フォルダ, 1) <> "\" Then 出力フォルダ = 出力フォルダ & "\"

    For Each obj In CurrentProject.AllForms
        Application.SaveAsText acForm, obj.Name, 出力フォルダ & "Form_" & obj.Name & ".txt"
    Next obj

    For Each obj In CurrentProject.AllReports
        Application.SaveAsText acReport, obj.Name, 出力フォルダ & "Report_" & obj.Name & ".txt"
    Next obj

    For Each obj In CurrentProject.AllMacros
        Application.SaveAsText acMacro, obj.Name, 出力フォルダ & "Macro_" & obj.Name & ".txt"
    Next obj

    For Each obj In CurrentProject.AllModules
        Application.SaveAsText acModule, obj.Name, 出力フォルダ & "Module_" & obj.Name & ".txt"
    Next obj

    For Each obj In CurrentData.AllQueries
        Application.SaveAsText acQuery, obj.Name, 出力フォルダ & "Query_" & obj.Name & ".txt"
    Next obj

    MsgBox "出力しました。" & vbCrLf & 出力フォルダ, vbInformation
End Sub
```

`SaveAsText` は、フォームやレポートの**すべての設定（レコードソース、各コントロールのプロパティ、フォームのモジュールのコード）**をテキストで出力します。出力したフォルダを、VS Codeなどのエディタでフォルダごと検索すれば、

- `T_受注` を参照しているフォームやコントロール
- `Q_受注_未出荷` を開いているVBAのコード
- `DoCmd.RunSQL` を使っている箇所（第1回で取り上げた `SetWarnings` の戻し忘れの調査など）

を、まとめて探せます。

### SaveAsTextを使うときの注意

`SaveAsText` は、解析対象のファイルの中で実行する必要があります。DAOの `OpenDatabase` では、フォームやモジュールにアクセスできないためです。

1. 解析対象の**コピー**を、**Shiftキーを押しながら開く**（AutoExecや起動フォームを実行させないため）
2. 標準モジュールを1つ追加して、上のコードを貼り付ける
3. イミディエイトウィンドウから `全オブジェクトをテキスト出力 "D:\解析\出力"` を実行する

コピーなので、モジュールを追加しても元のファイルには影響しません。

:::message
`SaveAsText` は、Microsoftの公式ドキュメントには載っていない機能ですが、古くから広く使われています。出力したテキストの文字コードは、オブジェクトの種類によって異なることがあります（フォームやレポートはUTF-16、モジュールはShift_JISなど）。エディタで文字化けする場合は、文字コードを指定して開き直してください。
:::

:::message
出力したテキストをGitで管理すると、改修前と改修後の差分が見られるようになります。Accessのファイルはバイナリなので、そのままでは差分がとれませんが、テキストにすれば「どのフォームの、どのプロパティを変えたか」が残せます。
:::

---

## まとめ

- 解析用のコードは別のファイルに書き、解析対象は**コピーを読み取り専用で**開く
- `TableDefs`、`Relations`、`QueryDefs` を回せば、テーブル定義、リレーション、クエリのSQLを一括して書き出せる
- `~sq_` で始まるクエリから、フォームやコンボボックスに埋め込まれたSQLも拾える
- 解析結果をテーブルに入れておけば、パラメータ付きのクエリで「どこで使われているか」を検索できる
- フォームやVBAまで調べるなら `SaveAsText` で全オブジェクトをテキストにして、エディタで検索する

書き込み処理には、ここでも `clsDaoHelper` の `OpenQueryForEdit`、`Execute`、トランザクションを使っています。クラスのおかげで、コードの大部分が「何を書き出すか」だけになっています。

仕様書のないアプリを引き継いだときは、改修に入る前にまずこれを流して、全体像をつかむところから始めてみてください。
