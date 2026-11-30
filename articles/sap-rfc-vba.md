---
title: "VBAからSAPのRFCを呼ぶ（RFC_READ_TABLE／RFC_READ_TEXT）【改訂版】"
emoji: "🔌"
type: "tech"
topics: ["sap", "vba", "rfc", "access", "excel"]
published: false
---

## はじめに

以前メモ代わりに書いた「SAP RFC関連」を、記事として読める形に書き直しました。

内容は同じく、**Excel／AccessのVBAからSAPのRFCを呼んで、テーブルの値と長テキストを取ってくる**ものです。旧版はコードを貼っただけだったので、今回は次の点を直しています。

| 項目       | 旧版                                    | 改訂版                                        |
| ---------- | --------------------------------------- | --------------------------------------------- |
| 構成       | 関数ごとにログオン・ログオフ            | クラスにまとめ、1回のログオンで何度でも呼べる |
| 動作環境   | `Application.EnableEvents`などExcel前提 | ExcelでもAccessでもそのまま動く               |
| DELIMITER  | `"vbTab"`という**文字列**を渡していた   | 区切りなし。OFFSET/LENGTHで切り出す           |
| OPTIONS    | 条件を1行に詰め込み                     | 72文字ごとに分割                              |
| ROWCOUNT   | 固定値（コメントと値が食い違い）        | 引数で指定                                    |
| データなし | `RET(0,0) = False`を返す                | `Empty`を返す（`IsArray`で判定）              |
| 長テキスト | 全行を空白でつなぐ                      | `TDFORMAT`を見て改行／連結を判断              |
| 接続情報   | コードに直書き                          | 呼び出し側から渡す                            |

SAPのテーブル構造とVBAの基本は分かっている方を想定しています。

## 前提と注意

### SAP.Functions（RFC ActiveXコントロール）について

VBAからRFCを呼ぶ方法として昔から使われているのが、SAP GUIに同梱されている`SAP.Functions`です。手軽な反面、いくつか知っておくべき事情があります。

- **従来の`SAP.Functions`は32bitで、旧RFCライブラリ（librfc32）に依存しています。** 旧RFCライブラリは2016年4月にSAPのサポートが終了しています。
- **64bit版Officeからは、従来の32bitコントロールは使えません。** SAP GUI 7.70以降では、NW RFCベースの「64bit RFC Controls」をオプションで入れられるようになっています。SAP GUI 8.00では、インストールサーバーに取り込むときに別途扱いが必要なケースもあるので、社内のGUI管理者に確認してください。
- **OfficeとRFCコントロールのbit数は合わせる必要があります。** SAP GUIを8.00に上げたらマクロが「クラスが登録されていません」で動かなくなった、という報告はたいていこれです。

新規に作るなら、.NET ConnectorやPython（NW RFC SDK）など別の手段も検討してください。とはいえ、既存のExcel・Accessの資産から「ちょっとSAPの値を引きたい」用途では、今でも現役で使われています。

### RFC_READ_TABLEについて

`RFC_READ_TABLE`はSAPが顧客向けにリリースしている汎用モジュールではなく、1行512バイトの制限もあります。社内ツールの参照用と割り切り、接続ユーザーのテーブル参照権限（`S_TABU_DIS` / `S_TABU_NAM`）は必要なテーブルだけに絞っておきましょう。

## クラスモジュール：clsSapRfc

ログオン、テーブル読み込み、長テキスト読み込みをひとつのクラスにまとめます。クラスモジュールを追加して、名前を`clsSapRfc`にしてください。参照設定は不要です（遅延バインディング）。

```vb:clsSapRfc
Option Explicit

' 日本語を扱うならUnicode版を使う
Private Const PROG_ID As String = "SAP.Functions.Unicode"

' RFC_READ_TABLEのOPTIONSは1行72文字まで
Private Const OPTION_WIDTH As Long = 72

Private mFunctions As Object
Private mConnected As Boolean

'--------------------------------------------------------------
' 接続
'--------------------------------------------------------------
Public Function Connect(ByVal server As String, _
                        ByVal systemNumber As String, _
                        ByVal client As String, _
                        ByVal user As String, _
                        ByVal password As String, _
                        Optional ByVal language As String = "JA") As Boolean
    On Error GoTo EH

    Set mFunctions = CreateObject(PROG_ID)
    With mFunctions.Connection
        .ApplicationServer = server
        .SystemNumber = systemNumber
        .Client = client
        .User = user
        .Password = password
        .Language = language
    End With

    ' 第2引数 True = ログオン画面を出さずに接続
    mConnected = mFunctions.Connection.Logon(0, True)
    Connect = mConnected
    Exit Function

EH:
    ' bit数が合っていない場合などはここに来る（実行時エラー429など）
    Debug.Print "SAP接続エラー: " & Err.Number & " " & Err.Description
    Connect = False
End Function

Public Sub Disconnect()
    If mConnected Then mFunctions.Connection.Logoff
    mConnected = False
    Set mFunctions = Nothing
End Sub

Public Property Get IsConnected() As Boolean
    IsConnected = mConnected
End Property

Private Sub Class_Terminate()
    Disconnect
End Sub

'--------------------------------------------------------------
' RFC_READ_TABLE
'   戻り値: 2次元配列 (1 To 行数, 1 To 項目数)。0件なら Empty
'--------------------------------------------------------------
Public Function ReadTable(ByVal tableName As String, _
                          ByVal fieldNames As Variant, _
                          Optional ByVal whereClause As String = "", _
                          Optional ByVal maxRows As Long = 0) As Variant
    Dim fn As Object
    Dim tblOptions As Object, tblFields As Object, tblData As Object
    Dim line As Variant, f As Variant
    Dim rowCount As Long, fieldCount As Long
    Dim r As Long, c As Long
    Dim result() As Variant

    RequireConnection

    Set fn = mFunctions.Add("RFC_READ_TABLE")
    fn.Exports("QUERY_TABLE").Value = tableName
    fn.Exports("DELIMITER").Value = ""      ' 区切りなし。位置で切り出す
    fn.Exports("ROWCOUNT").Value = maxRows   ' 0 = 全件

    Set tblOptions = fn.Tables("OPTIONS")
    For Each line In SplitWhere(whereClause)
        tblOptions.Rows.Add
        tblOptions(tblOptions.RowCount, "TEXT") = line
    Next

    Set tblFields = fn.Tables("FIELDS")
    For Each f In fieldNames
        tblFields.Rows.Add
        tblFields(tblFields.RowCount, "FIELDNAME") = f
    Next

    If Not fn.Call Then
        Err.Raise vbObjectError + 1001, "clsSapRfc.ReadTable", _
                  tableName & " の読み込みに失敗: " & fn.Exception
    End If

    Set tblData = fn.Tables("DATA")
    Set tblFields = fn.Tables("FIELDS")   ' OFFSET/LENGTHが埋まって返ってくる
    rowCount = tblData.RowCount
    fieldCount = tblFields.RowCount
    If rowCount = 0 Then
        ReadTable = Empty
        Exit Function
    End If

    ReDim result(1 To rowCount, 1 To fieldCount)
    For r = 1 To rowCount
        For c = 1 To fieldCount
            result(r, c) = Trim$(Mid$(tblData(r, "WA"), _
                                      CLng(tblFields(c, "OFFSET")) + 1, _
                                      CLng(tblFields(c, "LENGTH"))))
        Next
    Next
    ReadTable = result
End Function

'--------------------------------------------------------------
' RFC_READ_TEXT（伝票・マスタの長テキスト）
'   tdObject: テキストオブジェクト（STXHのTDOBJECTで確認）
'   tdName  : テキスト名（伝票番号＋明細番号など）
'   tdId    : テキストID（SE75で確認）
'--------------------------------------------------------------
Public Function ReadText(ByVal tdObject As String, _
                         ByVal tdName As String, _
                         ByVal tdId As String) As String
    Dim fn As Object, tbl As Object
    Dim i As Long, text As String, fmt As String

    RequireConnection

    Set fn = mFunctions.Add("RFC_READ_TEXT")
    Set tbl = fn.Tables("TEXT_LINES")
    tbl.Rows.Add
    tbl(1, "TDOBJECT") = tdObject
    tbl(1, "TDNAME") = tdName
    tbl(1, "TDID") = tdId

    If Not fn.Call Then
        Err.Raise vbObjectError + 1002, "clsSapRfc.ReadText", _
                  "長テキストの読み込みに失敗: " & fn.Exception
    End If

    Set tbl = fn.Tables("TEXT_LINES")
    For i = 1 To tbl.RowCount
        fmt = tbl(i, "TDFORMAT")
        If Len(text) > 0 Then
            Select Case fmt
                Case "=":           ' 前の行の続き（そのままつなぐ）
                Case "*", "/":      ' 新しい段落・改行
                    text = text & vbCrLf
                Case Else:          ' 連続テキスト（空白でつなぐ）
                    text = text & " "
            End Select
        End If
        text = text & RTrim$(tbl(i, "TDLINE"))
    Next
    ReadText = text
End Function

'--------------------------------------------------------------
' 内部処理
'--------------------------------------------------------------
Private Sub RequireConnection()
    If Not mConnected Then
        Err.Raise vbObjectError + 1000, "clsSapRfc", "SAPに接続されていません"
    End If
End Sub

' WHERE句を72文字以内の行に分割（単語の途中では切らない）
' ※ リテラルに空白を含む条件は、空白の位置で分かれると壊れることがある
Private Function SplitWhere(ByVal whereClause As String) As Collection
    Dim lines As New Collection
    Dim words() As String, w As Variant, current As String

    whereClause = Trim$(whereClause)
    If Len(whereClause) > 0 Then
        words = Split(whereClause, " ")
        For Each w In words
            If Len(w) > 0 Then
                If Len(current) > 0 And Len(current) + 1 + Len(w) > OPTION_WIDTH Then
                    lines.Add current
                    current = w
                ElseIf Len(current) > 0 Then
                    current = current & " " & w
                Else
                    current = w
                End If
            End If
        Next
        If Len(current) > 0 Then lines.Add current
    End If
    Set SplitWhere = lines
End Function
```

### ポイント

- **`DELIMITER`は空にして、`FIELDS`のOFFSET/LENGTHで切り出します。** 旧版は`"vbTab"`という文字列をそのまま渡していて、実際にはタブ区切りになっていませんでした（切り出しはOFFSET/LENGTHでやっていたので、結果的に動いていただけです）。
- **呼び出し後の`FIELDS`を取り直しています。** SAP側がOFFSETとLENGTHを埋めて返してくるためです。
- **`Connect`の第2引数`True`はサイレントログオン**です。`False`にするとSAPのログオン画面が出るので、パスワードをコードやファイルに持たせたくない場合はそちらも使えます。

## 使い方

標準モジュールから呼び出します。接続情報は、Accessならローカルの設定テーブル、Excelなら設定シートなど、コードの外に置いておくのがおすすめです。ここでは簡単に環境変数から読んでいます。

### 例1：品目の特性値を取得する（AUSP＋CABN）

旧版と同じく分類の特性値（`AUSP`）を読みます。ただし`AUSP`の`ATINN`は**内部番号**なので、そのままでは何の特性か分かりません。今回は`CABN`から特性名（`ATNAM`）も引いて、並べて表示します。

```vb:Module1
Option Explicit

Public Sub PrintMaterialCharacteristics()
    Dim sap As New clsSapRfc
    Dim values As Variant, names As Variant
    Dim matnr As String, r As Long

    If Not sap.Connect(Environ$("SAP_ASHOST"), Environ$("SAP_SYSNR"), _
                       Environ$("SAP_CLIENT"), Environ$("SAP_USER"), _
                       Environ$("SAP_PASSWD")) Then
        MsgBox "SAPに接続できませんでした", vbExclamation
        Exit Sub
    End If

    ' 数字だけの品目コードは18桁ゼロ埋めで格納されている（ECC）
    matnr = Right$(String$(18, "0") & "78646566", 18)

    ' KLART = '001' は品目クラス
    values = sap.ReadTable("AUSP", Array("ATINN", "ATWRT"), _
                           "OBJEK = '" & matnr & "' AND KLART = '001'")
    If Not IsArray(values) Then
        Debug.Print "データなし"
        Exit Sub
    End If

    For r = 1 To UBound(values, 1)
        names = sap.ReadTable("CABN", Array("ATNAM"), _
                              "ATINN = '" & values(r, 1) & "'", 1)
        If IsArray(names) Then
            Debug.Print names(1, 1) & " : " & values(r, 2)
        Else
            Debug.Print values(r, 1) & " : " & values(r, 2)
        End If
    Next
    ' sap がスコープを抜けると Class_Terminate でログオフされる
End Sub
```

:::message
特性の数が多い場合は、`CABN`を1件ずつ読むより、`ATINN IN ( ... )`でまとめて読むか、最初に`CABN`を全件読んで`Scripting.Dictionary`に入れておく方が速いです。
:::

### 例2：受注明細の長テキストを取得する

伝票やマスタの長テキストは`STXL`にクラスタ形式で格納されているため、`RFC_READ_TABLE`では読めません。そこで`RFC_READ_TEXT`を使います。

```vb:Module1
Public Sub PrintSalesItemText()
    Dim sap As New clsSapRfc
    Dim tdName As String

    If Not sap.Connect(Environ$("SAP_ASHOST"), Environ$("SAP_SYSNR"), _
                       Environ$("SAP_CLIENT"), Environ$("SAP_USER"), _
                       Environ$("SAP_PASSWD")) Then Exit Sub

    ' 受注明細テキスト：受注番号(10桁) + 明細番号(6桁)
    tdName = Right$(String$(10, "0") & "1234567", 10) & _
             Right$(String$(6, "0") & "10", 6)

    Debug.Print sap.ReadText("VBBP", tdName, "0001")
End Sub
```

調べ方のコツは旧版と同じです。

- **テキストオブジェクト（TDOBJECT）とテキスト名（TDNAME）**：対象の伝票でテキストを1件登録してから、`SE16`で`STXH`を見ると、どの値で入っているかが分かります。
- **テキストID（TDID）**：`SE75`でテキストオブジェクトごとのIDを確認できます。
- **TDNAMEは桁数どおりにゼロ埋めする**：伝票番号や明細番号の桁が足りないと見つかりません。

## エラー処理

`ReadTable`・`ReadText`は、失敗すると`Err.Raise`でエラーを上げます。業務で使うときは、呼び出し側でまとめて受けるのが楽です。

```vb
On Error GoTo EH
    ' ... sap.ReadTable / sap.ReadText ...
    Exit Sub
EH:
    MsgBox Err.Description, vbExclamation, "SAP照会エラー"
```

よくあるエラーと原因の目安です。

| 症状                            | よくある原因                                                             |
| ------------------------------- | ------------------------------------------------------------------------ |
| `CreateObject`で実行時エラー429 | OfficeとRFCコントロールのbit数が合っていない／コントロール未インストール |
| `Logon`が`False`                | 接続先・クライアント・ユーザー・パスワードの誤り、ユーザーロック         |
| `TABLE_NOT_AVAILABLE`           | テーブル名の誤り                                                         |
| `NOT_AUTHORIZED`                | 接続ユーザーにテーブル参照権限がない                                     |
| `DATA_BUFFER_EXCEEDED`          | 取得項目の合計が512バイトを超えた。項目を減らして分けて読む              |
| `OPTION_NOT_VALID`              | WHERE句の書き方の誤り（`=`の前後の空白、引用符など）                     |

## おわりに

旧版からの一番大きな変更は、**クラスにまとめて1回のログオンで使い回せるようにしたこと**です。例1のように何度もRFCを呼ぶ処理では、毎回ログオンしていた旧版と比べて体感でかなり速くなります。

`SAP.Functions`は今となっては古い仕組みですが、ExcelやAccessに溜まった社内ツールからSAPの値を引く手段としては、まだしばらく使われ続けると思います。64bit化やSAP GUIのバージョンアップのタイミングで動かなくなることがあるので、そのときにこの記事が役に立てば幸いです。

## 参考リンク

<!-- 旧版の「勉強になったリンク先」をここに残してください -->
