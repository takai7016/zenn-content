---
title: "Access＋PostgreSQLで100万件の抽出を5分→3秒にしたときの考え方"
emoji: "⚡"
type: "tech"
topics: ["access", "vba", "postgresql", "odbc", "performance"]
published: false
---

## はじめに

Accessのフロントエンド＋PostgreSQLという構成で、100万件超のテーブルからの抽出に約5分かかっていたものを、約3秒まで短縮したときの考え方と手順をまとめます。ここでいう時間は、**抽出ボタンを押してから結果が画面に表示されるまで**です。

結論から言うと、やったことは2つだけです。

| やったこと | 中身 |
|---|---|
| 絞り込みをサーバーに任せる | リンクテーブル経由のクエリを、パススルークエリに置き換える |
| 処理の置き場所を分ける | 絞り込み・集計・結合はPostgreSQL、表示・整形はAccess |

アプリの作り直しはしていません。**データの流れを変えただけ**です。

Access VBAとDAOの基本、ODBCリンクテーブルの仕組みは分かっている方を想定しています。

## 前提と注意

- Accessのフロントエンドから、PostgreSQLのテーブルをODBC（psqlODBC）のリンクテーブルで参照している構成です。
- 抽出対象は100万件超ですが、1回の抽出で実際に必要なのはそのごく一部です。
- 抽出条件（日付範囲や区分など）は抽出のたびに変わります。
- **「5分→3秒」は一例です。** 速さの数字は、データ量、ネットワーク、サーバーのインデックスなどで大きく変わります。同じ手法でも改善幅はケースごとに違います。

## 1. まず切り分ける：どこで時間がかかっているのか

直す前に、時間がどこでかかっているのかを切り分けます。見るべきなのは処理の速さではなく、**運んでいるデータの量**です。

典型的な遅いパターンはこうです。

1. PostgreSQLにある100万件を、条件で絞る前にまるごとAccess側へ持ってくる
2. Access側で絞り込みや集計をする

リンクテーブル経由のクエリでも、条件が単純ならAccess（ACE）はWHERE句をサーバーに渡してくれます。ところが、**サーバーに翻訳できない式が条件に混ざると、その部分をAccess側で評価するために大量の行を取ってくる**動きになります。必要なのは一握りなのに、100万件を運んでいる。ボトルネックはここです。

翻訳されにくい代表例です。

- WHERE句の中のVBA関数・ユーザー定義関数（`Format()`、`Nz()`、自作関数など）
- ローカルテーブルとリンクテーブルの結合
- フォームのコントロールを参照する条件を、複雑な式の中で使っている

### PostgreSQL側で確認する

本当に全件が流れているかは、PostgreSQLに実際に届いたSQLを見ると一発で分かります。

- **ログに出す**：`postgresql.conf`の`log_min_duration_statement`を`0`（全件）や`1000`（1秒以上）にすると、実行されたSQLがログに残ります。検証が終わったら元に戻してください。
- **実行中のSQLを見る**：抽出を実行している最中に、別の接続から次を流します。

```sql
SELECT pid, now() - query_start AS 経過, query
FROM pg_stat_activity
WHERE state = 'active' AND pid <> pg_backend_pid();
```

届いたSQLに**WHERE句が付いていない**（あるいは条件の一部しか付いていない）なら、Access側で絞り込んでいます。

## 2. パススルークエリで、絞り込みをPostgreSQLに任せる

パススルークエリは、SQLをAccessが解釈せず、そのままサーバーへ渡すクエリです。絞り込みも集計もPostgreSQL側で実行され、結果だけがAccessへ返ってきます。

|  | 実行場所 | 運ぶデータ |
|---|---|---|
| リンクテーブル経由のクエリ | 翻訳できない部分はAccess側 | 絞る前の大量データが流れることがある |
| パススルークエリ | PostgreSQL側 | 絞った結果だけが返る |

パススルークエリはクエリデザイナーでは作れないので、SQLビューで直接書くか、VBAから作ります。SQLは**PostgreSQLのSQL**で書く必要があり、Accessの関数や構文はそのままでは使えません。

### Access SQLからの書き換え早見表

| Access | PostgreSQL |
|---|---|
| `#2026/12/01#` | `DATE '2026-12-01'` |
| `Like "ABC*"` | `LIKE 'ABC%'`（大文字・小文字を区別しないなら `ILIKE`） |
| `Nz(x, 0)` | `COALESCE(x, 0)` |
| `IIf(条件, a, b)` | `CASE WHEN 条件 THEN a ELSE b END` |
| `Date()` / `Now()` | `CURRENT_DATE` / `now()` |
| `True` / `False` | `TRUE` / `FALSE` |
| `&`（文字列連結） | `\|\|` / `CONCAT()` |
| `TOP 100` | 末尾に `LIMIT 100` |
| `[テーブル名]` | `"テーブル名"`（大文字を含む名前は必ず二重引用符） |

## 3. 処理の置き場所を分ける

もう一つの柱が、処理の住み分けです。

- **PostgreSQL側でやること**：絞り込み、集計、結合といった、大量データを扱う処理
- **Access側でやること**：画面への表示、帳票の整形、ユーザー操作への応答

サーバーが得意なことはサーバーに、Accessが得意なことはAccessに。全部をAccess側でやろうとすると、データ量が増えるほど遅くなります。

:::message
パススルークエリの結果を、Accessの通常クエリでさらに加工するのは問題ありません（返ってくるのは絞った後の少ない行なので）。ただし、**パススルークエリと大きなリンクテーブルをAccess側で結合する**と、また全件を運ぶ動きに戻ってしまいます。結合はPostgreSQL側のSQLに含めてください。
:::

## 4. VBAでパススルークエリを組み立てる

抽出条件が毎回変わるので、VBAでSQLを組み立ててパススルークエリに流し込みます。

### 共通処理（標準モジュール：modPassThrough）

クエリを毎回削除して作り直すのではなく、**既存のQueryDefのSQLを書き換える**形にしています。削除と作成を繰り返すとフロントエンドのファイルが肥大化しやすく、クエリを参照しているフォームや帳票にも影響が出ることがあるためです。

```vb:modPassThrough
Option Compare Database
Option Explicit

' 接続文字列には認証情報を書かない
'   ODBCデータソース（DSN）にサーバー・DB・ユーザー名を設定しておき、
'   パスワードは pgpass.conf に置く（psqlODBCはlibpq経由で接続するため読み込まれる）
Private Const CONNECT_STRING As String = "ODBC;DSN=SalesDB;"

' パススルークエリのSQLを差し替える（なければ作る）
Public Sub SetPassThroughSql(ByVal queryName As String, ByVal sql As String)
    Dim db As DAO.Database
    Dim qdf As DAO.QueryDef

    Set db = CurrentDb
    On Error Resume Next
    Set qdf = db.QueryDefs(queryName)
    On Error GoTo 0

    If qdf Is Nothing Then
        Set qdf = db.CreateQueryDef(queryName)
    End If

    qdf.Connect = CONNECT_STRING
    qdf.ReturnsRecords = True
    qdf.ODBCTimeout = 60          ' 秒。0 = 無制限
    qdf.SQL = sql
End Sub

' 文字列をSQLのリテラルにする（' を二重にしてから囲む）
Public Function SqlText(ByVal value As String) As String
    SqlText = "'" & Replace(value, "'", "''") & "'"
End Function

' 日付をSQLのリテラルにする
Public Function SqlDate(ByVal value As Date) As String
    SqlDate = "DATE '" & Format$(value, "yyyy-mm-dd") & "'"
End Function
```

:::message
`SqlText`は、PostgreSQLの`standard_conforming_strings`が`on`（PostgreSQL 9.1以降の既定値）であることを前提にしています。`off`の環境では`\`もエスケープが必要です。
:::

### 呼び出し例（フォームの抽出ボタン）

```vb:Form_frm抽出
Private Sub cmd抽出_Click()
    Dim sql As String
    Dim t As Single

    sql = "SELECT h.伝票番号, h.伝票日付, h.得意先コード, SUM(d.金額) AS 合計金額" & _
          " FROM 売上ヘッダ h" & _
          " JOIN 売上明細 d ON d.伝票番号 = h.伝票番号" & _
          " WHERE h.伝票日付 BETWEEN " & SqlDate(Me.txt開始日) & _
          "   AND " & SqlDate(Me.txt終了日)

    If Len(Nz(Me.cbo区分, "")) > 0 Then
        sql = sql & " AND h.区分 = " & SqlText(Me.cbo区分)
    End If

    sql = sql & " GROUP BY h.伝票番号, h.伝票日付, h.得意先コード" & _
                " ORDER BY h.伝票日付, h.伝票番号"

    SetPassThroughSql "qry抽出_PT", sql

    ' ボタンを押してから画面に表示されるまでを測る
    t = Timer
    Me.sub抽出結果.Form.RecordSource = "qry抽出_PT"
    Me.sub抽出結果.Form.Repaint
    DoEvents
    Debug.Print "表示までの時間: " & Format$(Timer - t, "0.00") & " 秒"
End Sub
```

### ポイント

- **WHERE句はPostgreSQLへ渡すSQLの中に入れます。** Access側でパススルークエリの結果にさらにWHEREを付けると、絞り込みの一部がまたAccess側に戻ってきます。
- **フォームの値は必ず`SqlText`・`SqlDate`を通して埋め込みます。** パススルークエリはDAOのパラメータが使えないので、値をそのまま連結すると`'`を含む入力でSQLが壊れます（意図的に書き換えられる余地も生まれます）。日付は`Format$`で書式を固定し、地域設定に左右されないようにしています。
- **結合・集計・並べ替えもPostgreSQL側のSQLに入れています。** 明細を全部Accessに持ってきてから集計するのではなく、集計済みの行だけを返します。
- **計測は「画面に表示されるまで」です。** `RecordSource`を差し替えた後、`Repaint`と`DoEvents`で描画を終えてから時間を取っています。変更前後で同じ条件を流して比べると、改善幅を数字で残せます。

## 5. 手順まとめ

1. 遅い抽出クエリを特定する
2. PostgreSQL側で、実際に届いているSQLを確認する（WHERE句が付いているか）
3. 絞り込み・集計・結合をPostgreSQL側のSQLに移し、パススルークエリにする
4. PostgreSQLのSQLに書き直す（早見表参照）
5. **抽出結果の件数と内容が、変更前と一致することを確認する**
6. 画面に表示されるまでの時間を測り、改善幅を記録する

5は必ずやってください。速くなっても結果が変わっていたら意味がありません。特に次の3点は、AccessとPostgreSQLで挙動が違います。

- **日付の境界**：`timestamp`型の列に`BETWEEN DATE '…' AND DATE '…'`を使うと、終了日の0時0分ちょうどまでしか含まれません。`>= 開始日 AND < 終了日の翌日`と書くのが安全です。
- **大文字・小文字**：Accessの比較は大文字・小文字を区別しませんが、PostgreSQLの`=`や`LIKE`は区別します。
- **NULLと空文字**：Accessから入れたデータでは、NULLと`''`が混在していることがあります。

## 6. 注意点とつまずきどころ

| 症状・注意点 | 原因と対処 |
|---|---|
| パススルークエリの結果を編集できない | パススルークエリは読み取り専用。更新はリンクテーブル経由か、更新用のパススルークエリ（`ReturnsRecords = False`）で行う |
| 構文エラーになる | Accessの関数・リテラルが残っている。早見表を参照して書き換える |
| 「リレーションが存在しません」 | 大文字を含むテーブル名・列名を二重引用符で囲んでいない（PostgreSQLは引用符なしの名前を小文字として扱う） |
| 速くならない | 条件の列にインデックスがない。`EXPLAIN ANALYZE`でSeq Scanになっていないか確認する |
| 結果件数が多いと表示までが遅い | psqlODBCは既定で結果を全件受け取ってから返す。DSNの「Use Declare/Fetch」を有効にすると、先頭から少しずつ受け取れる |
| 「ODBC--呼び出しが失敗しました」 | DSN名・ドライバーの誤り、タイムアウト。`ODBCTimeout`も確認 |
| 接続時にパスワードを聞かれる | 認証情報を接続文字列に書かない設計の結果。`pgpass.conf`に設定するか、起動時に一度入力させる |
| 32bit／64bitで動かない | psqlODBCのドライバー（`PostgreSQL Unicode` と `PostgreSQL Unicode(x64)`）とDSNのbit数を、Officeのbit数に合わせる |

## おわりに

Accessが遅いとき、最初に疑うべきは「Accessの性能」ではなく「データの取り方」です。絞り込みをサーバーに任せ、処理の置き場所を分ける。それだけで、作り直しなしに劇的に速くなるケースは少なくありません。

同じテーマの現場の話（困りごとから結果まで）は、noteにも書いています。

→ [note版のURL：公開後に貼る]
