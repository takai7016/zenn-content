---
title: "SAP（ECC）の品目マスタをPython＋Flaskでオートコンプリート検索する【改訂版】"
emoji: "🔎"
type: "tech"
topics: ["python", "sap", "flask", "javascript"]
published: false
---

## はじめに

以前書いた「SAP（ECC）の品目マスタからデータを取得してAutoCompleteしてみる」を今の環境に合わせて書き直しました。

基本の仕組みは同じで、**入力欄に品目コードを数文字打つと、SAPから候補を取ってきてドロップダウンに出す**だけのものです。ただ、旧版には今読み返すと直したい点がいくつかあったので、そこを中心に手を入れています。

### 旧版からの主な変更点

| 項目           | 旧版                 | 改訂版                                       |
| -------------- | -------------------- | -------------------------------------------- |
| 参照テーブル   | `MARD`（在庫）       | `MAKT`（品目テキスト）。品目名も一緒に出せる |
| WHERE句        | 入力値をそのまま連結 | 入力値をホワイトリストで検査してから組み立て |
| OPTIONS        | 1行に詰め込み        | 72文字ごとに分割（RFC_READ_TABLEの仕様）     |
| 結果の切り出し | 区切り文字で分割     | `FIELDS`のOFFSET/LENGTHで切り出し            |
| 接続情報       | コード内             | `.env`（環境変数）                           |
| API            | `POST /search`       | `GET /api/materials?q=`                      |
| JSON設定       | `JSON_AS_ASCII`      | `app.json.ensure_ascii`（Flask 2.3以降）     |
| フロント       | jQuery＋jQuery UI    | 素のJavaScript（fetch＋デバウンス）          |

対象読者は、SAPのテーブル構造やRFCの概要は知っている方を想定しています。

## 前提と注意

- SAP ECC 6.0（NetWeaverベース）を想定しています。S/4HANAでも`RFC_READ_TABLE`自体は呼べますが、品目コード長（MATNRが40桁に拡張）などが違います。
- Pythonから接続するには **SAP NW RFC SDK**（SAPのサポートポータルから取得、ライセンスが必要）と **PyRFC** が必要です。
- **PyRFCはSAPによるメンテナンスが終了しています。** GitHubのリポジトリはアーカイブされ、PyPIの一部リリースも「サポート対象外」として取り下げられています。既存環境ではそのまま動きますが、新しく構築する場合はこの点を承知のうえで使ってください。有志による互換ライブラリ（`erpl-pyrfc`など）も出てきていますが、本記事では検証していません。
- `RFC_READ_TABLE`はSAPが顧客向けにリリースしている汎用モジュールではなく、1行512バイトの制限などもあります。社内ツール用の「軽い参照」と割り切って使い、本格的な連携ではBAPIや自作のRFC汎用モジュールを検討してください。
- 接続ユーザーは専用の通信ユーザーにして、テーブル参照権限（`S_TABU_DIS` / `S_TABU_NAM`）は必要なテーブルだけに絞っておくのがおすすめです。

## 構成

```
sap-autocomplete/
├── app.py            # Flask本体
├── sap_client.py     # SAP接続とRFC_READ_TABLEのラッパー
├── .env              # 接続情報（Gitに入れない）
└── templates/
    └── index.html    # 画面
```

```bash
pip install flask python-dotenv pyrfc
```

`.env` の例です。`.gitignore` に必ず追加しておきます。

```ini:.env
SAP_ASHOST=sap-app01.example.local
SAP_SYSNR=00
SAP_CLIENT=100
SAP_USER=RFC_READER
SAP_PASSWD=********
SAP_LANG=JA
```

## SAP接続部分（sap_client.py）

旧版ではネット上のヘルパー（`saprfc.py`）をコピーして使っていましたが、今回は必要な分だけ自前で書きます。ポイントは2つです。

1. **OPTIONS（WHERE句）は1行72文字まで。** 長い条件はテーブルの複数行に分けて渡します。
2. **結果は`FIELDS`のOFFSET/LENGTHで切り出す。** 区切り文字で`split`すると、品目テキストにその文字が含まれていたときに列がずれます。

```python:sap_client.py
import os

from pyrfc import Connection


def open_connection() -> Connection:
    """環境変数の接続情報でSAPに接続する。with文で使うと自動で切断される。"""
    return Connection(
        ashost=os.environ["SAP_ASHOST"],
        sysnr=os.environ["SAP_SYSNR"],
        client=os.environ["SAP_CLIENT"],
        user=os.environ["SAP_USER"],
        passwd=os.environ["SAP_PASSWD"],
        lang=os.environ.get("SAP_LANG", "JA"),
    )


def _split_options(where: str, width: int = 72) -> list[dict]:
    """WHERE句を72文字以内の行に分割する（単語の途中では切らない）。

    リテラルの中に空白があると、そこで行が分かれて条件が壊れることがある。
    呼び出し側で空白を含まない値だけを渡すこと。
    """
    lines: list[dict] = []
    current = ""
    for word in where.split():
        if current and len(current) + 1 + len(word) > width:
            lines.append({"TEXT": current})
            current = word
        else:
            current = f"{current} {word}" if current else word
    if current:
        lines.append({"TEXT": current})
    return lines


def read_table(
    conn: Connection,
    table: str,
    fields: list[str],
    where: str = "",
    rowcount: int = 0,
) -> list[dict]:
    """RFC_READ_TABLEでテーブルを読み、列名をキーにしたdictのリストで返す。"""
    result = conn.call(
        "RFC_READ_TABLE",
        QUERY_TABLE=table,
        FIELDS=[{"FIELDNAME": f} for f in fields],
        OPTIONS=_split_options(where) if where else [],
        ROWCOUNT=rowcount,
    )

    # 各列が1行のどこからどこまでかをSAP側が返してくれる
    layout = [
        (f["FIELDNAME"], int(f["OFFSET"]), int(f["LENGTH"]))
        for f in result["FIELDS"]
    ]
    return [
        {name: row["WA"][offset:offset + length].strip()
         for name, offset, length in layout}
        for row in result["DATA"]
    ]
```

## Flask側（app.py）

### MARDではなくMAKTを読む

旧版は`MARD`（プラント・保管場所別の在庫）を読んでいました。これだと同じ品目がプラントや保管場所の数だけ重複して返ってきますし、品目名も出せません。

品目コードと品目名を出したいなら、**品目テキストの`MAKT`** を言語キー付きで読むのが素直です。`RFC_READ_TABLE`は結合ができないので、1テーブルで用が足りるのも都合がいいところです。

### 入力値はホワイトリストで検査する

旧版の一番の問題はここで、ユーザーの入力をそのままWHERE句に連結していました。`'`を含む文字列を打たれると条件を書き換えられてしまいます。

品目コードに使う文字は限られているので、**使ってよい文字だけを正規表現で許可**し、それ以外は検索せずに空の結果を返します。`'`や`%`、空白が入り込む余地がなくなるので、上の`_split_options`の制約も満たせます。許可する文字は自社の採番ルールに合わせて調整してください。

```python:app.py
import os
import re

from dotenv import load_dotenv
from flask import Flask, jsonify, render_template, request
from pyrfc import RFCError

from sap_client import open_connection, read_table

load_dotenv()

app = Flask(__name__)
# 日本語の品目名を \uXXXX にせずそのまま返す（Flask 2.3以降の書き方）
app.json.ensure_ascii = False

# 品目コードとして許可する文字（英大文字・数字・ハイフン・スラッシュ・ピリオド）
QUERY_PATTERN = re.compile(r"[A-Z0-9\-/.]{2,18}")
TEXT_LANG = os.environ.get("SAP_TEXT_LANG", "J")  # MAKT-SPRAS（日本語は J）
MAX_ROWS = 10


@app.get("/")
def index():
    return render_template("index.html")


@app.get("/api/materials")
def search_materials():
    q = request.args.get("q", "").strip().upper()
    if not QUERY_PATTERN.fullmatch(q):
        return jsonify([])

    where = f"SPRAS = '{TEXT_LANG}' AND MATNR LIKE '{q}%'"
    try:
        with open_connection() as conn:
            rows = read_table(conn, "MAKT", ["MATNR", "MAKTX"], where, MAX_ROWS)
    except RFCError as e:
        app.logger.exception("SAP照会に失敗しました: %s", e)
        return jsonify({"error": "SAPに接続できませんでした"}), 502

    rows.sort(key=lambda r: r["MATNR"])
    return jsonify(rows)


if __name__ == "__main__":
    app.run(debug=True)
```

### 補足

- **接続はリクエストごとに開いて閉じています。** PyRFCの`Connection`はスレッドセーフではないので、Flaskのスレッドで1本を使い回すと事故の元です。社内の数人が使う程度ならこれで十分で、フロント側のデバウンスでリクエスト数自体も抑えます。
- **`RFC_READ_TABLE`にはORDER BYがありません。** 取得した範囲をPython側で並べ替えているだけなので、11件目以降に「もっと近い」候補があっても出ません。候補が多すぎるときは、もう1〜2文字打ってもらう前提のUIです。
- **数字だけの品目コードには注意が必要です。** 内部採番の品目はALPHA変換で先頭ゼロ埋め（`000000000000001234`）されて格納されているため、`1234%`での前方一致は当たりません。数字採番の環境では、ゼロ埋めした値で完全一致検索するなどの工夫が要ります。

## 画面（templates/index.html）

jQuery UIのautocompleteは便利でしたが、この程度ならライブラリなしで書けます。入れているのは次の処理です。

- **デバウンス**：打鍵のたびではなく、入力が200ms止まってから検索する
- **古いリクエストの中断**：`AbortController`で、後から来た結果だけを表示する
- **キーボード操作**：↑↓で選択、Enterで確定、Escで閉じる
- **表示は`textContent`で**：品目名にHTMLとして解釈される文字が入っていても安全

```html:templates/index.html
<!DOCTYPE html>
<html lang="ja">
<head>
  <meta charset="utf-8">
  <title>SAP 品目検索</title>
  <style>
    body { font-family: sans-serif; max-width: 40rem; margin: 3rem auto; }
    .ac { position: relative; }
    .ac input { width: 100%; padding: .5rem; font-size: 1rem; box-sizing: border-box; }
    .ac ul { position: absolute; left: 0; right: 0; margin: 0; padding: 0;
             list-style: none; border: 1px solid #ccc; background: #fff; }
    .ac li { padding: .4rem .5rem; cursor: pointer; }
    .ac li[aria-selected="true"], .ac li:hover { background: #e8f0fe; }
    .ac .code { font-family: monospace; margin-right: 1rem; }
  </style>
</head>
<body>
  <h1>SAP 品目検索</h1>
  <label for="searchBox">品目コード</label>
  <div class="ac">
    <input id="searchBox" autocomplete="off" role="combobox"
           aria-expanded="false" aria-controls="suggestions">
    <ul id="suggestions" role="listbox" hidden></ul>
  </div>

  <script>
    const input = document.getElementById("searchBox");
    const list = document.getElementById("suggestions");
    const MIN_LENGTH = 2;
    const DELAY_MS = 200;

    let timer = null;
    let controller = null;
    let items = [];
    let active = -1;

    input.addEventListener("input", () => {
      clearTimeout(timer);
      const q = input.value.trim();
      if (q.length < MIN_LENGTH) return close();
      timer = setTimeout(() => search(q), DELAY_MS);
    });

    async function search(q) {
      controller?.abort();               // 前のリクエストは捨てる
      controller = new AbortController();
      try {
        const res = await fetch(`/api/materials?q=${encodeURIComponent(q)}`,
                                { signal: controller.signal });
        if (!res.ok) throw new Error(res.statusText);
        render(await res.json());
      } catch (e) {
        if (e.name !== "AbortError") console.error(e);
      }
    }

    function render(rows) {
      items = rows;
      active = -1;
      list.replaceChildren(...rows.map((row, i) => {
        const li = document.createElement("li");
        li.setAttribute("role", "option");
        const code = document.createElement("span");
        code.className = "code";
        code.textContent = row.MATNR;
        li.append(code, row.MAKTX);       // textContentと同じく文字列として入る
        li.addEventListener("mousedown", () => choose(i));
        return li;
      }));
      list.hidden = rows.length === 0;
      input.setAttribute("aria-expanded", String(!list.hidden));
    }

    function choose(i) {
      input.value = items[i].MATNR;
      close();
    }

    function close() {
      list.hidden = true;
      input.setAttribute("aria-expanded", "false");
      active = -1;
    }

    function highlight(i) {
      active = (i + items.length) % items.length;
      [...list.children].forEach((li, n) =>
        li.setAttribute("aria-selected", String(n === active)));
    }

    input.addEventListener("keydown", (e) => {
      if (list.hidden) return;
      if (e.key === "ArrowDown") { e.preventDefault(); highlight(active + 1); }
      if (e.key === "ArrowUp")   { e.preventDefault(); highlight(active - 1); }
      if (e.key === "Enter" && active >= 0) { e.preventDefault(); choose(active); }
      if (e.key === "Escape") close();
    });

    input.addEventListener("blur", close);
  </script>
</body>
</html>
```

## 動かしてみる

```bash
python app.py
```

ブラウザで `http://127.0.0.1:5000/` を開き、品目コードを2文字以上打つと候補が出ます。APIだけ確認したいときは次のとおりです。

```bash
curl "http://127.0.0.1:5000/api/materials?q=AB"
# [{"MATNR":"AB-1001","MAKTX":"ブラケット（左）"}, ...]
```

社内に公開するときは、Flaskの開発サーバーではなくWaitressなどのWSGIサーバーで動かしてください（Windowsサーバーなら`pip install waitress`→`waitress-serve app:app`が手軽です）。

## おわりに

仕組みそのものは旧版と同じですが、

- 入力値をWHERE句に入れる前に検査する
- `RFC_READ_TABLE`の72文字制限とOFFSET/LENGTHを正しく扱う
- 目的に合ったテーブル（`MAKT`）を読む

の3点で、社内で人に使ってもらえる程度には固くなったと思います。

ECCの標準保守終了（2027年末）を控えてS/4HANAへの移行を進めている会社も多いと思いますが、移行までの間、現場の「ちょっと品目コードを調べたい」を楽にする道具としては今でも十分役に立ちます。
