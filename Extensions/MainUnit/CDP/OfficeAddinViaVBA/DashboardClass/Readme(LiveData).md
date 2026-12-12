# LiveData (OneDrive / SharePoint の HTML ビューアー) の検証メモ

Excel のキャンバス ([DashboardClass](ReadMe.md)) の亜種として、OneDrive / SharePoint の HTML ビューアーで xlsx や CSV のデータを表示できるかを試した記録です。\
VBA も CDP も使わない仕組みなので、この Extensions の機能ではありません。CDP は、検証のためにブラウザーの中を覗くときだけ使いました。

参考: [SharePoint/sharepoint-html - references/live-data.md](https://github.com/SharePoint/sharepoint-html/blob/main/references/live-data.md)

> \[!WARNING]
> 個人用 OneDrive (`onedrive.live.com`) で試した結果です (2026/12/12 時点)。\
> 試している最中に、ビューアーの動きが 2 回変わりました。下の結果も、今後変わる可能性があります。

***

## 仕組み

OneDrive / SharePoint に置いた `.html` は、ビューアーの中で sandbox 付きの iframe に入れて表示されます。CSP は `connect-src 'none'` で、ページ自身は通信できません。

代わりに、html の中に「読みたいファイル」を書いておくと、ビューアーが見る人の権限でそのファイルを読み、`window.__LD_RESULTS__` に入れてからページを動かします。これが LiveData です。

```html
<script type="application/json" class="ka-livedata-manifest">
[
  {
    "spItemUrl": "https://onedrive.live.com/personal/{driveId}/_api/v2.0/drives/{driveId}/items/{itemId}",
    "fileName": "Sample.csv"
  }
]
</script>
```

- `spItemUrl` は、`/drives/{driveId}/items/{itemId}` の部分だけが使われます。
- `fileName` の拡張子で、届く形が決まります (下の「届く形」を参照)。
- ページでは、`window.__LD_RESULTS__[spItemUrl]` の `content` を読みます。失敗したときは `error` と `errorCode` が入ります。
- ビューアーに読み直してもらうには、`parent.postMessage({ type: 'ka-html-viewer-refresh' }, '*')` を送ります (5 秒に 1 回まで)。ページごと読み込み直されます。

### ID の調べ方 (個人用 OneDrive)

OneDrive のページを開いた状態で、同じオリジンの API にファイルのパスを渡すと、`driveId` と `itemId` が分かります。

```
GET https://onedrive.live.com/personal/{driveId}/_api/v2.0/drive/root:/{フォルダー}/{ファイル名}:?$select=id,name,parentReference
```

- `parentReference.driveId` が `{driveId}`、`id` が `{itemId}` です。
- `{driveId}` は、OneDrive の URL の `/personal/` のあとの 16 桁です。
- `{itemId}` は、`{DRIVEID}!s` のあとに 32 桁の英数字が続く形と、`{DRIVEID}!` のあとに数字が続く古い形があります。どちらの形でも読めました。

***

## 経過 (2026/12/12)

同じ html、同じマニフェストのまま、1 時間足らずの間に結果が 3 回変わりました。

| 時刻 (日本時間) | 結果 | 通信 (ビューアー側) |
|---|---|---|
| 9:45 ごろ | 読めない。`fetch-failed` | トークンを取る段階で `AADSTS9002332` (OneDrive のアプリは職場・学校アカウント専用) |
| 10:04 ごろ | 読めるが、ドキュメントと違う Markdown で届く。ビューアーに「秘密度ラベルで保護されたファイル…」の注意が出る | `content?access_token=EwA4…` が 401 → `content?format=CortexQuery&…&select=snippets,index,snippets/snippet` が 200 |
| 10:36 ごろ | ドキュメントどおりの形で届く。注意も出ない | `content?access_token=eyJhbGci…` が 302 → `download.aspx?UniqueId=…` が 200 |

- 2 回目は、ファイルのダウンロードが 401 で断られ、その代わりに Copilot 用の索引 (Cortex の snippet) が渡されたようです。
- 3 回目は、ビューアーが用意するトークンの形が変わり (`EwA4…` → `eyJhbGci…` の JWT)、ファイルそのものをダウンロードできるようになりました。
- 何が変わったのかは分かりません。段階的な展開か、トークンの取り直しによるものだと推測しています。

***

## 届く形

### CSV (`fileName` が `.csv`)

ファイルの中身が、そのまま `content` に入ります (`format: "csv"`)。

- 9.5MB、約 6 万行の CSV が、切れずに全部届きました。手元のファイルと、文字数・改行の数が一致しました。
- 先頭の BOM は外されます。改行は CRLF のままです。
- 引用符付きの値もそのままなので、CSV として読めば使えます。

### xlsx (`fileName` が `.xlsx`)

ビューアーが xlsx をダウンロードし、ブラウザーの中でシートごとの CSV にして入れます (`format: "xlsx-sheets"`)。

```
<sheet name="2020年">
日付,内容,…
2020-01-01,…
</sheet>

<sheet name="2021年">
…
</sheet>
```

- 日付は `2020-01-01` のような文字列で届きます。
- 数値は、`944750.82000000007` や `5.0000000000000001E-3` のような浮動小数点の生の値で届きます。見せるときは丸める必要があります。
- 数式は、計算結果の値で届きます。エラーは `#VALUE!` などの文字列です。
- シートの非表示、Excel テーブルの名前・範囲、書式は届きません。

### Copilot の索引 (ダウンロードに失敗したとき)

ファイルのダウンロードが断られたときは、`format` は `xlsx-sheets` のまま、Markdown で届きました。AI に読ませるための形で、ドキュメントには載っていません。

```
## Workbook Properties
- **Creator**: …

## Sheet: 2020年
### Styles in 2020年
  s1: {font: …} @ A1:U221

**Index**: 2 | **Dimension**: A1:U221 | **Panes**: Frozen row 1, cols A:B

|Row|A §{number format: …}|B|C|…|
|-|-|-|-|
|1|日付|内容|…|
|2|2020-01-01|…|
```

- シートの非表示 (`**Visibility**: hidden`)、Excel テーブル、数式、グラフ、コメントの説明も付きます。
- 値の後ろに ` §{border: …}` のような書式の説明が付くことがあります。
- 表は、決まった文字数ごとの snippet に切られて届きます。読むときは、次の点に気をつける必要がありました。
  - 同じシートの `## Sheet:` が何回も出て、そのたびに 1 行目が付き直します。1 行目のあとに空行が入る場合と、入らない場合があります。
  - 表の見出しには、その snippet で使う列だけが並びます (例: A〜P の次が S)。列は位置ではなく、列の文字で合わせる必要があります。
  - snippet の切れ目で、行が途中で切れます。次の snippet は、前と少し重なって続く場合と、前の行の残りから始まる場合があります。文字の途中で切れると、切れ目に `�` (U+FFFD) が入ります。
- ファイルそのものではなく索引なので、xlsx を更新してもすぐには反映されない可能性があります (未確認)。

***

## 試した html

家計簿の xlsx を読んで、シートごとのタブと表、収入・使用の合計を表示する html を作りました。

- CSV の形 (`<sheet>` で囲んだもの) と、Markdown の形の両方を読めるようにしました。
- Markdown の形では、行を行番号で、列を列の文字でまとめ、切れた行は重なりを探してつなぎます。重なりが無いときは、列の数が合う場合だけ `…` を付けてつなぎます。
- 読んだ値は `textContent` で表に入れています (中身を html として扱わない)。

この html はリポジトリには入れていません。

***

## Excel のキャンバスとの比較

| | Excel のキャンバス | LiveData |
|---|---|---|
| 個人アカウント | デスクトップ版・Web 版とも動く | 動く (2026/12/12 の途中から) |
| 読める単位 | データ連携で、範囲を指定して読める | ファイル丸ごと (xlsx は全シート) |
| 読み直し | 範囲の値が変わると、キャンバスが読み直せる | ページごと読み込み直す (5 秒に 1 回まで) |
| 書き戻し | まだできない | できない |
| 量 | 1 キー約 20MiB (Web 版は約 5MiB) | 1 ファイル 50MB、1 ページ 32 ファイルまで (ドキュメントによる)。CSV 9.5MB は届いた |
| 置き方 | ブックの中 (xlsx 1 つで完結) | html とデータのファイルを別々に置き、ID でつなぐ |

LiveData は、表を見せるだけの html を配るのには手軽です。データとやり取りしながら動くもの (Flash のセーブなど) には、キャンバスのほうが向いています。
