# ReadyFunction-ENTITY

Excel に、1つのセルに複数の値やレコードを入れる機能が増えました。

- [ENTITY 関数](https://support.microsoft.com/ja-jp/excel/functions/entity-function): ラベルとプロパティを持つ値 (Entity) を、数式で作る
- [List In Cell](https://techcommunity.microsoft.com/blog/microsoft365insiderblog/put-multiple-values-in-one-cell-with-lists-and-arrays-in-excel/4559395): 1つのセルに、値の並び (リスト) を入れる

どちらも中身は JSON に近い形をしています。Office.js の `range.valuesAsJson` を使うと、そのまま JSON として読めて、同じ形で書き込むこともできます。\
ここでは、VBA から CDP でコード エディターの Office.js を呼び、Entity とリストを読み書きした結果と、その取り扱いをまとめます。

> [!WARNING]
> **ENTITY 関数と List In Cell は、Insider の Beta チャネルで試せる段階の新しい機能です (2026/12/09 時点)。** 書いてあることは、デスクトップ版 Excel (16.0.20802、ExcelApi 1.21 まで対応) で確かめた結果です。Web 版はまだ試していません。

***

## ファイル構成

```
ReadyFunction-ENTITY/
├── ReadMe.md
├── Demo_JsonToEntity.bas      ← JSON ファイルを、Entity とリストのセル1つとして置く Demo
├── Demo_JsonImportPane.bas    ← コードエディターの上に「JSON 取り込み」画面をかぶせる Demo
└── ScriptLab/
    └── JsonToEntity.yaml      ← 同じ取り込み画面を Script Lab の中に開くスニペット (VBA・CDP は使わない)
```

`Demo_JsonToEntity.bas` は、キットの `CDPBrowser` などと `CharacterCodeConversion.cls` を使います。`Demo_JsonImportPane.bas` は、キットの `CDPBrowser` などだけを使います。ほかの拡張クラスは、どちらも要りません。

***

## カード付きのセルの歩み

カード付きのセル (Entity) は、ENTITY 関数より前からあります。中身の形 (Entity と Array) は同じまま、作れる人が Microsoft のサービス → Power Query・Power BI → アドイン (Office.js) → 数式、と広がってきました。

| 時期 | 出来事 | 作れる人・作り方 | 出典 |
| --- | --- | --- | --- |
| 2018/03/29 | 株価と地理のデータ型のプレビュー (Office Insider、英語のみ) | Microsoft のサービスだけ | [Excel Blog](https://techcommunity.microsoft.com/blog/excelblog/preview-of-stocks-and-geography-new-data-types-in-excel/176185) |
| 2019/03/28 | 株価と地理のデータ型を、Windows の Office 365 の全サブスクリプションに公開 | 同上 | 当時のサポート記事の注記 ([Microsoft Q&A の引用](https://learn.microsoft.com/en-us/answers/questions/5043704/what-are-the-requiements-to-have-the-stock-feature)で確認) |
| 2020/10/29 | Power Query で作るデータ型と、Power BI の組織のデータ型 | Power Query の「データ型の作成」、Power BI のテーブル | [Power Query](https://techcommunity.microsoft.com/blog/excelblog/announcing-power-query-data-types/1782903)・[Power BI](https://techcommunity.microsoft.com/blog/excelblog/introducing-excel-organization-data-types-from-power-bi/1800153) (Excel Blog) |
| 2021/11/03 | Office.js のデータ型 API のプレビュー (画像・Entity・配列・書式付き数値) | アドイン (Insider の Beta ビルド) | [Excel Blog](https://techcommunity.microsoft.com/blog/excelblog/announcing-data-types-apis-data-types-in-excel-add-ins/2901516) |
| 2022/10/12 | ExcelApi 1.16 で、データ型 API のプレビューが外れる (Windows は Version 2208 から) | アドイン | [Microsoft 365 Developer Blog](https://devblogs.microsoft.com/microsoft365dev/whats-new-for-office-add-ins-at-ignite-2022/)・[要件セットの表](https://learn.microsoft.com/en-us/javascript/api/requirement-sets/excel/excel-api-requirement-sets) |
| 2025/07/31 | Power BI の組織のデータ型のサポートが終わる (既存のものは更新できなくなる) | | 上の Power BI の記事の冒頭の注記 |
| 2026/09/24 | List In Cell のプレビュー (Beta チャネル、Windows は Version 2610 から) | 数式 (`={{1;2;3}}` のように中括弧で囲む)、Ctrl+J | [Insider Blog](https://techcommunity.microsoft.com/blog/microsoft365insiderblog/put-multiple-values-in-one-cell-with-lists-and-arrays-in-excel/4559395) |
| 2026/12/01 | ENTITY 関数と dot 関数のプレビュー (Beta チャネルの Windows・Mac、Excel for the web) | 数式 | [Insider Blog](https://techcommunity.microsoft.com/blog/microsoft365insiderblog/build-your-own-data-types-right-in-the-excel-grid/4578064) |

- 2026/12/01 の記事は、株価や地理の値もエンティティだと説明しています。ENTITY 関数は、もともとあった Entity を、数式でも作れるようにしたものです。
- ENTITY 関数と一緒に、Entity を扱う関数が入りました。作る `Table[#Entities]`、変える `.SetFields()` / `.RemoveFields()` / `.SetEntityText()`、調べる `.GetFields()` / `.GetFieldNames()` / `.GetFieldValues()` / `.HasField()`、見た目を変える `FORMATNUMBER` / `.SetNumberFormat()` / `.SetIcon()` です (このフォルダーでは、まだ試していません)。
- Office.js のデータ型 API は、プレビューの時点から配列 (Array) を扱えました。List In Cell は、その Array をセル1つに置けるようにしたものに見えます (推測です)。Office.js の側を何も変えずに、List In Cell のセルを読み書きできたのは、このためだと考えています。
- 日付は、各記事の公開日です。Power Query の記事は、ヘッダーが 10/29、本文の末尾が 10/19 となっていて、ヘッダーの日付にしました。2019/03/28 だけは、今の Microsoft のサポート記事には載っておらず、当時の記事を引用した投稿で確かめました。

***

## 仕組み

```
VBA ──CDP──▶ コード エディターのページ (Office.js) ──Excel.run──▶ range.valuesAsJson
```

- Entity とリストを JSON の形のまま読み書きするには、Office.js の `valuesAsJson` を使います。VBA の `Range.Value` では、中身を読むことも書くこともできません (下の「[純 VBA でできること](#純-vba-でできること)」を参照)。
- コード エディター (Officeスクリプト) のページにある Office.js を、CDP の `Runtime.callFunctionOn` で呼びます。JSON の文字列などは、その引数 (`arguments`) で渡します。
- 操作の対象は、**コード エディターを開いているブック** (CDP でつないだブック) です。VBA のマクロのブックではありません。

***

## セルの値の形 (`valuesAsJson`)

`valuesAsJson` は、セル1つごとに次のような JSON を返します。

| `type` | 中身 | 主なキー |
| --- | --- | --- |
| `String` / `Double` / `Boolean` | ふつうの値 | `basicValue`。数値には `numberFormat` が付くことがある |
| `Empty` | 空 | `basicValue: ""` |
| `Array` | リスト (List In Cell) | `elements` (行の配列の配列。`[[値], [値], …]`) |
| `Entity` | レコード (ENTITY 関数、Power Query のデータ型、Office.js で書いたもの) | `text` (セルに出る名前)、`properties` (キーと値)、`layouts` (アイコンやカードの見た目) |
| `LinkedEntity` | Microsoft のサービスとつながったデータ型 (株価など) | `id`、`properties`、`layouts`、`provider`、`writable` |
| `WebImage` | 画像 (株価のデータ型の、会社の画像など) | `address` (画像の URL)、`altText`、`attribution` |

- `properties` の値も、同じ形のセルの値です。Entity の中に Entity やリストを入れて、入れ子にできます。
- `Array` / `Entity` / `LinkedEntity` の `basicType` は `Error`、`basicValue` は `#VALUE!` です。`range.values` で読むと `#VALUE!`、`range.valueTypes` は `Error` になります。

リスト (`={B2:B13}` のセル) は、次の形でした。

```json
{
  "type": "Array",
  "basicType": "Error",
  "basicValue": "#VALUE!",
  "elements": [
    [{ "type": "String", "basicType": "String", "basicValue": "本店" }],
    [{ "type": "String", "basicType": "String", "basicValue": "駅前店" }]
  ]
}
```

ENTITY 関数で作った Entity は、次の形でした。数値の書式は `numberFormat` として、値とは分かれて入ります。

```json
{
  "type": "Entity",
  "basicType": "Error",
  "basicValue": "#VALUE!",
  "text": "本店",
  "properties": {
    "商品": { "type": "String", "basicType": "String", "basicValue": "ブレンド" },
    "日付": { "type": "Double", "basicType": "Double", "basicValue": 46357, "numberFormat": "m/d" },
    "売上": { "type": "Double", "basicType": "Double", "basicValue": 10350, "numberFormat": "#,##0" }
  }
}
```

***

## 読む

作り方の違う4種類のセルを、`valuesAsJson` で読んだ結果です。どれも中身まで読めました。

| 作り方 | `type` | 読めたもの |
| --- | --- | --- |
| List In Cell (`={B2:B13}`) | `Array` | 12行×1列の `elements` |
| `MAP` と `ENTITY` 関数 (スピル) | `Entity` | ラベル (`text`) と、各プロパティ。日付や売上の `numberFormat` も |
| 株価のデータ型 | `LinkedEntity` | プロパティ 35個、`provider` ("Powered by Refinitiv")、カードの `layouts`。会社の画像は `WebImage` |
| Power Query で作ったデータ型 | `Entity` | 各プロパティと `layouts`。ただし入れ子は、`"[Record]"` / `"[List]"` という文字になっていた |

- 株価のデータ型には、`writable: false` と「このデータ型は、'valuesAsJson' API では再作成できません。」という注意が付いていました。読めますが、Office.js で同じものは作れません。
- 株価のリンク (`LearnMoreOnLink`) だけは `NotAvailable` で、「"_hyperlink"データ型からのこの値は、Office.js API ではまだサポートされていません。」と返りました。
- List In Cell のセルは、`valuesAsJsonLocal` で読んでも `Array` で、形は同じでした。

***

## 書く

`range.valuesAsJson = [[値]]` で書くと、セルに **数式ではなく値そのもの** として入ります。

```javascript
await Excel.run(async (context) => {
    const cell = context.workbook.getActiveCell();
    cell.valuesAsJson = [[{
        type: "Entity",
        text: "駅前店",
        properties: {
            "商品": { type: "String", basicValue: "カフェラテ" },
            "売上": { type: "Double", basicValue: 18200, numberFormat: "#,##0" },
            "明細": { type: "Array", elements: [[{ type: "String", basicValue: "ブレンド" }], [{ type: "String", basicValue: "抹茶ラテ" }]] }
        },
        layouts: { compact: { icon: "Shop" } }
    }]];
    await context.sync();
});
```

- 書いたセルには、数式で作ったときと同じアイコンが出ます。Entity は ◇、リストは ⊟ です。`layouts.compact.icon` を指定すると、アイコンが変わります (`Shop` で、お店の形になりました)。
- 数式バーには、「◇本店」のような名前のチップが出ます。`range.formulas` で読むと `#VALUE!` です。
- 書くときは、`basicType` を省けます。Entity とリストは、`basicValue` (`#VALUE!`) も省けます。読み戻すと、Excel が足しています。
- プロパティは、書いた順ではなく名前順で返ってきます。

### Excel が受け付ける形・受け付けない形

空いたセルに1つずつ書いて確かめました。受け付けない形は、`GeneralException` で書き込みごと失敗します。

| 形 | 結果 | Excel の返事 (要約) |
| --- | --- | --- |
| 空の Entity (プロパティ 0 個) | 書けた | |
| `Empty` のプロパティ (`null` の代わり) | 書けた | |
| リストの中のリスト | 書けた | |
| キーに `.` や `[0]` を含む | 書けた | |
| 255 文字のキー、全角と半角だけが違うキー (`ａ` と `a`) | 書けた | |
| 32,767 文字の文字列 | 書けた | |
| 深さ 30 の入れ子、プロパティ 1,000 個、1万件のリスト | 書けた | |
| **Entity 60 段、リスト 40 段の入れ子** | 書けない | (文言なしの `GeneralException`。下の「入れ子の深さの上限」を参照) |
| **要素が 0 個のリスト** | 書けない | 行または列のサイズが無効な `ArrayCellValue` |
| **空のキー `""`、256 文字以上のキー** | 書けない | 最大 255 文字を超えるプロパティ キー |
| **大文字・小文字だけが違うキー** (`Name` と `name`) | 書けない | 重複するプロパティ名。キーは大文字と小文字を区別しない |
| **32,768 文字以上の文字列** | 書けない | `basicValue` が最大長を超えている |
| 株価などの `LinkedEntity` | 作れない | `writable: false` |

### 大きさの上限

- **値1つは 32,767 文字まで**: 文字列の値、Entity の `text`、リストの要素のどれも同じで、32,768 文字にすると書けません。数え方は UTF-16 (JavaScript の `length` と同じ) で、日本語の「あ」は1文字、絵文字の 😀 は2文字と数えます。
- **セル1つ全体には、32,767 文字の上限がありません**: 32,767 文字の値を 3,000 個並べたリスト (JSON にして約 9,800 万字) も、セル1つに書けました。書き込みは約3秒、読み戻しは約2.4秒でした。これより大きいものは、ブックへの影響を避けるため試していません。

### 入れ子の深さの上限

`valuesAsJson` で書ける深さは、Entity かリストかで変わります。

| 入れ子 | 書けた最大 | 1段深いと |
| --- | --- | --- |
| Entity の中に Entity | 59 段 | 60 段で書けない |
| リストの中にリスト | 39 段 | 40 段で書けない |
| Entity とリストを交互に | 47 段 | 48 段で書けない |
| 一番外側がリストで、中は Entity | Entity 58 段 | 59 段で書けない |

- 段数はばらばらですが、`valuesAsJson` の JSON の括弧の深さで数えると、どれも 120 前後でそろいます。Entity は1段で2つ (`{ … "properties": { … } }`)、リストは1段で3つ (`{ "elements": [ [ … ] ] }`) 深くなるためです。JSON の深さで、おおよそ 120 までが上限と考えられます (推測です)。
- 上限を超えると、`GeneralException` で書き込みごと失敗します。ほかの失敗と違い、`message` が空 (`undefined`) で、原因の説明は返りません。
- **数式で作ると、もっと深くできます。** 下の表のとおりで、Office.js は、数式で作った 256 段の Entity も最後まで読めました。読めるのに、同じものを `valuesAsJson` で書き戻すことはできません。

| 数式での作り方 | 作れた最大 | 1段深いと |
| --- | --- | --- |
| Entity を、セル参照で1段ずつ積む (`=ENTITY("d2","c",AA1)` を下へ) | 256 段 | 257 段目が `#CALC!` |
| 1つの数式の中で ENTITY を入れ子にする | 65 段 | 66 段で、数式そのものを受け付けない |
| リストを、セル参照で1段ずつ積む (`={{AC1}}` を下へ) | 63 段 | 64 段目が `#CALC!` |

- 数式でリストの中にリストを作るときは、`={{上のセル}}` と中括弧を2重にします。`={上のセル}` や `VSTACK` では、入れ子にならずに平らなリストになりました。

### 表示の決まり

- **要素が1つのリストは、カードでは値だけで出ます。** セルでは ⊟ のアイコンが付き、データも `Array` のままですが、Entity のカードの中では、2つ以上のときだけリストとして出ます。JSON の `["French"]` を書いても、カードでは「French」とだけ見えます。

***

## Demo_JsonToEntity.bas

JSON ファイルを1つ選び、コード エディターを開いているブックのアクティブなセルに、Entity として置きます。カードを開くと、「ファイル名 > キー > …」の順に、JSON の構造のまま中をたどれます。

| マクロ | 内容 |
| --- | --- |
| `JSONファイルをアクティブセルに置く` | ファイルダイアログで JSON を選び、アクティブなセルに置きます。結果は MsgBox に出します |

### 置き換えの決まり

| JSON | セルの値 |
| --- | --- |
| 一番外側 | ファイル名を `text` にした Entity。JSON がオブジェクトならそのキーを、配列や文字などなら `値` (定数 `RootValueKey`) を、プロパティにします |
| オブジェクト | `Entity`。`text` は `name` → `title` → `id` の順に探し、無ければそのキー名 |
| 配列 | `Array` (n行×1列)。中が配列でも、リストの中のリストになります |
| 文字・数値・真偽値・`null` | `String` / `Double` / `Boolean` / `Empty` |

Excel が受け付けない形は、次のように置き換えて、件数を MsgBox に出します。

| 形 | 置き換え |
| --- | --- |
| 空の配列 | 文字 `[]` (定数 `EmptyListText`) |
| 空のキー | `(空のキー)` (定数 `EmptyKeyText`) |
| 256 文字以上のキー | 255 文字で切る |
| 大文字・小文字だけが違うキー | 2つ目から ` (2)` などを付ける |
| 32,768 文字以上の文字列 | 32,767 文字で切る |

### 使う前に

| 項目 | デスクトップ版 Excel | Web 版 Excel |
| --- | --- | --- |
| `ConnectCodeEditor` の引数 `UseWeb` | `False` (各マクロの既定) | `True` |
| 接続先 | コード エディターの WebView2 (定数 `OpenDesktopExcelDebugPort`、既定は 9222。0 なら DevToolsActivePort ファイルから探す) | Excel を開いている Edge (DevToolsActivePort) |
| 事前準備 | デバッグポートを開けて、コード エディターを開いておく (bas にある `DebugModeCodeEditorInit` で開けられます) | Edge のリモートデバッグを許可し、Web 版 Excel でコード エディターを開いておく |

- JSON ファイルは、`CharacterCodeConversion.cls` で UTF-8 として読みます。先頭の BOM は、JavaScript の側で外します。
- アクティブなセルの中身は上書きされます。

### 確かめたこと (デスクトップ版、2026/12/09 時点)

| JSON | 結果 |
| --- | --- |
| 約 100KB (109件、入れ子あり) | Entity 328個・リスト 110個で置けた。読み戻すと、キーの順番を除いて元の JSON と一致 |
| 端の形を詰めたもの (BOM 付き、一番外側が配列) | 上の置き換えのとおりに置けた。日本語のキーや絵文字も化けなかった |
| 約 2.3MB (6,000件) | Entity 12,001個・リスト 12,001個で、2秒以内に置けた |
| 約 12MB (36,000件、入れ子あり) | Entity 108,001個・リスト 36,001個で、4.5秒で置けた |
| 約 36MB (108,000件、入れ子あり) | Entity 324,001個・リスト 108,001個で、16秒で置けた |
| 約 30MB (3万字の文字列 1,000件) | 5.3秒で置けた |
| 約 8,500万字 (3万字の文字列 2,830件) | 21秒で置けた |
| 約 9,200万字 (3万字の文字列 3,060件) | VBA の実行時エラー 5 で止まり、セルには書かない (下の「大きいファイル」を参照) |
| ファイル名が日本語 | 置けた |
| 空のファイル | 「JSON として読めません」で止まり、セルには書かない |
| ファイルダイアログから選んだ JSON (手動) | 置けた |
| オブジェクトが 59 段入れ子 | 置けた |
| オブジェクトが 60 段入れ子 | 「置けませんでした: GeneralException: undefined」で止まり、セルには書かない |
| 配列が 38 段入れ子 (一番外側はオブジェクト) | 置けた |
| 配列が 40 段入れ子 (一番外側はオブジェクト) | 同上で止まる |

### 大きいファイル

置ける JSON の大きさは、**JSON の文字数で約 8,900 万字まで** です。Excel のセルや Chromium は 1億字近くまで受け取れたので、この上限は VBA の側にあります。

- `jsEval` が CDP のメッセージを組み立てるとき、キットの `WebJsonConverter.serialize` は、文字列の長さの「6倍 (全部の文字をエスケープした場合) の2倍」のバッファーを、`Space$` で一度に確保します。
- JSON が約 8,900 万字を超えると、このバッファーが VBA の文字列の上限 (約 10.7 億字) を超え、実行時エラー 5「プロシージャの呼び出し、または引数が不正です」で止まります。MsgBox は出ません。
- 上限は文字数で決まります。日本語の多い JSON は、ファイルの大きさ (バイト数) では、もっと大きくても置けます。
- 上限より小さくても、メモリーを多く使います。計算上、3,000万字の JSON でも、一時的に約 720MB のバッファーを確保します。

試していないこと:

- Web 版

***

## Demo_JsonImportPane.bas

コードエディター (Officeスクリプト) の作業ウィンドウの上に、「JSON 取り込み」画面をかぶせます。VBA は CDP で画面を差し込むだけで、すぐ終わります。ファイルを選ぶところから置くところまで、すべて画面の中で操作します。コードエディターは画面を載せる台として使うだけで、画面を閉じると元に戻ります。

```
VBA ──CDP──▶ コードエディターのページに画面を差し込む (VBA はここで終わり)

画面: <input type=file> / ドロップ ──▶ JSON.parse ──▶ valuesAsJson ──▶ アクティブなセル
```

| マクロ | 内容 |
| --- | --- |
| `JSON取り込み画面を開く` | 画面をかぶせます。すでにあれば作り直します |
| `JSON取り込み画面を閉じる` | 画面を外します。画面右上の × でも閉じられます |

### 画面でできること

| 項目 | 内容 |
| --- | --- |
| 置き先 | アクティブなセルを表示します。Excel で選択を変えると、画面の表示も変わります (`workbook.onSelectionChanged`。使えないときは 1.5 秒ごとに読む) |
| ファイル | ドロップか、クリックしたときのファイル選択で選びます。複数選べます。選んだ時点で読み、形 (配列なら件数、オブジェクトならキーの数) を表示します |
| 置き方「ファイルごとに 1 セル」 | `Demo_JsonToEntity.bas` と同じです。ファイル名の Entity にまとめて置き、2 つ目のファイルからは下のセルへ置きます |
| 置き方「配列を、1 件 1 行に展開」 | Power Query でテーブルにするときのように、1 件ずつ下のセルへ並べます。一番外側が配列ならその配列を、オブジェクトなら中のレコード (オブジェクト) の配列で一番長いもの (`{"data": [...]}` の `data` など) を展開します。展開する配列がないファイルは、1 セルに置きます |
| 深さの確認 | 置いたときの深さが上限 (JSON の深さで 120) を超えるファイルは、「入れ子が深すぎて置けません」と表示して、置く対象から外します |
| 上書きの確認 | 置き先に中身のあるセルがあれば、ボタンが赤くなり、もう一度押すまで書きません |
| 結果 | ファイルごとに、置いた行数・Entity とリストの数・置き換えた件数を表示します |

置き換えの決まり (空の配列、空のキーなど) は、`Demo_JsonToEntity.bas` と同じです。

### 使う前に

`Demo_JsonToEntity.bas` と同じです (`ConnectCodeEditor` の引数 `UseWeb`・定数 `OpenDesktopExcelDebugPort` と、コードエディターを開いておくこと)。

### 確かめたこと (デスクトップ版、2026/12/09 時点)

下の表の試験では、ファイルの選択を CDP の `DOM.setFileInputFiles` で代わりに行いました。手で操作した場合も、クリックで出るファイル選択のダイアログと、エクスプローラーからのドロップの両方で、ファイルを選んで置けました。

| 試したこと | 結果 |
| --- | --- |
| VBA から開く・閉じる | 開けた。VBA が切断したあとも画面は動き、`JSON取り込み画面を閉じる` で外れた |
| 4 ファイル (file.json、`{"data": [...]}` 形の 77KB の JSON、深さ 121 の JSON、空のファイル) を選ぶ | 深いファイルは「入れ子が深すぎて置けません」、空のファイルは「JSON として読めません」と表示され、残りの 2 つが置く対象になった |
| 「ファイルごとに 1 セル」で置く | 2 セルに置けた |
| 同じ場所でもう一度押す | 「中身のあるセルが 2 個あります」と止まり、もう一度押すと上書きした |
| 「配列を、1 件 1 行に展開」で置く | file.json は 1 セル、77KB の JSON は `data` の 109 件が 1 件 1 行で、合わせて 110 行に置けた |
| Excel で選択を変える | 画面の置き先も変わった |
| × で閉じる | 画面と選択の変更イベントが外れた |

試していないこと:

- Web 版
- とても大きいファイル。画面の中で読むので、VBA の上限 (約 8,900 万字) はかかりませんが、Excel への書き込みは 1 回にまとめて行います

***

## Script Lab から使う ([ScriptLab/JsonToEntity.yaml](ScriptLab/JsonToEntity.yaml))

VBA と CDP を使わずに、アドインの [Script Lab](https://learn.microsoft.com/office/dev/add-ins/overview/explore-with-script-lab) の中に、`Demo_JsonImportPane.bas` と同じ取り込み画面を開けます。

1. Script Lab の作業ウィンドウで、左上の **≡** (Main Menu) から **Import** を選びます。
2. `ScriptLab/JsonToEntity.yaml` の中身をすべてコピーして貼り、**Import** を押します。
3. 「Would you like to trust this snippet?」と出たら、中身を確かめてから **Trust** を押します。
4. **▷** (Run) で実行すると、作業ウィンドウに取り込み画面が開きます。× で閉じたあとは、「取り込み画面を開く」で開き直せます。

- 画面と置き換えの決まりは、`Demo_JsonImportPane.bas` の JavaScript と同じです。置き換えの設定 (空の配列の代わりの文字など) は、スクリプトの先頭の定数で変えられます。
- `Demo_JsonImportPane.bas` の JavaScript は型を書いていないので、スニペットでは、Script Lab の型チェックに通るように型の書き方だけ足しています (`(window as any)` など)。動きは同じです。
- `valuesAsJson` は正式版の Office.js (ExcelApi 1.16 から) にもありますが、ほかのスニペットとそろえて、Libraries は beta 版にしてあります。
- 確かめたこと (デスクトップ版 16.0.20802、2026/12/09): Import して Trust し、500KB の JSON (sample-500KB.json) を選んで、アクティブなセルに 1 セル (Entity 1,621 個・リスト 541 個) で置けました (0.1 秒)。

***

## 純 VBA でできること

Office.js を使わずに、VBA の Excel オブジェクトだけで Entity とリストを扱えるかを試しました (デスクトップ版、2026/12/09 時点)。

### 読む

| 方法 | Entity のセル | リストのセル |
| --- | --- | --- |
| `Range.Value` / `Value2` | エラー値 `#VALUE!` (`CVErr(2015)`) | `Empty` |
| `Range.Text` | セルに出る名前 (`text`) | 要素をカンマでつないだ文字 |
| `Range.Formula2` | 数式で作ったセルは数式、値のセルは名前 | 同左 |
| `Range.Value(xlRangeValueXMLSpreadsheet)` | `#VALUE!` のエラーとしか出ない | (試していない) |
| `Range.HasRichDataType` | `True` | `True` |
| `Worksheet.Evaluate("S11.Name")` | **フィールドの値を読める。** 32,767 字の文字列もそのまま返る | |
| `Worksheet.Evaluate("S20.list")` | フィールドがリストなら、VBA の配列で返る。リストの中のリストは、配列の要素が配列になる | |

- `Range.Value` では、Entity もリストも中身を読めません。
- フィールドの値は、ENTITY 関数と一緒に入ったドット付きの参照 (`セル.フィールド名`) を `Evaluate` に渡すと読めます。数式と同じ書き方なので、Office.js で書いたセルや、JSON から置いたセル (`O20.name` など) も読めます。
- ただし、リストのセルそのもの (`Evaluate("B17")`) は `Empty` でした。リストとして読めたのは、Entity のフィールドとして参照したときだけです。
- フィールドの名前の一覧を返す `.GetFieldNames()` などは、試していません。

### 書く

| 方法 | 結果 |
| --- | --- |
| `Range.Formula2 = "=ENTITY(...)"` | 数式として Entity を作れる |
| ENTITY 関数のセルをコピーして、`PasteSpecial xlPasteValues` | **数式ではなく値そのものとして残る。** 入れ子のリストも、合計 65,534 字の Entity もそのまま |
| `Range.Value = 別のセル.Value` | `#VALUE!` のエラー値になり、中身は消える |

ENTITY 関数で作るときの上限は、次のとおりです。

| 上限 | 結果 |
| --- | --- |
| フィールドの値1つ | 32,767 字まで。`REPT("x",32768)` を渡すと、セル全体が `#VALUE!` になる |
| Entity 全体 | 32,767 字に縛られない。32,767 字の値を2つ持つ Entity (合計 65,534 字) を作れて、値の貼り付けでも残った |
| 数式の長さ | 8,192 字まで。長い文字列をそのまま数式に書くと、VBA の側で実行時エラー 7「メモリが不足しています」になる。長い値は `REPT` やセル参照で渡す |

- ENTITY 関数にリストを渡すときは、`{1;2;3}` と書くと3行×1列のリストになります。`{{1;2;3}}` と書くと、リストの中にリストが入ります。
- 値の貼り付けは、クリップボードを使います。
- 参考: `Range.Value` に 40,000 字の文字列を入れると、エラーにならず 32,767 字で切られました。

### まとめ

純 VBA でも、ENTITY 関数の数式を組み立てて、値の貼り付けで値そのものにすれば、Entity とリストを置けます。読むほうは、フィールド名が分かっていれば `Evaluate` で読めます。

ただし、JSON をそのまま置く用途には向きません。数式は 8,192 字までなので、大きい JSON を数式に組み立てるのは難しく、フィールド名を知らないと中身をたどれません。JSON を入れ子のまま置くなら、Office.js の `valuesAsJson` のほうが確実です。

***

## xlsx の中身

Entity やリストを入れたブック (xlsx) を展開して、ファイルの中でどう保存されているかを調べました (デスクトップ版で保存したブック、2026/12/09 時点)。

### セル

```xml
<c r="S12" t="e" vm="39"><v>#VALUE!</v></c>
<c r="S11" t="e" vm="39"><f>_xlfn.ENTITY("v","Name","abc","list",_xlfn._ARRAY(_xlfn._ARRAYROW({1;2;3})))</f><v>#VALUE!</v></c>
<c r="B17" t="e" cm="1" vm="49"><f t="array" ref="B17">_xlfn._ARRAY(_xlfn._ARRAYROW(B2:B13))</f><v>#VALUE!</v></c>
```

- セル自体には、エラー値 `#VALUE!` (`t="e"`) と、値の番号 `vm` しかありません。中身は別のファイルにあります。VBA の `Range.Value` が `#VALUE!` を返すのは、このためだと考えられます。
- 数式で作ったセルは `<f>` も持ちます。数式バーの `={B2:B13}` (List In Cell) は、ファイルの中では `_xlfn._ARRAY(_xlfn._ARRAYROW(B2:B13))` という関数の形で保存されます。

### 中身をたどる順番

```
セルの vm="39"
 → xl/metadata.xml の valueMetadata の 39 番目 (<rc t="2" v="…"/>。t は metadataTypes の番号で、2 番目が XLRICHVALUE)
 → 同じファイルの futureMetadata name="XLRICHVALUE" の v 番目 (<xlrd:rvb i="522"/>)
 → xl/richData/rdrichvalue.xml の 522 番目の <rv s="24">
 → xl/richData/rdrichvaluestructure.xml の 24 番目の <s t="_entity"> で、キーの名前と型が分かる
```

| ファイル (`xl/richData/`) | 中身 |
| --- | --- |
| `rdrichvalue.xml` | 値の本体。`<rv s="構造の番号">` の中に、キーの順で `<v>` が並ぶ |
| `rdrichvaluestructure.xml` | 構造 (キーの名前と型の並び)。キーの組み合わせが違う Entity ごとに、別の構造ができる |
| `rdarray.xml` | リストの中身。`<a r="行数" c="列数">` の中に `<v>` が並ぶ |
| `rdsupportingpropertybag*.xml` | カードの表示順、タイトルにするフィールド、カードに出すかどうか、などの付属情報 |
| `richStyles.xml` | 数値の書式 (`numberFormat`) |
| `rdRichValueTypes.xml` | 予約キー (`_Display` など) の扱い |

キーの型 (`<k n="名前" t="型">`) は、次のとおりでした。

| `t` | 中身 |
| --- | --- |
| (なし) | 数値 |
| `s` | 文字列。32,767 字の文字列も、`sharedStrings.xml` ではなく `rdrichvalue.xml` の中に直接入る |
| `b` | 真偽値 |
| `i` | 整数 (Power Query の整数など) |
| `r` | 別のリッチ値 (Entity の中の Entity、リスト、書式付きの数値など) の番号 |
| `a` | `rdarray.xml` のリストの番号 (リストの中のリスト) |
| `spb` | 付属情報の番号 |

### リッチ値の種類

| 構造の `t` | Office.js の `type` | 中身 |
| --- | --- | --- |
| `_entity` | `Entity` | `_DisplayString` (= `text`) と、各フィールド。ENTITY 関数で作ったものは、カードの表示順などの `_Display` も持つ |
| `_array` | `Array` | キー `array` が `rdarray.xml` を指す |
| `_formattednumber` | 書式付きの数値 | 値は `<fb>` に入り、書式は `_Format` から `richStyles.xml` を指す |
| `_nil` | `Empty` (JSON の `null`) | `Unused` というキーだけ |
| `_linkedentity` → `_linkedentitycore` | `LinkedEntity` (株価) | 株価・説明文などのデータが、保存した時点の値でファイルに入っている |
| `_imageurl` | `WebImage` | 画像の URL など |

### 分かったこと

- **同じ値は1つにまとめて保存されます。** 同じ値を持つセルは、同じ `vm` を指していました。S11 (ENTITY 関数) と S12 (それを値で貼り付け)、同じ JSON を置いた Q2 と S2 です。Entity の中の値も同じで、S6 の `["French"]` と S5 の `languages(1件)` は、同じリッチ値を指していました。
- **リストの中のリストは、`rdarray.xml` の中で `t="a"` として、別のリストを直接指します。** リッチ値をはさみません。
- **Power Query のデータ型は、ファイルの中でも `"[Record]"` / `"[List]"` という文字です。** 表示だけでなく、保存されたデータからも中身が消えています。
- **キーの頭の文字が ASCII の記号か空白だと、前に「`」が付いて保存されます。** `_a` → `` `_a ``、`(e` → `` `(e ``、`` `d `` → ``` ``d ``` です。数字・英字・日本語・全角文字・絵文字で始まるキーと、途中の記号 (`x_y`) には付きません。`_` `%` `^` で始まる Excel の予約キー (`_DisplayString`、`%EntityId` など) とぶつからないようにするためだと考えられます (推測です)。Office.js で読むと、「`」は外れて元のキーに戻ります。
- キーの並びは、書いた順ではなく名前順です。`-` を飛ばして並べるなど、Excel の文字列の比べ方で並んでいました。

***

## Power Query との違い

Power Query の `Json.Document` も、読み込みの段階では入れ子を持っています。ただ、データ型としてシートに出すと、入れ子のレコードは `"[Record]"`、リストは `"[List]"` という文字になり、中身が消えます (2026/12/09 時点)。

Excel のセルには、すでに入れ子の値 (Entity の中の Entity やリスト) を入れる受け皿があります。Office.js で書けば、同じ JSON を入れ子のまま置けます。Power Query の出力がこの受け皿に合わせて変われば、Power Query だけで同じことができるようになるはずです。

***

## ほかの機能とのつながり

- **CDP で取ったデータ**: ブラウザーから取った JSON を、1行1セルの Entity として置けます。セルには名前だけが出て、カードを開くと全部の項目を見られます。
- **キャンバス (`workbook.dashboards`)**: セルの中の表やレコードは、`valuesAsJson` で読めば JSON のまま受け取れます。キャンバスのデータ連携 (`getDataBindingValue`) が Entity やリストをどの形で渡すかは、まだ確かめていません。[DashboardClass](../DashboardClass/ReadMe.md) を参照してください。
