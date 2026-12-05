---
description: Copilot で作る Excel のインタラクティブ キャンバスを、VBA から CDP と Office.js の非公開 API（workbook.dashboards）経由で作り、書き換え、消す仕組みを解説します。キャンバスの中でできること・できないこと、シートへの書き込みを VBA で橋渡しする方法、React をシートから読み込んで動かす方法と、Ruffle で Flash を動かす方法も扱います。
---

# インタラクティブ キャンバス

<PromoMovie src="/promo/ReiwaIE_InteractiveCanvas.html" title="令和のIE ExcelVBAの限界突破 #2 ― インタラクティブ キャンバス" />

2026年の秋から、Excel の Copilot に「インタラクティブ キャンバス」が段階的に加わり始めました。ブックのデータをもとに、Copilot がダッシュボードのような画面をシート1枚まるごと使って作ってくれる機能です。データが変われば、表示も追従します。

紹介記事を読むと、どれも次の前提で書かれています。

* 作るのも変えるのも、Copilot に頼む

* 中身を直接は編集できない

中身はただの HTML / CSS / JavaScript なのに、自分では書けないわけです。

[Officeスクリプト](/breakthrough/office-scripts) で、VBA からコードエディターの Office.js を借りられるようになりました。この Office.js を探ってみると、キャンバスを扱うための API が、ドキュメントに載らないまま入っていました。

このページでは、VBA からキャンバスを作り、書き換え、消し、さらにキャンバスからの入力をシートに書き込むところまでを扱います。最後に、キャンバスに入っていない React をシートから読み込んで、カンバンを動かします。同じやり方で、Flash のゲームも動かします。

## 作ってみたもの

同じ仕組みで、次のキャンバスを VBA から作りました。どれも、デスクトップ版の Excel で動くことを確かめています。

| キャンバス    | 中身                                              |
| -------- | ----------------------------------------------- |
| 時計と演出    | デジタル時計・アナログ時計と、マウスの動きに合わせて飛ぶ粒。Canvas 2D で約60fps |
| 時計と変更履歴  | 表のセルが書き換わるたびに、前回と比べて変わったセルを履歴に積む                |
| アンケート    | 回答フォームと集計。回答はシートのテーブルに保存される                     |
| 通信テスト    | 外部の画像・スクリプト・fetch などが止められる様子を見る                 |
| ファイル取り込み | ボタンからファイルを選び、CSV は表に、画像はそのまま表示する                |
| ピアノ      | 2オクターブの鍵盤。音は Web Audio でその場で合成する                |
| Reactカンバン | React で作ったカンバン。カードをドラッグすると、シートのタスク表に書き戻される |
| Flash    | Flash Player のエミュレーター Ruffle で、SWF のゲームを動かす。Ruffle と SWF はシートの表に置く |

## キャンバスの正体

### ブックの中では「グラフシート」

キャンバスは、ブックの中ではグラフシートの一種として保存されます。xlsx を展開すると、`xl/charts/chartEx○○.xml` の `<cx:artifact type="html">` に、XML エスケープされた HTML がそのまま入っています。データ連携の設定もここにあります。

ところが、VBA からはほとんど見えません。

| 試したこと                                   | 結果                                          |
| --------------------------------------- | ------------------------------------------- |
| `Sheets.Count` / `Charts.Count`         | キャンバスは数に入らない                                |
| `Sheets("キャンバス名")` / `Charts("キャンバス名")` | 実行時エラー 9                                    |
| VBE に見えるコンポーネント（グラフ3 など）の `.Name`       | 実行時エラー 1004。プロパティウィンドウも空                    |
| キャンバスを表示中の `ActiveSheet`                | `Nothing`。ActiveSheet を前提にしたマクロはエラー 91 で止まる |

作成・書き換え・表示の切り替え・削除は、Office.js からしかできません。

### 実行時は、入れ子の iframe

キャンバスを表示すると、Excel の WebView2 の中に、次のような入れ子のページができます。

```mermaid
flowchart TD
    A["excel.html<br/>（タイトル「キャンバス」）"] --> B["loop.usercontent.microsoft/<br/>sandbox: allow-scripts allow-same-origin"]
    B --> C["loop.usercontent.microsoft/?preview=true<br/>sandbox: allow-scripts、origin は null"]
    C --> D["キャンバスの HTML"]
```

一番内側の iframe で、キャンバスの HTML が動きます。origin のない sandbox なので、ブラウザー本来の保存領域や通信は使えません（後で詳しく書きます）。

iframe の高さは、中身の高さ（`scrollHeight`）に合わせて伸び縮みします。全部の要素を `position:fixed` にすると高さ 0 と判定されて、真っ白になります。高さのある入れ物を普通に置き、その中に `absolute` で配置してください。

## workbook.dashboards

Office.js の beta 版に、キャンバスを扱う API が入っています。名前は「dashboards」です。公式のドキュメントにも、型定義（`@types/office-js-preview`）にも載っていません。

| オブジェクト                | 主なメンバー                                                                           |
| --------------------- | -------------------------------------------------------------------------------- |
| `Workbook`            | `dashboards`、`getActiveDashboardOrNullObject()`                                  |
| `DashboardCollection` | `add(名前, 設定)`、`getItem(名前)`、`getItemOrNullObject(名前)`、`getItemAt()`、`getCount()` |
| `Dashboard`           | `name`、`properties`、`updateProperties(設定)`、`activate()`、`delete()`               |

設定（properties）は、次の形です。`contentType` には `Html` のほか、`JavaScript` / `Jsx` / `JsxWithTailwinds` もあります。ただし、Excel で表示できるのは `Html` だけでした（詳しくは「[同梱ライブラリと React](#同梱ライブラリと-react)」で書きます）。

```js
{
    contentType: "Html",
    content: "<!DOCTYPE html>…",
    dataBindings: [{ name: "sales", address: "売上データ!A1:G289" }]
}
```

同じ名前があれば書き換え、なければ作る処理は、次のように書けます。

```js
await Excel.run(async (context) => {
    const ds = context.workbook.dashboards;
    let d = ds.getItemOrNullObject(name);
    await context.sync();
    if (d.isNullObject) {
        d = ds.add(name, props);
    } else {
        d.updateProperties(props);
    }
    d.activate();
    await context.sync();
});
```

### 呼べる場所

beta 版の Office.js を読み込んでいるページなら、どこからでも呼べました。

| 場所                   | 読み込んでいる Office.js                                     |
| -------------------- | ----------------------------------------------------- |
| デスクトップ版の Copilot パネル | `appsforoffice…/lib/beta/hosted/excel.js`             |
| デスクトップ版のコードエディター     | `officeapis…/lib/beta/hosted/excel.js`                |
| デスクトップ版の Excel Labs  | `appsforoffice…/lib/beta/hosted/excel-win32-16.01.js` |
| Web 版のコードエディター       | `excel-web-16.00.js`                                  |

読み込んでいる版は、場所ごとに少しずつ違います。たとえば `Dashboard` の `id` は、Copilot パネルの Office.js にしかありませんでした。そのため、キャンバスは名前で指定するのが無難です。

なお、`'dashboards' in Excel.Workbook.prototype` は `false` になることがあります。Workbook のプロパティが、使われたときに定義される作りのためです。直接 `context.workbook.dashboards` を呼べば動きます。

### 気を付けること

* `updateProperties` は、設定を丸ごと置き換えます。`content` と `contentType` だけを渡すと、データ連携が空になり、知らないうちに外れます。書き換えるときは、毎回 `dataBindings` も一緒に渡してください

* キャンバスを表示している間は、`tables.add` が「内部エラー」で失敗します。シートの削除も「現在の選択内容は、この操作に使用できません。」で失敗します。先に普通のシートを `activate` してから行います。`worksheets.add`、セルへの書き込み、`rows.add`、キャンバス自体の `delete` は、キャンバスの表示中でも通りました

* デスクトップ版では、キャンバスを作るたびにページが増えて、メモリーを使います。テストで作ったキャンバスは、こまめに消してください

## データ連携

キャンバスの設定の `dataBindings` に、名前（キー）と範囲を書くと、キャンバスの中からその範囲を読めます。範囲には、`"シート名!A1:F13"` のようなアドレスのほか、テーブル名も書けます。テーブル名のときは、見出しを除いたデータの行だけが届き、行が増えても追従します。

キャンバスの HTML からは、次のものが使えます。

| 名前                               | 内容                                                                   |
| -------------------------------- | -------------------------------------------------------------------- |
| `window.getDataBindingValue(キー)` | 範囲の値を、2次元配列の JSON 文字列で返す Promise。値はすべて文字列で、日時はシリアル値（`"46357"` など）で届く |
| `window.getDataBindingKeys()`    | キーの一覧                                                                |
| `dataBindingKeyChanged` イベント     | 範囲が変わると `window` に届く。`event.detail` は `{ key }` だけ                   |

`dataBindingKeyChanged` は、セルを手で書き換えたときも、VBA や Office.js から書き換えたときも届きました。数式の再計算が終わってから届くので、数式のセルの変化も読み直した値に反映されています。

ただし、イベントが教えてくれるのは「変わった」ことだけです。どのセルが変わったかは分かりません。「時計と変更履歴」では、前回の値を持っておき、読み直した値と比べて、変わったセルを探しています。

## キャンバスからの書き込み

### 仕組みはあるが、まだ使えない

キャンバスの HTML には、書き込み用の `window.setDataBindingValue(キー, 操作)` もあります。Excel 側には、書き込みを受け付ける `dashboard-writeback.js` があり、次の4種類の操作を受け付ける作りです。

| 操作                                                           | 内容        |
| ------------------------------------------------------------ | --------- |
| `{ type: "addRecord", newValues: { 列名: 値 } }`                | 行の追加      |
| `{ type: "patchRecord", sequenceId: 行番号, newValues: { … } }` | 行の更新      |
| `{ type: "removeRecord", sequenceId: 行番号 }`                  | 行の削除      |
| `{ type: "setBoundCell", newValues: 値 }`                     | 1セルへの書き込み |

書き込むには、読み込んだデータに付いてくる版情報（`sourceVersion` / `sourceVersionLifetime`）を添える決まりです。ところが、2026年12月3日の時点では、デスクトップ版も Web 版も、Excel がこの版情報を返してきません。そのため、書き込みは事前のチェックで止まり、`setDataBindingValue` は `false` を返します。

仕組みはできているのに、有効になっていない状態です。

### VBA で橋渡しする

そこで、書き込みは VBA が肩代わりします。

```mermaid
flowchart LR
    U["回答する"] --> C["キャンバス<br/>送信待ちの箱"]
    C -->|"window.__dashNotify(行)<br/>（CDP の Runtime.addBinding）"| V["VBA<br/>SafeTimer で 50ms ごとに受け取る"]
    V -->|"rows.add<br/>（Office.js）"| T["テーブル"]
    T -->|"dataBindingKeyChanged"| C
```

1. キャンバスの「回答する」を押すと、まず `setDataBindingValue` の `addRecord` を試します。`false` なら、回答を送信待ちの箱に積みます
2. 橋渡しの VBA は、あらかじめキャンバスの iframe に、CDP の `Runtime.addBinding` で `window.__dashNotify` という関数を足しておきます。キャンバスは、箱に積んだらすぐ、この関数で行を VBA に渡します。関数がまだ無いときは箱に残し、1秒ごとに渡し直します
3. 関数が呼ばれると、VBA に `Runtime.bindingCalled` のイベントが届きます。VBA は SafeTimer（Windows の `SetTimer` で VBA を定期的に呼ぶライブラリ）で 50ms ごとにイベントを取り出し、受け取った行をコードエディターの Office.js で `rows.add` してテーブルに書き込みます
4. テーブルが変わると `dataBindingKeyChanged` が届き、キャンバスが読み直して集計を描き直します

最初は、VBA が `Application.OnTime` で1秒ごとにキャンバスの `window.__takeOutbox()` を呼び、行を拾いに行く方式でした。ただ、この方式は VBA から `getTab` でキャンバスの iframe を探す作りで、デスクトップ版では見つけられませんでした（「[キャンバスの iframe の見分け方](#キャンバスの-iframe-の見分け方)」で書きます）。そこで、キャンバスの側から行を渡す方式に変えました。回答してからシートに行が増えるまでの遅れも、ほとんど無くなりました。

書き込みが正式に有効になれば、アンケートの HTML はそのまま直接の書き込みに切り替わります。先に `addRecord` を試す順にしてあるためです。

この方式には、次の制約があります。

* 橋渡しの VBA が動いている PC で、Excel を開いている間だけ書き込めます。ほかの人が Web 版で開いて回答しても、その人のキャンバスの箱に積まれるだけです

* 送信待ちの箱は、キャンバスのメモリーの中にあるだけです。VBA に渡す前にキャンバスが読み直されると、その分は消えます。VBA に渡した後の行は、テーブルに書き込めるまで VBA 側で持っています

* 橋渡しの動作中に、同じコードエディターへ別の接続をすると、橋渡しの接続が切れて止まります

## キャンバスの中でできること・できないこと

画面と入力は自由です。一方で、保存と通信は、すべてシートを経由しないとできません。

| できること      | 確かめた内容                                                               |
| ---------- | -------------------------------------------------------------------- |
| 描画とアニメーション | Canvas 2D で約60fps                                                    |
| マウス・キーボード  | フォームへの日本語入力も可                                                        |
| 音          | Web Audio で音を合成して鳴らせる（48,000 Hz）。最初のクリックまでは鳴らない                      |
| ファイルの読み込み  | `<input type="file">` のボタンを押すと、Excel が「開く」ダイアログを出す。選んだ CSV や画像を表示できる |
| 画像         | data URI と blob の画像なら表示できる                                           |

| できないこと                         | 理由                       | 代わりの手                                |
| ------------------------------ | ------------------------ | ------------------------------------ |
| 外部との通信（画像・fetch・WebSocket・後から足した script） | CSP                      | 画像は data URI で埋め込む。データは VBA がシートに入れる。ライブラリは同梱版を使うか、シートに置く |
| シートへの書き込み                      | 書き込み機能がまだ有効でない           | VBA の橋渡し                             |
| ドラッグ＆ドロップでのファイル受け取り            | Excel 本体が、そのファイルを開いてしまう  | ボタンからファイルを選ぶ                         |
| Web Worker                     | CSP（`worker-src 'none'`） | 重い計算は、メインスレッドで少しずつ処理する               |
| データの永続保存                       | 保存領域が、メモリー上の代用品          | テーブルに保存する（橋渡し）                       |
| フォームの送信（`<form>` の submit）       | CSP（`form-action 'none'`） | Enter キーやボタンのクリックを直接拾う                |
| PDF 出力・印刷・ファイルのダウンロード | sandbox に `allow-downloads` と `allow-modals` がない | VBA から CDP で PDF にする（[PDF で保存する](#pdf-で保存する)） |

### 通信を止めている CSP

キャンバスの HTML には、次の CSP が強制されています。Microsoft のサーバーが返すページの `<meta>` に書かれたもので、WebView2 の起動設定では変わりません。

```
default-src 'self'
img-src 'self' data: blob:
connect-src 'none'
script-src 'self' https://loop.usercontent.microsoft 'unsafe-inline' 'unsafe-eval'
style-src 'self' 'unsafe-inline'
font-src 'self'
worker-src 'none'
child-src 'none'
form-action 'none'
manifest-src 'none'
```

キャンバスの部品には、通信を代わりに行う `FETCH_REQUEST` という仕組みもあります。ただ、Excel がその設定（`allowFetch`）を渡していないので、`403`（Network access is disabled）が返ります。

CDP で割り込めば、理屈の上では CSP を外せます。しかし、それは Microsoft のセキュリティの仕組みを迂回することになるので、やりません。データは、シートを経由して入れます。

### 保存領域は代用品

キャンバスは origin のない sandbox で動くので、ブラウザー本来の保存領域は使えません。代わりに、Microsoft の実行環境が JavaScript の代用品を入れています。

| 保存領域                          | 書き込み                            | 別のシートに切り替えて戻る | キャンバスのページを読み直す |
| ----------------------------- | ------------------------------- | ------------- | -------------- |
| localStorage / sessionStorage | ○                               | ○ 残る          | ✕ 消える          |
| IndexedDB                     | ○（`transaction` のイベントなどが来ない簡易版） | ○ 残る          | ✕ 消える          |
| Cookie / Cache Storage        | ✕ SecurityError                 | -             | -              |

残しておきたいデータは、シートのテーブルに保存します。

## 同梱ライブラリと React

### JSX のキャンバスは作れない

`contentType` を `Jsx` や `JsxWithTailwinds` にすると、キャンバスは「問題が発生しました。」と出るだけで、iframe も作られません。Excel 側の `dashboard.js` が、`html`（`text/html`）以外を受け付けない作りになっているためです。`JavaScript` も同じでした。

キャンバスの裏で動く実行環境（`loop.usercontent.microsoft` の previewer）は、JSX 用に Babel、React、Recharts、lucide、Fluent UI、shadcn、framer-motion などを抱えています。ですが、Excel は HTML でしか呼ばないので、この JSX 用の部品は使われません。HTML の中に `<script type="text/babel">` と書いても、動きませんでした。

### CDN の script タグは同梱版に差し替わる

外部との通信は CSP で止められますが、例外があります。HTML に直接書いた `<script src="CDN の URL">` のうち、有名なライブラリは、実行環境が抱えている同梱版に差し替えられて動きます。通信は起きません。

| 項目          | 内容                                                                                                 |
| ----------- | -------------------------------------------------------------------------------------------------- |
| 対象の CDN     | cdnjs、jsDelivr、unpkg、esm.sh、Skypack、JSPM、`cdn.tailwindcss.com`                                     |
| 動いたライブラリ    | Chart.js、D3、Tailwind（`cdn.tailwindcss.com` の Play CDN）、Tone.js、Mermaid 11、three.js r128、KaTeX、qrcodejs、JSZip |
| 差し替えられないもの | React の UMD 版など、同梱されていないもの                                                                        |
| 動かない書き方     | JavaScript で後から足した `<script>`、動的な `import()`                                                     |

「通信テスト」で CDN が止められたのは、script を JavaScript で後から足していたためです。最初から HTML に書いておけば、同梱されているライブラリは使えます。

同梱版の Tailwind には、クセがありました。`<body>` と `#root` に付けたクラスは効きません。クラスは中の `div` に付け、描画先の要素も `root` 以外の id にしてください。

### React をシートから読み込む

React は同梱版がないので、CDN からは読み込めません。ただ、CSP は `'unsafe-eval'` を許しています。そこで、ライブラリの中身をシートのテーブルに置き、データ連携で読んで eval することにしました。

置き方は、このツールの `ShLibrary01_JS` と同じです。

* 列は `ToolName`（ライブラリの名前）と `JavaScriptStr`（中身）の2つ
* 1セルに入るのは 32,767 文字までなので、32,766 文字ずつに分けて1行ずつ入れる
* 中身の先頭に `'` を付けて入れる。`=` で始まる部分があっても、数式にならない（`'` は値には含まれない）

| ToolName  | 文字数     | 行数 |
| --------- | ------- | -- |
| react     | 10,751  | 1  |
| react-dom | 131,835 | 5  |
| htm       | 1,364   | 1  |
| dnd       | 102,981 | 4  |

キャンバスの側では、このテーブルをデータ連携でつなぎ、行を `ToolName` ごとにつなげてから eval します。

```js
var rows = JSON.parse(await window.getDataBindingValue('libs'));
var lib = {};
rows.forEach(function (r) { lib[r[0]] = (lib[r[0]] || '') + r[1]; });
['react', 'react-dom', 'htm'].forEach(function (n) { (0, eval)(lib[n]); });
```

`(0, eval)` は、グローバルで評価するための書き方です。これで `window.React` と `window.ReactDOM` ができます。読み込みから eval までは、35〜88 ms でした。

JSX は使えないので、代わりに [htm](https://github.com/developit/htm) で書きます。タグ付きテンプレートで、JSX に近い書き方ができる小さなライブラリです。

```js
var html = htm.bind(React.createElement);
function Kpi(p) {
    return html`<div class="rounded-2xl p-4">${p.label}: ${p.value}</div>`;
}
```

ライブラリ表はブックに保存されるので、一度置けば、ブックを開いた先でもそのまま読み込めます。キャンバスが外へ通信できなくても、ブックそのものがライブラリの置き場になります。

### React 用の部品を使う（カンバン）

素の JavaScript でも作れる画面だと、React を使う意味が見えません。そこで、React 用にしかない部品を使って、カンバンを作りました。ドラッグ＆ドロップには、[@hello-pangea/dnd](https://github.com/hello-pangea/dnd) を使っています。

この部品の UMD 版は、`use-sync-external-store` という別のパッケージが、グローバルの `shim` にある前提で作られています。React 18 には同じ働きの関数があるので、1行で渡せば動きました。

```js
window.shim = { useSyncExternalStore: React.useSyncExternalStore };
(0, eval)(lib['dnd']);
```

カンバンの1枚のカードは、タスク表（ID・タスク・担当・状態・優先度・並び）の1行です。

* カードをドラッグして、列（状態）と並びを変えられる
* 「進行中」は WIP 上限を 3 にしてあり、超えると件数が赤くなる
* 担当で絞り込むと、ほかの人のカードが薄くなる
* 入力欄で Enter を押すと、「未着手」にカードが増える
* 「元に戻す」（Ctrl+Z）で、自分の操作を戻せる

状態は、カード・操作の履歴・絞り込み・入力中の文字・前回読んだシートの5つあり、互いに絡んでいます。それでも、画面を書き換える処理は書いていません。状態が変われば、React が画面を合わせます。

シートとのやり取りでは、次の3つを決めています。

* シートのセルを直接書き換えると、カードが動く。ただし、手元でまだシートに書いていない変更は残す。前回読んだシートと今回のシートを比べて、シート側で変わったものだけを取り込むため
* 「元に戻す」は、直前の操作で変わったカードだけを戻す。画面を丸ごと前の状態に戻すと、その間にシート側で変わった分まで巻き戻るため
* シートにまだ書いていないカードには「未反映」の札を付ける。札の有無は、手元のカードとシートとの差分で決まる

### キャンバスならではのつまずき

| 起きたこと                        | 原因                                                              | 直し方                          |
| ---------------------------- | --------------------------------------------------------------- | ---------------------------- |
| ドラッグしても、カードが元の位置に戻る          | カードが動くと中身の高さが変わり、iframe の大きさが変わる。そこで届く `resize` で、部品がドラッグを取り消す | ボードの高さを固定し、列の中だけスクロールさせる      |
| Enter を押しても、タスクが追加されない        | CSP の `form-action 'none'` で、`<form>` の送信が動かない                | 入力欄の `keydown` で Enter を直接拾う |
| 表の文字が暗くて読めない                  | 実行環境の CSS が、`td` の文字色を決めている                                     | `color: inherit` を明示する       |
| `<body>` と `#root` の Tailwind が効かない | 同梱版の Tailwind のクセ                                                | 中の `div` に付け、描画先の id を変える    |

### 書き戻しは ID で上書きする

カードを動かした結果も、アンケートと同じく VBA の橋渡しでシートに書きます。ただし、アンケートは行を足すだけでしたが、カンバンは既存の行を書き換えます。

* キャンバスの `window.__takeOutbox()` は、シートとの差分の行を返す。一度渡した行は、シートに反映されるまで、同じ内容ではもう渡さない
* 差分ができると、キャンバスはその行を `window.__dashNotify` で VBA に渡す。渡せなかったときは、渡した記録を消して、次の回にまとめて渡し直す
* VBA は、受け取った行の1列目を ID として、タスク表の同じ ID の行を上書きする。無ければ末尾に足す

同じ行を2回書いても結果は変わらないので､橋渡しが途中で止まっても､次の回でそのまま追いつけます｡

## VBA から使う

ここまでの仕組みを、VBA のモジュールにまとめました。`ex-OfficeJs` ブランチの `Extensions/MainUnit/CDP/OfficeScriptViaVBA/DashboardClass` にあります。使い方の詳細は、同じフォルダの `ReadMe.md` に書いています。

| モジュール                                    | 中身                                                                  |
| ---------------------------------------- | ------------------------------------------------------------------- |
| `ExcelDashboardCollection.cls`           | `workbook.dashboards` を、Office.js と同じ名前・同じ引数で呼べるようにしたクラス（`Worksheets` に相当） |
| `ExcelDashboard.cls`                     | キャンバス1つを操作するクラス（`Worksheet` に相当）                                    |
| `Demo_WebView2Sheet.bas`                 | キャンバスを作る・一覧を出す・前面に出す・書き換える・消すデモと、HTML を書き出すデモ、PDF で保存するデモ |
| `WithSafeTimer/Demo_WebView2SheetAdvanced.bas` | アンケートとカンバンを作り、橋渡しを始めるデモ                                            |
| `WithSafeTimer/exCDP_DashCanvasBridge.cls`     | 橋渡しのクラス。同じフォルダの SafeTimer（[VBA-SafeTimer](https://github.com/cristianbuse/VBA-SafeTimer)）と一緒に使う |
| `WithRuffle/Demo_WebView2SheetFlash.bas`       | Ruffle と SWF を表に置き、キャンバス「Flash」を作るデモ（[Flash Player コーナー](#flash-player-コーナー)） |

キャンバスを1枚作るだけなら、次のように書けます。`ConnectCodeEditor` は、デモのモジュールにある、コードエディターへ接続する関数です。

```vb
Dim CodeEditor As CDPContext
Set CodeEditor = ConnectCodeEditor()          'Web 版は ConnectCodeEditor(True)

Dim Dashboards As New ExcelDashboardCollection
Dashboards.Init CodeEditor
Dashboards.Add "クロック", Html
```

データ連携を付けるときは、キーと範囲を `Dictionary` の配列で渡します。

```vb
Dim Bindings(0) As Dictionary: Set Bindings(0) = New Dictionary
Bindings(0).Add "name", "answers": Bindings(0).Add "address", "SurveyAnswers"
Dashboards.Add "アンケート", Html, Bindings
```

`Dashboards("アンケート").Activate` や `For Each Canvas In Dashboards` のように、`Worksheets` と同じ書き方もできます。

### ライブラリ表に置く

`Reactカンバンhtml挿入と橋渡し開始` は、ライブラリ表（シート・テーブルとも `LibraryJavaScript`）に react / react-dom / htm / dnd が無ければ、URL から取ってきて置きます。取ってくるのはコードエディターのページの `fetch` なので、VBA は大きな文字列を扱いません。

続けて、タスク表を用意し、カンバンを作って、橋渡しを始めます。橋渡しは、`StartBridge` の `UpsertById` を `True` にして、ID で上書きする方式で動かしています。

```vb
Dim Bridge As New exCDP_DashCanvasBridge     '実際はモジュールレベル変数で持つ(止めるまで動き続けるため)
Bridge.Init CodeEditor
Bridge.StartBridge "kanban", "タスク", UpsertById:=True
'…
Bridge.StopBridge
```

### キャンバスの iframe の見分け方

橋渡しでは、VBA から特定のキャンバスの iframe を見つける必要があります。ところが、キャンバスの iframe の URL（`https://loop.usercontent.microsoft/?preview=true`）はどれも同じです。名前でも URL でも見分けられません。

そこで、キャンバスの HTML の最初で、URL のハッシュに印を付けています。この印を付けても、データ連携や変更通知の動きは変わりませんでした。

```js
try { location.hash = "dash=survey"; } catch (e) { }
```

ただし、この印が CDP からどう見えるかは、デスクトップ版と Web 版で違いました。

| | デスクトップ版 | Web 版 |
| --- | --- | --- |
| キャンバスの HTML が動く iframe | 外側の iframe の中の子フレーム。CDP のターゲット一覧には出ない | 独立したターゲットとして出る。URL は `…?preview=true#dash=survey` |
| `getTab(Url:="#dash=survey", SearchTypeID:=kFrame)` | 見つからない | 見つかる |

iframe の入れ子も sandbox の属性も、両方で同じでした。違うのは、Chromium がこの sandbox の iframe を別のプロセス（別のターゲット）に分けるかどうかです。

そこで橋渡しでは、iframe のターゲットを1つずつ `Page.getFrameTree` で覗き、子フレームまで含めて `#dash=survey` の印があるものを探しています。見つけたターゲットに `Runtime.addBinding` で関数を足すと、デスクトップ版でも、子フレームのキャンバスからその関数を呼べました。橋渡しを通しで確かめたのは、デスクトップ版だけです。

### キャンバスの HTML を取り出す

`StartWebView2SheetDump` で、ブックにあるすべてのキャンバスをフォルダへ書き出せます。Copilot が作ったキャンバスも対象です。キャンバス1つにつき、HTML（`content`）と、データ連携の設定（`dataBindings`）の JSON の2つのファイルを書き出します。書き出した HTML を手で直して、`UpdateProperties` で戻すこともできます。

### PDF で保存する

キャンバスは、Excel の印刷でも出せません。Ctrl+P で印刷プレビューを開くと、キャンバスの位置に枠だけが出て、中に「このビジュアルは印刷できません。」と書かれています。Reddit の投稿（r/excel「Excel HTML + JavaScript canvas insiders」）の本文にも、PDF にしたくても直接は印刷できない、と書かれていました。

キャンバスの中からも、PDF は出せません。キャンバスの HTML が動く iframe の sandbox は `allow-scripts` だけで、ダウンロードとダイアログの許可がないからです。

| キャンバスの中で試したこと | 結果 | 足りない sandbox の許可 |
| --- | --- | --- |
| blob を `<a download>` で保存する | 何も保存されない | `allow-downloads` |
| `window.print()` | 無視される | `allow-modals` |

そこで、キャンバスの外から PDF にします。VBA から、キャンバスを表示している WebView2 のページ（タイトル「キャンバス」）に、CDP の `Page.printToPDF` を送ります。`Page.printToPDF` はページのターゲットでは使えますが、iframe のターゲットに送ると `-32601`（そのメソッドは無い）が返ります。

sandbox を外しているわけではありません。キャンバスの中の JavaScript は、相変わらず保存も印刷もできません。PDF にしているのは、外側にいる VBA です。

「キャンバス」のページは、読み込んだキャンバスごとに1つあり、URL もタイトルも同じです。そこで、次の順で目当てのページを選んでいます。

1. iframe のターゲットを `Page.getFrameTree` で覗き、`#dash=clock` の印があるものを探す（橋渡しと同じ方法）
2. 「キャンバス」のページごとに、中の iframe の `frameId` を `DOM.describeNode` で調べ、1 で見つけた iframe のターゲット ID と同じページを選ぶ

用紙はキャンバスの iframe の大きさ（CSS の px ÷ 96 ＝ インチ）に合わせた、余白0の1ページです。文字は画像にならず、文字のまま入ります。

```vb
Dim ErrMsg As String
ErrMsg = WebView2SheetToPdf("クロック", "clock", "C:\Temp\クロック.pdf")   'うまくいったら空文字。だめなら理由
```

`WebView2ワークシートをPDF出力` は、保存先をダイアログで聞いてから、この関数を呼ぶデモです。

* PDF になるのは、その瞬間の画面です。動きのある演出は1コマになります
* 印を付けていないキャンバス（Copilot が作ったものなど）は、「キャンバス」のページが1つだけのときに限り、印を空文字にして出力できます
* キャンバスのあるブックをアクティブにしてから実行します。別のブックがアクティブだと、Office.js が `InactiveWorkbook` で失敗します
* 確かめたのはデスクトップ版だけです

## Flash Player コーナー

React と同じやり方で、Flash のゲームも動かせました。

Flash Player は、2020年12月31日でサポートが終わりました。今のブラウザーでは、もう再生できません。そこで、オープンソースの Flash Player エミュレーター [Ruffle](https://ruffle.rs/) を使います。Ruffle は Rust で書かれていて、ブラウザーでは WebAssembly で動きます。

Ruffle の本体も SWF も、シートの表に置きます。キャンバスは外と通信できませんが、ブックを保存すれば、そのブックだけで動きます。

<video src="/img/breakthrough/CanvasFlash_WebDesktop.mp4" controls playsinline></video>

左が Web 版、右がデスクトップ版の Excel です。どちらも、同じブックの同じキャンバス「Flash」で、MOFUYA（mofuya.com）の「MOFUYA DEFENCE 首都防衛作戦」を動かしています。音も鳴ります。

冒頭の動画でも、クレジットのあとのおまけ（14分52秒から）で、小夜/SAYO がこのコーナーを紹介しています。

### ActiveX の時代との違い

Excel で Flash を動かすこと自体は、前にもできました。2000年代には、開発タブの「その他のコントロール」から ActiveX コントロール「Shockwave Flash Object」をシートに置いて、SWF を再生できました。ただ、動かしていたのは PC に入れた本物の Flash Player で、2011年には、Flash Player の脆弱性を突く SWF を Excel ファイルに埋め込んでメールで送る攻撃も確認されています。この方法は、Flash Player のサポート終了とともに使えなくなりました。

同じ「Excel で Flash」でも、このキャンバスでは、動かし方がまったく違います。

| | ActiveX の時代 | このキャンバス |
| --- | --- | --- |
| 再生するもの | PC に入れた Flash Player | Ruffle（WebAssembly） |
| 開く PC に必要なもの | Flash Player のインストール | なし（Ruffle も SWF もブックの中） |
| Web 版の Excel | 動かない（ActiveX を使えない） | 動く |
| 動く場所 | Excel の中で、PC の権限で動く | ブラウザーのサンドボックスの中。外とも通信しない |
| 今 | 再生できない（2021年1月12日から、Flash Player は Flash のコンテンツを再生しない） | 動く |

### 表に置いて、fetch を差し替える

```mermaid
flowchart LR
    T["表 FlashData<br/>Ruffle 本体・SWF・追加ファイル"] -->|"データ連携<br/>flash1〜flash6"| H["キャンバスの HTML"]
    R["Ruffle"] -->|"fetch"| H
    H -->|"セルの中身を返す"| R
```

* 表 `FlashData`（列は `Name` と `Data`）に、1セル 32,000 文字ずつ並べます。`ruffle.js` はテキストのまま、wasm と SWF は Base64 にします。合わせて約 650 行、約 2,100 万文字になります

* データ連携1つで運べる量には、上限があります。実測で、デスクトップ版は約 20MiB、Web 版は約 5MiB（JSON の文字数）でした。超えてもエラーにならず、デスクトップ版は待ったまま、Web 版は 30 秒後に `undefined` が返ります。そこで、表を約 400 万文字ごとの行範囲に分けて、キー `flash1`、`flash2`、… につなぎます。HTML は、全部のキーを読んでつなげます

* Ruffle は、本体の wasm と SWF を `fetch` で取りに行きます。キャンバスの HTML がこの `fetch` を差し替えて、セルから持ってきたバイト列を返します

CSP は外していません。Ruffle が取りに行く先を、キャンバスの中で表に向けているだけなので、通信は起きません。

### サイトロックと、後から読み込むファイル

昔の Flash ゲームには、自分の置き場所（URL）を確かめて、ほかのサイトでは動かないようにしているもの（サイトロック）があります。キャンバスの場所は `https://loop.usercontent.microsoft/…` なので、そのままでは止まります。そこで、SWF の場所を、表の `swf-url` に書いた元の URL に見せかけます。

SWF が、後から別のファイル（SWF・XML・画像など）を読み込むこともあります。読み込まれる側も、`file:元のファイル名` の行で表に置きます。相対パスは `swf-url` のフォルダーから解決し、読み込んだファイルの場所もその URL に見せかけます。サイトの作りどおりに保存したフォルダーなら、`file:Parameters/text.xml` のように、相対パスのまま丸ごと置けます。

表に無いファイルを読もうとすると、キャンバスの下のバーに、その名前が出ます。

![キャンバスの下のバーに「表に無いファイルを読もうとしています: file:Parameters/parameters.xml, file:Parameters/text.xml, file:Parameters/level.xml」と出ている](/img/breakthrough/CanvasFlash_missing.png)

失敗するとすぐ読み直す SWF もあるので、表に無いファイルに失敗を返すのは1回だけにしています。2回目からは返さずに待たせるので、SWF はそこで止まったように見えます。

### 日本語の表示

Ruffle に入っているフォントには、日本語がありません。そこで、端末のフォントで描く文字（デバイスフォント）は、ブラウザーのフォントで描かせます（`deviceFontRenderer: "canvas"`）。

ただ、そのままだと、Windows に無いフォント（Noto Sans）の代わりに、行の高さが大きいフォントが使われます。MOFUYA の脱出ゲームでは、メッセージ欄の文字がはみ出しました。

![MS ゴシックに差し替える前。メッセージ欄の2行目が、欄の下にはみ出して切れている](/img/breakthrough/CanvasFlash_overflow.png)

そこで、既定では MS ゴシックに差し替えています。

![MS ゴシックに差し替えたあと。メッセージ欄の文字が、欄の中に収まっている](/img/breakthrough/CanvasFlash_fixed.png)

キャンバスの下の「文字」ボタンで、フォントと大きさ（50〜150%）を変えられます。設定は、その PC に SWF ごとに保存されます。適用するとゲームは最初からになります。Ruffle は一度描いた文字を覚えているので、作り直さないと反映されないためです。

![「文字」ボタンで開いた設定欄。フォントに MS Mincho、大きさに 80% を選んでいる](/img/breakthrough/CanvasFlash_cfg.png)

文字コードにも違いがあります。Ruffle は Shift_JIS のテキストを読めません。そこで、テキストの追加ファイル（XML など）が UTF-8 でなければ、Shift_JIS とみなして UTF-8 に直してから渡します。

### マクロ

`ex-OfficeJs` ブランチの `DashboardClass/WithRuffle` に、デモのモジュール `Demo_WebView2SheetFlash.bas` を置いています。親フォルダーのラッパークラス2つ（`ExcelDashboardCollection.cls` / `ExcelDashboard.cls`）と一緒にインポートしてください。使い方の詳細は、同じフォルダの `readme.md` に書いています。

| マクロ                       | 内容                                                  |
| ------------------------- | --------------------------------------------------- |
| `Flash用Ruffle本体をシートに置く`   | Ruffle の zip を選び、`ruffle.js` と wasm を表に置く（最初の1回）   |
| `Flash用SWFをシートに置く`        | SWF と、`swf-url` に入れる元の URL を表に置く（SWF を替えるたび）       |
| `Flash用追加ファイルをシートに置く`     | SWF が後から読み込むファイルを、`file:名前` の行で置く                   |
| `Flash用追加フォルダーをシートに置く`   | フォルダーの中のファイルを、下のフォルダーも含めて `file:相対パス` の行で置く         |
| `Flashワークシート挿入`            | データ連携を組み直して、キャンバス「Flash」を作る                         |

Ruffle と SWF の両方がそろうと、上の4つのマクロは、最後にキャンバス「Flash」を自動で作り直します。用意するのは、Ruffle のウェブ版（selfhosted）の zip と、動かす SWF です。

### Flash で気を付けること

* 配布するときは、Ruffle のライセンス（MIT / Apache-2.0）の表記を同梱してください。SWF は、その権利者の許可を確認してください

* 音は、プレイヤーをクリックしてミュートを解除すると鳴ります

* 確かめたのは、Ruffle 0.9.0（2026年12月5日の nightly）です。デスクトップ版で、Ruffle の zip を表に置くところから再生までを確かめました。保存したブックを Web 版で開いても、同じように再生できました

## 仕組みから来る制約

* `workbook.dashboards` は、ドキュメントにも型定義にも載っていない beta の API です。Microsoft の都合で形が変わったり、Copilot 以外から呼べなくなったりする可能性があります。確かめたのは、2026年12月3日、デスクトップ版 16.0.20729.20000、Web 版 16.0.20730.42303 です

* デスクトップ版で読み込んだままにしておくキャンバスは、直近の3、4個まででした。それより古いキャンバスは捨てられ、CDP のターゲット一覧からも消えます。捨てられると、キャンバスのメモリーの中にしかないもの（変更履歴、送信待ちの箱、localStorage の代用品）も消えます

* 一度 CDP で書き込んだキャンバスは、ブックに保存されます。そのため、CDP なしで誰が開いても動きます。裏返すと、受け取ったブックのキャンバスでは、作った人の JavaScript が動くということです。とは言え、sandbox と CSP があるので、できることは限られます

## ZIP を書き換えるルート

キャンバスの HTML はブックの中の XML にあるので、xlsx を展開して `chartEx○○.xml` の HTML を差し替え、ZIP に固め直す方法でも中身を変えられます。実際に、差し替えた HTML で表示され、データ連携もそのまま動きました。修復のダイアログも出ません。

理屈の上では、純粋な VBA だけでできる方法です。ただし、ブックを閉じないと反映できないうえ、新しく作るには既存のキャンバスを入れ物として使う必要があります。CDP と Office.js なら、ブックを開いたまま作成も書き換えもできるので、このルートは採りませんでした。

ちなみに、この ZIP のルートで HTML を取り出したり書き換えたりした事例は、最初に検索したときには見つかりませんでした。キャンバスの紹介記事は、どれも「Copilot に頼んで作り、変更も Copilot への指示で行う」使い方です。HTML でできていることには触れていても、コードを直接編集する前提ではない、と書かれています。xlsx の chartEx を読み書きできるライブラリはありますが、対象はサンバーストやツリーマップなどの従来のグラフだけで、キャンバスの HTML（`cx:artifact`）は扱っていません。

その後、Reddit の r/excel の投稿「Excel HTML + JavaScript canvas insiders」のコメント欄で、このルートを試した人たちが見つかりました。投稿そのものは、Copilot でキャンバスを作ってみた感想です。コメント欄には、xlsx を ZIP として開いて AI に HTML を書き換えさせた人や、一度作ったキャンバスを、自分のシステムが出力するファイルに入れて動かした人がいます。後者は、シートが増えたときに備えて、XML の中のデータ連携の設定（バインディング）も AI に更新させていました。どちらも、XML の編集には AI を使っています。

それでも事例が少ない理由は、次のあたりだと思います（推測です）。

* 公式に「Copilot に頼んで作り直すもの」と案内されているので、中を開いてみる動機が薄い
* HTML は chartEx の XML の中に、XML エスケープされた1つの長い文字列として入っているので、展開しても HTML には見えにくい
* 機能が出てきたのが2026年の秋で、まだ段階的に展開している途中

| | ZIP のルート | CDP と Office.js |
| --- | --- | --- |
| HTML の取り出し | ○（XML エスケープを戻す手間がある） | ○ HTML のまま（Copilot が作ったキャンバスも） |
| 書き換え | ブックを閉じてから | 開いたまま、すぐ反映される |
| 新しく作る | 既存のキャンバスを入れ物に使う必要がある | ○ |
| 必要なもの | VBA だけ | VBA と CDP |

## これって要するに...!?

役割を分けると､こうなります｡

| 役割            | 担当                             |
| ------------- | ------------------------------ |
| データ・設定・セーブデータ | シートやテーブル                       |
| 画面・入力・音       | キャンバス（HTML / CSS / JavaScript） |
| ライブラリ         | 同梱版、または シートのテーブル（React や Ruffle など） |
| 書き込み          | 今は VBA の橋渡し                    |

書き込みが正式に有効になれば、ブック1つで配れる Web アプリになります。Web 版でも動くので、SharePoint に置けば、ブラウザーでそのまま使えます。

検索した範囲では、Copilot に作らせてみた記事と、ZIP のルートを試したコメントしか見つかりませんでした。VBA と組み合わせて、ブックを開いたままキャンバスを作ったり書き換えたりする、という記事は見当たりません。VBA から CDP で、Excel の中の WebView2 と Office.js に入る道があったから、たどり着けた場所です。

## 参考資料

### インタラクティブ キャンバス

* [Microsoft サポート：Copilot in Excel の組み込みスキル（可視化）](https://support.microsoft.com/ja-jp/excel/copilot/copilot-in-excel-built-in-skills#visualization)（Copilot にキャンバスを作ってもらう、公式の使い方）

* [Windows Latest の記事](https://www.windowslatest.com/2026/09/05/microsoft-is-adding-an-ai-powered-canvas-to-excel-that-turns-workbook-data-into-interactive-dashboards/)（2026年9月5日。キャンバスの追加を報じた記事）

* [ghacks の記事](https://www.ghacks.net/2026/10/04/microsoft-rolls-out-excel-canvas-a-copilot-report-view-that-refreshes-as-workbook-data-changes/)（2026年10月4日。ブックのデータが変わると表示も更新される、と紹介）

* [Neowin の記事](https://www.neowin.net/news/microsoft-is-turning-excel-spreadsheets-into-beautiful-interactive-canvases-with-copilot/)（Copilot でキャンバスを作る機能の紹介）

* [Excel University の記事](https://www.excel-university.com/excel-canvas-dynamic-dashboards-copilot/)（Copilot でダッシュボードを作る手順の解説）

* [Stringfest Analytics の記事](https://stringfestanalytics.com/excel-interactive-canvas-slick-dashboards-real-tradeoffs/)（キャンバスの利点と、トレードオフの解説）

* [ExceleInfo の記事](https://www.exceleinfo.com/canvas-interactivos-en-excel-para-crear-dashboards/)（スペイン語。キャンバスでは右クリックで要素をいじれず、リボンも使えなくなる、と紹介）

* [WindowsForum の記事](https://windowsforum.com/news/copilot-in-excel-interactive-canvas-ai-dashboards-animated-charts-and-audit-limits.451823/)（キャンバスの中身は HTML と JavaScript なので、中を確かめられる技術だ、という点にも触れている）

### xlsx の中身（chartEx）

* [office-kit/xlsx](https://github.com/office-kit/xlsx)（JavaScript で xlsx を読み書きするライブラリ。サンバーストやツリーマップなど、従来の cx: のグラフに対応）

* [XLSX.jl：Creating chartEx charts](https://juliadata.org/XLSX.jl/dev/charts/creatingChartEx/)（Julia のライブラリ。chartEx のグラフを読み書きできる）

* [Reddit r/excel：Excel HTML + JavaScript canvas insiders](https://www.reddit.com/r/excel/comments/1x8ovyl/excel_html_javascript_canvas_insiders/)（Copilot でキャンバスを作ってみた感想の投稿。コメント欄に、xlsx を ZIP として開いて HTML を書き換えた例と、作ったキャンバスをほかのファイルに入れて動かした例がある）

### React とライブラリ

* [React（cdnjs）](https://cdnjs.com/libraries/react)（UMD 版の `react.production.min.js`。react-dom も同じく cdnjs から）

* [htm](https://github.com/developit/htm)（タグ付きテンプレートで、JSX に近い書き方ができる小さなライブラリ）

* [@hello-pangea/dnd](https://github.com/hello-pangea/dnd)（React 用のドラッグ＆ドロップ部品。カンバンで使用）

### Flash

* [Ruffle](https://ruffle.rs/)（オープンソースの Flash Player エミュレーター。Rust と WebAssembly で動く。ライセンスは MIT / Apache 2.0）

* [Ruffle（GitHub）](https://github.com/ruffle-rs/ruffle)（ソースとリリース。ウェブ版（selfhosted）の zip も入手できる）

* [Adobe：Flash Player サポート終了情報](https://www.adobe.com/jp/products/flashplayer/end-of-life-alternative.html)（Flash のサポートは、2020年12月31日に終了）

* [Microsoft Security Response Center：Blocking exploit attempts of the recent Flash 0-day](https://www.microsoft.com/en-us/msrc/blog/2011/03/blocking-exploit-attempts-of-the-recent-flash-0-day)（2011年。Excel ファイルに埋め込んだ SWF で、Flash Player の脆弱性を突く攻撃）

### Office.js

* [Excel JavaScript API を使用した基本的なプログラミングの概念](https://learn.microsoft.com/ja-jp/office/dev/add-ins/excel/excel-add-ins-core-concepts)（`Excel.run`、`load`、`context.sync()`）

### この拡張

* [`ex-OfficeJs`](https://github.com/Eschamali/StarterWebScrapingKit/tree/ex-OfficeJs/Extensions/MainUnit/CDP/OfficeScriptViaVBA/DashboardClass) [ブランチ：`Extensions/MainUnit/CDP/OfficeScriptViaVBA/DashboardClass`](https://github.com/Eschamali/StarterWebScrapingKit/tree/ex-OfficeJs/Extensions/MainUnit/CDP/OfficeScriptViaVBA/DashboardClass)（キャンバス操作のクラス、デモ、橋渡し）

* [`ex-OfficeJs` ブランチ：`Extensions/MainUnit/CDP/OfficeScriptViaVBA/DashboardClass/WithRuffle`](https://github.com/Eschamali/StarterWebScrapingKit/tree/ex-OfficeJs/Extensions/MainUnit/CDP/OfficeScriptViaVBA/DashboardClass/WithRuffle)（Flash を動かすデモ）
