# DashbordClass

VBA から CDP 経由で、Excel のキャンバス (`workbook.dashboards`) を操作する Demo です。\
キャンバスは、ワークシートと同じ並びに置ける「html で描くシート」です。この Demo では **WebView2ワークシート** と呼んでいます。

キャンバスを操作する API は Office.js にしかないため、コード エディター (Officeスクリプト) のページの Office.js を CDP で呼び出します。\
呼び出し方は、`Worksheets` / `Worksheet` に近い書き方ができるラッパークラスにまとめました。

> \[!WARNING]
> **`workbook.dashboards`** **は、ドキュメントにも型定義にも載っていない beta の API です (2026/12/04 時点)。**\
> お使いの Excel にまだ無い場合や、Office 側の更新で名前や動きが変わる場合があります。

***

## ファイル構成

```
DashbordTest/
├── ReadMe.md
├── ExcelDashboardCollection.cls     ← workbook.dashboards のラッパー (Worksheets に相当)
├── ExcelDashboard.cls               ← キャンバス1つのラッパー (Worksheet に相当)
├── Demo_WebView2Sheet.bas           ← 一通りの API を触る Demo と、html の Dump
├── Demo_WebView2SheetConfig.bas     ← Excel の中の設定 (codeBlock.devOnly.* など) を CDP で変える Demo
├── Demo_WebView2SheetGeolocation.bas ← キャンバスで位置情報 (navigator.geolocation) を使う Demo
├── Demo_WebView2Shape.bas           ← おまけ：HTML の図形 (Content Block のアドイン図形) が載ったシートを差し込む Demo (ラッパーは使わない)
├── WithSafeTimer/                   ← 応用編：キャンバスからワークシートへ書き戻す (双方向)
│   ├── Demo_WebView2SheetAdvanced.bas
│   ├── exCDP_DashCanvasBridge.cls   ← 橋渡し役の拡張クラス
│   ├── SafeTimer.cls                ← ↓ VBA-SafeTimer (https://github.com/cristianbuse/VBA-SafeTimer)
│   ├── LibTimers.bas
│   └── TimerForm.frm / TimerForm.frx
├── WithRuffle/                      ← 応用編：Flash (SWF) をキャンバスで動かす
│   ├── readme.md                    ← 使い方・仕組み・注意
│   └── Demo_WebView2SheetFlash.bas
└── ScriptLab/
    └── Canvas.yaml                  ← Demo_WebView2Sheet の一部を Script Lab で行うスニペット (VBA・CDP は使わない)
```

まずは直下の3ファイルをインポートして、`Demo_WebView2Sheet.bas` から試してください。`WithSafeTimer/` は、直下の3ファイルが動いてからで構いません。

***

## 動作条件

| 項目                       | デスクトップ版 Excel                                                                                                 | Web 版 Excel                                       |
| ------------------------ | ------------------------------------------------------------------------------------------------------------- | ------------------------------------------------- |
| 接続先                      | コード エディターの WebView2 (ポート 9222)                                                                                | Excel を開いている Edge (DevToolsActivePort)            |
| 事前準備                     | `DebugModeCodeEditorInit` (`WithSafeTimer` の bas では `Dash_CodeEditorInit`) を実行して、デバッグポートを開けた状態でコード エディターを起動する | Edge のリモートデバッグを有効にし、Web 版 Excel でコード エディターを表示しておく |
| コード エディターの探し方            | タブの URL (`$$$$16#/edit`)                                                                                      | Excel ページ内の iframe (URL に `index.html#/edit`)     |
| `ConnectCodeEditor` の呼び方 | `ConnectCodeEditor` (既定)                                                                                      | `ConnectCodeEditor(True)`                         |

* `DebugModeCodeEditorInit` は、WebView2 を一度片付けてから起動し直します。**現状、初回は2回実行しないとうまくいかないようです。** 開いていた作業ウィンドウやキャンバスの表示も読み直されます。

* サンプルデータは、定数 `ConnectBookName` (既定は `WebView2OnWorkSheet.xlsx`) のブックに作ります。CDP で接続しているブックと同じものにしてください。

* 操作の対象は、**アクティブブックではなく、CDP で接続しているブック** です。

外部ドライバや追加のインストールは不要です｡

***

## 使い方

### 1. コード エディターに接続して、ラッパーに預ける

```vba
Dim CodeEditor As CDPContext
Set CodeEditor = ConnectCodeEditor            'Web 版は ConnectCodeEditor(True)
If CodeEditor Is Nothing Then Exit Sub

Dim Dashboards As New ExcelDashboardCollection
Dashboards.Init CodeEditor
```

### 2. キャンバスを作る・取る・操作する

```vba
'作る (名前, html)
Dashboards.Add "クロック", Html

'取る
Debug.Print Dashboards.GetCount
Dashboards("クロック").Activate                     'Worksheets("名前") と同じ書き方 (GetItem が既定メンバー)
Dashboards.GetItemAt(0).Activate                   '0 から数える

'無いかもしれない名前は OrNullObject で
With Dashboards.GetItemOrNullObject("クロック")
    If Not .IsNullObject Then .Delete
End With

'For Each で回す
Dim Canvas As ExcelDashboard
For Each Canvas In Dashboards
    Debug.Print Canvas.Name, Canvas.Properties.StringKey("contentType")
Next
```

`GetItem` は、無い名前だとエラー (`ItemNotFound`) になります。`GetItemOrNullObject` は、エラーにせず `IsNullObject` が True のものを返します。

### 3. データ連携 (dataBindings)

キャンバスに、ワークシートの範囲やテーブルを名前付きでつなげます。`Dictionary` の配列で渡します。

```vba
Dim Bindings(0) As Dictionary: Set Bindings(0) = New Dictionary
Bindings(0).Add "name", "sales": Bindings(0).Add "address", "キャンバス用サンプル!A1:F13"
Dashboards.Add "時計と変更履歴", Html, Bindings
```

html 側は、つないだ名前で値を読みます。セルが変わると `dataBindingKeyChanged` イベントが届きます (`履歴演出html挿入` の html を参照)。

```js
var rows = JSON.parse(await window.getDataBindingValue('sales'));
addEventListener('dataBindingKeyChanged', function (ev) { /* ev.detail */ });
```

### 4. 後片付け

```vba
CodeEditor.ThisCDPBrowser.DisconnectCDP
```

`DisconnectCDP` は CDP の接続を閉じるだけで、Excel や Edge は閉じません。

***

## API 一覧

メンバー名と引数名は Office.js と同じ綴りで、先頭だけ大文字にしています。1回の呼び出しが、そのまま1回の `Excel.run` (load と sync 込み) になります。

### ExcelDashboardCollection

| メンバー                                                | Office.js                                   | 内容                                        |
| --------------------------------------------------- | ------------------------------------------- | ----------------------------------------- |
| `Init(CodeEditor)`                                  | ―                                           | コード エディターの `CDPContext` を預けます             |
| `GetCount()`                                        | `dashboards.getCount()`                     | キャンバスの数                                   |
| `Items`                                             | `dashboards.items`                          | すべてのキャンバス (`ExcelDashboard` の Collection) |
| `Add(Name, Content, [DataBindings], [ContentType])` | `dashboards.add(name, properties)`          | キャンバスを作ります                                |
| `GetItem(Name)`                                     | `dashboards.getItem(name)`                  | 名前で取ります。無ければエラー。既定メンバー                    |
| `GetItemAt(Index)`                                  | `dashboards.getItemAt(index)`               | 何番目かで取ります (0 から)                          |
| `GetItemOrNullObject(Name)`                         | `dashboards.getItemOrNullObject(name)`      | 名前で取ります。無ければ `IsNullObject` が True        |
| `GetActiveDashboardOrNullObject()`                  | `workbook.getActiveDashboardOrNullObject()` | いま前面にあるキャンバス                              |
| `For Each`                                          | ―                                           | `Items` と同じものを回します                        |

### ExcelDashboard

| メンバー                                                       | Office.js                                | 内容                                                                  |
| ---------------------------------------------------------- | ---------------------------------------- | ------------------------------------------------------------------- |
| `Name`                                                     | `dashboard.name`                         | キャンバスの名前                                                            |
| `IsNullObject`                                             | `dashboard.isNullObject`                 | 見つからなかったとき True                                                     |
| `Properties`                                               | `dashboard.properties`                   | 設定 (`BiDiCDPJConv`)。`{"contentType", "content", "dataBindings"}` の形 |
| `UpdateProperties(Content, [DataBindings], [ContentType])` | `dashboard.updateProperties(properties)` | 設定を丸ごと置き換えます                                                        |
| `Activate()`                                               | `dashboard.activate()`                   | 前面に出します                                                             |
| `Delete()`                                                 | `dashboard.delete()`                     | 削除します                                                               |

`ContentType` は `cHtml` / `cJavaScript` / `cJsx` / `cJsxWithTailwinds` です。省くと Office.js 側の既定 (Html) になります。\
Office.js が例外を出したときは VBA のエラーとして上げます。`Err.Description` は「コード: メッセージ」です。

***

## デモ一覧

### Demo\_WebView2Sheet.bas

| マクロ                        | 内容                                                           | 使う API                                     |
| -------------------------- | ------------------------------------------------------------ | ------------------------------------------ |
| `任意の単純なhtmlシートを追加`         | 時計とマウス追従のキャンバス「クロック」を作ります                                    | `Add`                                      |
| `履歴演出html挿入`               | 時計＋変更履歴のキャンバスを作ります。表のセルを書き換えると履歴に積まれます                       | `Add` (データ連携あり)                            |
| `WebView2ワークシート情報列挙`       | キャンバスを一覧表示します                                                | `GetCount` / `For Each` / `Properties`     |
| `ActiveWebView2ワークシート情報表示` | 前面にあるキャンバスを表示します                                             | `GetActiveDashboardOrNullObject`           |
| `選択名称WebView2ワークシートを表示`    | 名前 (または番号) で前面に出します                                          | `GetItem` / `GetItemAt` / `Activate`       |
| `既存WebView2ワークシートを更新`      | 中身とデータ連携を置き換えます                                              | `GetItemOrNullObject` / `UpdateProperties` |
| `既存WebView2ワークシートを削除`      | 名前を指定して削除します                                                 | `GetItemOrNullObject` / `Delete`           |
| `通信テスト`                    | 外部の画像・script・fetch・WebSocket などを試し、結果と CSP 違反を表示するキャンバスを作ります | `Add`                                      |
| `StartWebView2SheetDump`   | すべてのキャンバスを、指定フォルダへ保存します (下記)                                 | `For Each` / `Properties`                  |

html 素材には、ほかに「キャンバスピアノ」(`Html_Piano`) と「ファイル取り込み」(`Html_FileImport`) があります。コメントアウトした行を差し替えると試せます。

### キャンバスの Dump (`StartWebView2SheetDump`)

キャンバス1つにつき､次の2ファイルを保存します｡

| ファイル                            | 中身                         |
| ------------------------------- | -------------------------- |
| `名前.Html` など (拡張子は contentType) | 見た目を作っている html (`content`) |
| `名前.json`                       | データ連携の情報 (`dataBindings`)  |

Html がデータ連携以外の方法でワークシートの値を読んでいる場合､その読み先までは保存しません｡

***

## Demo_WebView2Shape (おまけ：HTML の図形)

キャンバスではなく、**シートの上に浮かぶ「HTML の図形」** を差し込む Demo です。図形の正体は、Bing マップなどと同じ **コンテンツ アドイン** で、アドインは PowerPoint の対話型スライドと同じ **Copilot の Content Block (`fa000000210`)** を借りています。HTML は、そのアドインの設定値 `contentBlockHtml` に入ります。

| マクロ | すること |
|---|---|
| `Demo_HTML図形シートを追加` | モジュールの中に書いた小さな HTML (タブの切り替え) の図形を、新しいシート「HTML図形」として差し込みます |
| `Demo_HTMLファイルを図形シートとして追加` | HTML ファイル (UTF-8) を選んで、同じように差し込みます (`CharacterCodeConversion.cls` を使います) |

仕組みは、VBA の `Sheets.Add Type:=` と同じです。

1. コード エディターのページの JavaScript で、HTML の図形が 1 つ載ったシートを **xlsx (無圧縮の zip) に組む**
2. Office.js の **`workbook.insertWorksheetsFromBase64`** で、シートごと差し込む
3. 図形の位置・大きさを `shape.left` / `top` / `width` / `height` で直し、シートをアクティブにする

直下の `Demo_WebView2Sheet.bas` と同じく、接続儀式 (`DebugModeCodeEditorInit` / `ConnectCodeEditor`) を自分の中に持っています。ラッパーの 2 クラスは使いません。図形の大きさと、FitToShape (html と body を図形いっぱいにする CSS を足すか) は、冒頭の定数で変えられます。

> \[!IMPORTANT]
> * **見せるだけの図形です。** HTML からセルは読めず、書けません (データ連携も、Office.js もありません)。
> * **新しいシートとして入ります。** この図形は Office.js から見ると `Unsupported` で、`shape.copyTo` で別のシートへ移そうとすると `InvalidOperation` になりました。今あるシートの好きな場所に置きたいときは、VBA の `Shape.Copy` → `Paste` を使ってください。
> * **描画されるのは、デスクトップ版の Excel だけです。** Web 版の Excel では、図形の場所に「この機能のカタログ サーバーに接続できませんでした」と出ます (キャンバスと違い、Web 版では描かれません)。

確かめたこと (2026/12/14、デスクトップ版)：
* 新しいブックで開いたコード エディターから、この Demo と同じ JavaScript を `Runtime.callFunctionOn` で実行し、シートが入って HTML が描かれた。図形の大きさどおりに描かれ (480 × 320 ポイント → 640 × 427 px)、HTML の中の改行・タブ・`"&<>'\` もそのまま入った
* 同じシート名で入れると、Excel が「名前 (2)」のように付け直した
* この bas を VBA から手作業で実行して、時計の HTML の図形が載ったシートが入り、描画された (秒針と時刻が動き、約 60fps)

***

## WithSafeTimer (応用編：双方向)

キャンバスの操作を、ワークシートに書き戻す Demo です。\
Excel 側の書き込みの仕組みがまだ使えないため、VBA が CDP で「橋渡し役」になって、双方向の動きを再現しています。\
(Excel 本体の機能フラグを入れると、セル1つなら橋渡しなしで書けるようになりました。ただし、この Demo のようなテーブルへの書き戻しは、まだできません。「[機能フラグを入れると、セル1つなら書ける](#機能フラグを入れるとセル1つなら書ける-デスクトップ版20261218)」を参照)

| マクロ                     | 内容                                            |
| ----------------------- | --------------------------------------------- |
| `アンケートhtml挿入と橋渡し開始`     | アンケートのキャンバスを作ります。「回答する」を押すと、回答テーブルにすぐ行が増えます   |
| `Reactカンバンhtml挿入と橋渡し開始` | React のカンバンを作ります。カードを動かすと、タスク表の「状態」「並び」が変わります |
| `WebView2ワークシート橋渡し停止`   | 橋渡しを止めて、接続を切ります                               |

インポートするのは、フォルダ内のすべてのファイル (`Demo_WebView2SheetAdvanced.bas`、`exCDP_DashCanvasBridge.cls`、SafeTimer 一式) と、直下のラッパークラス2つです。

> \[!IMPORTANT]
>
> * 終わったら、必ず `WebView2ワークシート橋渡し停止` で止めてください。
>
> * 橋渡しの動作中に、ほかの Demo (コード エディターへの接続) を動かすと、橋渡しの接続が切れて止まります。
>
> * カンバンは、React などのライブラリを CDN から取ってきて、ブックのライブラリ表に置きます。配布する前に、各ライブラリのライセンスを確認してください。

仕組みは､次のとおりです｡

* キャンバス側の html が、変更した行を `window.__dashNotify` で VBA に渡します。

* VBA 側は SafeTimer (50ms 間隔) で受け取り、Office.js でテーブルへ書き込みます。

* 詳しくは `exCDP_DashCanvasBridge.cls` の冒頭のコメントを参照してください。

動作を確かめたのはデスクトップ版だけです｡Web 版での橋渡しは､まだ試していません｡

***

## WithRuffle (応用編：Flash)

Flash エミュレーター [Ruffle](https://ruffle.rs/) の本体と SWF をセルに置き、キャンバスで Flash を動かす Demo です。キャンバスの中は html / CSS / JavaScript だけで、データはすべてデータ連携で受け取ります。キャンバスは通信できないので、ブックを保存すれば、そのブックだけで動きます。

使い方・仕組み・注意は [WithRuffle/readme.md](WithRuffle/readme.md) にまとめています。インポートするのは、`WithRuffle/Demo_WebView2SheetFlash.bas` と直下のラッパークラス2つです。

***

## Script Lab から試す

Office.js を手で書いて試せるアドイン [Script Lab](https://learn.microsoft.com/office/dev/add-ins/overview/explore-with-script-lab) からも、キャンバスを作れました (デスクトップ版、16.0.20802、2026/12/09 時点)。CDP も VBA も使わずに、`workbook.dashboards` を手早く試したいときに使えます。

**条件は、スニペットの Libraries の1行目を、beta 版の Office.js にすることです。** Microsoft の Script Lab の説明ページ (Preview APIs の項) にある URL です。

```
https://officeapis.public.onecdn.static.microsoft/beta/office.js
```

| Libraries の1行目                                                                       | 読み込まれた Office.js | `workbook.dashboards` |
| ------------------------------------------------------------------------------------ | ---------------- | --------------------- |
| `https://officeapis.public.onecdn.static.microsoft/1/office.js` (新しいスニペットの既定)        | 正式版              | 無い (`undefined`)      |
| `https://officeapis.public.onecdn.static.microsoft/beta/office.js`                   | beta 版           | **ある**                |
| `https://appsforoffice.microsoft.com/lib/beta/hosted/office.js` (以前からある beta 版の URL) | beta 版           | **ある**                |

* `workbook.dashboards` は、beta 版の Office.js (`excel-win32-16.01.js` など) にしか入っていません。コード エディターは、最初から beta 版の `excel.js` を読み込んでいるため、そのまま使えます。

* スニペットは Office.js を自分では読み込まず、Script Lab の画面が読み込んだものを借ります。Libraries の office.js を変えて実行すると、Script Lab の画面ごと `?officejs=…` を付けて読み込み直されます。URL のパスを間違えると、エラーにならずに正式版のまま動くので、`dashboards` が `undefined` になったら、まず Libraries の URL を確かめてください。

* 型定義には載っていないので、`(context.workbook as any).dashboards` のように呼びます (エディターに赤い波線が出ますが、実行できます)。

* Script Lab は、スクリプトを `<script>` タグに入れてページに書き出します。キャンバスの html の文字列に `</script>` がそのまま入っていると、そこでスクリプトが切れて `SyntaxError` になります。`"</scr" + "ipt>"` のように分けて書いてください。

* 動かすのは Excel 本体です。キャンバスがまだ無い Excel では、beta 版の Office.js にしても使えないはずです (試していません)。

試したスニペット (Script の `run` の中身):

```typescript
await Excel.run(async (context) => {
  const dashboards = (context.workbook as any).dashboards;
  const html = "<html><body><h1>Script Lab から作ったキャンバス</h1><p id='t'></p><script>document.getElementById('t').textContent = new Date().toLocaleString();</scr" + "ipt></body></html>";
  dashboards.add("ScriptLabで作成", { contentType: "Html", content: html, dataBindings: [] });
  dashboards.load("items/name");
  await context.sync();
  console.log("キャンバス: " + dashboards.items.map((d) => d.name).join(", "));
});
```

### Import して使う ([ScriptLab/Canvas.yaml](ScriptLab/Canvas.yaml))

`Demo_WebView2Sheet.bas` のうち、Office.js だけでできる部分を、Script Lab のスニペットにしました。Libraries は最初から beta 版にしてあります。

1. Script Lab の作業ウィンドウで、左上の **≡** (Main Menu) から **Import** を選びます。
2. `ScriptLab/Canvas.yaml` の中身をすべてコピーして貼り、**Import** を押します。
3. 「Would you like to trust this snippet?」と出たら、中身を確かめてから **Trust** を押します。
4. **▷** (Run) で実行し、作業ウィンドウのボタンを押します。

| ボタン                      | すること                                                                           | Demo\_WebView2Sheet.bas で言うと    |
| ------------------------ | ------------------------------------------------------------------------------ | ------------------------------- |
| 見本の html でキャンバスを作る       | 選んだ見本と名前で作ります。「時計と変更履歴」のときは、先に `キャンバス用サンプル!A1:F13` に売上表を書き、`sales` としてデータ連携します | `任意の単純なhtmlシートを追加`、`履歴演出html挿入` |
| キャンバスの一覧                 | 名前・html の文字数・データ連携を並べます                                                        | `WebView2ワークシート情報列挙`            |
| 前面のキャンバスの中身              | 前に出ているキャンバスの設定と、html の先頭を表示します                                                 | `ActiveWebView2ワークシート情報表示`      |
| 名前のキャンバスを前面に出す           | `activate()` を呼びます                                                             | `選択名称WebView2ワークシートを表示`         |
| 名前のキャンバスの html を見本に置き換える | `updateProperties` で html を置き換えます。データ連携は今のものを引き継ぎます                            | `既存WebView2ワークシートを更新`           |
| 削除                       | 2 回押すと削除します (Script Lab の中では `confirm` が使えないため)                                | `既存WebView2ワークシートを削除`           |

見本の html は、`Demo_WebView2Sheet.bas` と同じ 5 つ (時計とマウス追従、時計と変更履歴、ピアノ、通信テスト、ファイル取り込み) です。

確かめたこと (デスクトップ版 16.0.20802、2026/12/09): Import して Trust し、「ピアノ」でキャンバスを作り、前面のキャンバスの中身を表示し、名前のキャンバスを前面に出せました。

スニペットに入れていないもの (CDP で Excel の中のページを直接触るか、VBA とやり取りするため):

* html の Dump と PDF 出力 (`StartWebView2SheetDump`、`WebView2ワークシートをPDF出力`)

* `Demo_WebView2SheetConfig.bas` (隠れた設定の上書き) と `Demo_WebView2SheetGeolocation.bas` (位置情報)

* `WithSafeTimer/` (キャンバスからセルへの書き戻し) と `WithRuffle/` (SWF をセルに入れるのが VBA のため)

***

## Officeスクリプトからは呼べない

キャンバスは、Officeスクリプトとして実行したコードからは作れませんでした (デスクトップ版、16.0.20802、2026/12/09 時点)。

| 試したこと                                                                 | 結果                                                      |
| --------------------------------------------------------------------- | ------------------------------------------------------- |
| `ExcelScript.Workbook` にキャンバス用のメソッド (`getDashboards` など) があるか         | 無い。workbook のメソッドに、dashboard や canvas を含む名前は1つもありませんでした |
| スクリプトの中から、Office.js 本体 (`globalThis.Excel`) の `Excel.run` を呼ぶ         | 通る。シートの数は取れました                                          |
| その `Excel.run` の中で、`workbook.dashboards` の `getCount()` / `add()` を呼ぶ | `AccessDenied` (要求された操作を実行することはできません)                   |

* Officeスクリプトの実行環境 (`blob:null` の Worker) の Office.js にも `dashboards` はあり、Excel への問い合わせまでは届きます。そのうえで Excel に断られるので、Officeスクリプトからの呼び出しは許されていないのだと思います。

* 同じコード エディターでも、ページそのものの Office.js を CDP で呼ぶ (この Demo のやり方) と使えます。

キャンバスを呼べる場所をまとめると、次のとおりです。

| 呼び出し元                                            | キャンバス (`workbook.dashboards`) |
| ------------------------------------------------ | ----------------------------- |
| CDP で、コード エディターのページの Office.js (この Demo)         | 使える                           |
| Script Lab (Libraries を beta 版の office.js にしたとき) | 使える                           |
| Officeスクリプトとして実行したコード                            | 使えない (`AccessDenied`)         |

***

## キャンバスの仕様と制限

キャンバス (WebView2ワークシート) の仕様と制限を、表にまとめます。Microsoft が公開しているものではなく、このフォルダーの Demo を作りながら実測した値です (2026/12/16 時点。デスクトップ版は Microsoft 365 の 16.0.20802 前後)。Excel の更新で変わることがあります。詳しい経緯は、下の「既知の制約」と「Excel の中にある設定と、隠れた機能」を参照してください。

### 大きさの制限

| 機能 | デスクトップ版 | Web 版 |
| --- | --- | --- |
| キャンバス 1 つの html (`content`) の文字数 | 33,554,432 文字 (2^25) の前後。超えると、作れるが中身が空になる (エラーは出ない) | 作るとき：英字は約 4,198,000 文字、日本語まじりは UTF-8 で約 5MB。超えると `RequestPayloadSizeLimitExceeded` / `GeneralException` で断られる |
| デスクトップ版で作ったキャンバスを、Web 版で開いて描ける大きさ | ― | 約 500 万文字までは確実。800 万文字は数分かかり、それより大きいと描かれないことが多い |
| 文字数の数え方 | 文字数 (UTF-8 のバイト数ではない) | 英字は文字数、日本語は UTF-8 のバイト数で先に止まる |
| データ連携 1 つ (`getDataBindingValue` 1 回) で運べる量 | 約 20MiB (JSON の文字数)。超えると、返事が来ないまま待つ | 約 5MiB。超えると、30 秒後に `undefined` が返る |
| キャンバス 1 つにつなぐデータ連携の数 | 20,000 個 (セル 1 つずつ) まで、全部正しく読めた。数の上限には当たっていない。ただし作る時間が数の 2 乗より速く伸びる (OneDrive のブックで、1,000 個で約 1 秒、10,000 個で約 74 秒、20,000 個で約 7 分。その間 Excel は固まる)。ローカルの (保存前の) ブックでも、1,000 個で約 0.8 秒、10,000 個で約 58 秒、20,000 個で約 4 分 40 秒と大きくは変わらない (OneDrive の 7 割ほど) ので、時間の大半は Excel 自身の処理。作った直後は読み取りも待たされる (OneDrive のブックでは 15 秒以上待たされるものが出た。ローカルでは時間切れは出ず、10,000 個を約 17 秒、20,000 個を約 92 秒で全部読めた) | (測っていない) |
| セル 1 つの文字数 (表に JavaScript などを置くとき) | 32,767 文字 (Excel の仕様)。Demo では 32,000 文字ずつに分けて置いている | 同じ |
| localStorage の値 1 つ | 1MiB | 1MiB |
| localStorage の合計 | 5MiB | 5MiB |

### 時間の制限

| 機能 | デスクトップ版 | Web 版 |
| --- | --- | --- |
| データ連携を作る時間 | 「大きさの制限」のデータ連携の数を参照。多くつなぐより、範囲 (`シート名!A1:A10000` など) を 1 つのキーにまとめる方が速い | (測っていない) |
| キャンバスの生存確認 | 5 秒ごと。3 秒以内に返事がないと、キャンバスを閉じる (画面が灰色になる) | 同じ (閉じられると、作り直されて最初からになる) |
| JavaScript が止まらずに動き続けてよい時間 | 3〜8 秒 (生存確認が来るタイミングによる)。実測で 4 秒は残り、6 秒は閉じられた | 同じ |
| 共同編集で、ほかの Excel で作ったキャンバスが届くまで | ― | 約 10 秒 |

### キャンバスの中でできること・できないこと

| 機能 | デスクトップ版 | Web 版 |
| --- | --- | --- |
| html / CSS / JavaScript | 使える (sandbox の iframe の中。許されているのは `allow-scripts` だけ) | 同じ |
| `eval` / 文字列からのコードの実行 | 使える (表から読んだライブラリを `eval` で動かせる) | 同じ |
| CSS の 3D 変形・アニメーション | 使える (impress.js が動く) | 同じ |
| アドレスの `#` 以降の書き換え (`location.hash`) | 使える。キャンバスは読み直されない | (試していない) |
| セルの値を読む | データ連携 (`getDataBindingValue`) で読める。変わると `dataBindingKeyChanged` が来る | 同じ |
| セルへ書く | 既定ではできない (`setDataBindingValue` は置かれているが、断られる)。機能フラグを入れると、セル1つなら書ける (「[機能フラグを入れると、セル1つなら書ける](#機能フラグを入れるとセル1つなら書ける-デスクトップ版20261218)」を参照) | できない |
| 外への通信 (`fetch` / 外の script・画像 / WebSocket) | できない (CSP で止められる) | 同じ |
| Worker | 作れない (CSP が `worker-src 'none'`) | 同じ |
| キャンバスの中に iframe を作る | キャンバスごと読み込み直される | 同じ |
| localStorage | 使える。ただし Excel が置いた代わりのもので、`getItem` / `setItem` で読み書きする。ブックを閉じると消える | 使える。シートを切り替えると消える |
| ボタンからクリップボードへ書く | できない (人が押した Ctrl+C は使える) | 同じ |
| 位置情報 (`navigator.geolocation`) | 止められている (CDP で手を入れれば使える) | 同じ |
| キャンバスの高さ | 中身の高さに合わせて伸び縮みする。中身が絶対配置だけだと 0 になる | 同じ |

### キャンバスを作る・操作する

| 機能 | デスクトップ版 | Web 版 |
| --- | --- | --- |
| 作れる場所 | コード エディターのページの Office.js (CDP から呼ぶ)、Script Lab (beta 版の Office.js) | 同じ |
| Officeスクリプトから作る | できない (`AccessDenied`) | 同じ |
| キャンバスの名前 | シートの名前と同じ決まり。同じ名前・使えない文字・長すぎる名前は `InvalidArgument` | 同じ |
| 名前を変える | できない (API がない) | 同じ |
| 消す (`delete`) | 対象のブックが前面にないときに試したら、`InvalidSelection` で断られた | (試していない) |
| 前面に出す (`activate`) | 対象のブックが前面にないと `InactiveWorkbook` で断られる | 使える |
| キャンバスの中身を CDP で見る | キャンバスの iframe が target として出てこない (ページのフレームとして探す) | ページの中の iframe として見つかる |

***

## 既知の制約

* `Add` は、既にあるキャンバスやシートと同じ名前、シート名に使えない文字、長すぎる名前、空の名前のとき、どれも `InvalidArgument` で失敗します (理由は返ってきません)。

* キャンバスの名前を変える API はありません。

* `UpdateProperties` は設定を丸ごと置き換えます。`DataBindings` を省くと、データ連携が外れます。

* `Properties` で読み戻した `contentType` は、Jsx で作ったものでも `Html` と返ってきました。

* データ連携1つ (`getDataBindingValue` 1回) で運べる量には上限があります。実測で、デスクトップ版は約 20MiB、Web 版は約 5MiB (JSON の文字数) でした (2026/12/05 時点)。超えてもエラーにならず、デスクトップ版は待ったまま、Web 版は 30 秒後に `undefined` が返ります。大きなデータは、範囲 (`シート名!A2:B126` など) で分けて、別々のキーにつないでください。

* キャンバスの html (`content`) 1つに入れて描ける量にも上限があります。実測で、デスクトップ版は約 3,355 万文字 (2^25 = 33,554,432 文字の前後) でした (2026/12/16 時点)。
  * 33,500,000 文字は末尾まで描かれ、33,600,000 文字は描かれませんでした。数えているのは文字数で、UTF-8 のバイト数ではありません (日本語 33,500,000 文字、UTF-8 で約 1 億バイトも描かれました)。
  * 超えても `add` はエラーにならず、読み戻した `content` も欠けていません。キャンバスの枠はできますが、中身が空のまま (Excel が入れる部分だけ) になります。
  * データ連携 1つの上限 (約 20MiB) より大きいので、ライブラリを html に全部入れることもできます。impress.js (約 18 万文字) を `<script>` に入れた html (約 18.4 万文字) も動きました。それでもテーブルに置く方法は、ブックに 1 回置けば複数のキャンバスで使い回せて、作り直すたびに本体を送らずに済みます。
  * Web 版は、もっと小さく、作る (`add`) ところで断られます (2026/12/16 時点)。Office.js の要求 1 回に、大きさの上限があるためです。
    * 英字だけの html は、4,198,000 文字まで作れて描かれ、4,200,000 文字は `RequestPayloadSizeLimitExceeded` で断られました。
    * 日本語だけの html は、1,600,000 文字 (UTF-8 で約 480 万バイト) まで作れ、1,800,000 文字 (約 540 万バイト) は `GeneralException` で断られました。こちらは UTF-8 で約 5MB が境目のようです。
    * 日本語まじりの html は、UTF-8 で 4MB 程度までに収めると安心です。impress.js を入れた html (約 18.4 万文字) なら、十分に収まります。
    * デスクトップ版で作れば、Web 版の要求の上限は通りません。同じブックを OneDrive に置き、デスクトップ版と Web 版で同時に開いて、デスクトップ版で作ったキャンバスを Web 版で見ました。キャンバスは共同編集で 10 秒ほどで Web 版にも入りますが、描けるかどうかは、中身の受け取り方で変わりました。
      * 共同編集で届いた直後は、大きくても描かれました。1,200 万文字も描かれました。上限を超えて描けなかったキャンバスを開いたままにしておくと、別のキャンバスが共同編集で届いたときに、一時的に描かれることもありました。
      * タブを読み込み直して、ファイルから開いた状態で見ると、もっと小さくなります。100 万・500 万文字はすぐ (20 秒以内) 描かれ、800 万文字は描かれるまでに数分かかりました。835 万・845 万・900 万〜1,200 万・1,600 万文字は、5 分待っても描かれませんでした (キャンバスの iframe が作られません)。845 万文字は、1 回目の読み込み直しでは描かれたので、決まった文字数の上限ではなく、時間切れのようなものかもしれません (未確認)。
      * Web 版でも見せるキャンバスは、500 万文字ほどまでに収めるのが無難です。


* キャンバスの JavaScript が長く止まらずに動き続けると (重い計算やループで、ほかの処理が回らない状態)、Excel はキャンバスが落ちたとみなして閉じます。画面は灰色になります。Excel は 5 秒ごとにキャンバスへ生存確認を送り、3 秒以内に返事がないと閉じるためです。生存確認がいつ来るかによって、閉じられるまでの時間は 3〜8 秒の幅があります。実測では、4 秒止めたときは残り、6 秒と 12 秒では閉じられました (デスクトップ版、2026/12/06 時点)。Web 版にも同じ生存確認があり、12 秒止めると、キャンバスが作り直されて最初から動き直しました (2026/12/07 時点)。一度に止まる時間は 3 秒未満に収めてください。

  * 重い処理を別の場所へ逃がす手は使えません。キャンバスの CSP が `worker-src 'none'` なので Worker は作れません。キャンバスの中に iframe を作ると、キャンバスごと読み込み直されます。

  * この生存確認を止める設定 (`codeBlock.devOnly.disableWebPreviewerHealthChecks`) は Excel の中にありますが、Excel のページの中の固定の SettingsProvider から読むため、localStorage に入れても効きませんでした (下の「Excel の中にある設定と、隠れた機能」を参照)。CDP を使えば、キャンバスを表示している Excel のページ (`excel.html`) の `setInterval` / `setTimeout` を差し替えて止められます。[WithRuffle](WithRuffle/readme.md) の Demo の定数 `StopHealthCheck` がこの方法です。Web 版でも、ブラウザーを CDP でつなげば、同じ差し替えで止められました (`excel.html` は iframe として出てきます)。同じ Demo の `Flash生存確認を止める_Web版` がこの方法です。

* キャンバスの中身は sandbox の iframe で動いています。デスクトップ版ではこの iframe が CDP の target として出てこないため、`getTab` の URL 指定ではキャンバスの中身を見つけられません (Web 版では見つかります)。

***

## Excel の中にある設定と、隠れた機能 (2026/12/07 時点)

Web 版 Excel のキャンバスまわりの JavaScript (1.0.2611.16001) を読むと、`codeBlock.*` という名前の設定が並んでいました。どれもドキュメントには載っていません。Microsoft が中で使う設定なので、名前や動きは予告なく変わります。

> \[!NOTE]
>
> * 値は、Excel のページ (`excel.html`) の中にある SettingsProvider (`getSetting`) から読みます。Excel の SettingsProvider は `dashboard.js` に書かれた固定の作りで、一部の設定だけ値を決めて返し、`devOnly` などそのほかの設定は既定値を返します。SettingsProvider があるときは URL や localStorage を見ないので、localStorage に入れても効きませんでした。
>
>   * 変えるには、CDP で Excel のページに手を入れます。[Demo\_WebView2SheetConfig.bas](Demo_WebView2SheetConfig.bas) は、ページを読み込み直す前に `getSetting` を差し替える仕組みです。デスクトップ版・Web 版とも、`devOnly.disableWebPreviewerHealthChecks` が効くことを確かめました (2026/12/08 時点)。
>
> * 既定値の「〜まで有効」は、Microsoft が使う利用者の区分です。社内の開発 (Automation、Local) → 社内試用 (Dogfood) → 一般 (Production) の順に広がり、その区分まで有効という意味です。
>
> * 「根拠」が「名前だけ」の行は、使われ方まで追っていないので、意味は名前からの推測です。

### 開発者向けの設定 (`codeBlock.devOnly.*`)

| 設定                                        | 既定値   | 意味                            | 根拠      |
| ----------------------------------------- | ----- | ----------------------------- | ------- |
| `devOnly.disableWebPreviewerHealthChecks` | false | 5 秒ごとの生存確認を仕掛けない (「既知の制約」を参照) | 使われ方を確認 |
| `devOnly.showCopyCode`                    | false | キャンバス上部の帯に、コードをコピーするボタンを出す    | 使われ方を確認 |
| `devOnly.enableBootPerfTracking`          | false | キャンバスの起動にかかる時間を計測する           | 名前だけ    |
| `devOnly.simulateMobileForCodePage`       | false | コードのページを、モバイルの画面として扱う         | 名前だけ    |

### そのほかの設定 (抜粋)

| 設定                                     | 既定値             | 意味                                                                                                                                                                                                                                                                                                                                                                                          | 根拠                                 |
| -------------------------------------- | --------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | ---------------------------------- |
| `htmlDataBindingUpdatesAllowed`        | true            | キャンバスからデータ連携への書き込み (`setDataBindingValue`) を受け付ける。下の「キャンバスからセルへの書き込み」を参照                                                                                                                                                                                                                                                                                                                    | 使われ方を確認                            |
| `isCodeBlockDataPersistenceEnabled`    | 一般まで有効          | キャンバスの localStorage の中身を、Excel のページ (`excel.html`) に渡す。ブックにも端末にも保存されない。下の「キャンバスの localStorage」を参照                                                                                                                                                                                                                                                                                           | 使われ方と動きを確認                         |
| `isIndexedDBPersistenceEnabled`        | true            | キャンバスの IndexedDB の保存を扱う。使うと、対応していない旨の警告バナーを出す                                                                                                                                                                                                                                                                                                                                               | 使われ方を確認                            |
| `isTableViewForDataPersistenceEnabled` | false           | 保存したデータを表で見るボタン (データ管理) を出す                                                                                                                                                                                                                                                                                                                                                                 | 使われ方を確認                            |
| `useCrossOriginIsolatedWebPreviewer`   | false           | キャンバスをクロスオリジン分離で動かそうとする (`SharedArrayBuffer` が使えるようになる種類の設定)。true にすると、外側の iframe が `loop.usercontent.microsoft/coep.html` (CSP は同じで、`Cross-Origin-Embedder-Policy: credentialless` と `Cross-Origin-Opener-Policy: same-origin` が付く) になり、`credentialless` 属性が付く。CSP は緩まない。今の Excel では、外側のページ (`excel.html`) にこの2つのヘッダーが無いため分離は成り立たず、`crossOriginIsolated` は false、`SharedArrayBuffer` も無いまま | 使われ方と動きを確認 (デスクトップ版、2026/12/08 時点) |
| `allowWebPreviewerExternalUrlOpen`     | 社内の開発まで有効       | キャンバスから外部の URL を開けるようにする                                                                                                                                                                                                                                                                                                                                                                    | 名前だけ                               |
| `editablePreview`                      | false           | プレビューの文字などを、その場で編集できるようにする                                                                                                                                                                                                                                                                                                                                                                  | 名前だけ                               |
| `isVerticalSplitEnabled`               | Automation だけ有効 | コードとプレビューを左右に並べる                                                                                                                                                                                                                                                                                                                                                                            | 名前だけ                               |
| `mermaidLanguagePreviewer` など          | true            | 言語ごとのプレビュー (Mermaid・LaTeX・Markdown・SVG・Python など)                                                                                                                                                                                                                                                                                                                                           | 名前だけ                               |

### キャンバスからセルへの書き込み (`setDataBindingValue`)

キャンバスの中には、`getDataBindingValue` の隣に `window.setDataBindingValue(key, value)` が、すでに置かれています。呼ぶと、次の順に処理が進みます。

1. キャンバスが、ホスト (`excel.html`) に `DATA_BINDING_SET_REQUEST` を送ります。
2. ホストが値を確かめます。値は JSON の基本値 (文字列・数値など) かオブジェクトだけで、配列はどの深さでも受け付けません。
3. Excel 側の書き戻し処理 (`CanvasWriteBack`) が、Excel に書き込みを頼みます。結果は `applied` (書けた)・`rejected` (断られた)・`conflict` (ほかの変更とぶつかった)・`unknown` のどれかで返ります。

ただし、Excel 側で書き込むには、読み込んだ値に版の情報 (`sourceVersion` / `sourceVersionLifetime`) が付いている必要があります。付いていないときは、`Unsupported` として断られます。

Web 版で、データ連携 `swfurl` (セル1つ) に同じ値を書き戻して試した結果は、次のとおりです (2026/12/07 時点)。どちらもセルは変わりませんでした。

| 渡した値           | 返事                                              | 止まった場所                                                |
| -------------- | ----------------------------------------------- | ----------------------------------------------------- |
| 読んだ値と同じ 2 次元配列 | `Invalid data-binding value.`                   | ホストの値の確認 (配列のため)                                      |
| URL の文字列       | `The data-binding provider rejected the write.` | Excel 側の書き戻し処理 (9ms で返事があったので、Excel 本体には届いていないとみられます) |

今の Excel では、`getDataBindingValue` の結果が `"[[...]]"` という文字列で、版の情報が付いていません。版の情報が付くと、結果は `{values, sourceVersion, sourceVersionLifetime}` というオブジェクトになる作りです。

#### 機能フラグを入れると、セル1つなら書ける (デスクトップ版、2026/12/18)

版の情報を出すかどうかは、Excel 本体の機能フラグ **`Microsoft.Office.Chart.DashboardsWriteBack`** で決まっていました (既定は `false`)。レジストリ (HKCU) に入れて Excel を開き直すと、版の情報が付き、**セル1つのデータ連携へ書き戻せる**ようになりました。管理者権限は要りません。

```bat
reg add "HKCU\Software\Microsoft\Office\16.0\Common\ExperimentConfigs\ExternalFeatureOverrides\excel" /v "Microsoft.Office.Chart.DashboardsWriteBack" /t REG_SZ /d "true" /f
```

元に戻すときは、値を消して Excel を開き直します。

```bat
reg delete "HKCU\Software\Microsoft\Office\16.0\Common\ExperimentConfigs\ExternalFeatureOverrides\excel" /v "Microsoft.Office.Chart.DashboardsWriteBack" /f
```

> \[!WARNING]
>
> * まだ一般に開放されていない機能を、手で開けることになります。試すのは自己責任で、捨ててよいブックで行ってください。
>
> * 確かめたのはデスクトップ版 (Windows、キャンバスの部品 1.0.2612.9001) だけです。Web 版は、このレジストリの設定が効かないので試していません。

フラグの名前は、頭が `Microsoft.Office.Excel.` ではなく **`Microsoft.Office.Chart.`** です (キャンバスは、グラフの部品の機能のため)。`Microsoft.Office.Excel.DashboardsWriteBack` で入れても、エラーも出ずに無視されました。\
本当の名前と今の値は、Excel が問い合わせたフラグの記録 (`%LOCALAPPDATA%\Microsoft\Office\OTele\excel.exe.db`) に `"N" : "Microsoft.Office.Chart.DashboardsWriteBack", "V" : false` のように残っています。

##### 書き方

キャンバスの中で、次のように書きます。

```js
// 1. 名前の頭に __dash_snapshot_v1__: を付けて読むと、版の情報付きのオブジェクトが返る
const s = await getDataBindingValue('__dash_snapshot_v1__:cell');
// s = { protocol: 1, values: '[["元の値"]]', sourceVersion: '0', sourceVersionLifetime: '{979437C9-…}' }

// 2. 読んだ版の情報を添えて書く。戻り値は、書けたら true
const ok = await setDataBindingValue('cell', {
  type: 'setBoundCell',
  newValues: 'キャンバスから書いた',
  sourceVersion: s.sourceVersion,
  sourceVersionLifetime: s.sourceVersionLifetime,
  writeId: 'w1'                                    // 任意。結果を後で見分けるための印
});

// 3. 結果は、次に読んだときの lastWriteBack に入る
const a = await getDataBindingValue('__dash_snapshot_v1__:cell');
// a.lastWriteBack = { writeId: 'w1', status: 'applied', reason: { code: 0, message: '' } }
```

* 頭に何も付けずに読むと、これまでどおり `"[[...]]"` の文字列が返ります。頭の文字列 (`__dash_snapshot_v1__:`) は、`dashboard.js` に書かれていたものです。
* 版の番号 (`sourceVersion`) は、**読むたびに 1 つ進みます**。書く直前に読み直してください。古い番号で書くと `conflict` になります。
* `sourceVersionLifetime` は GUID で、キャンバスを開いている間は同じでした。

##### 試した結果

データ連携 `cell` をセル1つ (A1) につないだキャンバスを Office.js で作り、CDP でキャンバスの中から書きました。

| 書いたもの | 返事 | セル |
| --- | --- | --- |
| 文字列 | `applied` | 変わった (Office.js で読み直して確認) |
| 数値 (`123.5`) | `applied` | 変わった |
| 真偽 (`true`) | `applied` | 変わった (キャンバスで読み直すと `"1"`) |
| 空 (`null`) | `applied` | 空になった |
| `=` で始まる文字列 (`=1+1`) | `rejected` (code 1) | 変わらない。数式は書かせない作り |
| 古い版の番号 | `conflict` (code 4、「読み込んだ後にデータが変わった」) | 変わらない |
| **テーブルにつないだデータ連携への、行の追加・更新** | **`rejected` (code 2、「この種類の変更はここからは保存できない」)** | 変わらない |

書き戻しの部品は、セル1つの書き換え (`setBoundCell`) のほかに、テーブルの行の追加・更新・削除 (`addRecord` / `patchRecord` / `removeRecord`) も受け付ける作りになっています。ただし今の Excel 本体は、テーブルの行の操作をどれも code 2 で断ります。**テーブルへの書き戻しには、まだ [WithSafeTimer](#withsafetimer-応用編双方向) の橋渡しが要ります。**

> \[!NOTE]
> 以前は「デスクトップ版は、キャンバスの中身を CDP から触れない」と書いていましたが、2026/12/18 の時点では、キャンバスの iframe (`loop.usercontent.microsoft`) も CDP の接続先の一覧に出ていました。中の `index.html?preview=true` の実行コンテキストで、`getDataBindingValue` などを呼べます。

### キャンバスの localStorage (`isCodeBlockDataPersistenceEnabled`)

キャンバスの中でも `localStorage` は使えますが、ブラウザー本来の localStorage ではありません。キャンバスは `allow-same-origin` の無い sandbox の iframe なので、本来の localStorage は使えず、代わりの `localStorage` が置かれています。値の流れは、次のとおりです。

1. キャンバスで `setItem` / `removeItem` を呼ぶと、その内容を postMessage でホスト (`excel.html`) に送ります。
2. ホストは、受け取った値を自分のメモリ (データモデルの中の一覧) に入れます。
3. キャンバスを作り直すときは、その一覧を最初の値として渡し直します。

Excel 自身のコード (`dashboard.js`) には、この値を受け取ってブックなどに保存する処理がありません。値はホストのメモリにあるだけなので、キャッシュのような扱いです。

試した結果は、次のとおりです (2026/12/08 時点)。

| 操作                                  | デスクトップ版             | Web 版               |
| ----------------------------------- | ------------------- | ------------------- |
| キャンバスの中で `setItem` して、`getItem` で読む | 読めた                 | 読めた                 |
| 少し待ってから、もう一度読む                      | 残っていた               | 残っていた               |
| ホスト (`excel.html`) を読み込み直してから読む     | 消えていた (`null`、件数 0) | 消えていた (`null`、件数 0) |
| ほかのシートに切り替えて、戻ってから読む                | (試していません)           | 消えていた (`null`、件数 0) |

* ホストが閉じられたり作り直されたりすると消えます。デスクトップ版ではブックを閉じたとき、Web 版ではシートを切り替えたとき (ホストごと作り直されるため) が当たります。

* キャンバスごとにホストが別なので、ほかのキャンバスの値は見えません。

* 残したいデータは、今のところセルに置いてください (読むのはデータ連携、書くのは [WithSafeTimer](#withsafetimer-応用編双方向) の橋渡し)。

### 位置情報 (`config.sandboxPermissions`)

キャンバスの中の `navigator.geolocation` は、権限ポリシーで止められています。そのまま `getCurrentPosition` を呼ぶと、`Geolocation has been disabled in this document by permissions policy.` で失敗します。

一方で、キャンバスの実行環境には、権限の要る処理をホスト (`excel.html`) に代わりにやってもらう仕組みがあります。上の表の設定 (`codeBlock.*`) ではなく、Excel がキャンバスを作るときに渡す引数 (`config`) の `sandboxPermissions` で決まります。今の Excel は、これを渡していません。

| 項目                                                    | 動き                                                                                                                        | 根拠                                  |
| ----------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------- | ----------------------------------- |
| `geolocation`                                         | キャンバスの `navigator.geolocation` を差し替える。`getCurrentPosition` を呼ぶと、ホストが現在地を取って返す。`watchPosition` は使えない (`NotSupportedError`) | 動きを確認 (デスクトップ版・Web 版、2026/12/08 時点) |
| `clipboardWrite`                                      | `navigator.clipboard.writeText` を、同じようにホストに頼む                                                                             | 使われ方を確認                             |
| `camera` / `microphone` / `pointerLock` / `downloads` | キャンバスの iframe の `sandbox` / `allow` 属性に足す                                                                                 | 使われ方を確認                             |

[Demo\_WebView2SheetGeolocation.bas](Demo_WebView2SheetGeolocation.bas) は、ホストを読み込み直す前に、`config` に `sandboxPermissions: { geolocation: true }` を足す JavaScript を CDP で仕込みます。現在地は、CDP のコマンド (`Emulation.setGeolocationOverride` など) で入れるのではなく、キャンバスの JavaScript が `navigator.geolocation` で取ります。

| マクロ                        | 内容                                                                       |
| -------------------------- | ------------------------------------------------------------------------ |
| `位置情報キャンバスを作る`             | 現在地を表示するキャンバス「位置情報」を作り、位置情報を使えるようにします。同じ名前のキャンバスがあれば、消して作り直します           |
| `開いているキャンバスで位置情報を使えるようにする` | キャンバスを作り直さずに、位置情報を使えるようにします。デスクトップ版は開いているキャンバスすべて、Web 版は表示しているキャンバスが対象です |
| `位置情報を使えないように戻す`           | 位置情報を使えるようにしたキャンバスを、何も足さずに読み込み直します                                       |

インポートするのは、`Demo_WebView2SheetGeolocation.bas` と直下のラッパークラス2つです。デスクトップ版で3つのマクロ、Web 版で `開いているキャンバスで位置情報を使えるようにする` と `位置情報を使えないように戻す` の動きを確かめました (2026/12/08 時点)。Web 版の `位置情報キャンバスを作る` は、ブックにキャンバスが残るため試していません。

Web 版は、ホストに `sandboxPermissions` を足すだけでは現在地を取れません。権限ポリシーで、ホスト自身の `navigator.geolocation` も止められているためです。iframe ごとの許可 (`allow` 属性) は、次のとおりでした (SharePoint の OneDrive で開いたブック)。

| iframe                                                                                      | `allow` 属性の geolocation                 |
| ------------------------------------------------------------------------------------------- | --------------------------------------- |
| SharePoint のページ (`Doc.aspx`) → Excel 本体 (`xlviewerinternal.aspx`、name が `WacFrame_Excel_0`) | 無し。カメラ・マイク・クリップボードなどは許している              |
| Excel 本体 → ホスト (`excel.html`)                                                               | 有り (`geolocation;camera;microphone` など) |

Excel 本体はホストに位置情報を許していますが、その手前の SharePoint のページが Excel 本体に許していません。Demo の Web 版は、SharePoint のページの iframe の `allow` 属性に `geolocation` を足し、Excel 本体を読み込み直してから、ホストに `sandboxPermissions` を足します。`allow` 属性は iframe を次に読み込んだときに効くので、Excel を読み込んだフォームを送り直しています。

* デスクトップ版のホストは、シートを切り替えても `document.visibilityState` が `visible` のままです。ホストの側からは、どのホストがどのキャンバスかを見分けられません。そのため `位置情報キャンバスを作る` は、作る前と後のホストを比べて、新しくできたホストだけを対象にしています。

* デスクトップ版は、Excel がホストを閉じるまで (ブックを閉じるなど)、位置情報を使えるままです。Web 版は、シートを切り替えるとホストが作り直されて元に戻ります。ブラウザーのタブを読み込み直すと、SharePoint のページに足した許可も消えます。

* 現在地を取るとき、デスクトップ版では確認が出ませんでした。Web 版では、Edge が SharePoint のサイトとして位置情報の許可を確認します。

* Web 版で Excel 本体を読み込み直すと、Excel の作業中の画面も読み込み直されます。

* キャンバスは CSP で外への通信と外の画像を止められているので、地図は出せません。緯度・経度・誤差などを文字で表示します。

### 今後の予想

ここから先は、上の調べから考えた予想です。確かめたことではありません。

* **キャンバスからセルへの書き込みは、近いうちに使えるようになりそうです。** 2026/12/18 に、Excel 本体の機能フラグ (`Microsoft.Office.Chart.DashboardsWriteBack`、既定は `false`) を手で入れると、セル1つへの書き戻しが通ることを確かめました。フラグは Microsoft の側で段階的にオンにする作りなので、ある日の更新で、何もしなくても使えるようになると考えています。`__dash_snapshot_v1__:` を付けて読んだ結果に `sourceVersion` が付いたら、その合図です。テーブルの行の操作 (追加・更新・削除) は、フラグを入れても断られるので、もう少し先になりそうです。それが使えるようになれば、[WithSafeTimer](#withsafetimer-応用編双方向) の橋渡し (CDP と SafeTimer) なしで、キャンバスから表に書き戻せます。

* **キャンバスの localStorage が、ブックに残るようになるかもしれません。** すでに一般まで有効な設定 (`isCodeBlockDataPersistenceEnabled`) で、localStorage の中身をホストまで渡しています。今は Excel 側に保存する処理が無いので消えますが (「キャンバスの localStorage」を参照)、その処理が入れば、キャンバスのコードを変えずに localStorage がセーブデータになります。保存先がブックなら、Ruffle の SharedObject (Flash のセーブデータ) もブックと一緒に持ち運べます。

* **`devOnly`** **の設定は、外に開放されないと考えています。** どれも、キャンバスの部品を作る側がデバッグに使うものです。生存確認を止めたいときは、当面は CDP で手を入れる方法 ([WithRuffle](WithRuffle/readme.md) の `StopHealthCheck` / `Flash生存確認を止める_Web版`) を使うことになります。

* **Copilot 向けの機能が、そのままキャンバスにも入ってきそうです。** 周りの文字列 (`ArtifactRendererStrings`、`openAIWidgetState`、Copilot 名入りの警告など) から見ると、キャンバスは Copilot の成果物 (Artifact) を表示する共通の部品を、Excel が借りている作りに見えます。言語ごとのプレビューやクロスオリジン分離のように、その部品に足された機能は、Excel のキャンバスにも同じ形で届くと予想しています。ただし、部品の側だけでは効かない機能もあります。クロスオリジン分離は、外側の Excel のページ (`excel.html`) が COOP/COEP のヘッダーを返さない限り成り立ちません (設定の表の `useCrossOriginIsolatedWebPreviewer` を参照)。こうした機能は、Excel 側の対応も待つことになります。
