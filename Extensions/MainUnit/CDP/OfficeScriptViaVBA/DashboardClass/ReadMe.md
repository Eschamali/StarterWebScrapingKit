# DashbordTest

VBA から CDP 経由で、Excel のキャンバス (`workbook.dashboards`) を操作する Demo です。\
キャンバスは、ワークシートと同じ並びに置ける「html で描くシート」です。この Demo では **WebView2ワークシート** と呼んでいます。

キャンバスを操作する API は Office.js にしかないため、コード エディター (Officeスクリプト) のページの Office.js を CDP で呼び出します。\
呼び出し方は、`Worksheets` / `Worksheet` に近い書き方ができるラッパークラスにまとめました。

> [!WARNING]
> **`workbook.dashboards` は、ドキュメントにも型定義にも載っていない beta の API です (2026/12/04 時点)。**\
> お使いの Excel にまだ無い場合や、Office 側の更新で名前や動きが変わる場合があります。

***

## ファイル構成

```
DashbordTest/
├── ReadMe.md
├── ExcelDashboardCollection.cls     ← workbook.dashboards のラッパー (Worksheets に相当)
├── ExcelDashboard.cls               ← キャンバス1つのラッパー (Worksheet に相当)
├── Demo_WebView2Sheet.bas           ← 一通りの API を触る Demo と、html の Dump
├── WithSafeTimer/                   ← 応用編：キャンバスからワークシートへ書き戻す (双方向)
│   ├── Demo_WebView2SheetAdvanced.bas
│   ├── exCDP_DashCanvasBridge.cls   ← 橋渡し役の拡張クラス
│   ├── SafeTimer.cls                ← ↓ VBA-SafeTimer (https://github.com/cristianbuse/VBA-SafeTimer)
│   ├── LibTimers.bas
│   └── TimerForm.frm / TimerForm.frx
└── WithRuffle/                      ← 応用編：Flash (SWF) をキャンバスで動かす
    └── Demo_WebView2SheetFlash.bas
```

まずは直下の3ファイルをインポートして、`Demo_WebView2Sheet.bas` から試してください。`WithSafeTimer/` は、直下の3ファイルが動いてからで構いません。

***

## 動作条件

| 項目 | デスクトップ版 Excel | Web 版 Excel |
| --- | --- | --- |
| 接続先 | コード エディターの WebView2 (ポート 9222) | Excel を開いている Edge (DevToolsActivePort) |
| 事前準備 | `Dash_CodeEditorInit` を実行して、デバッグポートを開けた状態でコード エディターを起動する | Edge のリモートデバッグを有効にし、Web 版 Excel でコード エディターを表示しておく |
| コード エディターの探し方 | タブの URL (`$$$$16#/edit`) | Excel ページ内の iframe (URL に `index.html#/edit`) |
| `ConnectCodeEditor` の呼び方 | `ConnectCodeEditor` (既定) | `ConnectCodeEditor(True)` |

- `Dash_CodeEditorInit` は、WebView2 を一度片付けてから起動し直します。**現状、初回は2回実行しないとうまくいかないようです。** 開いていた作業ウィンドウやキャンバスの表示も読み直されます。
- サンプルデータは、定数 `ConnectBookName` (既定は `WebView2OnWorkSheet.xlsx`) のブックに作ります。CDP で接続しているブックと同じものにしてください。
- 操作の対象は、**アクティブブックではなく、CDP で接続しているブック** です。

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

| メンバー | Office.js | 内容 |
| --- | --- | --- |
| `Init(CodeEditor)` | ― | コード エディターの `CDPContext` を預けます |
| `GetCount()` | `dashboards.getCount()` | キャンバスの数 |
| `Items` | `dashboards.items` | すべてのキャンバス (`ExcelDashboard` の Collection) |
| `Add(Name, Content, [DataBindings], [ContentType])` | `dashboards.add(name, properties)` | キャンバスを作ります |
| `GetItem(Name)` | `dashboards.getItem(name)` | 名前で取ります。無ければエラー。既定メンバー |
| `GetItemAt(Index)` | `dashboards.getItemAt(index)` | 何番目かで取ります (0 から) |
| `GetItemOrNullObject(Name)` | `dashboards.getItemOrNullObject(name)` | 名前で取ります。無ければ `IsNullObject` が True |
| `GetActiveDashboardOrNullObject()` | `workbook.getActiveDashboardOrNullObject()` | いま前面にあるキャンバス |
| `For Each` | ― | `Items` と同じものを回します |

### ExcelDashboard

| メンバー | Office.js | 内容 |
| --- | --- | --- |
| `Name` | `dashboard.name` | キャンバスの名前 |
| `IsNullObject` | `dashboard.isNullObject` | 見つからなかったとき True |
| `Properties` | `dashboard.properties` | 設定 (`BiDiCDPJConv`)。`{"contentType", "content", "dataBindings"}` の形 |
| `UpdateProperties(Content, [DataBindings], [ContentType])` | `dashboard.updateProperties(properties)` | 設定を丸ごと置き換えます |
| `Activate()` | `dashboard.activate()` | 前面に出します |
| `Delete()` | `dashboard.delete()` | 削除します |

`ContentType` は `cHtml` / `cJavaScript` / `cJsx` / `cJsxWithTailwinds` です。省くと Office.js 側の既定 (Html) になります。\
Office.js が例外を出したときは VBA のエラーとして上げます。`Err.Description` は「コード: メッセージ」です。

***

## デモ一覧

### Demo_WebView2Sheet.bas

| マクロ | 内容 | 使う API |
| --- | --- | --- |
| `任意の単純なhtmlシートを追加` | 時計とマウス追従のキャンバス「クロック」を作ります | `Add` |
| `履歴演出html挿入` | 時計＋変更履歴のキャンバスを作ります。表のセルを書き換えると履歴に積まれます | `Add` (データ連携あり) |
| `WebView2ワークシート情報列挙` | キャンバスを一覧表示します | `GetCount` / `For Each` / `Properties` |
| `ActiveWebView2ワークシート情報表示` | 前面にあるキャンバスを表示します | `GetActiveDashboardOrNullObject` |
| `選択名称WebView2ワークシートを表示` | 名前 (または番号) で前面に出します | `GetItem` / `GetItemAt` / `Activate` |
| `既存WebView2ワークシートを更新` | 中身とデータ連携を置き換えます | `GetItemOrNullObject` / `UpdateProperties` |
| `既存WebView2ワークシートを削除` | 名前を指定して削除します | `GetItemOrNullObject` / `Delete` |
| `通信テスト` | 外部の画像・script・fetch・WebSocket などを試し、結果と CSP 違反を表示するキャンバスを作ります | `Add` |
| `StartWebView2SheetDump` | すべてのキャンバスを、指定フォルダへ保存します (下記) | `For Each` / `Properties` |

html 素材には、ほかに「キャンバスピアノ」(`Html_Piano`) と「ファイル取り込み」(`Html_FileImport`) があります。コメントアウトした行を差し替えると試せます。

### キャンバスの Dump (`StartWebView2SheetDump`)

キャンバス1つにつき､次の2ファイルを保存します｡

| ファイル | 中身 |
| --- | --- |
| `名前.Html` など (拡張子は contentType) | 見た目を作っている html (`content`) |
| `名前.json` | データ連携の情報 (`dataBindings`) |

Html がデータ連携以外の方法でワークシートの値を読んでいる場合､その読み先までは保存しません｡

***

## WithSafeTimer (応用編：双方向)

キャンバスの操作を、ワークシートに書き戻す Demo です。\
Excel 側の書き込みの仕組みがまだ使えないため、VBA が CDP で「橋渡し役」になって、双方向の動きを再現しています。

| マクロ | 内容 |
| --- | --- |
| `アンケートhtml挿入と橋渡し開始` | アンケートのキャンバスを作ります。「回答する」を押すと、回答テーブルにすぐ行が増えます |
| `Reactカンバンhtml挿入と橋渡し開始` | React のカンバンを作ります。カードを動かすと、タスク表の「状態」「並び」が変わります |
| `WebView2ワークシート橋渡し停止` | 橋渡しを止めて、接続を切ります |

インポートするのは、フォルダ内のすべてのファイル (`Demo_WebView2SheetAdvanced.bas`、`exCDP_DashCanvasBridge.cls`、SafeTimer 一式) と、直下のラッパークラス2つです。

> [!IMPORTANT]
> - 終わったら、必ず `WebView2ワークシート橋渡し停止` で止めてください。
> - 橋渡しの動作中に、ほかの Demo (コード エディターへの接続) を動かすと、橋渡しの接続が切れて止まります。
> - カンバンは、React などのライブラリを CDN から取ってきて、ブックのライブラリ表に置きます。配布する前に、各ライブラリのライセンスを確認してください。

仕組みは､次のとおりです｡

- キャンバス側の html が、変更した行を `window.__dashNotify` で VBA に渡します。
- VBA 側は SafeTimer (50ms 間隔) で受け取り、Office.js でテーブルへ書き込みます。
- 詳しくは `exCDP_DashCanvasBridge.cls` の冒頭のコメントを参照してください。

動作を確かめたのはデスクトップ版だけです｡Web 版での橋渡しは､まだ試していません｡

***

## WithRuffle (応用編：Flash)

Flash エミュレーター [Ruffle](https://ruffle.rs/) の本体と SWF をセルに置き、キャンバスで Flash を動かす Demo です。キャンバスの中は html / CSS / JavaScript だけで、データはすべてデータ連携で受け取ります。キャンバスは通信できないので、ブックを保存すれば、そのブックだけで動きます。

| マクロ | 内容 |
| --- | --- |
| `Flash用Ruffle本体をシートに置く` | Ruffle の zip を選び、`ruffle.js` と wasm を表 `FlashData` に置きます (最初の1回) |
| `Flash用SWFをシートに置く` | SWF と、SWF の場所として見せる URL を表 `FlashData` に置きます (SWF を替えるたび) |
| `Flash用追加ファイルをシートに置く` | SWF が後から読み込むファイル (別の SWF・XML・画像など) を `file:名前` の行で置きます (必要なときだけ) |
| `Flash用追加フォルダーをシートに置く` | フォルダーを選び、中のファイルを全部 (下のフォルダーも) `file:相対パス` の行で置きます |
| `Flashワークシート挿入` | データ連携を組み直して、キャンバス「Flash」を作ります |

Ruffle と SWF の両方がそろうと、上の4つは最後にキャンバス「Flash」を自動で作り直します。インポートするのは、`Demo_WebView2SheetFlash.bas` と直下のラッパークラス2つです。

用意するもの:

- Ruffle の **ウェブ版 (selfhosted)** の zip。https://ruffle.rs/ のダウンロードページ、または GitHub の Releases から入手してください。展開済みのフォルダーでも構いません (`PutRuffle` にフォルダーを渡します)。
- 動かす SWF。ほかのファイル (SWF・XML など) を読み込む SWF なら、読み込まれる側のファイルも (元のファイル名のまま)。

表 `FlashData` には、次の3つを置きます。

| 置くもの | 表の Name | 置くマクロ | 名前について |
| --- | --- | --- | --- |
| Ruffle 本体 | `ruffle.js` / `ruffle.wasm` | `Flash用Ruffle本体をシートに置く` | zip を選ぶだけです (最初の1回) |
| 起点の SWF | `swf` / `swf-url` | `Flash用SWFをシートに置く` | ファイル名は何でも構いません。SWF の場所として見せる `swf-url` の URL を入れます |
| 追加ファイル (SWF・XML など) | `file:元のファイル名` | `Flash用追加ファイルをシートに置く`、または `Flash用追加フォルダーをシートに置く` | 起点の SWF が読み込むときの名前で置くので、元のファイル名のままにします (必要なときだけ、いくつでも) |

ファイルが多いときや、フォルダー分けされているときは、サイトの作りどおりに保存したフォルダーを `Flash用追加フォルダーをシートに置く` で丸ごと置けます。選ぶのは SWF と同じ階層にあたるフォルダーです。例えば SWF が `http://example.com/game/main.swf` で、`http://example.com/game/Parameters/text.xml` を読むなら、`game` にあたるフォルダーを選ぶと `file:Parameters/text.xml` で置かれます。置く前に、今ある追加ファイルの行を全部外すかを聞きます。

追加ファイルの場所は、`swf-url` のフォルダーを基準に決まります。置き場所を確かめる SWF では、起点の SWF の本来の URL を `swf-url` に入れてください。追加ファイルが要るかどうかは、再生したときにキャンバスの下に「表に無いファイルを読もうとしています: file:○○」が出るかで分かります。

仕組みは､次のとおりです｡

- 表 `FlashData` (列は `Name` / `Data`) に、1セル 32,000 文字ずつ並べます。`ruffle.js` はテキストのまま、wasm と SWF は Base64 にします。合計で約 650 行 (約 2,100 万文字) になります。
- 表を約 400 万文字ごとの行範囲に分けて、データ連携のキー `flash1`、`flash2`、… につなぎます (下の「既知の制約」の容量の上限のため)。html は全部のキーを読んでつなげます。
- Ruffle は wasm と SWF を `fetch` で取りに行きます。html がこの `fetch` を差し替えて、セルから持ってきたバイト列を返します。
- SWF の場所 (`_url`) は、表の `swf-url` の URL に見せかけます。置き場所を確かめる SWF (サイトロック) 向けです。空欄なら `movie.swf` として読み込みます。
- 日本語: Ruffle 内蔵のフォントには日本語が無いので、端末のフォントで描く文字 (デバイスフォント) はブラウザーのフォントで描かせます (`deviceFontRenderer: "canvas"`)。そのままだと Windows に無いフォント (Noto Sans) の代わりに行の高さの大きいフォントが使われ、文字が欄からはみ出すので、既定で MS ゴシックに差し替えています。キャンバスの下の「文字」ボタンで、フォントと大きさ (50〜150%) を変えられます。設定はその PC に SWF ごとに保存され、適用するとゲームは最初からになります。また Ruffle は Shift_JIS のテキストを読めないので、テキストの追加ファイル (XML など) が UTF-8 でなければ、Shift_JIS とみなして UTF-8 に直して渡します。手で UTF-8 に変換しなくても構いません。
- SWF が別のファイルを読み込む (`loadMovie` など) ときは、そのファイルも `file:名前` の行で表に置きます。相対パスは `swf-url` のフォルダーから解決し、読み込んだファイルの場所もその URL に見せかけます。名前が URL と合わないときは、ファイル名だけでも探します (大文字小文字は区別しません)。
- 表に無いファイルを読もうとすると、キャンバスの下に「表に無いファイルを読もうとしています: file:○○」と出ます。この ○○ を名前にして `Flash用追加ファイルをシートに置く` で置いてください。失敗するとすぐ読み直す SWF もあるので、表に無いファイルに失敗を返すのは1回だけにしています。2回目からは返さずに待たせるので、SWF はそこで止まったように見えます。ファイルを元の名前のまま保存しておけば、聞かれた名前は変えずに済みます。

> [!IMPORTANT]
> - データとキャンバスは、定数 `ConnectBookName` のブックに作ります。マクロを動かす Excel で、そのブックを開き、そのブックでコード エディターを開いてください。Office.js はアクティブなブックに対して動くため、キャンバスを作るときにそのブックを前面に出します。
> - 配布するときは、Ruffle のライセンス (MIT / Apache-2.0) の表記を同梱してください。SWF は、その権利者の許可を確認してください。
> - 音は、プレイヤーをクリックしてミュートを解除すると鳴ります。

デスクトップ版で、Ruffle の zip の展開からキャンバスの再生まで確かめました (Ruffle 0.9.0 nightly 2026-12-05)。保存したブックを Web 版で開いても、同じように再生できました (キー6つ、それぞれ約 400 万文字)。別の SWF を読み込む SWF も、デスクトップ版で、読み込まれる側を追加ファイルとして置いて再生できました。起動時に XML を読む SWF も、フォルダーごと置いて、デスクトップ版と Web 版の両方でゲーム画面まで動き、日本語も表示されました。

***

## 既知の制約

- `Add` は、既にあるキャンバスやシートと同じ名前、シート名に使えない文字、長すぎる名前、空の名前のとき、どれも `InvalidArgument` で失敗します (理由は返ってきません)。
- キャンバスの名前を変える API はありません。
- `UpdateProperties` は設定を丸ごと置き換えます。`DataBindings` を省くと、データ連携が外れます。
- `Properties` で読み戻した `contentType` は、Jsx で作ったものでも `Html` と返ってきました。
- データ連携1つ (`getDataBindingValue` 1回) で運べる量には上限があります。実測で、デスクトップ版は約 20MiB、Web 版は約 5MiB (JSON の文字数) でした (2026/12/05 時点)。超えてもエラーにならず、デスクトップ版は待ったまま、Web 版は 30 秒後に `undefined` が返ります。大きなデータは、範囲 (`シート名!A2:B126` など) で分けて、別々のキーにつないでください。
- キャンバスの中身は sandbox の iframe で動いています。デスクトップ版ではこの iframe が CDP の target として出てこないため、`getTab` の URL 指定ではキャンバスの中身を見つけられません (Web 版では見つかります)。
