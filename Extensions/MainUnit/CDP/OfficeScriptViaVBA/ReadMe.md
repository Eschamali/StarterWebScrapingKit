# OfficeAddinViaVBA

VBA から CDP で Excel の「コード エディター」のページに入り、そこに読み込まれている **Office.js (Excel JavaScript API)** を直接呼ぶ拡張です。\
アドインを作ることも、マニフェストを配置することもなく、VBA だけで Office.js を使えます。いわば **即席の Office アドイン** です。\
デスクトップ版 Excel と、Edge で開いた Web 版 Excel の両方を対象にしています。

> \[!WARNING]
> **Microsoft が公開している使い方ではありません。** コード エディターは本来 Officeスクリプトを書くための画面ですが、ここでは「Office.js が読み込まれていて、Excel 本体とつながっているページ」として借りているだけです。Officeスクリプトは実行しません。\
> コード エディターのページの作りや、アドインの WebView2 の置き場所に依存しているため、Office 側の更新で動かなくなる可能性があります。

> \[!TIP]
> **VBA のオブジェクト モデルに無い機能を、VBA から使えます。** 例えば、セルの Entity / リストを JSON のまま読み書きする `range.valuesAsJson`、キャンバス (`workbook.dashboards`)、Copilot の枠 (`gridFoils`) は、Office.js にしかありません。\
> また、Web 版 Excel のシートは Canvas で描画されるため、画面の DOM からはセルを扱いにくくなっています。Office.js なら、Canvas を通さずにセルを読み書きできます。

***

## ファイル構成

```
OfficeAddinViaVBA/
├── ReadMe.md
├── BasicDemo_OfficeJS.bas          ← 基本の Demo。接続儀式と、Office.js を呼ぶ一通りの書き方 (まずはここから)
├── DashboardClass/                 ← 応用編：キャンバス (workbook.dashboards) を Worksheets 風に操作する
├── CopilotPerformanceEmu/          ← 応用編：Copilot の虹色の枠 (gridFoils) を好きな範囲に付ける
└── ReadyFunction-ENTITY/           ← 応用編：Entity / リストのセルを valuesAsJson で読み書きする
```

`BasicDemo_OfficeJS.bas` は、接続儀式 (`DebugModeCodeEditorInit` / `ConnectCodeEditor`) を自分の中に持っていて、ほかの bas やクラスに頼りません。まずはこれだけを取り込んで試してください。\
応用編の bas も、接続の処理はそれぞれの中に持っています (定数の名前や引数は、bas によって少し違います)。応用編で要るファイルと使い方は、それぞれのフォルダーの ReadMe を見てください ([応用編](#応用編)を参照)。

***

## 仕組み

```mermaid
flowchart LR
    A["VBA<br/>(標準モジュール)"] -->|"CDP (WebSocket)<br/>Runtime.callFunctionOn / evaluate"| B["コード エディターのページ<br/>Office.js 読み込み済み"]
    B -->|"Excel.run<br/>context.sync()"| C["Excel 本体<br/>(コード エディターを開いているブック)"]
    C -->|"結果"| B
    B -->|"文字列 / JSON"| A
```

1. **接続**: コード エディターを表示している WebView2 (デスクトップ版) または Edge (Web 版) に、CDP の WebSocket でつなぎます。
2. **ページの確保**: ターゲットの一覧から、コード エディターのページを URL で探して `CDPContext` として受け取ります。
3. **実行**: `CDPContext.jsEval` で、`Excel.run(async (context) => { ... })` を含む JavaScript を実行します。`awaitPromise:=True` で、Promise が終わるまで待ちます。
4. **受け取り**: 結果は文字列で受け取ります。複数の値は JavaScript 側で `JSON.stringify` して返し、VBA 側で `BiDiCDPJConv.Parse` で読みます。

`jsEval` は、渡し方によって CDP のメソッドが変わります。

| 渡し方                    | CDP のメソッド                | JavaScript の書き方                                              |
| ---------------------- | ------------------------ | ------------------------------------------------------------ |
| `objectArguments` を付ける | `Runtime.callFunctionOn` | `async function (a, b) { ... }` のような関数宣言。引数は `arguments` で渡る |
| 付けない                   | `Runtime.evaluate`       | 式。関数宣言なら `"(" & 関数 & ")()"` のように呼ぶ形にする                       |

VBA の値を JavaScript のコードに文字列でつなぐと、引用符や改行のエスケープに気を遣います。`arguments` で渡せば、その心配がありません。Demo では、可変の値はすべて `arguments` で渡しています。

### なぜコードエディターのページなのか

Office.js を動かせる場所はほかにもありますが、使える API が場所ごとに違いました。応用編で確かめた結果をまとめると、次のとおりです (デスクトップ版、2026/12/09 時点。詳しくは [CopilotPerformanceEmu](CopilotPerformanceEmu/ReadMe.md) を参照)。

| 呼ぶ場所                             | キャンバス (`dashboards`) | Copilot の枠 (`gridFoils`) |
| -------------------------------- | -------------------- | ------------------------ |
| **コード エディターのページ (CDP で入る。この拡張)** | 使える                  | 使える                      |
| Script Lab (普通のアドイン)             | 使える                  | `AccessDenied`           |
| Officeスクリプトの実行環境                 | `AccessDenied`       | `AccessDenied`           |

コード エディターのページは Office 自身の機能のページなので、普通のアドインより多くの API が許されているようです。

***

## 動作条件

| 項目            | デスクトップ版 Excel                                                                | Web 版 Excel                                                                                                         |
| ------------- | ---------------------------------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------- |
| 接続先           | コード エディターを表示している、Office アドインの WebView2                                       | Web 版 Excel を開いている、普段使いの Edge                                                                                       |
| ユーザーデータフォルダ   | `%LOCALAPPDATA%\Microsoft\Office\16.0\Wef\webview2\2\1\EBWebView`            | Edge の `User Data`                                                                                                  |
| 接続方法          | `OpenDesktopExcelDebugPort` のポートへ接続 (`0` のときは `DevToolsActivePort` ファイルから接続) | `DevToolsActivePort` ファイルから接続                                                                                       |
| 事前準備          | `DebugModeCodeEditorInit` を実行して、デバッグポートを開けた状態でコード エディターを起動する                 | `edge://inspect/#remote-debugging` でリモートデバッグを許可し、[Web 版 Excel](https://excel.cloud.microsoft/) でブックとコード エディターを開いておく |
| コード エディターの探し方 | タブの URL (`$$$$16#/edit`)                                                     | Excel ページ内の iframe (URL に `index.html#/edit`)                                                                       |

* 外部ドライバや追加のインストール、管理者権限は不要です。

* **操作の対象は、コード エディターを開いているブックです。** マクロを書いたブック (`ThisWorkbook`) でも、アクティブブックでもありません。

***

## 使い方

### 1. 接続設定を確かめる

各 bas の冒頭に、接続設定の定数があります。

| 定数                          | 内容                                                                                          |
| --------------------------- | ------------------------------------------------------------------------------------------- |
| `OpenDesktopExcelDebugPort` | デスクトップ版で開けるデバッグポート。`0` にすると、`DevToolsActivePort` ファイルから接続します                                |
| `AddinWebView2Path`         | デスクトップ版のアドインの WebView2 の場所 (`%LOCALAPPDATA%` からの相対パス)。環境によって違う場合は、ここを直します                   |
| `ShowCodeInEditor`          | (`BasicDemo_OfficeJS.bas` のみ) 実行する関数と引数を、コード エディターにも表示します ([演出](#演出実行するコードをエディターにも表示する)を参照) |

Web 版とデスクトップ版のどちらにつなぐかは、マクロごとに `ConnectCodeEditor` の引数で選びます。`ConnectCodeEditor(UseWeb:=True)` で Web 版 Excel、`ConnectCodeEditor(UseWeb:=False)` (省略時も同じ) でデスクトップ版 Excel に接続します。

デバッグポートの既定値は、どの bas も `9222` です。

### 2. コード エディターを開く

**デスクトップ版** は、最初に `DebugModeCodeEditorInit` を実行します。デバッグポートを開ける環境変数を設定し、アドインの WebView2 を一度片付けてから、コード エディターを開き直します。

* `Private` なので、マクロの一覧には出ません。VBE でプロシージャの中にカーソルを置いて、F5 で実行してください。

* **現状、初回は2回実行しないとうまくいかないようです。**

* 開いていた作業ウィンドウやキャンバスの表示も、読み直されます。

**Web 版** は、Edge の `edge://inspect/#remote-debugging` でリモートデバッグを許可し、Web 版 Excel でブックを開いて、コード エディターを表示しておきます。

どちらも、コード エディターは1つだけ開いた状態にしてください。複数あると、最初に見つかったものに接続します。

### 3. Demo を実行する

`BasicDemo_OfficeJS.bas` の `Demo_Simple` から試してください。アクティブシートの A1 に文字列、A2 に実行日時を、Office.js で書き込みます。

***

## 自分の Office.js を動かす

`BasicDemo_OfficeJS.bas` に、次のようなマクロを足して試せます (`ConnectCodeEditor` は `Private` なので、同じ bas の中に書きます)。\
アクティブシートの範囲を読み、JSON で受け取る例です。

```vba
Sub MyOfficeJs()
    '1. 接続儀式を済ませる
    Dim CodeEditor As CDPContext
    Set CodeEditor = ConnectCodeEditor(UseWeb:=False)     'Web版Excelで試す場合は、True にします
    If CodeEditor Is Nothing Then MsgBox "コードエディタが見つかりません", vbCritical: Exit Sub

    '2. Office.js のコード (arguments で受け取る関数宣言)
    Dim Js As String
    Js = "async function (address) {" & vbLf & _
         "    try {" & vbLf & _
         "        return await Excel.run(async (context) => {" & vbLf & _
         "            const r = context.workbook.worksheets.getActiveWorksheet().getRange(address);" & vbLf & _
         "            r.load(""values"");" & vbLf & _
         "            await context.sync();" & vbLf & _
         "            return JSON.stringify(r.values);" & vbLf & _
         "        });" & vbLf & _
         "    } catch (e) {" & vbLf & _
         "        return ""NG: "" + String((e && (e.code || e.message)) || e);" & vbLf & _
         "    }" & vbLf & _
         "}"

    '3. 可変の値は arguments で渡す (各要素は "value" を持つ Dictionary)
    Dim Args(0) As Dictionary
    Set Args(0) = New Dictionary: Args(0).Add "value", "A1:C3"

    '4. 実行 (Excel.run は Promise を返すので、awaitPromise で完了まで待つ)
    Dim Result
    CDPHelpers.SetVar(Result) = CodeEditor.jsEval(Js, objectArguments:=Args, awaitPromise:=True)
    If IsError(Result) Then
        Debug.Print CodeEditor.LastJavaScriptException.Stringify
    Else
        Debug.Print Result      '[["a","b","c"],[1,2,3],...] または "NG: <エラーコード>"
    End If

    '5. 後始末
    CodeEditor.ThisCDPBrowser.DisconnectCDP
End Sub
```

書くときのコツは次のとおりです。

* **Office.js のエラーは、JavaScript 側で受け止めて文字列で返します。** Demo では、`Excel.run` を `try` / `catch` で包み、失敗したら `"NG: <エラーコード>"` を返す決まりにしています。JavaScript の例外が外まで出た場合は、`jsEval` の結果が `IsError` になり、詳細は `LastJavaScriptException` で確かめられます。

* **`context.sync()`** **の回数を減らします。** 1回の `sync` ごとに Excel との往復が起きます。`load` をまとめてから `sync` すると速くなります (`Demo_ViewBookInfo` は、全シートの調査を3回の `sync` で済ませています)。

* **VBA の** **`Date`** **は、`"yyyy-mm-ddTHH:nn:ss"`** **の文字列で届きます。** セルに日時として書くときは、JavaScript 側で Excel のシリアル値に直します (`JS_SimpleDemo` の `toSerial` を参照)。

* **長い JavaScript は、ヘルパーで1行ずつ書けます。** `InitJSList(vbLf) = 行数 - 1` で準備し、`SetJS = "..."` を1行ずつ並べ、最後に `SetJS` を読むと、改行でつないだ文字列になります。行継続記号の上限 (25回) を気にせずに書けます。

* **後始末は** **`DisconnectCDP`** **で行います。** CDP の接続を閉じるだけで、Excel や Edge は閉じません。

***

## 演出：実行するコードをエディターにも表示する

この拡張は、コード エディターの「実行」ボタンを使わず、ページの Office.js を直接呼びます。そのため、そのままではエディターの画面は何も変わりません。\
`BasicDemo_OfficeJS.bas` の `ShowCodeInEditor` を `True` (既定) にすると、実行する関数と引数を、呼び出しの形にしてエディターに表示します。

```js
// ===== VBA -> CDP -> Office.js (Runtime.callFunctionOn) =====
// 表示用です。実行はこのエディターではなく、Office.js で直接行っています
// SimpleDemo  2026/12/10 12:34:56
const text = "うみねこちゃん！";
const when = "2026-12-10T12:34:56";
(async function (text, when) { … })(text, when);
```

* 表示は結果を待たない CDP (`jsEval` の `RunAsyncCDP:=True`) で送るため、実行の速さはほぼ変わりません。

* エディターの中身は表示用のコードで上書きされ、Officeスクリプトとして自動保存されます。残したいスクリプトを開いたまま実行しないでください。

* 表示するのは Office.js のコードなので、Officeスクリプトのルールに合わず、エディターの「問題」に警告が出ます。実行には影響しません。

* エディター (Monaco Editor) のインスタンスは、DOM の `.monaco-editor` から React の内部情報をさかのぼって探しています。

***

## デモ一覧 (BasicDemo\_OfficeJS.bas)

| デモ                  | 内容                                                                                             | 書き込む先                                                 |
| ------------------- | ---------------------------------------------------------------------------------------------- | ----------------------------------------------------- |
| `Demo_Simple`       | アクティブシートの A1 に文字列 (定数 `InputText`)、A2 に実行日時を書きます                                               | コード エディターを開いているブックの、アクティブシート (上書きするので、新しいシートで試してください) |
| `Demo_ViewBookInfo` | 全シートの使用範囲・行数・列数・数式の数・エラーセルの数と場所 (先頭5件)・テーブル数・グラフ数を調べ、レポート (テーブルとグラフ) にします。調べる側のブックは書き換えません     | このマクロのブックの `OfficeJsReport` シート                       |
| `Demo_LiveMirror`   | Web 版 Excel のアクティブなシートを 0.5 秒ごとに読み取り、手元のブックに写します。前回から変わったセルは黄色に光ります。Web 版と手元の Excel を並べて試すデモです。**常に Web 版 Excel に接続します** | このマクロのブックの `OfficeJsMirror` シート                       |
| `Demo_Mandelbrot`   | マンデルブロ集合を、120フレームかけてズームしながらセルに描きます                                                             | コード エディターを開いているブックの `MandelbrotJs` シート                |
| `Demo_LifeGame`     | ライフゲーム (グライダー銃とパルサー) を、240世代進めながらセルに描きます。動いている途中に盤面のセルへ `1` を入力すると、そこにも命が生まれます                 | コード エディターを開いているブックの `LifeGameJs` シート                  |

* `OfficeJsReport` / `OfficeJsMirror` / `MandelbrotJs` / `LifeGameJs` は、無ければ作り、あれば中身を消して書き直します。描画系のシートは自動では消さないので、不要になったら手で削除してください。

* 描画系 (`Demo_Mandelbrot` / `Demo_LifeGame`) は、計算を JavaScript 側で行い、1フレーム分の値をまとめて書き込みます。色は条件付き書式のカラースケールに任せ、数値は表示形式 `;;;` で隠しています。

* ループ中に止めたいときは、Ctrl+Break で VBA を中断してください。

***

## 応用編

Office.js にしかない API を、VBA から使う Demo です。基本は、この ReadMe と同じようにコード エディターのページに入って Office.js を呼びます (`DashboardClass` の `Demo_WebView2SheetConfig.bas` だけは、キャンバスを表示する Excel のページ `excel.html` に入ります)。

| フォルダー                                                    | 使う Office.js の API           | 内容                                                                                                                                                                                                                  |
| -------------------------------------------------------- | ---------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| [DashboardClass](DashboardClass/ReadMe.md)               | `workbook.dashboards` (beta) | キャンバス (html で描くシート) を、`Worksheets` / `Worksheet` に近い書き方で作る・取る・消すラッパークラスと、その Demo。双方向の書き戻し ([WithSafeTimer](DashboardClass/WithSafeTimer/)) や、Flash を動かす応用 ([WithRuffle](DashboardClass/WithRuffle/readme.md)) もあります |
| [CopilotPerformanceEmu](CopilotPerformanceEmu/ReadMe.md) | `Worksheet.gridFoils` (beta) | Copilot がブックを編集したときに出る虹色の枠を、好きな範囲に付けたり消したりします                                                                                                                                                                       |
| [ReadyFunction-ENTITY](ReadyFunction-ENTITY/ReadMe.md)   | `range.valuesAsJson`         | JSON ファイルを、Entity / リストのセル1つとして置きます。コード エディターの上に取り込み画面をかぶせる Demo もあります                                                                                                                                              |

> \[!NOTE]
> beta の API は、ドキュメントにも型定義にも載っていません。お使いの Excel にまだ無い場合や、Office 側の更新で名前や動きが変わる場合があります。確かめた日付と Excel のバージョンは、各フォルダーの ReadMe に書いてあります。

`DashboardClass/ScriptLab/` と `ReadyFunction-ENTITY/ScriptLab/` には、同じことを Script Lab で試すスニペット (yaml) もあります。こちらは VBA も CDP も使いません。

***

## 既知の制約

* **コード エディターを開いておく必要があります。** 閉じていると、`ConnectCodeEditor` は Nothing を返します。

* **コード エディターが複数あると、最初に見つかったものに接続します。** Web 版で Excel を複数開いている場合も同じです。

* **デスクトップ版では、最初に** **`DebugModeCodeEditorInit`** **が要ります。** 現状、初回は2回実行しないとうまくいかないようです。

* **Web 版で、Edge の** **`UserDataDir`** **ポリシーなどでユーザーデータフォルダを変えている場合は、自動では接続できません。**

* **アドインの WebView2 の場所は、環境によって違う場合があります。** 接続できないときは、`AddinWebView2Path` を確かめてください。

* **Office 側の更新で動かなくなる可能性があります。** コード エディターのページの URL、アドインの WebView2 の置き場所、(演出を使う場合は) エディターの React の内部構造に依存しているためです。
