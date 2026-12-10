# CopilotPerformanceEmu

Excel の Copilot がブックを編集すると、変えたセルの外周に、緑・青・紫と色が変わる枠が出ます。\
この枠は、Office.js の `Worksheet.gridFoils` で付けられていました。ここでは、VBA から CDP でコード エディターの Office.js を呼び、同じ枠を好きな範囲に付けたり消したりします。\
Copilot が編集したシートの見出しに付く点は、Copilot のアドインからの編集にしか付かず、この Demo では付けられません ([シート見出しの点](#シート見出しの点-copilot-のアドインだけ) を参照)。

> [!WARNING]
> **`gridFoils` は、ドキュメントにも型定義にも載っていない beta の API です (2026/12/09 時点)。** 書いてあることは、デスクトップ版 Excel (16.0.20802) で確かめた結果です。Web 版はまだ試していません。Office 側の更新で、名前や動きが変わる場合があります。

***

## ファイル構成

```
CopilotPerformanceEmu/
├── ReadMe.md
└── Demo_CopilotFoil.bas      ← 選択範囲に枠を付ける・3 秒だけ付ける・すべて消す・操作画面を開く
```

***

## 使う前に

- 依存するもの: `Demo_CopilotFoil.bas` のほかに、本体の CDP クラス一式 (`CDPBrowser`, `CDPContext`, `CDPCoreViaWebSocket`, `BiDiCDPJConv`, `CDPHelpers` など) と、参照設定の Microsoft Scripting Runtime (`Dictionary`) が要ります。
- デスクトップ版: デバッグポート (定数 `OpenDesktopExcelDebugPort`、既定 9222) を開けた状態で、コード エディターを開いておいてください。`Demo_CopilotFoil.bas` にある `DebugModeCodeEditorInit` で開けられます。
- Web 版: Edge の `edge://inspect/#remote-debugging` でリモートデバッグを許可し、Web 版 Excel でコード エディターを開いてから、各マクロの `ConnectCodeEditor(UseWeb:=False)` を `True` にしてください (試していません)。
- 枠を付ける先は、**コード エディターを開いているブック** です。マクロを書いたブックではありません。

***

## 使い方

| マクロ | すること |
| --- | --- |
| `選択範囲にCopilotの枠を付ける` | 選択範囲に枠を付けます。消すまで残ります |
| `選択範囲にCopilotの枠を3秒だけ付ける` | 選択範囲に枠を付け、3 秒たったら消します |
| `Copilotの枠をすべて消す` | この Demo で付けた枠を、すべてのシートから消します |
| `Copilotの枠の画面を開く` | コード エディターの上に、ボタンで枠を付け外しする画面をかぶせます (下の「操作画面」) |
| `Copilotの枠の画面を閉じる` | かぶせた画面を外して、コード エディターの画面に戻します。付けた枠は消えません |

ほかのマクロから呼ぶときは、次の2つの関数を使います。どちらも、うまくいったときは `"OK "` で始まる説明を、失敗したときは理由を返します。

```vba
'範囲を指定して付ける (Address を省くと選択範囲、SheetName を省くとアクティブなシート)
Debug.Print AddCopilotFoil("B2:D10", "売上データ")

'5 秒だけ付けて消す
Debug.Print AddCopilotFoil("B2:D10", "売上データ", 5)

'すべて消す
Debug.Print RemoveAllCopilotFoils()
```

- セルの値や書式は変えません。付くのは見た目の枠だけです。
- 枠はブックに保存されません。ブックを閉じると消えます。

### 操作画面

`Copilotの枠の画面を開く` を実行すると、コード エディターの作業ウィンドウに、次の画面がかぶさります。画面はコード エディターのページの中で動くので、マクロが終わったあとも、VBA なしでボタンを押せます。

| 項目 | すること |
| --- | --- |
| 選んでいる範囲 | Excel で選んでいる範囲を表示します。選択を変えると、表示も変わります (`workbook.onSelectionChanged`。使えないときは 1.5 秒ごとに読む) |
| 範囲 | 空なら選んでいる範囲に付けます。`B2:D10` (アクティブなシート) や `売上データ!A1:C5` のようにも書けます |
| 枠を付ける | 消すまで残る枠を付けます |
| 3 秒だけ付ける | 付けて、3 秒たったら消します |
| 付けた枠をすべて消す | コード エディターから付けた枠を、すべてのシートから消します。マクロ `Copilotの枠をすべて消す` と同じです |
| ログ | 付けた範囲・消した数・エラーを、新しいものから表示します |

- 画面の × か、マクロ `Copilotの枠の画面を閉じる` で外れます。外すと、選択の変更イベントも外れます。
- 枠の見た目は、モジュール冒頭の定数 `FoilBorderColor`・`FoilGradientColor`・`FoilTintColor` を、開くときに渡しています。
- 画面から付けた枠も、マクロから付けた枠も、どちらもコード エディターのページが付けた枠です。どちらから消しても、まとめて消えます。

***

## Script Lab とOfficeスクリプトからは使えない

アドインの [Script Lab](https://learn.microsoft.com/office/dev/add-ins/overview/explore-with-script-lab) から同じことをするスニペットも作りましたが、`gridFoils` を呼ぶと `AccessDenied` (この操作を実行するための十分な権限がありません、httpStatusCode 401) になりました。Libraries を beta 版の Office.js にしても同じです (デスクトップ版、2026/12/09)。

| Script Lab から呼んだもの | 結果 |
| --- | --- |
| `worksheet.gridFoils` を読む (`items` の load) | `AccessDenied` |
| `worksheet.gridFoils.add(range)` | `AccessDenied` |
| `workbook.inPreviewMode()` | `AccessDenied` |
| `workbook.dashboards.getCount()` (キャンバス) | 通る |

Officeスクリプトとして実行したスクリプトの中から呼んでも、`AccessDenied` (要求された操作を実行することはできません) でした。スクリプトの実行環境では、`globalThis.Excel.run` で Office.js を呼べます (シートの数は読めました) が、枠は断られます。

| Officeスクリプトの中から呼んだもの | 結果 |
| --- | --- |
| `ExcelScript.Worksheet` に枠のメソッドがあるか | ない (名前に foil・preview・copilot を含むものは無かった) |
| `Excel.run` で `worksheet.gridFoils` を読む | `AccessDenied` |
| `Excel.run` で `worksheet.gridFoils.add(range, options)` | `AccessDenied` |
| `Excel.run` で `workbook.inPreviewMode()` | `AccessDenied` |

呼ぶ場所ごとにまとめると、次のとおりです。コード エディターの「ページ」と、そこで ▷ を押したときにスクリプトが動く「実行環境」(別の Worker) は、別の場所として扱われています。

| 呼ぶ場所 | キャンバス (`dashboards`) | 枠 (`gridFoils`) |
| --- | --- | --- |
| コード エディターのページ (CDP で入る。この Demo) | 使える | 使える |
| Script Lab | 使える | `AccessDenied` |
| Officeスクリプトの実行環境 | `AccessDenied` | `AccessDenied` |

- Copilot 用の API は、コード エディターのページや Copilot のような、Office 自身の機能のページにだけ許されているようです。Script Lab は、ほかのアドインと同じ扱いでした。キャンバスは Script Lab からも呼べるので、beta 版の API がすべて止められているわけではありません。
- なぜ API ごとに許される場所が違うのかは、分かっていません。
- そのため、枠を付けるには、この Demo のように CDP でコード エディターのページの Office.js を呼ぶ必要があります。

***

## 仕組み

### 枠を付ける API

beta 版の Office.js (`excel.js`、`excel-win32-16.01.js`) に、次の API が入っていました。正式版の Office.js と、型定義 (`@types/office-js`、`@types/office-js-preview`) には入っていません。

| API | 中身 |
| --- | --- |
| `Worksheet.gridFoils` | 枠 (GridFoil) の集まり。`add(range, options)`・`getItem(id)`・`removeAll()` を持つ |
| `GridFoil` | 枠 1 つ。`id`・`options`・`range`・`dismiss()` を持つ |
| `GridFoilOptions` | `borderColor`・`gradientColor`・`tintColor` の3つ |

この Demo は、次の JavaScript をコード エディターのページで動かしています。

```js
await Excel.run(async (context) => {
  const range = context.workbook.getSelectedRange();
  const foil = range.worksheet.gridFoils.add(range, {
    borderColor: "copilotBorder",
    gradientColor: "copilotGradient",
    tintColor: "copilotTint",
  });
  foil.load("id");
  await context.sync();
  // 消すとき: worksheet.gridFoils.getItem(foil.id).dismiss()
});
```

### options の値

`options` には、色そのものではなく、Excel が用意した名前を渡します。Copilot が付けた枠の `options` を読むと、3つとも次の名前でした。

| キー | Copilot の枠の値 |
| --- | --- |
| `borderColor` | `"copilotBorder"` |
| `gradientColor` | `"copilotGradient"` |
| `tintColor` | `"copilotTint"` |

ほかの値も試しました。

| 渡した options | 受け付けたか | 見た目 |
| --- | --- | --- |
| 上の3つの名前 | 受け付けた | Copilot と同じ虹色の枠 |
| 省略 / `{}` | 受け付けた | 薄い青の塗りと、黒い枠 |
| `#107C41` や `red` などの色 | 受け付けた (読み戻すとそのまま入っている) | 薄い青の塗りと、黒い枠 (色は使われない) |
| `"#107C41,#0078D4"` (カンマ区切り) | 受け付けた | (見た目は試していない) |
| 配列・数値、options に文字列を渡す | `InvalidArgument` | − |
| 知らないキー (`type` など) | エラーにならずに無視 | − |

### 枠はアドインごとに分かれている

`gridFoils` の一覧 (`items`) に出るのは、**そのページ (アドイン) が付けた枠だけ** でした。

- コード エディターから読むと、Copilot が付けた枠は出てきません。Copilot のページの中から読むと出てきます。
- そのため、`Copilotの枠をすべて消す` (`removeAll`) で消えるのは、この Demo で付けた枠だけです。Copilot の枠は消えません。
- 見た目は、どのページから付けても同じでした。Copilot のページから付けた枠と、コード エディターから付けた枠は、どちらも虹色になりました。

### Copilot 自身の付け方

Copilot の作業ウィンドウ (これもアドインのページです) の JavaScript を見ると、Copilot は `gridFoils.add` を使わず、`Workbook` の次のメソッドを `Excel.run` で呼んでいました (どれも beta 版にだけあります)。

| メソッド | Copilot での使われ方 |
| --- | --- |
| `openCopilotContext({promptId})` / `closeCopilotContext(promptId)` | Copilot が書いたスクリプトの実行を前後で囲み、その中の編集を「Copilot の変更」として記録する |
| `setRevisionFoils(変更の ID の配列, promptId, false)` | 変更したセルに枠を付ける。そのあと `gridFoils` の最初の枠の場所へ選択を移す |
| `canRevertRevisions` / `revertRevisions` | 変更の一覧から「元に戻す」を押したときに、その変更を取り消す |
| `mapCopilotSteps`、`upsertPromptChangeIntent` | 作業の手順と変更の対応、依頼の意図を記録する |
| `exportRevisions()` | ブックの変更履歴を zip に書き出し、そのパスを返す |

- `setRevisionFoils` に渡す「変更の ID」は、`exportRevisions()` の zip の中の `xl/revisionEx/revStream1.xml` にある、変更ごとの `uid` (`{XXXXXXXX-…}` の形) でした。Copilot がした変更には、`ai.promptID` と `ai.conversationID` も記録されています。
- 終わった依頼の変更の ID で `setRevisionFoils` を呼ぶと、エラーにはなりませんでしたが、枠は出ませんでした。

***

## シート見出しの点 (Copilot のアドインだけ)

Copilot がブックを編集している間は、編集されたシートの見出しの、名前の左に緑の点が付きます。作業が終わって変更を確定すると、点は消えます。

この点は、Office.js から直接付ける API が見当たりませんでした。beta 版の Office.js にも、Copilot のアドインの JavaScript にも、シート見出しに触る処理はありません。Excel 本体が、「Copilot の変更」が記録されたシートに自分で付けているようです。

### プレビュー モード

Copilot は、ブックを編集する前に「プレビュー モード」に入っていました。プレビュー モードの間の変更は仮の変更として扱われ、作業ウィンドウで「保持」か「元に戻す」を選ぶまで確定しません。点が付いていたブック (2 冊) は、どちらもプレビュー モード中で、Copilot の変更が記録されていました。

| メソッド (どれも `Workbook`、beta 版だけ) | 中身 |
| --- | --- |
| `enterPreviewMode()` | プレビュー モードに入る |
| `exitPreviewMode(applyChanges)` | プレビュー モードを抜ける。Copilot は「保持」で `true`、そのほかで `false` を渡していた |
| `inPreviewMode()` | プレビュー モード中か |
| `hadCopilotRevisionsInCurrentChangeTrackingSession()` | 今の記録の中に、Copilot の変更があるか |
| `getPreviewModeRevertibilityStatus()` | 変更を取り消せるか (`revertAvailable`) |
| `revertPreviewModeChanges()` | プレビュー モードの変更を取り消す |

### 試したこと

WebView2OnWorkSheet で、空いているセル (「月次目標」と「Sheet1」の E1) に文字を書き、見出しに点が付くかを見ました。

| 試したこと | Copilot の変更として記録 (`hadCopilotRevisions…`) | 見出しの点 | 書いたセルの虹色の枠 |
| --- | --- | --- | --- |
| 開いていないシートに、`gridFoils.add` で枠を付ける | − | 付かない | (付けた枠だけ) |
| コード エディターから、プレビュー モードに入って書く | false | 付かない | 付かない |
| コード エディターから、プレビュー モードに入り、`openCopilotContext` / `closeCopilotContext` で囲んで書く | false | 付かない | 付かない |
| **Copilot のアドインのページから**、同じ手順で書く | **true** | **付いた** (開いているシートにも) | **自動で付いた** |

API も手順も同じで、違うのは呼び出したアドインだけでした。Excel は、Copilot のアドインから来た編集だけを「Copilot の変更」として記録し、それを元に見出しの点とセルの枠を付けているようです。

- 虹色の枠: どのアドインからでも `gridFoils.add` で付けられる (この Demo)
- 見出しの点: Copilot のアドインからの編集にしか付かない

Copilot のアドインのページから書く方法は、Copilot になりすまして変更履歴に「AI の変更」(`ai.promptID` 付き) を作ることになるため、Demo には入れていません。

### 後片付けで分かったこと

- `exitPreviewMode(false)` でプレビュー モードを抜けても、書いた値は残りました。値は、セルの中身を消して手で戻しました。
- `revertPreviewModeChanges()` は、`revertAvailable` が false のとき、変更を取り消さずに Excel の「バージョン履歴」を開きました (戻り値は `revertOutcome: "VersionHistoryPresented"`)。
- Copilot の変更として記録されたあとにプレビュー モードを抜けると、`hadCopilotRevisions…` は false に戻り、自動で付いた枠は `dismiss()` で消せました。

***

## 確かめたこと (2026/12/09、デスクトップ版 16.0.20802)

| 試したこと | 結果 |
| --- | --- |
| `AddCopilotFoil("G4:G6", "受注エンティティ", 2)` | 付いて、2 秒後に消えた |
| `AddCopilotFoil("G9:G11", "受注エンティティ")` | 付いたまま残った。見た目は Copilot と同じ虹色 |
| `AddCopilotFoil()` (選択範囲) | 選んでいたセルに付いた |
| `AddCopilotFoil("G1", "無いシート")` | 「付けられませんでした: 要求されたリソースは存在しません。」 |
| `RemoveAllCopilotFoils()` | 「受注エンティティ: 2 個」を消した。もう一度呼ぶと「消す枠はありませんでした」 |
| `Copilotの枠の画面を開く` | 画面がかぶさり、選んでいる範囲 (`Sheet1!K18`) が表示された |
| 画面: 範囲 `受注エンティティ!G4:G6` で「3 秒だけ付ける」 | 付いて、3 秒後に消えた |
| 画面: 範囲を空にして「枠を付ける」 | 選んでいたセルに付いた |
| 画面: 「付けた枠をすべて消す」を 2 回 | 「Sheet1: 1 個」を消し、2 回目は「消す枠はありませんでした」 |
| 画面: 範囲 `無いシート!A1` で「枠を付ける」 | ログに「エラー: 要求されたリソースは存在しません。」 |
| `Copilotの枠の画面を閉じる` | 画面と、追加した style が外れた |

## 分かっていないこと

- **枠が消える条件**: 付けた枠が、いつの間にか消えていたことがありました (`getItem` で `ItemNotFound`)。選択を動かしたときか、時間で消えるのかは分かっていません。この Demo で付けた枠は、確かめた範囲では、消すまで残っていました。
- **Web 版**: 試していません。
