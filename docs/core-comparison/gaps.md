---
description: テスト網羅・エラー分類・型安全性・マルチブラウザ対応など、コアロジック以外に残る差分を整理し、「投資で埋まる差」と「言語の制約で埋まらない差」に切り分けます。
---

# 残る差分と、埋まらない差

ここまでの4ページで、**コアロジック（通信・振り分け・非同期・クラス構成）については構造的にかなり近い**ことを見てきました。

しかし当然ながら、Puppeteer / Playwright とキットの間には大きな差があります。このページではその差を洗い出し、 **「実装投資で埋まる差」と「言語の制約で原理的に埋まらない差」** に分類します。

## 1. テスト ―― 自動テストは回り始めた、差は広さと常時実行

| | テストのファイル | テストの件数（概算） |
| --- | --- | ---: |
| **Playwright** | `*.spec.ts` 585 ファイル（うち `tests/` 配下 549） | 約 10,400 |
| **Puppeteer** | `*.test.ts` 161 ファイル（うち `test/` 配下 84。残りは各パッケージ内） | 約 2,200 |
| **StarterWebScrapingKit** | `dev-xlflow-Test` ブランチの `Test/` に 33 モジュール（うち合否を自動で判定するものは 16） | 約 230（判定は約 700 か所） |

件数は2026年12月時点のソースを静的に数えたものです。Playwright / Puppeteer は `test()` / `it()` の呼び出し、キットはテスト用プロシージャを数えています。

Playwright は3ブラウザエンジン × 数百本のテストを CI で常時回しています。「Chrome の更新でこの操作が壊れた」を機械的に検出できる体制です。

### キット側にもテストはある

桁は2つほど違いますが、`dev-xlflow-Test` ブランチの [`Test/`](https://github.com/Eschamali/StarterWebScrapingKit/tree/dev-xlflow-Test/Test) には検証コード一式が置かれています。主なものは次のとおりです。

| モジュール | 規模 | 内容 |
| --- | --- | --- |
| `CDP/TestVBA/単体テスト/CDPElement/Test_CDPElement.bas` | 618 行 / 19 テスト / 70 アサーション | `value` / `innerText` / `checked` / Shadow DOM / iframe / ファイル入力など要素操作の全面検証 |
| `CDP/TestVBA/単体テスト/CDPElement/Test_CDPElement_ShadowDOM.bas` | 718 行 / 18 テスト / 73 アサーション | 同じ要素操作を Shadow DOM の内側で検証 |
| `CDP/TestVBA/単体テスト/CDPCore/Test_TakeEventsLimit.bas` | 648 行 / 7 テスト | **受信の途中で止めても壊れないかの検証**（後述） |
| `CDP/TestVBA/単体テスト/JsEvalResult/Test_JsEvalResult_CDP_Forxlflow.bas` | 417 行 / 49 テスト | JS の戻り値を型ごとに検証。**`xlflow test` 用の自動テスト**（後述） |
| `CDP/TestVBA/単体テスト/JsEvalResult/Test_jsEval.bas` | 618 行 / 16 テスト | `Runtime.evaluate` と `callFunctionOn`、`awaitPromise`、Unicode、JS 例外処理 |
| `CDP/TestVBA/負荷テスト/Test_AsyncBenchmark.bas` | 479 行 | **コア層のストレステスト**（後述） |
| `CDP/TestVBA/負荷テスト/ZIPDevelopment.bas` | 151 行 | **バイト単位の往復精度テスト**（後述） |
| `WebDriverBiDi/TestVBA/結合テスト/Test_BiDiAlertRace.bas` | 202 行 | BiDi でのアラート競合という再現しにくい条件の検証 |
| `WebView2/WebView2SharedBuffer/Test_WebView2SharedBuffer.bas` | 501 行 / 10 テスト | VBA とページの共有メモリの読み書き・破棄・サイズ上限 |
| `common/RPAChallenge/Test_RPAChallenge.bas` | 254 行 | rpachallenge.com を使った E2E |

要素操作・`JsEvalResult`・受信制限のテストには、同じ観点の **BiDi 版**もあります。受信制限には WebView2 版もあり、受信の仕組みの違いに合わせて期待値を変えています。

合否を自動で判定するテストは「実行して目視」ではなく、**アサーションと PASS / FAIL 集計を持つ手作りのテストハーネス**になっています。

```vb
el.value = "Hello VBA"
AssertEq "value(LetとGet)", el.value, "Hello VBA"

el.sendString "Real Key Input"
AssertEq "sendString後のvalue", el.value, "Real Key Input"

el.clearValue
AssertEq "clearValue後のvalue", el.value, ""
```

```vb
PrintHeader "テスト完了: PASS=" & passCount & " / FAIL=" & failCount & _
            " / 合計=" & (passCount + failCount)
```

検証対象の HTML フィクスチャ（`TestHtml/` 配下）も同梱されており、外部サイトの変更に左右されずにローカルファイルで再現できるようになっています。結果は `jsEval` でページ側にも書き戻され、ブラウザ上で PASS / FAIL が視覚的に確認できます。

これとは別に、配布物に同梱の `Demo_CDP` / `Demo_WebDriverBiDi` / `Demo_WebView2` が使用例兼スモークテストとして機能しています。

### 実行は `xlflow` で自動化できている

ソースだけを見ると手動テストの集まりに見えますが、実行は [`xlflow`](https://github.com/harumiWeb/xlflow)（VBA のソース同期やテスト実行を担う開発用の CLI ツール）で自動化しています。

```powershell
xlflow test --module Test_JsEvalResult_CDP_Forxlflow --session --json
```

開発用のブックにテストを取り込んでおけば、このコマンド1本で、ブラウザの起動（`BeforeAll`）、49 件のテスト、ブラウザの終了（`AfterAll`）までが続けて進みます。合否はテストごとに JSON で返るので、VBE を開いて目で追う必要はありません。1件だけの実行や、落ちたテストの自動再試行もできます。

コマンドを自分で打たなくても、**AI エージェントに「テストを実行して」と頼む**こともできます。`xlflow` には AI 向けの手順書（スキル）が付属していて、AI がコマンドの実行から JSON の結果の読み取りまでを受け持てます。

| 形 | 対象 | 実行方法 |
| --- | --- | --- |
| 1テスト＝1プロシージャ | `JsEvalResult` の CDP 版 49 件と BiDi 版 56 件 | `xlflow test` |
| まとめて実行する `RunAll_*` | 要素操作、Shadow DOM、受信制限など | `xlflow run`、または VBE |

自動判定のテスト約 230 件のうち、半分近い 105 件が `xlflow test` の形です。なお `xlflow` は開発時だけの道具で、キットを使う人には必要ありません。

### 公開 API のどこまで届いているか

合否を自動で判定するテストの中で、公開メンバーの名前が使われている割合を数えました。

| クラス | 使われている / 全体 |
| --- | ---: |
| `CDPElement` | 44 / 46 |
| `WebDriverBiDiElement` | 43 / 44 |
| `JsEvalResult` | 16 / 22 |
| `WebView2SharedBuffer` | 7 / 7 |
| `CDPContext` | 18 / 53 |
| `CDPBrowser` | 9 / 28 |
| `WebDriverBiDiContext` | 10 / 21 |
| `WebDriverBiDiMode` | 9 / 22 |

名前の一致で数えた目安で、すべての引数や失敗時の動きまで確かめたという意味ではありません。それでも傾向ははっきりしています。**要素の操作はほぼ全 API に届き、タブとブラウザの操作は3〜5割ほど**です。`PopupCatch` や `handleDialog`、`getTabForEach` などは、まだ自動判定のテストがありません。

### コア層を殴りに行くテストもある

このコーナーで扱ってきた Transport / バッファ / ディスパッチ / 非同期の4層をまとめて叩くのが `Test_AsyncBenchmark.bas` です。**30 タブ × 10 ラウンド**を回します。

```vb
Private Const NUM_TABS   As Long = 30      ' 開くタブ数
Private Const NUM_ROUNDS As Long = 10      ' 繰り返すラウンド数
```

1ラウンドの流れは、そのまま4層への負荷になっています。

| ステップ | 内容 | 効いてくる層 |
| --- | --- | --- |
| **A** | 全 30 タブへ一斉に `Page.navigate` を非同期発行（遷移先は 5 サイトからランダム） | [非同期](/core-comparison/async)（整理券方式のパイプライン化） |
| **B** | `chrome.TakeEvents` の1回のポンプで、30 タブ分の `Page.loadEventFired` を配り分けて全タブ揃うまで待つバリア | [ディスパッチ](/core-comparison/dispatch)（`sessionId` 多重化） |
| **C** | 通過したタブへ `Network.getAllCookies` と `Page.captureScreenshot` を非同期発行 | 同上 |
| **D** | スクリーンショット結果を整理券で回収 | [バッファ管理](/core-comparison/transport)（巨大 Base64 ペイロード） |

負荷のかかり方が、意図的にコア層の弱点を突く形になっています。

- **バッファ**：PNG の Base64 は1件で軽く数百 KB を超えます。それを最大 300 件流し込むので、`InitialBuffer`（1MB）からの倍々拡張、`Mid$` によるその場書き換え、`InStr` での NUL 探索がまとめて試されます
- **ディスパッチ**：`Network.enable` 済みの 30 タブから `Network.requestWillBeSent` が洪水のように飛んでくる中で、`Page.loadEventFired` を正しいタブへ配れるかを見ています
- **コマンド ID の管理**：Cookie の回収だけは全ラウンド終了まで意図的に遅延させるため、**最大 300 件の未回収チケットが同時に宙に浮いた状態**になります。`DictionarySessionID` と結果 `Dictionary` の管理がそのまま試されます
- **3つのトランスポート**：WebView2 経路は先頭の定数で、Pipe 経路と WebSocket 経路は設定シートの `UseWebSocket` で切り替えられるため、**同じシナリオをどの管でも流せます**

```vb
Private Const WebView2Mode As Boolean = False
```

さらに、イベントの受け取り方を2パターン用意して結果を突き合わせています。

| エントリポイント | 受け取り方 |
| --- | --- |
| `Test_AsyncBenchmark_RoundSync_Inline` | `CDPContext.BrowserEvents` を直接ポーリング |
| `Test_AsyncBenchmark_RoundSync_ClassBased` | `exCDP_PageLoadWatcher` 拡張クラス（`WithEvents`）を利用 |

後者は[ディスパッチのページ](/core-comparison/dispatch)で説明した「コアを編集せず拡張クラスを貼る」モデルが 30 個並列でも壊れないことの検証にもなっています。

最後に出るサマリが実質的な合否判定です。タイムアウト 0 件・スクリーンショット保存 300/300 で完走すれば、コア層が想定どおり動いていることになります。

```
  タブ数               : 30
  ラウンド数            : 10
  経過時間             : ... 秒
  Tab 1 タイムアウト数    : 0 / 10 ラウンド
  Cookie取得チケット数  : 300 (Cookie総数: ...)
  Screenshot保存数     : 300 / 300
```

### 受信の途中で、わざと止めてみるテスト

上の負荷テストは「大量に流して完走するか」を見るものです。`Test_TakeEventsLimit` は逆に、**壊れやすい状態を狙って作ります**。

たとえば約 3MB の応答を1件だけ撃ち、受信 API を1回だけ呼んで止めます。1件のメッセージが途中までしか届いていない「欠け」の状態です。そこから次のことを確かめます。

| 状態 | 確かめること |
| --- | --- |
| 欠けたまま呼び出し元へ戻る | エラーにならない |
| 続きを受信する | 1文字も欠けず、化けずに揃う（ASCII 3MB / マルチバイト 2.4MB / 160KB × 20件） |
| 欠けたまま破棄する | 捨てた結果が後から出てこない。次のコマンドも取り違えない |
| 1回に処理する件数を制限する | ちょうど上限の件数だけ受け取り、残りは次回に回る |

Pipe と WebSocket では実際に「欠け」を起こします。WebView2 は完成した JSON が1件ずつ届くので欠けは起きず、代わりに「断片が残らないこと」を確かめています。

### バイト単位の正しさは「exe が起動するか」で見ている

負荷で壊れないことと、**1バイトも化けていないこと**は別の話です。後者を担当しているのが `ZIPDevelopment.bas` です。

やっていることは、一言でいうと **ZIP 1本をブラウザに丸ごと預けて、解凍させて、丸ごと返してもらう**という往復です。

1. ローカルの ZIP（実在の IDE 配布物）をバイト列で読み、Base64 化する
2. その Base64 文字列を **JS のソースコードに直接埋め込んで** `jsEval` で送る
3. ページ内の zip.js が解凍し、全エントリを `{ filename, base64 }` の配列で返す
4. `awaitPromise:=True` / `returnByValue:=True` で、その巨大な配列を一発で受け取る
5. `BiDiCDPJConv` でトークンを辿りながら、1ファイルずつ Base64 デコードしてディスクへ書き出す

```vb
ZipDataBin = CharConv.BytesFromSavedFile(Environ("UserProfile") & "\Downloads", "twinBASIC_IDE_BETA_983.zip")
b64ZipData = WebCrypto.Encode(ZipDataBin, edfBase64, efNoFolding)
```

```vb
Set resCDP = ZIPテスト.jsEval(jsCode, awaitPromise:=True, returnByValue:=True)
```

このテストが優れているのは、**送信側と受信側の両方が巨大になる**ことです。[ストレステスト](#コア層を殴りに行くテストもある)のスクリーンショットは受信だけが大きい非対称な負荷でしたが、こちらは Base64 を埋め込んだ JS ソースそのものが巨大なので、`ReadyRunCDP` からの**送信経路も同時に試されます**。

そして判定方法が巧妙です。

::: tip 合否判定は「解凍された IDE が起動するか」
展開されるのは実行可能な IDE 一式です。つまり **Excel → CDP → ブラウザ → CDP → Excel → ディスク**という長い往復のどこかで1バイトでも壊れれば、exe は起動に失敗するか挙動がおかしくなります。

逆に IDE が普通に立ち上がるということは、この経路の全バイトが無傷で通ったということです。ファイル全体を照合する**事実上のチェックサム**として、実行ファイル自身をオラクルに使っているわけです。
:::

期待値を1つずつ書く代わりに、数 MB 規模の全バイトの一致を一撃で確認しています。触れている層はコアのほぼ全部です。

| 層 | 試されるもの |
| --- | --- |
| 送信 | 巨大コマンドの `WriteFile` と NUL 終端付与 |
| バッファ | `InitialBuffer` からの倍々拡張、`Mid$` によるその場書き換え |
| フレーミング | 巨大 JSON 1件を `InStr` で正しく切り出せるか |
| 文字コード | UTF-8 バイト列 ⇄ VBA 文字列の可逆性 |
| JSON | `BiDiCDPJConv` の巨大ドキュメントに対するトークン走査 |

### それでも残る差

| 観点 | Playwright / Puppeteer | StarterWebScrapingKit |
| --- | --- | --- |
| テストの形式 | アサーションベース | ✅ 要素操作・`JsEvalResult`・受信制限はアサーション、コア層はさらに負荷完走型 + 往復精度型 |
| フィクスチャの同梱 | ✅ | ✅ `TestHtml/` |
| コア層（バッファ / ディスパッチ / 非同期） | ✅ ユニット + 統合 | ✅ 30 タブ × 10 ラウンドの実負荷 + 受信制限の検証 |
| バイト単位の正しさ | ✅ ユニットテスト | ✅ ZIP 往復（exe 起動をオラクルに使用） |
| 送信側の巨大ペイロード | ✅ | ✅ Base64 埋め込み JS |
| 複数トランスポートの検証 | ― | ✅ Pipe / WebSocket / WebView2 を設定で切替 |
| カバー範囲 | ほぼ全 API | 要素操作は CDP / BiDi ともほぼ全 API。タブ・ブラウザ単位の API は3〜5割ほど |
| 境界値の網羅 | 意図的にケースを作れる | ⚠️ 一部で対応。メッセージの欠けは `Test_TakeEventsLimit` で狙って踏ませている。バッファの上限（約10億文字）と、NUL がちょうど境界に乗るケースは未対応 |
| 失敗時の原因特定 | 落ちたテスト名で分かる | ✅ アサーション型は落ちた項目名で分かる。負荷テストと ZIP 往復は場所までは分からない |
| 実行 | ✅ コマンド1本で自動 | ✅ `xlflow` のコマンドで自動（一部は `RunAll_*` 単位） |
| 実行のきっかけ | ✅ push やプルリクエストごとに CI が起動 | ⚠️ 開発者がコマンドを打つか、AI に依頼したとき。CI 連携は未整備 |

つまり差は「テストがあるか無いか」でも「コア層が手薄かどうか」でもありません。**要素操作と受信まわりは、コマンドで自動実行でき、どの項目が落ちたかまで分かるようになりました。足りないのは、タブ・ブラウザ単位の API への広がりと、変更のたびに必ず回る仕組み**です。

::: warning ここは正直に劣る点
最大の差は、テストが常に回っているかどうかです。キットは実行こそ自動化でき、AI にも任せられますが、始める合図は開発者が出します。Playwright / Puppeteer は、push やプルリクエストをきっかけに、複数の OS とブラウザでテストを自動で流しています。

実行環境にも左右されます。要素のテストには、ブラウザのウィンドウが他の画面の裏に隠れたり最小化されたりすると描画が止まり、失敗するものがあります。無人で回すには、起動引数などの準備が必要です。

`ZIPDevelopment` は数 MB 規模の完全一致を一撃で確認できる強力なテストですが、**壊れた場合に「どこが壊れたか」を教えてくれません**。特定のローカルファイルが前提で、合否も「解凍した IDE を人間が起動してみる」という手動の判定です。

CI に載せるには、Excel とブラウザが入った Windows 環境も用意しなければなりません。とはいえ、コマンド1本でテストが回る土台はもうあります。**残りは言語の制約ではなく投資量の問題**です。
:::

## 2. エラー処理 ―― 分類の粒度

Puppeteer は継承関係を持つエラー階層を定義しています。

```ts
// puppeteer-core/src/common/Errors.ts
export class PuppeteerError extends Error {}
export class TimeoutError extends PuppeteerError {}
export class TouchError extends PuppeteerError {}
export class ProtocolError extends PuppeteerError {}
export class UnsupportedOperation extends PuppeteerError {}
export class TargetCloseError extends ProtocolError {}
export class ConnectionClosedError extends ProtocolError {}
```

`catch (e) { if (e instanceof TimeoutError) ... }` のように、**型で分岐して回復処理を書けます**。Playwright も `TimeoutError` / `TargetClosedError` / `AbortError` / `ProtocolError` などを持ちます。

キット側は数値のエラーコードです。

```vb
Public Enum CDPCustomErrorCodes
    TIMEOUT = 900   '時間内に、CDPから応答がありませんでした
    PIPE = 901      'Pipe通信周り(`PeekNamedPipe`など)でエラー
    Protocol = 902  'CDPコマンド自体のエラー
End Enum
```

VBA の `Err.Raise` には例外クラスという概念がないため、`On Error` + `Err.Number` で分岐します。**分類の粒度は粗いものの、「タイムアウト / 通信 / プロトコル」という最重要の3分類は押さえてあります**。

一方で、ログ出力はむしろ整備されています。

```vb
Public Enum LogLevelName
    Trace_
    Debug_
    info_
    WARN_
    ERROR_
End Enum
```

`printMsg` が全クラスに行き渡っており、`FromProcedureName` で発生箇所も記録されます。Node 側が `debug` パッケージで行っていることと役割は同じです。

| | エラー分類 | ログ | 回復処理 |
| --- | --- | --- | --- |
| **Puppeteer / Playwright** | 型階層で細分化 | `debug` / `debugLogger` | `instanceof` で分岐 |
| **StarterWebScrapingKit** | 数値コード3種 | 5段階のレベル付きログ | `Err.Number` で分岐 |

## 3. 型安全性 ―― CDP メソッド名の扱い

Puppeteer / Playwright は CDP の JSON スキーマから `protocol.d.ts` を生成しており、**存在しないメソッド名やパラメータの誤りがコンパイル時に落ちます**。

```ts
await session.send('Page.navigate', { url });   // メソッド名も params も型チェック済み
```

キットでは文字列と `Dictionary` です。

```vb
tab.ExecuteCDP "Page.navigate", params   ' タイポは実行時まで分からない
```

これも原理的に埋まらない差ではありません。CDP のスキーマから VBA の `Enum` や定数モジュールを生成すれば、少なくともメソッド名のタイポは防げます。ただし `params` の構造まで型で縛るのは、`Dictionary` ベースである以上かなり難しくなります。

なお `WithEvents` によるイベントハンドラのシグネチャ検証（[ディスパッチのページ](/core-comparison/dispatch)参照）のように、**VBA でも型チェックが効いている箇所はあります**。型安全性がゼロというわけではなく、CDP コマンドの層に穴がある、というのが正確です。

## 4. マルチブラウザ対応

| | 対応エンジン |
| --- | --- |
| **Playwright** | Chromium / Firefox / WebKit（＋ Android / Electron） |
| **Puppeteer** | Chromium（＋ Firefox を BiDi 経由で） |
| **StarterWebScrapingKit** | Chromium 系（Chrome / Edge）が中心。Firefox は `ex-Firefox` ブランチで BiDi 直結 |

Playwright は Firefox と WebKit に**独自のパッチを当てたビルドを配布**することでこれを実現しています。ブラウザバイナリのメンテナンスを含む取り組みであり、個人開発で追随できる範囲を超えています。

キットの BiDi スタックは、通常は `mapperTab.js`（chromium-bidi）を CDP の上に載せる方式で、Chromium 上での BiDi です。

### Firefox は「少しの追記」で動いた

一方 Firefox は、WebDriver BiDi をネイティブで話せるので、翻訳役の `mapperTab.js` が要りません。[`ex-Firefox` ブランチの `Extensions/MainUnit/WebDriverBiDi/Firefox`](https://github.com/Eschamali/StarterWebScrapingKit/tree/ex-Firefox/Extensions/MainUnit/WebDriverBiDi/Firefox) では、BiDi の JSON を WebSocket でそのまま Firefox へ送受信して制御しています。

```mermaid
flowchart LR
  subgraph "Chromium（通常ルート）"
    direction LR
    A1["WebDriverBiDiMode<br/>WebDriverBiDiContext"] -->|BiDi-Json| A2["mapperTab.js<br/>（BiDi → CDP）"] -->|CDP-Json| A3["Chromium"]
  end
  subgraph "Firefox（ex-Firefox ブランチ）"
    direction LR
    B1["WebDriverBiDiMode<br/>WebDriverBiDiContext"] -->|"BiDi-Json<br/>（WebSocket 直結）"| B2["Firefox"]
  end
```

注目すべきは、そのために必要だった量です。

- コア（`src/`）への追記は `CDPCore` / `ReattachOptions` / `WebDriverBiDiCore` の **3 ファイル・100 行足らず**
- **Firefox 専用のクラスは無し**。chromium-bidi に合わせて作り込んできた `WebDriverBiDiMode` / `WebDriverBiDiContext` が、上側の使い方（`navigate` / `getTab` / `SubscribeBiDiEvent` / `TakeEvents` など）を変えずにそのまま動く
- 切り替えは `ReattachOptions.Set_DirectWebDriverBiDi = True` の 1 プロパティ

受信を `RaiseEvent` で上位へ配る責務分離、BiDi で会話する側として作った `WebDriverBiDiMode` / `Context`、生 WinSock の WebSocket 経路、オプションオブジェクトと、別の目的で積み上げてきた設計が、そのまま下地になりました。

::: warning ex-Firefox ブランチの制約
- コアへの追記が必要なため、**メインの配布物には含まれていません**
- **WebSocket 経路のみ**です（Pipe 経路では使えません）。Firefox は事前に `--remote-debugging-port` 付きで自分で起動します
- BiDi+（`goog:cdp.*`）、`UpgradeBiDiPlus`、`CDPContext` / `CDPElement` など **Chromium 独自の機能は使えません**。使えるのは標準の WebDriver BiDi の範囲です
- Firefox は WebDriver BiDi を独自に実装しているため、Chromium（Mapper 経由）と挙動や対応状況が異なるコマンド・イベントがあり得ます
:::

つまりマルチブラウザ対応のうち、**Firefox は「言語の壁」ではなく「実装投資」で埋まる側だった**ことが、実際に動かして確かめられたことになります。WebKit のように、パッチを当てたブラウザのビルドが前提になるエンジンは、引き続き個人開発の範囲外です。

## 5. エコシステム ―― 差の原因が逆転する領域

Node 側では、以下はすべて既製品を `import` するだけです。

| 必要な機能 | Node | StarterWebScrapingKit |
| --- | --- | --- |
| WebSocket | `ws` パッケージ | `CDPCoreViaWebSocket`（1,499行、WinSock から自作） |
| JSON | `JSON.parse` / `stringify`（ネイティブ） | `BiDiCDPJConv`（2,998行、自作パーサ） |
| UTF-8 変換 | `Buffer` | `CharacterCodeConversion`（279行） |
| 非同期 I/O | libuv | `PeekNamedPipe` / `ioctlsocket` を直接呼ぶ |
| Windows API エラー | 不要 | `WinApiError` |

**この表は「キットが劣っている」ことを示していません。** むしろ逆で、Node 側が数行で済ませている部分に、キットは 4,000 行以上を投じて同等の機能を用意しているということです。

同時に、この自作分がそのまま**保守負担**でもあります。`ws` パッケージは世界中で使われ続けてバグが潰されていますが、`CDPCoreViaWebSocket` の品質を担保するのは作者ひとりです。

## 6. キット側にしかない強み

比較の公平のために、逆方向も挙げておきます。

- **Node.js/WebDriver.exe のインストールが不要** — Excel があれば動く。ソフトウェア導入が制限された環境で決定的
- **1 ブックで配布が完結する** — 受け取った人は `.xlsm` を開くだけ。Puppeteer / Playwright で同じことをするには、Node.js ランタイムと `node_modules` が必要で、既定では自動化用ブラウザのダウンロードも伴う（こちらは Windows に最初から入っている Edge をそのまま使う）。ランタイムの導入も、依存パッケージのバージョンの食い違いも起きない配布形態は、他の言語では作りにくい
- **Excel との一体化** — スクレイピング結果をそのままセルへ。データの受け渡し層が存在しない
- **既存ブラウザへの再接続（reattach）** — 手動でログイン済みのブラウザを掴んで自動化を継続できる（[再接続](/guides/reattach)）
- **同期実行による記述の素直さ** — `await` が無い分、上から下に読める（[非同期のページ](/core-comparison/async)）
- **VBE デバッガでのステップ実行** — ブレークポイントを置いて CDP の生 JSON をイミディエイトで覗ける

## 7. 差分の総括

### 実装投資で埋まる差

| 項目 | 必要なもの |
| --- | --- |
| 自動テストの拡充 | タブ・ブラウザ単位の API のケース追加 + CI への組み込み（コマンドでの自動実行は `xlflow` で実現済み） |
| エラー分類の細分化 | エラーコードの追加と `On Error` 分岐の整理 |
| CDP メソッド名の型付け | スキーマからの `Enum` 生成 |
| Handle の明示的解放 | `Runtime.releaseObject` の呼び出し設計 |
| CDP / BiDi の抽象化 | `Implements` による共通インターフェース |
| WebSocket の堅牢化 | サーバーからの Ping への応答、ハンドシェイク検証の厳密化 |
| Firefox 対応 | コアへの小規模な追記（`ex-Firefox` ブランチで実証済み） |
| 受信ポンプの自動化 | VBA-SafeTimer の組み込み（拡張機能で実証済み。条件付き） |

### 言語・環境の制約で埋まらない差

| 項目 | 理由 |
| --- | --- |
| イベントループそのもの | VBA に存在しない（タイマー駆動による代替は上記の通り条件付きで可能） |
| `async` / `await` の記述性 | 構文が存在しない |
| WebKit など、パッチ版ビルドが前提のエンジン対応 | ブラウザバイナリのメンテナンスが必要 |
| パッケージマネージャによる更新・依存管理 | 新しい版への入れ替えは手作業（`.cls` の再インポートやブックの差し替え）。※ 使う人への**配布**そのものは、1 ブックで完結する強み（6 章） |
| クロスプラットフォーム | Windows API に直接依存 |
| 大規模なクラス分割 | 名前空間・フォルダ・`import` が無い |

## 結論

**コアロジックそのものは、驚くほど近い。** メッセージの切り出し方、`method` / `id` / `sessionId` による振り分け、セッション多重化、コマンド ID と応答の待ち合わせ、三層のオブジェクトモデル ―― これらは3者ともほぼ同じ解に到達しています。CDP という共通のプロトコルを相手にする以上、行き着く先が同じになるのは自然なことです。

差が生まれているのは、その周辺です。テスト・型・エラー分類・マルチブラウザ・エコシステム。これらの多くは**言語の限界ではなく、投じられたリソースの差**です。実際、Firefox 対応（`ex-Firefox` ブランチ）や、VBA-SafeTimer による受信ポンプの自動化（拡張機能）は、人と時間を投じることで手が届きました。そして残る一部（イベントループ、`await`、Windows への依存）だけが、VBA という選択に付随して動かせない制約です。逆に「1 ブックで配布が完結する」ことは、VBA を選んだからこそ得られた強みです。

つまり **「VBA だからここまでしかできない」という部分は、思っていたより小さい**というのが、このコーナーの結論になります。

## 次に読む

- [概要と結論](/core-comparison/) — 比較全体のサマリ
- [設計思想](/concepts/design-philosophy) — なぜこのスコープを選んだのか
- [BiDi 対応の物語](/stories/DevHistory/bidi-story) — 実際にどう作られたか
