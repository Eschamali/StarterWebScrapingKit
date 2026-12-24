---
description: 「BiDi 登場秘話」のその後。Chromium の WebDriver BiDi まわりで見つかった動き（Mapper の同梱、タブ以外で動かす変更、BiDi の WebSocket の試作など）を、日付順に追記していく更新記録です。
---

# BiDi 登場秘話・その後

<PromoMovie src="/promo/ReiwaIE_BiDiStory2.html" title="令和のIE 技術秘話 ― BiDi 登場秘話・その後" />

[BiDi 登場秘話](/stories/DevHistory/bidi-story)は、2026年10月の執筆時点のお話です。

その後、Chromium の WebDriver BiDi まわりが、思った以上に動き始めました。本編は執筆時点の内容のまま残し、このページに、見つかった動きを日付順に足していきます。新しい記録は、下に追記していきます。

::: info このページの読み方
* 日付は、筆者が確かめた日です。変更が作られた日・取り込まれた日は、それぞれの記録の中に書いています
* 「レビュー中」「実験用」の変更は、そのまま製品に入るとは限りません。状態が変わったら、新しい日付の記録で追いかけます
* 推測を書くときは、推測だと分かるように書いています
:::

## 2026年11月17日：Mapper が Chrome 本体に同梱された

### きっかけ

`chrome://inspect/#remote-debugging` まわりの変更を追いかけていたら、同じファイル（`devtools_http_handler.cc`）を触る変更の一覧に、こんなものが並んでいました。

| 日付 | 変更 | 中身 |
| --- | --- | --- |
| 2026-11-11 | [8786163](https://chromium-review.googlesource.com/c/chromium/src/+/8786163)「[bidi] Bundle ChromeDriver BiDi mapper into content resources」 | ビルドの設定 `bundle_chrome_bidi_mapper` を追加（デスクトップでは有効）。`mapperTab.js` を縮めて Brotli で圧縮し、Chrome 本体の `content_resources.pak` に `IDR_CHROME_BIDI_MAPPER_JS` として同梱する |
| 2026-11-12 | [8793639](https://chromium-review.googlesource.com/c/chromium/src/+/8793639)「[DevTools] Add /bidi-mapper.js endpoint to serve bundled BiDi mapper」 | デバッグ用の HTTP サーバーが、`/bidi-mapper.js` でその同梱物を返す。設定が無効なビルドでは 404 を返す |

本編の「`BiDi-CDP Mapper`(mapperTab.js)の未来予想」で、「Chrome 本体に Mapper を持たせる」案は「ダメなんです」と書きました。それが、形を変えて始まっていたのです。

### 2022年の設計文書の難点と並べると

本編で紹介した2022年の設計文書「CDP-BiDi Mapper code lifecycle」は、Chrome に Mapper を持たせる案の難点を3つ挙げていました。今回の変更と並べると、こうなります。

* **バイナリサイズ**：変更の説明によると、縮めて圧縮した Mapper で増えるのは約100KB（`resources.pak` の0.4%）です。しかも、同梱するのはデスクトップ版だけです
* **CDP のコマンドとして承認を得る難しさ**：今回の形は CDP のコマンドではなく、デバッグ用の HTTP サーバーの URL です
* **バージョンを合わせる問題**：ブラウザのビルドに同梱されるので、そのブラウザと同じビルドの Mapper が手に入ります

### Chrome Canary で試してみた

こうなると試したくなるのが人情です。2026年11月17日、Chrome Canary と Edge Canary を入れて、それぞれのデバッグ用ポートに `GET /bidi-mapper.js` を送ってみました。

| ブラウザ | バージョン | 結果 |
| --- | --- | --- |
| Chrome Canary | 160.0.8166.2 | **200**。685,153バイトの `text/javascript` |
| Edge Canary | 160.0.4408.0 | **404** |

Chrome Canary が返したのは、縮めた（minify した）`mapperTab.js` でした。npm の `mapperTab.js`（160.0.8166-0 で 1,033,272バイト）より3割ほど小さくなっています。Google と Microsoft の著作権表示（`Copyright 2021 Google LLC.`、`Copyright (c) Microsoft Corporation.`）も残っていました。中にある BiDi のコマンド名・イベント名（`browsingContext.navigate` など）を抜き出して npm の 160.0.8166-0 と比べると、どちらも116件で、違いはありませんでした。

ちなみに、npm には 160.0.8166.2 にぴったり合う `160.0.8166-2` がありませんでした。npm から取るなら近い版を選ぶしかありませんが、ブラウザ自身から取れば、そのブラウザと同じビルドの Mapper がそのまま手に入ります。

Edge Canary の404は、Edge のビルドではこの設定が無効になっているのか、Edge Canary の元になった Chromium がまだこの変更より古いのか、今のところ区別できません。

（その後、2026年11月20日に更新した Edge Canary では、`/bidi-mapper.js` が Mapper を返しました。[2026年11月20日の記録](#edge-canary-20261120)を見てください）

### 変わっていないこと

* **Mapper が動く場所は、今もタブです。** 今回変わったのは「Mapper がどこに入っているか」で、「どこで動くか」ではありません。取ってきた Mapper をタブに注入して動かす流れは、これまでと同じです
* **取れるのは、デバッグ用の HTTP サーバーがあるときだけです。** `--remote-debugging-pipe` で起動した場合は HTTP サーバーが無いので、`/bidi-mapper.js` は使えません
* **ChromeDriver は、まだ同梱物を使っていません。** 変更の題名には「ChromeDriver BiDi mapper」とありますが、ChromeDriver の最新のソース（2026年11月17日時点の main）では、Mapper は今も ChromeDriver 自身に埋め込んだ定数 `kMapperScript` から取っています（[session\_commands.cc](https://chromium.googlesource.com/chromium/src/+/a73da91b4016bcc4d25ed67ecf86cdf09a42f1a2/chrome/test/chromedriver/session_commands.cc#441)）。起動引数 `--bidi-mapper-path` でファイルを渡したときだけ、そちらを読みます。`kMapperScript` の元は、`third_party/chromium-bidi` から作った `mapperTab.js` を縮めて C++ の定数にしたものです（[BUILD.gn](https://chromium.googlesource.com/chromium/src/+/a73da91b4016bcc4d25ed67ecf86cdf09a42f1a2/chrome/test/chromedriver/BUILD.gn#79) の `minify_bidimapper` と `embed_bidimapper_in_cpp`）。ChromeDriver のソースには、`/bidi-mapper.js` や同梱物（`IDR_CHROME_BIDI_MAPPER_JS`）を参照している箇所はありませんでした

### タブではない場所で Mapper を動かす変更（レビュー中）

同梱物を使う側の動きも、調べてみるとすでに始まっていました。

[8817570](https://chromium-review.googlesource.com/c/chromium/src/+/8817570)「[bidi] Add BiDi mapper host for the chrome.driver extension API」（2026年11月13日作成、11月17日時点でレビュー中）は、`content::BidiMapperHost` という仕組みを追加します。変更の説明によると、次のような内容です。

* 同梱の Mapper を、**非表示の `chrome-untrusted://bidi-mapper` というページ**（特権付きの WebContents）で動かし、BiDi のメッセージを中継する
* Mapper のページに置いたメッセージのフィルターがセッションを管理し、`goog:cdp`、`script.evaluate`、`script.callFunction` を拒否する
* 起動時の引数で `ChromeDriverExtensionApi` を有効にしたときだけ動く

名前のとおり、Chrome 拡張機能の API（`chrome.driver`）向けの仕組みです。それでも、本編の結論で「最適な場所が存在しない」と書いた「タブ以外のどこか」の候補が、具体的な形で出てきたことになります。本編で検討した Service Worker（止まってしまう問題）でも、普通のタブでもない、第3の場所です。

### 計画の中身：拡張機能向けの `chrome.driver`

8817570 のきっかけになったバグ [585298118](https://issues.chromium.org/issues/585298118)「Expose the bundled BiDi mapper to extensions via a chrome.driver API」（2026年11月13日作成、P1、作業中）には、計画の中身が書かれていました。担当者は、同梱の変更（8786163・8793639）と同じ人です。

狙いは、次の一文です。

> Expose it to extensions so that an extension can automate the browser over WebDriver BiDi without ChromeDriver or a remote debugging port.

拡張機能が、**ChromeDriver もデバッグ用のポートも使わずに**、WebDriver BiDi でブラウザを自動化できるようにする、という意味です。

API の案（バグの言葉では「Initial API design scetch」）は、次のとおりです。

* `chrome.driver.connect()` が、`onMessage`・`sendMessage(message)`・`close()` を持つ入口を返す。やり取りするのは生の BiDi の JSON
* 接続ごとに、非表示の WebContents で Mapper を1つずつ動かす。1つの接続が1つの BiDi のセッションを受け持ち、そのセッションからはブラウザ全体が見える
* 拡張機能には、新しい「driver」の権限が要る

制約も書かれています。

* `ChromeDriverExtensionApi` という機能のフラグで切り替える。**既定はオフで、起動時の引数でしか有効にできず、安全でないフラグの扱い**
* Mapper は手を加えずに使う（ChromeDriver と共有するため）
* 生の CDP を使う口（`goog:cdp`）は拒否する
* 今のところ、デスクトップ版だけ

なお、バグの案で拒否すると書かれているのは `goog:cdp` だけです。実際の変更（8817570）の説明では、`script.evaluate` と `script.callFunction` も拒否すると書かれています。作っていく途中で、範囲を絞ったのかもしれません（ここは筆者の推測です）。

### `chrome.debugger` の BiDi 版

拡張機能から CDP を使う API は、前から `chrome.debugger` がありました。`chrome.driver` は、その BiDi 版にあたります。

| | `chrome.debugger` | `chrome.driver`（計画中） |
| --- | --- | --- |
| 話せるプロトコル | CDP | WebDriver BiDi |
| 拡張機能に要る権限 | `debugger` | 新しい `driver` |
| 状態 | 正式な API | フラグでのみ有効（既定でオフ、安全でないフラグ扱い） |

後で紹介する実験用の 8634745 では、BiDi を `chrome.debugger` の `targetId: "bidi"` で使う形でした。585298118 では、それを**別の API と別の権限**に分ける設計になっています。

ただし、「Chrome に BiDi が組み込まれた」と言い切るには、1つ注意が要ります。

* **API としては、Chrome に組み込みです。** 拡張機能から見れば、Chrome が最初から BiDi の入口を持っている形になります
* **中身は、今と同じ Mapper（JavaScript）です。** 非表示のページで Mapper を動かし、BiDi を CDP に翻訳しています

Firefox のようにブラウザが BiDi をそのまま話すのではなく、「Chrome が、翻訳係（Mapper）を自分の中で雇って、BiDi の窓口を開く」形です。窓口から見ればネイティブ、中身は翻訳、という二重構造です。

ちなみに、`chrome.debugger` を使うと、ブラウザの上部に「〇〇がこのブラウザのデバッグを開始しました」というバーが出ます。`chrome.driver` で同じような表示が出るかどうかは、バグにも変更の説明にも書かれていませんでした。

### Native Messaging と組み合わせると

`connect()` が `onMessage`・`sendMessage`・`close` を持つ入口を返す形は、Native Messaging の `chrome.runtime.connectNative()` が返す `Port`（`onMessage`・`postMessage`・`disconnect`）によく似ています。

| | Native Messaging | `chrome.driver`（計画中） |
| --- | --- | --- |
| つなぐ相手 | 拡張機能 ⇔ **ブラウザの外のアプリ**（標準入出力） | 拡張機能 ⇔ **ブラウザの中の Mapper**（BiDi） |
| 入口 | `chrome.runtime.connectNative()` | `chrome.driver.connect()` |

役割は別物ですが、2つをつなぐと、外のアプリから BiDi でブラウザを動かす道ができます。

```text
外のアプリ（たとえば VBA）
   │  標準入出力（Native Messaging）
   ▼
拡張機能
   │  chrome.driver.connect()（生の BiDi の JSON）
   ▼
非表示のページで動く Mapper
   │  CDP
   ▼
ブラウザ全体
```

デバッグ用のポートを開かないので、`chrome://inspect/#remote-debugging` の承認ダイアログも出ません。拡張機能と Native Messaging で承認ダイアログを避ける方法は、これまでも `chrome.debugger`（CDP）で使われてきました。その先が BiDi になる形です。

ただ、今の計画では「安全でないフラグ」を起動時に付ける前提なので、普段使いのブラウザにそのまま使える状態ではありません。当面は実験向けです。

### Chrome に BiDi の WebSocket の入口を持たせる試作（取り込まない前提）

もう1つ、[8634745](https://chromium-review.googlesource.com/c/chromium/src/+/8634745)「[chromium-bidi] Bundle ChromeDriver BiDi mapper with Chrome」（2026年10月23日作成）という変更もありました。説明の冒頭には「EXPERIMENTAL DO NOT LAND!」（実験用。取り込まない）と書かれています。

* Mapper を Chrome に同梱し、デバッグ用の HTTP サーバーに **`/session`、`/session/<id>`、`/devtools/bidi` という BiDi の WebSocket の入口**を作る
* Chrome 拡張機能の `chrome.debugger` API からも、`targetId: "bidi"` で BiDi を使えるようにする
* Mapper は非表示の特権付き WebContents で動かし、`session.new`・`session.end` などの BiDi のセッションの流れを Chrome 側で受け持つ

つまり、**Firefox のように、Chrome に WebSocket で直接 BiDi を話させる試作**です。本編の「将来、ChromiumはWebDriverBiDiをネイティブに扱えるのか？」では「示唆は見当たらなかった」と書きましたが、少なくとも試作は存在していました。

取り込まない前提の実験なので、このまま製品になるわけではありません。ただ、11月に取り込まれた同梱（8786163）や `/bidi-mapper.js`（8793639）、レビュー中の 8817570 は、この試作の一部を切り出したもののようにも見えます（ここは筆者の推測です）。

### 「なんでもOKの BiDi」と「安全モードの BiDi」

8817570 と 8634745 を並べると、Chrome 側の考え方が見えてきます。8634745 の説明には、次の一文があります。

> blocking `goog:cdp.*` commands and events for untrusted clients

「信頼できないクライアントには `goog:cdp.*` を使わせない」という意味です。接続してきた相手を信頼できるかどうかで、使える BiDi の範囲を変える考え方のようです。

| | なんでもOKの BiDi | 安全モードの BiDi |
| --- | --- | --- |
| 使う相手 | ChromeDriver や、このツールのように、CDP でつないで自分で Mapper を注入するクライアント | 拡張機能（`chrome.driver` など）や、信頼できないクライアント |
| `goog:cdp.*`（BiDi の中から CDP を使う口） | 使える | **使えない** |
| `script.evaluate`・`script.callFunction` | 使える | **使えない**（8817570） |
| そのほか | ― | 接続した相手が触ってよいタブや URL の範囲を守らせる（8634745） |

面白いのは、`script.evaluate` と `script.callFunction` が、**WebDriver BiDi の標準のコマンド**だという点です。安全モードは、「標準の BiDi から、危ない部分を削った一部分」になります。標準の仕様そのものには、こういう段階の考え方はありません。Chrome 独自の線引きです。

このツールは、`WebDriverBiDiContext.UpgradeBiDiPlus` で `CDP○○.cls` を使っている時点で、はっきり「なんでもOK」側です。CDP で直接つないで自分で Mapper を注入しているので、Chrome 側に安全モードの仕組みが入っても、すぐに影響を受ける立場ではありません。安全モードがいずれ「デバッグ用のポートにつないだ外部のクライアント」にも広がるかどうかは、まだ分かりません。

### ブラウザにつなぐルートの整理

ここまでの話を、ブラウザにつなぐルートごとに並べるとこうなります。

| ルート | 入口 | 話せるもの | 状態 |
| --- | --- | --- | --- |
| 1. 起動時の引数 | `--remote-debugging-pipe` / `--remote-debugging-port` で、新しくブラウザを起動する | CDP（BiDi は自分で Mapper を注入する） | 前から |
| 2. 承認モード | `chrome://inspect/#remote-debugging` で、普段使いのブラウザのポートを開く。接続のたびに承認ダイアログが出る | CDP（BiDi は自分で Mapper を注入する） | 2025年11月から |
| 3. 拡張機能 | `chrome.debugger` | CDP | 前から |
| 　 | `chrome.driver` | **BiDi** | **工事中**（フラグでのみ有効） |

取り込まない前提の試作（8634745）では、ルート1・2のデバッグ用 HTTP サーバーにも BiDi の WebSocket の入口を作っていました。

Chrome 側の工事をまとめると、次の3つになります。

* **Mapper を Chrome 本体に持たせる**（済み：同梱と `/bidi-mapper.js`）
* **Mapper をタブ以外の場所で動かす**（工事中：非表示の `chrome-untrusted://bidi-mapper`）
* **BiDi の入口をルートごとに作る**（拡張機能は工事中、WebSocket は試作だけ）

今までは「BiDi を使いたければ、ChromeDriver を使うか、自分で Mapper を注入する」しかありませんでした。それを、「Chrome 自身が BiDi の入口を持つ」方向へ少しずつ寄せていると読めます。

### 本編の予想と比べて

本編の「未来予想」の結論では、「いつかタブではないどこかで`BiDi-CDP Mapper`が動く」と書きました。それより先に「Mapper を Chrome 本体が配る」が現実になり、「タブではない場所で動かす」もレビュー中です。

「将来、ChromiumはWebDriverBiDiをネイティブに扱えるのか？」では、「一生、ネイティブ搭載はしない」と予想しました。ところが、同梱の変更のきっかけになったバグ [584772915](https://issues.chromium.org/issues/584772915)「Bundle ChromeDriver BiDi mapper into content resources」（2026年11月12日作成、修正済み）の説明には、次の一文がありました。

> For Chrome to support WebDriver BiDi directly, the minified, Brotli-compressed BiDi mapper also needs to be bundled into Chrome's content resources.

「Chrome が WebDriver BiDi を直接サポートするには、縮めて Brotli で圧縮した Mapper を、Chrome の content resources にも同梱する必要がある」という意味です。一連の工事が「Chrome が BiDi を直接サポートする」ことを目指しているのは、Google 側の言葉として残っています。

ただ、中身は今も Mapper による翻訳です。拡張機能の API は安全でないフラグの奥にあり、BiDi の WebSocket の入口は取り込まない前提の試作です。予想が外れたのかどうかは、まだ判断できません。

Mapper の置き場所を巡る話は、まだまだ続きそうです。

## 2026年11月20日：Edge Canary も Mapper を返すようになった {#edge-canary-20261120}

11月17日の記録で404だった Edge Canary を更新して、もう一度デバッグ用ポートに `GET /bidi-mapper.js` を送ってみました。今度は、Mapper が返ってきました。

![Edge Canary 160.0.4414.0 の edge://version と、/bidi-mapper.js が返した Mapper](/img/bidi-story2/edge-canary-160.0.4414.0.png)

| 確かめた日 | Edge Canary | 元の Chromium | 結果 |
| --- | --- | --- | --- |
| 2026-11-17 | 160.0.4408.0 | ― | 404 |
| 2026-11-17（夜） | 160.0.4409.0 | 160.0.8156.0 | 404 |
| 2026-11-20 | 160.0.4414.0 | 160.0.8160.0 | **Mapper が返ってきた** |

返ってきたのは、Chrome Canary のときと同じく、Google と Microsoft の著作権表示が入った、縮めた `mapperTab.js` でした。大きさや、中のコマンド名・イベント名の件数は、今回は比べていません。

### ここから言えること

* **Edge のビルドでも、同梱の設定（`bundle_chrome_bidi_mapper`）は有効です。** 少なくとも Edge Canary 160.0.4414.0 では、Chrome と同じように `/bidi-mapper.js` から Mapper が取れます
* 11月17日の404の理由は、2つの候補のうち「Edge Canary の元になった Chromium が、まだこの変更より古かった」ほうだったと考えられます。元の Chromium が 160.0.8156.0 のときは404で、160.0.8160.0 になったら返ってきたからです（ここは筆者の推測です。Edge 側で設定を有効にした時期と重なった可能性は、残っています）

### このツールから見ると

このツールが主に動かすのは Edge です。Edge でも、ブラウザ自身から「そのブラウザと同じビルドの Mapper」を取れる道が見えてきました。

ただし、まだ Canary だけの話です。安定版の Edge に届く時期は分かりません。また、11月17日の記録の「変わっていないこと」はそのままです。Mapper が動く場所は今もタブで、`/bidi-mapper.js` を使えるのはデバッグ用の HTTP サーバーがあるとき（`--remote-debugging-port` など）だけです。

（翌日、Chrome Canary のほうで `/bidi-mapper.js` が404に戻りました。[2026年11月21日の記録](#revert-20261121)を見てください）

## 2026年11月21日：`/bidi-mapper.js` が取り消された {#revert-20261121}

### Chrome Canary が404に戻った

Chrome Canary と Edge Canary を、それぞれデバッグ用ポートで開いて、もう一度 `GET /bidi-mapper.js` を送りました。今度は、Chrome と Edge の結果が入れ替わりました。

| ブラウザ | バージョン | 結果 |
| --- | --- | --- |
| Chrome Canary | 160.0.8173.0 | **404** |
| Edge Canary | 160.0.4415.0 | **200**。685,153バイトの `text/javascript` |

Edge Canary が返した大きさは、11月17日に Chrome Canary 160.0.8166.2 が返したものと同じでした。

### 原因：`/bidi-mapper.js` の変更が取り消されていた

Chromium のソースに、新しい条件が足されたわけではありませんでした。`/bidi-mapper.js` を追加した変更（8793639）そのものが、取り消し（Revert）されていました。

| 日時（UTC） | 変更 | 中身 |
| --- | --- | --- |
| 2026-11-18 01:00 | 8830952「Revert "[DevTools] Add /bidi-mapper.js endpoint to serve bundled BiDi mapper"」 | 8793639 を取り消す |

取り消しの理由には、次の一文が書かれています。

> Bidi Mapper string IDR_CHROME_BIDI_MAPPER_JS is being moved from //content to //components/bidi_mapper, see http://crrev.com/c/8817570.

「同梱の Mapper（`IDR_CHROME_BIDI_MAPPER_JS`）を、`//content` から `//components/bidi_mapper` へ移すところだから（8817570 を参照）」という意味です。不具合で外したのではなく、置き場所を移す工事の都合で、入口をいったん外した形です。

Chrome Canary 160.0.8173.0 は、2026年11月20日に切られたビルドで、この取り消しが入っています。404 になったのは、そのためです。

### 残っているもの

* **Mapper の同梱（8786163）は残っています。** `content/content_resources.grd` の履歴を見る限り、同梱は取り消されていません。外れたのは、同梱物を返す HTTP の入口だけです
* つまり今の Chrome Canary は、**Mapper を本体に持っているのに、外から取り出す口がない**状態です

Edge Canary がまだ返すのは、元になった Chromium が、この取り消しより前の版だからだと考えられます（4414.0 の元は 160.0.8160.0 でした）。Edge Canary の元が新しくなれば、Edge も404に戻るはずです（ここは筆者の推測です）。

### タブではない場所の変更も、取り込まれてすぐ取り消された

11月17日の記録でレビュー中だった 8817570 も、動きがありました。

| 日時（UTC） | 変更 | 中身 |
| --- | --- | --- |
| 2026-11-20 17:22 | 8817570「[bidi] Add BiDi mapper host for the chrome.driver extension API」 | 取り込まれた。同梱の Mapper を `//content` から `//components` へ移すことも含む |
| 2026-11-20 20:53 | 8838688「Revert "[bidi] Add BiDi mapper host for the chrome.driver extension API"」 | 約3時間半後に取り消された |

取り消しの理由は、Linux の UBSan（未定義の動作を見つけるための検査ビルド）のテストで、描画プロセス（renderer）が決まって落ちたことです。取り消しの説明には、入れ直すときのための原因のメモも書かれていました。

* `BidiMapperHostImpl::LoadMapper` が、同梱の Mapper（ASCII 以外の文字を含む）を `Runtime.evaluate` で送っている
* そのとき、JSON から CBOR に変える処理が、式を UTF-16 のバイト列として奇数のバイト位置に置く
* 描画プロセスが、その位置から `char16_t` を読もうとして、位置がずれた読み出しになる

このツールでも、VBA の中の UTF-16 と CDP の UTF-8 の変換には気を使ってきました。同じ種類の問題が、Chromium の中でも起きていたことになります。

なお、取り込まれた版の説明には、「`goog:cdp`・`script.evaluate`・`script.callFunction` を拒否するメッセージのフィルターは、後の変更で、きちんとした ACL（使ってよい範囲の決まり）の実装に置き換える」とも書かれていました。11月17日の記録の「安全モードの BiDi」は、仮の形だったことになります。

### 今の状態

Chrome 側の工事を、11月17日の記録の3つに当てはめると、こうなります。

* **Mapper を Chrome 本体に持たせる**：同梱は残っている。取り出す口（`/bidi-mapper.js`）は取り消された
* **Mapper をタブ以外の場所で動かす**：一度取り込まれたが、取り消された
* **BiDi の入口をルートごとに作る**：拡張機能の入口は、上の取り消しで足場ごと戻った。WebSocket は試作だけのまま

どちらの取り消しも、計画をやめたものではなく、工事の手順を直すためのものです。置き場所を `//components/bidi_mapper` へ移す変更が入り直したあと、`/bidi-mapper.js` がまた戻るのか、別の形になるのかは、まだ分かりません。

（その後、取り消された 8817570 の入れ直しがレビューに出ました。[2026年11月24日の記録](#reland-20261124)を見てください）

## 2026年11月24日：入れ直しの準備と、Mapper の「制限付きセッション」 {#reland-20261124}

### 入れ直し（8842014）がレビューに出た

11月20日に取り消された 8817570 を入れ直す変更、[8842014](https://chromium-review.googlesource.com/c/chromium/src/+/8842014)「Reland "[bidi] Add BiDi mapper host for the chrome.driver extension API"」が出ていました。2026年11月23日の時点で、レビュー中です。

取り消しの原因は、同梱の Mapper を `Runtime.evaluate` で送ったときの、UTF-16 の位置のずれでした。入れ直しでは、送り方そのものを変えています。

| | 取り消された版（8817570） | 入れ直しの版（8842014） |
| --- | --- | --- |
| Mapper とフィルターの JS の届け方 | UI スレッドで展開して、CDP の `Runtime.evaluate` で送る | `chrome-untrusted://bidi-mapper` のページ（`BidiMapperUI`）のファイルとして配る |

変更の説明によると、この形なら JSON から CBOR に変える処理を通らず、速くてメモリも少なく済むそうです。

原因そのもの（UTF-16 の文字列を読むときの位置のずれ）は、別の変更 [8851069](https://chromium-review.googlesource.com/c/chromium/src/+/8851069)「Avoid unaligned 16-bit pointers when parsing UTF16 strings」で直され、2026年11月20日に取り込まれました。

なお、入れ直しの版も、HTTP の `/bidi-mapper.js` を作り直すものではありません。同梱の Mapper は、Chrome の中の非表示のページで使われるだけです。`/bidi-mapper.js` を戻す変更は、この日の時点では見当たりませんでした。

バグ [585298118](https://issues.chromium.org/issues/585298118) にも、変更が紐づきました。取り込み済みとして 8817570 と、その取り消しの 8838688。レビュー中として、入れ直しの 8842014 と 8849110 です。

バグの更新の履歴を見ると､11月20日の動きは次の順でした｡

| 日時（UTC） | バグの更新 |
| --- | --- |
| 2026-11-20 17:22 | 8817570 が取り込まれた |
| 2026-11-20 18:32 | 8845692 が紐づけられた |
| 2026-11-20 18:33 | 8849110 が紐づけられた |
| 2026-11-20 20:49?20:53 | 取り消しの 8838688 が紐づけられ、取り込まれた |
| 2026-11-20 21:04 | 8845692 の紐づけが外された |
| 2026-11-20 23:46 | 入れ直しの 8842014 が紐づけられた |

8849110 と 8845692 は、Gerrit の API にログインせずに問い合わせると、どちらも「見つからない」（404）が返ります。一般には公開されていない変更のようで、題名も中身も分かりませんでした。8817570 が取り込まれた1時間ほど後に紐づけられているので、その続きの作業ではないかと思います（ここは筆者の推測です）。

### Mapper の側に「制限付きセッション」が入った

11月21日の記録で、「`goog:cdp` などを拒否するフィルターは、後で ACL（使ってよい範囲の決まり）の実装に置き換える」と書かれていた件です。Mapper（Chromium の中の `third_party/chromium-bidi`）の側で、その ACL が11月17日から20日にかけて一気に入りました。

| 日付（UTC） | 変更 | 中身 |
| --- | --- | --- |
| 2026-11-17 | [Support goog:acl capability in session.new](https://github.com/chromium/chromium/commit/6f0e16f137d984e65e3db05158639a508142c545) | `session.new` で ACL を渡す最初の形 |
| 2026-11-18 | [Allow only ACL-granted commands in restricted sessions](https://github.com/chromium/chromium/commit/9aac52933522367f66f6857fc119f862b3e72865) | 制限付きのセッションでは、ACL で許されたコマンドだけを通す |
| 2026-11-19 | [Add goog:sessionType restricted and restrictedMode](https://github.com/chromium/chromium/commit/ef48b649622a511f4d9c940dad58f9ec4121c2fd) | `goog:acl` をやめて、`session.new` の `"goog:sessionType": "restricted"` で制限付きのセッションにする。始めは何も許されていない |
| 2026-11-19 | [Add goog:session.setAcl to update the session's ACL](https://github.com/chromium/chromium/commit/ae8d5d2024aba590522f60cd33a2b384784baede) | ACL を変えるコマンド `goog:session.setAcl` を追加 |
| 2026-11-20 | [Send only ACL-allowed events in restricted sessions](https://github.com/chromium/chromium/commit/be00bc55c3ac71155a7558075c28798d339dcdd1) | イベントも、ACL で許されたものだけを送る |
| 2026-11-20 | [Tighten pre-session and restricted session rules](https://github.com/chromium/chromium/commit/3db8cb985cd16a48e7f923663867af573e4e4a76)（一度取り消して入れ直し） | `session.new` の前は、`session.new` と `session.status` 以外を `invalid session id` で断る。など |

`"goog:sessionType": "restricted"` は、変更の説明によると、WICG（W3C の検討の場）の [agentic-webdriver-bidi](https://github.com/WICG/agentic-webdriver-bidi) という案に沿ったものです。名前のとおり、AI のエージェントにブラウザを操作させる用途を考えた案のようです。拡張機能の `chrome.driver` で渡すセッションの土台になるのだろうと読めます（ここは筆者の推測です）。

11月17日の記録の「なんでもOKの BiDi」と「安全モードの BiDi」は、それぞれ**通常のセッション**と**制限付きのセッション**という名前で、Mapper の仕組みになりました。

| | 通常のセッション | 制限付きのセッション |
| --- | --- | --- |
| 作り方 | `session.new`（今までどおり） | `session.new` に `"goog:sessionType": "restricted"` を付ける |
| 使えるコマンド・イベント | すべて | ACL で許されたものだけ（始めは空） |
| `goog:session.setAcl` | `unsupported operation` で断られる | ACL を変えられる |

`runMapperInstance` にも、制限付きのセッションだけを受け付ける Mapper を起動するための、省略できる引数 `restrictedMode` が足されました。

（その後、`goog:session.setAcl` は無くなり、別の形に変わりました。[2026年12月24日の記録](#driver-api-merged-20261224)を見てください）

### このツールから見ると

このツールが作るのは、今までどおりの通常のセッションです。制限付きのセッションの仕組みが入っても、そのまま影響を受けることはありません。ただ、Mapper（`mapperTab.js`）を新しい版に更新したときに関わりそうな変更が、いくつかありました。

* **`session.new` の前に送れるコマンドが絞られた**：`session.new` の前は、`session.new` と `session.status` しか受け付けません。このツールは、再接続のときに `session.status` を送ってから `session.new` を送ります。コードを見た範囲では、決まりの内側に収まっています
* **Mapper のタブの画面が消えた**：2026年11月18日の [Remove obsolete visible Mapper tab UI and setup](https://github.com/chromium/chromium/commit/82af30f3cb1cf1444de5610a96f23a6e44eac6e5) で、Mapper のタブに出していた画面（HTML）、BiDi のメッセージのログ、閉じるときの確認、最初のクリックの処理が削られました。理由は、ChromeDriver はすでに Mapper を見えないタブでしか動かしていないからです。このツールには、デバッグ用に Mapper のタブを見えるようにする設定（`BiDiDebug.ViewDebugTab`）があります。この変更が入った版の Mapper に更新すると、タブを見えるようにしても、ログは表示されなくなるはずです（ここは筆者の推測で、まだ試していません）
* **`runMapperInstance` の引数が増えた**：上の `restrictedMode` のほかに、1つのタブで複数の Mapper を動かすための引数（[Support running multiple mappers in a single tab](https://github.com/chromium/chromium/commit/1e5886b090245609ba169827cb0d1a8679644e5f)、2026年11月17日）も足されました。どちらも省略できる引数なので、タブの ID だけを渡す今の呼び方は、そのまま使えるはずです
* **アクセシビリティツリーを取る BiDi のコマンドができた**：2026年11月18日の [Add goog:browsingContext.getAccessibilityTree](https://github.com/chromium/chromium/commit/fb29af0a51f7fc8787910a6085ecb262cc8f77f7) です。中では CDP の `Accessibility.getFullAXTree` を使っています。WebDriver BiDi の仕様の案（[w3c/webdriver-bidi#1216](https://github.com/w3c/webdriver-bidi/pull/1216)）に沿ったものです。今まで `UpgradeBiDiPlus` で CDP を使っていた場面の一部が、BiDi のコマンドだけで済むかもしれません

### 今の状態

11 月17日の記録の3つに､もう一度当てはめます｡

* **Mapper を Chrome 本体に持たせる**：同梱は残っている。`/bidi-mapper.js` は戻っていない
* **Mapper をタブ以外の場所で動かす**：届け方を変えた入れ直しが、レビュー中
* **BiDi の入口をルートごとに作る**：拡張機能の入口は、入れ直し待ち。その中で使う制限付きのセッションの仕組みは、Mapper の側に先に入った。WebSocket は試作だけのまま

拡張機能に BiDi を渡す工事は、取り消しを挟みながらも、Mapper の側から着々と進んでいます。一方で、外から Mapper を取り出す口（`/bidi-mapper.js`）は、戻る気配がまだありません。

（その後、入れ直しの 8842014 が取り込まれました。[2026年11月30日の記録](#reland-merged-20261130)を見てください）

## 2026年11月30日：入れ直しが取り込まれた {#reland-merged-20261130}

### 8842014 が取り込まれ、Canary に入った

11月24日の記録でレビュー中だった入れ直しの [8842014](https://chromium-review.googlesource.com/c/chromium/src/+/8842014) が、2026年11月24日 20:28（UTC）に取り込まれました（[02c1c5e7](https://github.com/chromium/chromium/commit/02c1c5e7aa46120170887c45da4db457bdc08971)、#1753628）。1回目の取り込みの処理は、ビルドの大きさの検査で止まりました。作成者がもう一度出し直して、取り込まれています。

2026 年11月30日の時点で､各チャンネルとの関係は次のとおりです｡

| チャンネル | バージョン | 8842014 |
| --- | --- | --- |
| Canary | 160.0.8192.0 | **入っている** |
| Dev | 160.0.8171.0 | 入っていない |
| Beta | 159.0.8154.33 | 入っていない |
| Stable | 158.0.8127.88 | 入っていない |

前回のように､取り込みの後に取り消される動きは､この日までは見当たりませんでした｡

中身は、11月24日の記録のとおりです。同梱の Mapper を、非表示の `chrome-untrusted://bidi-mapper` のページで動かします。Mapper の JS は、`Runtime.evaluate` で送らずに、そのページのファイルとして配ります。動くのは、起動時の引数で `ChromeDriverExtensionApi` を有効にしたときだけです。このツールのように `--remote-debugging-pipe` や `--remote-debugging-port` でつなぐ使い方には、影響しません。

バグ [585298118](https://issues.chromium.org/issues/585298118) でも、8842014 が「レビュー中」から「取り込み済み」に移りました。レビュー中として残っているのは、8849110 だけです。拡張機能から呼ぶ `chrome.driver` の API そのものが、どの変更で入るのかは、まだ分かりません。

（その後、API の本体の 8886354 がレビューに出ました。[2026年12月7日の記録](#driver-api-20261207)を見てください）

### Mapper の側：ACL の判断を、組み込む側に任せる

11月24日の記録の「制限付きのセッション」にも、続きが入りました。

| 日付（UTC） | 変更 | 中身 |
| --- | --- | --- |
| 2026-11-25 | [Add embedder aclHandler for goog:session.setAcl](https://github.com/chromium/chromium/commit/bd8f641bd11424e0c1adcc2c49e122ab273492be) | `runMapperInstance` などに `aclHandler` を渡すと、`goog:session.setAcl` を許すかどうかを、Mapper を組み込んだ側が決められる。渡さなければ、今までどおりすべて許す |
| 2026-11-27 | [Emit goog:session.changed on embedder ACL updates](https://github.com/chromium/chromium/commit/8130ff103926d3d4882aa29cf5f517153058f868) | 組み込んだ側が ACL を変えたら、制限付きのセッションに `goog:session.changed` のイベントを送る |

変更の説明には、理由も書かれていました。制限付きのセッションでは、利用者の同意、企業のポリシー、ブラウザの状態といった判断を、Mapper だけではできない。だから、その判断は Mapper の外に置く、というものです。

拡張機能の `chrome.driver` に当てはめると、「この拡張機能に、どの操作を許すか」を Chrome の本体が決めて、Mapper はそれに従う形になりそうです（ここは筆者の推測です）。

### Mapper を CDP の上で動かす説明書ができた

2026年11月27日には、[Document embedding BiDi Mapper in JS/TS hosts](https://github.com/chromium/chromium/commit/ddb62facc96b73b30fce21758ac300688e499fa8) で、Mapper を組み込むための説明書が足されました。Puppeteer や Playwright のような JavaScript・TypeScript のプログラムの中で、すでにつないである CDP の接続の上に、Mapper の `BidiServer` を直接動かす方法です。

* Mapper に渡す `BidiTransport`・`CdpConnection`・`CdpClient` が満たすべき約束
* ブラウザ全体のセッション、平坦化した（flatten）セッションをつなぐ順番と、後片付け
* CDP のエラーをそのまま返すこと

「CDP でつないだ上で、Mapper に BiDi を翻訳させる」という形は、このツールが Mapper をタブに注入して動かしているのと、考え方が同じです。違いは、Mapper を動かす場所です。説明書では、Mapper を組み込む側のプログラムの中で動かします。このツールでは、ブラウザのタブの中で動かしています。それでも、Mapper が CDP の接続に何を求めているかが文書になったので、このツールの作りを見直すときの参考になります。

### このツールから見ると

Mapper（`mapperTab.js`）を新しい版に更新したときに、関わりそうな変更です。

| 日付（UTC） | 変更 | 中身 |
| --- | --- | --- |
| 2026-11-25 | [Parse browserName and browserVersion from CDP product](https://github.com/chromium/chromium/commit/323d90b4a3c37921b4b470fab291b16ede61e7e9) | `session.new` が返す `browserName` が `Chrome/160.0...` から `Chrome` に、`browserVersion` が Git のハッシュから `160.0...` に変わる |
| 2026-11-24 | [Uppercase single-char key values while Shift is held](https://github.com/chromium/chromium/commit/8c27af5a0c388e533ed4cafd38578e210aa1ca44) | Shift を押している間に送った1文字のキーが、大文字として扱われる |
| 2026-11-25 | [Default mouse force to 0.5 while buttons are pressed](https://github.com/chromium/chromium/commit/afa9d66e9519fb5e716a9fd28b1d7ee99e564618) | ボタンを押している間の `PointerEvent.pressure` が 0.5 になる |
| 2026-11-25 | [Populate status and challenges on authRequired](https://github.com/chromium/chromium/commit/62706655766d5a20fddcf5d13194658e9476566e) | `network.authRequired` に、ステータスと認証の方式が入る |
| 2026-11-26 | [Include ExtraInfo headers in beforeRequestSent](https://github.com/chromium/chromium/commit/d0c0630e4be38e3c8d8867a1d3c8fcbd3cf7f392) | `network.beforeRequestSent` に、実際に送るヘッダー（`Host` など）も入る |
| 2026-11-27 | [Format provideResponse cookies as Set-Cookie](https://github.com/chromium/chromium/commit/02b4c90e3917cc04ce97e4b5d118de78788beb4f) | 横取りした応答に複数の Cookie を付けると失敗していたのを直す |

いちばん気になったのは、`browserName` と `browserVersion` の変更です。このツールの `WebDriverBiDiMode.cls` では、`browserName` に `/` が含まれていれば、その後ろをバージョンとして使っています。含まれていなければ、`browserVersion` を使います。そのため、新しい形（`Chrome` と `160.0...`）になっても、古い形（`Chrome/160.0...`）のままでも、バージョンは取れるはずです。

### 今の状態

11 月17日の記録の3つに､もう一度当てはめます｡

* **Mapper を Chrome 本体に持たせる**：同梱は残っている。`/bidi-mapper.js` は戻っていない
* **Mapper をタブ以外の場所で動かす**：入れ直しが取り込まれ、Canary に入った。ただし、フラグを有効にしたときだけ
* **BiDi の入口をルートごとに作る**：拡張機能の入口の土台（Mapper を動かす場所と、ACL の仕組み）がそろってきた。拡張機能から呼ぶ API そのものは、まだ見えていない。WebSocket は試作だけのまま

11月20日に取り消されてから4日で、入れ直しが取り込まれました。外から Mapper を取り出す口（`/bidi-mapper.js`）のほうは、この週も動きがありませんでした。

## 2026年12月7日：`chrome.driver` の API 本体がレビューに出た {#driver-api-20261207}

### `chrome.driver` の API 本体（8886354）

11月30日の記録では、拡張機能から呼ぶ `chrome.driver` の API そのものが、どの変更で入るのかは分からない、と書きました。その本体が、[8886354](https://chromium-review.googlesource.com/c/chromium/src/+/8886354)「[bidi] Expose 'chrome.driver' Extensions API」として、バグ [585298118](https://issues.chromium.org/issues/585298118) に紐づきました。12月7日の時点では、パッチセット13でレビュー中です（作業中の印は付いていません）。

（その後、12月8日に取り込まれました。[2026年12月24日の記録](#driver-api-merged-20261224)を見てください）

* Manifest V3 の拡張機能に、`chrome.driver` の API と `driver` の権限を足す。対象はデスクトップ（ChromeOS・Linux・macOS・Windows）
* 既定でオフの機能 `ChromeDriverExtensionApi` と、起動時の引数 `--enable-extension-driver-api` の両方が要る。ポリシーで DevTools が禁止されているときは使えない
* 今のところ、接続は制限なしの BiDi セッションになる。ただし、BidiMapperHost が `goog:cdp`・`script.evaluate`・`script.callFunction` を拒否する

関数は3つです。

| 関数 | 中身 |
| --- | --- |
| `connect()` | `runtime.Port` の上で、WebDriver BiDi の接続を開く |
| `getNavigableId(tabId)` | タブの ID から、そのタブの最上位の navigable の ID を得る |
| `getTabId(navigableId)` | navigable の ID から、それを含むタブの ID を得る |

既定で有効にする前に、次のものを足す予定だと書かれています。

* 接続を、制限付きのセッションだけにする
* 操作できる対象や URL を絞る
* 自動操作中であることを表示する
* 権限の警告を出す
* DevTools を禁止するポリシーと切り離す

11月24日の記録の「制限付きのセッション」と、11月30日の記録の ACL の仕組みは、この API で使うための土台だったことになります。

### 準備の変更と、速さの改善

| 日付（UTC） | 変更 | 状態 | 中身 |
| --- | --- | --- | --- |
| 2026-12-04 | [8894870](https://chromium-review.googlesource.com/c/chromium/src/+/8894870)「[bidi] Refine BidiMapperHost callbacks and build configuration」 | 取り込み済み（#1762510。Canary 161.0.8205.0 に入っている） | 接続が閉じたときに理由を渡し、普通の終了と予期しない切断を区別する。機能のフラグの置き場所を `//components/bidi_mapper:features` に移す。`enable_bidi_mapper` を、ビルドの引数ではなく対象の OS から決める |
| 2026-12-03（最終更新） | [8881918](https://chromium-review.googlesource.com/c/chromium/src/+/8881918)「[bidi] Use binary CDP protocol in BidiMapperHostImpl」 | レビュー中 | Chrome の中で、Mapper とページの間の CDP を、JSON ではなく CBOR（バイナリ）でやり取りする。変換の手間を省く |

どちらも Chrome の中の話で、外からつなぐ使い方には影響しません。

### このツールから見ると

`chrome.driver` は拡張機能の中で使う API で、外のプログラムからつなぐ入口ではありません。このツールの今の使い方（パイプ・ポート・WebView2）には影響しません。

気になるのは、拡張機能を経由して BiDi を使う案（ex-NativeMessaging ブランチの実験など）を考えるときです。この経路では、`script.evaluate` と `script.callFunction` が使えない前提になります。このツールの BiDi モードは、要素の操作や値の取得の多くを、この2つの JS の実行で行っています（`WebDriverBiDiElement.cls` や `WebDriverBiDiContext.cls`）。そのため、今の作りのまま、この経路に載せるのは難しそうです。

（その後、この2つの拒否は外されました。[2026年12月24日の記録](#driver-api-merged-20261224)を見てください）

### チャンネルの移り変わり

2026年12月7日の時点で、各チャンネルと入れ直し（8842014、#1753628）の関係は次のとおりです。

| チャンネル | バージョン | 8842014 |
| --- | --- | --- |
| Canary | 161.0.8205.0 | **入っている** |
| Dev | 161.0.8198.0 | **入っている** |
| Beta | 160.0.8195.7 | **入っている**（リビジョンの番号の上で。試してはいません） |
| Stable | 158.0.8127.107 | 入っていない |

chromium-bidi の側は、11月27日の説明書（ddb62fac）のあと、新しい変更はありませんでした。ChromeDriver の側も、Mapper の取り方（`kMapperScript` や同梱の Mapper）に触れる変更はありませんでした。

### 今の状態

11月17日の記録の3つに、もう一度当てはめます。

* **Mapper を Chrome 本体に持たせる**：同梱は残っている。`/bidi-mapper.js` は戻っていない。実験用の 8634745 も作業中のまま
* **Mapper をタブ以外の場所で動かす**：入れ直しが Beta 160 まで来た。ただし、フラグを有効にしたときだけ
* **BiDi の入口をルートごとに作る**：拡張機能の API の本体がレビューに出た。JS の実行のコマンドは拒否され、制限付きのセッションに絞るのはこれから。WebSocket は試作だけのまま

## 2026年12月24日：`chrome.driver` が取り込まれ、AI エージェント向けの入口になった {#driver-api-merged-20261224}

12月7日の記録でレビュー中だった `chrome.driver` の API 本体が、取り込まれました。その後の2週間あまりで、この API が誰のためのものなのかも、はっきりしてきました。**AI のエージェントとして動く拡張機能**です。

ここに書くのは、Chromium のソース（[e2807eb2](https://github.com/chromium/chromium/tree/e2807eb21660dca85031e56e9bbbbd0c0447065a)）とレビュー、npm の配布物を読んで分かったことです。実機ではまだ試していません。

### 取り込まれた変更

| 日付（UTC） | 変更 | 中身 | リビジョン |
| --- | --- | --- | --- |
| 2026-12-08 | [8886354](https://chromium-review.googlesource.com/c/chromium/src/+/8886354) | `chrome.driver` の API 本体と `driver` の権限を足す。既定ではオフ | #1766352 |
| 2026-12-09 | [8935670](https://chromium-review.googlesource.com/c/chromium/src/+/8935670) | `script.evaluate` と `script.callFunction` を拒否する仮の決まりを外す。`goog:cdp` は拒否したまま | #1766503 |
| 2026-12-09 | [8937406](https://chromium-review.googlesource.com/c/chromium/src/+/8937406) | 非表示のページのタイマーが1秒単位に遅れ、`input.performActions` の短い待ち時間が約1秒に延びていたのを直す | #1766627 |
| 2026-12-10 | [8947730](https://chromium-review.googlesource.com/c/chromium/src/+/8947730) | エージェントの拡張機能なら、`chrome://flags/#agents` を有効にするだけで `chrome.driver` を使える | #1768195 |
| 2026-12-18 | [8942851](https://chromium-review.googlesource.com/c/chromium/src/+/8942851) | `chrome.driver` の Mapper を、制限付きのセッション専用で動かす | #1777483 |

12月7日の記録で「既定で有効にする前に足す予定」と書いた5つのうち、「接続を、制限付きのセッションだけにする」が、12月18日の変更で入ったことになります。

エージェントではない普通の拡張機能から使うときは、今も機能のフラグ `ChromeDriverExtensionApi` と、起動時の引数 `--enable-extension-driver-api` の両方が要ります。

### ACL は「アクセスの許可」に変わった

11月24日の記録で紹介した `goog:session.setAcl` は、1か月もたたずに無くなりました。代わりに入ったのが、`goog:session.requestAccess` と `goog:session.revokeAccess` です（[8943973](https://chromium-review.googlesource.com/c/chromium/src/+/8943973)、2026-12-10）。

| | 前の形（`setAcl`） | 新しい形（`requestAccess`・`revokeAccess`） |
| --- | --- | --- |
| 渡し方 | セッション全体の ACL を、まるごと書き換える | 許可を1つずつもらい、番号で返す |
| 同時に頼んだとき | 後から書いたほうが、前のものを上書きする | お互いに上書きしない |
| 許可の単位 | ― | タブごと。`browsingContext.create` のように、タブを相手にしないコマンドは別扱い |

許可を出すかどうかを Chrome の本体に尋ねるときは、コマンドの一覧ではなく、タブごとに「読むだけ（`read`）」か「操作もする（`write`）」かで伝えます（[8950766](https://chromium-review.googlesource.com/c/chromium/src/+/8950766)）。たとえば、スクリーンショットは `read`、ページの移動やクリックは `write` です。

JS の実行は、ふつうは `write` が要ります。ただし、`goog:useSandboxWorld` を付けて、ページを読み取ることしかできない特別な場所（sandbox world）で動かすなら、`read` で済みます（[8983778](https://chromium-review.googlesource.com/c/chromium/src/+/8983778)）。

### 誰のための工事だったのか

12月に入って、`chrome.driver` のまわりに「Agents」と付いた変更が次々と入りました。Chrome の中に、拡張機能を AI のエージェントとして動かす仕組みが作られています。サイドパネル、ツールバーのボタン、通知などです。`chrome.driver` は、その中でブラウザを操作する「手足」の役を受け持ちます。

* エージェントのタスクごとに、触ってよいタブを Chrome の本体が管理する。`requestAccess` に答えるのも、この仕組み
* タスクが止まったり、権限が減ったりしたら、渡した許可を取り上げる（[8961640](https://chromium-review.googlesource.com/c/chromium/src/+/8961640)、2026-12-16）

なぜ CDP（`chrome.debugger`）ではなく BiDi なのか。その答えも、レビュー中の [8948137](https://chromium-review.googlesource.com/c/chromium/src/+/8948137)「[Extensions] Block debugger permission for agents」に書かれていました。エージェントの拡張機能が `debugger` の権限を求めたら、読み込みを失敗させる変更です。

> The chrome.debugger API grants raw CDP access to any tab and would bypass those limits.

「`chrome.debugger` は、どのタブにも生の CDP で触れてしまい、（利用者が許したタブとサイトだけという）制限をすり抜けてしまう」という意味です。11月17日の記録で、`chrome.driver` は `chrome.debugger` の BiDi 版だと書きました。エージェントにとっては、BiDi 版というより、**代わりに使うもの**になりそうです。

「Chrome が BiDi を直接話すようになる」というより、「AI に安全にブラウザを触らせる部品として、BiDi が選ばれた」と見るほうが、今の実態に近そうです（ここは筆者の見方です）。

### ほぼ完成したのか

骨組みはそろいました。ただ、まだ公開できる段階ではなさそうです。

* **既定ではオフのまま**：有効にすると、起動時に「サポートされていないフラグ」の警告が出ます。[Agents の説明書](https://github.com/chromium/chromium/blob/e2807eb21660dca85031e56e9bbbbd0c0447065a/chrome/browser/agents/README.md)には、制限の仕組みが完成するまでの措置だと書かれています
* **権限の仕上げが残っている**：許可の無いタブを一覧から隠す [8979961](https://chromium-review.googlesource.com/c/chromium/src/+/8979961) はレビュー中、権限の変化をすぐ Mapper に伝える [8999400](https://chromium-review.googlesource.com/c/chromium/src/+/8999400) は作業中です
* **権限の警告が無い**：拡張機能の権限の警告を決めているファイルに、`debugger` の警告はありますが、`driver` の警告はまだありませんでした

いつ既定で有効になるのかは、分かりません。

### `/bidi-mapper.js` は、事実上のお蔵入り

11月18日に取り消された `/bidi-mapper.js` は、12月24日の時点でも戻っていません。取り消しの理由だった Mapper の引っ越し（`//components/bidi_mapper` へ）は、11月24日に終わっています。それから1か月たっても、入れ直しの変更は見当たりませんでした。

中止と書かれたものは無いので、断言はできません。それでも、事実上のお蔵入りと見てよさそうです。Mapper は今も Chrome の中に入っていますが、使えるのは `chrome.driver` だけで、外から取り出す口はありません。

BiDi の WebSocket の入口を作る試作（8634745）は、ログインせずに開くと「見つからない」（404）が返るようになりました。個人の Google アカウントでログインして開いても、同じ404でした。非公開になったのか、消されたのかは分かりません。

### Mapper に入った変更

拡張機能とは関係なく、Mapper（`mapperTab.js`）を使う人みんなに関わる変更です。

| 日付（UTC） | 変更 | 中身 |
| --- | --- | --- |
| 2026-12-09 | [8934385](https://chromium-review.googlesource.com/c/chromium/src/+/8934385) | 国旗や肌の色つきの絵文字など、長い1文字を `input.performActions` で打てるようにする |
| 2026-12-15 | [8978435](https://chromium-review.googlesource.com/c/chromium/src/+/8978435) ほか | ページが用意したツールを呼び出す `goog:webmcp`（[WebMCP](https://webmachinelearning.github.io/webmcp) の試作） |
| 2026-12-16 | [8793617](https://chromium-review.googlesource.com/c/chromium/src/+/8793617) | ファイル選択のダイアログへの答え方を決めておく `browser.setFileDialogBehavior` |

ChromeDriver の側では、BiDi の通信が専用のスレッドに分かれました（[8948435](https://chromium-review.googlesource.com/c/chromium/src/+/8948435)、2026-12-16）。通信を横取りして止めているあいだに、止めた通信を進めるための BiDi のコマンドまで待たされ、動かなくなることがあったためです。Mapper の取り方は、今も自前の `kMapperScript` のままです。

### このツールから見ると

パイプ・ポート・WebView2 で外からつなぎ、自分で Mapper を注入する今の形は、これからも変わりません。

* **Mapper を更新しても、入口は同じ**：npm の `162.0.8236-0` にも、このツールが使う `runMapperInstance`・`sendBidiResponse`・`onBidiMessage` は残っています。`runMapperInstance` には ACL のための引数がまた増えましたが、省略できます。省略すれば、今までどおりの通常のセッションです
* **再接続も、そのまま動くはず**：`session.status` は、今も常に `ready: false` を返します

拡張機能を経由する案（ex-NativeMessaging ブランチの実験など）については、12月7日の記録を書き直す必要があります。`script.evaluate` と `script.callFunction` は、許可をもらえば使えるようになりました。エージェントではない拡張機能なら、正しい形の `requestAccess` は、すべてそのまま認められます。

それでも、今の作りのまま載せるのは難しそうです。制限付きのセッションでは、許可をもらえるコマンドとイベントが決まっていて、このツールが使う次のものが入っていません。

| 種類 | 許可の対象に入っていないもの |
| --- | --- |
| コマンド | `input.setFiles`、`script.disown`、`emulation.setUserAgentOverride`、`browser.close` |
| イベント | `browsingContext.load`、`browsingContext.domContentLoaded`、`browsingContext.navigationStarted` |

生の CDP も使えないので、`UpgradeBiDiPlus` で補うこともできません。自分で Mapper を注入するほうが、できることは多いままです。

### チャンネルの移り変わり

2026年12月24日の時点です。リビジョンの番号で比べたもので、リリース用の枝への個別の移植までは確かめていません。

| チャンネル | バージョン | `chrome.driver`（#1766352） | `goog:webmcp`（#1773623） | 制限付き専用（#1777483） |
| --- | --- | --- | --- | --- |
| Canary | 162.0.8235.0 | あり | あり | あり |
| Dev | 162.0.8222.0 | あり | あり | なし |
| Beta | 161.0.8219.4 | あり | なし | なし |
| Stable | 159.0.8154.112 | なし | なし | なし |

### 今の状態

11月17日の記録の3つに、もう一度当てはめます。

* **Mapper を Chrome 本体に持たせる**：同梱は残っている。`/bidi-mapper.js` は戻らず、事実上のお蔵入り
* **Mapper をタブ以外の場所で動かす**：非表示のページで動く形に落ち着いた。タイマーの遅れも直った
* **BiDi の入口をルートごとに作る**：拡張機能の入口は、骨組みができて、安全面を仕上げている途中。WebSocket の試作は見られなくなった

同じ12月には、外からつなぐ承認モードのほうでも、認証トークンが既定で有効になりました。こちらは「[技術秘話 WebSocket 経路・その後](/stories/DebugRouteTech/websocket-tech2#update-20261224)」に書いています。

## 参考資料

ソースコードへのリンクは、確かめた時点の版に固定しています。

* Chromium の変更: [8786163](https://chromium-review.googlesource.com/c/chromium/src/+/8786163)「[bidi] Bundle ChromeDriver BiDi mapper into content resources」（2026-11-11）
* Chromium の変更: [8793639](https://chromium-review.googlesource.com/c/chromium/src/+/8793639)「[DevTools] Add /bidi-mapper.js endpoint to serve bundled BiDi mapper」（2026-11-12）
* Chromium の変更: [8817570](https://chromium-review.googlesource.com/c/chromium/src/+/8817570)「[bidi] Add BiDi mapper host for the chrome.driver extension API」（2026-11-13 作成。11-20 に取り込まれた後、取り消し）
* Chromium の変更（実験用、取り込まない前提）: [8634745](https://chromium-review.googlesource.com/c/chromium/src/+/8634745)「[chromium-bidi] Bundle ChromeDriver BiDi mapper with Chrome」（2026-10-23 作成）
* Chromium の変更（取り消し）: [8830952](https://chromium-review.googlesource.com/c/chromium/src/+/8830952)「Revert "[DevTools] Add /bidi-mapper.js endpoint to serve bundled BiDi mapper"」（2026-11-18）
* Chromium の変更（取り消し）: [8838688](https://chromium-review.googlesource.com/c/chromium/src/+/8838688)「Revert "[bidi] Add BiDi mapper host for the chrome.driver extension API"」（2026-11-20）
* Chromium の変更（入れ直し）: [8842014](https://chromium-review.googlesource.com/c/chromium/src/+/8842014)「Reland "[bidi] Add BiDi mapper host for the chrome.driver extension API"」（2026-11-24 取り込み）
* Chromium の変更: [8851069](https://chromium-review.googlesource.com/c/chromium/src/+/8851069)「Avoid unaligned 16-bit pointers when parsing UTF16 strings」（2026-11-20 取り込み）
* Chromium の変更: [8886354](https://chromium-review.googlesource.com/c/chromium/src/+/8886354)「[bidi] Expose 'chrome.driver' Extensions API」（2026-12-08 取り込み）
* Chromium の変更: [8894870](https://chromium-review.googlesource.com/c/chromium/src/+/8894870)「[bidi] Refine BidiMapperHost callbacks and build configuration」（2026-12-04 取り込み）
* Chromium の変更（レビュー中）: [8881918](https://chromium-review.googlesource.com/c/chromium/src/+/8881918)「[bidi] Use binary CDP protocol in BidiMapperHostImpl」
* Chromium の変更: [8935670](https://chromium-review.googlesource.com/c/chromium/src/+/8935670)「[bidi] Remove temporary script command restrictions from message filter」（2026-12-09 取り込み）
* Chromium の変更: [8937406](https://chromium-review.googlesource.com/c/chromium/src/+/8937406)「[bidi] Avoid 1 Hz background timer throttling in BidiMapperHostImpl」（2026-12-09 取り込み）
* Chromium の変更: [8947730](https://chromium-review.googlesource.com/c/chromium/src/+/8947730)「Enable chrome.driver for all agent installs via chrome://flags/#agents」（2026-12-10 取り込み）
* Chromium の変更: [8943973](https://chromium-review.googlesource.com/c/chromium/src/+/8943973)「[chromium-bidi] Replace goog:session.setAcl with access grants」（2026-12-10 取り込み）
* Chromium の変更: [8950766](https://chromium-review.googlesource.com/c/chromium/src/+/8950766)「[chromium-bidi] Use read/write access levels in AclHandler」（2026-12-10 取り込み）
* Chromium の変更: [8983778](https://chromium-review.googlesource.com/c/chromium/src/+/8983778)「[chromium-bidi] Add goog:useSandboxWorld for restricted script calls」（2026-12-15 取り込み）
* Chromium の変更: [8961640](https://chromium-review.googlesource.com/c/chromium/src/+/8961640)「[Agents] Revoke BiDi access when task stops or permissions shrink」（2026-12-16 取り込み）
* Chromium の変更: [8942851](https://chromium-review.googlesource.com/c/chromium/src/+/8942851)「[chromium-bidi] Run BidiMapperHost mapper in restricted mode」（2026-12-18 取り込み）
* Chromium の変更（レビュー中）: [8948137](https://chromium-review.googlesource.com/c/chromium/src/+/8948137)「[Extensions] Block debugger permission for agents」
* Chromium の変更（レビュー中）: [8979961](https://chromium-review.googlesource.com/c/chromium/src/+/8979961)「[chromium-bidi] Filter getTree overview in restricted sessions」
* Chromium の変更（作業中）: [8999400](https://chromium-review.googlesource.com/c/chromium/src/+/8999400)「[Agents] Push all permission changes to BiDi mappers immediately」
* WICG: [agentic-webdriver-bidi](https://github.com/WICG/agentic-webdriver-bidi)（制限付きのセッションの元になった案）
* Chromium の Issue: [584772915](https://issues.chromium.org/issues/584772915)「Bundle ChromeDriver BiDi mapper into content resources」（2026-11-12 作成、修正済み）
* Chromium の Issue: [585298118](https://issues.chromium.org/issues/585298118)「Expose the bundled BiDi mapper to extensions via a chrome.driver API」（2026-11-13 作成、作業中）
* Chromium（2026-11-17 時点の main）: [chrome/test/chromedriver/session\_commands.cc](https://chromium.googlesource.com/chromium/src/+/a73da91b4016bcc4d25ed67ecf86cdf09a42f1a2/chrome/test/chromedriver/session_commands.cc#441)（`kMapperScript` と `--bidi-mapper-path`）、[chrome/test/chromedriver/BUILD.gn](https://chromium.googlesource.com/chromium/src/+/a73da91b4016bcc4d25ed67ecf86cdf09a42f1a2/chrome/test/chromedriver/BUILD.gn#79)（`minify_bidimapper`・`embed_bidimapper_in_cpp`）
* Chrome for Testing: [last-known-good-versions.json](https://googlechromelabs.github.io/chrome-for-testing/last-known-good-versions.json)（各チャンネルのバージョンとリビジョン）
* 設計文書: [CDP-BiDi Mapper code lifecycle](https://docs.google.com/document/d/1_UTBlOa5GCdf075ni4hDVgBSHkgeblfP_g_hwxqRhjg)（Maksim Sadym、2022-01-03）

## 次に読む

- [BiDi 登場秘話](/stories/DevHistory/bidi-story) — 本編。2026年10月の執筆時点のお話
- [アーキテクチャ](/concepts/architecture) — mapper が載る層の位置づけ
- [CDP と BiDi](/concepts/cdp-vs-bidi) — どちらを使うか
