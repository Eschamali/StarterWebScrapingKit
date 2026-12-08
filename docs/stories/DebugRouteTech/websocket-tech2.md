---
description: 「技術秘話 WebSocket 経路」のその後。chrome://inspect/#remote-debugging の承認モードについて、安定版にはまだ入っていない Chromium 側の変更（認証トークン、接続元の記録、ダイアログへの接続元の表示）と、ダイアログで接続を照合する方法の考察を、日付順に追記していく更新記録です。
---

# 技術秘話: WebSocket 経路・その後

[技術秘話: WebSocket 経路](/stories/DebugRouteTech/websocket-tech)では、安定版の Chrome で確かめた接続フローを解説しています。

その後、`chrome://inspect/#remote-debugging` から起動する承認モードのまわりで、Chromium 側の改良が進み始めました。ただし、どれもまだ安定版には入っていません。そこで本編の接続フローは今の動作のまま残し、このページに、見つかった動きを日付順に足していきます。安定版に入って動作を確かめられたら、本編のほうを書き直す予定です。

::: info このページの読み方
* 日付は、筆者が確かめた日です。変更が作られた日・取り込まれた日は、それぞれの記録の中に書いています
* 「レビュー中」「作業中」の変更は、そのまま製品に入るとは限りません。状態が変わったら、新しい日付の記録で追いかけます
* 推測を書くときは、推測だと分かるように書いています
:::

## 今の承認モード（おさらい）

本編の内容を、このページで使う範囲だけまとめます。

* `chrome://inspect/#remote-debugging` で有効にすると、普段使いのブラウザがデバッグ用のサーバーを開き、ポートを `DevToolsActivePort` に書き出す
* ツールは、`Origin` を付けずに WebSocket のハンドシェイクを送る。`Host` は `127.0.0.1:<ポート>`
* ブラウザは、新しい WebSocket 接続のたびに確認ダイアログを出す。「許可」を押すと `101` が返り、そのまま CDP を送れる
* 受け付けるのはブラウザ全体（`/devtools/browser/...`）への接続だけ。`/json/*` には応答しない（`404`）
* このツールは、接続したソケットのハンドルを Excel のテーブルに記録して使い回すので、2回目以降の Sub ではダイアログが出ない

```mermaid
sequenceDiagram
    participant VBA as Excel VBA
    participant Chrome as 普段使いの Chrome
    participant User as ユーザー
    VBA->>Chrome: GET /devtools/browser/... (Upgrade: websocket)
    Chrome->>User: 確認ダイアログ
    User->>Chrome: 許可
    Chrome->>VBA: 101 Switching Protocols
    VBA->>Chrome: CDP コマンド
    Note over VBA,Chrome: 新しい接続を作るたびに、ダイアログからやり直し
```

問題は最後の行です。接続をつなぎ直すたびにダイアログが出るので、ワンショットでコマンドを送るクライアントでは、何度も「許可」を押すことになります。本編で紹介した [chrome-devtools-mcp#1794](https://github.com/ChromeDevTools/chrome-devtools-mcp/issues/1794) の苦情は、これが原因でした。

## 2026年11月17日：トークン認証と、接続元の情報

### きっかけ

BiDi まわりの変更を追いかけていたときに、同じ `devtools_http_handler.cc` を触っているレビュー中の変更の一覧で、承認モードに関わるものがいくつも見つかりました。ここでは、それを「ダイアログを減らす変更」と「接続元を見分ける変更」の2つに分けて整理します。

| 日付 | 変更 | 中身 | 状態（2026-11-17） |
| --- | --- | --- | --- |
| 2026-03-19 | [7684633](https://chromium-review.googlesource.com/c/chromium/src/+/7684633)「Validate Host header in DevTools websocket requests.」 | WebSocket のハンドシェイクでも `Host` を確かめる。ローカル以外の `Host` には `500` を返す | 取り込み済み |
| 2026-09-18 | [8425439](https://chromium-review.googlesource.com/c/chromium/src/+/8425439)「DevTools: allow same-origin WebSocket connections to debugging server」 | `Origin` がサーバー自身のアドレス（`http://<IP>:<ポート>`）と同じなら、`--remote-allow-origins` に無くても受け付ける | 取り込み済み |
| 2026-10-21 | [8618244](https://chromium-review.googlesource.com/c/chromium/src/+/8618244)「Expose DevTools client PeerMetadata and delegate in TargetHandler」 | 接続してきたクライアントの情報（Pipe か WebSocket か、WebSocket の相手のアドレスとポート）を、ブラウザ側から読めるようにする | 取り込み済み |
| 2026-11-03 | [8714122](https://chromium-review.googlesource.com/c/chromium/src/+/8714122)「[DevTools] Issue and accept auth tokens for WebSocket approval mode」 | 承認したら `101` の応答でトークンを返し、次からはトークン付きの接続をダイアログなしで受け付ける | 作業中（Work In Progress） |
| 2026-11-11 | [8796132](https://chromium-review.googlesource.com/c/chromium/src/+/8796132)「Attribute tabs created via DevTools HTTP PUT /json/new」 | `/json/new` で作られたタブを、それを作った外部のクライアントに結びつけて記録する（企業向けの記録） | レビュー中 |
| 2026-11-13 | [Issue 585226722](https://issues.chromium.org/issues/585226722)「Show requesting client identity in the chrome://inspect/#remote-debugging approval dialog」 | 確認ダイアログに、接続してきたクライアントが誰かを表示してほしい、という要望 | 要望（New、P2）。変更はまだ無い |
| 2026-11-16 | [8799465](https://chromium-review.googlesource.com/c/chromium/src/+/8799465)・[8793969](https://chromium-review.googlesource.com/c/chromium/src/+/8793969) | CDP の `Target.createTarget` で作られたタブも、同じように記録する | 取り込み済み |

上の2行（`Host` と `Origin`）は、承認モード専用の変更ではありません。どちらもハンドシェイクの検査を変える変更なので、ここに並べています。このツールは `Host` に `127.0.0.1:<ポート>` を送り、`Origin` は送らないので、どちらの変更でも今の動作は変わりません。

### ダイアログを減らす：認証トークン（8714122）

いちばん大きいのが、この変更です。説明文によると、流れは次のようになります。

* 承認モードの `DevToolsHttpHandler` は、これまで WebSocket 接続のたびに確認ダイアログを出していた
* ダイアログで承認されたら、UUID のトークンを作って `DevToolsHttpHandler` に保存し、`101` の応答のヘッダー `X-DevTools-Auth-Token` で返す
* その後、`/devtools/browser` への WebSocket 接続のうち、正しい `X-DevTools-Auth-Token` をリクエストのヘッダーに付けたものは、ダイアログを出さずに受け付ける
* トークンは、`DevToolsHttpHandler` が動いている間ずっと有効。リモートデバッグを止めると `DevToolsHttpHandler` が破棄され、トークンもすべて無効になる
* ブラウザの JavaScript の `WebSocket` API はリクエストに独自のヘッダーを付けられないので、トークンを送れるのはネイティブの CDP クライアントだけ

そのために、`net::HttpServer::AcceptWebSocket` と `net::WebSocket::Accept` も手直しして、`101` の応答に任意のヘッダーを足せるようにしています。

```mermaid
sequenceDiagram
    participant Client as CDP クライアント
    participant Chrome as 普段使いの Chrome
    participant User as ユーザー
    Client->>Chrome: GET /devtools/browser/... (1回目)
    Chrome->>User: 確認ダイアログ
    User->>Chrome: 許可
    Chrome->>Client: 101 + X-DevTools-Auth-Token（UUID）
    Note over Client: トークンを保存
    Client->>Chrome: GET /devtools/browser/... + X-DevTools-Auth-Token (2回目以降)
    Chrome->>Client: 101（ダイアログなし）
```

本編の「確認ダイアログの仕様」で書いた、次の対比を思い出してください。

| | 2回目以降にダイアログを出さない方法 |
| --- | --- |
| 今 | 接続そのものを切らずに持ち続ける（このツールなら Excel 自身、ほかの言語ならデーモン） |
| トークン後 | 接続は切ってよい。トークンを持っておき、つなぎ直すときに見せる |

つまり、「接続を持ち続ける」代わりに「トークンを持ち続ける」ことになります。ワンショットのクライアントでも、トークンをファイルなどに保存しておけば、ダイアログは最初の1回で済みます。

ただし、[#1794](https://github.com/ChromeDevTools/chrome-devtools-mcp/issues/1794) で指摘されていた「接続を共有するデーモンは乗っ取りの危険がある」という問題は、形を変えて残ります。トークンを読めるプログラムなら、承認なしで接続できるからです。守る対象が「ソケットのハンドル」から「トークン」に移るだけで、セキュリティの境界がクライアント側に移るという点は、本編で書いたことと同じです。

なお、次の点は説明文に書かれておらず、分かっていません。

* 間違ったトークンを送ったときに、ダイアログに戻るのか、`403` などで断られるのか
* トークンを付けた接続にも、ブラウザ全体（`/devtools/browser/...`）以外への接続が許されるのか（説明文では `/devtools/browser` だけ）

この変更は 2026-11-03 にパッチセット4まで作られたあと、同じ日に作成者が「Work In Progress」に戻しています。11月17日の時点では、それ以降の更新はありません。

（その後、作成者のコメントで、この変更は Issue 585226722 とは別の機能のためのものだと分かりました。[2026年11月24日の記録](#update-20261124)を見てください）

### 接続元を見分ける：PeerMetadata と、企業向けの記録

もう1つの流れは、「今つないできたのは誰か」をブラウザが知るための変更です。

土台になるのが、10月に取り込まれた 8618244 の `PeerMetadata` です。CDP のクライアントごとに、次の2つを持たせます。

| 項目 | 中身 |
| --- | --- |
| `transport_type` | Pipe か WebSocket か |
| `peer_address` | WebSocket の場合、相手のアドレスとポート |

さらに、`Target.attachToTarget` や `Target.setAutoAttach` でつないだ子のセッションにも、元のクライアントの情報を引き継ぎます。

11月16日には、この情報を使う変更（8799465、8793969）が取り込まれました。ファイルの場所は `chrome/browser/enterprise/connectors/reporting/` で、企業の管理者向けのセキュリティの記録（Chrome Enterprise のレポート）に使うものです。ヘッダーのコメントから読み取れる範囲では、次のことをします。

* 外部から Pipe や WebSocket で接続してきた CDP のクライアントについて、OS のプロセスの親子関係（最大16段）をたどる
  * Pipe なら、ブラウザの親プロセスから
  * WebSocket なら、相手のアドレスとポートからプロセスを割り出して、そこから
* CDP のコマンドで作られたタブを、そのクライアントに結びつけて記録する（`Target.createTarget` は 8793969、`/json/new` はレビュー中の 8796132）
* 対象は、Chrome Browser Cloud Management で管理されている端末の、通常のプロファイルだけ。機能のフラグ（`kEventReportingCdpAttribution`）が有効なときだけ動く

2026年11月17日の時点では、ビルドの設定 `enterprise_cdp_attribution` が `is_mac` になっていて、この機能が組み込まれるのは macOS だけです。WebSocket の相手のプロセスを割り出す処理も、macOS の `libproc` で書かれています。

このツールで言えば、ブラウザが「つないできたポートから Excel のプロセスを探す」ことになります。Windows に広がった場合、管理された端末では、タブを操作したのが `EXCEL.EXE` だと記録に残るようになる、と考えています（推測です）。

なお、`/json/new` は承認モードでは使えない（`404`）ので、8796132 が効くのは、`--remote-debugging-port` で起動したブラウザのほうです。

### ダイアログに接続元を表示する（Issue 585226722）

11月13日には、確認ダイアログそのものへの要望も出ています。

* 今の「Allow remote debugging?」のダイアログには、どのアプリ・エージェントが接続を求めているかが出ない。複数のエージェントを使っていると、どれを許可しているのか分からない
* 接続してきたクライアントが誰かを表示してほしい。クライアントが自分で名乗るラベルと、確かめられた情報は、区別して表示してほしい

11月15日のコメント #2 では、Chromium 側の担当者が、作るときの見通しを書いています。

* 表示する文言は `chrome/app/generated_resources.grd` に足す。その前に、`devtools_http_handler.cc` から呼ばれるコールバックを広げて、クライアントの名前を渡せるようにする
* ただし名前だけだと、どのエージェントでも好きな名前を名乗れてしまい、脆弱性になる。それを避けるために、IP・ポート・接続方式・`User-Agent` ヘッダーも表示に加えるべき

接続方式と相手のアドレス・ポートは、すでに `PeerMetadata` で取れるようになっています。足りないのは、ダイアログまで情報を渡す部分と、表示の部分です。11月17日の時点では、この Issue に紐づく変更（Code Changes）はまだありません。

### 今後の見込み

ここまでを並べると、承認モードは次のように変わっていくと考えています（推測を含みます）。

| 段階 | 接続の流れ | 状態（2026-11-17） |
| --- | --- | --- |
| 今（安定版） | 接続のたびにダイアログ → 許可 → `101` → CDP | 安定版の動作 |
| トークン | 初回だけダイアログ → `101` でトークンを受け取る → つなぎ直すときはトークンを付けて、ダイアログなしで `101` | 8714122 が作業中 |
| 接続元の表示 | ダイアログに、接続方式・アドレスとポート・`User-Agent` などが出る | 要望の段階。変更はまだ無い |
| 接続元の記録 | 管理された端末では、CDP で作ったタブとクライアントのプロセスが記録に残る | macOS だけ取り込み済み |

トークンと接続元の表示は、それぞれ別の Issue・変更で進んでいて、どちらが先に入るか、両方入るかは分かりません。

### このツールへの影響

どれも安定版に入っていないので、今のところ、このツールで直すところはありません。入った場合に関係しそうな点を書いておきます。

* トークン：`101` の応答のヘッダーから `X-DevTools-Auth-Token` を読み、保存しておき、つなぎ直すときのハンドシェイクに付ければ、2回目以降のダイアログを省ける。今の `ReadHandshakeResponse` は `101` かどうかしか見ていないので、ヘッダーを読む処理が要る
* トークン：今のハンドルの使い回し（`serialize` と `ReConnectCDP`）は、接続が生きている間しか使えない。トークンなら、接続が切れたあとも、リモートデバッグを止めるまでは使える。その代わり、トークンをどこに保存するかが、ハンドルと同じくセキュリティの境界になる
* 接続元の表示：ダイアログに `User-Agent` が出るようになったら、このツールはハンドシェイクで `User-Agent` を送っていないので、空のまま表示されるかもしれない（推測です）。送るなら、何と名乗るかを決める必要がある
* `Host` は今どおり `127.0.0.1:<ポート>` のまま。`Origin` も送らないままで問題ない

承認モードは、ツールが自分で起動したブラウザ（`--remote-debugging-port` と `--user-data-dir` を付けたもの）には関係しません。ここに書いた変更のうち、承認モードの外でも効くのは、`Host`・`Origin` の検査と、接続元の記録だけです。

### 考察：ダイアログで「どの接続か」を見分けるには

ここからは、Chromium の変更ではなく、筆者の考察です。2026年11月17日の時点で、Chromium 側にこうした案は出ていません。

（その後、Issue 585226722 に、下の「ペアリング番号」と同じ案がコメントされました。[2026年11月24日の記録](#update-20261124)を見てください）

#### 自己申告と、確かめられる情報

Issue 585226722 の起票者は、「確かめられた情報」と「クライアントが名乗るラベル」を区別して表示してほしい、と求めています。SNS の認証済みバッジに近い考え方です。今の Chromium で取れる情報を、この2つに分けると次のようになります。

| 情報 | どこから来るか | 今の Chromium |
| --- | --- | --- |
| 接続方式（Pipe か WebSocket か）・相手の IP とポート | ブラウザ自身が通信から取る（偽れない） | `PeerMetadata` で取れる。ダイアログには出していない |
| `User-Agent` やクライアントの名前 | クライアントの自己申告（好きに名乗れる） | ダイアログで使う処理は無い |
| 接続元のプロセス（実行ファイルのパス・起動時の引数） | OS に問い合わせる（偽りにくい） | 企業向けの記録でだけ取っている。macOS だけで、ダイアログには使っていない |

コメント #2 は `User-Agent` を偽られないための情報に並べていますが、`User-Agent` もクライアントの自己申告です。本当に偽れないのは、IP・ポート・接続方式の3つだけです。

プロセスの情報も、取っているのは実行ファイルのパスと引数（`node` などのインタープリターなら、スクリプトのパスも）までです。コード署名（発行元）は確かめていません。Windows と Linux への対応も、コードに TODO（crbug.com/575478024）として残っているだけです。「ローカルの `EXCEL.EXE` から WebSocket でつないできた」くらいまでは表示できそうですが、「署名を確かめた認証済みのクライアント」を判断する処理は、まだ構想にも出てきていません（推測を含みます）。

#### 今できること：事前の申告と、タイミング

今のダイアログには、接続元の情報が何も出ません。そのため、今できる照合は「これからつなぐので、今出たダイアログを許可してください」と前もって伝え、時間で突き合わせることだけです。AI のエージェントが利用者にそう伝えてから接続する、という形になります。

人間が目で確かめる手間は残ります。それに、同じ瞬間に別のプログラムが接続してきたら区別できません。ただ、普段使いの PC でそれが起きることはまずないので、実用上は十分だと考えています。

#### 自分のポートは、ハンドシェイクの前に分かる

相手側のポート（クライアントの送信元のポート）は、OS が接続のときに割り当てるので、本来は前もって分かりません。ただし、確認ダイアログが出るのは WebSocket のハンドシェイクを受け取ったときで、TCP がつながっただけでは出ません。そこで、次の順にすれば、ダイアログが出る前に自分のポートを伝えられます。

1. `connect` で TCP をつなぐ（この時点では、ダイアログは出ない）
2. `getsockname` で自分のポートを調べ、「21891 番のポートから接続します」と表示する
3. ハンドシェイクを送る（ここでダイアログが出る）

VBA でも、WinSock の `getsockname` を `Declare` すれば同じことができます。将来、ダイアログに相手のポートが表示されるようになれば、この表示とダイアログを突き合わせて照合できます。

#### ペアリング番号という案

もう一歩進めるなら、Bluetooth のペアリングで「両方の画面の数字が同じか確かめる」方式（Numeric Comparison）を、この確認ダイアログに持ち込む方法が考えられます。

1. クライアントがランダムな番号を作る（例: `482913`）
2. クライアントが自分の画面やログに「ペアリング番号: 482913」と出す
3. ハンドシェイクのヘッダーで番号を送る（例: `X-DevTools-Pairing-Code: 482913`。ヘッダーの名前は仮のもの）
4. ダイアログにも `482913` と出る
5. 利用者が2つを見比べて、一致していれば許可する

番号はクライアントが決めるので、これ自体は自己申告です。それでも、割り込んでくる別のプログラムは、正しいクライアントが画面に出している番号を知りません。同じ瞬間に2つの接続が来ても、番号が合うのは本物だけです。名前やバッジのように「誰か」を証明するのではなく、「どの要求か」を取り違えないための仕組みで、タイミングでしか照合できないという弱点を埋められます。

Bluetooth との違いもあります。Bluetooth の数字は、両方の機器の鍵の交換の結果から計算されるので、間に入った第三者には同じ数字を作れません。こちらはクライアントが自由に決めた番号なので、そこまでの強さはありません。考え方としては、GitHub CLI やテレビでのログインで使われる「デバイスコード」（画面に出たコードを、別の画面で照合する）のほうが近いです。

今の流れにも、無理なく足せます。

* Issue 585226722 の起票者が求めている「クライアントが付けられる任意のラベル」に、ほぼそのまま収まる
* ブラウザの JavaScript の `WebSocket` API は独自のヘッダーを送れないので、トークンと同じく、ネイティブのクライアントに限られる。もともとネイティブのクライアント向けの機能なので、問題にならない
* このツールなら、ハンドシェイクに1行足して、番号を `MsgBox` や `Debug.Print` で出すだけで済む

#### この照合で守れる範囲

ペアリング番号を盗まれる経路としては、次の2つが考えられます。どちらも、それができる時点で別の意味で手遅れです。

* ローカルの通信（127.0.0.1）の盗み見：Windows でループバックの通信を取るには、Npcap のような専用のドライバーが要り、入れるには管理者権限が要る。そこまでできるプログラムなら、番号を盗むより直接的なことができる
* メモリの覗き見：同じユーザーで動いているプロセスなら、管理者権限が無くても、`OpenProcess` と `ReadProcessMemory` でたいてい読めてしまう。ただし、そうしたプログラムは、`DevToolsActivePort` を読んで自分で接続することも、Excel のテーブルに記録したソケットのハンドルや将来のトークンを読むことも、ブラウザのプロファイルにある Cookie などを読むこともできる

つまり、ペアリング番号で防げるのは、同じ PC で普通に動いている別のクライアントとの取り違えや、同時に来た接続の混同までです。マルウェアまで防ぐものではありません。Bluetooth の Numeric Comparison も、守っているのは2台の機器のあいだの通信で、機器そのものが乗っ取られていれば無力です。

それでも、ペアリング番号は接続が成立したあとには使わない、使い捨ての値です。承認済みの状態をずっと表すトークンやハンドルと比べると、盗まれたときの危険は小さく済みます。[#1794](https://github.com/ChromeDevTools/chrome-devtools-mcp/issues/1794) の回答が懸念していた「承認済みの何かを、ほかのプロセスから見える場所に置く」問題も、番号には当てはまりません。

結局、自己申告を信じるかどうかを決めるのは、人間の目です。照合に使える手がかり（タイミング、ポート、番号）をどれだけ増やせるかが、この確認ダイアログを使いやすくする鍵だと考えています。

## 2026年11月24日：トークンは「別の機能」のためだった {#update-20261124}

11 月17日の記録から1週間､承認モードまわりの変更そのものには､新しいパッチセットも取り込みもありませんでした｡動いたのは､コメントと､レビューの進み具合です｡

### トークン（8714122）は、Issue 585226722 とは別の話

11月17日（UTC）に、8714122 の説明文へのコメントで、次のやり取りがありました。

| 日時（UTC） | 誰が | 中身 |
| --- | --- | --- |
| 2026-11-17 19:16 | Chromium 側のメンバー | この変更を Issue 585226722 に紐づけてよいか。Issue の中身を含んでいるように見える |
| 2026-11-17 19:21 | 作成者 | 585226722 とは関係ない。別の機能に関わる改良のためのもの。その機能は Google 社内でローンチのレビューを受けている途中で、この変更はまだレビューに出せる段階ではない |
| 2026-11-17 19:24 | Chromium 側のメンバー | 了解 |

作成者の言葉では、その機能は「going through an internal launch review」（社内のローンチレビュー中）とのことです。何の機能なのかは、書かれていません。

11月17日の記録では、トークンを「ダイアログを減らす」流れ、Issue 585226722 を「接続元を見分ける」流れとして、別々に並べていました。この2つが別物だということは、作成者自身の言葉で確かめられた形です。一方で、トークンが何の機能のために作られたのかは、新たな謎として残りました。

状態は変わらず、作業中（Work In Progress）・パッチセット4のままです。最後の更新は、このコメントのやり取り（2026-11-17）です。

### Issue 585226722 に、ペアリング番号の案が出た

11月17日（UTC）、Issue 585226722 にコメント #4 が付きました。中身は、11月17日の記録の考察で書いた「ペアリング番号」と同じ案です。

* Bluetooth の Numeric Comparison のような方式はどうか
* クライアントがランダムなコードを作って自分の画面に出し、ハンドシェイクのヘッダー（例として `X-DevTools-Pairing-Code`）で送る。ダイアログにも同じコードを出し、利用者が見比べる
* 問うべきは「誰がつないでいるか」ではなく、「どの接続の要求を許可しようとしているか」
* 8714122 のトークンの仕組みの上に作れるのではないか

これに対して、同じ日（UTC では 11月17日 19:26。Gerrit でのやり取りの直後）のコメント #5 で、Chromium 側のメンバーが「8714122 はこの Issue とは関係ない。理由は Gerrit のコメントを見てほしい。それに、あの変更はまだレビューに出せる段階ではない」と答えています。

ただ、#5 が答えているのは「8714122 の上に作れるか」という部分だけです。ペアリング番号という案そのものへの返事は、まだありません。Issue の状態も、New・担当者なし・紐づく変更なしのままです。

### `/json/new` の記録（8796132）は、オーナーの承認待ち

企業向けの記録で、`/json/new` で作られたタブを外部のクライアントに結びつける 8796132 は、レビューが進みました。

* 2026-11-23（UTC）に、パッチセット21で Code-Review+1 が付き、取り込みの処理（Commit-Queue+2）に進もうとした
* ところが、変更したファイル（`headless/` の下など）のオーナーの承認（Code-Owners）が足りず、取り込みの処理は始まらなかった

近いうちに取り込まれそうです。ただし、11月17日の記録で書いたとおり、`/json/new` は承認モードでは使えない（`404`）ので、効くのは `--remote-debugging-port` で起動したブラウザのほうです。

### ハンドシェイクを受け持つ部分

ハンドシェイクを受け持つ `net/server` の取り込み済みの変更は、11月4日の `WebSocketEncoder` の最適化が最後で、この1週間はありませんでした。`devtools_http_handler.cc` の承認モードの処理を変える取り込みも、見当たりませんでした。

### 今後の見込み（11月24日時点）

| 段階 | 状態（2026-11-17） | 状態（2026-11-24） |
| --- | --- | --- |
| トークン | 8714122 が作業中 | 作業中のまま。作成者によると、Issue 585226722 とは別の機能のためのもので、その機能が社内でレビュー中 |
| 接続元の表示 | 要望の段階。変更はまだ無い | 要望の段階のまま。コメントでペアリング番号の案が出た |
| 接続元の記録 | macOS だけ取り込み済み | `/json/new` の分（8796132）が、オーナーの承認待ち |

### このツールへの影響

今回も､安定版に入ったものはないので､このツールで直すところはありません｡

トークンが入るときに備えて、このツールは v4.2.2 で、ハンドシェイクの応答のステータス行とヘッダーを読み分けられるように直しました。`X-DevTools-Auth-Token` の名前や扱いが変わっても、ヘッダーの一覧から1つ読むだけで済みます。

（その後、8796132 が取り込まれました。[2026年11月30日の記録](#update-20261130)を見てください）

## 2026年11月30日：`/json/new` の記録が取り込まれた {#update-20261130}

承認モードの中心の2つ（トークンの 8714122 と、Issue 585226722）は、この週も動きがありませんでした。8714122 は作業中・パッチセット4のまま、Issue もコメント5件・担当者なしのままです。

### `/json/new` の記録（8796132）が取り込まれた

11月24日の記録でオーナーの承認待ちだった 8796132 が、2026年11月24日 21:09（UTC）に取り込まれました（[5f39bb9d](https://github.com/chromium/chromium/commit/5f39bb9dc023b3916ba9cb0769dc902db01e1d7a)、#1753670）。Canary 160.0.8192.0 に入っています。

中身は次のとおりです｡

* `DevToolsManagerDelegate` に `TargetCreatedFromHttpRequest()` を足す
* `DevToolsHttpHandler::OnJsonRequest()` が、`PUT /json/new` でタブを作れたら、それを呼ぶ。作ったタブと、HTTP の接続の相手（アドレスとポート）を渡す
* Chrome では、それを企業向けの記録（`CdpActorSessionTracker`）に渡し、どの外部のプロセスが開いたタブかを記録する

`/json/new` の応答や使い方は変わりません。また、11月17日の記録のとおり、この記録の機能が組み込まれるのは、その時点では macOS だけでした。`/json/new` は承認モードでは使えない（`404`）ので、効くのは `--remote-debugging-port` で起動したブラウザのほうです。

これで、11月17日の記録の「接続元の記録」は、`Target.createTarget` と `/json/new` の両方の入口がそろいました。

### 普段使いのブラウザで気を付けたい変更

承認モードの変更ではありませんが、承認モードでつなぐ「普段使いのブラウザ」で関係しそうな変更が入りました。

2026年11月25日の [Do not load unloaded tab targets on attach](https://github.com/chromium/chromium/commit/548591b74022412d2feb79712ddb2b03a71579d7)（#1754625）です。

* 破棄されたタブ（メモリの節約で中身を捨てたタブ）や、セッションの復元でまだ読み込んでいないタブに CDP でつないでも、そのタブを読み込まなくなった。これまでは、つないだ時点で読み込んでいた
* そうしたタブには、中身のページのターゲットが付かない。タブが読み込みを始めた時点で、ページが新しいターゲットとして現れる
* 読み込ませたいときは、`Target.activateTarget` を使う

11月18日には、こうしたタブを、タブのターゲットの種類 `"unloaded"` として知らせる変更（[c39cd203](https://github.com/chromium/chromium/commit/c39cd203dffe54d97b9615214f99b081d9772097)）も入っています。

ツールが自分で起動したブラウザでは、破棄されたタブや復元待ちのタブは、まず出てきません。一方、承認モードでつなぐ普段使いのブラウザは、タブをたくさん開いたまま何日も使うので、こうしたタブがよくあります。そのため、つないだ直後にページの一覧を取ると、開いているはずのタブが見つからない、ということが起きうると考えています（ここは筆者の推測で、まだ試していません）。

（その後、タブを前面に出さずに読み込む `Target.loadTarget` が入りました。[2026年12月7日の記録](#update-20261207)を見てください）

### 送信の速さの改善（作業中）

2026年11月24日には、[8858736](https://chromium-review.googlesource.com/c/chromium/src/+/8858736)「[DevTools] Copy each message for the client with one memcpy」が作られました。2026年11月30日の時点では、作業中（Work In Progress）です。

Pipe と WebSocket で、ブラウザがクライアントにメッセージを送るとき、メッセージを1バイトずつ確かめながらコピーしていました。それが、ブラウザの UI スレッドで、1MB あたり1ミリ秒以上かかっていたそうです。この変更は、それを一度にまとめてコピーする形に直します。

動作は変わりません。スクリーンショットや DOM の取得のような大きな応答で、ブラウザ側の負担が少し軽くなります。

### ハンドシェイクを受け持つ部分

`net/server` の取り込み済みの変更は、この週もありませんでした。

### 今後の見込み（11月30日時点）

| 段階 | 状態（2026-11-24） | 状態（2026-11-30） |
| --- | --- | --- |
| トークン | 作業中。作成者によると、別の機能のためのもの | 変化なし |
| 接続元の表示 | 要望の段階。コメントでペアリング番号の案が出た | 変化なし |
| 接続元の記録 | `/json/new` の分（8796132）が、オーナーの承認待ち | `/json/new` の分が取り込まれ、Canary に入った |

### このツールへの影響

承認モードまわりで､このツールが直すところはありません｡

気にしておきたいのは、上の「普段使いのブラウザで気を付けたい変更」です。安定版に入ったあと、承認モードでつないだときに、破棄されたタブや復元待ちのタブを見つけられない場面がないかを、確かめておく必要がありそうです。

## 2026年12月7日：サーバーの応答のヘッダーと、`Target.loadTarget` {#update-20261207}

承認モードの中心の2つ（トークンの 8714122 と、Issue 585226722）は、この週も動きがありませんでした。8714122 は作業中・パッチセット4のまま、Issue もコメント5件・担当者なしのままです。

### サーバーの応答に、クロスオリジンを拒むヘッダーを付ける（レビュー中）

2026年12月3日に、[8883477](https://chromium-review.googlesource.com/c/chromium/src/+/8883477)「Set strict COOP/COEP/CORP in DevTools server responses」がレビューに出ました。作成者は Andrey Kosyakov さんです。12月7日の時点では、パッチセット5でレビュー中です。

デバッグ用のサーバーが返す HTTP の応答のすべてに、次のヘッダーを付けます。`/json` などの応答に加えて、`404` や `500`、承認モードで断るときの `403` も対象です。

| ヘッダー | 値 |
| --- | --- |
| `Cross-Origin-Opener-Policy` | `same-origin` |
| `Cross-Origin-Embedder-Policy` | `require-corp` |
| `Cross-Origin-Resource-Policy` | `same-origin` |
| `X-Frame-Options` | `DENY` |
| `Content-Security-Policy` | `frame-ancestors 'none'` |

これまでは、`X-Frame-Options` と `Content-Security-Policy` を、一部の応答にだけ個別に付けていました。この変更で、`net::HttpServer` に既定のヘッダーを足す口（`PopulateDefaultResponseHeaders`）ができ、どの応答にも同じヘッダーが付くようになります。

変更の説明によると、目的は次のとおりです。サーバーが返したページが、悪意のあるページと同じレンダラーのプロセスで動くと、そのプロセスが乗っ取られたときに、悪意のあるページがデバッグ用サーバーのオリジンから WebSocket をつなげてしまう。それを防ぐ、というものです。

11月17日の記録の表のとおり、9月の [8425439](https://chromium-review.googlesource.com/c/chromium/src/+/8425439) で、デバッグ用サーバーと同じオリジンからの WebSocket 接続は、`--remote-allow-origins` に無くても受け付けるようになりました。同じオリジンを信用する分、そのオリジンのページをほかのページから切り離しておく、という続きの守りだと読めます（ここは筆者の推測です）。

このツールへの影響は、次のように見ています。

* VBA から WinHTTP や WinSock で `/json` を読む使い方には、影響しない見込み。これらのヘッダーは、ブラウザがページを表示したり読み込んだりするときに効くもの
* 承認モードで断られたときの `403` の応答にも、ヘッダーが5つ増える。値に `:` を含まないので、v4.2.2 のヘッダーの読み分けで、そのまま読めるはず（まだ試していません）
* 接続を受け付けたときの `101` の応答は、`net::WebSocket::Accept` の中の決まった文字列で、この変更は触れていない（差分で確かめました）

### タブを前面に出さずに読み込む `Target.loadTarget`

11月30日の記録では、読み込まれていないタブを読み込ませるには `Target.activateTarget` を使う、と書きました。2026年11月30日に、そのための専用のコマンド `Target.loadTarget` が足されました（[6d7c5000](https://github.com/chromium/chromium/commit/6d7c5000b4356ad9d74dd1e914410ed53d4837c2)、#1757516）。実験的（experimental）なコマンドです。

* 引数は `targetId`（必須）。タブの読み込みを始めたら、すぐに応答を返す。読み込みの完了は待たない
* 破棄されたタブや、復元待ちのタブを、タブを切り替えずに読み込む。`Target.activateTarget` も、中で同じ読み込みの処理を使うようになった
* すでに読み込み済み・読み込み中・クラッシュしたタブには、何もせずに成功を返す
* 知らない ID や、タブ以外のターゲットを渡すと、引数のエラーを返す

変更の説明には、Puppeteer のように裏のタブを自動で操作するクライアントが、利用者の作業を邪魔せずにタブを読み込めるように、とあります。

このツールで読み込まれていないタブを扱うときも、`activateTarget` の代わりにこのコマンドを使えば、画面を切り替えずに済みます。ただし、クラッシュしたタブは読み込み直さないので、別に `Page.reload` を送る必要があります。読み込みを始めたあとは、ページのターゲットが現れるのを待ってからつなぐ流れになりそうです（ここは筆者の推測で、まだ試していません）。

なお、Chromium のタブを破棄するかどうかの判断（[discard\_eligibility\_policy.cc](https://source.chromium.org/chromium/chromium/src/+/main:chrome/browser/performance_manager/policies/discard_eligibility_policy.cc)）では、DevTools がつながっているタブは「守る」側（`kProtected`）に入ります。ツールがつないでいるタブは、破棄されにくいということです。ただし、定義は「破棄はできるが、利用者には迷惑になる」なので、絶対に破棄されないわけではありません。

### そのほかの Target まわりの変更

| 日付（UTC） | 変更 | 中身 |
| --- | --- | --- |
| 2026-11-30 | [Validate the id of responses from agents](https://github.com/chromium/chromium/commit/5a389e8cd08835d209b6b5d99d0cae3795b4f620) | レンダラーから届いた応答の `id` が、ブラウザの待っている呼び出しの番号と食い違えば、その応答を捨てる。クライアントは今までどおり `id` で応答を突き合わせればよい |
| 2026-12-03 | [Only hide Initial WebUI WebContents in Target.getTargets](https://github.com/chromium/chromium/commit/0f8ee9aa) | Initial WebUI の URL に移った普通のタブまで、`Target.getTargets` から隠れていたのを直す |
| 2026-12-03 | [Don't attach forwarding hosts as flattened child sessions](https://github.com/chromium/chromium/commit/4177f18f) | `chrome://inspect` で見つけた、ネットワーク越しのターゲットには、flatten の子セッションでつながなくなる。このツールは使っていないので、影響なし |

### チャンネルの移り変わり

2026年12月7日の時点で、各チャンネルは次のとおりです。

| チャンネル | バージョン | リビジョン |
| --- | --- | --- |
| Canary | 161.0.8205.0 | 1763861 |
| Dev | 161.0.8198.0 | 1760933 |
| Beta | 160.0.8195.7 | 1758256 |
| Stable | 158.0.8127.107 | 1727472 |

11月30日の記録の変更（`/json/new` の記録の #1753670、読み込まれていないタブの #1754625）と、`Target.loadTarget`（#1757516）は、どれも Beta のリビジョンより前なので、番号の上では Beta 160 に入っています（Beta で試してはいません）。安定版に入るのは 160 からです。

### ハンドシェイクを受け持つ部分

`net/server` の取り込み済みの変更は、使っていない `#include` を消す1件（[97a3d4ff](https://github.com/chromium/chromium/commit/97a3d4ff)）だけで、WebSocket の動作は変わりません。上の 8883477 は `net/server/http_server.cc` を変えますが、まだレビュー中です。

### 今後の見込み（12月7日時点）

| 段階 | 状態（2026-11-30） | 状態（2026-12-07） |
| --- | --- | --- |
| トークン | 変化なし | 変化なし |
| 接続元の表示 | 変化なし | 変化なし |
| 接続元の記録 | `/json/new` の分が取り込まれ、Canary に入った | 番号の上で Beta 160 に入った |

### このツールへの影響

承認モードまわりで、このツールが直すところはありません。

8883477 が取り込まれたら、承認モードで断られたときの `403` のヘッダーが増えるので、ハンドシェイクの応答の読み分けを一度確かめる予定です。読み込まれていないタブについては、安定版 160 で動きを確かめてから、`Target.loadTarget` を使う形で対応を考える予定です。

### 参考資料

* Chromium の変更（作業中）: [8714122](https://chromium-review.googlesource.com/c/chromium/src/+/8714122)「[DevTools] Issue and accept auth tokens for WebSocket approval mode」（2026-11-03 作成）
* Chromium の変更（取り込み済み）: [8618244](https://chromium-review.googlesource.com/c/chromium/src/+/8618244)「Expose DevTools client PeerMetadata and delegate in TargetHandler」（2026-10-21）
* Chromium の変更（取り込み済み）: [8799465](https://chromium-review.googlesource.com/c/chromium/src/+/8799465)「Support browser-level CDP and HTTP target creation in CdpActorSessionTracker」（2026-11-16）
* Chromium の変更（取り込み済み）: [8793969](https://chromium-review.googlesource.com/c/chromium/src/+/8793969)「Wire browser-level CDP Target.createTarget attribution in DevTools」（2026-11-16）
* Chromium の変更（取り込み済み）: [8796132](https://chromium-review.googlesource.com/c/chromium/src/+/8796132)「Attribute tabs created via DevTools HTTP PUT /json/new」（2026-11-11 作成、2026-11-24 取り込み）
* Chromium の変更（レビュー中）: [8883477](https://chromium-review.googlesource.com/c/chromium/src/+/8883477)「Set strict COOP/COEP/CORP in DevTools server responses」（2026-12-03 作成）
* Chromium の変更（取り込み済み）: [6d7c5000](https://github.com/chromium/chromium/commit/6d7c5000b4356ad9d74dd1e914410ed53d4837c2)「[CDP] Add Target.loadTarget command」（2026-11-30）
* Chromium の変更（取り込み済み）: [8425439](https://chromium-review.googlesource.com/c/chromium/src/+/8425439)「DevTools: allow same-origin WebSocket connections to debugging server」（2026-09-18）
* Chromium の変更（取り込み済み）: [7684633](https://chromium-review.googlesource.com/c/chromium/src/+/7684633)「Validate Host header in DevTools websocket requests.」（2026-03-19）
* Chromium の Issue: [585226722](https://issues.chromium.org/issues/585226722)「[Remote Debugging] Show requesting client identity in the chrome://inspect/#remote-debugging approval dialog」（2026-11-13 作成）
* Chromium（2026-11-17 時点の main）: [cdp\_actor\_session\_tracker.h](https://source.chromium.org/chromium/chromium/src/+/main:chrome/browser/enterprise/connectors/reporting/cdp_actor_session_tracker.h)、[process\_extractor.h](https://source.chromium.org/chromium/chromium/src/+/main:components/enterprise/connectors/core/process_extractor.h)、[buildflags.gni](https://source.chromium.org/chromium/chromium/src/+/main:components/enterprise/buildflags/buildflags.gni)（`enterprise_cdp_attribution = is_mac`）
* [chrome-devtools-mcp#1794](https://github.com/ChromeDevTools/chrome-devtools-mcp/issues/1794)（確認ダイアログが重なって出る件。2026年10月に not planned で終了）
* [getsockname 関数 (winsock.h)](https://learn.microsoft.com/ja-jp/windows/win32/api/winsock/nf-winsock-getsockname)（つないだソケットの、自分側のアドレスとポートを調べる）

## 次に読む

- [技術秘話: WebSocket 経路](/stories/DebugRouteTech/websocket-tech) — 本編。安定版での接続フローと、確認ダイアログの仕様
- [BiDi 登場秘話・その後](/stories/DevHistory/bidi-story2) — 同じ時期に見つかった、BiDi まわりの動き
