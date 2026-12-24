---
description: Excel VBA だけで WebView2 を動かせるようになるまでの物語です。VB6 の掲示板から続く先人たちの試行錯誤、Power Query フォルダで見つけた DLL、Qiita 記事のブレイクスルー、そしてこのツールが一度は凍結した WebView2 ブランチを復活させ、拡張機能への対応、VBA とページの橋渡し、デバッグ中のクラッシュ対策まで進めた経緯をたどります。
---

# WebView2、登場秘話

<PromoMovie src="/promo/ReiwaIE_WebView2Story.html" title="令和のIE 開発秘話 ― WebView2 登場秘話 海を渡った手紙" />

[このツールの誕生秘話](/stories/DevHistory/birth-story)の「半年前に埋めた種を掘り起こす」の章では、WebView2 対応（v3.0.0）の話を駆け足で紹介しました。このページは、その全体版です。

登場するのは、このツールだけではありません。2026年12月に改めて調べたところ、Excel に WebView2 を載せるまでには、VB6 の時代から続く長い道のりがありました。私が3月に手を動かし始めたときは、ほとんど知らなかった話です。

そこで、時系列に沿って書き直しました。

| 時期 | 出来事 |
| --- | --- |
| 2013年 | vtable を自作する VB6 のコードが、中国語のブログで紹介される |
| 2020〜2023年 | VB6 と Excel で、WebView2 を動かす試みが続く |
| 2026年3月 | Office に付属する DLL だけで動くようになる。このツールも着手 |
| 2026年4月〜8月 | このツールの WebView2 ブランチは凍結 |
| 2026年8月30日 | v3.0.0 で復活 |
| 2026年9月5日 | v3.1.0 で拡張機能に対応 |
| 2026年11月21日 | v4.2.2 で、VBA とページのやり取りを強化 |
| 2026年12月21〜22日 | デバッグ中の停止で Excel が落ちる問題を解決 |

## Accessへの嫉妬

私にとっての始まりは、Access に関する業務が飛び込んできたことです。Access の知識も多少はあったので快く引き受け、作業をしていきました。で、ふと見てしまったのです。

![Access先行](/img/Access先行.png)

> ん、これってもしや🫨

Access には、最新の Chromium を動かせる仕組み、WebView2 が備わっていました。[2023年8月に発表された](https://techcommunity.microsoft.com/blog/accessblog/new-edge-browser-control-in-microsoft-access/3907713)、公式の Edge ブラウザーコントロールです。

これを使った自動化の例も、すでに SNS で見かけました。

<blockquote class="twitter-tweet" data-theme="dark"><p lang="ja" dir="ltr">URL判定してページを巡回する処理ができた。ロジックはデスクトップアプリのスコアマネージャーと殆ど同一。 https://t.co/RH5j4miF8s</p>&mdash; たーぼー（インコ） (@fenblen_puyo) <a href="https://x.com/fenblen_puyo/status/1730254340332703769?ref_src=twsrc%5Etfw">November 30, 2023</a></blockquote>

しかし、使えるのは次の環境だけです。

- Microsoft 365 のサブスクリプション版
- 買い切りの場合は [Access 2024](https://support.microsoft.com/ja-jp/access/use-the-edge-browser-control-on-a-form) から

> Excelには権限がないのか！？

嫉妬と絶望の中、私は決意しました。

**「公式が用意してくれないなら、今のExcel環境だけでWebView2を埋め込んで、自力で完全制御する仕組みを作ってやる！」**

IE の時代は、`CreateObject("InternetExplorer.Application")` と書くだけでブラウザを制御できました。UserForm に載せたければ、「Microsoft Web Browser」コントロールを置くだけです。昔は両方できていたのに、今は片方ができない。それが嫌だったのです。

同じことを考えた人は、世界中にいました。

## 先人たちの試行錯誤

### VB6の掲示板から始まった

WebView2 は、VB6 や VBA にとって扱いにくい相手です。結果を受け取るには、こちらから COM のオブジェクトを渡す必要があり、しかも VBA の普通のオブジェクトでは受け付けてもらえません。

調べた限りで最初に道を開いたのは、VB6 の人たちでした。2020年11月1日、海外の掲示板 VBForums で、Olaf Schmidt さんが [WebView2 を使えるようにした VB6 用ライブラリ「RC6」](https://www.vbforums.com/showthread.php?889202)を公開します。ただし、使うには DLL の登録が必要でした。

同じ月の28日、このスレッドで xiaoyao さんがこう尋ねています。

> how to call WebView2Loader.dll without rc6.dll?（rc6.dll なしで WebView2Loader.dll を呼ぶには？）

Olaf さんの答えは、Microsoft の型ライブラリを VB 向けに直し、自分でラッパーを書くというものでした。

それから約2年半後の2023年5月31日、xiaoyao さんは[自分で作り始めます](https://www.vbforums.com/showthread.php?900226)。出発点は、ChatGPT が書いた VB6 のコードでした。このコードは動きません。それでも本人は、あとで「その原理をもとに作った」と振り返っています。

6月2日、xiaoyao さんは [RC6 を使わないデモ](https://www.vbforums.com/showthread.php?900231)を公開しました。質問した本人が、自分で答えを出したわけです。

### すべての原点かもしれない本

このデモで COM オブジェクトを自作している部分には、`InitializeDemonBlog` という名前の関数があります。たどっていくと、中国語のブログ Demon's Blog の[2013年の記事](https://demon.tw/programming/vb6-repick-light-weight-object.html)に着きました。クラスを使わず、メモリの上に vtable を組み立てて COM オブジェクトに見せかける方法が紹介されています。

その記事の冒頭には、コードの出典として、Matthew Curland さんの書籍『Advanced Visual Basic 6』が挙げられています。

> ある意味、これがすべての原点なんだろうな～🫨

WebView2 が生まれるずっと前の本に、WebView2 を動かす鍵が書かれていたことになります。

### Excelへの橋渡し

Excel VBA で WebView2 を動かした例は、調べた限りでは2021年2月の [libEdge](https://github.com/bubdm/libEdge) がいちばん古いものでした。自作の DLL に WebView2 の処理を任せ、VBA からその DLL を呼び出します。

2023年11月6日には、lucasplumb さんが [ExcelWebView2](https://github.com/lucasplumb/ExcelWebView2) を [Reddit で紹介](https://www.reddit.com/r/vba/comments/17otjrv/excelwebview2_an_embedded_edge_browser_project_in/)します。WebView2 を VBA から直接操作し、UserForm に載せていました。返信では、見つけた VB の例から DLL をどう呼べばよいか学んだことや、VBForums を調べたことを明かしています。どのスレッドかは書かれていませんが、コードには先ほどの VB6 デモと同じ行や中国語のコメントが残っていました。VB6 の技術が、ここで Excel に渡ったのだと考えています。

私が当時見つけていたのは、この ExcelWebView2 だけでした。しかし、参照設定が必要な作りで、32bit の Office 向けです。更新も止まっていました。うちの Office は 64bit です。

> 32bitにしたら、動いてる光景が見れるかも🥺

そうも思いましたが、動いたところで外部依存です。結局、この目で見ることはありませんでした。

### 惜しかった一言

実は2023年8月、xiaoyao さんのスレッドに、Gusto さんがこんな案を書いています。

- Office の `root\Office16` フォルダに、`WebView2Loader.dll` と `WebView2Host.dll` がある
- これを使い、コードを x64 用に直せば Office で使えるのではないか

今のこのツールも、`Office16` にある `WebView2Loader.dll` を読み込んで動いているようです。つまり、答えはほぼ出ていました。しかし、保存して読んだスレッドの中に、この案を形にしたという報告は見つかりませんでした。

2025年4月、たーぼーさんがそれまでの調査結果を投稿します。

<blockquote class="twitter-tweet" data-theme="dark"><p lang="ja" dir="ltr">Excel VBAでWebView2を利用するための手段について現在までのリサーチ状況のまとめ。
DllExportで作ったdllからWebViewが利用できれば最高でしたが、一長一短ですね。それ以外の一般的なコントロールは問題なく使えるので、WebViewが要らないならExcelを逸脱する一番手軽な手法になると思います。 https://t.co/5m6e6mbain</p>&mdash; たーぼー（インコ） (@fenblen_puyo) <a href="https://x.com/fenblen_puyo/status/1908834844949594422?ref_src=twsrc%5Etfw">April 6, 2025</a></blockquote>

どの方法を選んでも、外部のファイルが必要です。この時点では、それが答えでした。

## 本物に近づくための寄り道

### Edgeを埋め込む

一方の私は、まず AI に聞いてみました。返ってきたのは、こんな答えです。

> Edgeをkioskモードで起動して、`SetParent`で、UserFormに埋め込んじゃおう🤠

てっきり「無理です」と言われると思っていました。実はこの質問は、CDP のやり取りが詰まった会話の続きです。だから AI も、次の経路がすでにできていることを踏まえて答えてくれました。

```text
Excel (VBA)  ↔  CDP via Pipe（--remote-debugging-pipe）  ↔  Edge.exe(UserForm内)
```

Edge は外部で起動しますが、制御はパイプでつながっています。UserForm に無理やり誘拐しても、違和感がありません。

![EdgeをUserFormに埋め込んだ様子](/img/疑似WebView2.png)

*▲ Google ページが UserForm 内に表示された様子。アドレスバーもタブもなく、見た目は WebView2 そのもの*

詳しくは [Edge 埋め込み](/userform/edge)で紹介しています。

### Power Queryのフォルダで見つけたDLL

それでも、心のどこかでは満足していませんでした。

> あれはあくまでも「Edge.exe」で埋め込んでるに過ぎない🙃「msedgewebview2.exe」という本物のWebView2じゃないと嫌だ🫪

追加のダウンロードなしで本物を動かせないか。探すうちに、Excel のインストールフォルダの奥で思わぬものを見つけました。標準で入っている Power Query のフォルダに、WebView2 の DLL が同梱されていたのです。

![ExcelのPowerQueryにWebView2DLL発見](/img/ExcelのPowerQueryにWebView2DLL発見.png)

この DLL を PowerShell から読み込むと、本物の WebView2 が起動しました。

![WebView2×Powershell](/img/WebView2×Powershell.png)

*▲ [PowerShell](/userform/powershell) で起動した WebView2 を、UserForm に載せた様子*

しかし、制御の中身は `ps1` という別の言語で書かなければなりません。

> 動くけど、ps1コードを充実させる気力はない🫠

VBA だけで動かす方法は、どうしても思いつきませんでした。八方塞がりです。

## 2026年3月のブレイクスルー

### 3月14日の夜の投稿

八方塞がりを破ったのは、たーぼーさんでした。

<blockquote class="twitter-tweet" data-theme="dark"><p lang="ja" dir="ltr">ふはははははは！！！Excel VBAのユーザーフォーム上でWebView2を動作させて、イベントを検知することに成功したぞ <a href="https://t.co/lwDDCylQYq">pic.twitter.com/lwDDCylQYq</a></p>&mdash; たーぼー（インコ） (@fenblen_puyo) <a href="https://x.com/fenblen_puyo/status/2032821182924468312?ref_src=twsrc%5Etfw">March 14, 2026</a></blockquote>

16日には [WebView2-For-Excel-VBA](https://github.com/tarboh/WebView2-For-Excel-VBA) が GitHub に作られ、18日には Qiita に記事が出ます。

🔗 [Excel VBAのユーザーフォームにWebView2を実装するプロジェクト（Qiita）](https://qiita.com/fenblen_puyo/items/4271ab7bd7c9d648d803)

記事は「やばいです。ブレイクスルーです。」の一言から始まります。外部 DLL の配布も、参照設定も要りません。それまで外部のファイルが必要だった WebView2 が、Office に最初から入っているものだけで動くようになりました。

### 記事に書かれていた「直接的なきっかけ」

この記事には、プロジェクトの直接的なきっかけも書かれています。Power Query のフォルダに、WebView2 の DLL が最初から入っていたことです。そして、それを紹介した記事としてリンクされていたのは、このサイトの [PowerShell 編](/userform/powershell)でした。GitHub の README にも、発見者の「もっくん」、つまり私への謝辞があります。

私は DLL を見つけましたが、PowerShell から呼ぶところで止まっていました。たーぼーさんは、同じフォルダにある `WebView2Loader.dll` を VBA から直接呼び出しました。私が見つけた DLL が、ずっと欲しかった形になって返ってきたのです。

### 呪文が線でつながるまで

とはいえ、仕組みは正直よくわかりませんでした。vtable、COM、参照カウント、CoTaskMemAlloc。最初は完全に呪文です。

> なんでマクロ動かすだけでC言語の教科書みたいな単語と戦わなきゃいけないんだ！？

それでも、AI を壁打ち相手にして仕組みを分解していくうちに、点と点がつながっていきました。

* なぜ外部 DLL の配布が要らないのか。Office に入っている `WebView2Loader.dll` を使い、WebView2 のメソッドは Windows の `DispCallFunc` という API で直接呼び出せるから
* なぜ参照設定が要らないのか。コンパイラに設計図（タイプライブラリ）を読ませる代わりに、呼び出すメソッドの位置を自分で数え、受け取り用のオブジェクトもメモリの上に組み立てるから

> あ、これ……黒魔術に見えて、Windowsの仕組み（COMとWin32 API）を極限までしゃぶり尽くした**超・正統派の力技**なんだ！

そう理解できた瞬間、目の前がパーッと開けました。詳しい仕組みは[技術秘話](/stories/DebugRouteTech/webview2-tech)で解説しています。

### ここまでの系譜

調べて分かったつながりを図にすると、次のようになります。点線は私の推測で、本人が明言しているわけではありません。

```mermaid
flowchart TD
    Book["書籍<br/>Advanced Visual Basic 6"] --> Demon["Demon's Blog<br/>2013年"]
    Demon --> VB6["xiaoyao さんの VB6 デモ<br/>2023年6月"]
    RC6["RC6<br/>2020年11月"] -->|"RC6 なしでは？"| VB6
    VB6 -.-> Lucas["ExcelWebView2<br/>2023年11月"]
    PQ["Power Query の DLL を発見<br/>（このサイト）"] --> Tarboh["たーぼーさんの<br/>WebView2-For-Excel-VBA<br/>2026年3月"]
    Tarboh --> Kit["このツール"]
    Tarboh --> Others["stdWebView など"]
```

海外の流れとたーぼーさんの実装が、直接つながっている証拠は見つかりませんでした。今のところは、別々に進んだ2つの流れが、どちらも vtable の自作という同じ技術にたどり着いたように見えます。

## 3月15日、このツールも着手

たーぼーさんの投稿の翌日、3月15日の夕方には、こちらも AI と一緒に手を動かし始めていました。

```text
2026-03-15 16:51 WebView2を動かす基盤を作成
2026-03-15 17:02 QueryInterface が E_NOINTERFACE を返していた問題を修正
2026-03-15 19:13 UserFormに埋め込むウィンドウを用意しそこに埋め込むように改良
2026-03-15 19:48 vtable オフセットが間違っている影響でクラッシュする問題を修正
2026-03-15 23:39 WebView2のリサイズができるようにする
```

何度も落ちながら、その日のうちに UserForm の大きさに合わせるところまで進みました。UserForm の真ん中に最新の Chromium が表示されたときの感動は、今でも忘れられません。

![Excel直からWebView2](/img/Excel直からWebView2.png)

*▲ Excel.exe の配下に直接 WebView2 プロセスが生成されています*

ただし、ここで大きな壁にぶつかります。当時の本体（`main`）には、`RaiseEvent` で非同期イベントを配る仕組みがまだありませんでした。それが整うのは、[通信経路の拡張はどうしたの？](/stories/DevHistory/birth-story#通信経路の拡張はどうしたの)で触れた5月末から6月のことです。

共有できる土台がないので、`CDPBrowser` の機能を `WebView2Browser` というクラスへ、ほぼそのままコピーしました。

```text
2026-03-17 `CDPBrowser`にあったmethodの一部を移植
2026-03-17 別ツールで分けるため、セル定義の整理
2026-03-21 `CDPBrowser`→`WebView2Browser`へ置き換え
2026-03-21 `CDPBrowser`にあるほとんど機能を一旦そのまま移植
```

動きはします。しかし、できあがったのは、同じ根から生えた2本の別々のツールでした。

- Chromium ブラウザ制御ツール（本体）
- WebView2 専用制御ツール（新顔）

コードは似ているのに、修正は毎回2か所です。片方を直せば、もう片方も直さないと辻褄が合いません。保守が、単純につらい。この時点の自分には、2本を統合し直す体力も、正しい設計もありませんでした。

::: warning 一旦、諦めました
4月4日の「リファクタリング」を最後に、WebView2 ブランチへのコミットは止まります。ここから約4か月半、このブランチには誰も触っていません。悔しさより、「今の本体を育てるほうが先だ」という判断が勝ちました。
:::

## 本体だけが育っていく数か月

WebView2 を脇に置いている間に、本体は大きく変わりました。

5月末から6月にかけて、大きくなりすぎたクラスを `CDPBrowser` / `CDPContext` / `CDPCore` に分け、`RaiseEvent` でイベントを配る土台を作りました。その成果は、7月の `v2.3.0` で分かります。WinSock を自力で実装し、WebSocket という2本目の通信路を、既存のクラスにほとんど手を入れずに増やせたのです。

皮肉なことに、通信路を素直に増やせる土台は、WebView2 に一番欲しかったものでした。3月にはなかったものが、7月には当たり前のようにありました。

## 転機になった一通の報告

そろそろプログラミングから一区切り置こうか。そう考えていた8月のある日、たーぼーさんからこんな報告をいただきました。

> 「ページ自動制御の土台ができました」

その一文を読んだ瞬間、こう思いました。

> いまなら、あのWebView2ブランチ、復活できそうじゃね😳😳

ちょうど新作ゲームの[スプラトゥーン レイダース](https://www.nintendo.com/jp/games/switch2/aadla/index.html)にどっぷり浸かり始めていた時期でしたが、そっちのけで WebView2 に取りかかりました。

## 再配線工事は実質1からのやり直し

ブランチを掘り起こしてみると、想像以上の作業になりました。半年近くの間に、本体側はすっかり作り変えられていたからです。

- `CDPBrowser` / `CDPContext` / `CDPCore` へのクラスの分割
- `BiDiCDPJson` による JSON のゼロコピー化
- WinSock の自力実装

3月に書いた `WebView2Browser` は、その上にそのままでは載りません。コードの構成としては、実質1からのやり直しでした。

コールバックを受け取る土台は、たーぼーさんが公開していた `Wv2Thunks.bas` を移植して作りました。CDP コマンドを送る `CallDevToolsProtocolMethodForSession` まわりも、AI に相談しながら比較的スムーズに揃えられました。この半年で、AI を使ったコーディングの精度が上がっていたことに救われました。

もう1つ、WebView2 ならではの壁がありました。パイプや WebSocket では、データが何回かに分かれて届きます。ところが WebView2 では、完成した JSON が一度に丸ごと届きます。

```text
2026-08-25 バインバイン以外の拡張ロジックにも対応させる
```

「足りなくなったら倍に広げる」という受信バッファの前提が、WebView2 には必ずしも当てはまりません。このコミットで、一度に大きな JSON が届く場合にも対応しました。

## 第三のルート、開通

2026年8月30日、v3.0.0 で、パイプと WebSocket に続く3つ目の通信路として WebView2 が合流しました。3月には別々のツールだったものが、ようやく1つになりました。

しかも、Access でも動きます。

![Accessに2種類のWebView2召喚](/img/story/human/20.png)

*▲ Access.exe の配下で、2種類の WebView2 が同時に動いています*

1つの Access の中に、WebView2 が2系統あります。

| | 公式ルート（オレンジ） | vtable ルート（緑） |
| --- | --- | --- |
| 呼び出し方 | Access 純正の Edge ブラウザーコントロールをフォームに配置 | UserForm に `WebView2Thunks.bas` で直接起動 |
| 表示しているページ | Selenium の公式サイト | Playwright のドキュメント |

「公式コントロールがあるなら、公式を使えばいいじゃない」。普通の人はそう思うはずです。それでも vtable ルートを使うのは、公式コントロールでは触らせてもらえない CDP や、`--test-type=AccessVBA` のような任意の起動引数まで扱うためです。

表玄関から入った Selenium と、床をぶち抜いて地下から侵入した Playwright。この2つが仲良く並んでブラウジングしている光景は、何度見てもニヤニヤが止まりません。

::: tip 到達点（v3.0.0）
CDP を扱うツールなので、WebView2 固有のメソッドはほとんど用意していません。正直なところ、CDP だけでほぼ賄えます。`CDPContext.navigate` や `CDPElement.getElementByQuery` など、パイプや WebSocket でおなじみの操作が、埋め込んだ WebView2 にもそのまま使えます。
:::

CDP はページの中身を制御するものなので、コンテキストメニューの有無や表示サイズのような、外側の設定には届きません。そこは必要になるたびに AI に頼んで、`Visible` / `DevToolsEnabled` / `ContextMenuEnabled` といったプロパティを1つずつ足しました。

## 拡張機能という落とし穴

v3.0.0 を出した直後、いろいろ試していて気づきました。拡張機能まわりの CDP コマンドだけが、WebView2 では軒並み `Method not available` になります。

パイプや WebSocket では問題なく通る `Extensions.loadUnpacked` も、弾かれました。おそらく内部的に `Page` 単位のセッションとして実行されているせいだろう、というのが実機を触っての推測です。CDP で済まないなら、WebView2 が持つ拡張機能専用の API を呼ぶしかありません。

ところが、その API を使うには、拡張機能を有効にする設定を WebView2 の起動前に渡す必要がありました。しかも、設定を入れた COM オブジェクト（`ICoreWebView2EnvironmentOptions`）を、こちらで丸ごと実装しなければなりません。

```text
2026-09-01 `EnvironmentOptions`の実装
2026-09-01 `TargetCompatibleBrowserVersion`の既定値を設定するようにする
2026-09-01 拡張機能インストール経路を確保
2026-09-01 拡張機能のアンインストール経路を確保
```

これまでは、WebView2 から結果を受け取るために vtable を組み立てていました。今度は、WebView2 から設定を聞かれたら答えるための vtable です。`TargetCompatibleBrowserVersion` を空のままにすると `E_INVALIDARG` で起動に失敗する、といった落とし穴を実機で1つずつ確かめ、`WebView2EnvOptions.cls` として形にしました。

![拡張機能がWebView2で動作してる様子](../../public/img/拡張機能がWebView2で動作してる様子.png)

ここまで来ると、欲が出ます。

> ここまでやったんだから、他のインターフェースも、スカラー値だけならついでに全部繋いじゃえばいいのでは😳

値を読み書きするだけのプロパティなら、vtable の番号さえ分かれば、手間はそれほどかかりません。ズーム倍率、既定のダウンロード先、プロファイル名、ステータスバーの文言。気づけば、WebView2 固有の設定に一通り触れるようになっていました。

際限なく広げたわけではなく、次の3つは対象から外しました。

- 完了コールバックが必要なメソッド
- イベント系（CDP の `Page.*` などで代替できるため）
- ほかのインターフェースに依存するもの

::: tip 到達点（v3.1.0）
2026年9月5日、v3.1.0 として公開しました。拡張機能を扱う `AddBrowserExtension` / `GetBrowserExtensionIds` / `RemoveBrowserExtension` と、起動前の設定を渡す `EnvironmentOptions` が加わっています。使い方は [WebView2モードでできること](/webview2/capabilities)にまとめました。
:::

## VBAとページの橋渡し

v3.1.0 のあとも、WebView2 の対応は続きました。11月に取り組んだのは、VBA とページのやり取りです。

VBA からページを動かすのは、CDP で足ります。難しいのは逆向きでした。ページのボタンから VBA を呼んで返事を受け取る。ページの中で作った大きなデータを、ファイルに保存せずに VBA へ渡す。どちらも、CDP だけでは扱いにくい仕事です。

そこで、CDP で済ませる方針に例外を2つ作り、11月21日の v4.2.2 に入れました。

| 追加したもの | できること |
| --- | --- |
| `AddHostObjectToScript` | VBA のクラスをページに公開する。JavaScript から VBA のメソッドを呼び、戻り値も受け取れる |
| `CreateSharedBuffer` | VBA とページが、同じメモリを読み書きする。大きなデータの受け渡し向け |

1つ目は、たとえばこう使います。

```vb
WebView2Form.ThisWebView2.AddHostObjectToScript "vba", api
```

```js
const msg = await chrome.webview.hostObjects.vba.Hello("Excel");
```

ページの JavaScript が、VBA の `Hello` をそのまま呼んでいます。IE 時代の `window.external` に近い感覚です。

意外だったのは、WebView2 から呼んでもらうための機械語（サンク）を、新しく用意せずに済んだことです。当日のコミットにも、そのまま残っています。

```text
2026-11-20 23:18 `hostObjects`登録/削除機能を追加
                 なんと追加のサンク儀式は不要🫨
2026-11-20 23:54 `ICoreWebView2SharedBuffer`の実装
                 なんとこれも、追加のサンク儀式は不要🫨
```

どちらも、これまでに作った土台の上で、vtable の番号を指定して呼ぶだけで動きました。2つのコミットの間隔は36分です。  
だからこそ、例外として実装することに踏み切りやすかった感じです。

AI時代になって、機械語（サンク）自体は確かに組みやすくはなりましたがやはり、gitで見ると現れる大量の差分が見えると「ん～～🫠」ってなってしまいます。  
あくまでも開発方針は**povo 2.0**スタイル。こう見えて色々と追加コスト/行数とか考えてるのです🦊

ほかの方法との使い分けは、[ブラウザと VBA の双方向やり取り](/guides/two-way)にまとめています。

## 広がっていくWebView2

3月のブレイクスルーのあと、たーぼーさんの実装は世界に広がっていきました。

| 実装 | 特徴 |
| --- | --- |
| [stdWebView](https://github.com/sancarn/stdVBA) | VBA ライブラリ集 stdVBA の1クラス。1つのモジュールを入れるだけで使える |
| [vba-webview2](https://github.com/icemunk/vba-webview2) | 英語版。コードの見直しと修正も加えている |
| [WebView2-4-EXCEL](https://github.com/JINJAHIGH/WebView2-4-EXCEL) | 自分の Excel ブックに組み込みやすいように整理したもの |
| [AccessWebview](https://github.com/jcolozzi/AccessWebview) | Access 向け。32bit と 64bit の両方に対応 |

どれも、説明書や論文でたーぼーさんの名前を挙げています。

一方で、別の道を選んだ実装も出てきました。.NET Framework を経由して PDF を解析するものや、UserForm を HTML に置き換えるものです。

そのうちの1つが、このツールに長く残っていた問題を動かすことになります。

## 止めると落ちるExcel

VBA で WebView2 を動かすと、付いて回る悩みがありました。デバッグのためにブレークポイントで止めたり、停止ボタンを押したりすると、Excel ごと落ちることがあるのです。

以前にも挑みましたが、そのときは直せずに断念しました。ドキュメントには「止めないように」と注意書きを残していました。

12月、.NET Framework を経由して PDF を解析する [Qiita の記事](https://qiita.com/xxxxShinxxxx/items/580d3e60730f23aa0dff)を見かけます。自分の方式と比べてみると、うらやましいと思えたのは1つだけでした。.NET を挟めば、止めても落ちないはずだという点です。

> その仕組みだけ、VBA に持ってこられないかな😳

.NET は、WebView2 と自分のコードの間に薄い層を置いています。それをまねて、VBA の手前に小さな「門番」を機械語で作りました。VBA が動けるときだけ呼び出しを通し、止まっているときは門番が代わりに返事をします。

すんなりとは直りませんでした。ブレークで落ちなくなると、今度は停止ボタンで落ちます。それを直すと、フォームを出したままの停止で落ちます。原因は3つ重なっていました。機械語を並べるのは AI、実機の Excel で止めては落とすのは私です。

12月22日、試した範囲ではどこで止めても、手元の Excel は落ちなくなりました。前なら絶対に止めたくなかったコールバックの中でも、普通の Sub と同じように変数をのぞけます。

念のため、対策前の v4.4.1 に戻して、コールバックの中で止めたまま停止ボタンを押してみました。やはり落ちます。同じ Excel、同じフォーム、同じ止め方で、対策後は何事も起きません。

もう1つ、意地悪も思いつきました。WebView2 を Excel 本体に直接貼り付けると、VBA を停止しても WebView2 だけが残ります。そこへ外からページを再読み込みさせて、もういない VBA に知らせを届けさせるのです。v4.4.1 は落ち、対策後は落ちませんでした。

> 頑張ったかい、あった🥹

後日、もう1つ気になって試したことがあります。門番は、VBA が止まっている間に届いた知らせに「受け取りました」と答えています。本当は処理できていません。正直に「失敗しました」と答えれば、あとで送り直してくれるのではないか。そんな期待を込めて、わざと失敗の返事をしてみました。

何も変わりませんでした。「もう誰もいません」という意味のエラーを返しても、同じです。送り直してもくれないし、送るのをやめてもくれません。WebView2 は、何事もなかったように次の知らせを届けてきます。

> 多分、結果見てないなこれ🙃🙃🙃

いないと伝えても、呼び続けてくる。そういう相手だからこそ、代わりに返事をする門番が要るわけです。

::: info 対策が入っている版
この対策は、2026年12月22日に公開した v4.4.1.1 から入っています。v4.4.1 までの版には含まれていません。確かめたのは 64bit 版の Excel です。

落ちた原因と直し方は、[技術秘話の続編](/stories/DebugRouteTech/webview2-tech2)に書きました。
:::

## 海外にも残る同じ悩み

直したあとで先人たちの投稿や README を読んでいくと、同じ場所でつまずいている人が何人もいました。

| 場所 | 書かれていること |
| --- | --- |
| [VBForums の RC6 を使わないデモ](https://www.vbforums.com/showthread.php?900231) | フォームを閉じて開き直すと落ちる、という報告が2024年9月に付く。2026年6月には、閉じても落ちない改良版が投稿されたが、開発環境の停止ボタンを押すと落ちると添えられている |
| [vba-webview2](https://github.com/icemunk/vba-webview2) | WebView2 の起動中や処理中は、デバッガーで止めないよう注意している。その瞬間は守れず、Excel が落ちるため |
| [AccessWebview](https://github.com/jcolozzi/AccessWebview) | ブレーク中の呼び出しを飛ばす仕組みと、停止後の後始末を備えている。それでも、起動処理や結果待ちの途中でのステップ実行は避けるよう書いている |

VB6 の掲示板から Access 向けの最新の実装まで、対策は少しずつ進んでいます。それでも、私が調べた範囲では、「いつ止めても大丈夫」と書いているものは見つかりませんでした。

実際に、AccessWebview でもコールバックの中で停止してみました。README が避けるよう書いている止め方に近い、意地悪な試し方です。結果は、2回とも Access ごと落ちました。停止したあとに外から再読み込みする試し方でも、やはり落ちます。Access と Excel ではフォームの振る舞いも違うので、単純には比べられませんが、簡単には越えられない壁なのだと分かります。詳しい比較は[技術秘話の続編](/stories/DebugRouteTech/webview2-tech2)に載せました。

人ごとではありません。このツールも、つい先日まで同じ注意書きを載せていました。

## 半年寝かせた種

3月に諦めかけたブランチは、8月に芽を出し、その1週間後には拡張機能まで連れてきました。復活できたのは、本体のほうが、新しい通信路を受け止められる土台に育っていたからです。蒔いた種そのものより、畑を耕し続けたことのほうが、結果的にものを言った気がしています。

そして調べ直してみると、その種も、私が一から用意したものではありませんでした。本に書かれた技術は、ブログ、掲示板、GitHub へと受け継がれていました。このツールが使っているのも、同じ技術です。Power Query のフォルダで見つけた DLL も、たーぼーさんの手で動くものになり、このツールに戻ってきました。

## 次の誰かへ

クラッシュ対策も、自分だけで思いついたものではありません。薄い層という考え方は .NET から、VBA がブレーク中かどうかを見分ける手がかりは、[VBA-SafeTimer](https://github.com/cristianbuse/VBA-SafeTimer) のコメントから借りました。

だから、今度はこちらが残す番です。落ちた原因と直し方を、途中で外れた仮説も含めて、技術秘話の続編に書きました。

どこかの誰かが VBA で WebView2 を動かし、停止ボタンを押して、Excel ごと落ちる。そのとき、この記録にたどり着いてくれたらうれしいです。私が12月になって、海の向こうの掲示板で、同じ技術に挑んでいた人たちの記録を見つけたように。

::: tip フィナーレ
ブレイクスルーの記事を書き、`Wv2Thunks.bas` という土台まで公開してくれた、たーぼーさんに改めて感謝します。8月の報告がなければ、このブランチはもうしばらく凍ったままだったはずです。

そして、名前も知らなかった VB6 の先人たちにも感謝します。このクラッシュ対策も、次の誰かに届きますように。
:::

## 次に読む

- [このツールの誕生秘話](/stories/DevHistory/birth-story)（半年前に埋めた種を掘り起こす章）
- [技術秘話: WebView2 経路](/stories/DebugRouteTech/webview2-tech)（vtable の番号計算と、自作のコールバックオブジェクト）
- [技術秘話: WebView2 経路・クラッシュをなくすまで](/stories/DebugRouteTech/webview2-tech2)（12月のクラッシュ対策と、ほかの実装との比較）
- [ブラウザと VBA の双方向やり取り](/guides/two-way)（`AddHostObjectToScript` と共有バッファの使い方）
- [WebView2モードの設計思想について](/webview2/design)（機械語サンクと vtable の設計）
- [WebView2モードでできること](/webview2/capabilities)（拡張機能と `EnvironmentOptions` の使い方）
- [Excel単独で「真のWebView2」を完全制御する](/userform/vba-only)

<script setup>
import { onContentUpdated } from 'vitepress'

onContentUpdated(() => {
  if (typeof window !== 'undefined' && window.twttr) {
    window.twttr.widgets.load()
  }
})
</script>
