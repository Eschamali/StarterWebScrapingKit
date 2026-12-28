---
description: VBA 単体で CDP を制御する3プロジェクト（StarterWebScrapingKit / VBAChromeDevProtocol / vba-cdp-webdriver）の位置づけと系譜。2つの源流がどこで合流したかをソースの物的証拠から辿ります。
---

# VBA 圏での CDP 制御 ― 3プロジェクト比較

[Puppeteer / Playwright との比較](/core-comparison/)では「言語の壁を越えて同じ答えに辿り着いた」という話をしました。このコーナーはその逆で、**同じ VBA という土俵の上で、同じ CDP を相手にした3つのプロジェクトが、どこで同じ答えに至り、どこで道を分けたか**を追います。

<PromoMovie src="/promo/ReiwaIE_VbaCompare.html" title="VBA 圏 CDP 三つ巴" />

::: info 点検日と対象の版
2026年12月28日、公開1周年を機に3者のソースを読み直し、評価を更新しました。

- StarterWebScrapingKit：v4.4.1.2（2026-12-25）
- VBAChromeDevProtocol：`1a05957`（2022-12-27。以後の更新なし）
- vba-cdp-webdriver：`2b12f83`（2026-09-03）

上の動画も、この点検の内容に合わせて作り直しました。前回から変わった点は[点検で変わった評価](#review-changes)にまとめています。
:::

## 比較対象

| | 作者 | 位置づけ |
| --- | --- | --- |
| **StarterWebScrapingKit** | Eschamali / longvh211 / Daniel Polak | Excel ブック1つで完結する統合スターターキット。Pipe / WebSocket / WebView2 の3経路に対応 |
| **[VBAChromeDevProtocol](https://github.com/PerditionC/VBAChromeDevProtocol)** | PerditionC | CDP 全ドメインを自動生成で網羅した低レイヤーラッパー |
| **[vba-cdp-webdriver](https://github.com/totqkke/vba-cdp-webdriver)** | totqkke | kabkabkab 氏の作品を機能強化した、Selenium 風 API を持つ派生版。操作の記録から VBA コードを生成するブックも配布 |

README の自己紹介からして性格が違います。VBAChromeDevProtocol は「a VBA version of Puppeteer/Selenium」と名乗りつつ、こう書いています。

> Note: if you can use Puppeteer, Playright, Selenium, or some other tool - then use it!
> But if you can only use VBA, then this is meant to provide a means to automate Chrome or Edge based browsers.

「VBA しか使えないなら」という前置きは、3者に共通する出発点でもあります。

## 系譜 ―― 源流は1つではない

「StarterWebScrapingKit は他2つの美味しいところを融合した」と言いたくなるところですが、調べると**融合というより血縁**でした。しかも源流は2つあります。

```mermaid
flowchart TB
  subgraph A["源流A ― Pipe 通信"]
    chris["ChrisK23<br/>CodeProject 記事 clsEdge"]
  end
  subgraph B["源流B ― WebSocket 通信"]
    kab["24000 / kabkabkab<br/>ChromeControler-No-Selenium (2022)"]
  end
  chris --> perd["PerditionC<br/>VBAChromeDevProtocol"]
  chris --> longv["longvh211<br/>Chromium-Automation-with-CDP-for-VBA"]
  perd -.->|サンプルを参考| longv
  kab --> vcw["totqkke<br/>vba-cdp-webdriver (2026)"]
  longv --> swsk["StarterWebScrapingKit"]
  kab -.->|"WebSocket の出発点<br/>（現在は自前実装に置換）"| swsk
```

- **源流A** は ChrisK23 氏の CodeProject 記事。VBAChromeDevProtocol の README にも `clsCDP derived from clsEdge` と明記されています。ここから **Pipe 通信**の系統が伸びます
- **源流B** は 24000 氏（kabkabkab）の 2022 年の作品。こちらは ChrisK23 氏への言及が一切なく、**WebSocket 前提で独立に生まれた**系統です
- StarterWebScrapingKit は、Pipe 側（longvh211 氏経由で源流A）と WebSocket 側（源流B）の**両方の血を引くハイブリッド**

ただし、源流B と同じ WinHTTP ベースの WebSocket 処理は、今の StarterWebScrapingKit には残っていません。CDP 用の WebSocket 通信は2026年7月に WinSock の自前実装へ置き換わり、残っていた汎用 WebSocket クラスも v4.0.0（2026-10-11）の直前に廃止されました。README の謝辞に「WebSocket実装のコアロジック」として名前が残る、出発点としての関係です。

つまり VBAChromeDevProtocol は直接の親ではなく、**同じ原典から分岐した従兄弟**にあたります。

## 血縁の物的証拠 ―― 同じ名前の関数

系譜の話は、ソースを並べると一目瞭然です。VBAChromeDevProtocol と StarterWebScrapingKit には、**同じ名前・同じコメントの関数**が今も残っています。

```vb
' VBAChromeDevProtocol / clsCDP.cls:63
' CDP messages received from chrome are null-terminated
' It seemed to me you cant search for vbnull in a string
' in vba. Thats why i re-implemented the search function
Private Function searchNull() As Long
    For i = 1 To lngBufferLength
        If Mid(strBuffer, i, 1) = vbNullChar Then
            searchNull = i
            Exit Function
        End If
    Next i
End Function
```

```vb
' StarterWebScrapingKit / CDPCore.cls
'------------------------------------------------------------
' CDP messages received from chrome are null-terminated
' Updated: 25/10/25: Daniel Polak - new faster version
'------------------------------------------------------------
Private Function searchNull(checkString As String, StartPos As Long) As Long
    lngPos = InStr(StartPos, checkString, vbNullChar, vbBinaryCompare)
```

`' CDP messages received from chrome are null-terminated` という**コメントの1行が完全に一致**しています。原典から受け継がれたものが、片方では「VBA では `vbNullChar` を検索できないと思ったので自分で書き直した」という当時の判断のまま残り、もう片方では `InStr` に置き換えられて日付入りの更新履歴が足されている。

この2行の差が、このコーナー全体の縮図です。**出発点は同じで、その後どこまで手を入れ続けたかだけが違う。**

::: info なぜ `InStr` で良かったのか
元コメントの「検索できないと思った」は誤解で、`InStr` に `vbBinaryCompare` を指定すれば `vbNullChar` は普通に見つかります。1文字ずつ `Mid` で回す実装はネイティブ関数1回に置き換えられ、しかもその修正はコア比較の[バッファ管理の話](/core-comparison/transport)にそのまま繋がっています。
:::

## 独立に同じ道を辿った例 ―― Pipe が先、WebSocket が後

もうひとつ面白い一致があります。両プロジェクトとも **「Pipe が本流、WebSocket は後付け」** という同じ順番で進化しました。

> **VBAChromeDevProtocol / README.md**
> Primarily connects directly to browser using ... pipes when started, however, **now also has basic support** for connecting to browser through standard websocket interface

> **StarterWebScrapingKit / README.md**
> 起動済みブラウザへの後付け接続や、別端末・Android実機への接続も可能

これは Port（WebSocket）ルートの説明です。このルートが正式対応になったのは v2.3.0（2026-07-12）です。README では今も、Pipe が「本POCの主軸」、Port が2番手という並びになっています。

これは真似ではなく、**技術的な必然**です。Pipe は `--remote-debugging-pipe` で自分がブラウザを起動するときにしか使えません。一方で「すでにログイン済みのブラウザに後から乗りたい」という要求は、Pipe では原理的に不可能で `--remote-debugging-port` 経由の WebSocket しか道がない。Pipe で作り始めた道具は、実用を重ねると必ずこの壁にぶつかります。

その後 StarterWebScrapingKit は、v3.0.0（2026-08-30）で3本目の経路として WebView2 を加えました。UserForm に埋め込んだブラウザを、ポートもパイプも使わずに CDP で操作する経路で、他の2者にはありません。

対照的に、源流Bから生まれた vba-cdp-webdriver は最初から WebSocket 一本です。中核クラスの名前がそのまま `a1_WebSocketCommunicator.cls` であることに表れています。

## 点検で変わった評価 {#review-changes}

3者のソースが変わったために評価が動いたものと、以前の記述が誤っていたものがあります。

| 項目 | 以前の記述 | 今回の評価 | 理由 |
| --- | --- | --- | --- |
| [ポップアップの追跡](/vba-comparison/multi-tab) | VBAChromeDevProtocol が最も厳密 | StarterWebScrapingKit と互角 | v4.2.0 で `openerId` を辿る `PopupCatch` / `getTabForOpenerID` が入った |
| [よくあるイベント処理の完成品](/vba-comparison/events) | vba-cdp-webdriver の強み | 差は縮まったが、手数は今も vba-cdp-webdriver が少ない | StarterWebScrapingKit に DL 監視・ファイル選択・ダイアログ・PDF・SPA 待機の公式拡張が揃った |
| [操作の記録とコード生成](/vba-comparison/structure) | 記載なし | vba-cdp-webdriver だけが持つ | 2026年5月以降、記録機能付きのブックが追加された |
| [vba-cdp-webdriver の生 CDP](/vba-comparison/structure) | 提供されていない | 提供されている（JSON は手書き） | **記述の誤り**。`IWebDriver.ExecuteCDP` を見落としていた |
| [VBAChromeDevProtocol の開発体制](/vba-comparison/conclusion) | 一人開発と読める書き方 | 作者のほかに1名が参加 | **記述の誤り**。Git の履歴で確認した |

VBAChromeDevProtocol のソースは前回から変わっていません。型付きドメイン層が3者で唯一という評価もそのままです。

## このコーナーで扱う内容

| ページ | 扱う内容 |
| --- | --- |
| [イベント処理と拡張性](/vba-comparison/events) | 登録制コールバック / `Select Case` 固定 / `RaiseEvent` の3方式 |
| [マルチタブとセッション管理](/vba-comparison/multi-tab) | `sessionId` 多重化・再接続コスト・非同期実行・接続エンドポイントの選択 |
| [クラス構成とコード生成](/vba-comparison/structure) | 3つの異なる分割軸と、2種類のコード生成（CDP 仕様から / 操作の記録から） |
| [使い分けと、分かれ道](/vba-comparison/conclusion) | 用途別の選び方と、3者を分けたもの |

::: tip 先に結論
総合力では StarterWebScrapingKit が抜けていますが、**全部門で1位ではありません**。単体タブだけで手早く済ませたい、あるいは操作を記録してコードの下書きを作りたいなら vba-cdp-webdriver が最短です。生の CDP コマンドを型付きで叩きたいなら、VBAChromeDevProtocol のドメイン層が最強です。詳しくは[使い分けのページ](/vba-comparison/conclusion)をご覧ください。
:::

## 関連

- [Puppeteer / Playwright とのコアロジック比較](/core-comparison/) — 同じ比較を Node 勢に対して行ったもの
- [アーキテクチャ](/concepts/architecture) — このキット側のクラス構成
- [設計思想](/concepts/design-philosophy) — なぜコアに全リソースを振ったのか
