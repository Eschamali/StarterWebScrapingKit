---
description: BiDi セッション起動・タブ管理・ExecuteBiDi・イベント購読など、ブラウザ単位の BiDi 制御を解説します。
---

# WebDriverBiDiMode

BiDi セッション／ブラウザ相当です。Playwright の **Browser** に対応します。

```vb
Dim mode As WebDriverBiDiMode
Set mode = ShSetting01_StartBrowser.StartBiDiMode
Dim tab As WebDriverBiDiContext
Set tab = mode.getTab(setMain:=True)
tab.navigate "https://example.com"
mode.CloseBrowser
```

タブからすぐ始めたい場合は設定シートの `StartBiDiModeContext` → [`WebDriverBiDiContext`](./WebDriverBiDiContext) が簡単です。

## 起動・再接続・終了

### `OpenBrowser`

```vb
Public Function OpenBrowser(caps As BrowserCapabilities) As String
```

ブラウザを WebDriver BiDi として起動し、`session.new` まで行います。日常利用では設定シート経由を推奨します（内部でこのメソッドを呼んでいます）。戻り値は初期接続先の URL 文字列です。

| 引数 | 意味 |
| --- | --- |
| `caps` | 起動時のオプションをまとめた [`BrowserCapabilities`](/api/cdp/BrowserCapabilities) |

ユーザーデータフォルダ名・ブラウザの種類・追加の起動引数・初期 URL などは、すべて `caps` で渡します。`session.new` に渡す `sessionCapabilitiesRequest` は、`caps.SetBiDi_SessionCapabilitiesRequest` で設定します。

```vb
Dim caps As New Dictionary
' ... capabilities を組み立て ...
Set BrowserCapabilities.SetBiDi_SessionCapabilitiesRequest = caps

Dim mode As WebDriverBiDiMode
Set mode = New WebDriverBiDiMode
mode.OpenBrowser BrowserCapabilities
```

`sessionCapabilitiesRequest` の詳細は [はじめに](/getting-started#sessioncapabilitiesrequest-とは)。

### `reattach`

```vb
Public Sub reattach(reattachInfo As ReattachOptions)
```

既存の BiDi 接続へ再接続します。通信経路（Pipe / Port）は、[`ReattachOptions`](/api/cdp/ReattachOptions) で指定します。

| 引数 | 意味 |
| --- | --- |
| `reattachInfo` | 再接続時のオプションをまとめた [`ReattachOptions`](/api/cdp/ReattachOptions)。制御経路の指定が必須。BiDi-CDP Mapper が再始動されたときに使う `SetBiDi_SessionCapabilitiesRequest` なども、ここで設定します |

戻り値はありません。[`CDPBrowser.reattach`](/api/cdp/CDPBrowser) と同じく、再接続に失敗した場合は **VBA エラーで停止**します（エラーで止めたくない場合は呼び出し側で `On Error` を使ってください）。

```vb
' Pipe 版
ReattachOptions.Set_PipeMode = ShSetting01_StartBrowser.CurrentUserName

Dim mode As New WebDriverBiDiMode
mode.reattach ReattachOptions

' Port（WebSocket）版
Dim ws As CDPCoreViaWebSocket
Set ws = New CDPCoreViaWebSocket
' ... 接続済み ws を用意する ...
ReattachOptions.Set_WebSocketMode(ws) = UserName

Set mode = New WebDriverBiDiMode
mode.reattach ReattachOptions
```

::: tip 注意
- パイプが生きていない場合は、このメソッドから再開できません。Part1 からやり直してください
- BiDi-CDP Mapper が再始動された場合のほか、デバッグ中の BiDi セッションが無い（`session.status` の `ready` が `True`）場合にも、`session.new` を行います。このとき `SetBiDi_SessionCapabilitiesRequest` が適用されます
- `ReattachOptions` は使い切りです。`reattach` を呼ぶたびに、制御経路を指定し直してください
:::

詳細は [再接続](/guides/reattach) / [WebSocket モード](/websocket/capabilities)。

### `CloseBrowser`

```vb
Public Sub CloseBrowser()
```

`browser.close` を送ってブラウザを終了し、Excel テーブル上のメインタブ情報と接続ハンドルを解放します。

```vb
mode.CloseBrowser
```

### `sessionEnd`

```vb
Public Function sessionEnd() As BiDiCDPJConv
```

BiDi コマンド [`session.end`](https://w3c.github.io/webdriver-bidi/#command-session-end) を実行し、**ブラウザは閉じずに**、BiDi による制御（デバッグ）だけを終わらせます。ブラウザを開いたまま後始末をしたいときに使います。WebSocket 経由の場合は、WebSocket の切断も同時に起こります。持っている通信ハンドル（パイプ / WinSock）も、このときに閉じます。

```vb
mode.sessionEnd   ' ブラウザは開いたまま、BiDi 制御だけ終了
```

::: tip 注意
通信の切断が同時に起こるため、エラーは無視する動作になっています（`StopBiDiError:=False` 相当）。ブラウザごと終了したい場合は [`CloseBrowser`](#closebrowser) を使ってください。
:::

## タブ

### `newTab`

```vb
Public Function newTab( _
    Optional newWindow As Boolean, _
    Optional isBackground As Boolean, _
    Optional setMain As Boolean _
) As WebDriverBiDiContext
```

新規タブ（またはウィンドウ）を開き [`WebDriverBiDiContext`](./WebDriverBiDiContext) を返します。BiDi では作成時に URL 直指定はできません。開いたあと `navigate` してください。

| 引数 | 意味 |
| --- | --- |
| `newWindow` | `True` で新しいウィンドウ、`False`（既定）で既存ウィンドウにタブ |
| `isBackground` | `True` でバックグラウンド（非アクティブ）で開く |
| `setMain` | `True` で Excel に context を記録（reattach 用） |

```vb
Dim tab As WebDriverBiDiContext
Set tab = mode.newTab(setMain:=True)
tab.navigate "https://example.com"

Set tab = mode.newTab(newWindow:=True, isBackground:=True)
```

関連: [マルチタブ](/guides/multi-tab)

### `getTab`

```vb
Public Function getTab( _
    Optional Url As String, _
    Optional maxDepth As Long, _
    Optional setMain As Boolean, _
    Optional doRetrySecond As Double _
) As WebDriverBiDiContext
```

既に開いているタブ（またはその中の iframe）の browsing context を URL で探し、[`WebDriverBiDiContext`](./WebDriverBiDiContext) として返します。見つからない場合は `Nothing` です。

浅い階層から順に探し（幅優先）、同じくらい条件に合うものが複数あれば、浅い方（タブ → iframe の順）を選びます。

| 引数 | 意味 |
| --- | --- |
| `Url` | URL。先頭一致を優先し、次に部分一致で探す。省略時は最初のトップレベルのタブ |
| `maxDepth` | どこまで潜るか。`0`（既定）ならトップレベルのタブのみ、`n` なら n 階層下の iframe まで、負の値なら無制限 |
| `setMain` | `True` で Excel に context を記録 |
| `doRetrySecond` | 指定秒以内に見つかるまでリトライ。`0`（既定）なら 1 回のみ |

```vb
' 直近のタブへ
Dim tab As WebDriverBiDiContext
Set tab = mode.getTab(setMain:=True)

' URL 部分一致
Set tab = mode.getTab(Url:="example.com")

' iframe まで含めて最大 5 秒リトライ
Set tab = mode.getTab(Url:="https://challenges.cloudflare.com/", maxDepth:=2, doRetrySecond:=5)
```

::: tip 注意
WebDriver BiDi ではタブ名（タイトル）での検索はできません。URL で探してください。
:::

### メインタブの記録

Excel テーブルへのメイン browsing context id の記録は、`newTab` / `getTab` の `setMain:=True` で行います。記録用の `serializeMainTab` は `Friend`（ツールの中だけで使う、非公開のメンバー）です。

```vb
Set tab = mode.getTab("https://example.com", setMain:=True)
Debug.Print tab.CurrentContext
```

## プロトコル・イベント

### `ExecuteBiDi` / `ExecuteBiDiAsync`

```vb
Public Function ExecuteBiDi(methodName As String, _
    Optional params As Dictionary, _
    Optional StopBiDiError As Boolean = True) As BiDiCDPJConv

Public Function ExecuteBiDiAsync(methodName As String, _
    Optional params As Dictionary, _
    Optional StopError As Boolean = True) As Long
```

セッション／ブラウザ向け BiDi コマンドです。結果を待つか（`ExecuteBiDi`）、待たずに後で確認するか（`ExecuteBiDiAsync`）の 2 種類があります。

| 引数 | 意味 |
| --- | --- |
| `methodName` | メソッド名（例: `"browsingContext.navigate"` / `"browser.close"`） |
| `params` | params の `Dictionary`。省略時は空の `{}` |
| `StopBiDiError` / `StopError` | 失敗時に停止するか。既定は `True` |

`ExecuteBiDiAsync` はコマンド実行時の **id（`Long`）のみ**を返し、結果は待ちません。回収は [`TakeResultBiDi`](#takeresultbidi) で行います。

```vb
Dim params As New Dictionary
params.Add "url", "https://example.com"
params.Add "wait", "complete"
' ※ Context 側の ExecuteBiDi は context を自動付与

Dim result As BiDiCDPJConv
Set result = mode.ExecuteBiDi("browser.getUserContexts", New Dictionary)
```

詳細は [低レイヤー BiDi / CDP コマンドについて](/guides/extend-raw-protocol)。

### `SetBiDiPlusChannel`

```vb
Public Property Let SetBiDiPlusChannel(ChannelStr As String)
```

BiDi+ 独自の拡張フィールドである [`goog:channel`](https://github.com/GoogleChromeLabs/chromium-bidi#field-googchannel) を設定します。以降に送信する全 BiDi コマンドへ、指定した文字列タグが自動付与されます。CDP そのものの動作には影響せず、ログを見返す際の目印として使えます。

| 引数 | 意味 |
| --- | --- |
| `ChannelStr` | 付与する `goog:channel` の値。空文字（または `vbNullString`）でフィールド自体を外す |

```vb
mode.SetBiDiPlusChannel = "MyTask"   ' 以降のBiDiコマンドすべてに `"goog:channel":"MyTask"` が付与される
```

`WebDriverBiDiContext` からは `ThisWebDriverBiDiMode.SetBiDiPlusChannel` 経由で同じ値を設定します。詳細は [低レイヤー BiDi / CDP コマンドについて](/guides/extend-raw-protocol)（「`goog:channel`フィールド」節）。

### `TakeEvents`

```vb
Public Sub TakeEvents(Optional StopApiError As Boolean = True, Optional destruction As Boolean)
```

非同期応答／イベントの吸い上げです。受信 → 解析 → 蓄積中のメッセージの `RaiseEvent` までを一括で行います。[`TakeResultBiDi`](#takeresultbidi) の前に呼び出す必要があります。

| 引数 | 意味 |
| --- | --- |
| `StopApiError` | Pipe／WebSocket 障害時に停止するか。既定は `True` |
| `destruction` | `True` でストリームに蓄積せず破棄するだけ（`RaiseEvent`は起きない） |

```vb
mode.TakeEvents
```

1回の `TakeEvents` でどこまで処理するかは、次の2つのプロパティで決めます。どちらも既定は `0`（上限なし）で、そのときは届いている分を全部 `RaiseEvent` してから戻ります。

### `SetLimitTakeEvents` / `SetLimitReceive` / `UnprocessedBiDi`

```vb
Property Let SetLimitTakeEvents(Count As Long)
Property Let SetLimitReceive(Count As Long)
Property Get UnprocessedBiDi() As Boolean
```

| メンバー | 意味 |
| --- | --- |
| `SetLimitTakeEvents` | 1回の `TakeEvents` で `RaiseEvent` する回数の上限。この回数に達すると、残りを持ったまま呼び出し元（`bas` 側）へ戻ります。`0` で上限なし |
| `SetLimitReceive` | 1回の `TakeEvents` で、受信の API（`ReadFile` / `recv` など）を呼ぶ回数の上限。ネットワークの監視などでデータが流れ続けても、受信処理に居続けずに戻れます。`0` で上限なし |
| `UnprocessedBiDi` | 前回の `TakeEvents` が、処理しきれずに残したものがあるか。`True` なら、間を空けずにもう一度 `TakeEvents` を呼ぶ合図です |

たとえば `SetLimitTakeEvents = 1` にすると、`TakeEvents` を呼ぶたびに 1 件ずつ `RaiseEvent` して戻ってきます。特定のイベントが来た時点で割り込み、残りの処理を止める、といった高度な処理も、`bas` 側は `TakeEvents` を呼ぶだけで書けます。

```vb
mode.SetLimitTakeEvents = 1          ' 1 件ずつ戻ってくる
Do
    mode.TakeEvents
    If foundTarget Then Exit Do      ' イベントのハンドラーで立てたフラグを見て割り込む
Loop While mode.UnprocessedBiDi
mode.SetLimitTakeEvents = 0          ' 元に戻す
```

- `UnprocessedBiDi` が `False` でも、「ブラウザから何も来ていない」とは限りません。VBA は `TakeEvents` を呼んだときしか受信しないため、まだ受け取っていないメッセージは、次の `TakeEvents` で届きます
- 残るものは、上限の設定で変わります
  - どちらも `0`：何も残りません（常に `False`）
  - `SetLimitReceive` が `0`、`SetLimitTakeEvents` が `1` 以上：`RaiseEvent` しきれなかった、完成したメッセージ
  - `SetLimitReceive` が `1` 以上：上に加えて、受信途中のメッセージの断片。断片だけが残っているときは、次の `TakeEvents` で `RaiseEvent` が 0 回のこともあります
- 上限は、同じブラウザにつながっているタブ（`WebDriverBiDiContext`）にも効きます

::: warning 上限を使っているときの `destruction:=True` に注意
上限で処理を残した状態から `TakeEvents destruction:=True` を呼ぶと、通信方式によって結果が変わる問題が分かっています（[issue #7](https://github.com/Eschamali/StarterWebScrapingKit/issues/7)）。

- WebView2：残っていた分も含めて破棄します
- Pipe／WebSocket：残っていた分は破棄されず、そのまま `RaiseEvent` されます
- Pipe／WebSocket で `SetLimitReceive` によりメッセージが欠けたまま戻った直後だと、欠けた前半だけが残り、次の `TakeEvents` で壊れた JSON になる（構文エラーで止まる）おそれがあります

上限を使った後に破棄したいときは、上限を `0` に戻し、`UnprocessedBiDi` が `False` になるまで `TakeEvents` を呼んでから破棄してください。
:::

### `TakeResultBiDi`

```vb
Property Get TakeResultBiDi(commandID As Long) As String
```

`ExecuteBiDiAsync` が返した id をキーに、蓄積された実行結果（JSON 文字列）を取り出します。取り出し後は Dictionary から削除されます。結果がまだ無い場合は空文字を返します。

```vb
Dim cmdId As Long
cmdId = mode.ExecuteBiDiAsync("browsingContext.navigate", params)

Do
    mode.TakeEvents
    Dim raw As String
    raw = mode.TakeResultBiDi(cmdId)
    If LenB(raw) Then Exit Do
    DoEvents
Loop
```

::: tip
コマンド回数が20億を超えると、オーバーフロー対策により蓄積中の結果履歴が **すべて削除**されます。未回収の `ExecuteBiDiAsync` 結果も消える点に注意してください。
:::

### `LastBiDiJsonError`

```vb
Property Get LastBiDiJsonError() As Dictionary
```

`ExecuteBiDi` 経由で記録された、**最後の BiDi コマンドエラー**です。`Err.LastDllError` と同様、成功しても消えません。

`StopBiDiError:=False` のとき、戻り値が `Nothing` なら本プロパティで詳細を確認します。

```vb
Dim result As BiDiCDPJConv
Set result = mode.ExecuteBiDi("webExtension.install", params, False)

If result Is Nothing Then
    Debug.Print mode.LastBiDiJsonError("message")
    ' 必要なら mode.LastBiDiJsonError.RemoveAll でクリア可
End If
```

### `BiDiEvents`

```vb
Property Get BiDiEvents() As Dictionary
Property Set BiDiEvents(ObjDic As Dictionary)
```

標準モジュール上で BiDi の非同期イベントを受け取るための蓄積口です（CDP の `BrowserEvents` 相当）。

| 操作 | 意味 |
| --- | --- |
| `Set … = New Dictionary` | 記録開始 |
| `Set … = Nothing` | 記録停止 |
| 退避した Dictionary を再代入 | セーブ／再開 |

```vb
Set mode.BiDiEvents = New Dictionary
' ... SubscribeBiDiEvent 後に操作 ...
mode.TakeEvents
' mode.BiDiEvents を参照
Set mode.BiDiEvents = Nothing
```

### `SubscribeBiDiEvent`

```vb
Property Set SubscribeBiDiEvent(Optional subscribe As Boolean = True, Optional params As Dictionary, events As Collection)
Property Let SubscribeBiDiEvent(Optional subscribe As Boolean = True, Optional params As Dictionary, events)
```

`session.subscribe` / `session.unsubscribe` を実行します。どのイベントを購読中かの管理は呼び出し側で行います。

| 引数 | 意味 |
| --- | --- |
| `subscribe` | `True`（既定）で購読、`False` で購読解除 |
| `params` | [`WebDriverBiDiContext`](./WebDriverBiDiContext#subscribebidievent) からタブ単位で呼ぶ際に内部で使用。直接指定は不要 |
| `events` | SET: イベント名の `Collection`／LET: 1次元配列または文字列1件（例: `"network.beforeRequestSent"`） |

```vb
' Collection版（SET）
Dim events As New Collection
events.Add "network.beforeRequestSent"
events.Add "network.responseCompleted"
events.Add "log.entryAdded"
Set mode.SubscribeBiDiEvent = events

' 配列版（LET）
mode.SubscribeBiDiEvent = Array("network.beforeRequestSent", "network.responseCompleted", "log.entryAdded")

' 解除
Set mode.SubscribeBiDiEvent(False) = events
```

`params` を省略した場合はブラウザ全体（全タブ共通）での購読になります。タブ単位で購読したい場合は [`WebDriverBiDiContext.SubscribeBiDiEvent`](./WebDriverBiDiContext#subscribebidievent) を使ってください。

手順・セーブ／再開は [イベント購読](/guides/events) を参照してください。

## タイムアウト

### `TimeOutSecond`

```vb
Property Let TimeOutSecond(TimeSec As Double)
Property Get TimeOutSecond() As Double
```

BiDi コマンド結果待ちの上限です。デフォルトは **30 秒**です。

```vb
mode.TimeOutSecond = 60
Debug.Print mode.TimeOutSecond   ' 60（設定中の値を読み返せる）
```

タブ側（[`WebDriverBiDiContext`](./WebDriverBiDiContext)）からは `ThisWebDriverBiDiMode.TimeOutSecond` で同じ値を触れます。

詳細は [タイムアウト設定方法について](/guides/timeout)。

## ユーティリティ

### `sleep`

```vb
Public Sub sleep(Optional seconds As Double = 0.5)
```

指定秒待ちます。既定は `0.5` 秒です。

```vb
mode.sleep 1
```

### `TimerCounter`

```vb
Public Function TimerCounter() As Double
```

単調増加の経過ミリ秒です。VBA の `Timer` 関数の代わりに、自前ループのタイムアウト判定へ使えます。

```vb
Dim startMs As Double
startMs = mode.TimerCounter
Do
    mode.TakeEvents
    If mode.TimerCounter - startMs > 5000 Then Exit Do
    DoEvents
Loop
```

詳細は [タイムアウト設定方法について](/guides/timeout)。

### `printMsg`

```vb
Public Sub printMsg(LogLevel_ As LogLevelName, strMsg As String, From As String, _
    Optional isHeader As Boolean = False, Optional doRaiseError As Boolean)
```

デバッグ／ログ出力です。通常はフレームワーク内部から呼ばれます。

## 高度な／内部寄りの API

日常利用では意識不要です。拡張やフレームワーク連携向けです。

### `RunCollect_InfoList`

```vb
Property Set RunCollect_InfoList(ArgCollect As Collection)
```

`browsingContext.contextCreated` で得た InfoList を、渡した `Collection` に蓄積します。`Nothing` で収集停止（用が済んだら必ず解放）。

```vb
Dim info As New Collection
Set mode.RunCollect_InfoList = info
' ... タブ作成などの操作 ...
Set mode.RunCollect_InfoList = Nothing
```

### `EnableDiscoverContexts`

```vb
Property Let EnableDiscoverContexts(Flag As Boolean)
```

`browsingContext.contextCreated` / `contextDestroyed` の購読と、確保中 `WebDriverBiDiContext` のカウントに使います。Context の生成／破棄時に呼ばれる想定です。

::: tip 読み込み待機用のイベント
`navigationStarted` / `domContentLoaded` / `load` の購読も同時に行います（[`WaitEvents`](/api/bidi/WebDriverBiDiContext#waitevents) によるイベント駆動の読み込み待機のため）。
:::

### `ExEvent`（イベント）

```vb
Public Event ExEvent(methodName As String, RawJson As String)
```

自作の拡張クラス向けのイベントです。購読中の BiDi 非同期イベント（`browsingContext.load`、`network.beforeRequestSent` など）が届くたびに発生します。BiDi のイベントはブラウザ全体で1本なので、タブ単位のイベントもここに届きます。対象のタブは `RawJson` の `params.context` で判定してください。

```vb
Private WithEvents ex_BiDiMode As WebDriverBiDiMode

Friend Sub Init(Inheritance As WebDriverBiDiContext)
    Set ex_BiDiMode = Inheritance.ThisWebDriverBiDiMode
End Sub

Private Sub ex_BiDiMode_ExEvent(methodName As String, RawJson As String)
    If methodName = "browsingContext.userPromptOpened" Then Debug.Print RawJson
End Sub
```

## 関連

- [`WebDriverBiDiContext`](./WebDriverBiDiContext)
- [CDP と BiDi](/concepts/cdp-vs-bidi)
- [マルチタブ](/guides/multi-tab)
- [イベント購読](/guides/events)
- [低レイヤー BiDi / CDP コマンドについて](/guides/extend-raw-protocol)
- [タイムアウト設定方法について](/guides/timeout)
- [再接続](/guides/reattach)
