---
description: Excel の UserForm に埋め込んだ WebView2 を、Pipe / WebSocket と同じ CDPContext / CDPElement の感覚で制御する方法を紹介します。
---

# WebView2モードでできること

Pipe・WebSocket が「外部のブラウザプロセス」を相手にするのに対し、WebView2 モードは **Excel自身のUserFormに埋め込んだブラウザ**を制御します。デバッグポート`--remote-debugging-port`も匿名パイプ`--remote-debugging-pipe`も使いません。

- Excel の UserForm に本物の WebView2 を埋め込み、リッチな画面（React / Vue / SPA など）を表示しつつ、同じタブを CDP で操作したい場合
- 社内ツールとして、1枚の xlsm だけで「ブラウザ埋め込みUI」を配布したい場合

いわゆる、**IE時代のWebBrowserコントロールを、Edge時代によみがえらせる**ことが可能になります🥳

詳しい経緯・実装の考え方は [設計思想について](/webview2/design) を参照してください。

## 基本的な接続方法

いちばん簡単なのは、同梱の `WebView2Form` を使う方法です。

```vb
'***************************************************************************************************
'                                ■■■ Hello World ■■■
'***************************************************************************************************
'* 機能　　：WebView2を起動します。基本的な呼び出しフローです
'---------------------------------------------------------------------------------------------------
'* 注意事項：・`ICoreWebView2Settings`等の一部設定は、ページ遷移前のみ有効です
'            ・`ICoreWebView2EnvironmentOptions`の設定は、WebView2プロセス起動前のみ有効です
'***************************************************************************************************
Sub WebView2OnExcelUserForm()
    With WebView2Form
        '1. 起動前設定を施す(任意)
        .ThisWebView2.EnvironmentOptions.Set_AllowSingleSignOnUsingOSPrimaryAccount = False  'シングルサインオンの切り替え

        '2. WebView2プロセスを起動
        .StartCDPModeWebView2

        '3. 遷移前の事前設定を施す(任意)
        .ThisWebView2.DevToolsEnabled = False       'DevToolsウィンドウ起動禁止
        .ThisWebView2.ContextMenuEnabled = False    '右クリック禁止
        .ThisWebView2.StatusBarEnabled = False      '左下に出るステータステキストを表示しない

        '3. CDPとして、ページ遷移
        'シングルサインオンを無効：Microsoftアカウントの紹介
        'シングルサインオンを有効：あなたのPCでログイン中のMicrosoftアカウント設定ページに自動遷移
        .ThisCDPContext.navigate "https://account.microsoft.com/"

        '4. フォームを表示
        '※UserFormを閉じるまで、ブロッキングされます
        .show
    End With
End Sub
```

同梱デモ: `Demo_WebView2.WebView2OnExcelUserForm`

内部では、`WebView2Form.StartCDPModeWebView2` が `BrowserCapabilities.SetWebView2Mode` に WebView2 のオブジェクトを入れて `CDPContext.OpenBrowserAndConnectTab` を呼び、WebView2の`Environment`/`Controller`/`ICoreWebView2`を生成して、Pipe版・Port版と**まったく同じCDPスタック**に接続します。埋め込んでしまえば、`getElementByQuery` や `jsEval` など、これまでのガイドで説明してきた操作がそのまま使えます。

このデモには、WebView2モードならではの基本操作が3つ詰め込まれています。

::: tip 初期化に失敗したとき
`WebView2Loader.dll` が見つからない、`Environment` / `Controller` の生成に失敗した、などの場合は、`StartCDPModeWebView2` は **VBA エラーで停止**します（`False` を返すのではありません）。エラーで止めたくない場合は、呼び出し側で `On Error` を使ってください。
:::

::: tip 設定できるタイミングは2種類
- **起動前**（`StartCDPModeWebView2`より前）：`EnvironmentOptions`経由の設定（例: `Set_AllowSingleSignOnUsingOSPrimaryAccount`）。Environment生成時にしか読まれないため、あとから変更しても反映されません
- **遷移前**（`StartCDPModeWebView2`のあと・`navigate`より前）：`ICoreWebView2Settings`系のプロパティ（例: `DevToolsEnabled` / `ContextMenuEnabled`）。ページ単位の設定なので、次のページ遷移までに済ませておく必要があります
:::

`Set_AllowSingleSignOnUsingOSPrimaryAccount` の値によって、同じ`https://account.microsoft.com/`への遷移結果が変わります。`False`（シングルサインオン無効）ならMicrosoftアカウントの紹介ページが、`True`（有効）ならWindowsに現在サインイン中のMicrosoftアカウントの設定ページへ自動的に遷移します。実行前後で切り替えて挙動の違いを確かめてみてください。

`ThisWebView2` / `ThisCDPContext` は、[UserForm への埋め込み](/userform/vba-only)や[reattach](/guides/reattach)など、以降のページ・デモで繰り返し出てくる基本の呼び出し方です。フォーム経由でWebView2固有の設定（`ThisWebView2`）とCDP操作（`ThisCDPContext`）の両方に、同じ`With`ブロックからアクセスできます。

::: tip ExcelでもAccessでも同じコードで動きます
Accessのフォームは、デザイン時にFrameコントロールを静的に配置する方式に対応していません。そのため、同梱の`WebView2Form`は、フォーム起動時にWebView2の貼り付け先となるFrameを動的に生成しています（`Me.Controls.Add "Forms.Frame.1", ...`）。また、貼り付け先を省略した場合のウィンドウハンドルも、Excel（`Application.Hwnd`）かAccess（`Application.hWndAccessApp`）かを自動で判別します。
:::

## `BrowserCapabilities` を渡して起動する

`WebView2Form.StartCDPModeWebView2` は、起動のたびに設定シートの値を読み直します。設定シートとは別の設定（[`SetPreferences`](/api/cdp/BrowserCapabilities) など）で起動したいときは、`BrowserCapabilities` を受け取る `InitWebView2` を使います（`StartCDPModeWebView2` も、内部でこれを呼んでいます）。

```vb
Public Function InitWebView2(caps As BrowserCapabilities) As CDPBrowser
```

| 引数 | 意味 |
| --- | --- |
| `caps` | 起動時のオプションをまとめた [`BrowserCapabilities`](/api/cdp/BrowserCapabilities)。使い切りで、最後に `Nothing` になります |

**戻り値:** 起動した WebView2 の `CDPBrowser`。タブは `ThisCDPContext` で受け取れます。

```vb
Dim caps As New BrowserCapabilities
caps.Set_UserDataDirName = "MyUser"
caps.SetPreferences_PresetWebDriver

With WebView2Form
    .InitWebView2 caps
    .ThisCDPContext.navigate "https://example.com"
    .show
End With
```

- `Set_StartURL` は使いません（最初のページへ遷移すると、効かなくなる WebView2 の設定があるためです）。起動したら `ThisCDPContext.navigate` で遷移してください
- `EnvironmentOptions`（後述）の設定は、`InitWebView2` を呼ぶ前に済ませてください
- UserForm の表示（`.show`）はしません。呼び出し側で表示してください

## 自前のUserFormに組み込む場合

`CDPCoreViaWebView2` のオブジェクトを [`BrowserCapabilities.SetWebView2Mode`](/api/cdp/BrowserCapabilities) に渡すと、Pipe / Port と同じく `CDPContext.OpenBrowserAndConnectTab`（または `CDPBrowser.OpenBrowser`）で WebView2 を起動できます。自作の UserForm にも組み込めます。

| プロパティ | 意味 |
| --- | --- |
| `SetWebView2Mode` | 起動に使う `CDPCoreViaWebView2` のオブジェクト。設定すると、Pipe / Port より優先して WebView2 で起動します |
| `SetWebView2_AttachHwnd` | WebView2 を貼り付けるウィンドウハンドル。`0` 以下（既定）なら、Excel／Access 自身のハンドル（`Application.Hwnd` / `hWndAccessApp`） |

WebView2 のユーザーデータフォルダ名は `Set_UserDataDirName` で指定します。ドライブ付きの絶対パス（例: `C:\Data\MyProfile`）を渡すと、そのパスがユーザーデータの保存先になります。WebView2 自体が無いなど、初期化に失敗した場合は VBA エラーで停止します。

```vb
' Frame自体はhWndを公開していないため、`[_GethWnd]`（MSFormsの内部プロパティ）で取得します
Private wv2 As CDPCoreViaWebView2
Private t As CDPContext

Private Sub UserForm_Initialize()
    Set wv2 = New CDPCoreViaWebView2

    Dim caps As New BrowserCapabilities
    caps.Set_UserDataDirName = "MyUser"
    Set caps.SetWebView2Mode = wv2
    caps.SetWebView2_AttachHwnd = Me.WebView2Frame.[_GethWnd]

    Set t = New CDPContext
    t.OpenBrowserAndConnectTab caps
    t.navigate "https://example.com"
End Sub
```

::: tip 注意
- WebView2 は、[`reattach`](/guides/reattach) の制御経路にはありません。起動したときの `CDPContext` / `CDPBrowser` を、UserForm の中で持ち続けて使ってください
- `CDPCoreViaWebView2.OpenWebView2AndConnectCDP(caps) As String` を直接呼ぶと、WebView2 の起動と接続だけを行います（戻り値は初期 URL）。`CDPContext` / `CDPBrowser` として使うには、上の方法で起動してください
- `CDPBrowser.newTab`（`Target.createTarget`）自体はWebView2モードでも使えますが、WebView2は1インスタンス=1ページのため、新規タブはUserForm内には埋め込まれず**独立した新規ウィンドウ**として開きます。タブ（ウィンドウ）をまたいだCDPコマンドのやり取りは`CallDevToolsProtocolMethodForSession`が担うため、複数の`CDPContext`を並行操作すること自体は可能です（詳細は[設計思想について](/webview2/design)）
:::

## 表示・イベント購読

| メンバー | 役割 |
| --- | --- |
| `Resize(Width, Height, Optional Top, Optional Left)` | WebView2の表示サイズ・位置を変更 |
| `Visible`（Let） | 表示/非表示の切り替え |
| `DevToolsEnabled`（Let） | 右クリックの「検証」等、開発者ツールの有効/無効 |
| `ContextMenuEnabled`（Let） | 右クリックメニューの有効/無効 |
| `SubscribeCdpEvent(EventName) As Boolean` | 指定したCDPイベント名を個別に購読開始 |
| `UnsubscribeCdpEvent(EventName) As Boolean` | 指定したCDPイベント名の購読を解除 |
| `UnsubscribeAllCdpEvents() As Long` | 購読中の全イベントを一括解除（解除件数を返す） |
| `SubscribeCdpEventCount`（Get） | 購読中のイベント数 |
| `isAvailability`（Get） | WebView2（`ICoreWebView2`）が生きているか |
| `ResCountCDP`（Get） | これまでに WebView2 から届いた CDP メッセージ（コマンドの結果とイベント）の数 |

```vb
' Page.loadEventFired を購読してから遷移する例
wv2.SubscribeCdpEvent "Page.loadEventFired"
t.navigate "https://example.com"
' ... TakeEvents ループ等で受信 ...
wv2.UnsubscribeAllCdpEvents
```

::: warning WebSocket/Pipeとの違い
Pipe / WebSocket は「ドメインを`enable`すれば、そのドメインの全イベントが自動で流れてくる」モデルですが、WebView2は`GetDevToolsProtocolEventReceiver`の仕様上、**イベント名ごとの個別購読**が必要です。一括購読の概念はWebView2側に無いため未対応です（一括解除のみ`UnsubscribeAllCdpEvents`として提供）。`Page.enable`だけしても`Page.javascriptDialogOpening`等は一切届かず、後続の受信待ちループが無限待機になるので注意してください。
:::

::: tip 接続時に必須イベントを自動購読
接続成功時、`Target.detachedFromTarget`等のタブ生存確認、`Runtime.executionContext*`、`Page.frameStartedLoading`/`domContentEventFired`/`loadEventFired`（[`WaitEvents`](/guides/navigation)による読み込み待機に必要）を、ライブラリが内部で自動購読します。`Page.javascriptDialogOpening`等、この一覧に無いイベントは、`SubscribeCdpEvent`で自分で購読してください。`UnsubscribeAllCdpEvents`を呼ぶと、この自動購読分も含めて全て解除される点に注意してください（後述）。
:::

## リアルタイムモード（実験的な機能）

```vb
Property Let RealTimeMode(Flag As Boolean)
```

通常（`False`、既定）は、WebView2 のコールバックで届いた CDP メッセージを、いったん内部のバッファーに溜め、`TakeEvents` を呼んだときに `RaiseEvent` します。`True` にすると、コールバックの中で、そのまま `CDPBrowser` / `CDPContext`（や、`WithEvents` で受けている UserForm など）へ `RaiseEvent` します。

UserForm を開いている間や、マクロが動いていない間は、Excel 側のメッセージループがコールバックを呼びます。そのため、`DoEvents` や `TakeEvents` を書かなくても、CDP のイベントをきっかけにした処理ができます。マクロの実行中は、これまでどおり `DoEvents`（`TakeEvents`、`CDPHelpers.Sleep` など）のときにだけ届きます。

同梱の `WebView2Form` には、このモードを切り替えるチェックボックスがあります（切り替えるときに、溜まっている分を破棄します）。拡張機能まわりは対象外です。

::: danger 積極的にはサポートしていない機能です
定期的に受信したいだけなら、[VBA-SafeTimer](https://github.com/cristianbuse/VBA-SafeTimer) などで `TakeEvents` を呼ぶ方法を勧めます。使う場合は、次の点に気をつけてください。

- イベントの処理は、WebView2 のコールバックの中で動きます。WebView2 は、処理が戻るまで次のコールバックを届けません。そのため、イベントの処理の中で `ExecuteCDP` などの結果を待つと、待っている結果が届かず、タイムアウトまで固まります。処理は短くし、コマンドは `ExecuteCDPAsync` で投げるだけ、フラグを立てるだけ、などにとどめてください。同期の処理をしたいときは、イベントの処理の中でワンショットのタイマー（VBA-SafeTimer など）を仕掛けてすぐに戻り、タイマー側で処理します
- イベントの処理で起きたエラーは、呼び出し元のマクロの `On Error` まで戻らず、`StopApiError` も効きません。COM の境界で、未処理のエラーのダイアログになります。イベントの処理の中で、必ず `On Error` で捕まえてください。Esc／Ctrl+Break による中断（エラー 18）も同じです
- イベントの処理の中にブレークポイントを置いたり、ステップ実行したりしないでください。イベントが続けて届いている最中にブレークすると、Excel がクラッシュすることがあります
- バッファーを通らないため、`SetLimitTakeEvents`・`SetLimitReceive`・`UnprocessedCDP`・`TakeEvents` の戻り値は意味を持ちません。`TakeEvents(destruction:=True)` も、受信している間に届いた分を捨てるだけになります
- どこかの `DoEvents` の途中で別のイベントの処理が割り込むため、処理が入れ子になったり、順番が前後したりすることがあります。「処理中」のフラグで再入を防ぐときは、入れ子に備えて `Boolean` ではなく回数（カウンター）で持ってください
- 切り替える前に、溜まっている未処理分を `TakeEvents(destruction:=True)` などで片付けてください。残っていると、切り替えたあとに届いた分より後から処理され、順番が前後します
:::

同梱デモ: `Demo_WebView2.RunTestAlertDemo` — `Demo_CDP.TestAlert`のWebView2移植版で、`alert` / 空`alert` / `prompt`の3種類のJavaScriptダイアログを実際に発生させ、`SubscribeCdpEvent "Page.javascriptDialogOpening"`で捕まえて自動応答する一連の流れを、`SubscribeCdpEvent`を呼ぶ場合と呼ばない場合を比較しながら確認できます。

::: warning デバッグ中のクラッシュに注意
- **安全**: `.navigate`等の同期メソッドが完了し、普通のVBAコード行でブレーク／ステップ実行が静止している状態。この状態のままコールバックを後で受け取っても、通常はクラッシュしません
- **危険**: 同期メソッドの**呼び出し中そのもの**でブレークする、または静止ブレイク中に購読中のCDPイベントや保留中のコマンド完了通知が実際に届くと、機械語サンク経由でVBAへ再入しようとしてクラッシュする可能性があります
- **最も危険**: 上記いずれの状態でも、VBEで**リセット処理**を行うのはほぼ確実にクラッシュします

どうしてもリセットが必要な場合は、まず安全な静止状態まで処理を進め、イミディエイトウィンドウから`UnsubscribeAllCdpEvents`を実行して購読を解除してから行ってください。ただし、これは前述の自動購読分（`WaitEvents`用のイベント等）も道連れで解除するため、デバッグ後は再接続するか、必要なイベントを再購読してください。
:::

## 拡張機能のインストール

CDPの`Extensions`ドメイン（`Extensions.loadUnpacked`等）は、**WebView2経路だけ`Method not available`で弾かれます**。そのため、拡張機能まわりだけはCDPを介さない専用APIを使います。

![実際に拡張機能をインストールし、UserForm内のWebView2上で動作している様子](/img/拡張機能がWebView2で動作してる様子.png)

*▲ `AddBrowserExtension` でインストールした拡張機能（画像は「Shadowban Scanner」）が、UserForm に埋め込んだ WebView2 上で実際にポップアップを開いて動作している様子*

```vb
Public Function AddBrowserExtension(extensionFolderPath As String) As String   ' 戻り値: インストールした拡張機能のID(失敗時は空文字)
Public Function GetBrowserExtensionIds() As Collection                         ' 各要素はDictionary(キー:"ID"/"Name"/"IsEnabled")
Public Function RemoveBrowserExtension(extensionId As String) As Boolean
```

```vb
With WebView2Form
    '1. 接続前に、拡張機能を有効化しておく(★必須)
    .ThisWebView2.EnvironmentOptions.Set_AreBrowserExtensionsEnabled = True

    '2. WebView2を起動
    .StartCDPModeWebView2
    .show vbModeless

    '3. インストール
    Dim InstallID As String
    InstallID = .ThisWebView2.AddBrowserExtension("C:\path\to\unpacked-extension")
    If LenB(InstallID) = 0 Then MsgBox "拡張機能のインストールに失敗しました": Exit Sub

    '4. 一覧確認
    Dim ext As Variant
    For Each ext In .ThisWebView2.GetBrowserExtensionIds
        Debug.Print ext("ID"), ext("Name"), ext("IsEnabled")
    Next

    '5. アンインストール
    .ThisWebView2.RemoveBrowserExtension InstallID
End With
```

同梱デモ: `Demo_WebView2.UseExtensionsViaWebView2API`

::: warning 必ず接続前に有効化する
`AreBrowserExtensionsEnabled` は Environment 生成時にしか読まれない設定です。起動（`StartCDPModeWebView2` / `InitWebView2` など）の**あとに** `Set_AreBrowserExtensionsEnabled = True` にしても反映されません。次節の`EnvironmentOptions`と合わせて、**接続前に**設定してください。未設定のままインストールを試みると`ERROR_NOT_SUPPORTED`で失敗します。
:::

## 使う WebView2 ランタイムの指定

設定シートの「ブラウザexeパス」（`BrowserCapabilities.Set_CustomChromiumPath`）に値があると、WebView2 では、その値を `CreateCoreWebView2EnvironmentWithOptions` の [`browserExecutableFolder`](https://learn.microsoft.com/ja-jp/microsoft-edge/webview2/reference/win32/webview2-idl#createcorewebview2environmentwithoptions) に渡します。空欄なら、これまでどおり、PC に入っている Evergreen の WebView2 ランタイムを使います。

通常のブラウザと違い、WebView2 で書くのは exe のパスではなく、WebView2 ランタイム（`msedgewebview2.exe`）が入った**フォルダ**です。たとえば、固定バージョン（Fixed Version）のランタイムを展開したフォルダを指定します。

`WebView2Form.StartCDPModeWebView2` は起動のたびにシートの値を読み直すので、シートのセルに書いてください。前述の `InitWebView2` や「自前のUserFormに組み込む場合」の形で起動するときは、渡す `BrowserCapabilities` に設定できます。

```vb
Dim caps As New BrowserCapabilities
caps.Set_CustomChromiumPath = "C:\WebView2Runtime\Microsoft.WebView2.FixedVersionRuntime.131.0.2903.112.x64"
WebView2Form.InitWebView2 caps
```

::: tip 通常のブラウザと同じセルを使います
同じ「ブラウザexeパス」のセルを、通常のブラウザでは exe のフルパス、WebView2 ではフォルダとして読みます。WebView2 と通常のブラウザを切り替えて使うときは、セルの値に気をつけてください。
:::

## 起動前オプションの設定（`EnvironmentOptions`）

`ICoreWebView2EnvironmentOptions`（`WebView2Loader`がネイティブに提供するはずのオプション）を、VBA側でエミュレーションしたクラスです。`CDPCoreViaWebView2.EnvironmentOptions` から取得し、**`ConnectCDP`を呼ぶ前に**チェーン的に設定します。

```vb
Public Property Get EnvironmentOptions() As WebView2EnvOptions
```

| プロパティ（すべてLet） | 意味 |
| --- | --- |
| `Set_AdditionalBrowserArguments` | ブラウザプロセス起動時の追加コマンドライン引数 |
| `Set_Language` | UI言語 |
| `Set_TargetCompatibleBrowserVersion` | 対象ブラウザバージョン（既定値あり。空文字にすると起動失敗） |
| `Set_AllowSingleSignOnUsingOSPrimaryAccount` | Windowsサインイン中のアカウントでのシングルサインオン可否 |
| `Set_ExclusiveUserDataFolderAccess` | ユーザーデータフォルダの排他アクセス |
| `Set_IsCustomCrashReportingEnabled` | カスタムクラッシュレポートの有効化 |
| `Set_EnableTrackingPrevention` | トラッキング防止の有効化 |
| `Set_AreBrowserExtensionsEnabled` | 拡張機能の使用可否（既定`False`） |
| `Set_ChannelSearchKind` | 探索するEdgeチャンネルの優先順位（`WV2ChannelSearchKind`） |
| `Set_ReleaseChannels` | 探索対象チャンネルのビットマスク（`WV2ReleaseChannels`） |
| `Set_ScrollBarStyle` | スクロールバーの見た目（`WV2ScrollBarStyle`） |

```vb
With WebView2Form.ThisWebView2.EnvironmentOptions
    .Set_AllowSingleSignOnUsingOSPrimaryAccount = False
    .Set_AreBrowserExtensionsEnabled = True
End With
```

同梱デモ: `Demo_WebView2.RunEnvironmentOptionsDemo`

## ホストオブジェクトの公開

VBA のクラスのオブジェクトを、ページの JavaScript から `chrome.webview.hostObjects.{名前}` で呼べるようにします（WebView2 の `AddHostObjectToScript`）。JS 側で呼ぶと、処理が VBA 側のメソッドに渡されます。VBA 側でポーリングする必要はなく、UserForm を開いたままにしておけば、ページ上の操作から VBA のメソッドが呼ばれます。

```vb
Public Function AddHostObjectToScript(CallName As String, Obj As Object) As Boolean
Public Function RemoveHostObjectFromScript(ByVal DelName As String) As Boolean
Public Function RemoveAllHostObjectFromScript() As Long   ' 戻り値: 解除した件数
```

| 引数 | 意味 |
| --- | --- |
| `CallName` / `DelName` | `chrome.webview.hostObjects.{名前}` の `{名前}` の部分 |
| `Obj` | 公開するクラスのオブジェクト。Public メソッドを、JS からそのままの名前で呼べます |

```vb
' クラスモジュール「VbaApi」
Public Function Hello(ByVal name As String) As String
    Hello = "Hello, " & name & " from VBA"
End Function
```

```vb
Dim api As New VbaApi
WebView2Form.ThisWebView2.AddHostObjectToScript "vba", api
```

```js
// ページ側。既定では Promise が返ります
const msg = await chrome.webview.hostObjects.vba.Hello("Excel");
```

JS 側の呼び方（同期で呼ぶ `hostObjects.sync` など）は、Microsoft の [AddHostObjectToScript](https://learn.microsoft.com/ja-jp/microsoft-edge/webview2/reference/win32/icorewebview2#addhostobjecttoscript) を参照してください。公開したオブジェクトは、`DisconnectCDP` のときにまとめて解除されます。

::: warning メソッドの処理は軽くする
公開したメソッドは、VBA と同じスレッドで動きます。VBA のメソッドが終わるまで、WebView2 は止まったままです。Excel も WebView2 の UI も STA（シングルスレッド）で動くためで、避けられません。重い処理は入れないでください。
:::

## 共有バッファ（`WebView2SharedBuffer`）

VBA とページの JavaScript で、同じメモリ領域を読み書きします（WebView2 の `ICoreWebView2SharedBuffer`）。ページ内で作った大きなデータを、ディスクを経由せずに VBA へ渡したいときに使います。

CDP だけでも VBA へデータを渡せますが、それぞれ弱点があります。

| 方法 | 弱点 |
| --- | --- |
| `Runtime.addBinding` で受け取る | 大きなデータには向かない。軽いデータ向け |
| `blob:` の URL をダウンロードし、`Browser.downloadProgress` で待つ | 大きなデータも渡せるが、一度ディスクに保存する必要がある |

```vb
' CDPCoreViaWebView2
Public Function CreateSharedBuffer(sizeBytes As LongLong) As WebView2SharedBuffer   ' 失敗時は Nothing
```

| `WebView2SharedBuffer` のメンバー | 意味 |
| --- | --- |
| `PostToScript(Optional access, Optional additionalDataAsJson) As Boolean` | 共有バッファをページの JS へ渡す。`access` は `SharedBuffer_ReadOnly` / `SharedBuffer_ReadWrite`（既定）。`additionalDataAsJson` は、JS 側の `e.additionalData` になる JSON 文字列 |
| `Position`（Get/Let） | 読み書きの現在位置（先頭からのバイト数） |
| `WriteBytes(Data() As Byte) As Boolean` | 現在位置から書き込む。書いた分だけ `Position` が進む。はみ出す場合は何も書かずに `False` |
| `ReadBytes(Optional NumBytes As Long) As Byte()` | 現在位置から読み出す。省略すると末尾まで。読んだ分だけ `Position` が進む |
| `get_Size`（Get） | 確保したバイト数 |
| `get_Buffer`（Get） | 共有メモリの先頭アドレス |
| `get_FileMappingHandle()` | 共有メモリのファイルマッピングオブジェクトのハンドル |

`Position` / `WriteBytes` / `ReadBytes` は、`ADODB.Stream` に似せた使い方です。中身は共有メモリ上の `IStream` で、コピーは WebView2 側のネイティブ処理が行います。

```vb
Dim wv2 As CDPCoreViaWebView2
Set wv2 = WebView2Form.ThisWebView2

Dim sb As WebView2SharedBuffer
Set sb = wv2.CreateSharedBuffer(1024)
If sb Is Nothing Then MsgBox "共有バッファを作れませんでした": Exit Sub

'1. 受け取る側のリスナーを、先にページへ登録しておく
t.jsEval "chrome.webview.addEventListener('sharedbufferreceived', e => { window.__buf = new Uint8Array(e.getBuffer()); });"

'2. 共有バッファをページへ渡す
sb.PostToScript SharedBuffer_ReadWrite

'3. ページ側で書き込む
t.jsEval "window.__buf.set(new TextEncoder().encode('hello'), 0); 'done'"

'4. VBA 側で読み出す
sb.Position = 0
Dim bytes() As Byte
bytes = sb.ReadBytes(5)
Debug.Print StrConv(bytes, vbUnicode)   ' hello
```

::: warning 注意
- 使えるのは、トップレベルのページ（UserForm に表示しているページ）だけです
- `PostToScript` の時点でページ側にリスナーが無いと、共有バッファは届きません
- 確保したサイズは、あとから変えられません
- 上限は 2,147,418,112 バイト（2GB − 64KB）です。これを 1 バイトでも超えると、`CreateSharedBuffer` は `Nothing` を返します
  - Microsoft の説明では「2GB 未満」です。ただし Chromium は、共有メモリのサイズを 64KB（Windows の割り当ての粒度）単位に切り上げてから、2^31 − 1 以下かを確かめています。そのため、2^31 − 1 を指定しても、切り上げると 2^31 になって失敗します（[platform_shared_memory_region_win.cc](https://chromium.googlesource.com/chromium/src/+/565c30fae47aba4a1e7d9bd986ae9fe2a5ac7445/base/memory/platform_shared_memory_region_win.cc#291)）
  - Windows の割り当ての粒度が 64KB になった経緯は、Raymond Chen の [Why is address space allocation granularity 64KB?](https://devblogs.microsoft.com/oldnewthing/20031008-00/?p=42223)（The Old New Thing、2003年10月8日）で説明されています
- `ReadBytes` は VBA の Byte 配列に丸ごとコピーします。数百 MB 以上を一度に読むとメモリを圧迫するので、`NumBytes` で区切って読んでください
- このクラスは、JS 側の「書き込み終わり」の合図を持っていません。非同期で受け取るなら、`Runtime.addBinding` と `Runtime.bindingCalled` などで合図を送ってください。上の例のように、同期の `jsEval` で書き込みを済ませてから読む方法でも構いません
- WebView2 Runtime が古く、`ICoreWebView2Environment12` が無い場合、`CreateSharedBuffer` は `Nothing` を返します
:::

## その他のインターフェースのプロパティ

拡張機能対応のために`ICoreWebView2` / `ICoreWebView2Controller` / `ICoreWebView2Environment` / `ICoreWebView2Settings` / `ICoreWebView2Profile`のvtableを組み上げたので、ついでにコールバック・イベントを伴わない**スカラー値のプロパティ**は一通り公開しています。用途別に代表例を挙げます（全量はソースコードのコメント、または`Demo_WebView2`内の`Run○○FamilyDemo`各プロシージャを参照）。

| 系統 | 例 | 用途 |
| --- | --- | --- |
| `ICoreWebView2Controller` | `ZoomFactor`（Let）/ `RasterizationScale`（Let）/ `SetBoundsAndZoomFactor` / `MoveFocus` / `SetDefaultBackgroundColor` | 表示倍率・DPI・フォーカス・背景色 |
| `ICoreWebView2` | `IsMuted`（Let）/ `IsDocumentPlayingAudio`（Get）/ `StatusBarText`（Get）/ `FaviconUri`（Get）/ `Source`（Get）/ `DocumentTitle`（Get）/ `CanGoBack`（Get）/ `CanGoForward`（Get）/ `BrowserProcessId`（Get）/ `IsSuspended`（Get）/ `ContainsFullScreenElement`（Get）/ `IsDefaultDownloadDialogOpen`（Get）/ `frameID`（Get） | 音声ミュート、再生中判定、ステータスバー、favicon、現在のURL/タイトル、履歴の有無、プロセスID、サスペンド状態等 |
| `ICoreWebView2Environment` | `userDataFolder`（Get）/ `FailureReportFolderPath`（Get） | 実際に使われているフォルダパスの確認 |
| `ICoreWebView2Settings` | `ScriptEnabled` / `WebMessageEnabled` / `UserAgentOverride` / `GeneralAutofillEnabled`（いずれもLet） | JS実行・WebMessage・UA偽装・オートフィルの可否 |
| `ICoreWebView2Profile` | `ProfileName`（Get）/ `IsInPrivateModeEnabled`（Get）/ `DefaultDownloadFolderPath`（Let）/ `PreferredTrackingPreventionLevel`（Let） | プロファイル情報、ダウンロード先、トラッキング防止レベル |

::: info あえて実装していないもの
「あくまでもCDP制御主体のツール」という線引きのため、次の3種類は対象外です。
- 完了コールバックが必要なメソッド（`ExecuteScriptAsync`等）
- WebView2ネイティブのイベント（`NavigationCompleted`等）— CDPの`Page.*`イベントで代替してください
- 他のインターフェースへネストして依存するもの

ただし、VBA とページのやり取りに使う「ホストオブジェクトの公開」と「共有バッファ」（どちらも上の節）は、CDP だけでは扱いにくいため例外として実装しています（共有バッファは、別インターフェースの `ICoreWebView2SharedBuffer` を使います）。
:::

## 関連

- [設計思想について](/webview2/design) — 機械語サンク・vtable、移植元へのクレジット
- [Excel単独で「真のWebView2」を完全制御する](/userform/vba-only) — UserForm埋め込みの詳しい解説
- [再接続 (reattach)](/guides/reattach)
- デモ: `Demo_WebView2.WebView2OnExcelUserForm`
