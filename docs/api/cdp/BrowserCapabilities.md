---
description: ブラウザ起動時のオプションを1つにまとめる設定保持専用クラス BrowserCapabilities。既定値はワークシートから読み込み、Set_○○ で上書きします。
---

# BrowserCapabilities

ブラウザを起動するときの**オプション設定を1つにまとめた、設定保持専用のクラス**です。`OpenBrowser` / `OpenBrowserAndConnectTab` といった「起動系メソッド」の引数に渡します。

起動時のオプションは、通信経路（Pipe / Port / WebView2）、ブラウザの種類（Edge / Chrome × 安定版 / Beta / Dev / Canary）、プロファイル、起動引数、BiDi の設定……と増え続けるため、メソッドの引数で受けるのをやめ、1つのオブジェクトに集約しています。

- 各設定の**既定値は、ワークシート「ブラウザ起動設定」から読み込まれます**（`Class_Initialize`）
- 既定値を変えたい項目だけ、`Set_○○` プロパティで上書きします
- 起動に使ったあとは破棄される **使い切り（ワンショット）** です（後述の「使い切り（ワンショット）の仕様」を参照）

::: tip ヘルパーを使う場合は意識不要です
`ShSetting01_StartBrowser.StartCDPModeContext` などの[起動ヘルパー](/getting-started)は、内部でこのクラスを生成して起動しています。ヘルパーの引数（`StartURL` / `SwitchUser` など）で足りる場合は、このクラスを直接触る必要はありません。
:::

## 使い方

### ワークシートの設定のまま起動する

```vb
Dim t As CDPContext
Set t = New CDPContext
t.OpenBrowserAndConnectTab BrowserCapabilities
```

`BrowserCapabilities` は、そのまま使える**既定インスタンス**です（`New` 不要）。

### 初期 URL を渡して起動する

```vb
BrowserCapabilities.Set_StartURL = "https://example.com"

Dim t As CDPContext
Set t = New CDPContext
t.OpenBrowserAndConnectTab BrowserCapabilities
```

### 一部の設定だけ上書きして起動する

```vb
With BrowserCapabilities
    .Set_UseBrowserPreset = 7                 ' Chrome Canary
    .Set_UserDataDirName = "MyProfile"        ' 別プロファイル
    .Set_AdditionalBrowserArguments = "--disable-popup-blocking"
End With

Dim b As CDPBrowser
Set b = New CDPBrowser
b.OpenBrowser BrowserCapabilities
```

### 自前のインスタンスを使う

既定インスタンスではなく、自分で用意したインスタンスを渡すこともできます。

```vb
Dim caps As BrowserCapabilities
Set caps = New BrowserCapabilities
caps.Set_UseWebSocket = True              ' この起動だけ Port 経由

Dim t As CDPContext
Set t = New CDPContext
t.OpenBrowserAndConnectTab caps
```

### 渡す先のメソッド

| クラス | メソッド | 内容 |
| --- | --- | --- |
| [`CDPContext`](./CDPContext) | `OpenBrowserAndConnectTab(caps)` | ブラウザ起動と、初回タブへの接続まで |
| [`CDPBrowser`](./CDPBrowser) | `OpenBrowser(caps) As String` | ブラウザ起動と接続まで（戻り値は初期 URL） |
| [`WebDriverBiDiContext`](/api/bidi/WebDriverBiDiContext) | `OpenBrowserAndConnectTab(caps)` | BiDi での起動と、初回タブへの接続まで |
| [`WebDriverBiDiMode`](/api/bidi/WebDriverBiDiMode) | `OpenBrowser(caps) As String` | BiDi での起動と接続まで（戻り値は初期 URL） |
| `CDPCoreViaWebSocket` | `AutoConnectDevToolsActivePort(caps) As Boolean` | 起動中のブラウザの `DevToolsActivePort` へ接続（`Set_UserDataDirName` で対象を指定）。[WebSocket モード](/websocket/capabilities) |
| `WebView2Form` | `InitWebView2(caps) As CDPBrowser` | 同梱の UserForm に WebView2 を貼り付けて起動し、タブへの接続まで。[WebView2 モード](/webview2/capabilities) |
| `CDPCoreViaWebView2` | `OpenWebView2AndConnectCDP(caps) As String` | WebView2 の起動と接続だけ（戻り値は初期 URL）。通常は、後述の `SetWebView2Mode` を使って `CDPContext` / `CDPBrowser` から起動します |

Context 側（`OpenBrowserAndConnectTab`）は、起動直後に確実にスクリプトを実行できるよう、いったん起動スプラッシュ画面を経由してから `Set_StartURL` へ遷移します（[ページ遷移](/guides/navigation)）。この動作は自動で、設定項目はありません。

## 使い切り（ワンショット）の仕様

起動処理の最後に、このオブジェクトは**自動で破棄されます**。渡した変数だけでなく、既定インスタンス（裸の `BrowserCapabilities`）も破棄されるため、次に `BrowserCapabilities` を使うと、**新しいインスタンスとして再生成され、ワークシートの値を読み直します**。つまり、ある起動で上書きした設定が、次の起動へ引き継がれることはありません。

```vb
BrowserCapabilities.Set_StartURL = "https://example.com"
t1.OpenBrowserAndConnectTab BrowserCapabilities    ' ここで破棄される

t2.OpenBrowserAndConnectTab BrowserCapabilities    ' 初期状態（シートの設定）から始まる。StartURL は空
```

## 設定項目（`Set○○`）

すべて書き込み専用の `Property Let`（`SetPreferences`・`SetWebView2Mode`・`SetBiDi_SessionCapabilitiesRequest` は `Property Set`）です。既定値は、ワークシート「ブラウザ起動設定」の対応する項目から読み込まれます。

同名の `Property Get` は `Friend`（ツールの中だけで使う、非公開のメンバー）です。ユーザーコードから設定値を読み出すことはできません。

### ブラウザ起動

| プロパティ | 型 | 既定値の取得元 | 意味 |
| --- | --- | --- | --- |
| `Set_CustomChromiumPath` | `String` | ブラウザexeパス | ブラウザ exe のフルパス（ポータブル版など）。空なら `Set_UseBrowserPreset` に従って自動判定。WebView2 では、WebView2 ランタイムのフォルダとして使います（[WebView2モードでできること](/webview2/capabilities)） |
| `Set_UseBrowserPreset` | `Long` | ブラウザタイプ | 使用するブラウザの種類（後述の「`Set_UseBrowserPreset` の値」を参照） |
| `Set_UserDataDirName` | `String` | ユーザーデータフォルダ名 | `--user-data-dir` に付けるフォルダ名。ドライブ付きの絶対パスも指定可能。**接続情報を記録する識別名称**としても使われます |
| `Set_AdditionalBrowserArguments` | `String` | 追加の起動引数 | 追加の起動引数。BiDi で起動するときは、後ろに `--disable-background-timer-throttling` が自動で付きます（後述） |
| `Set_UseWebSocket` | `Boolean` | WebSocketモード | `True` で Port（`--remote-debugging-port`）、`False` で Pipe（`--remote-debugging-pipe`） |
| `Set_StartWindowMode` | `WinState` | 表示ウィンドウモード | 起動時のウィンドウ表示状態（[`WinState`](./CDPContext#winstate)） |
| `Set_StartURL` | `String` | （既定は空） | 起動直後に開く URL |

### `Preferences` ファイル

起動の前に、ユーザーデータフォルダのプロファイル（通常は `Default`）にある `Preferences`（ブラウザの設定が入った JSON ファイル）を書き換えます。Pipe・Port（WebSocket）・WebView2 のどれで起動しても適用されます（WebView2 では、ユーザーデータフォルダの中の `EBWebView` を対象にします）。

| メンバー | 種類 | 意味 |
| --- | --- | --- |
| `SetPreferences` | `Property Set`（`Dictionary`） | `Preferences` に反映したい設定を、JSON と同じ入れ子の `Dictionary` で渡す。既定は未設定（何も変えない） |
| `SetPreferences_PresetWebDriver` | `Sub` | ChromeDriver が使う既定の設定（[`preferences.txt`](https://source.chromium.org/chromium/chromium/src/+/main:chrome/test/chromedriver/chrome/preferences.txt)）を、`SetPreferences` に入れる |

渡した設定は、今の `Preferences` に**深くマージ**します。入れ子の `Dictionary` どうしは中まで入って、渡したキーだけを書き換えます。ほかの設定は残ります。配列（`Collection` など）は、配列ごと置き換えます。`Preferences` がまだ無い（そのユーザーデータで初めて起動する）ときは、フォルダを作り、渡した設定だけの `Preferences` を作ります。

```vb
' Dictionary で組み立てる（「翻訳しますか？」のポップアップを出さない例）
Dim translate As New Dictionary: translate.Add "enabled", False
Dim pref As New Dictionary: pref.Add "translate", translate
Set BrowserCapabilities.SetPreferences = pref

' JSON の文字列から作ってもよい
'Set BrowserCapabilities.SetPreferences = WebJsonConverter.Parse("{""translate"": {""enabled"": false}}").value

' ChromeDriver と同じ既定の設定にする
'BrowserCapabilities.SetPreferences_PresetWebDriver

BrowserCapabilities.Set_StartURL = "https://example.com"
Dim t As New CDPContext
t.OpenBrowserAndConnectTab BrowserCapabilities
```

同梱デモ: `Demo_CDP.runIFrame`（`SetPreferences` の2通りの書き方。翻訳のポップアップを出す例）、`Demo_CDP.SimpleShadowRootTest`（`SetPreferences_PresetWebDriver`）

::: warning 起動ヘルパーでは反映されません
`StartCDPModeContext` などの起動ヘルパーは、起動のたびに `BrowserCapabilities` を作り直します（後述）。`SetPreferences` を使うときは、上の例のように `OpenBrowserAndConnectTab`（または `OpenBrowser`）へ直接渡してください。WebView2 なら `WebView2Form.InitWebView2` に渡せます。
:::

あわせて、前回のブラウザが異常終了していた（`profile.exit_type` が `Crashed`）ときは、正常終了の扱いに書き換え、「ページを復元しますか？」の案内も出ないようにします。こちらは設定項目がなく、`Preferences` があるときは常に行います。

### WebView2

[WebView2](/webview2/capabilities) を起動するときに使います。`SetWebView2Mode` を設定すると、Pipe／Port より優先して、WebView2 で起動します。

| プロパティ | 型 | 既定値 | 意味 |
| --- | --- | --- | --- |
| `SetWebView2Mode` | `CDPCoreViaWebView2`（`Property Set`） | 未設定 | 起動に使う WebView2 のオブジェクト。設定すると、`CDPContext.OpenBrowserAndConnectTab` / `CDPBrowser.OpenBrowser` が WebView2 を起動します |
| `SetWebView2_AttachHwnd` | `LongPtr` | `0` | WebView2 を貼り付けるウィンドウハンドル。`0` 以下なら、Excel／Access 自身のウィンドウ |

```vb
Dim wv2 As New CDPCoreViaWebView2
Dim caps As New BrowserCapabilities
Set caps.SetWebView2Mode = wv2
caps.SetWebView2_AttachHwnd = Me.WebView2Frame.[_GethWnd]   ' UserForm の Frame に貼り付ける

Dim t As New CDPContext
t.OpenBrowserAndConnectTab caps
```

WebView2 では、`Set_StartURL` は使いません（最初のページへ遷移すると、効かなくなる WebView2 の設定があるためです）。`Set_CustomChromiumPath` は WebView2 ランタイムのフォルダとして、`Set_AdditionalBrowserArguments` は WebView2 の追加の起動引数として使います。同梱の `WebView2Form` を使う場合は、[`WebView2Form.InitWebView2`](/webview2/capabilities) がこの2つのプロパティを設定します。

### WebDriver BiDi

BiDi（[`WebDriverBiDiContext`](/api/bidi/WebDriverBiDiContext) / [`WebDriverBiDiMode`](/api/bidi/WebDriverBiDiMode)）で起動するときだけ使われます。

::: info BiDi で起動するときに自動で付く起動引数
BiDi で起動するときは、`Set_AdditionalBrowserArguments` の後ろに `--disable-background-timer-throttling` を自動で付けます。BiDi-CDP Mapper（`mapperTab.js`）は非表示のタブの中で動くので、裏のタブとしてタイマーを間引かれると、BiDi の処理が遅くなるためです。ChromeDriver も、BiDi のセッションではこの引数を付けてブラウザを起動しています（[Chromium のコミット](https://chromium.googlesource.com/chromium/src/+/f6f5874c8ec33cf232b4fd7aa921fd3ed0e0e7a5)）。
:::

| プロパティ | 型 | 既定値の取得元 | 意味 |
| --- | --- | --- | --- |
| `SetBiDi_ViewTab_BiDiCDPMapper` | `Boolean` | シートのデバッグ設定 | BiDi-CDP Mapper のコンソールタブを表示するか |
| `SetBiDi_ViewDebugLogForBiDiCDPMapper` | `Boolean` | シートのデバッグ設定 | Mapper 内部のデバッグログを記録するか |
| `SetBiDi_SessionCapabilitiesRequest` | `Dictionary` | （既定は未設定） | `session.new` に渡す `capabilities`。使い方は [はじめに](/getting-started#sessioncapabilitiesrequest-とは) |

```vb
Dim caps As New Dictionary
' ... capabilities を組み立て ...

Set BrowserCapabilities.SetBiDi_SessionCapabilitiesRequest = caps

Dim t As WebDriverBiDiContext
Set t = New WebDriverBiDiContext
t.OpenBrowserAndConnectTab BrowserCapabilities
```

### その他

| プロパティ | 型 | 既定値の取得元 | 意味 |
| --- | --- | --- | --- |
| `Set_EnableUserAgentOverride` | `Boolean` | シートのデバッグ設定 | ブラウザ本来の `User-Agent` の末尾に、このツールのサインを追記するか（[はじめに](/getting-started)） |

### `Set_UseBrowserPreset` の値

| 値 | ブラウザ |
| --- | --- |
| `-1` | プリセット未使用（`Set_CustomChromiumPath` を使う場合） |
| `0` / `1` / `2` / `3` | Edge の安定版 / Beta / Dev / Canary |
| `4` / `5` / `6` / `7` | Chrome の安定版 / Beta / Dev / Canary |

::: tip 内部用のメンバー
`ClsSet_○○` / `ClsGet_○○` で始まるメンバー（`ClsSet_SplashScreenMode`、`ClsGet_CDPCore` など）は、クラス内部の都合による動的な設定用の `Friend` メンバーで、ユーザーコードからは使いません。
:::

## 起動ヘルパーとの関係

`ShSetting01_StartBrowser` の4つの起動ヘルパー（`StartCDPModeContext` / `StartCDPMode` / `StartBiDiModeContext` / `StartBiDiMode`）は、内部で次のように `BrowserCapabilities` を使っています。

- `SwitchUser` を指定した場合：新しい `BrowserCapabilities` を生成し、その `Set_UserDataDirName` に `SwitchUser` を設定します
- `SwitchUser` を省略した場合：既定インスタンスを一度破棄して再取得し、ユーザーデータフォルダ名はシートの値を使います
- `StartURL` は、常に `Set_StartURL` へ設定されます（事前に `BrowserCapabilities.Set_StartURL` を設定していても、ヘルパー経由の起動では上書きされます）
- BiDi 版の `sessionCapabilitiesRequest` は、`SetBiDi_SessionCapabilitiesRequest` へ設定されます

## 関連

- [`ReattachOptions`](./ReattachOptions) — 再接続用のオプションオブジェクト
- [`CDPContext`](./CDPContext) / [`CDPBrowser`](./CDPBrowser)
- [`WebDriverBiDiContext`](/api/bidi/WebDriverBiDiContext) / [`WebDriverBiDiMode`](/api/bidi/WebDriverBiDiMode)
- [はじめに](/getting-started)
