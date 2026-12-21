VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CDPCoreViaWebView2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'***************************************************************************************************
'   WebView2(ICoreWebView2)経由での、Chrome DevTools Protocolのやり取りに特化した専用Classです。
'   `CDPCoreViaWebSocket.cls`と同じ「`CDPCore.cls`にRaiseEventで繋ぎ込む」拡張パターンに則った、
'   3つ目のtransportです。
'
'   移植/実装対象は、WebView2 SDKの以下CDP系3メソッド+拡張機能系+データやり取り系のみです(このプロジェクトはCDPフォーマットしか
'   扱わないため、これ以外のWebView2機能[ナビゲーション制御・DOM操作等]は一切実装しません):
'     ・CallDevToolsProtocolMethodAsync           → ICoreWebView2::CallDevToolsProtocolMethod
'     ・CallDevToolsProtocolMethodForSessionAsync → ICoreWebView2_11::CallDevToolsProtocolMethodForSession
'     ・GetDevToolsProtocolEventReceiver          → ICoreWebView2::GetDevToolsProtocolEventReceiver
'
'   ★CDPCoreViaWebSocket.clsとの本質的な違い★
'     WebSocket版は「バイト列のフラグメントを`RaiseEvent WebSocketReceive`で都度流す」設計ですが、
'     WebView2はCOMコールバック経由で「既にUTF-16デコード済み・欠けのない完成JSON文字列」を
'     1件ずつ届けてくるため、このClassは`RaiseEvent CDPMessageReceived(RawJson As String)`という
'     文字列1件そのままの、より単純な形のイベントを発火します。
'
'   ★既知の制約(`remote-debugging-pipe/port`との違い)★
'     ・`remote-debugging`経由は「ドメインをenableすれば以後そのドメインの全イベントが自動で流れる」
'       モデルですが、WebView2の`GetDevToolsProtocolEventReceiver`は「イベント名ごとに個別登録」
'       が必要なモデルです。この違いを隠さず、`SubscribeCdpEvent`/`UnsubscribeCdpEvent`という
'       明示的なAPIとして公開しています。一括購読はWebView2側に概念自体が無いため未対応。
'       ※一括解除のみ`UnsubscribeAllCdpEvents`として提供。
'     ・`GetDevToolsProtocolEventReceiver`はトップレベルの`ICoreWebView2`に対して1回購読するだけで、
'       `Target.setAutoAttach`等でアタッチされた子セッション(タブ/iframe/worker等)からの同名イベントも
'       同じコールバックに届きます。どのセッション由来かは`ICoreWebView2DevToolsProtocolEventReceived
'       EventArgs2::get_SessionId`で判別し(`OnCdpEventReceived`/`TryGetEventSessionId`)、有効な
'       `sessionId`があれば再構成後のJsonへ含めるため、`CDPCore.BrowserReceivedDataCheck`は
'       Pipe/WebSocket版と同様に`CDPContextEvent`(タブ向け)/`CDPBrowserEvent`(ブラウザ向け)を
'       正しく振り分けます。
'     ・拡張機能系(https://chromedevtools.github.io/devtools-protocol/tot/Extensions/)のみ
'       `CallDevToolsProtocolMethod/ForSession`経由では`Method not available.`エラーとなり機能しません。
'       `SessionID`を空欄/vbnullstringにしても効果はありませんでした。
'       恐らく内部では`Page`単位(/json/list)としての実行となっているためと推測してます。また、この拡張機能は、
'       初代WebView2にはなく、後付けによる`WebView2EnvOptions`での有効化も必要であるため、CDP経由での動作は今後も出来ないでしょう...
'       これにより、WebView2でも拡張機能が動作するようにCDP系以外のインターフェースも大量に定義/用意することになりましたﾋﾟｴﾝ
'     ・WebDriverBiDiモードは、利用できません。稼働に必要な`Target.exposeDevToolsProtocol`は、`CallDevToolsProtocolMethod(ForSessionAsync)`経由では、`Not allowed`エラーとなり機能しません。
'
'   ★既知の落とし穴(継承不可避、WebView2-For-Excel-VBAプロジェクトの知見+実機検証より)★
'     ・VBEの`Stop`やブレイクポイントで「静止している」状態(=ネイティブ呼び出しが完了して
'       戻ってきた後の、普通のVBAコード行で止まっている状態)自体は安全。この状態のまま
'       ブラウザ側からのコールバックを後で受け取っても、通常はクラッシュしない
'     ・ただし、以下の2パターンは危険:
'       (1) `.navigate`等、既定で「結果が来るまで内部でDoEventsループを回して待つ」同期系
'           メソッドの呼び出し中(=その行そのもの)にブレークすると、ネイティブ呼び出しの
'           真っ最中にVBEのデバッガが割り込む形になり、クラッシュする可能性がある
'       (2) 静止ブレイク中でも、ページ操作やJS遷移等をきっかけに、常時購読中のCDPイベント
'           (`InitSubscribeCdpEvent`参照)や保留中のコマンド完了通知が実際に飛んでくると、
'           生の機械語サンク経由でVBAへ再入しようとしてクラッシュしうる
'     ・上記(1)(2)いずれの状態でも、VBEで**リセット処理**を行うのはほぼ確実にクラッシュする
'       (サンク領域やハンドラオブジェクトを解放し、ブラウザ側が保持中の生ポインタが無効化される)
'     ・`OnCdpMethodCompleted`/`OnCdpEventReceived`の中から`ExecuteCDP`のような同期待ちの
'       メソッドを呼ばないこと(再入デッドロックの原因になる)
'       なお、このツールの場合は、COMスレッドによるCDPからのレスポンスをバッファーに格納後に即抜けし、
'       再入デッドロックを防ぐ工夫をしてるため、利用者側は意識不要です
'***************************************************************************************************
Option Explicit



#If Win64 Then
    ' OK
#Else
    #Error "このクラスは64ビットVBA(x64)が必要です"
#End If



'***************************************************************************************************
'                                   ■■■ 各種定数 ■■■
'***************************************************************************************************
Private Const ThisClassName         As String = "CDPCoreViaWebView2"    'ログのトレース用

'* `HiddenPdfToolbarItems`用。`COREWEBVIEW2_PDF_TOOLBAR_ITEMS`のビットマスク値をEnum化したもの。
'  `Or`で組み合わせて指定する(例: `PDF_Save Or PDF_PrintItem`)。VBEはEnum型引数に対して、
'  `Or `と打った直後に同じEnumの候補一覧を再表示してくれるため、複数選択がしやすい
Public Enum WV2PdfToolbarItems
    PDF_Save = &H1
    PDF_PrintItem = &H2
    PDF_SaveAs = &H4
    PDF_ZoomIn = &H8
    PDF_ZoomOut = &H10
    PDF_Rotate = &H20
    PDF_FitPage = &H40
    PDF_PageLayout = &H80
    PDF_Bookmarks = &H100
    PDF_PageSelector = &H200
    PDF_Search = &H400
    PDF_FullScreen = &H800
    PDF_MoreSettings = &H1000
End Enum

'* `BoundsMode`用(`COREWEBVIEW2_BOUNDS_MODE`)
Public Enum WV2BoundsMode
    BoundsMode_UseRawPixels = 0             ' 既定
    BoundsMode_UseRasterizationScale = 1
End Enum

'* `MoveFocus`用(`COREWEBVIEW2_MOVE_FOCUS_REASON`)
Public Enum WV2MoveFocusReason
    MoveFocus_Programmatic = 0
    MoveFocus_Next = 1
    MoveFocus_Previous = 2
End Enum

'* `PreferredColorScheme`用(`COREWEBVIEW2_PREFERRED_COLOR_SCHEME`)
Public Enum WV2PreferredColorScheme
    ColorScheme_Auto = 0             ' 既定
    ColorScheme_Light = 1
    ColorScheme_Dark = 2
End Enum

'* `PreferredTrackingPreventionLevel`用(`COREWEBVIEW2_TRACKING_PREVENTION_LEVEL`)
Public Enum WV2TrackingPreventionLevel
    TrackingPrevention_None = 0
    TrackingPrevention_Basic = 1
    TrackingPrevention_Balanced = 2  ' 既定
    TrackingPrevention_Strict = 3
End Enum

'* `SetVirtualHostNameToFolderMapping`用(`COREWEBVIEW2_HOST_RESOURCE_ACCESS_KIND`)
Public Enum WV2HostResourceAccessKind
    HostAccess_Deny = 0
    HostAccess_Allow = 1
    HostAccess_DenyCors = 2
End Enum

'* `ShowPrintUI`用(`COREWEBVIEW2_PRINT_DIALOG_KIND`)
Public Enum WV2PrintDialogKind
    PrintDialog_Browser = 0          ' 既定。ブラウザ内蔵の印刷プレビュー
    PrintDialog_System = 1           ' OSの印刷ダイアログ
End Enum

'* `MemoryUsageTargetLevel`用(`COREWEBVIEW2_MEMORY_USAGE_TARGET_LEVEL`)
Public Enum WV2MemoryUsageTargetLevel
    MemoryUsage_Normal = 0           ' 既定
    MemoryUsage_Low = 1
End Enum

'* `DefaultDownloadDialogCornerAlignment`用(`COREWEBVIEW2_DEFAULT_DOWNLOAD_DIALOG_CORNER_ALIGNMENT`)
Public Enum WV2DownloadDialogCornerAlignment
    DownloadDialog_TopLeft = 0
    DownloadDialog_TopRight = 1      ' 既定
    DownloadDialog_BottomLeft = 2
    DownloadDialog_BottomRight = 3
End Enum



'***************************************************************************************************
'                                   ■■■ イベント定義 ■■■
'***************************************************************************************************
'* 完成した1件のCDP-Json文字列(コマンド結果 or 非同期イベント)を、そのまま発信します
Public Event readWebView2CDP(RawJson As String, PassThroughMode As Boolean)



'***************************************************************************************************
'                                   ■■■ 各種クラス変数 ■■■
'***************************************************************************************************
'WebView2の各種ポインターや設定プロパティとなるメインディッシュ
Private m_Host          As WebView2Host
Private ForCDPPointer   As LongPtr

' Environment作成オプション(`ICoreWebView2EnvironmentOptions`系)。`m_Host`の生死とは独立に
' こちらで直接保持するため、`ConnectCDP`実行前(=`m_Host`がまだ存在しない間)から自由に設定できる。
' Environment生成時にしか読まれない値のため、必ず`ConnectCDP`を呼ぶ**前**に設定すること
Private m_envOptions As WebView2EnvOptions

' Trueにしておくと、`DisconnectCDP`実行時にこのプロファイルを削除対象としてマークする
' (使い切り[ワンショット]プロファイル用。`WebView2Host.Delete`自体は非公開のまま、このフラグ
' 経由でのみ発動させる)
Private m_deleteProfileOnDisconnect As Boolean

' AddHostObjectToScript時の管理
Private m_hostObjects As Dictionary 'Key: JS公開名 / Value: 公開中のオブジェクト

' ログ識別ID
Private m_LogID As String

' バッファー管理を経由しないモード ※実験段階機能
Private PassThroughMode As Boolean

'===========================================CDP関連の管理===========================================
'---------------------------------------------------------------------------------------------------
' [ SECTION ] CDPイベント購読の管理(イベント名 → レシーバーポインタ/トークン)
'---------------------------------------------------------------------------------------------------
Private m_subReceiver As Dictionary
Private m_subToken    As Dictionary

'---------------------------------------------------------------------------------------------------
' [ SECTION ] CDPメッセージ破棄/解析管理
'---------------------------------------------------------------------------------------------------
Private m_ResCountCDP       As Long     'CDP関連での受信回数(コマンド結果とイベントは区別しない)
Private m_RaiseEventInvalid As Boolean  'RaiseEvent処理をするかしないか
'===================================================================================================



'***************************************************************************************************
'                                ■■■ check用プロパティ ■■■
'***************************************************************************************************
'* 機能　　：WebView2(ICoreWebView2)が生きてるか確認します
'***************************************************************************************************
Property Get isAvailability() As Boolean
    If m_Host Is Nothing Then isAvailability = False Else isAvailability = m_Host.IsReady
End Property

'***************************************************************************************************
'* 機能　　：購読中のイベント数を取得します
'***************************************************************************************************
Property Get SubscribeCdpEventCount() As Long
    SubscribeCdpEventCount = m_subToken.Count
End Property

'***************************************************************************************************
'* 機能　　：購読中のイベント内容を一次元配列で取得します
'***************************************************************************************************
Property Get SubscribeCdpEventDetails()
    SubscribeCdpEventDetails = m_subToken.keys
End Property

'***************************************************************************************************
'* 機能　　：現時点でのCDPレスポンス数を取得します
'***************************************************************************************************
Property Get ResCountCDP() As Long
    ResCountCDP = m_ResCountCDP
End Property



'***************************************************************************************************
'                                   ■■■ 接続と切断 ■■■
'***************************************************************************************************
'* 機能　　：`WebView2`方式としてCDP制御できる準備を行います(Environment/Controller/Viewの生成)
'---------------------------------------------------------------------------------------------------
'* 返り値　：起動時の初期URL
'* 引数　　：caps           ブラウザ起動時のオプション設定オブジェクト
'---------------------------------------------------------------------------------------------------
'* 注意事項：・既存の接続がある場合は、切断されます
'            ・`caps`は、必要な設定を取り出した直後に、`Nothing`にします(ワンショット)
'            ・WebView2自体がない場合は、失敗します
'            ・WebView2の仕様上、初期URL遷移設定はしません
'***************************************************************************************************
Public Function OpenWebView2AndConnectCDP(caps As BrowserCapabilities) As String
    Const FromProcedureName As String = ThisClassName & ".OpenWebView2AndConnectCDP"


    '1. 既にオブジェクトを持ってる場合は切断後、再開
    If Not (m_Host Is Nothing) Then DisconnectCDP

    '2. 専用のホストオブジェクトを新規作成し、起動へ移る
    Set m_Host = New WebView2Host

    '2-1. Environmentオプション(設定されていれば、ネイティブ側のfakeオブジェクトを構築)
    '     ★重要★ 実際に使う場合(=`m_envOptions`が既に生成済み)のみ構築する。未使用なら
    '     ネイティブfakeオブジェクトを一切構築せず、従来通り`environmentOptions=nullptr`の
    '     まま接続する(無駄な構築コストを避けるため)
    Dim pEnvOptions As LongPtr
    If Not (m_envOptions Is Nothing) Then pEnvOptions = m_envOptions.BuildNativePointer()

    With m_Host
        '2-2. 必要な情報を渡す
        .Init caps

        '2-3. セッションを閉じる(保険用)
        .cleanUpSessions

        '2-4. `Preferences`ファイル設定
        .cleanUpPreferences

        '2-5. 起動！
        ForCDPPointer = .RunWebView2(pEnvOptions)
    End With

    '2-6. Environmentオプションのネイティブリソースは、ここで(成功/失敗問わず)解放してよい
    '     (`RunWebView2`内の完了待ちで、WebView2Loaderは既に読み終えている)
    DisposeEnvOptions

    '3. 正常に起動出来たか？
    If ForCDPPointer = 0 Then
        '3-1. 破棄前に、エラー情報を取る
        Dim ErrorMes    As String: ErrorMes = m_Host.LastErrorMessage
        Dim ErrorCode   As Long: ErrorCode = m_Host.LastError

        '3-2. 後始末
        Set m_Host = Nothing

        '3-3. エラー表示
        printMsg ERROR_, "WebView2 initialization failed. ErrorCode: " & ErrorCode & " - " & ErrorMes, FromProcedureName, doRaiseError:=True

        Exit Function
    End If

    '4. 必須のイベント購読を行う
    InitSubscribeCdpEvent

    '5. 接続ポインター情報を記録
    serialize caps.Set_UserDataDirName

    '6. 設定が済んだので、破棄
    '※デフォルトインスタンスも破棄しないと、正常な参照カウントダウンができないので、合わせて行う
    Set caps = Nothing
    Set BrowserCapabilities = Nothing

    '7. 初期URLを返却
    OpenWebView2AndConnectCDP = CDPHelpers.EmptyPageName
End Function

'***************************************************************************************************
'* 機能　　：接続を切断し、各種ハンドル/購読を解放します
'***************************************************************************************************
Friend Sub DisconnectCDP()
    '1. 残っている購読を全解除
    UnsubscribeAllCdpEvents
    RemoveAllHostObjectFromScript

    '2. ホスト(Environment/Controller/View)を解放
    If Not (m_Host Is Nothing) Then
        '2-1. 使い切り[ワンショット]運用が指定されていれば、解放(`CLOSE_`)の前にプロファイルを
        '     削除対象としてマークする(`CLOSE_`後だとProfileポインタが解放済みで呼べないため)
        If m_deleteProfileOnDisconnect Then m_Host.Delete

        m_Host.CLOSE_
        Set m_Host = Nothing
    End If

    '3. Environmentオプションが未使用のまま残っていれば、保険として解放
    '   (通常は`ConnectCDP`内で既に解放済みだが、一度も`ConnectCDP`を呼ばずに
    '   切断/破棄された場合への保険)
    DisposeEnvOptions
End Sub

'***************************************************************************************************
'* 機能　　：Environmentオプションのネイティブリソースを、設定済みなら解放します
'***************************************************************************************************
Private Sub DisposeEnvOptions()
    If Not (m_envOptions Is Nothing) Then
        m_envOptions.CLOSE_
        Set m_envOptions = Nothing
    End If
End Sub



'***************************************************************************************************
'                            ■■■ 設定情報読み書き処理 ■■■
'***************************************************************************************************
'* 機能　　：WebView2関連の接続情報をExcelテーブルに残します
'---------------------------------------------------------------------------------------------------
'* 引数　　：UserName       利用者識別名称
'---------------------------------------------------------------------------------------------------
'* 注意事項：WebView2は、ExcelのUserformとの生存とリンクしてるため、わざわざリアタッチ用の情報は残さない方針です
'***************************************************************************************************
Private Sub serialize(UserName As String)
    Const FromProcedureName As String = ThisClassName & ".serialize"


    '------------------ WebView2情報の記録 ------------------
    '※プロセスIDのみ記録する
    Dim tmp As New Dictionary
    tmp.Add "hStdOutRd", 0
    tmp.Add "hStderrOutRd", 0
    tmp.Add "hStdInWr", 0
    tmp.Add "hCDPOutRd", 0
    tmp.Add "hCDPInWr", 0
    tmp.Add "hProcess", 0
    tmp.Add "dwProcessId", m_Host.BrowserProcessId

    'Excelテーブルに、ハンドル情報を記録する
    Set ShSetting01_StartBrowser.TableBrowserHandle(UserName, FromProcedureName) = tmp
End Sub

'***************************************************************************************************
'* 機能　　：CDP関連を`RaiseEvent`せずに破棄するかを設定します
'***************************************************************************************************
Friend Property Let destructionCDP(destruction As Boolean)
    m_RaiseEventInvalid = destruction
End Property

'***************************************************************************************************
'* 機能　　：`CDPCore.cls`内のバッファー管理を経由せずに即座に`CDPBrowser/CDPContext`へ`RaiseEvent`させます
'---------------------------------------------------------------------------------------------------
'* 詳細説明：・通常(False)は、WebView2のコールバックで届いたCDPメッセージを一旦`strBuffer`へ溜め、
'            　`CDPCore.TakeEvents`を呼んだ時に`RaiseEvent`します
'            ・Trueにすると、コールバックの中でそのまま`CDPCore.BrowserReceivedDataCheck`を呼び、
'            　`CDPBrowser/CDPContext`や、`WithEvents`で受けている`UserForm`等へ即座に`RaiseEvent`します
'            ・`UserForm`が開いてる間やマクロが休んでいる間は、Excel側のメッセージループがコールバックを
'            　呼ぶため、`DoEvents`や`TakeEvents`を書かなくても、CDPイベントをきっかけにした処理ができます
'            ・マクロ実行中は、これまで通り`DoEvents`(`TakeEvents`、`CDPHelpers.Sleep`等)の時にだけ届きます
'            ・既定はFalse。実験段階の機能です
'* 注意事項：・積極的にはサポートしません。定期的に受信したいだけであれば、[VBA-SafeTimer](https://github.com/cristianbuse/VBA-SafeTimer)等で
'            　`TakeEvents`を呼ぶ方法を推奨します
'            ・イベント処理は、WebView2のコールバックの中で動きます。WebView2は、イベント処理が
'            　returnするまで次のコールバックを届けません。そのため、イベント処理の中で`ExecuteCDP`等の
'            　結果待ち(`DoEvents`ループ)をすると、待っている結果が届かず、タイムアウトまで固まります
'            　→イベント処理は短く済ませ、コマンドは`ExecuteCDPAsync`で投げるだけにする、フラグを
'            　　立てるだけにする等に留めてください
'            　→イベントをきっかけに同期処理をしたい場合は、イベント処理の中でVBA-SafeTimer等の
'            　　ワンショットタイマーを仕掛けて即returnし、タイマー側(コールバックの外)で処理してください
'            ・イベント処理で起きたエラーは、呼び出し元のマクロの`On Error`まで戻らず、`StopApiError`も
'            　効きません。COMの境界で未処理エラーのダイアログになります。イベント処理側で必ず`On Error`で
'            　捕まえてください。Esc/Ctrl+Breakによる中断(エラー18)も、イベント処理中に起きると同様です
'            ・イベント処理の中にブレークポイントを置いたり、ステップ実行したりしないでください。
'            　イベントが続けて届いている最中にブレークすると、Excelがクラッシュすることがあります
'            ・バッファーを経由しないため、`SetLimitTakeEvents`、`SetLimitReceive`、`UnprocessedCDP`、
'            　`TakeEvents`の戻り値は意味を持ちません。破棄モードも、`TakeEvents(destruction:=True)`が
'            　受信している間に届いた分を捨てるだけになります
'            ・どこかの`DoEvents`の途中で別のイベント処理が割り込むため、イベント処理が入れ子になったり、
'            　処理の順番が前後したりすることがあります。「処理中」フラグで再入を防ぐ場合は、入れ子に
'            　備えて`Boolean`ではなく回数(カウンター)で持ってください
'            ・切り替える前に、溜まっている未処理分を`TakeEvents(destruction:=True)`等で片付けてください。
'            　残っていると、切り替え後に届いた分より後から処理され、順番が前後します
'***************************************************************************************************
Property Let RealTimeMode(Flag As Boolean)
    PassThroughMode = Flag
End Property



'***************************************************************************************************
'                               ■■■ CDPコマンド送信関連 ■■■
'***************************************************************************************************
'* 機能　　：WebView2経由で、ブラウザへCDPコマンドを送信します
'---------------------------------------------------------------------------------------------------
'* 引数　　：commandID          コマンドID
'            methodName         フォーマットにおけるメソッドのフルネーム。{domain}.{method} 例：Runtime.Evaluate
'            parametersAsJson   対応するメソッドのパラメータを含むJSONフォーマットDictionary
'            SessionID          タブへの命令の場合は指定します。省略すると、トップページのデフォルトターゲットのセッションとして扱われます。
'* 返り値  ：実行結果コード(0で成功。`CDPCore.LastErrorWriteFile`相当として扱われます)
'---------------------------------------------------------------------------------------------------
'* 詳細説明：・`sessionId`の有無で、`CallDevToolsProtocolMethod`(スロット36)と
'              `CallDevToolsProtocolMethodForSession`(スロット99、ICoreWebView2_11経由)を
'              切り分けます。完了は`OnCdpMethodCompleted`で非同期に受け取り、`id`を付け直した
'              CDP形式のJson文字列として`RaiseEvent CDPMessageReceived`します。
'            ・CDP主体ツールのため、`WebView2Host.cls`を経由しないファストパス設計実行として組んでます
'***************************************************************************************************
Friend Function SendCommandCDP(commandID As Long, methodName As String, parametersAsJson As Dictionary, sessionID As String) As Long
    Const FromProcedureName As String = ThisClassName & ".SendCommandCDP"


    '1. `CallDevToolsProtocolMethod`/`CallDevToolsProtocolMethodForSession`に渡す`parametersAsJson`を文字列化しておく
    Dim parametersAsJsonStr As String
    If parametersAsJson Is Nothing Then
        parametersAsJsonStr = "{}"
    Else
        parametersAsJsonStr = WebJsonConverter.serialize(parametersAsJson)
    End If

    '2. `commandID`をCOMコールバックメモリ領域の補助情報として登録して、来たるべき結果の紐づけを行う
    Dim h As WebView2CallbackHandler
    Set h = WebView2Thunks.AcquireHandlerFor(HK_CdpMethodCompleted, Me)
    If h Is Nothing Then
        printMsg ERROR_, "Failed to acquire the handler.", FromProcedureName

        SendCommandCDP = &H8000FFFF   ' E_UNEXPECTED
        Exit Function
    End If
    h.callbackId = commandID
    printMsg Debug_, "Registered with callback ID: " & commandID & ".", FromProcedureName

    '3. `SessionID`の有無に応じて使うコマンド実行CDP関数を決める
    Dim pVTableObj As LongPtr
    pVTableObj = h.Slot + WebView2Thunks.VTABLE_OBJ_OFFSET
    Dim hr As Long
    If StrPtr(sessionID) Then
        '`SessionID`がある場合は、`CallDevToolsProtocolMethodForSession`で送る
        printMsg Debug_, "ICoreWebView2_11::CallDevToolsProtocolMethodForSession - sessionId:=" & sessionID & " , method:=" & methodName & " , parametersAsJson:=" & parametersAsJsonStr, FromProcedureName

        '3-1. `CallDevToolsProtocolMethodForSession`で、`SessionID`付きで実行
        'ICoreWebView2_11::CallDevToolsProtocolMethodForSession(vtableスロット99)
        'https://learn.microsoft.com/en-us/dotnet/api/microsoft.web.webview2.core.corewebview2.calldevtoolsprotocolmethodforsessionasync
        hr = WebView2Thunks.dcf(ForCDPPointer, 99, "View11.CallDevToolsProtocolMethodForSession", _
                                    StrPtr(sessionID), StrPtr(methodName), StrPtr(parametersAsJsonStr), pVTableObj)
    Else
        '`SessionID`がない場合は、`CallDevToolsProtocolMethod`で送る
        printMsg Debug_, "ICoreWebView2::CallDevToolsProtocolMethod - method:=" & methodName & " , parametersAsJson:=" & parametersAsJsonStr, FromProcedureName

        '3-1. 初代WebView2で既にあるため、そのまま実行へ
        'ICoreWebView2::CallDevToolsProtocolMethod(vtableスロット36)
        'https://learn.microsoft.com/ja-jp/dotnet/api/microsoft.web.webview2.core.corewebview2.calldevtoolsprotocolmethodasync
        hr = WebView2Thunks.dcf(ForCDPPointer, 36, "View.CallDevToolsProtocolMethod", _
                                    StrPtr(methodName), StrPtr(parametersAsJsonStr), pVTableObj)
    End If

    '4. WebView2側がAddRef済みなので、こちらのローカル参照は捨てる
    Set h = Nothing

    '5. 結果コードを返却
    SendCommandCDP = hr
End Function



'***************************************************************************************************
'                               ■■■ CDP受信関連 ■■■
'***************************************************************************************************
'* 機能　　：`CallDevToolsProtocolMethod(ForSession)`の完了通知を受け取り、CDP形式のJsonに
'            組み立てて発信します
'---------------------------------------------------------------------------------------------------
'* 詳細説明：いわゆる、コマンド結果を受け取るところです。`SendCommandCDP`で、`commandID`を`callbackId`に登録したのと一致するのが来ます
'* 注意事項：`WebView2CallbackHandler.Handler_Invoke`から動的束縛で呼ばれるため、Public必須
'***************************************************************************************************
Public Sub OnCdpMethodCompleted(ByVal callbackId As Long, ByVal ErrorCode As Long, ByVal resultJsonPtr As LongPtr)
    Const FromProcedureName As String = ThisClassName & ".OnCdpMethodCompleted"


    '1. 受信回数をカウント
    m_ResCountCDP = m_ResCountCDP + 1
    If m_ResCountCDP > CDPHelpers.LimitCommandID Then ResetResCountCDP  'オーバーフロー対策

    '2. 破棄の場合は、文字列復元せず抜ける
    If m_RaiseEventInvalid Then Exit Sub

    '3. 文字列ポインターから、CDPのコマンド応答結果Json文字列を取得
    Dim ResultJsonStr As String
    ResultJsonStr = WebView2Thunks.PtrToString(resultJsonPtr)

    '4. エラーコードに応じた分岐
    If currentLog.seeRawSendMsgDbg Then printMsg Debug_, "ICoreWebView2CallDevToolsProtocolMethodCompletedHandler - callbackId:=" & callbackId & " , errorCode:=" & ErrorCode & " , result:=" & ResultJsonStr, FromProcedureName
    Dim synthesized As String
    If ErrorCode = 0 Then
        '上手い具合に、`id`付きで復元させる
        If LenB(ResultJsonStr) = 0 Then ResultJsonStr = "null"
        synthesized = "{""id"":" & callbackId & ",""result"":" & ResultJsonStr & "}"
    Else
        'エラーログを出す
        printMsg ERROR_, "ICoreWebView2CallDevToolsProtocolMethodCompletedHandler - ErrorCode: " & ErrorCode & " - " & WinApiError.GetMessage(ErrorCode), FromProcedureName

        '上手い具合に、`id`付きで、返ったエラーもくっつけて、復元させる
        Dim ErrorNode As BiDiCDPJConv: Set ErrorNode = BiDiCDPJConv.Parse(ResultJsonStr).NodeKey("error")
        synthesized = "{""id"":" & callbackId & ",""error"":" & ErrorNode.Stringify & "}"
    End If

    '5. `CDPCore.cls`へ発信！
    RaiseEvent readWebView2CDP(synthesized, PassThroughMode)
End Sub

'***************************************************************************************************
'* 機能　　：`GetDevToolsProtocolEventReceived`の発火通知を受け取り、CDP形式のJsonに組み立てて
'            発信します
'---------------------------------------------------------------------------------------------------
'* 詳細説明：・いわゆる、CDPイベントを受け取るところです。
'            ・どのセッション由来かは`args`を`ICoreWebView2DevToolsProtocolEventReceivedEventArgs2`
'            　へQueryInterfaceし、`get_SessionId`で判別する(既定のトップレベルターゲット由来なら
'            　空文字が返る)。これにより`sessionId`を含めて再構成し、`CDPCore.
'            　BrowserReceivedDataCheck`が`CDPContextEvent`(タブ向け)/`CDPBrowserEvent`
'            　(ブラウザ向け)を正しく振り分けられるようにする。
'            ・`GetDevToolsProtocolEventReceiver`はトップレベルの`ICoreWebView2`に対して1回購読する
'            　だけで、`Target.setAutoAttach`等でアタッチされた子セッション(iframe/worker等)からの
'            　同名イベントも同じコールバックに届く(公式サンプルコードで確認済みの仕様)。
'* 注意事項：`WebView2CallbackHandler.Handler_Invoke`から動的束縛で呼ばれるため、Public必須
'***************************************************************************************************
Public Sub OnCdpEventReceived(ByVal EventName As String, ByVal pArgs As LongPtr)
    '1. 受信回数をカウント
    m_ResCountCDP = m_ResCountCDP + 1
    If m_ResCountCDP > CDPHelpers.LimitCommandID Then ResetResCountCDP  'オーバーフロー対策

    '2. 破棄の場合は、文字列復元せず抜ける
    If m_RaiseEventInvalid Then Exit Sub

    '3. `pArgs`ポインターから、`param`部分のJson文字列を取り出す
    Dim paramJson As String
    paramJson = WebView2Thunks.GetStringProperty(pArgs, 3, "Args.get_ParameterObjectAsJson")
    If LenB(paramJson) = 0 Then paramJson = "{}"

    '4. `pArgs`ポインターに紐づく、`SessionID`を取り出す
    Dim sessionID As String
    sessionID = TryGetEventSessionId(pArgs)

    '5. `SessinID`有無に応じた分岐
    Dim synthesized As String
    If LenB(sessionID) = 0 Then
        'ブラウザ単位として組み立て
        synthesized = "{""method"":""" & EventName & """,""params"":" & paramJson & "}"
    Else
        '`SessionID`単位として組み立て
        synthesized = "{""method"":""" & EventName & """,""params"":" & paramJson & _
                      ",""sessionId"":""" & sessionID & """}"
    End If

    '6. `CDPCore.cls`へ発信！
    RaiseEvent readWebView2CDP(synthesized, PassThroughMode)
End Sub

'***************************************************************************************************
'* 機能　　：イベントargsを`…EventArgs2`へQueryInterfaceし、`get_SessionId`(vtableスロット4)で
'            セッションIDを取得します
'---------------------------------------------------------------------------------------------------
'* 返り値  ：セッションID(トップレベルの既定ターゲット由来、または未対応環境の場合は空文字)
'---------------------------------------------------------------------------------------------------
'* 詳細説明：iframeやWeb Worker、子画面などで発生したイベントかを識別するために使う
'***************************************************************************************************
Private Function TryGetEventSessionId(ByVal pArgs As LongPtr) As String
    '-----------------------------------------------------------------------------------------------
    ' 【ステップ1: バージョン2の身分証番号(IID)を用意する】
    '-----------------------------------------------------------------------------------------------
    ' 初代ArgsにはSessionIdが無い！後から増築された「Args2」の身分証番号(GUID)を定義
    Const IID_Args2 As String = "2dc4959d-1494-4393-95ba-bea4cb9ebd1b"   ' ICoreWebView2DevToolsProtocolEventReceivedEventArgs2

    ' 文字列のGUIDを、Windows APIが読める16バイトのGUID構造体に変換して iid 変数にセット
    Dim iid As WebView2Thunks.GUID
    WebView2Thunks.FillGUID iid, IID_Args2

    '-----------------------------------------------------------------------------------------------
    ' 【ステップ2: 親の遺産[0番] QueryInterface で「Args2」に着せ替える！】
    '-----------------------------------------------------------------------------------------------
    ' Vtable出席番号[0] ＝ 全てのCOM共通の「QueryInterface」！
    ' 「あなたArgs2の身分証持ってますか？持ってるならArgs2の姿(pArgs2)を見せて！」と交渉する
    Dim pArgs2 As LongPtr
    Dim hr As Long
    hr = WebView2Thunks.dcf(pArgs, 0, "Args.QueryInterface(Args2)", VarPtr(iid), VarPtr(pArgs2))

    ' 古いEdgeでArgs2に対応していない場合などは、無理せず空文字のまま安全に脱出(TryGetの精神)
    If hr <> 0 Or pArgs2 = 0 Then Exit Function

    '-----------------------------------------------------------------------------------------------
    ' 【ステップ3: Args2の出席番号[4番]から「SessionId」を引っこ抜く】
    '-----------------------------------------------------------------------------------------------
    ' Args2に変身成功！Vtable出席番号[4] ＝ get_SessionId を叩いて文字列(BSTR)を取り出す！
    ' (※0:QI, 1:AddRef, 2:Release, 3:ParameterObject, 4:SessionId)
    TryGetEventSessionId = WebView2Thunks.GetStringProperty(pArgs2, 4, "Args2.get_SessionId")

    '-----------------------------------------------------------------------------------------------
    ' 【ステップ4: ★超重要！ QueryInterfaceで増えた参照カウントを解放する】
    '-----------------------------------------------------------------------------------------------
    ' COMの鉄の掟: 「QueryInterfaceに成功したら、裏で参照カウントが+1されている」
    ' SessionIdを取り終わったら、変身させた pArgs2 はもう用済みなので、
    ' 必ず ComRelease(Vtable[2]) を呼んで参照カウントを-1して後片付けする！(メモリリーク防止)
    WebView2Thunks.ComRelease pArgs2
End Function



'***************************************************************************************************
'                               ■■■ CDPイベント購読 ■■■
'***************************************************************************************************
'* 機能　　：指定したCDPイベント名を、WebView2経由で購読します
'---------------------------------------------------------------------------------------------------
'* 返り値  ：購読成功可否(既に購読済みの場合も`True`)
'* 引数　　：eventName   購読するCDPイベント名(例："Page.loadEventFired")
'---------------------------------------------------------------------------------------------------
'* 注意事項：・CDP-over-WebSocketと異なり、ドメインをenableしただけでは自動購読されません。
'            　必要なイベント名ごとに、このメソッドを個別に呼び出してください。
'            ・購読中のCDPイベントがある状態でVBEの`Stop`/ブレイクポイントに静止しているだけなら
'              基本的に安全。ただし、その間にページ側の操作等で購読イベントが実際に発火すると
'              クラッシュしうる。まして、この状態で**リセット処理**をするのは非常に危険で、
'              ほぼ確実にクラッシュする
'              ※どうしてもリセット処理が必要な場合は､イミディエイトウィンドウで、
'              `UnsubscribeAllCdpEvents`により一旦解除したうえで、行ってください
'            ・このイベント購読は、各SessionIDごとに適用する必要はありません。`.newtab`で複製しても購読情報は継承されます
'***************************************************************************************************
Public Function SubscribeCdpEvent(ByVal EventName As String) As Boolean
    Const FromProcedureName As String = ThisClassName & ".SubscribeCdpEvent"


    '-----------------------------------------------------------------------------------------------
    ' 【ステップ1: 事前チェック】
    '-----------------------------------------------------------------------------------------------
    ' 1-1. すでに同じイベント(例: "Page.loadEventFired")を購読済みなら、二重登録せず成功扱いで抜ける
    If m_subReceiver.Exists(EventName) Then SubscribeCdpEvent = True: Exit Function

    '-----------------------------------------------------------------------------------------------
    ' 【ステップ2: イベント専用の「受話器(Receiver)」をもらいに行く】
    '-----------------------------------------------------------------------------------------------
    ' WebView2に「"Page.loadEventFired" 専用の窓口オブジェクトを作ってくれ！」と注文する
    ' Vtable出席番号[42]: ICoreWebView2::GetDevToolsProtocolEventReceiver
    Dim pReceiver As LongPtr
    Dim hr As Long
    hr = WebView2Thunks.dcf(ForCDPPointer, 42, "View.GetDevToolsProtocolEventReceiver", _
                               StrPtr(EventName), VarPtr(pReceiver))
    If hr <> 0 Or pReceiver = 0 Then
        printMsg ERROR_, "Failed to GetDevToolsProtocolEventReceiver.  hr=&H" & Hex(hr), FromProcedureName
        Exit Function
    End If

    '-----------------------------------------------------------------------------------------------
    ' 【ステップ3: ニセC++窓口(配達員)をプールから借りて準備する】
    '-----------------------------------------------------------------------------------------------
    ' 3-1. 共有スロットプールから空き部屋を1つ借りて、ニセの受付ブース(h)を作る
    Dim h As WebView2CallbackHandler
    Set h = WebView2Thunks.AcquireHandlerFor(HK_CdpEventReceived, Me)
    If h Is Nothing Then
        ' 失敗したらステップ2でもらった受話器(pReceiver)をお片付け(Release)して抜ける
        WebView2Thunks.ComRelease pReceiver
        Exit Function
    End If

    ' 3-2. ★超重要: イベント通知が届いた時に「何のイベントか」識別できるよう、
    '               ハンドラーのポケットにイベント名をメモしておく！
    h.EventName = EventName

    ' 3-3. C++に見せるための「お面(Vtableポインタ)」の先頭アドレスを計算
    Dim pVTableObj As LongPtr
    pVTableObj = h.Slot + WebView2Thunks.VTABLE_OBJ_OFFSET

    '-----------------------------------------------------------------------------------------------
    ' 【ステップ4: 受話器にニセ窓口をガッチャンコして登録する】
    '-----------------------------------------------------------------------------------------------
    ' 受話器の Vtable出席番号[3]: add_DevToolsProtocolEventReceived を叩く
    ' 登録に成功すると、あとで購読解除(解約)するときに使う「解約用チケット(token: 64bit整数)」がもらえる
    Dim token As LongLong
    hr = WebView2Thunks.dcf(pReceiver, 3, "Receiver.add_DevToolsProtocolEventReceived", _
                               pVTableObj, VarPtr(token))
    If hr <> 0 Then
        printMsg ERROR_, "Failed to add_DevToolsProtocolEventReceived.  hr=&H" & Hex(hr), FromProcedureName

        ' 失敗したら配達員と受話器を両方片付けて抜ける
        Set h = Nothing
        WebView2Thunks.ComRelease pReceiver
        Exit Function
    End If

    '-----------------------------------------------------------------------------------------------
    ' 【ステップ5: 送りっぱなし ＆ 解約用チケットの保管】
    '-----------------------------------------------------------------------------------------------
    ' 5-1. ★出前完了: WebView2(C++)側がハンドラーをAddRefしてキープしてくれたので、
    '                  VBA側の手元の変数は捨てて「送りっぱなし」にしてOK！
    Set h = Nothing

    ' 5-2. 将来「このイベントの購読をやめる(Unsubscribe)」ときのために、
    '      受話器のアドレス(pReceiver)と解約チケット(token)を辞書にメモしておく
    m_subReceiver.Add EventName, (pReceiver)
    m_subToken.Add EventName, (token)

    '6. 成功サインを返す
    SubscribeCdpEvent = True
End Function

'***************************************************************************************************
'* 機能　　：指定したCDPイベント名の購読を解除します
'***************************************************************************************************
Public Function UnsubscribeCdpEvent(EventName As String) As Boolean
    ' 1. 未購読なら即抜け
    If Not m_subReceiver.Exists(EventName) Then Exit Function

    ' 2. 対象購読イベントに紐づくレシーバーポインター/トークンを取り出す
    Dim pReceiver As LongPtr: pReceiver = m_subReceiver(EventName)
    Dim token As LongLong: token = m_subToken(EventName)

    ' 3. トークンを渡して、購読解除する
    WebView2Thunks.dcf pReceiver, 4, "Receiver.remove_DevToolsProtocolEventReceived", token

    ' 4. レシーバーポインターの参照をカット
    WebView2Thunks.ComRelease pReceiver

    ' 5. 必要な解放を終えたので、Dictionaryからも消しておく
    m_subReceiver.Remove EventName
    m_subToken.Remove EventName

    ' 6. 成功サインを返す
    UnsubscribeCdpEvent = True
End Function

'***************************************************************************************************
'* 機能　　：購読中の全CDPイベントを一括解除します
'---------------------------------------------------------------------------------------------------
'* 返り値  ：解除した件数
'---------------------------------------------------------------------------------------------------
'* 詳細説明：これを行うことで、VBEでリセット処理をしてもクラッシュしなくなります
'* 注意事項：WebView2の`GetDevToolsProtocolEventReceiver`自体には一括購読/一括解除の概念はなく、
'            イベント名ごとの個別登録が必須です(CDP-over-WebSocketの「ドメインをenableすれば
'            以後そのドメインの全イベントが自動で流れる」モデルとは異なります)。このメソッドは、
'            `SubscribeCdpEvent`で購読済みのイベント名を`m_subReceiver`から一覧取得し、
'            `UnsubscribeCdpEvent`を1件ずつ回すことで「一発解除」に見せているだけです。
'***************************************************************************************************
Public Function UnsubscribeAllCdpEvents() As Long
    '1. 購読中のイベント数を確認し、1つもない場合は、即抜け
    Dim N As Long: N = m_subReceiver.Count
    If N = 0 Then Exit Function

    '2. 購読中のイベント名リストを取り出し、１つずつ購読解除していく
    Dim EventName
    For Each EventName In m_subReceiver.keys
        If UnsubscribeCdpEvent(CStr(EventName)) Then UnsubscribeAllCdpEvents = UnsubscribeAllCdpEvents + 1
    Next
End Function

'***************************************************************************************************
'* 機能　　：このツールで行う際の必須イベント購読処理を行います
'---------------------------------------------------------------------------------------------------
'* 注意事項：購読中の状態でVBEの`Stop`/ブレイクポイントに静止している間、(a)ページ側の操作等で
'            購読イベントが実際に発火した場合や、(b)そのままリセット処理をした場合、
'            クラッシュする可能性があります
'***************************************************************************************************
Private Sub InitSubscribeCdpEvent()
    '1. 各タブの生存/情報確認
    SubscribeCdpEventErrorCheck "Target.detachedFromTarget"
    SubscribeCdpEventErrorCheck "Target.targetCrashed"
    SubscribeCdpEventErrorCheck "Target.targetDestroyed"
    SubscribeCdpEventErrorCheck "Target.targetInfoChanged"
    SubscribeCdpEventErrorCheck "Target.targetCreated"

    '2. JavaScriptの`executionContextId`の追従
    SubscribeCdpEventErrorCheck "Runtime.executionContextCreated"
    SubscribeCdpEventErrorCheck "Runtime.executionContextDestroyed"
    SubscribeCdpEventErrorCheck "Runtime.executionContextsCleared"

    '3. `document.readyState`の再現
    SubscribeCdpEventErrorCheck "Page.frameStartedLoading"
    SubscribeCdpEventErrorCheck "Page.domContentEventFired"
    SubscribeCdpEventErrorCheck "Page.loadEventFired"
End Sub

'***************************************************************************************************
'* 機能　　：イベント購読処理の成功判定をチェックします
'---------------------------------------------------------------------------------------------------
'* 詳細説明：購読失敗時は、エラーで安全に止めます
'***************************************************************************************************
Private Sub SubscribeCdpEventErrorCheck(EventName As String)
    Const FromProcedureName As String = ThisClassName & ".SubscribeCdpEventErrorCheck"


    '成功判定に応じたログ表示
    If SubscribeCdpEvent(EventName) Then
        printMsg info_, "I have started subscribing to the `" & EventName & "` event.", FromProcedureName
    Else
        'クラッシュを防ぐため、全解除
        UnsubscribeAllCdpEvents

        'エラーで止める
        printMsg ERROR_, "Event subscription for `" & EventName & "` failed. All event subscriptions have been removed for safe termination.", FromProcedureName, doRaiseError:=True
    End If
End Sub



'***************************************************************************************************
'                                ■■■ WebView2の挙動変更 ■■■
'***************************************************************************************************
'---------------------------------------------------------------------------------------------------
' [ SECTION ] WebView2起動前設定
'---------------------------------------------------------------------------------------------------
'***************************************************************************************************
'* 機能　　：Environment作成時に使うオプション(`ICoreWebView2EnvironmentOptions`系)を取得します
'---------------------------------------------------------------------------------------------------
'* 詳細説明：チェーンLETプロパティとして設定していきます
'* 注意事項：★重要★ 必ず`ConnectCDP`を呼ぶ**前**にこのプロパティ経由で値を設定すること。
'            Environment生成時にしか読まれないため、生成後の変更は反映されない
'***************************************************************************************************
Property Get EnvironmentOptions() As WebView2EnvOptions
    If m_envOptions Is Nothing Then Set m_envOptions = New WebView2EnvOptions
    Set EnvironmentOptions = m_envOptions
End Property

'---------------------------------------------------------------------------------------------------
' [ SECTION ] WebView2の構成系
'---------------------------------------------------------------------------------------------------
'***************************************************************************************************
'* 機能　　：リサイズ処理を行います
'---------------------------------------------------------------------------------------------------
'* 引数    ：WV2_Width      横の長さ
'            WV2_Height     縦の長さ
'            WV2_Top        上端からのオフセット値
'            WV2_Left       左端からのオフセット値
'***************************************************************************************************
Public Sub Resize(Optional WV2_Width As Long = 4, Optional WV2_Height As Long = 4, Optional WV2_Top As Long, Optional WV2_Left As Long)
    m_Host.Resize WV2_Width, WV2_Height, WV2_Top, WV2_Left
End Sub

'***************************************************************************************************
'* 機能　　：表示/非表示切り替え
'---------------------------------------------------------------------------------------------------
'* 引数    ：v  Web描画の表示/非表示
'***************************************************************************************************
Property Let Visible(v As Boolean)
    m_Host.Visible = v
End Property

'* 機能　　：ブラウザUIレベルのズーム倍率を設定します(CDPの`Emulation.setPageScaleFactor`とは別物)
Property Let ZoomFactor(v As Double)
    m_Host.ZoomFactor = v
End Property

'* 機能　　：表示位置/サイズとズーム倍率を1回のレイアウト計算でまとめて設定します
Public Sub SetBoundsAndZoomFactor(WV2_Right As Long, WV2_Bottom As Long, WV2_Top As Long, WV2_Left As Long, ZoomFactor As Double)
    m_Host.SetBoundsAndZoomFactor WV2_Right, WV2_Bottom, WV2_Top, WV2_Left, ZoomFactor
End Sub

'* 機能　　：フォーカスをWebView2側へプログラム的に移動します
Public Sub MoveFocus(Optional reason As WV2MoveFocusReason = MoveFocus_Programmatic)
    m_Host.MoveFocus reason
End Sub

'* 機能　　：WebView2の親ウィンドウを差し替えます(再親子化。書き込み専用)
Property Let ParentWindow(v As LongPtr)
    m_Host.ParentWindow = v
End Property

'* 機能　　：親ウィンドウの位置が動いたことをWebView2へ明示的に通知します
Public Sub NotifyParentWindowPositionChanged()
    m_Host.NotifyParentWindowPositionChanged
End Sub

'* 機能　　：WebView2のページ読み込み前に表示される既定の背景色を設定します(Controller2以降)
Public Sub SetDefaultBackgroundColor(a As Byte, r As Byte, g As Byte, b As Byte)
    m_Host.SetDefaultBackgroundColor a, r, g, b
End Sub

'* 機能　　：DPIスケールを手動指定します(Controller3以降)
Property Let RasterizationScale(v As Double)
    m_Host.RasterizationScale = v
End Property

'* 機能　　：モニターのDPIスケール変更を自動検知するか切り替えます(Controller3以降、既定True)
Property Let ShouldDetectMonitorScaleChanges(v As Boolean)
    m_Host.ShouldDetectMonitorScaleChanges = v
End Property

'* 機能　　：`Bounds`(位置/サイズ)の解釈方式を切り替えます(Controller3以降)
Property Let BoundsMode(v As WV2BoundsMode)
    m_Host.BoundsMode = v
End Property

'* 機能　　：外部からのドラッグ&ドロップ受け入れ可否を切り替えます(Controller4以降、既定True)
Property Let AllowExternalDrop(v As Boolean)
    m_Host.AllowExternalDrop = v
End Property

'---------------------------------------------------------------------------------------------------
' [ SECTION ] interface - ICoreWebView2Profile
'---------------------------------------------------------------------------------------------------
'* 注意事項：`IsPasswordAutosaveEnabled`/`IsGeneralAutofillEnabled`はSettings側と紛らわしいので
'            `Profile`を頭に付けている(詳細は`WebView2Host`側のコメント参照)
'---------------------------------------------------------------------------------------------------
'* 機能　　：プロファイル名を取得します(読み取り専用)
Property Get ProfileName() As String
    ProfileName = m_Host.ProfileName
End Property

'* 機能　　：InPrivate(プライベート)モードが有効かどうかを取得します(読み取り専用)
Property Get IsInPrivateModeEnabled() As Boolean
    IsInPrivateModeEnabled = m_Host.IsInPrivateModeEnabled
End Property

'* 機能　　：プロファイルディレクトリの絶対パスを取得します(読み取り専用)
Property Get ProfilePath() As String
    ProfilePath = m_Host.ProfilePath
End Property

'* 機能　　：既定のダウンロード先フォルダを設定します
Property Let DefaultDownloadFolderPath(v As String)
    m_Host.DefaultDownloadFolderPath = v
End Property

'* 機能　　：優先カラースキームを設定します(既定Auto)
Property Let PreferredColorScheme(v As WV2PreferredColorScheme)
    m_Host.PreferredColorScheme = v
End Property

'* 機能　　：トラッキング防止レベルを設定します(Profile3以降、既定Balanced)
Property Let PreferredTrackingPreventionLevel(v As WV2TrackingPreventionLevel)
    m_Host.PreferredTrackingPreventionLevel = v
End Property

'* 機能　　：パスワード自動保存機能の有効可否を、プロファイル単位で切り替えます(Profile6以降)
Property Let ProfilePasswordAutosaveEnabled(v As Boolean)
    m_Host.ProfilePasswordAutosaveEnabled = v
End Property

'* 機能　　：一般オートフィル機能の有効可否を、プロファイル単位で切り替えます(Profile6以降)
Property Let ProfileGeneralAutofillEnabled(v As Boolean)
    m_Host.ProfileGeneralAutofillEnabled = v
End Property

'* 機能　　：Service Worker内からWebView固有のスクリプトAPIを使えるようにするか切り替えます(Profile9以降)
Property Let WebViewScriptApisEnabledForServiceWorkers(v As Boolean)
    m_Host.WebViewScriptApisEnabledForServiceWorkers = v
End Property

'***************************************************************************************************
'* 機能　　：指定フォルダの未パック拡張機能を、プロファイルへインストールします(Profile7以降)
'---------------------------------------------------------------------------------------------------
'* 引数    ：extensionFolderPath  拡張機能の`manifest.json`を含むトップフォルダの絶対パス
'* 返り値  ：インストールされた拡張機能のID(失敗時は空文字)
'---------------------------------------------------------------------------------------------------
'* 注意事項：★重要★ 事前に`AreBrowserExtensionsEnabled = True`を設定して`ConnectCDP`していないと
'            `ERROR_NOT_SUPPORTED`で失敗します。CDPの`Extensions.loadUnpacked`はWebView2では
'            使えない(`Method not available`)ため、この専用APIを使う必要があります
'***************************************************************************************************
Public Function AddBrowserExtension(extensionFolderPath As String) As String
    AddBrowserExtension = m_Host.AddBrowserExtension(extensionFolderPath)
End Function

'***************************************************************************************************
'* 機能　　：インストール済みの拡張機能を、ID/名前/有効状態付きで一覧取得します(Profile7以降)
'---------------------------------------------------------------------------------------------------
'* 返り値  ：各要素が`Dictionary`(キー:"ID"/"Name"/"IsEnabled")の`Collection`。
'            失敗時は`nothing`
'---------------------------------------------------------------------------------------------------
'* 使い方例：Dim ext As Variant
'            For Each ext In wv2.GetBrowserExtensionIds()
'                Debug.Print ext("ID"), ext("Name"), ext("IsEnabled")
'            Next ext
'***************************************************************************************************
Public Function GetBrowserExtensionIds() As Collection
    Set GetBrowserExtensionIds = m_Host.GetBrowserExtensionIds()
End Function

'***************************************************************************************************
'* 機能　　：指定IDの拡張機能をアンインストールします(Profile7以降)
'---------------------------------------------------------------------------------------------------
'* 引数    ：extensionId  `AddBrowserExtension`の戻り値、または`GetBrowserExtensionIds`の各要素の
'            "ID"キーで得られる拡張機能ID
'* 返り値  ：成功可否
'---------------------------------------------------------------------------------------------------
'* 注意事項：WebView2にはID指定の直接アンインストールAPIが無いため、内部で一覧取得→対象特定→
'            `Remove`という2段構えになります(CDPの`Extensions.uninstall`は使えないため代替不可)
'***************************************************************************************************
Public Function RemoveBrowserExtension(extensionId As String) As Boolean
    RemoveBrowserExtension = m_Host.RemoveBrowserExtension(extensionId)
End Function

'***************************************************************************************************
'* 機能　　：ローカルフォルダを、仮想ホスト名経由(`https://<hostName>/`のような形)で配信されている
'            かのように見せます(ICoreWebView2_3以降)
'---------------------------------------------------------------------------------------------------
'* 引数    ：hostName    仮想ホスト名(例:"my.app")
'            folderPath  配信対象のローカルフォルダの絶対パス
'            accessKind  既定は`HostAccess_Allow`
'* 返り値  ：成功可否
'***************************************************************************************************
Public Function SetVirtualHostNameToFolderMapping(hostname As String, FolderPath As String, _
    Optional accessKind As WV2HostResourceAccessKind = HostAccess_Allow) As Boolean

    SetVirtualHostNameToFolderMapping = m_Host.SetVirtualHostNameToFolderMapping(hostname, FolderPath, accessKind)
End Function

'***************************************************************************************************
'* 機能　　：Trueにすると、`DisconnectCDP`実行時にこのプロファイルを削除対象としてマークします
'            (`ICoreWebView2Profile8::Delete`。使い切り[ワンショット]プロファイル用)
'---------------------------------------------------------------------------------------------------
'* 注意事項：★破壊的操作★ 既定はFalse(通常通りプロファイルを永続化)。`Delete`自体はこのクラスから
'            直接呼び出せないようにしており、このフラグ経由でのみ`DisconnectCDP`から発動する
'***************************************************************************************************
Property Let DeleteProfileOnDisconnect(v As Boolean)
    m_deleteProfileOnDisconnect = v
End Property

'---------------------------------------------------------------------------------------------------
' [ SECTION ] interface - ICoreWebView2
'---------------------------------------------------------------------------------------------------
'* 機能　　：現在表示中のページのURLを取得します(読み取り専用)
Property Get Source() As String
    Source = m_Host.Source
End Property

'* 機能　　：このWebView2が使用しているブラウザプロセスのプロセスIDを取得します(読み取り専用)
Property Get BrowserProcessId() As Long
    BrowserProcessId = m_Host.BrowserProcessId
End Property

'* 機能　　：`GoBack`で戻れる履歴があるかどうかを取得します(読み取り専用)
Property Get CanGoBack() As Boolean
    CanGoBack = m_Host.CanGoBack
End Property

'* 機能　　：`GoForward`で進める履歴があるかどうかを取得します(読み取り専用)
Property Get CanGoForward() As Boolean
    CanGoForward = m_Host.CanGoForward
End Property

'* 機能　　：現在のページの`<title>`タグの内容(ページタイトル)を取得します(読み取り専用)
Property Get DocumentTitle() As String
    DocumentTitle = m_Host.DocumentTitle
End Property

'* 機能　　：ページ内で全画面表示中の要素が存在するかどうかを取得します(読み取り専用)
Property Get ContainsFullScreenElement() As Boolean
    ContainsFullScreenElement = m_Host.ContainsFullScreenElement
End Property

'***************************************************************************************************
'* 機能　　：指定されたホストオブジェクトを、指定した名前でWebView上で実行中のスクリプトに追加します
'---------------------------------------------------------------------------------------------------
'* 引数　　：CallName   `window.chrome.webview.hostObjects.{CallName}`の{CallName}を指定します
'            obj        紐づけたいClassオブジェクト
'---------------------------------------------------------------------------------------------------
'* 詳細説明：・`Obj`で定義したClass-Publicメソッド名でそのまま呼び出しができ、JS側でそれを呼ぶと処理がVBA側に委託されます
'            ・VBA側による自前ポーリング不要で、UserForm開きっぱなしであればそこからの操作でウィンドウメッセージングコールバックにより、VBA側に処理が委託されます
'            ・JS側で扱える`hostObjects`の実行オプションは、「https://learn.microsoft.com/ja-jp/microsoft-edge/webview2/reference/win32/icorewebview2?#addhostobjecttoscript」をご覧下さい
'* 注意事項：`Obj`で定義したClass-Publicメソッド名内の処理はなるべく軽量の処理に留めるように。
'            でないと、重い処理の間はVBA側のメソッドが抜けない(End Sub等)と、WebView2がフリーズします。STA（Single-Threaded Apartment：シングルスレッド）という Windows と Excel の絶対的な宿命です
'***************************************************************************************************
Public Function AddHostObjectToScript(CallName As String, Obj As Object) As Boolean
    '1. 紐づけ準備
    Dim v As Variant: Set v = Obj    'VARIANT*(VT_DISPATCH)として渡すため包む

    '2. 紐づけを行う
    If Not m_Host.AddHostObjectToScript(CallName, VarPtr(v)) Then Exit Function

    '3. まとめて削除ができるように記録はしておく
    Set m_hostObjects(CallName) = Obj

    '4. 成功サインを出す
    AddHostObjectToScript = True
End Function

'***************************************************************************************************
'* 機能　　：指定したJS関数名の購読を解除します
'***************************************************************************************************
Public Function RemoveHostObjectFromScript(DelName As String) As Boolean
    '1. 紐づけされてないなら、即抜け
    If Not m_hostObjects.Exists(DelName) Then Exit Function

    '2. 紐づけ解除処理
    RemoveHostObjectFromScript = m_Host.RemoveHostObjectFromScript(DelName)

    '3. 記録側も消しておく
    m_hostObjects.Remove DelName
End Function

'***************************************************************************************************
'* 機能　　：`SetVirtualHostNameToFolderMapping`で設定したマッピングを解除します(ICoreWebView2_3以降)
'***************************************************************************************************
Public Sub ClearVirtualHostNameToFolderMapping(hostname As String)
    m_Host.ClearVirtualHostNameToFolderMapping hostname
End Sub

'***************************************************************************************************
'* 機能　　：`TrySuspend`によりサスペンド状態にされているかどうかを取得します
'            (ICoreWebView2_3以降、読み取り専用)
'***************************************************************************************************
Property Get IsSuspended() As Boolean
    IsSuspended = m_Host.IsSuspended
End Property

'***************************************************************************************************
'* 機能　　：WebView2インスタンス全体の音声出力をミュートするか切り替えます(ICoreWebView2_8以降)
'***************************************************************************************************
Property Let IsMuted(v As Boolean)
    m_Host.IsMuted = v
End Property

'***************************************************************************************************
'* 機能　　：現在ドキュメントが音声を再生中かどうかを取得します(ICoreWebView2_8以降、読み取り専用)
'***************************************************************************************************
Property Get IsDocumentPlayingAudio() As Boolean
    IsDocumentPlayingAudio = m_Host.IsDocumentPlayingAudio
End Property

'* 機能　　：既定のダウンロードダイアログが現在開いているかどうかを取得します
'            (ICoreWebView2_9以降、読み取り専用)
Property Get IsDefaultDownloadDialogOpen() As Boolean
    IsDefaultDownloadDialogOpen = m_Host.IsDefaultDownloadDialogOpen
End Property

'***************************************************************************************************
'* 機能　　：既定のダウンロードダイアログ(WebView2標準のダウンロード完了通知UI)を開きます
'            (ICoreWebView2_9以降)
'***************************************************************************************************
Public Sub OpenDefaultDownloadDialog()
    m_Host.OpenDefaultDownloadDialog
End Sub

'***************************************************************************************************
'* 機能　　：既定のダウンロードダイアログを閉じます(ICoreWebView2_9以降)
'***************************************************************************************************
Public Sub CloseDefaultDownloadDialog()
    m_Host.CloseDefaultDownloadDialog
End Sub

'***************************************************************************************************
'* 機能　　：既定のダウンロードダイアログを表示するコーナー位置を設定します(ICoreWebView2_9以降)
'***************************************************************************************************
Property Let DefaultDownloadDialogCornerAlignment(v As WV2DownloadDialogCornerAlignment)
    m_Host.DefaultDownloadDialogCornerAlignment = v
End Property

'***************************************************************************************************
'* 機能　　：既定のダウンロードダイアログの、コーナーからのオフセットを設定します(ICoreWebView2_9以降)
'---------------------------------------------------------------------------------------------------
'* 引数    ：x/y  `DefaultDownloadDialogCornerAlignment`で指定したコーナーからのオフセット(px)
'***************************************************************************************************
Public Sub SetDefaultDownloadDialogMargin(x As Long, y As Long)
    m_Host.SetDefaultDownloadDialogMargin x, y
End Sub

'***************************************************************************************************
'* 機能　　：リンクホバー時のリンク先URL等、ステータスバーに表示される文字列を取得します
'            (ICoreWebView2_12以降、読み取り専用)
'***************************************************************************************************
Property Get StatusBarText() As String
    StatusBarText = m_Host.StatusBarText
End Property

'***************************************************************************************************
'* 機能　　：現在のページのfavicon URIを取得します(ICoreWebView2_15以降、読み取り専用)
'***************************************************************************************************
Property Get FaviconUri() As String
    FaviconUri = m_Host.FaviconUri
End Property

'***************************************************************************************************
'* 機能　　：タスクマネージャーウィンドウを開きます(ICoreWebView2_6以降)
'***************************************************************************************************
Public Sub OpenTaskManagerWindow()
    m_Host.OpenTaskManagerWindow
End Sub

'***************************************************************************************************
'* 機能　　：印刷ダイアログを表示します(ICoreWebView2_16以降)
'***************************************************************************************************
Public Sub ShowPrintUI(Optional kind As WV2PrintDialogKind = PrintDialog_Browser)
    m_Host.ShowPrintUI kind
End Sub

'***************************************************************************************************
'* 機能　　：WebViewの目標メモリ使用量レベルを設定します(ICoreWebView2_19以降)
'***************************************************************************************************
Property Let MemoryUsageTargetLevel(v As WV2MemoryUsageTargetLevel)
    m_Host.MemoryUsageTargetLevel = v
End Property

'***************************************************************************************************
'* 機能　　：WebViewの目標メモリ使用量レベルを取得します(ICoreWebView2_19以降)
'***************************************************************************************************
Property Get MemoryUsageTargetLevel() As WV2MemoryUsageTargetLevel
    MemoryUsageTargetLevel = m_Host.MemoryUsageTargetLevel
End Property

'* 機能　　：このICoreWebView2インスタンスが指すフレームの一意なID(CDPの`frameId`に相当)を
'            取得します(ICoreWebView2_20以降、読み取り専用)
Property Get frameID() As Long
    frameID = m_Host.frameID
End Property

'***************************************************************************************************
'* 機能　　：使用中のWebView2ランタイム(Edge)のバージョン文字列を取得します(読み取り専用)
'***************************************************************************************************
Property Get BrowserVersionString() As String
    BrowserVersionString = m_Host.BrowserVersionString
End Property

'***************************************************************************************************
'* 機能　　：実際に使用されているユーザーデータフォルダの絶対パスを取得します
'            (ICoreWebView2Environment7以降、読み取り専用)
'---------------------------------------------------------------------------------------------------
'* 引数    ：AsIs   `True` ：API側の結果を利用します
'                   `False`：VBA側による手動判定結果を利用します。こちらのルートでは、「\EBWebView」補正を考慮します
'***************************************************************************************************
Property Get userDataFolder(Optional AsIs As Boolean = True) As String
    userDataFolder = IIf(AsIs, m_Host.userDataFolder, m_Host.getUserDataDirPath)
End Property

'***************************************************************************************************
'* 機能　　：クラッシュ時のminidumpファイルが書き出されるフォルダのパスを取得します
'            (ICoreWebView2Environment11以降、読み取り専用)
'***************************************************************************************************
Property Get FailureReportFolderPath() As String
    FailureReportFolderPath = m_Host.FailureReportFolderPath
End Property

'---------------------------------------------------------------------------------------------------
' [ SECTION ] WebView2の機能制限系
'---------------------------------------------------------------------------------------------------
'***************************************************************************************************
'* 機能　　：DevTools(F12キー・右クリック「検証」)の起動可否を切り替えます
'---------------------------------------------------------------------------------------------------
'* 引数    ：v  Trueで許可、Falseで禁止
'---------------------------------------------------------------------------------------------------
'* 注意事項：CDPリモートデバッグ(`--remote-debugging-pipe`)経由の自動操作には影響しません
'            (詳細は`WebView2Host.DevToolsEnabled`のコメント参照)
'***************************************************************************************************
Property Let DevToolsEnabled(v As Boolean)
    m_Host.DevToolsEnabled = v
End Property

'***************************************************************************************************
'* 機能　　：既定の右クリックコンテキストメニューの表示可否を切り替えます
'---------------------------------------------------------------------------------------------------
'* 引数    ：v  Trueで許可、Falseで禁止
'***************************************************************************************************
Property Let ContextMenuEnabled(v As Boolean)
    m_Host.ContextMenuEnabled = v
End Property

'--- 以下、`ICoreWebView2Settings`(基底)の残りのプロパティ(詳細は`WebView2Host`側のコメント参照) ---
'* 機能　　：JavaScript実行可否を切り替えます(既定True)
Property Let ScriptEnabled(v As Boolean)
    m_Host.ScriptEnabled = v
End Property

'* 機能　　：`postMessage`等によるWebページ⇔ホストアプリ間の通信可否を切り替えます(既定True)
Property Let WebMessageEnabled(v As Boolean)
    m_Host.WebMessageEnabled = v
End Property

'* 機能　　：`alert`/`confirm`/`prompt`等、既定のJavaScriptダイアログ表示可否を切り替えます(既定True)
Property Let DefaultScriptDialogsEnabled(v As Boolean)
    m_Host.DefaultScriptDialogsEnabled = v
End Property

'* 機能　　：ステータスバーの表示可否を切り替えます(既定True)
Property Let StatusBarEnabled(v As Boolean)
    m_Host.StatusBarEnabled = v
End Property

'* 機能　　：`AddHostObjectToScript`で追加したホストオブジェクトへのスクリプト側アクセス可否を
'            切り替えます(既定True)
Property Let HostObjectsAllowed(v As Boolean)
    m_Host.HostObjectsAllowed = v
End Property

'* 機能　　：ユーザー操作(Ctrl+ホイール等)によるズーム可否を切り替えます(既定True)
Property Let ZoomControlEnabled(v As Boolean)
    m_Host.ZoomControlEnabled = v
End Property

'* 機能　　：WebView2内蔵のエラーページ表示可否を切り替えます(既定True)
Property Let BuiltInErrorPageEnabled(v As Boolean)
    m_Host.BuiltInErrorPageEnabled = v
End Property

'--- 以下、`ICoreWebView2Settings2`~`9`(古いWebView2 Runtimeでは無視されるだけで安全) ---
'* 機能　　：User-Agent文字列を上書きします
Property Let UserAgentOverride(v As String)
    m_Host.UserAgentOverride = v
End Property

'* 機能　　：`Ctrl+F`/`F5`/`F12`等、ブラウザ的なアクセラレータキーの有効可否を切り替えます(既定True)
Property Let BrowserAcceleratorKeysEnabled(v As Boolean)
    m_Host.BrowserAcceleratorKeysEnabled = v
End Property

'* 機能　　：パスワード自動保存機能の有効可否を切り替えます(既定True)
Property Let PasswordAutosaveEnabled(v As Boolean)
    m_Host.PasswordAutosaveEnabled = v
End Property

'* 機能　　：住所/フォーム入力等の一般オートフィル機能(パスワード以外)の有効可否を切り替えます(既定True)
Property Let GeneralAutofillEnabled(v As Boolean)
    m_Host.GeneralAutofillEnabled = v
End Property

'* 機能　　：ピンチズームジェスチャーの有効可否を切り替えます(既定True)
Property Let PinchZoomEnabled(v As Boolean)
    m_Host.PinchZoomEnabled = v
End Property

'* 機能　　：スワイプによる進む/戻るナビゲーションジェスチャーの有効可否を切り替えます(既定True)
Property Let SwipeNavigationEnabled(v As Boolean)
    m_Host.SwipeNavigationEnabled = v
End Property

'***************************************************************************************************
'* 機能　　：PDFビューア内蔵ツールバーの非表示ボタンを、`WV2PdfToolbarItems`のEnumを`Or`で
'            組み合わせて指定します(例: `PDF_Save Or PDF_PrintItem`)
'---------------------------------------------------------------------------------------------------
'* 引数　　：v  非表示にしたい項目を`Or`でつないだもの(既定0相当=何も非表示にしない=全表示)
'---------------------------------------------------------------------------------------------------
'* 注意事項：呼び出すたびに全項目を上書きします(前回の指定は引き継がれません)
'***************************************************************************************************
Property Let HiddenPdfToolbarItems(v As WV2PdfToolbarItems)
    m_Host.HiddenPdfToolbarItems = v
End Property

'* 機能　　：SmartScreen(フィッシング/マルウェア検知)の要否を切り替えます(既定True)
Property Let ReputationCheckingRequired(v As Boolean)
    m_Host.ReputationCheckingRequired = v
End Property

'* 機能　　：CSS`app-region`による独自タイトルバー領域(ドラッグでウィンドウ移動可能な領域)の
'            指定を有効にするか切り替えます(既定False)
Property Let NonClientRegionSupportEnabled(v As Boolean)
    m_Host.NonClientRegionSupportEnabled = v
End Property

'***************************************************************************************************
'* 機能　　：共有バッファオブジェクトを作成します
'---------------------------------------------------------------------------------------------------
'* 引数　　：sizeBytes  確保バッファーサイズ ※上限は、`2^31 - 2^16 = 2147418112`
'***************************************************************************************************
Public Function CreateSharedBuffer(sizeBytes As LongLong) As WebView2SharedBuffer
    Set CreateSharedBuffer = m_Host.CreateSharedBuffer(sizeBytes)
End Function



'***************************************************************************************************
'                                  ■■■ 各種ヘルパー ■■■
'***************************************************************************************************
'* 機能　　：ファイル名指定を省略したログ出力プロシージャです
'***************************************************************************************************
Private Sub printMsg(LogLevel_ As LogLevelName, strMsg As String, From As String, Optional isHeader As Boolean = False, Optional doRaiseError As Boolean = False)
    Const LogFileExtension As String = ".WebView2.log"


    CDPHelpers.printMsg LogLevel_, strMsg, From, LogFileExtension, m_LogID, isHeader, doRaiseError, currentLog.logPath, vbObjectError + 1
End Sub

'***************************************************************************************************
'* 機能　　：紐づけ中のHostObjectを一括解除します
'---------------------------------------------------------------------------------------------------
'* 返り値  ：解除した件数
'***************************************************************************************************
Public Function RemoveAllHostObjectFromScript() As Long
    '1. 紐づけ中のHostObject数を確認し、1つもない場合は、即抜け
    Dim N As Long: N = m_hostObjects.Count
    If N = 0 Then Exit Function

    '2. 紐づけ中のJS関数名リストを取り出し、１つずつ解除していく
    Dim JSName
    For Each JSName In m_hostObjects.keys
        If RemoveHostObjectFromScript(CStr(JSName)) Then RemoveAllHostObjectFromScript = RemoveAllHostObjectFromScript + 1
    Next
End Function

'***************************************************************************************************
'* 機能　　：CDPレスポンス数をリセットします
'---------------------------------------------------------------------------------------------------
'* 注意事項：受信タイミングでリセットすることを推奨します
'***************************************************************************************************
Friend Sub ResetResCountCDP()
    m_ResCountCDP = 0
End Sub



'***************************************************************************************************
'                               ■■■ 初期化/後始末処理 ■■■
'***************************************************************************************************
'* 機能　　：クラス内変数の一部を初期化します
'***************************************************************************************************
Private Sub Class_Initialize()
    'ログID設定
    m_LogID = "WVID" & Format(Rnd * 1000, "000")

    'CDPイベント購読管理の初期化
    Set m_subReceiver = New Dictionary
    Set m_subToken = New Dictionary

    'HostObjectToScript管理の初期化
    Set m_hostObjects = New Dictionary
End Sub

Private Sub Class_Terminate()
    DisconnectCDP
End Sub
