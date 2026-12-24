Attribute VB_Name = "CDPHelpers"
'==============================================================================================================
'                       汎用的に使うCDP/BiDi関連の便利プロシージャ/固定設定値です
'                        特定のClassでしか使わない物はここに配置してはいけません
'==============================================================================================================
Option Explicit
Option Private Module



'***************************************************************************************************
'                                   ■■■ WindowsAPI宣言 ■■■
'***************************************************************************************************
'----- 待機関連 -----
Private Declare PtrSafe Sub sleep2 Lib "kernel32" Alias "Sleep" (ByVal dwMilliseconds As Long)
Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (lpPerformanceCount As Currency) As Long    'タイマー用
Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (lpFrequency As Currency) As Long         '周波数取得用

'----- デバッグログ出力 -----
Private Declare PtrSafe Sub OutputDebugString Lib "kernel32" Alias "OutputDebugStringW" (ByVal lpOutputString As LongPtr)   '`DebugView`等で見る用



'***************************************************************************************************
'                                   ■■■ 各種構造体 ■■■
'***************************************************************************************************
'---------------------------------------------------------------------------------------------------
' [ SECTION ] タブの種類。命名は右記に準拠します → https://source.chromium.org/chromium/chromium/src/+/main:content/browser/devtools/devtools_agent_host_impl.cc?ss=chromium&q=f:devtools%20-f:out%20%22::kTypeTab%5B%5D%22
'---------------------------------------------------------------------------------------------------'
Public Enum DevToolsAgentHost_KType
    kTab = 1
    kPage                   '普段目にするタブがこれ
    kFrame                  'iFrameと同等
    kDedicatedWorker
    kSharedWorker
    kServiceWorker
    kWorklet
    kBrowser
    kGuest
    kOther                  '非表示タブ
    kAuctionWorklet
    kAssistiveTechnology
    kBrowserUI
End Enum

'---------------------------------------------------------------------------------------------------
' [ SECTION ] JSの`document.readyState`の状態一式。Pageイベントとしても使用します
'---------------------------------------------------------------------------------------------------'
Public Enum ReadyState
    Nowait          'ページ遷移等が発生せず、待機不要な場合
    isLoading       'equivalence of the browser's "loading"(Page.frameStartedLoading) state
    isInteractive   'equivalence of the browser's "interactive"(Page.domContentEventFired) state
    isComplete      'equivalence of the browser's "complete"(Page.loadEventFired) state
End Enum

'---------------------------------------------------------------------------------------------------
' [ SECTION ] ウィンドウ表示設定値一式 https://learn.microsoft.com/ja-jp/windows/win32/api/winuser/nf-winuser-showwindow
'---------------------------------------------------------------------------------------------------'
Public Enum WinState
    asHidden = 0            'Hides the window and activates another window.
    asNormal = 1            'Activates and displays a window. If the window is minimized or maximized, the system restores it to its original
    asMinimized = 2         'Activates the window and displays it as a minimized window.
    asMaximized = 3         'Activates the window and displays it as a maximized window.
    doShowNoActivate = 4    'Displays a window in its most recent size and position. This value is similar to asNormal, except that the window is not activated.
    doShow = 5              'Activates the window and displays it in its current size and position.
    doMinimize = 6          'Minimizes the specified window and activates the next top-level window in the Z order.
    doShowMinNoActivate = 7 'Displays the window as a minimized window. This value is similar to asMinimized, except the window is not activated.
    doShowNA = 8            'Displays the window in its current size and position. This value is similar to doShow, except that the window is not activated.
    doRestore = 9           'Activates and displays the window. If the window is minimized or maximized, the system restores it to its original size and position. An application should specify this flag when restoring a minimized window.
    doShowDefault = 10      'Sets the show state based on the WS_ value specified in the STARTUPINFO structure passed to the CreateProcess function by the program that started the application.
    doForceMin = 11         'Minimizes a window, even if the thread that owns the window is not responding. This flag should only be used when minimizing windows from a different thread.
End Enum



'***************************************************************************************************
'                                   ■■■ 各種定数 ■■■
'***************************************************************************************************
'バッファー設定関連
Public Const InitialBuffer      As Long = 2 ^ 20     'CDPやり取りPipe/テキスト変数/ADODB.Stream/setsockopt の初期バッファー値

'ブラウザからの非同期イベント情報を格納する際のDictionaryKey名設定
Public Const EventsKey_TotalEvents As String = "TotalEvents"
Public Const EventsKey_EventMethods As String = "EventMethods"

'その他
Public Const LimitCommandID     As Long = 2000000000                'CDP/BiDiコマンド送信時のID上限値
Public Const chromeWindowClass  As String = "Chrome_WidgetWin_1"    'same window class for Edge
Public Const TIMEOUT_DEFAULT    As Double = 30                      '初期タイムアウト秒数
Public Const EmptyPageName      As String = "about:blank"           '空のWebページを表す目印



'***************************************************************************************************
'                                   ■■■ 各種変数 ■■■
'***************************************************************************************************
'ログ共通設定
Private Type StateLog
    seeRawSendMsgDbg    As Boolean  'Jsonパース処理しないと文字列として出せない場面 or バッファーから取り出したRawJson文字列場面も表示させるか？※基本はCore系のみ
    logPath             As String   'ログファイルの保存フォルダパス。`vbNullString`なら保存しない合図として併用OK
End Type
Public currentLog       As StateLog
Private LogControl      As New Logger   'ログレベルの制御

'その他
Private m_Frequency     As Currency         '実行マシンでの周波数記録用
Private m_TargetFilter  As New Dictionary   'グローバルでの現在のタブフィルター設定



'***************************************************************************************************
'                       ■■■ Enum → 文字列 変換プロシージャ ■■■
'***************************************************************************************************
'---------------------------------------------------------------------------------------------------
' [ SECTION ] 待機の種類を文字列で返します
'---------------------------------------------------------------------------------------------------
Public Function EnumToStringReadyState(param As ReadyState) As String
    Select Case param
        Case ReadyState.Nowait:         EnumToStringReadyState = "Not updated"
        Case ReadyState.isLoading:      EnumToStringReadyState = "loading"
        Case ReadyState.isInteractive:  EnumToStringReadyState = "interactive"
        Case ReadyState.isComplete:     EnumToStringReadyState = "complete"
    End Select
End Function

'---------------------------------------------------------------------------------------------------
' [ SECTION ] タブの種類を文字列で返します
'---------------------------------------------------------------------------------------------------
Public Function EnumToStringDevToolsAgentHost_KType(param As DevToolsAgentHost_KType) As String
    Select Case param
        Case DevToolsAgentHost_KType.kTab:                  EnumToStringDevToolsAgentHost_KType = "tab"
        Case DevToolsAgentHost_KType.kPage:                 EnumToStringDevToolsAgentHost_KType = "page"
        Case DevToolsAgentHost_KType.kFrame:                EnumToStringDevToolsAgentHost_KType = "iframe"
        Case DevToolsAgentHost_KType.kDedicatedWorker:      EnumToStringDevToolsAgentHost_KType = "worker"
        Case DevToolsAgentHost_KType.kSharedWorker:         EnumToStringDevToolsAgentHost_KType = "shared_worker"
        Case DevToolsAgentHost_KType.kServiceWorker:        EnumToStringDevToolsAgentHost_KType = "service_worker"
        Case DevToolsAgentHost_KType.kWorklet:              EnumToStringDevToolsAgentHost_KType = "worklet"
        Case DevToolsAgentHost_KType.kBrowser:              EnumToStringDevToolsAgentHost_KType = "browser"
        Case DevToolsAgentHost_KType.kGuest:                EnumToStringDevToolsAgentHost_KType = "webview"
        Case DevToolsAgentHost_KType.kOther:                EnumToStringDevToolsAgentHost_KType = "other"
        Case DevToolsAgentHost_KType.kAuctionWorklet:       EnumToStringDevToolsAgentHost_KType = "auction_worklet"
        Case DevToolsAgentHost_KType.kAssistiveTechnology:  EnumToStringDevToolsAgentHost_KType = "assistive_technology"
        Case DevToolsAgentHost_KType.kBrowserUI:            EnumToStringDevToolsAgentHost_KType = "browser_ui"
    End Select
End Function



'***************************************************************************************************
'                       ■■■ 文字列 → Enum 変換プロシージャ ■■■
'***************************************************************************************************
'---------------------------------------------------------------------------------------------------
' [ SECTION ] 待機の種類を数値で返します
'---------------------------------------------------------------------------------------------------
Public Function StringToEnumReadyState(param As String) As ReadyState
    Select Case param
        Case EnumToStringReadyState(ReadyState.isLoading):     StringToEnumReadyState = ReadyState.isLoading
        Case EnumToStringReadyState(ReadyState.isInteractive): StringToEnumReadyState = ReadyState.isInteractive
        Case EnumToStringReadyState(ReadyState.isComplete):    StringToEnumReadyState = ReadyState.isComplete
    End Select
End Function

'---------------------------------------------------------------------------------------------------
' [ SECTION ] タブの種類を文字列Enumで返します
'---------------------------------------------------------------------------------------------------
Public Function StringToEnumDevToolsAgentHost_KType(param As String) As DevToolsAgentHost_KType
    Select Case param
        Case EnumToStringDevToolsAgentHost_KType(DevToolsAgentHost_KType.kTab):                 StringToEnumDevToolsAgentHost_KType = DevToolsAgentHost_KType.kTab
        Case EnumToStringDevToolsAgentHost_KType(DevToolsAgentHost_KType.kPage):                StringToEnumDevToolsAgentHost_KType = DevToolsAgentHost_KType.kPage
        Case EnumToStringDevToolsAgentHost_KType(DevToolsAgentHost_KType.kFrame):               StringToEnumDevToolsAgentHost_KType = DevToolsAgentHost_KType.kFrame
        Case EnumToStringDevToolsAgentHost_KType(DevToolsAgentHost_KType.kDedicatedWorker):     StringToEnumDevToolsAgentHost_KType = DevToolsAgentHost_KType.kDedicatedWorker
        Case EnumToStringDevToolsAgentHost_KType(DevToolsAgentHost_KType.kSharedWorker):        StringToEnumDevToolsAgentHost_KType = DevToolsAgentHost_KType.kSharedWorker
        Case EnumToStringDevToolsAgentHost_KType(DevToolsAgentHost_KType.kServiceWorker):       StringToEnumDevToolsAgentHost_KType = DevToolsAgentHost_KType.kServiceWorker
        Case EnumToStringDevToolsAgentHost_KType(DevToolsAgentHost_KType.kWorklet):             StringToEnumDevToolsAgentHost_KType = DevToolsAgentHost_KType.kWorklet
        Case EnumToStringDevToolsAgentHost_KType(DevToolsAgentHost_KType.kBrowser):             StringToEnumDevToolsAgentHost_KType = DevToolsAgentHost_KType.kBrowser
        Case EnumToStringDevToolsAgentHost_KType(DevToolsAgentHost_KType.kGuest):               StringToEnumDevToolsAgentHost_KType = DevToolsAgentHost_KType.kGuest
        Case EnumToStringDevToolsAgentHost_KType(DevToolsAgentHost_KType.kOther):               StringToEnumDevToolsAgentHost_KType = DevToolsAgentHost_KType.kOther
        Case EnumToStringDevToolsAgentHost_KType(DevToolsAgentHost_KType.kAuctionWorklet):      StringToEnumDevToolsAgentHost_KType = DevToolsAgentHost_KType.kAuctionWorklet
        Case EnumToStringDevToolsAgentHost_KType(DevToolsAgentHost_KType.kAssistiveTechnology): StringToEnumDevToolsAgentHost_KType = DevToolsAgentHost_KType.kAssistiveTechnology
        Case EnumToStringDevToolsAgentHost_KType(DevToolsAgentHost_KType.kBrowserUI):           StringToEnumDevToolsAgentHost_KType = DevToolsAgentHost_KType.kBrowserUI
    End Select
End Function



'***************************************************************************************************
'                                     ■■■ 待機系 ■■■
'***************************************************************************************************
'* 機能　　：シンプルな待機です
'---------------------------------------------------------------------------------------------------
'* 引数　　：seconds    何秒間止めるか？
'---------------------------------------------------------------------------------------------------
'* 詳細説明：Custom sleep function. Sleep by 0.5s by default.
'* 注意事項：Useful for a quick necessary pause when needed.
'***************************************************************************************************
Public Sub Sleep(Optional seconds As Double = 0.5)
    Const baseUnit As Long = 1000    'ie. millisecs


    sleep2 seconds * baseUnit
    DoEvents
End Sub

'***************************************************************************************************
'* 機能　　：PC起動時からの「経過時間（ミリ秒）」を正確に返します（Timer関数の神互換）
'---------------------------------------------------------------------------------------------------
'* 返り値　：PC起動時からの「経過時間（ミリ秒）」
'---------------------------------------------------------------------------------------------------
'* 詳細説明：これを使う前に、`InitQueryPerformanceFrequency`を呼び出すこと
'***************************************************************************************************
Public Function TimerCounter() As Double
    '1. 今の「振動回数」を取得する
    Dim currentCount As Currency
    Call QueryPerformanceCounter(currentCount)

    '2. 割り算して「秒」にし、1000倍して「ミリ秒（Double型）」にして返す！
    TimerCounter = (CDbl(currentCount) / CDbl(m_Frequency)) * 1000#
End Function

'***************************************************************************************************
'* 機能　　：実行マシンの「1秒間の振動数（周波数）」を取得して記憶します
'***************************************************************************************************
Public Sub InitQueryPerformanceFrequency()
    Call QueryPerformanceFrequency(m_Frequency)
End Sub



'***************************************************************************************************
'                                ■■■ ターゲットフィルター機能 ■■■
'***************************************************************************************************
'* 機能　　：ターゲットフィルターを追加/変更します
'---------------------------------------------------------------------------------------------------
'* 引数　　：targetType     フィルターに足す/変更するDevToolsAgentHostのEnum値
'            exclude        `True`: 除外として扱う
'                           `False`:含むとして扱う
'
'            SourceEntry    フィルター情報が詰まってる元の変数
'***************************************************************************************************
Public Sub addTargetFilter(targetType As DevToolsAgentHost_KType, Optional exclude As Boolean, Optional ByRef SourceEntry As Dictionary)
    '1. 未指定の場合は、このbasのグローバル変数を使用
    If SourceEntry Is Nothing Then Set SourceEntry = m_TargetFilter

    '2. 追加
    SourceEntry(EnumToStringDevToolsAgentHost_KType(targetType)) = exclude
End Sub

'***************************************************************************************************
'* 機能　　：ターゲットフィルターを削除します
'---------------------------------------------------------------------------------------------------
'* 引数　　：targetType     フィルターから削除するDevToolsAgentHostのEnum値
'            SourceEntry    フィルター情報が詰まってる元の変数
'***************************************************************************************************
Public Sub delTargetFilter(targetType As DevToolsAgentHost_KType, Optional ByRef SourceEntry As Dictionary)
    '1. 未指定の場合は、このbasのグローバル変数を使用
    If SourceEntry Is Nothing Then Set SourceEntry = m_TargetFilter

    '2. Enumに紐づく文字列を一旦取得
    Dim tmp As String
    tmp = EnumToStringDevToolsAgentHost_KType(targetType)

    '3. 削除
    If SourceEntry.Exists(tmp) Then SourceEntry.Remove tmp
End Sub

'***************************************************************************************************
'* 機能　　：ターゲットフィルターをリセットします
'---------------------------------------------------------------------------------------------------
'* 引数    ：SourceEntry    フィルター情報が詰まってる元の変数
'***************************************************************************************************
Public Sub resetTargetFilter(Optional ByRef SourceEntry As Dictionary)
    '1. 未指定の場合は、このbasのグローバル変数を使用
    If SourceEntry Is Nothing Then Set SourceEntry = m_TargetFilter

    '2. 全削除
    SourceEntry.RemoveAll
End Sub

'***************************************************************************************************
'* 機能　　：ターゲットフィルター「Target.TargetFilter」を返します
'---------------------------------------------------------------------------------------------------
'* 引数    ：OtherThan      `addTargetFilter`で`exclude:=True`による追加をした場合は、`True`にする必要があります
'            SourceEntry    フィルター情報が詰まってる元の変数
'***************************************************************************************************
Public Function getTargetFilter(Optional OtherThan As Boolean, Optional SourceEntry As Dictionary) As Collection
    '1. 未指定の場合は、このbasのグローバル変数を使用
    If SourceEntry Is Nothing Then Set SourceEntry = m_TargetFilter

    '2. 新規オブジェクト作成
    Set getTargetFilter = New Collection

    '3. Keyごとにループさせ、フィルター情報をCollectionへ格納させる
    Dim DevToolsAgentHost
    Dim FillterInfo As Dictionary
    For Each DevToolsAgentHost In SourceEntry.keys
        '3-1. リストを新規作成
        Set FillterInfo = New Dictionary

        '3-2. 各DevToolsAgentHost値を追加
        FillterInfo.Add "type", DevToolsAgentHost
        If SourceEntry(DevToolsAgentHost) Then FillterInfo.Add "exclude", True

        '3-3. Collectionへ追加
        getTargetFilter.Add FillterInfo
    Next

    '4. 以外モードなら空dicも入れる
    If OtherThan Then getTargetFilter.Add New Dictionary
End Function



'***************************************************************************************************
'                                     ■■■ ログ系 ■■■
'***************************************************************************************************
'* 機能　　：Immediate Window と、任意のフォルダへのログファイル出力を行います
'---------------------------------------------------------------------------------------------------
'* 引数　　：LogLevel_          ログレベル
'            strMsg            本文
'            From              呼び出し元（トレース用）
'            LogFileExtension  ログファイルの拡張子（各 Class の定数を渡す）
'            LogID             オブジェクト識別ID。空なら本文のみ
'            isHeader          True で区切り線付きヘッダー表示
'            doRaiseError      True でログ出力後にエラーを発生させる
'            SaveLogFolderPath ログファイルの保存フォルダ。空ならファイル出力しない
'            RaiseErrorNumber  doRaiseError 時のエラー番号。0 なら `CDPCustomErrorCodes.Protocol`
'---------------------------------------------------------------------------------------------------
'* 注意事項：保存先パスと拡張子は各 Class 側で保持し、この引数へ渡してください
'***************************************************************************************************
Public Sub printMsg(LogLevel_ As LogLevelName, strMsg As String, From As String, LogFileExtension As String, _
    Optional LogID As String, _
    Optional isHeader As Boolean = False, _
    Optional doRaiseError As Boolean = False, _
    Optional SaveLogFolderPath As String, _
    Optional RaiseErrorNumber As Long)

    Dim logName As String, strFormattedMsg As String

    If isHeader Then
        strFormattedMsg = String(100, "-") & vbNewLine & strMsg & vbNewLine & String(100, "-")
    Else
        strFormattedMsg = " | " & LogID & " | " & strMsg
    End If

    If LenB(SaveLogFolderPath) Then
        logName = "log" & UCase(Format(Now, "ddMMMyy")) & LogFileExtension
        If LenB(Dir(SaveLogFolderPath, vbDirectory)) = 0 Then MkDir SaveLogFolderPath
    End If

    With LogControl
        Select Case LogLevel_
            Case LogLevelName.Trace_: .LogTrace strFormattedMsg, From, SaveLogFolderPath, logName
            Case LogLevelName.Debug_: .LogDebug strFormattedMsg, From, SaveLogFolderPath, logName
            Case LogLevelName.info_: .LogInfo strFormattedMsg, From, SaveLogFolderPath, logName
            Case LogLevelName.WARN_: .LogWarn strFormattedMsg, From, SaveLogFolderPath, logName
            Case LogLevelName.ERROR_: .LogError strFormattedMsg, From, SaveLogFolderPath, logName, Err.Number
            Case Else: 'ログ出力無効化
        End Select
    End With

    If doRaiseError Then
        If RaiseErrorNumber = 0 Then RaiseErrorNumber = CDPCustomErrorCodes.Protocol
        Err.Raise RaiseErrorNumber, From, Description:=strMsg
    End If
End Sub

'***************************************************************************************************
'* 機能　　：イミディエイトウィンドウ以外にもデバッグログを出す仕組みを提供します
'---------------------------------------------------------------------------------------------------
'* 詳細説明：例えばクラッシュを引き起こすような試験的なコードを書いたり実行したりする際に役立ちます
'* 注意事項：これを活かすには別途外部ログViewソフトが必要ですが、「https://learn.microsoft.com/ja-jp/sysinternals/downloads/debugview」であればインストール不要で使えます
'***************************************************************************************************
Public Sub DebugPrintEx(StrLog As String)
    OutputDebugString StrPtr(StrLog)
End Sub

'***************************************************************************************************
'* 機能　　：各種グローバル変数をクリアします
'---------------------------------------------------------------------------------------------------
'* 詳細説明：モジュール単位で宣言してるため、明示的なクリア処理をする必要があるときに使います
'***************************************************************************************************
Public Sub ClearGlobalVariables()
    Set LogControl = Nothing
    Set m_TargetFilter = Nothing
End Sub

'***************************************************************************************************
'* 機能　　：このツール独自の追記分のユーザーエージェント文字列を取得します
'---------------------------------------------------------------------------------------------------
'* 詳細説明：得た文字を、本物のユーザーエージェントの末尾に結合して、自前サーバーログフィルタとして、お使い下さい
'***************************************************************************************************
Public Function GetCustomUA() As String
    GetCustomUA = Replace(Application.Name, " ", "") & "-VBA/7.1 (StarterWebScrapingKit)"
End Function



'***************************************************************************************************
'                                 ■■■ 汎用ヘルパー ■■■
'***************************************************************************************************
'* 機能　　：`Set`,`Let`の使い分けを隠蔽します
'---------------------------------------------------------------------------------------------------
'* 詳細説明：VBAは変数への代入時に値型・参照型でLet・Setを使い分ける必要があるため、そこを隠蔽するためのものです。
'            https://qiita.com/nukie_53/items/bde16afd9a6ca789949d#%E5%A4%89%E6%95%B0%E3%81%B8%E4%BB%A3%E5%85%A5
'* 注意事項：本来は`vbDataObject`も考慮するべきだがこのツールでは出現しないため、`IsObject`で簡易化
'***************************************************************************************************
Public Property Let SetVar(ByRef outVariable As Variant, ByRef inExpression As Variant)
    If IsObject(inExpression) Then
        Set outVariable = inExpression
    Else
        Let outVariable = inExpression
    End If
End Property
