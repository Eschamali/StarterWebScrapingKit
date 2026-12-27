VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "BrowserCapabilities"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'==============================================================================================================
'             指定Classにある`OpenBrowser`系メソッドの引数に渡す、ブラウザ起動時のオプション設定オブジェクトです。
'                       いわゆる、使い切り[ワンショット]的な扱いです。
'       最終到達地点である`CDPCore/CDPCoreViaWebSocket.OpenBrowserAndConnectCDP`にて、`Nothing`によるワンショット仕様にしてます。
'
'  ・各設定の既定値は、`Class_Initialize`にて、設定シートから読み取ります
'  ・既定値を変えたい場合は、`Set_○○`プロパティで上書きしてください
'  ・`m_WebView2Core`に有効なオブジェクトがあったらそれを最優先デバック経路として扱います
'
'  仕組み上、下記の2通りとなります
'  ・`Set`始まり    ：ユーザー側
'  ・`ClsSet_`始まり：Class内都合による動的設定
'==============================================================================================================
Option Explicit



'***************************************************************************************************
'                                 ■■■ 各種クラス変数 ■■■
'***************************************************************************************************
'---------------------------------------------------------------------------------------------------
' [ SECTION ] 全てのプロトコルコア機能
'---------------------------------------------------------------------------------------------------
Private m_CDPCore               As CDPCore
Private m_WebDriverBiDiCore     As WebDriverBiDiCore

'---------------------------------------------------------------------------------------------------
' [ SECTION ] 初期ブラウザ起動に関する設定。起動引数編
'---------------------------------------------------------------------------------------------------
Private m_CustomChromiumPath    As String       'カスタムブラウザのexeフルパス。※空なら`UseBrowserPreset`に従って別途判定が必要
Private m_UserDataDirName       As String       '`--user-data-dir`につけるユーザーディレクトリ名。識別名称としても使う
Private m_AddArguments          As String       '追加の起動引数
Private m_UseBrowserPreset      As Long         '使用するブラウザ種別
Private m_UseWebSocket          As Boolean      '`True`：WebSocket(Port)通信 / `False`：Pipe通信
Private m_StartWindowMode       As WinState     '初期起動ウィンドウ状態
Private m_StartURL              As String       '`--app`につけるURL
Private m_SplashScreenMode      As Boolean      '`True`で、`--app`に渡すURLがスプラッシュ画面としてかっこよくなる

'---------------------------------------------------------------------------------------------------
' [ SECTION ] 初期ブラウザ起動に関する設定。`Preferences`ファイル編
'---------------------------------------------------------------------------------------------------
Private m_UserChangePreferences As Dictionary   '設定変更情報をJson-Dictionary化したもの。`Nothing`の場合は、変更なし扱い。「全部設定を消す」という意味ではないので注意

'---------------------------------------------------------------------------------------------------
' [ SECTION ] chromium-bidi関する設定
'---------------------------------------------------------------------------------------------------
Private m_ViewTab_BiDiCDPMapper     As Boolean      '`BiDi-CDP Mapper`のコンソールタブを表示するか
Private m_ViewDebugLogForBiDiMapper As Boolean      'Mapper内部のデバッグログを記録するか
Private m_sessionCapabilityResponse As Dictionary   'BiDi始動時の挙動を決めます

'---------------------------------------------------------------------------------------------------
' [ SECTION ] WebView2関する設定
'---------------------------------------------------------------------------------------------------
Private m_WebView2Core          As CDPCoreViaWebView2   'WebView2を動かすのに必要なポインター群
Private m_WebView2AttachHwnd    As LongPtr              'WebView2を貼り付けるウィンドウハンドル先番号

'---------------------------------------------------------------------------------------------------
' [ SECTION ] その他の設定
'---------------------------------------------------------------------------------------------------
Private m_EnableUserAgentOverride   As Boolean  'このツール独自のユーザーエージェントを刻印するか



'***************************************************************************************************
'                                 ■■■ 設定メソッド ■■■
'***************************************************************************************************
'---------------------------------------------------------------------------------------------------
' [ SECTION ] 初期ブラウザ起動に関する設定。起動引数編
'---------------------------------------------------------------------------------------------------
Property Let Set_CustomChromiumPath(FullPath As String)
    m_CustomChromiumPath = FullPath
End Property

Property Let Set_UserDataDirName(UserName As String)
    m_UserDataDirName = UserName
End Property

Property Let Set_AdditionalBrowserArguments(Arguments As String)
    m_AddArguments = Arguments
End Property

Property Let Set_UseBrowserPreset(Preset As Long)
    m_UseBrowserPreset = Preset
End Property

Property Let Set_UseWebSocket(Flag As Boolean)
    m_UseWebSocket = Flag
End Property

Property Let Set_StartWindowMode(mode As WinState)
    m_StartWindowMode = mode
End Property

Property Let Set_StartURL(Url As String)
    m_StartURL = Url
End Property

Friend Property Let ClsSet_SplashScreenMode(Flag As Boolean)
    m_SplashScreenMode = Flag
End Property

'---------------------------------------------------------------------------------------------------
' [ SECTION ] 初期ブラウザ起動に関する設定。`Preferences`ファイル編
'---------------------------------------------------------------------------------------------------
Property Set SetPreferences(ConfigJson As Dictionary)
    Set m_UserChangePreferences = ConfigJson
End Property

'***************************************************************************************************
'* 機能　　：`WebDriver`が使用してる既定設定情報としてセットします
'---------------------------------------------------------------------------------------------------
'* ソース  ：https://source.chromium.org/chromium/chromium/src/+/main:chrome/test/chromedriver/chrome/preferences.txt
'---------------------------------------------------------------------------------------------------
'* 注意事項：・完全なAsIsではありません。公式の内容はそのまま残した上で、現行のChromiumでも本来の意図どおり機能するように、
'              現行の設定名を追記(リカバリー)しています
'            ・公式側の下記2つは旧設定名のままのため、現行の設定名を補っています
'                `profile.password_manager_enabled`(現行では未登録) → `credentials_enable_service`
'                `autofill.enabled`(現行では非推奨)                 → `autofill.profile_enabled`、`autofill.credit_card_enabled`
'            ・`WebDriver`は起動引数`enable-automation`も必ず付けるため、パスワード保存の確認はそちら側で抑止されます。
'              このツールでは任意の引数なので、付けない場合でも抑止できるように`Preferences`側で補います
'***************************************************************************************************
Public Sub SetPreferences_PresetWebDriver()
    '1. 公式の`preferences.txt`(AsIs)
    Set m_UserChangePreferences = WebJsonConverter.Parse("{""alternate_error_pages"":{""enabled"":false},""autofill"":{""enabled"":false},""browser"":{""check_default_browser"":false},""distribution"":{""import_bookmarks"":false,""import_history"":false,""import_search_engine"":false,""make_chrome_default_for_user"":false,""skip_first_run_ui"":true},""dns_prefetching"":{""enabled"":false},""profile"":{""content_settings"":{""pattern_pairs"":{""https://*,*"":{""media-stream"":{""audio"":""Default"",""video"":""Default""}}}},""default_content_settings"":{""geolocation"":1,""mouselock"":1,""notifications"":1,""popups"":1,""ppapi-broker"":1},""default_content_setting_values"":{""geolocation"":1},""password_manager_enabled"":false},""safebrowsing"":{""enabled"":false},""search"":{""suggest_enabled"":false},""translate"":{""enabled"":false}}").value

    '2. 現行の設定名でリカバリー
    m_UserChangePreferences("credentials_enable_service") = False           'パスワードを保存するかの確認
    m_UserChangePreferences("autofill")("profile_enabled") = False          '住所等の自動入力
    m_UserChangePreferences("autofill")("credit_card_enabled") = False      'クレジットカードの自動入力
End Sub

'---------------------------------------------------------------------------------------------------
' [ SECTION ] chromium-bidi関する設定
'---------------------------------------------------------------------------------------------------
Property Let SetBiDi_ViewTab_BiDiCDPMapper(Flag As Boolean)
    m_ViewTab_BiDiCDPMapper = Flag
End Property

Property Let SetBiDi_ViewDebugLogForBiDiCDPMapper(Flag As Boolean)
    m_ViewDebugLogForBiDiMapper = Flag
End Property

Property Set SetBiDi_SessionCapabilitiesRequest(cap As Dictionary)
    Set m_sessionCapabilityResponse = cap
End Property

'---------------------------------------------------------------------------------------------------
' [ SECTION ] WebView2関する設定
'---------------------------------------------------------------------------------------------------
Property Set SetWebView2Mode(WebView2Object As CDPCoreViaWebView2)
    Set m_WebView2Core = WebView2Object
End Property

Property Let SetWebView2_AttachHwnd(WindowHwnd As LongPtr)
    m_WebView2AttachHwnd = WindowHwnd
End Property

'---------------------------------------------------------------------------------------------------
' [ SECTION ] その他の設定
'---------------------------------------------------------------------------------------------------
Property Let Set_EnableUserAgentOverride(Flag As Boolean)
    m_EnableUserAgentOverride = Flag
End Property



'***************************************************************************************************
'                               ■■■ 処理側が読み取るメソッド ■■■
'***************************************************************************************************
Friend Property Get ClsGet_CDPCore() As CDPCore
    '呼ばれるまで実体化させないようにし、初期化後は同じオブジェクトポインターとして振る舞う
    If m_CDPCore Is Nothing Then Set m_CDPCore = New CDPCore
    Set ClsGet_CDPCore = m_CDPCore
End Property

Friend Property Get ClsGet_WebDriverBiDiCore() As WebDriverBiDiCore
    '呼ばれるまで実体化させないようにし、初期化後は同じオブジェクトポインターとして振る舞う
    If m_WebDriverBiDiCore Is Nothing Then Set m_WebDriverBiDiCore = New WebDriverBiDiCore
    Set ClsGet_WebDriverBiDiCore = m_WebDriverBiDiCore
End Property

Friend Property Get SetWebView2Mode() As CDPCoreViaWebView2
    Set SetWebView2Mode = m_WebView2Core
End Property

Friend Property Get SetWebView2_AttachHwnd() As LongPtr
    SetWebView2_AttachHwnd = m_WebView2AttachHwnd
End Property

Friend Property Get Set_CustomChromiumPath() As String
    Set_CustomChromiumPath = m_CustomChromiumPath
End Property

Friend Property Get Set_UserDataDirName() As String
    Set_UserDataDirName = m_UserDataDirName
End Property

Friend Property Get Set_AdditionalBrowserArguments() As String
    '1. もし、WebDriverBiDi(BiDi-CDP Mapper)を利用するモードなら、専用のパッチ引数を追加する
    '※https://chromium.googlesource.com/chromium/src/+/f6f5874c8ec33cf232b4fd7aa921fd3ed0e0e7a5　に準拠
    Dim tmp As String
    If m_WebDriverBiDiCore Is Nothing Then
        tmp = m_AddArguments
    Else
        tmp = m_AddArguments & " --disable-background-timer-throttling"
    End If

    '2. 追加起動引数を返却
    Set_AdditionalBrowserArguments = tmp
End Property

Friend Property Get Set_UseBrowserPreset() As Long
    Set_UseBrowserPreset = m_UseBrowserPreset
End Property

Friend Property Get Set_UseWebSocket() As Boolean
    Set_UseWebSocket = m_UseWebSocket
End Property

Friend Property Get Set_StartWindowMode() As WinState
    Set_StartWindowMode = m_StartWindowMode
End Property

Friend Property Get Set_StartURL() As String
    Set_StartURL = m_StartURL
End Property

Friend Property Get ClsSet_SplashScreenMode() As Boolean
    ClsSet_SplashScreenMode = m_SplashScreenMode
End Property

Friend Property Get SetPreferences() As Dictionary
    Set SetPreferences = m_UserChangePreferences
End Property

Friend Property Get SetBiDi_ViewTab_BiDiCDPMapper() As Boolean
    SetBiDi_ViewTab_BiDiCDPMapper = m_ViewTab_BiDiCDPMapper
End Property

Friend Property Get SetBiDi_ViewDebugLogForBiDiCDPMapper() As Boolean
    SetBiDi_ViewDebugLogForBiDiCDPMapper = m_ViewDebugLogForBiDiMapper
End Property

Friend Property Get SetBiDi_SessionCapabilitiesRequest() As Dictionary
    Set SetBiDi_SessionCapabilitiesRequest = m_sessionCapabilityResponse
End Property

Friend Property Get Set_EnableUserAgentOverride() As Boolean
    Set_EnableUserAgentOverride = m_EnableUserAgentOverride
End Property



'***************************************************************************************************
'                               ■■■ 初期化と後始末 ■■■
'***************************************************************************************************
'* 機能　　：設定シートの各セルから設定値を取得し、既定値として適用します
'***************************************************************************************************
Private Sub Class_Initialize()
    Const FromProcedureName As String = "BrowserCapabilities.Class_Initialize"


    '1. 既定値を取得
    With ShSetting01_StartBrowser
        '1-1. 初期ブラウザ起動に関する設定
        m_CustomChromiumPath = .GetSettingCDP(SettingCDP.CustomChromiumPath, FromProcedureName)
        m_UserDataDirName = .GetSettingCDP(SettingCDP.UserDataDirName, FromProcedureName)
        m_AddArguments = .GetSettingCDP(SettingCDP.AdditionalBrowserArguments, FromProcedureName)
        m_UseBrowserPreset = .GetSettingCDP(SettingCDP.UseBrowserPreset, FromProcedureName)
        m_UseWebSocket = .GetSettingCDP(SettingCDP.UseWebSocket, FromProcedureName)
        m_StartWindowMode = .GetSettingCDP(SettingCDP.StartWindowMode, FromProcedureName)

        '1-2. chromium-BiDiの設定
        m_ViewDebugLogForBiDiMapper = .GetSettingCDP(SettingCDP.ViewDebugLogForBiDiCDPMapper, FromProcedureName)
        m_ViewTab_BiDiCDPMapper = .GetSettingCDP(SettingCDP.ViewTab_BiDiCDPMapper, FromProcedureName)

        '1-3. その他
        m_EnableUserAgentOverride = .GetSettingCDP(SettingCDP.EnableUserAgentOverride, FromProcedureName)
    End With

    '2. 共通設定を適用
    CDPHelpers.InitQueryPerformanceFrequency    '実行マシンの「1秒間の振動数（周波数）」を取得して、bas側で記憶し、各種タイムアウト判定準備をする
End Sub

Private Sub Class_Terminate()
    '念のため、明示的に破棄
    Set m_CDPCore = Nothing
    Set m_WebDriverBiDiCore = Nothing
End Sub
