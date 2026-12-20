VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} WebView2Form 
   Caption         =   "WebView2Demo"
   ClientHeight    =   8295.001
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   15000
   OleObjectBlob   =   "WebView2Form.frx":0000
   StartUpPosition =   1  'オーナー フォームの中央
End
Attribute VB_Name = "WebView2Form"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'***************************************************************************************************
'                         ユーザーフォームに本物のWebView2埋め込みます
'                               テンプレートの参考にどうぞ
'***************************************************************************************************
Option Explicit



'***************************************************************************************************
'                               ■■■ 必要なWindowsAPI定義 ■■■
'***************************************************************************************************
Private Declare PtrSafe Function FindWindow Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As LongPtr
Private Declare PtrSafe Function GetWindowLongPtr Lib "user32" Alias "GetWindowLongPtrA" (ByVal hWnd As LongPtr, ByVal nIndex As Long) As LongPtr
Private Declare PtrSafe Function SetWindowLongPtr Lib "user32" Alias "SetWindowLongPtrA" (ByVal hWnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As LongPtr) As LongPtr



'***************************************************************************************************
'                               ■■■ 制御に必要な変数定義 ■■■
'***************************************************************************************************
'制御のコアとなるオブジェクト
Private fWebView2               As CDPCoreViaWebView2
Private WithEvents fCDPEvent    As CDPCore      '非同期イベント処理用
Attribute fCDPEvent.VB_VarHelpID = -1
Private fCDPContext             As CDPContext   'タブ情報

'自身の各ハンドルを保存する変数
Private myFormHwnd          As LongPtr
Private myWebView2FrameHwnd As LongPtr

'Frame系
Private WebView2Frame   As Object   'フレーム本体
Private RightMargin     As Long     '右側マージン
Private BottomMargin    As Long     '下側マージン



'***************************************************************************************************
'                              ■■■ ウィンドウスタイルの定数 ■■■
'***************************************************************************************************
Private Const GWL_STYLE         As Long = -16
Private Const WS_THICKFRAME     As Long = &H40000 'サイズ変更枠
Private Const WS_MAXIMIZEBOX    As Long = &H10000 '最大化ボタン
Private Const WS_MINIMIZEBOX    As Long = &H20000 '最小化ボタン



'***************************************************************************************************
'                                 ■■■ 簡易起動メソッド ■■■
'***************************************************************************************************
'* 機能　　：WebView2のサイズをFrame内ににピッタリはめ込む処理をします
'---------------------------------------------------------------------------------------------------
'* 返り値  ：クラスモジュール - CDPBrowser
'* 引数    ：SwitchUser WebView2の利用ユーザー名
'---------------------------------------------------------------------------------------------------
'* 注意事項：・フォーム表示までは行いません。bas側で`.show`をしてください
'            ・CDP/WebView2操作は、property経由でやるのが基本とします
'            ・`EnvironmentOptions`系は、このプロシージャを呼び出す前に設定して下さい
'***************************************************************************************************
Friend Function StartCDPModeWebView2(Optional SwitchUser As String) As CDPBrowser
    '1. 第2引数が設定されてる場合、新しい設定オプションオブジェクトとして反映させる。※レースコンディション対策
    Dim SimpleInitOptions As BrowserCapabilities
    If StrPtr(SwitchUser) Then
        Set SimpleInitOptions = New BrowserCapabilities
    Else
        Set BrowserCapabilities = Nothing                   '念のため、古い情報を破棄。※起動失敗時に備える
        Set SimpleInitOptions = BrowserCapabilities
        SwitchUser = SimpleInitOptions.Set_UserDataDirName  '省略時は、シート側を反映
    End If

    '2. 引数から、簡易初期設定を行う
    SimpleInitOptions.Set_UserDataDirName = SwitchUser

    '3. WebView2の追加起動引数準備
    fWebView2.EnvironmentOptions.Set_AdditionalBrowserArguments = SimpleInitOptions.Set_AdditionalBrowserArguments

    '4. WebView2を起動
    fWebView2.OpenWebView2AndConnectCDP SimpleInitOptions, myWebView2FrameHwnd

    '5. サイズをセット
    AdjustEdgeSize

    '6. 可視化
    SwitchVisible.value = True
    fWebView2.Visible = True

    '7. WebView2モードとして設定
    ReattachOptions.Set_WebView2Mode(fWebView2) = SwitchUser

    '8. このUserForm内用の、非同期イベント処理に備える
    '※WebView2は少し特殊なポジションなので、`Core`側のイベントとして、受け取る
    Set fCDPEvent = ReattachOptions.ClsGet_CDPCore

    '9. タブ接続まで行い、UserForm内用の`CDPContext`オブジェクトに残す
    Set StartCDPModeWebView2 = New CDPBrowser: StartCDPModeWebView2.reattach ReattachOptions
    Set fCDPContext = StartCDPModeWebView2.getTab(setMain:=True, Url:=EmptyPageName)
End Function



'***************************************************************************************************
'                                       ■■■ サイズ変更 ■■■
'***************************************************************************************************
'* 機能　　：WebView2のサイズをFrame内ににピッタリはめ込む処理をします
'---------------------------------------------------------------------------------------------------
'* 詳細説明：係数 1.333 は ポイント(VBA) → ピクセル(API) の標準的な変換レートにより、変換してリサイズします
'* 注意事項：画面のDPI設定によってはズレる場合があるので、微調整してください
'***************************************************************************************************
Private Sub AdjustEdgeSize()
    ' 【設定】 堀（外周の余白）のサイズをポイント単位で指定します
    Const PointToPixel  As Double = 1.3333

    ' Frameの幅と高さを、UserFormの内部サイズから余白を引いた値にする
    Dim tmp As Long

    tmp = Me.InsideWidth - RightMargin - WebView2Frame.Left
    If tmp >= 0 Then WebView2Frame.Width = tmp

    tmp = Me.InsideHeight - BottomMargin - WebView2Frame.Top
    If tmp >= 0 Then WebView2Frame.height = tmp


    ' --- 第2段階：APIの世界（EdgeをFrameに追従させる） ---
    ' Frameのサイズ（ポイント）を、API用のピクセルに変換（係数1.333）
    ' ※DPI設定によっては 1.333 以外（例：1.25 等）になる場合がありますが、標準はこれです。
    Dim pxWidth As Long
    Dim pxHeight As Long
    pxWidth = WebView2Frame.InsideWidth * PointToPixel
    pxHeight = WebView2Frame.InsideHeight * PointToPixel

    ' APIを使って、WebView2のウィンドウをFrameの左上(0,0)にピッタリはめ込む！
    ' (Frameの中にSetParentされているので、0,0はFrameの左上を意味します)
    If fWebView2.isAvailability Then fWebView2.Resize pxWidth, pxHeight
End Sub

Private Sub UserForm_Resize()
    AdjustEdgeSize
End Sub



'***************************************************************************************************
'                                       ■■■ 機能面 ■■■
'***************************************************************************************************
'---------------------------------------------------------------------------------------------------
' [ SECTION ] `Userform`自身の機能
'---------------------------------------------------------------------------------------------------
'***************************************************************************************************
'* 機能　　：ボタン押下時、テキストボックスに入力したURLにページ遷移します
'***************************************************************************************************
Private Sub navigateButton_Click()
    If LenB(Me.TextURLBox.Text) = 0 Then Exit Sub
    fCDPContext.navigate Me.TextURLBox.Text
End Sub

'***************************************************************************************************
'* 機能　　：ブラウザを描画するかの切り替えが発生します
'***************************************************************************************************
Private Sub SwitchVisible_Click()
    fWebView2.Visible = SwitchVisible.value
End Sub

'---------------------------------------------------------------------------------------------------
' [ SECTION ] 制御用オブジェクト
'---------------------------------------------------------------------------------------------------
'***************************************************************************************************
'* 機能　　：このUserFormの持つ、WebView2のコアプロパティを提供します
'***************************************************************************************************
Property Get ThisWebView2() As CDPCoreViaWebView2
    Set ThisWebView2 = fWebView2
End Property

'***************************************************************************************************
'* 機能　　：このUserFormの持つ、CDPContextオブジェクトを提供します
'***************************************************************************************************
Property Get ThisCDPContext() As CDPContext
    Set ThisCDPContext = fCDPContext
End Property



'***************************************************************************************************
'                        ■■■ このUserForm用のCDP非同期イベント処理 ■■■
'***************************************************************************************************
Private Sub fCDPEvent_CDPContextEvent(methodName As String, RawJson As String, sessionID As String)
    '1. このコンテキスト(タブ)クラスで設定中の`SessionId`以外も即抜け
    If fCDPContext.CurrentSessionID <> sessionID Then Exit Sub

    '2. 処理したい対象の非同期イベント名を、各Case に記述してください。
    Select Case methodName
        Case "○○.△△"

        Case "□□.◇◇"

        Case Else
            Exit Sub

    End Select

    '基本的には、`Case`内完結が望ましいですが、必要に応じて、下準備や後始末要因で、非同期イベントの処理前後であっても、コードを記述していただいて構いません。

End Sub

Private Sub fCDPEvent_CDPBrowserEvent(methodName As String, RawJson As String)
    '------------------ 1. 各種非同期イベントの処理 ------------------
    Dim tmp As BiDiCDPJConv
    Select Case methodName
        Case "Target.targetInfoChanged"
            '1-1. 自分の`targetId`か確認し、そうであれば、ウィンドウタイトル更新
            '※SPA遷移では効果はありません
            Set tmp = BiDiCDPJConv.Parse(RawJson).NodeKey("params").NodeKey("targetInfo")
            If tmp.StringKey("targetId") = fCDPContext.CurrentTargetID Then
                'ウィンドウタイトルを変更
                Me.Caption = tmp.StringKey("title")

                'ウィンドウタイトルを変更すると何故か、ウィンドウスタイルがリセットされるため、再設定する
                Dim currentStyle As LongPtr
                currentStyle = GetWindowLongPtr(myFormHwnd, GWL_STYLE)
                SetWindowLongPtr myFormHwnd, GWL_STYLE, currentStyle Or WS_THICKFRAME Or WS_MAXIMIZEBOX Or WS_MINIMIZEBOX
            End If
    End Select
End Sub



'***************************************************************************************************
'                                 ■■■ 初期化/後始末 ■■■
'***************************************************************************************************
'* 機能　　：操作に必要なハンドル情報を取得します
'***************************************************************************************************
Private Sub UserForm_Initialize()
    '1. このUserForm自体のウィンドウハンドルを取得する
    ' （"ThunderDFrame" はExcel UserFormのクラス名です）
    myFormHwnd = FindWindow("ThunderDFrame", Me.Caption)

    '2. 現在のスタイルを取得し、このUserFormにリサイズ機能を追加
    Dim currentStyle As LongPtr
    currentStyle = GetWindowLongPtr(myFormHwnd, GWL_STYLE)
    SetWindowLongPtr myFormHwnd, GWL_STYLE, currentStyle Or WS_THICKFRAME Or WS_MAXIMIZEBOX Or WS_MINIMIZEBOX

    '3. 動的に Frame を召喚して変数に入れる！
    '※引数: (ProgID, コントロール名, 可視フラグ)
    '※Accessでは、静的Frame配置に対応してないため、コードの共通化に伴い、動的追加として改修しました
    Const FrameObjectName As String = "WebView2Frame"
    myWebView2FrameHwnd = Me.Controls.Add("Forms.Frame.1", FrameObjectName, True).[_GethWnd]    'Frameを生成しここではまず、ハンドル情報を取り出す
    Set WebView2Frame = Me.Controls(FrameObjectName)                                            'ここで改めて、Frameオブジェクトを取り出す

    '4. 位置・サイズ・見た目を自由に設定！
    With WebView2Frame
        '4-1. 左上位置を設定
        .Left = 48
        .Top = 60

        '4-2. 大きさを設定
        .Width = Me.Width - 100
        .height = Me.height - 110

        '4-3. ブラウザ画面と一体化させるためのデザイン調整
        .Caption = ""                           ' 余計なタイトル文字を消す
        .BorderStyle = 0                        ' fmBorderStyleNone（枠線を消す）
        .SpecialEffect = 0                      ' fmSpecialEffectFlat（立体感を消してフラットに）
    End With

    '5. フレームの右下マージン計算
    RightMargin = Me.InsideWidth - WebView2Frame.Width - WebView2Frame.Left
    BottomMargin = Me.InsideHeight - WebView2Frame.height - WebView2Frame.Top

    '6. WebView2のコアオブジェクトを初期化
    Set fWebView2 = New CDPCoreViaWebView2
End Sub

Private Sub UserForm_Terminate()
    'テーブルから、接続情報を削除
    fCDPContext.ThisCDPBrowser.CloseBrowser

    '各種オブジェクトを解放
    Set fCDPEvent = Nothing
    Set fCDPContext = Nothing
    Set fWebView2 = Nothing
End Sub
