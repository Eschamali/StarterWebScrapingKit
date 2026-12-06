VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "WebDriverBiDiCore"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'==============================================================================================================
'               Automating Chromium-Based Browsers with WebDriverBiDi API and VBA
'--------------------------------------------------------------------------------------------------------------
' WebDriver BiDiの低レベル通信を担うクラス。
' CDPContext経由でBiDiマッパーを実行し、BiDiコマンドの送受信・イベント取得を行います。
' `RaiseEvent`を利用した`CDPCore.cls`→`WebDriverBiDiCore.cls`→`WebDriverBiDiMode.cls`といった連鎖で成り立ってます
' `CDPCore.cls`をベースに処理ロジックを実装しており、軽量化してます
'==============================================================================================================
Option Explicit



'***************************************************************************************************
'                                   ■■■ 各種定数 ■■■
'***************************************************************************************************
'「BiDi-CDP Mapper」に関する情報
Private Const ThisClassName As String = "WebDriverBiDiCore"             'ログのトレース用
Private Const MapperURL     As String = EmptyPageName & "#" & ThisClassName  '`BiDi-CDP Mapper`の目印URL
Private Const BiDiResDebug  As String = "sendDebugMessage"              '`BiDi-CDP Mapper`内のJSがデバッグ情報を返す際の関数名(chromium-bidi\src\bidiServer\MapperCdpConnection.ts に基づく名称)
Private Const BiDiResMain   As String = "sendBidiResponse"              '`BiDi-CDP Mapper`内のJSが結果を返す際の関数名        (chromium-bidi\src\bidiServer\MapperCdpConnection.ts に基づく名称)
Private Const BiDiSend      As String = "onBidiMessage"                 '`BiDi-CDP Mapper`へコマンド送信する際の関数名        (chromium-bidi\src\bidiTab\bidiTab.ts#L45)



'***************************************************************************************************
'                                   ■■■ イベント定義 ■■■
'***************************************************************************************************
'BiDiレスポンスの種類に応じた発信機
Public Event detectionBiDiEvent(methodName As String, RawJson As String)    '非同期イベント
Public Event detectionBiDiID(id As Long, RawJson As String)                 'BiDiコマンド結果

'コマンドIDリセットサイン
Public Event ResetCommandID()



'***************************************************************************************************
'                                   ■■■ 各種クラス変数 ■■■
'***************************************************************************************************
'ブラウザ制御コアクラスオブジェクト
Private WithEvents m_CDPCore    As CDPCore      'イベント受け取りオブジェクト
Attribute m_CDPCore.VB_VarHelpID = -1
Private m_CDPBrowser            As CDPBrowser   'ブラウザ操作用
Private WebDriverBiDi_mapperTab As CDPContext   'BiDi-CDP Mapper 操作用タブ
Private DirectWebDriverBiDiMode As Boolean      'WebDriverBiDiプロトコルとして扱うかのスイッチング

'「BiDi-CDP Mapper」のデバッグ設定状況
Private Type StateDebug
    ViewDebugTab        As Boolean      '「BiDi-CDP Mapper is controlling this tab」といったデバックタブ画面を表示するか？※非表示でも、「edge://inspect/#other」で存在確認はできます。
    DiagnosticLog       As Boolean      '「BiDi-CDP Mapper」内の診断ログ情報を出力するか
End Type
Private BiDiDebug As StateDebug

'その他
Private m_LogID      As String
Private m_Shutdown   As Boolean         '`CloseHandleBrowser`を呼んだことによるもう使えないフラグみたいなもの。恒久的とする



'***************************************************************************************************
'                              ■■■ ブラウザ起動関連処理 ■■■
'***************************************************************************************************
'* 機能　　：「BiDi-CDP Mapper」を付けた状態で、ブラウザに対する所定の起動引数をつけて起動させます
'---------------------------------------------------------------------------------------------------
'* 返り値　：起動時の初期URL
'* 引数　　：caps              ブラウザ起動時のオプション設定オブジェクト。ワンショットで、最終的に`Nothing`になります
'---------------------------------------------------------------------------------------------------
'* 機能説明：・BiDiマッパーのスクリプトをExcelテーブルから読み込み、対象のコンテキストで実行可能にします。
'            ・新規立ち上げ用に使い、セッション確立まで担います。
'***************************************************************************************************
Friend Function OpenBrowserAndConnectBiDi(caps As BrowserCapabilities) As String
    '1. プロトコルコアオブジェクトを受けとる
    Set m_CDPCore = caps.ClsGet_CDPCore

    '2. 起動後に使う設定値を確保
    BiDiDebug.ViewDebugTab = caps.SetBiDi_ViewTab_BiDiCDPMapper
    BiDiDebug.DiagnosticLog = caps.SetBiDi_ViewDebugLogForBiDiCDPMapper

    '3. 引数から設定を適用し、まずはCDP-browserとして起動
    Set m_CDPBrowser = New CDPBrowser
    OpenBrowserAndConnectBiDi = m_CDPBrowser.OpenBrowser(caps)

    '4. `BiDi-CDP Mapper`用のタブを新規で、用意します
    newTabForBiDi

    '5. `BiDi-CDP Mapper`を始動させます
    StartBiDiCDPMapper
End Function

'***************************************************************************************************
'* 機能　　：新規タブにて、`BiDi-CDP Mapper`環境を準備します
'---------------------------------------------------------------------------------------------------
'* 引数　　：UserName   Excelに記録させるメインセッション情報のユーザー名
'---------------------------------------------------------------------------------------------------
'* 注意事項：・各パラメータは、`chromium-bidi\src\bidiServer\MapperCdpConnection.ts`に準拠してます
'            ・普通の新しいタブOpenとは別の手法を用いるため、`CDPBrowser - newtab`とは別のプロシージャで用意します
'***************************************************************************************************
Private Sub newTabForBiDi()
    Const FromProcedureName As String = ThisClassName & ".newTabForBiDi"


    '1. BiDi用に、各種パラメータ運用
    Dim params As New Dictionary
    params.Add "url", MapperURL     '目印用のURLを付与
    params.Add "background", True   'フォアグランドさせない
    If Not (BiDiDebug.ViewDebugTab) Then params.Add "hidden", Not (BiDiDebug.ViewDebugTab)  'タブを見せないか？

    With m_CDPBrowser
        '2. そのパラメータで、新しいタブを開き、`targetId`を取得
        Dim tabId As String
        tabId = .ExecuteCDP("Target.createTarget", params).StringKey("targetId")

        '3. 得た`targetId`に対して、JavaScriptによるCDP制御の許可を与える
        params.RemoveAll
        params.Add "bindingName", "cdp"
        params.Add "targetId", tabId
        params.Add "inheritPermissions", True
        .ExecuteCDP "Target.exposeDevToolsProtocol", params

        '4. 得た`targetId`で、`sessionId`を取得
        Dim sessionID As String
        sessionID = .attachToTab(tabId)
    End With

    '5. このクラス内で用意してる`WebDriverBiDi_mapperTab`にいくつか情報を渡す
    Set WebDriverBiDi_mapperTab = New CDPContext
    With WebDriverBiDi_mapperTab
        '5-1. アクティブなプロトコルオブジェクトを渡す
        .Init m_CDPBrowser, m_CDPCore

        '5-2. 先ほど得た`sessionId`を渡す
        '内部で以下のフローが行われます
        '- `Target.getTargetInfo`で、ステータスを更新
        .CurrentSessionID = sessionID
    End With

    '6. Excelに、BiDiMapperTab情報を記録してメイン化しておく
    With ShSetting01_StartBrowser
        '6-1. リアタッチを想定して、既存のメインBiDi-context情報を上書きしないように予め、MainBiDi-Context情報を取り出しておく
        Dim BiDiMapperInfo As Dictionary
        Set BiDiMapperInfo = .TableBrowserContext(Me.CurrentUserName, FromProcedureName)

        '6-2. 記録準備
        If BiDiMapperInfo Is Nothing Then
            '新規に用意
            Set BiDiMapperInfo = New Dictionary
            BiDiMapperInfo.Add "sessionID", sessionID
            BiDiMapperInfo.Add "targetID", tabId
            BiDiMapperInfo.Add "BiDi-context", vbNullString  'この時点ではまだ、メインBiDi-context情報は確定できないので、枠だけ用意
        Else
            '取れた場合は既に`BiDi-context`Keyはあるので、CDP情報だけ上書き
            BiDiMapperInfo("sessionID") = sessionID
            BiDiMapperInfo("targetID") = tabId
        End If

        '6-3. 実際に記録
        Set .TableBrowserContext(Me.CurrentUserName, FromProcedureName) = BiDiMapperInfo
    End With

    '7. ログ化
    printMsg Debug_, "Ready `BiDi-CDP Mapper`... (ViewTab: " & BiDiDebug.ViewDebugTab & ")", FromProcedureName
End Sub

'***************************************************************************************************
'* 機能　　：`BiDi-CDP Mapper`を始動させます
'---------------------------------------------------------------------------------------------------
'* 注意事項：各パラメータは、`chromium-bidi\src\bidiServer\MapperCdpConnection.ts`に準拠してます
'***************************************************************************************************
Private Sub StartBiDiCDPMapper()
    Const FromProcedureName As String = ThisClassName & ".StartBiDiCDPMapper"


    '1. JSからVBAへ返す経路を設定
    Call BiDiResponseBiding

    'タブ単位実行
    With WebDriverBiDi_mapperTab
        '2. パースしたJavaScript - mapperTab.js をブラウザ上で実行
        .jsEval ShLibrary01_JS.TableMapperTabJS

        '3. ブートストラップ（初期化）JSの実行
        .jsEval "window.runMapperInstance('" & .CurrentTargetID & "')"
    End With

    printMsg Debug_, "`BiDi-CDP Mapper` has been launched", FromProcedureName
End Sub

'***************************************************************************************************
'* 機能　　：BiDiからの結果やデバッグログを受け取るためのマッピング処理を行います
'---------------------------------------------------------------------------------------------------
'* 注意事項：・`CDPContext`を`New`してからご利用ください
'            ・各パラメータは、`chromium-bidi\src\bidiServer\MapperCdpConnection.ts`に準拠してます
'            ・SessionIDが変わるたびにこれを行わないと、`BiDi-CDP Mapper`は生きてるのに、コマンドのやり取りが出来ない問題が起こります
'***************************************************************************************************
Private Sub BiDiResponseBiding()
    Const FromProcedureName As String = ThisClassName & ".BiDiResponseBiding"


    'タブ単位実行
    Dim paramsCDP As New Dictionary
    With WebDriverBiDi_mapperTab
        '1. JSからVBAへ、BiDiコマンドの結果/イベント payload を返す経路を設定
        paramsCDP.Add "name", BiDiResMain
        .ExecuteCDP "Runtime.addBinding", paramsCDP

        '2. JSからVBAへ、Mapper側で発生したログ（状況説明、警告、エラー寄り情報）を返す経路を設定
        If BiDiDebug.DiagnosticLog Then
            paramsCDP.RemoveAll
            paramsCDP.Add "name", BiDiResDebug
            .ExecuteCDP "Runtime.addBinding", paramsCDP
        End If
    End With

    printMsg Debug_, "I have configured the route to receive from `BiDi-CDP Mapper`.", FromProcedureName
End Sub



'***************************************************************************************************
'                               ■■■ 再接続処理系 ■■■
'***************************************************************************************************
'* 機能　　：Excelに記録してるタブ情報を基に、既存の`BiDi-CDP Mapper`に再接続します
'---------------------------------------------------------------------------------------------------
'* 引数　　：reattachInfo   リアタッチ系のオプションオブジェクト
'* 返値    ：再始動したか論理値 `True` ：`BiDi-CDP Mapper`を再始動しました。`WebDriverBiDiMode.cls`側で、`session.new`する必要があります
'                               `False`：既存の`BiDi-CDP Mapper`を流用できたので、`session.new`は不要です
'---------------------------------------------------------------------------------------------------
'* 機能説明：あとから、`BiDi-CDP Mapper`セッションに再接続する際に使い、セッション確立まで担います
'* 注意事項：・以前のタブが失ってもブラウザハンドル情報が生きてる場合は、新しいタブとして復旧し、再開します
'            ・ブラウザ自体が落ちてると、VBAエラーで止まります
'            ・`SessionID`は常に更新させます
'***************************************************************************************************
Friend Function ReBootBiDiCDPMapper(reattachInfo As ReattachOptions) As Boolean
    Const FromProcedureName As String = ThisClassName & ".ReBootBiDiCDPMapper"



    '1. 接続情報を継承し、WebDriverBiDi直やり取りモードの場合はそっちに委託する
    Set m_CDPCore = reattachInfo.ClsGet_CDPCore
    If reattachInfo.Set_DirectWebDriverBiDi Then ReBootBiDiCDPMapper = RunDirectWebDriverBiDi(reattachInfo): Exit Function

    '2. Mapper起動前に使う設定値を確保
    BiDiDebug.ViewDebugTab = reattachInfo.SetBiDi_ViewTab_BiDiCDPMapper
    BiDiDebug.DiagnosticLog = reattachInfo.SetBiDi_ViewDebugLogForBiDiCDPMapper

    '3. Excelに記録されてる`TargetID`の生存確認
    Dim mapperTabConnection As Boolean
    Set WebDriverBiDi_mapperTab = New CDPContext
    mapperTabConnection = WebDriverBiDi_mapperTab.reattach(reattachInfo)    '※`sessionId`は、常に更新させます

    '4. 接続情報をブラウザClassにも適用
    Set m_CDPBrowser = WebDriverBiDi_mapperTab.ThisCDPBrowser

    '`BiDiMapper - TargetID`有無に応じた分岐
    If mapperTabConnection Then
        'Excelに記録されてる`TargetID`が生きてる = `Target.exposeDevToolsProtocol`が有効
        printMsg info_, "`Target.exposeDevToolsProtocol` instance is already running. Reattaching to existing BiDi session...", FromProcedureName

        '5. そのタブURLは、このクラスで用意した専用URLか？
        If StrComp(MapperURL, WebDriverBiDi_mapperTab.Url, vbTextCompare) = 0 Then
            '6. すでに当該タブで `BiDi-CDP Mapper`が起動済みかを確認する
            '→ typeof window.onBidiMessage === 'function' かどうかを調べる
            Dim isMapperRunning As Boolean
            isMapperRunning = WebDriverBiDi_mapperTab.jsEval("typeof window." & BiDiSend & " === 'function';")

            '`BiDi-CDP Mapper`の起動状況に応じた分岐
            If isMapperRunning Then
                '7. `BiDi-CDP Mapper`は生きてるので、再バイディングを行う
                printMsg Debug_, "The `BiDi-CDP Mapper` instance is already running. Update the SessionID and reconnect to it.", FromProcedureName
                Call BiDiResponseBiding

                '8. 既存接続したサインで返す
                ReBootBiDiCDPMapper = False
            Else
                '7. お亡くなりなので、`BiDi-CDP Mapper`を再始動させます
                printMsg Debug_, "`BiDi-CDP Mapper` instance not found. ReBooting `BiDi-CDP Mapper` into reattached tab...", FromProcedureName
                StartBiDiCDPMapper

                '8. 再始動したサインを返す
                ReBootBiDiCDPMapper = True
            End If

        Else
            '6. 別URL状態なので、空ページに遷移させる
            '※`Target.exposeDevToolsProtocol`が有効の状態でのネットサーフィンは、危険なのでこの措置をとる
            '　超端的に言うと、ネット上のvbsコードがIEで実行されちゃって大変なことになるあれ
            printMsg WARN_, "The URL is not suitable for `Target.exposeDevToolsProtocol`. You will be redirected to an empty page.", FromProcedureName
            WebDriverBiDi_mapperTab.Url = MapperURL

            '7. `BiDi-CDP Mapper`を始動させる
            StartBiDiCDPMapper

            '8. 再始動したサインを返す
            ReBootBiDiCDPMapper = True
        End If
    Else
        '5. 既知タブ自体が失ってるので、新規タブで準備し直す
        printMsg WARN_, "Mapper instance not found. Injecting `BiDi-CDP Mapper` into reattached new tab...", FromProcedureName
        newTabForBiDi

        '6. `BiDi-CDP Mapper`を始動させます
        StartBiDiCDPMapper

        '7. 再始動したサインを返す
        ReBootBiDiCDPMapper = True
    End If
End Function

'***************************************************************************************************
'* 機能　　：Firefox等の、ネイティブBiDiやり取りができるように準備します
'---------------------------------------------------------------------------------------------------
'* 引数　　：reattachInfo   リアタッチ系のオプションオブジェクト ※ここではワンショット破棄のみとして使います
'---------------------------------------------------------------------------------------------------
'* 機能説明：起動済みFirefoxへの、セッション準備まで担います
'***************************************************************************************************
Private Function RunDirectWebDriverBiDi(reattachInfo As ReattachOptions) As Boolean
    Const FromProcedureName As String = ThisClassName & ".RunDirectWebDriverBiDi"


    '1. ダイレクトモードにする
    DirectWebDriverBiDiMode = True

    '2. メインタブ記録用に、データ枠を用意
    With ShSetting01_StartBrowser
        '2-1. 既存のメインBiDi-context情報を上書きしないように予め、MainBiDi-Context情報を取り出しておく
        Dim BiDiMapperInfo As Dictionary
        Set BiDiMapperInfo = .TableBrowserContext(Me.CurrentUserName, FromProcedureName)

        '2-2. 記録準備
        If BiDiMapperInfo Is Nothing Then
            '新規なので、全て空で用意
            Set BiDiMapperInfo = New Dictionary
            BiDiMapperInfo.Add "sessionID", vbNullString
            BiDiMapperInfo.Add "targetID", vbNullString
            BiDiMapperInfo.Add "BiDi-context", vbNullString
        Else
            '取れた場合は既に`BiDi-context`Keyはあるので、CDP情報だけ空にしておく
            BiDiMapperInfo("sessionID") = vbNullString
            BiDiMapperInfo("targetID") = vbNullString
        End If

        '2-3. 実際に記録
        Set .TableBrowserContext(Me.CurrentUserName, FromProcedureName) = BiDiMapperInfo
    End With

    '3. 設定が済んだので、破棄
    '※デフォルトインスタンスも破棄しないと、正常な参照カウントダウンができないので、合わせて行う
    Set reattachInfo = Nothing
    Set ReattachOptions = Nothing

    '4. ここでは仮で、`False`で返す
    '※`WebDriverBiDiMode.reattach`の`session.Status`側で、改めて判定します
    RunDirectWebDriverBiDi = False
End Function



'***************************************************************************************************
'                           ■■■ WebDriverBiDi との読み書き ■■■
'***************************************************************************************************
'* 機能　　：このタブに対する非同期イベントを受け取ります
'---------------------------------------------------------------------------------------------------
'* 引数　　：methodName 非同期イベントメソッド名
'            RawJson    非同期イベントの生Json文字列　※As Is. メソッド名付きのままで渡されます
'            sessionID  届いたSessionID
'---------------------------------------------------------------------------------------------------
'* 機能説明：`Runtime.bindingCalled`に含まれる`payload`を上手い具合に抜き出す処理です
'***************************************************************************************************
Private Sub m_CDPCore_CDPContextEvent(methodName As String, RawJson As String, sessionID As String)
    Const FromProcedureName As String = ThisClassName & ".m_CDPCore_CDPContextEvent"

    'BiDiでのやりとりの核となるイベント名
    Const BiDiForCDPEventName As String = "Runtime.bindingCalled"


    '1. このタブクラスで設定中の`SessionId`以外は即抜け
    If sessionID <> WebDriverBiDi_mapperTab.CurrentSessionID Then Exit Sub

    '2. 対象のイベント以外も即抜け
    If methodName <> BiDiForCDPEventName Then Exit Sub

    '3. PayloadのName部分を取得
    Dim CDPToBiDi As BiDiCDPJConv: Set CDPToBiDi = BiDiCDPJConv.Parse(RawJson).NodeKey("params")
    Dim bindingCalledName As String: bindingCalledName = CDPToBiDi.StringKey("name")

    '4. `Name`値に応じた処理
    Dim bindingCalledPayload As String
    Select Case bindingCalledName
        'メインとなるWebDriverBiDiの結果
        Case BiDiResMain
            '4-1. payload 部分を抽出 ※ライブラリ側で自動的にエスケープ解除してくれます
            bindingCalledPayload = CDPToBiDi.StringKey("payload")
            If CDPHelpers.currentLog.seeRawSendMsgDbg Then printMsg Debug_, "Result - WebDriverBiDi: " & bindingCalledPayload, FromProcedureName

            '4-2. イベント発信用プロシージャへ遷移
            BiDiReceivedDataCheck bindingCalledPayload

        'BiDi-Mapper 内部のデバッグログ用
        Case BiDiResDebug
            '4-1. エスケープ解除済みのpayload 部分を抽出し、ログ表示のみに留める
            bindingCalledPayload = CDPToBiDi.StringKey("payload")
            printMsg Debug_, "Debug  - WebDriverBiDi: " & bindingCalledPayload, FromProcedureName

        'WebDriverBiDi 以外の`Runtime.bindingCalled`が返った模様
        '※この場合は、追加処理しない
        Case Else
            printMsg Debug_, "We detected `" & BiDiForCDPEventName & "` instances other than WebDriverBiDi. Name :" & bindingCalledName, FromProcedureName
    End Select
End Sub

'***************************************************************************************************
'* 機能　　：BiDiコマンドが載ったJavaScriptをCDPで非同期実行します
'---------------------------------------------------------------------------------------------------
'* 引数　　：strData        完成したBiDi-Jsonコマンド
'            StopApiError   CDP側の`TakeEvents`によるPipeエラーを無視するかの設定
'***************************************************************************************************
Private Sub RunCDP(strData As String, StopApiError As Boolean)
    '1. JSONのダブルクォートやエスケープ処理による構文乱れを防ぐための引数設定
    Dim argList(0) As Dictionary
    Dim argObj As New Dictionary: argObj.Add "value", strData: Set argList(0) = argObj

    '2. BiDiパラメータが載ったJavaScript実行で、非同期CDP実行
    '※CDPと同様のロジック、「書き込みだけ」にするため、非同期で実行。同期だと、パイプ内のデータ回収が走って、IDずれが起こるため
    '※非同期実行であれば、`.jsEval`でも十分な軽量ラッパーなので問題なし
    WebDriverBiDi_mapperTab.jsEval "function(commandBiDi) { window." & BiDiSend & "(commandBiDi); }", objectArguments:=argList, RunAsyncCDP:=True, StopApiError:=StopApiError
End Sub



'***************************************************************************************************
'                              ■■■ BiDiコマンド実行前の下準備 ■■■
'***************************************************************************************************
'* 機能　　：BiDi実行前の組み立てを行います
'---------------------------------------------------------------------------------------------------
'* 返り値　：実行コマンドID ※`CloseHandleBrowser`を一度でも呼ぶと0として返ります。
'* 引数　　：methodName         フォーマットにおけるメソッドのフルネーム。{domain}.{method} 例：script.Evaluate
'            parametersAsJson   対応するメソッドのパラメータを含むJSONフォーマットDictionary
'            googChannel        フィールド`goog:channel`に付与する内容。ログとかにどうぞ
'            StopApiError       CDP側の`TakeEvents`によるAPIエラーを無視するかの設定
'---------------------------------------------------------------------------------------------------
'* 機能説明：`id`の組み立て処理を行います。
'***************************************************************************************************
Friend Function ReadyRunBiDi(methodName As String, parametersAsJson As Dictionary, Optional GoogChannel As String, Optional StopApiError As Boolean) As Long
    Const FromProcedureName As String = ThisClassName & ".ReadyRunBiDi"


    '1. もうすでに、`CloseHandleBrowser`を呼んだことによる使えないClassか？
    If m_Shutdown Then printMsg ERROR_, "This class can't be executed because it has already called `CloseHandleBrowser`.", FromProcedureName, doRaiseError:=StopApiError: Exit Function

    '2. 現在のコマンドIDを発行  ※内部でカウントアップを行います
    ReadyRunBiDi = IssuanceCommandID

    '3. `params`項目が未定義の場合、`{}`として認識できるように、新規生成しておく
    If parametersAsJson Is Nothing Then Set parametersAsJson = New Dictionary

    '4. TOP層の組み立て
    Dim TopParams As New Dictionary
    TopParams.Add "id", ReadyRunBiDi                                    '結果紐づけ用の整理券番号を付与
    TopParams.Add "method", methodName                                  'コマンド名
    TopParams.Add "params", parametersAsJson                            'コマンド引数的な
    If LenB(GoogChannel) Then TopParams.Add "goog:channel", GoogChannel '何かしらの目印とかに

    '5. Json文字列コマンドを生成して、CDP実行へ
    Dim strMessage As String
    strMessage = WebJsonConverter.serialize(TopParams)
    printMsg Debug_, "sendBiDi - JsonCommand = " & strMessage, FromProcedureName
    If DirectWebDriverBiDiMode Then m_CDPCore.writeWebSocketBiDi strMessage Else RunCDP strMessage, StopApiError
End Function

'***************************************************************************************************
'* 機能　　：BiDi実行の際のコマンドIDを発行します
'---------------------------------------------------------------------------------------------------
'* 返り値　：発行されたcommandID
'---------------------------------------------------------------------------------------------------
'* 注意事項：20億を超えると、1にリセットされます
'***************************************************************************************************
Private Function IssuanceCommandID() As Long
    Const FromProcedureName As String = ThisClassName & ".IssuanceCommandID"


    '1. 上限チェック
    Static LastCommandID As Long
    If LastCommandID + 1 > LimitCommandID Then
        '1-1. リクエスト数の上限に達したら、0にリセットしておく
        LastCommandID = 0
        printMsg info_, "Reset to `1` to prevent internal counter overflow.", FromProcedureName

        '1-2. リセットした旨を伝える
        RaiseEvent ResetCommandID
    End If

    '2. カウントアップ
    LastCommandID = LastCommandID + 1   'We increase the global ID counter

    '3. 返却
    IssuanceCommandID = LastCommandID
End Function



'***************************************************************************************************
'                               ■■■ レスポンス分類 ■■■
'***************************************************************************************************
'* 機能　　：BiDiコマンドの受信データを高速にチェックし、仕分けます
'---------------------------------------------------------------------------------------------------
'* 引数　　：BiDiJsonString         1件分のBiDiの生JSON文字列
'---------------------------------------------------------------------------------------------------
'* 詳細説明：イベントデータ or BiDi-Jsonコマンド結果 or 構文エラー の確認をし、各種`RaiseEvent`で発信します
'* 注意事項；・構文エラーの場合、不整合により不安定につながるため、エラーで停止します
'            ・CDPと違い、ブラウザ単位かタブ単位かの判別は`params`まで探らないと行けないためここでは、コマンド結果あるいは、イベントで判別します
'***************************************************************************************************
Private Function BiDiReceivedDataCheck(BiDiJsonString As String)
    Const FromProcedureName As String = ThisClassName & ".BiDiReceivedDataCheck"


    Dim ResultCommandID As Long, AsynchronousEventName As String
    Dim BiDiNode As BiDiCDPJConv: Set BiDiNode = BiDiCDPJConv.Parse(BiDiJsonString)

    '--------- 1. BiDiからのイベントか？ ---------
    If BiDiNode.StringKey("type") = "event" Then
        '非同期イベントとして発信
        AsynchronousEventName = BiDiNode.StringKey("method")
        RaiseEvent detectionBiDiEvent(AsynchronousEventName, BiDiJsonString)
    Else
        '--------- 2. `id`項目があるか？ ---------
        If BiDiNode.ExistsKey("id") Then
            'コマンド結果として発信
            ResultCommandID = BiDiNode.NumberKey("id")
            RaiseEvent detectionBiDiID(ResultCommandID, BiDiJsonString)
        Else
            '`method`も`id`項目もない場合、BiDi-Jsonコマンドの構文エラーとして返った可能性があるとし、受信ループ終了とする
            printMsg ERROR_, "A syntax error was detected when executing with ExecuteBiDi/ExecuteBiDiAsync. Processing was interrupted to prevent inconsistencies." & vbCrLf & "> " & BiDiJsonString, FromProcedureName, doRaiseError:=True
        End If
    End If
End Function

'***************************************************************************************************
'* 機能　　：CDPCore.clsから発信された生受信文字列
'***************************************************************************************************
Private Sub m_CDPCore_DirectWebDriverBiDiRes(RawJson As String)
    BiDiReceivedDataCheck RawJson
End Sub



'***************************************************************************************************
'                              ■■■ BiDi+用継承property ■■■
'***************************************************************************************************
'* 機能　　：このClass内で定義してる`CDPBrowser/CDPCore.cls`を受け取り、WebDriverBiDiモードでありつつ、直接CDP制御できる仕組みを提供します
'---------------------------------------------------------------------------------------------------
'* 注意事項：利用する際は、「BiDi-CDP Mapper」タブ自体を操作しないように気を付ける必要がある上級者向けです
'***************************************************************************************************
Friend Property Get BiDiPlusBrowser() As CDPBrowser
    Set BiDiPlusBrowser = m_CDPBrowser
End Property
Friend Property Get BiDiPlusCore() As CDPCore
    Set BiDiPlusCore = m_CDPCore
End Property



'***************************************************************************************************
'                             ■■■ 各種設定情報読み取り ■■■
'***************************************************************************************************
'---------------------------------------------------------------------------------------------------
' [ SECTION ] 最後のエラー情報
'---------------------------------------------------------------------------------------------------
'***************************************************************************************************
'* 機能　　：`PeekNamedPipe`系、使用時のエラーコード
'***************************************************************************************************
Friend Property Get LastErrorPeekNamedPipe() As Long
    LastErrorPeekNamedPipe = m_CDPCore.LastErrorPeekNamedPipe
End Property

'***************************************************************************************************
'* 機能　　：`ReadFile`系、使用時のエラーコード
'***************************************************************************************************
Friend Property Get LastErrorReadFile() As Long
    LastErrorReadFile = m_CDPCore.LastErrorReadFile
End Property

'***************************************************************************************************
'* 機能　　：`WriteFile`系、使用時のエラーコード
'***************************************************************************************************
Friend Property Get LastErrorWriteFile() As Long
    LastErrorWriteFile = m_CDPCore.LastErrorWriteFile
End Property

'---------------------------------------------------------------------------------------------------
' [ SECTION ] コアへのラッパー機能
'---------------------------------------------------------------------------------------------------
'***************************************************************************************************
'* 機能　　：ログ書き込み
'***************************************************************************************************
Private Sub printMsg(LogLevel_ As LogLevelName, strMsg As String, From As String, Optional isHeader As Boolean = False, Optional doRaiseError As Boolean)
    Const LogFileExtension         As String = ".bidi.log"  'ログファイル拡張子


    CDPHelpers.printMsg LogLevel_, strMsg, From, LogFileExtension, m_LogID, isHeader, doRaiseError, CDPHelpers.currentLog.logPath
End Sub

'***************************************************************************************************
'* 機能　　：ハンドルClose
'***************************************************************************************************
Friend Sub CloseHandleBrowser()
    Const FromProcedureName As String = ThisClassName & ".CloseHandleBrowser"


    '1. `CDPCore`側での解放処理に委ねる
    m_CDPCore.CloseHandleBrowser

    '2. もう使えないサインとしてフラグ付け
    m_Shutdown = True
    printMsg info_, "The handles and pointers required for WebDriverBiDi control have been released. To prevent unexpected problems, do not reuse this class.", FromProcedureName
End Sub

'***************************************************************************************************
'* 機能　　：メッセージ取り出し/制御系。`RaiseEvent`のコア
'***************************************************************************************************
'--- almighty ---
Friend Sub TakeEvents(Optional StopApiError As Boolean = True, Optional destruction As Boolean)
    m_CDPCore.TakeEvents StopApiError, destruction
End Sub

'--- manual ---
Friend Sub TakeEvent()
    m_CDPCore.TakeEvent
End Sub

Friend Property Get NewResBiDi() As Boolean
    NewResBiDi = m_CDPCore.NewResCDP
End Property

Friend Sub AnalyzeBiDi(Optional StopApiError As Boolean = True, Optional destruction As Boolean)
    m_CDPCore.AnalyzeCDP StopApiError, destruction
End Sub

'***************************************************************************************************
'* 機能　　：アクティブな接続情報の識別名称を取得
'***************************************************************************************************
Friend Property Get CurrentUserName() As String
    CurrentUserName = m_CDPCore.CurrentUserName
End Property



'***************************************************************************************************
'                               ■■■ `mapperTab.js`更新 ■■■
'***************************************************************************************************
'* 機能　　：Chromium向けの、WebDriverBiDiのコアである`mapperTab.js`の更新を行います
'---------------------------------------------------------------------------------------------------
'* 返り値　：成功論理値
'* 引数　　：mapperTabStr   `mapperTab.js`の中身
'            Version        バージョン番号(基本、数字始まりで)
'---------------------------------------------------------------------------------------------------
'* 機能説明：読み取ったファイルと、Excelテーブルに挿入した文字列との一致確認も行っていきます
'* 注意事項：ライセンス情報のない物は、インポートできません
'***************************************************************************************************
Public Function UpdateWebDriverBiDi(mapperTabStr As String, Version As String) As Boolean
    Const FromProcedureName As String = ThisClassName & ".UpdateWebDriverBiDi"


    '1. ライセンスチェック
    If InStr(1, mapperTabStr, "Copyright 2021 Google LLC.") = 0 Then printMsg ERROR_, "Google's license information could not be found.", FromProcedureName:                Exit Function
    If InStr(1, mapperTabStr, "Copyright (c) Microsoft Corporation.") = 0 Then printMsg ERROR_, "Microsoft's license information could not be found.", FromProcedureName:   Exit Function

    '更新処理
    With ShLibrary01_JS
        '2. 専用のテーブルに配置
        .TableMapperTabJS = mapperTabStr

        '3. 正しく置けてるか確認
        UpdateWebDriverBiDi = (mapperTabStr = .TableMapperTabJS)

        '4. ミスの場合はテーブルの中身を削除
        If Not (UpdateWebDriverBiDi) Then .DeleteMapperTabJS: printMsg ERROR_, "The contents entered in the table do not match.", FromProcedureName

        '5. ローカルファイルで更新した旨を記録
        '※ミスの場合は、空欄にする
        .VersionMapperTabJS = IIf(UpdateWebDriverBiDi, Version, vbNullString)
    End With
End Function



'***************************************************************************************************
'                               ■■■ 初期化処理 ■■■
'***************************************************************************************************
Private Sub Class_Initialize()
    'Assign an objID for easy debug identification
    m_LogID = "BCID" & Format(Rnd * 1000, "000")
End Sub



'***************************************************************************************************
'                              ■■■ HISTORICAL ARCHIVE ■■■
'***************************************************************************************************
' かつて、VBAのJSONパース制限と戦うため、極限の位置計算によって
' 巨大データから必要項目を1ミリ秒で撃ち抜いていた伝説のロマンコード。
' ゼロコピーパーサー(vbacollective/json)の導入に伴い、ここに栄誉を称え封印する。
' 2026/06/28 退役
'
' 消すのがなんかもったいないので、残しておきます。※`Github`に残るだろ、というクレームは受け付けません
'***************************************************************************************************
'* 機能　　：`Runtime.bindingCalled` のCDPメッセージから name 部分を抜き出します
'---------------------------------------------------------------------------------------------------
'* 返値　　：`name`部分
'* 引数　　：resCDP     CDPからの非同期イベント:`Runtime.bindingCalled`の内容そのまんま
'***************************************************************************************************
'Private Function ExtractName(resCDP As String) As String
'    Const FromProcedureName As String = ThisClassName & ".ExtractName"
'
'
'    '検索設定
'    Const SearchKeyName     As String = "{""method"":""Runtime.bindingCalled"",""params"":{""name"":""" '検索文字列
'    Const StartSearchPos    As Long = 1                                                                 'あるべき位置
'
'
'    '1. 文字列を探索
'    Dim StartPos As Long
'    StartPos = InStr(StartSearchPos, resCDP, SearchKeyName)
'
'    '2. 所定の位置にない場合は、存在しないとし、抜ける
'    '例：{"method":"Runtime.bindingCalled","params":{"name":"sendBidiResponse","...
'    If StartPos = StartSearchPos Then
'
'        '3. 開始位置をうまい具合にずらす
'        StartPos = StartSearchPos + Len(SearchKeyName)
'
'        '4. name値の終点を求める
'        Dim EndPos As Long
'        EndPos = InStr(StartPos, resCDP, """,""")
'
'        '5. name値を取り出す
'        ExtractName = Mid(resCDP, StartPos, EndPos - StartPos)
'        printMsg Trace_, "`Name` of `Runtime.bindingCalled` > " & ExtractName, FromProcedureName
'    Else
'        'name値が特定できない場合、`Runtime.bindingCalled`の構造が変わってる可能性があり、続行不可とする
'        printMsg ERROR_, "Failed to identify the `name` value. The structure of `Runtime.bindingCalled` may have changed." & vbCrLf & "> " & resCDP, FromProcedureName, doRaiseError:=True
'    End If
'End Function
'
''***************************************************************************************************
''* 機能　　：`Runtime.bindingCalled` のCDPメッセージから payload 部分を高速に抜き出します
''---------------------------------------------------------------------------------------------------
''* 返値　　：エスケープ解除済み`payload`部分
''* 引数　　：resCDP             CDPからの非同期イベント:`Runtime.bindingCalled`の内容そのまんま
''            bindingCalledName  `Runtime.bindingCalled`の`Name`値を指定。抽出精度を高めるために使用します
''***************************************************************************************************
'Private Function ExtractPayload(resCDP As String, bindingCalledName As String) As String
'    Const FromProcedureName As String = ThisClassName & ".ExtractPayload"
'
'
'    '検索設定
'    Const SearchKeyName As String = """,""payload"":"""                                             '実際の検索文字列
'    Const FirstLetter   As String = "{""method"":""Runtime.bindingCalled"",""params"":{""name"":""" '先頭の固定文字列
'    Dim StartSearchPos As Long: StartSearchPos = Len(FirstLetter) + Len(bindingCalledName) + 1      '`payload`があるべき位置を動的に特定
'
'
'    '1. 文字列を探索
'    Dim StartPos As Long
'    StartPos = InStr(StartSearchPos, resCDP, SearchKeyName)
'
'    '2. 所定の位置あるか確認する
'    If StartPos = StartSearchPos Then
'        '3. 開始位置をうまい具合にずらす
'        StartPos = StartSearchPos + Len(SearchKeyName)
'
'        '4. payloadの終了位置を探す。通常はexecutionContextIdの前
'        'https://chromedevtools.github.io/devtools-protocol/tot/Runtime/#event-bindingCalled
'        Dim EndPos As Long: EndPos = InStrRev(resCDP, """,""executionContextId""")
'
'        '5. 取り出せる計算かチェック
'        If EndPos > StartPos Then
'            '6.payload値を取り出す
'            ExtractPayload = Mid(resCDP, StartPos, EndPos - StartPos)
'
'            '7.「JsonOfJson」の外殻だけ剥がすための、エスケープ（\" -> "）を復元
'            'これにより、`WebJsonConverter`クラスのパース処理に渡せれる形になります
'            ExtractPayload = Replace(ExtractPayload, "\""", """")
'            ExtractPayload = Replace(ExtractPayload, "\\", "\")
'        Else
'            'payload値が取れない場合、`Runtime.bindingCalled`の構造が変わってる可能性があり、続行不可とする
'            printMsg ERROR_, "Failed to retrieve the `payload` value. The structure of `Runtime.bindingCalled` may have changed." & vbCrLf & "> " & resCDP, FromProcedureName, doRaiseError:=True
'        End If
'    Else
'        'payload値が特定できない場合、`Runtime.bindingCalled`の構造が変わってる可能性があり、続行不可とする
'        printMsg ERROR_, "Failed to identify the `payload` value. The structure of `Runtime.bindingCalled` may have changed." & vbCrLf & "> " & resCDP, FromProcedureName, doRaiseError:=True
'    End If
'End Function
''***************************************************************************************************
''* 機能　　：BiDiからの受信データの構造をチェックする際の1つ、`id`チェックを行います
''---------------------------------------------------------------------------------------------------
''* 返り値  ：存在有無論理値
''* 引数　　：jsonString         BiDiのレスポンス(JSON文字列そのまま)
''*            idValueContents   コマンド結果のID値を格納する変数(参照渡し)
''---------------------------------------------------------------------------------------------------
''* 注意事項：コマンド結果のエラー、成功の区別はしません。
''***************************************************************************************************
'Private Function GetContentsID(jsonString As String, ByRef idValueContents As Long) As Boolean
'    Const FromProcedureName As String = ThisClassName & ".GetContentsID"
'
'
'    '検索設定
'    Const SearchKeyNameOK   As String = "success"       '検索文字列(コマンド成功時)
'    Const SearchKeyNameNG   As String = "error"         '検索文字列(コマンド失敗時)
'    Const SearchKeyid       As String = """,""id"":"    '検索文字列の末尾のID部分
'    Const StartSearchPos    As Long = 10                'あるべき位置
'
'
'    '1. 文字列を探索
'    Dim existenceSuccess As Boolean, existenceError As Boolean
'    existenceSuccess = (InStr(StartSearchPos, jsonString, SearchKeyNameOK & SearchKeyid) = StartSearchPos)
'    existenceError = (InStr(StartSearchPos, jsonString, SearchKeyNameNG & SearchKeyid) = StartSearchPos)
'
'    '2. どっちも所定の位置にない場合は、存在しないとし、抜ける
'    '下記の例に基づき、10文字目にない場合は、コマンド結果ではないとして、扱います。
'    '・{"type":"success", "id":... （コマンドの成功）
'    '・{"type":"error", "id":... （コマンドの失敗）
'    '・{"type":"error","error":...(構文エラー)　※これは通さない
'    If existenceSuccess Or existenceError Then
'        GetContentsID = True
'
'        '3. 検索ワードを適用
'        Dim SearchKeyName As String
'        SearchKeyName = IIf(existenceSuccess, SearchKeyNameOK, SearchKeyNameNG)
'
'        '4. 開始位置をうまい具合にずらす
'        Dim StartPos As Long
'        StartPos = StartSearchPos + Len(SearchKeyName) + Len(SearchKeyid) '「","id":」分、ずらすイメージ
'
'        '5. ID値の終点を求める
'        Dim EndPos As Long
'        EndPos = InStr(StartPos, jsonString, ",")
'
'        '6. ID値を取り出す
'        idValueContents = Mid(jsonString, StartPos, EndPos - StartPos)
'        printMsg Trace_, "This BiDi response is the BiDicommand result. ID:" & idValueContents, FromProcedureName
'    Else
'        GetContentsID = False
'        printMsg Trace_, "This BiDi response does not have an `id`.", FromProcedureName
'    End If
'End Function
'
''***************************************************************************************************
''* 機能　　：ブラウザからの受信データの構造をチェックする際の1つ、`method`チェックを行います
''---------------------------------------------------------------------------------------------------
''* 返り値  ：存在有無論理値
''* 引数　　：jsonString             BiDiのレスポンス(JSON文字列そのまま)
''*            methodValueContents  非同期イベントのメソッド名(参照渡し)
''---------------------------------------------------------------------------------------------------
''* 詳細説明：前方一致、後方一致を確認します
''***************************************************************************************************
'Private Function GetContentsMethod(jsonString As String, ByRef methodValueContents As String) As Boolean
'    Const FromProcedureName As String = ThisClassName & ".GetContentsMethod"
'
'
'    '検索設定
'    Const SearchKeyName     As String = "event" '検索文字列
'    Const StartSearchPos    As Long = 10        'あるべき位置
'
'
'    '1. 前方文字列を探索
'    Dim StartPos As Long, EndPos As Long
'    StartPos = InStr(StartSearchPos, jsonString, SearchKeyName)
'
'    '2. 所定の位置あるか確認する
'    '下記の例に基づき、10文字目にない場合は、次に後方一致を確認
'    '・{"type":"event","method":...
'    If StartPos = StartSearchPos Then
'        GetContentsMethod = True
'
'        '3. 開始位置をうまい具合にずらす
'        StartPos = StartSearchPos + Len(SearchKeyName) + Len(""",""method"":""") '「","method":"」分、ずらすイメージ
'
'        '4. method名の終点を求める
'        EndPos = InStr(StartPos, jsonString, """,")
'
'        '5. method名を取り出す
'        methodValueContents = Mid(jsonString, StartPos, EndPos - StartPos)
'        printMsg Trace_, "This BiDi response is an asynchronous event: " & methodValueContents, FromProcedureName
'
'    '下記の例に基づき、後方にない場合は、非同期イベントではないとして、扱います。
'    '・{"method":"network.beforeRequestSent", ... (中略) ..., "type":"event"}
'    ElseIf Right(jsonString, Len(SearchKeyName) + Len("""}")) = SearchKeyName & """}" Then
'        GetContentsMethod = True
'
'        '3. 開始位置をうまい具合にずらす
'        StartPos = 1 + Len("{""method"":""") '「{"method":"」分、ずらすイメージ
'
'        '4. method名の終点を求める
'        EndPos = InStr(StartPos, jsonString, """,")
'
'        '5. method名を取り出す
'        methodValueContents = Mid(jsonString, StartPos, EndPos - StartPos)
'        printMsg Trace_, "This BiDi response is an asynchronous event: " & methodValueContents, FromProcedureName
'    Else
'        GetContentsMethod = False
'        printMsg Trace_, "This BiDi response does not have an `method`.", FromProcedureName
'    End If
'End Function
