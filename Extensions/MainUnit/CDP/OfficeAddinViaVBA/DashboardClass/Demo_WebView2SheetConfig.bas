Attribute VB_Name = "Demo_WebView2SheetConfig"
'***************************************************************************************************
'               Excel キャンバスの、隠れた設定(codeBlock.devOnly.* など)を CDP で変える Demo です
'
'   Excel は、キャンバスを表示するページ(excel.html)の中で、設定を SettingsProvider.getSetting から読みます。
'   Excel の SettingsProvider は、devOnly の設定をすべて既定値(false)で返す固定の作りです。
'   この Demo は、そのページを読み込み直す前に、getSetting を差し替える JavaScript を仕込みます。
'   読み込み直したキャンバスは、最初から上書きした値で動きます。
'
'       ・設定の一覧と意味は、ReadMe.md の「Excel の中にある設定と、隠れた機能」を見てください
'       ・Desktop 版は、Demo_WebView2Sheet の DebugModeCodeEditorInit で、デバッグポート(DashDebugPort)を開けてから使います
'       ・Web 版は、Edge の「edge://inspect/#remote-debugging」で、リモートデバッグを許可してから使います
'***************************************************************************************************
Option Explicit



'***************************************************************************************************
'                                   ■■■ 接続設定 ■■■
'***************************************************************************************************
Private Const UseWebExcel       As Boolean = False                  'True: Web 版の Excel(Edge)　False: Desktop 版の Excel
Private Const DashDebugPort     As Long = 9222                      'Desktop 版: CDP ポート(Demo_WebView2Sheet の OpenDesktopExcelDebugPort と同じ値)
Private Const WebUserDataName   As String = "User Data"             'Web 版: 普段使いの Edge のユーザーデータ フォルダー名(DevToolsActivePort ファイルの場所)
Private Const CanvasHostTitle   As String = "キャンバス"            'Desktop 版: キャンバスを表示する Excel のページ(excel.html)のタイトル。表示言語が違うときは合わせてください
Private Const DoneMark          As String = " [cfg]"                'Desktop 版: 処理済みのページに、一時的に付けるタイトルの印(最後に外します)
Private Const ReloadTimeoutSec  As Double = 20                      '読み込み直しを待つ秒数



'***************************************************************************************************
'                         ■■■ 上書きする設定(codeBlock.devOnly.*) ■■■
'***************************************************************************************************
Private Const DevDisableHealthChecks        As Boolean = True       'disableWebPreviewerHealthChecks: 5 秒ごとの生存確認を仕掛けない(キャンバスが数秒止まっても閉じられない)
Private Const DevShowCopyCode               As Boolean = False      'showCopyCode: コードをコピーするボタンを出す(Excel のキャンバスには、ボタンを並べる帯が無いため、見た目は変わりません)
Private Const DevEnableBootPerfTracking     As Boolean = False      'enableBootPerfTracking: キャンバスの起動時間を performance.mark / measure で記録する
Private Const DevSimulateMobileForCodePage  As Boolean = False      'simulateMobileForCodePage: コードのページを、モバイルの画面として扱う(意味は名前からの推測)

'そのほかの codeBlock.* も上書きしたいときは、JSON で書きます(キーは codeBlock. から全部)。空の {} なら何もしません
'   例: "{""codeBlock.editablePreview"": true}"
Private Const ExtraSettingsJson As String = "{}"



'***************************************************************************************************
'                                   ■■■ 内部用 ■■■
'***************************************************************************************************
Private Enum ConfigAction
    cfgApply = 1        '差し替えを仕込んで、読み込み直す
    cfgReset = 2        '差し替えを仕込まずに、読み込み直す(Excel の既定値に戻る)
    cfgCheck = 3        '読み込み直さずに、今の値を読む
End Enum



'***************************************************************************************************
'                                   ■■■ 実行用 ■■■
'***************************************************************************************************
'* 機能　　：上の定数の設定で、キャンバスを読み込み直します
'---------------------------------------------------------------------------------------------------
'* 詳細説明：・Desktop 版は、開いているキャンバスすべて(非アクティブのシートや、ほかのブックのものも)が対象です
'            ・Web 版は、いま表示しているキャンバス(アクティブなシートの 1 枚)だけが対象です
'* 注意事項：・キャンバスは最初から動き直します(キャンバスの中の状態は消えます)
'            ・Desktop 版は、Excel がそのページを閉じるまで(ブックを閉じるなど)、上書きした値が続きます
'            ・Web 版は、シートを切り替えると Excel がページを作り直し、元に戻ります。そのときはもう一度実行してください
'***************************************************************************************************
Sub キャンバス設定を反映()
    RunConfig cfgApply
End Sub

'***************************************************************************************************
'* 機能　　：差し替えを外して、キャンバスを読み込み直します(Excel の既定値に戻ります)
'***************************************************************************************************
Sub キャンバス設定を元に戻す()
    RunConfig cfgReset
End Sub

'***************************************************************************************************
'* 機能　　：キャンバスを読み込み直さずに、いま効いている値をイミディエイト ウィンドウに出します
'***************************************************************************************************
Sub キャンバス設定を確認()
    RunConfig cfgCheck
End Sub



'***************************************************************************************************
'                                   ■■■ 本体 ■■■
'***************************************************************************************************
'* 機能　　：接続して、対象のページ(excel.html)ごとに Action を行います
'***************************************************************************************************
Private Sub RunConfig(Action As ConfigAction)
    Const AppTitle As String = "Excel キャンバスの設定"

    '1. ブラウザー(Desktop 版は Excel の WebView2、Web 版は Edge)に接続
    Dim Browser As CDPBrowser: Set Browser = ConnectHostBrowser()
    If Browser Is Nothing Then
        MsgBox "接続できませんでした(イミディエイト ウィンドウを見てください)", vbCritical, AppTitle
        Exit Sub
    End If

    '2. 対象のページごとに処理
    Dim Done As Long
    If UseWebExcel Then
        Done = RunOnWebHost(Browser, Action)
    Else
        Done = RunOnDesktopHosts(Browser, Action)
    End If
    Browser.DisconnectCDP

    '3. 結果
    If Done = 0 Then
        MsgBox "キャンバスを表示している Excel のページが見つかりませんでした" & vbLf & _
               "(キャンバスのシートを一度表示してから、もう一度実行してください)", vbExclamation, AppTitle
    ElseIf Action <> cfgCheck Then
        MsgBox Done & " 個のページを読み込み直しました(結果はイミディエイト ウィンドウを見てください)", vbInformation, AppTitle
    End If
End Sub

'***************************************************************************************************
'* 機能　　：Desktop 版。キャンバスを表示しているページ(タイトルが CanvasHostTitle)をすべて処理します
'---------------------------------------------------------------------------------------------------
'* 返り値　：処理したページの数
'---------------------------------------------------------------------------------------------------
'* 詳細説明：・ページはどれも同じ URL なので、タイトルで選びます。getTab はタイトルが完全に一致するページを先に返すため、
'              処理したページのタイトルに DoneMark を付けて、次の getTab でまだのページを選びます
'            ・最後に、DoneMark を付けたタイトルを元に戻します
'            ・念のため、始めに数えたページの数より多くは回りません
'***************************************************************************************************
Private Function RunOnDesktopHosts(Browser As CDPBrowser, Action As ConfigAction) As Long
    '1. 対象の数を数える
    Dim Total As Long: Total = CountHostPages(Browser)
    Debug.Print "[Config] キャンバスのページ: " & Total & " 個"

    '2. まだのページを1つずつ処理して、印を付ける
    Dim Host As CDPContext, i As Long
    For i = 1 To Total
        Set Host = Browser.getTab(tabName:=CanvasHostTitle)
        If Host Is Nothing Then Exit For
        If Host.Title(True) <> CanvasHostTitle Then Exit For    '完全一致が残っていない(印の付いたページが返ってきた)
        If RunOnHost(Host, Action) Then RunOnDesktopHosts = RunOnDesktopHosts + 1
        Host.Title = CanvasHostTitle & DoneMark
    Next

    '3. 印を外す
    For i = 1 To Total
        Set Host = Browser.getTab(tabName:=CanvasHostTitle & DoneMark)
        If Host Is Nothing Then Exit For
        If Host.Title(True) <> CanvasHostTitle & DoneMark Then Exit For
        Host.Title = CanvasHostTitle
    Next
End Function

'***************************************************************************************************
'* 機能　　：Web 版。いま表示しているキャンバスのページ(iframe の excel.html)を処理します
'---------------------------------------------------------------------------------------------------
'* 返り値　：処理したページの数(0 か 1)
'* 注意事項：Web 版のブックを複数のタブで開いているときは、最初に見つかった 1 つだけを処理します
'***************************************************************************************************
Private Function RunOnWebHost(Browser As CDPBrowser, Action As ConfigAction) As Long
    Dim Host As CDPContext
    Set Host = Browser.getTab(Url:="/excel.html", SearchTypeID:=kFrame)
    If Host Is Nothing Then Exit Function
    If RunOnHost(Host, Action) Then RunOnWebHost = 1
End Function

'***************************************************************************************************
'* 機能　　：1 つのページ(excel.html)に、Action を行います
'---------------------------------------------------------------------------------------------------
'* 返り値　：処理できたら True
'---------------------------------------------------------------------------------------------------
'* 詳細説明：cfgApply  1. Page.addScriptToEvaluateOnNewDocument で、差し替えの JavaScript(HookScript)を仕込む
'                      2. ページの中から location.reload() で読み込み直す(Web 版の iframe には Page.reload が使えないため)
'                      3. 差し替えが入ったのを待ってから、仕込んだ JavaScript を外す(同じページの次の読み込みには入れない)
'            cfgReset  何も仕込まずに読み込み直す
'            cfgCheck  読み込み直さずに、今の値を読む
'***************************************************************************************************
Private Function RunOnHost(Host As CDPContext, Action As ConfigAction) As Boolean
    On Error GoTo Failed

    '1. キャンバスを表示するページかを確かめる(loop.usercontent.microsoft の iframe があるか)
    If EvalText(Host, "[].some.call(document.querySelectorAll('iframe'), function (f) { return /loop\.usercontent\.microsoft/.test(f.src); }) ? 'yes' : 'no'") <> "yes" Then
        Debug.Print "[Config] " & Host.CurrentTargetID & " はキャンバスのページではないので、飛ばしました"
        Exit Function
    End If

    '2. 今の値を読むだけ
    If Action = cfgCheck Then
        Debug.Print "[Config] " & Host.CurrentTargetID & " " & EvalText(Host, CheckScript())
        RunOnHost = True
        Exit Function
    End If

    '3. 差し替えを仕込む
    Dim ScriptId As String
    If Action = cfgApply Then
        Dim Params As Dictionary: Set Params = New Dictionary
        Params.Add "source", HookScript()
        ScriptId = Host.ExecuteCDP("Page.addScriptToEvaluateOnNewDocument", Params).StringKey("identifier")
    End If

    '4. 読み込み直して、待つ
    Host.jsEval "window.__cfgReloading = true; setTimeout(function () { location.reload(); }, 0);"
    Dim Reloaded As Boolean: Reloaded = WaitReloaded(Host, Action = cfgApply)

    '5. 仕込んだ JavaScript を外す
    If LenB(ScriptId) Then
        Set Params = New Dictionary
        Params.Add "identifier", ScriptId
        Host.ExecuteCDP "Page.removeScriptToEvaluateOnNewDocument", Params, False
    End If

    '6. 結果
    If Reloaded Then
        Debug.Print "[Config] " & Host.CurrentTargetID & " " & IIf(Action = cfgApply, "反映しました ", "元に戻しました ") & EvalText(Host, CheckScript())
        RunOnHost = True
    Else
        Debug.Print "[Config] " & Host.CurrentTargetID & " 読み込み直しを待ちきれませんでした(" & ReloadTimeoutSec & " 秒)。キャンバスのシートを表示してから、もう一度実行してください"
    End If
    Exit Function

Failed:
    Debug.Print "[Config] " & Host.CurrentTargetID & " 処理できませんでした: " & Err.Description
End Function

'***************************************************************************************************
'* 機能　　：読み込み直しが終わるのを待ちます
'---------------------------------------------------------------------------------------------------
'* 返り値　：終わったら True
'* 引数　　：NeedPatch      True なら、差し替え(window.__codeBlockPatched)が入るまで待つ
'---------------------------------------------------------------------------------------------------
'* 詳細説明：・差し替えは、Excel がキャンバスを作るときに入ります(SettingsProvider を渡すときに見つけて差し替える)。
'              Desktop 版の非アクティブなシートのキャンバスも、ページの読み込み直しで作られます
'            ・読み込み直しの途中は jsEval が失敗することがあるので、失敗は読み飛ばします
'***************************************************************************************************
Private Function WaitReloaded(Host As CDPContext, NeedPatch As Boolean) As Boolean
    Dim TimerStart As Double: TimerStart = CDPHelpers.TimerCounter
    Dim State As String
    Do
        CDPHelpers.Sleep 0.5
        State = EvalText(Host, "(window.__cfgReloading ? 'old' : document.readyState) + (window.__codeBlockPatched ? ':patched' : '')")
        If State = "complete:patched" Then WaitReloaded = True: Exit Function
        If Not NeedPatch And State = "complete" Then WaitReloaded = True: Exit Function
    Loop Until CDPHelpers.TimerCounter - TimerStart > ReloadTimeoutSec * 1000
End Function

'***************************************************************************************************
'* 機能　　：JavaScript を実行して、結果を文字列で返します(例外や接続の失敗は、空の文字列にします)
'***************************************************************************************************
Private Function EvalText(Host As CDPContext, Js As String) As String
    Dim Result As Variant
    On Error Resume Next
    Result = Host.jsEval(Js, returnByValue:=True, StopApiError:=False)
    If Not IsError(Result) And Not IsObject(Result) Then EvalText = CStr(Result)
    On Error GoTo 0
End Function

'***************************************************************************************************
'* 機能　　：キャンバスのページ(タイトルが CanvasHostTitle のページ)の数を数えます
'* 詳細説明：前の実行が途中で止まって、DoneMark が残ったページも数えます(最後に印を外すため)
'***************************************************************************************************
Private Function CountHostPages(Browser As CDPBrowser) As Long
    Dim Targets As BiDiCDPJConv, i As Long, Title As String
    Set Targets = Browser.ExecuteCDP("Target.getTargets").NodeKey("targetInfos")
    For i = 0 To Targets.Count - 1
        Title = Targets.NodeAt(i).StringKey("title")
        If Targets.NodeAt(i).StringKey("type") = "page" And (Title = CanvasHostTitle Or Title = CanvasHostTitle & DoneMark) Then
            CountHostPages = CountHostPages + 1
        End If
    Next
End Function

'***************************************************************************************************
'* 機能　　：ページの読み込み前に入れる、差し替えの JavaScript を作ります
'---------------------------------------------------------------------------------------------------
'* 詳細説明：・Excel は、SettingsProvider を Promise.resolve(new 〇〇()) の形で渡します。そこで Promise.resolve を包み、
'              getSetting と SettingsProvider を持つオブジェクトが来たら、そのクラスの getSetting を差し替えます
'            ・差し替えた getSetting は、window.__codeBlockOverrides にあるキーならその値を、無ければ元の値を返します
'            ・window.__codeBlockProvider に SettingsProvider を残し、キャンバス設定を確認 で読みます
'* 注意事項：Excel の中のコードの作りに頼っているので、Office の更新で効かなくなることがあります。
'            そのときは差し替えが入らず、WaitReloaded が待ちきれずに終わります(キャンバスは既定値のまま動きます)
'***************************************************************************************************
Private Function HookScript() As String
    Dim Js As String
    Js = "(function () {"
    Js = Js & "  window.__codeBlockOverrides = Object.assign(" & OverridesJson() & ", " & ExtraSettingsJson & ");"
    Js = Js & "  function patch(v) {"
    Js = Js & "    var p = Object.getPrototypeOf(v);"
    Js = Js & "    if (!p || !Object.getOwnPropertyDescriptor(p, 'getSetting') || !Object.getOwnPropertyDescriptor(p, 'SettingsProvider')) return;"
    Js = Js & "    window.__codeBlockProvider = v;"
    Js = Js & "    if (Object.getOwnPropertyDescriptor(p, '__cfgOriginal')) return;"
    Js = Js & "    Object.defineProperty(p, '__cfgOriginal', { value: p.getSetting });"
    Js = Js & "    p.getSetting = function (key) {"
    Js = Js & "      var o = window.__codeBlockOverrides;"
    Js = Js & "      if (o && Object.prototype.hasOwnProperty.call(o, key)) return o[key];"
    Js = Js & "      return this.__cfgOriginal.apply(this, arguments);"
    Js = Js & "    };"
    Js = Js & "    window.__codeBlockPatched = (window.__codeBlockPatched || 0) + 1;"
    Js = Js & "  }"
    Js = Js & "  var resolve = Promise.resolve;"
    Js = Js & "  Promise.resolve = function (v) {"
    Js = Js & "    try { if (v && typeof v === 'object' && typeof v.getSetting === 'function' && 'SettingsProvider' in v) patch(v); } catch (e) { }"
    Js = Js & "    return resolve.apply(this, arguments);"
    Js = Js & "  };"
    Js = Js & "})();"
    HookScript = Js
End Function

'***************************************************************************************************
'* 機能　　：devOnly の定数から、上書きする設定の JSON を作ります
'***************************************************************************************************
Private Function OverridesJson() As String
    OverridesJson = "{" & _
        """codeBlock.devOnly.disableWebPreviewerHealthChecks"": " & LCase$(CStr(DevDisableHealthChecks)) & ", " & _
        """codeBlock.devOnly.showCopyCode"": " & LCase$(CStr(DevShowCopyCode)) & ", " & _
        """codeBlock.devOnly.enableBootPerfTracking"": " & LCase$(CStr(DevEnableBootPerfTracking)) & ", " & _
        """codeBlock.devOnly.simulateMobileForCodePage"": " & LCase$(CStr(DevSimulateMobileForCodePage)) & "}"
End Function

'***************************************************************************************************
'* 機能　　：いま効いている値を JSON の文字列で返す JavaScript を作ります
'---------------------------------------------------------------------------------------------------
'* 詳細説明：差し替えが入っていないページでは、SettingsProvider に手が届かないので、"差し替えなし(既定値)" と返します
'***************************************************************************************************
Private Function CheckScript() As String
    Dim Js As String
    Js = "(function () {"
    Js = Js & "  var p = window.__codeBlockProvider, o = window.__codeBlockOverrides || {};"
    Js = Js & "  if (!p || !window.__codeBlockPatched) return '差し替えなし(既定値)';"
    Js = Js & "  var keys = ['devOnly.disableWebPreviewerHealthChecks', 'devOnly.showCopyCode', 'devOnly.enableBootPerfTracking', 'devOnly.simulateMobileForCodePage'];"
    Js = Js & "  Object.keys(o).forEach(function (k) { k = k.replace(/^codeBlock\./, ''); if (keys.indexOf(k) < 0) keys.push(k); });"
    Js = Js & "  var r = {};"
    Js = Js & "  keys.forEach(function (k) { r[k] = p.getSetting('codeBlock.' + k, null); });"
    Js = Js & "  return JSON.stringify(r);"
    Js = Js & "})()"
    CheckScript = Js
End Function

'***************************************************************************************************
'* 機能　　：Desktop 版は Excel の WebView2(DashDebugPort)、Web 版は Edge(DevToolsActivePort)に接続します
'---------------------------------------------------------------------------------------------------
'* 返り値　：接続した CDPBrowser。接続できないときは Nothing
'* 注意事項：Desktop 版の UserDataDir は、環境によっては違う場合があるため、その場合は調整が必要です
'***************************************************************************************************
Private Function ConnectHostBrowser() As CDPBrowser
    On Error GoTo Failed
    Dim UserName As String
    Dim WebSocketCDP As CDPCoreViaWebSocket: Set WebSocketCDP = New CDPCoreViaWebSocket
    Dim Connected As Boolean

    '1. WebSocket で接続
    If UseWebExcel Then
        UserName = WebUserDataName
        BrowserCapabilities.Set_UserDataDirName = UserName
        Connected = WebSocketCDP.AutoConnectDevToolsActivePort(BrowserCapabilities)
    Else
        UserName = Environ("LOCALAPPDATA") & "\Microsoft\Office\16.0\Wef\webview2\2\1\EBWebView"
        Set BrowserCapabilities = Nothing
        Connected = WebSocketCDP.AutoConnectBrowserCDP(UserName, DashDebugPort)
    End If
    If Not Connected Then
        Debug.Print "[Config] 接続できませんでした(" & IIf(UseWebExcel, "Edge のリモートデバッグの許可", "ポート " & DashDebugPort) & " を確かめてください)"
        Exit Function
    End If

    '2. WebSocket モードとして、CDPBrowser につなぐ
    ReattachOptions.Set_WebSocketMode(WebSocketCDP) = UserName
    Dim Browser As CDPBrowser: Set Browser = New CDPBrowser
    Browser.reattach ReattachOptions
    Set ConnectHostBrowser = Browser
    Exit Function

Failed:
    Debug.Print "[Config] 接続できませんでした: " & Err.Description
    Set ConnectHostBrowser = Nothing
End Function
