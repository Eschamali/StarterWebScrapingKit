Attribute VB_Name = "Demo_WebView2SheetGeolocation"
'***************************************************************************************************
'               Excel キャンバスで、位置情報(navigator.geolocation)を使う Demo です
'
'   キャンバスの中の navigator.geolocation は、権限ポリシーで止められていて、そのままでは現在地を取れません。
'   ただ、キャンバスの実行環境には、現在地を Excel のページ(excel.html)に代わりに取ってもらう仕掛けがあります。
'   Excel がキャンバスを作るときの設定(config)に sandboxPermissions.geolocation が入っていると、
'   キャンバスの navigator.geolocation が差し替えられ、getCurrentPosition を呼ぶと Excel のページが現在地を取って返します。
'   今の Excel はこの設定を渡さないので、この Demo は、Excel のページを読み込み直す前に、設定に足す JavaScript を CDP で仕込みます。
'   現在地は CDP のコマンド(Emulation.setGeolocationOverride など)で入れるのではなく、キャンバスの JavaScript が取ります。
'
'       ・ExcelDashboardCollection.cls / ExcelDashboard.cls をインポートしたうえでご利用ください
'       ・Desktop 版は、Demo_WebView2Sheet の DebugModeCodeEditorInit で、デバッグポート(DashDebugPort)を開けてから使います
'       ・Web 版は、Edge の「edge://inspect/#remote-debugging」で、リモートデバッグを許可してから使います
'       ・キャンバスの仕掛けは watchPosition に対応していないので、キャンバスは getCurrentPosition を呼び直して更新します
'       ・Web 版は、SharePoint / OneDrive のページが Excel の iframe に位置情報を許していないため、そのままでは Excel のページも
'         現在地を取れません。そこで、その iframe の allow 属性に geolocation を足し、Excel を読み込み直してから使います
'         (Excel の作業中の画面は読み込み直されます。ブラウザーのタブを読み込み直すと、足した許可は消えます)
'       ・現在地を取るときは、Desktop 版は確認なしで、Web 版は初回に Edge の確認が出ます(2026/12/08 時点)
'***************************************************************************************************
Option Explicit



'***************************************************************************************************
'                                   ■■■ 接続設定 ■■■
'***************************************************************************************************
Private Const UseWebExcel       As Boolean = False                  'True: Web 版の Excel(Edge)　False: Desktop 版の Excel
Private Const DashDebugPort     As Long = 9222                      'Desktop 版: CDP ポート(Demo_WebView2Sheet の OpenDesktopExcelDebugPort と同じ値)
Private Const WebUserDataName   As String = "User Data"             'Web 版: 普段使いの Edge のユーザーデータ フォルダー名(DevToolsActivePort ファイルの場所)
Private Const CanvasHostTitle   As String = "キャンバス"            'Desktop 版: キャンバスを表示する Excel のページ(excel.html)のタイトル。表示言語が違うときは合わせてください
Private Const DoneMark          As String = " [geo]"                'Desktop 版: 見終わったページに、一時的に付けるタイトルの印(最後に外します)
Private Const ReloadTimeoutSec  As Double = 20                      '読み込み直しを待つ秒数
Private Const ShowTimeoutSec    As Double = 15                      'キャンバスを作ってから、そのページが表示されるのを待つ秒数
Private Const WebTopUrl         As String = "Doc.aspx"              'Web 版: Excel を埋め込んでいるページ(SharePoint / OneDrive)の URL の一部
Private Const WebReloadTimeoutSec As Double = 40                    'Web 版: Excel を読み込み直して、キャンバスのページが出てくるのを待つ秒数



'***************************************************************************************************
'                                   ■■■ キャンバスの設定 ■■■
'***************************************************************************************************
Private Const GeoCanvasName     As String = "位置情報"              '作るキャンバスの名前(ほかのシートと同じ名前にはできません)
Private Const AutoRefreshSec    As Long = 30                        'キャンバスの「取り直す」をオンにしたときの間隔(秒)



'***************************************************************************************************
'                                   ■■■ 内部用 ■■■
'***************************************************************************************************
Private Enum GeoAction
    geoEnable = 1       '位置情報を足す JavaScript を仕込んで、読み込み直す
    geoDisable = 2      '何も仕込まずに読み込み直す(Excel の既定に戻る)
End Enum



'***************************************************************************************************
'                                   ■■■ 実行用 ■■■
'***************************************************************************************************
'* 機能　　：位置情報のキャンバスを作り、そのキャンバスで位置情報を使えるようにします
'---------------------------------------------------------------------------------------------------
'* 詳細説明：・同じ名前(GeoCanvasName)のキャンバスがあれば、消してから作り直します(手で書き換えた中身は消えます)
'            ・Desktop 版は、作る前と後でキャンバスのページを比べて、新しくできたページだけを対象にします。
'              Desktop 版のキャンバスのページは、シートを切り替えても document.visibilityState が visible のままで、
'              表示しているかでは見分けられないためです
'            ・Web 版は、作ったキャンバスを表示して、そのページを対象にします
'* 注意事項：・コードエディターを開いておいてください(キャンバスは、コードエディターの Office.js で、アクティブなブックに作ります)
'            ・Excel のページを読み込み直すので、キャンバスは最初から動き直します
'***************************************************************************************************
Sub 位置情報キャンバスを作る()
    Const AppTitle As String = "Excel キャンバスの位置情報"

    '1. コードエディターに接続
    Dim CodeEditor As CDPContext: Set CodeEditor = ConnectCodeEditor()
    If CodeEditor Is Nothing Then MsgBox "コードエディターへの接続の確認ができませんでした", vbCritical, AppTitle: Exit Sub

    '2. 今あるキャンバスのページを覚えておく(作ったキャンバスのページと見分けるため)
    Dim Before As Dictionary
    If Not UseWebExcel Then Set Before = HostTargetIds(CodeEditor.ThisCDPBrowser)

    '3. 同じ名前のキャンバスがあれば消してから作り、前面に出す
    Dim Dashboards As ExcelDashboardCollection: Set Dashboards = New ExcelDashboardCollection
    Dashboards.Init CodeEditor
    Dim GeoCanvas As ExcelDashboard
    On Error GoTo Failed
    Set GeoCanvas = Dashboards.GetItemOrNullObject(GeoCanvasName)
    If Not GeoCanvas.IsNullObject Then GeoCanvas.Delete
    Set GeoCanvas = Dashboards.Add(GeoCanvasName, GeoCanvasHtml())
    GeoCanvas.Activate
    On Error GoTo 0
    CodeEditor.ThisCDPBrowser.DisconnectCDP

    '4. 作ったキャンバスのページで、位置情報を使えるようにする
    '   ※Web 版は、前に表示していたキャンバスのページを拾わないように、少し待ってから探す
    If UseWebExcel Then CDPHelpers.Sleep 2
    RunGeo geoEnable, ShowTimeoutSec, Before
    Exit Sub

Failed:
    MsgBox "キャンバスを作れませんでした: " & Err.Description, vbCritical, AppTitle
    CodeEditor.ThisCDPBrowser.DisconnectCDP
End Sub

'***************************************************************************************************
'* 機能　　：開いているキャンバスで、位置情報を使えるようにします(キャンバスを作り直さずに使うとき)
'---------------------------------------------------------------------------------------------------
'* 詳細説明：・Desktop 版は、開いているキャンバスすべて(非アクティブのシートや、ほかのブックのものも)が対象です。
'              Excel のページの側からは、どのページがどのキャンバスかを見分けられないためです
'            ・Web 版は、いま表示しているキャンバス(アクティブなシートの 1 枚)だけが対象です
'* 注意事項：・対象のキャンバスは、位置情報を使わないものも読み込み直します(キャンバスの中の状態は消えます)
'            ・Desktop 版は、Excel がそのページを閉じるまで(ブックを閉じるなど)、位置情報を使えるままです
'            ・Web 版は、シートを切り替えると Excel がページを作り直し、元に戻ります。そのときはもう一度実行してください
'***************************************************************************************************
Sub 開いているキャンバスで位置情報を使えるようにする()
    RunGeo geoEnable, 0, Nothing
End Sub

'***************************************************************************************************
'* 機能　　：位置情報を使えるようにしたページを、何も仕込まずに読み込み直します(Excel の既定に戻ります)
'***************************************************************************************************
Sub 位置情報を使えないように戻す()
    RunGeo geoDisable, 0, Nothing
End Sub



'***************************************************************************************************
'                                   ■■■ 本体 ■■■
'***************************************************************************************************
'* 機能　　：接続して、対象のページ(excel.html)ごとに Action を行います
'---------------------------------------------------------------------------------------------------
'* 引数　　：Action         geoEnable / geoDisable
'            WaitSec        対象のページが見つかるまで待つ秒数。0 なら 1 回だけ探します
'            Exclude        Desktop 版: 対象から外すページの targetId(キー)。Nothing なら外しません
'***************************************************************************************************
Private Sub RunGeo(Action As GeoAction, WaitSec As Double, Exclude As Dictionary)
    Const AppTitle As String = "Excel キャンバスの位置情報"

    '1. ブラウザー(Desktop 版は Excel の WebView2、Web 版は Edge)に接続
    Dim Browser As CDPBrowser: Set Browser = ConnectHostBrowser()
    If Browser Is Nothing Then
        MsgBox "接続できませんでした(イミディエイト ウィンドウを見てください)", vbCritical, AppTitle
        Exit Sub
    End If

    '2. 対象のページを処理する。見つからなければ、WaitSec まで探し直す
    Dim Done As Long, Already As Long
    Dim TimerStart As Double: TimerStart = CDPHelpers.TimerCounter
    Do
        If UseWebExcel Then
            Done = RunOnWebHost(Browser, Action, Already)
        Else
            Done = RunOnDesktopHosts(Browser, Action, Exclude, Already)
        End If
        If Done > 0 Or Already > 0 Then Exit Do
        If CDPHelpers.TimerCounter - TimerStart > WaitSec * 1000 Then Exit Do
        CDPHelpers.Sleep 1
    Loop
    Browser.DisconnectCDP

    '3. 結果
    If Done > 0 Then
        MsgBox Done & " 個のキャンバスのページを読み込み直しました。" & vbLf & _
               IIf(Action = geoEnable, "キャンバスの「現在地を取得」で、現在地を取れます" & IIf(UseWebExcel, "(初めてのときは、Edge の確認で「許可」を押してください)", ""), "位置情報は使えなくなりました"), vbInformation, AppTitle
    ElseIf Already > 0 Then
        MsgBox IIf(Action = geoEnable, "どのキャンバスも、もう位置情報を使えます", "位置情報を使えるようにしたキャンバスはありません"), vbInformation, AppTitle
    Else
        MsgBox "キャンバスのページが見つかりませんでした" & vbLf & _
               "(キャンバスのシートを一度表示してから、もう一度実行してください)", vbExclamation, AppTitle
    End If
End Sub

'***************************************************************************************************
'* 機能　　：Desktop 版。キャンバスを表示しているページ(タイトルが CanvasHostTitle)を順に見て、要るものを処理します
'---------------------------------------------------------------------------------------------------
'* 返り値　：読み込み直したページの数
'* 引数　　：Exclude        対象から外すページの targetId(キー)。Nothing なら外しません
'            Already        処理が要らなかったページの数を足して返します
'                           (geoEnable: もう使えるページ、geoDisable: 使えるようにしていないページ)
'---------------------------------------------------------------------------------------------------
'* 詳細説明：ページはどれも同じ URL なので、タイトルで選びます。getTab はタイトルが完全に一致するページを先に返すため、
'            見たページのタイトルに DoneMark を付けて、次の getTab でまだのページを選びます。最後に印を外します
'***************************************************************************************************
Private Function RunOnDesktopHosts(Browser As CDPBrowser, Action As GeoAction, Exclude As Dictionary, ByRef Already As Long) As Long
    '1. 対象の数を数える
    Dim Total As Long: Total = CountHostPages(Browser)

    '2. まだのページを1つずつ見て、印を付ける
    Dim Host As CDPContext, i As Long, State As String
    For i = 1 To Total
        Set Host = Browser.getTab(tabName:=CanvasHostTitle)
        If Host Is Nothing Then Exit For
        If Host.Title(True) <> CanvasHostTitle Then Exit For    '完全一致が残っていない(印の付いたページが返ってきた)

        State = HostState(Host)
        If Not Exclude Is Nothing Then
            If Exclude.Exists(Host.CurrentTargetID) Then State = vbNullString   '作る前からあったページ
        End If
        If LenB(State) Then
            If (State = "on") = (Action = geoEnable) Then
                Already = Already + 1
            ElseIf RunOnHost(Host, Action) Then
                RunOnDesktopHosts = RunOnDesktopHosts + 1
            End If
        End If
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
'* 返り値　：読み込み直したページの数(0 か 1)
'* 注意事項：Web 版のブックを複数のタブで開いているときは、最初に見つかった 1 つだけを処理します
'***************************************************************************************************
Private Function RunOnWebHost(Browser As CDPBrowser, Action As GeoAction, ByRef Already As Long) As Long
    Dim Host As CDPContext
    Set Host = Browser.getTab(Url:="/excel.html", SearchTypeID:=kFrame)
    If Host Is Nothing Then Exit Function

    '1. Excel のページが位置情報を許されていなければ、埋め込み元のページで許可を足し、Excel を読み込み直す
    If Action = geoEnable And EvalText(Host, "String(document.featurePolicy.allowsFeature('geolocation'))") = "false" Then
        If Not AllowGeolocationOnWebFrame(Browser) Then Exit Function
        Set Host = WaitWebHostAllowed(Browser)
        If Host Is Nothing Then Exit Function
    End If

    '2. 位置情報を足す、または外す
    Dim State As String: State = HostState(Host)
    If LenB(State) = 0 Then Exit Function
    If (State = "on") = (Action = geoEnable) Then
        Already = 1
    ElseIf RunOnHost(Host, Action) Then
        RunOnWebHost = 1
    End If
End Function

'***************************************************************************************************
'* 機能　　：Web 版。Excel を埋め込んでいるページ(WebTopUrl)で、Excel の iframe に位置情報の許可を足し、Excel を読み込み直します
'---------------------------------------------------------------------------------------------------
'* 返り値　：読み込み直しを始めたら True
'---------------------------------------------------------------------------------------------------
'* 詳細説明：・SharePoint のページは、Excel の iframe(name が WacFrame_Excel_〇)の allow 属性で、カメラやマイクなどは
'              Excel に許していますが、位置情報(geolocation)は許していません。Excel の中では、キャンバスのページ(excel.html)の
'              iframe に geolocation を許しているので、ここを足せば、キャンバスのページまで届きます
'            ・allow 属性は、iframe を次に読み込んだときに効くので、Excel を読み込んだフォーム(target がその iframe)を送り直します
'* 注意事項：・Excel の作業中の画面は読み込み直されます(ブックは Excel が自動で保存しています)
'            ・ブラウザーのタブを読み込み直すと、足した許可は消えます。そのときはもう一度実行してください
'***************************************************************************************************
Private Function AllowGeolocationOnWebFrame(Browser As CDPBrowser) As Boolean
    Dim Outer As CDPContext: Set Outer = Browser.getTab(Url:=WebTopUrl)
    If Outer Is Nothing Then Debug.Print "[Geo] Excel を埋め込んでいるページが見つかりません(定数 WebTopUrl を確かめてください)": Exit Function

    Dim Js As String, Result As String
    Js = "(function () {"
    Js = Js & "  var f = document.querySelector('iframe[name^=""WacFrame_Excel""]');"
    Js = Js & "  if (!f) return 'no-frame';"
    Js = Js & "  var form = [].filter.call(document.forms, function (x) { return x.target === f.name; })[0];"
    Js = Js & "  if (!form) return 'no-form';"
    Js = Js & "  var allow = f.getAttribute('allow') || '';"
    Js = Js & "  if (!/(^|;)\s*geolocation(\s|;|$)/.test(allow)) f.setAttribute('allow', (allow ? allow + '; ' : '') + 'geolocation ' + new URL(form.action).origin);"
    Js = Js & "  setTimeout(function () { form.submit(); }, 0);"
    Js = Js & "  return 'reload';"
    Js = Js & "})()"
    Result = EvalText(Outer, Js)
    If Result = "reload" Then
        Debug.Print "[Geo] Excel の iframe に位置情報の許可を足して、Excel を読み込み直します"
        AllowGeolocationOnWebFrame = True
    Else
        Debug.Print "[Geo] Excel の iframe に位置情報の許可を足せませんでした(" & Result & ")"
    End If
End Function

'***************************************************************************************************
'* 機能　　：Web 版。Excel を読み込み直したあと、位置情報を許されたキャンバスのページが出てくるのを待ちます
'---------------------------------------------------------------------------------------------------
'* 返り値　：キャンバスのページ。WebReloadTimeoutSec までに出てこなければ Nothing
'* 注意事項：Excel が読み込み直したあとに、キャンバスのシートを表示していないと出てきません
'***************************************************************************************************
Private Function WaitWebHostAllowed(Browser As CDPBrowser) As CDPContext
    Dim Host As CDPContext
    Dim TimerStart As Double: TimerStart = CDPHelpers.TimerCounter
    Do
        CDPHelpers.Sleep 1
        Set Host = Browser.getTab(Url:="/excel.html", SearchTypeID:=kFrame)
        If Not Host Is Nothing Then
            If LenB(HostState(Host)) And EvalText(Host, "String(document.featurePolicy.allowsFeature('geolocation'))") = "true" Then
                Set WaitWebHostAllowed = Host
                Exit Function
            End If
        End If
    Loop Until CDPHelpers.TimerCounter - TimerStart > WebReloadTimeoutSec * 1000
    Debug.Print "[Geo] Excel を読み込み直したあと、キャンバスのページが見つかりませんでした(" & WebReloadTimeoutSec & " 秒)。" & _
                "キャンバスのシートを表示してから、もう一度実行してください"
End Function

'***************************************************************************************************
'* 機能　　：ページで位置情報を使えるようにしてあるかを返します
'---------------------------------------------------------------------------------------------------
'* 返り値　："on"(使えるようにしてある) / "off"(していない)。
'            キャンバスのページでない(loop.usercontent.microsoft の iframe が無い)ときや、読めないときは ""
'***************************************************************************************************
Private Function HostState(Host As CDPContext) As String
    HostState = EvalText(Host, "[].some.call(document.querySelectorAll('iframe'), function (f) { return /loop\.usercontent\.microsoft/.test(f.src); })" & _
                               " ? (window.__sandboxPermissionsAdded ? 'on' : 'off') : ''")
End Function

'***************************************************************************************************
'* 機能　　：1 つのページ(excel.html)に、Action を行います
'---------------------------------------------------------------------------------------------------
'* 返り値　：処理できたら True
'---------------------------------------------------------------------------------------------------
'* 詳細説明：geoEnable   1. Page.addScriptToEvaluateOnNewDocument で、位置情報を足す JavaScript(HookScript)を仕込む
'                        2. ページの中から location.reload() で読み込み直す(Web 版の iframe には Page.reload が使えないため)
'                        3. 足し終わるのを待ってから、仕込んだ JavaScript を外す(同じページの次の読み込みには入れない)
'            geoDisable  何も仕込まずに読み込み直す
'***************************************************************************************************
Private Function RunOnHost(Host As CDPContext, Action As GeoAction) As Boolean
    On Error GoTo Failed

    '1. 位置情報を足す JavaScript を仕込む
    '   ※Page.addScriptToEvaluateOnNewDocument は、Page ドメインが有効なときだけ効くので、先に有効にしておく
    Dim Params As Dictionary, ScriptId As String
    If Action = geoEnable Then
        Host.ExecuteCDP "Page.enable"
        Set Params = New Dictionary
        Params.Add "source", HookScript()
        ScriptId = Host.ExecuteCDP("Page.addScriptToEvaluateOnNewDocument", Params).StringKey("identifier")
    End If

    '2. 読み込み直して、待つ
    Host.jsEval "window.__geoReloading = true; setTimeout(function () { location.reload(); }, 0);"
    Dim Reloaded As Boolean: Reloaded = WaitReloaded(Host, Action = geoEnable)

    '3. 仕込んだ JavaScript を外す
    If LenB(ScriptId) Then
        Set Params = New Dictionary
        Params.Add "identifier", ScriptId
        Host.ExecuteCDP "Page.removeScriptToEvaluateOnNewDocument", Params, False
    End If

    '4. 結果
    If Reloaded Then
        Debug.Print "[Geo] " & Host.CurrentTargetID & IIf(Action = geoEnable, " 位置情報を使えるようにしました", " 元に戻しました")
        RunOnHost = True
    Else
        Debug.Print "[Geo] " & Host.CurrentTargetID & " 読み込み直しを待ちきれませんでした(" & ReloadTimeoutSec & " 秒)。" & _
                    IIf(Action = geoEnable, "Office の更新で、Excel の中の作りが変わったのかもしれません", "")
    End If
    Exit Function

Failed:
    Debug.Print "[Geo] " & Host.CurrentTargetID & " 処理できませんでした: " & Err.Description
End Function

'***************************************************************************************************
'* 機能　　：読み込み直しが終わるのを待ちます
'---------------------------------------------------------------------------------------------------
'* 返り値　：終わったら True
'* 引数　　：NeedGeo        True なら、設定に位置情報が入る(window.__sandboxPermissionsAdded)まで待つ
'---------------------------------------------------------------------------------------------------
'* 詳細説明：・設定に位置情報が入るのは、Excel がキャンバスを作るときです
'            ・読み込み直しの途中は jsEval が失敗することがあるので、失敗は読み飛ばします
'***************************************************************************************************
Private Function WaitReloaded(Host As CDPContext, NeedGeo As Boolean) As Boolean
    Dim TimerStart As Double: TimerStart = CDPHelpers.TimerCounter
    Dim State As String
    Do
        CDPHelpers.Sleep 0.5
        State = EvalText(Host, "(window.__geoReloading ? 'old' : document.readyState) + (window.__sandboxPermissionsAdded ? ':geo' : '')")
        If State = "complete:geo" Then WaitReloaded = True: Exit Function
        If Not NeedGeo And State = "complete" Then WaitReloaded = True: Exit Function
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
'* 機能　　：キャンバスのページ(タイトルが CanvasHostTitle のページ)の targetId を集めます
'---------------------------------------------------------------------------------------------------
'* 返り値　：targetId をキーにした Dictionary
'***************************************************************************************************
Private Function HostTargetIds(Browser As CDPBrowser) As Dictionary
    Dim Targets As BiDiCDPJConv, i As Long
    Dim Ids As Dictionary: Set Ids = New Dictionary
    Set Targets = Browser.ExecuteCDP("Target.getTargets").NodeKey("targetInfos")
    For i = 0 To Targets.Count - 1
        If Targets.NodeAt(i).StringKey("type") = "page" And Targets.NodeAt(i).StringKey("title") = CanvasHostTitle Then
            Ids(Targets.NodeAt(i).StringKey("targetId")) = True
        End If
    Next
    Set HostTargetIds = Ids
End Function

'***************************************************************************************************
'* 機能　　：ページの読み込み前に入れる、位置情報を足す JavaScript を作ります
'---------------------------------------------------------------------------------------------------
'* 詳細説明：・Excel は、キャンバスを作るとき、設定(browser と navigation.allowOpenExternal を持つオブジェクト)の
'              sandboxPermissions を読み、それを含めた設定をキャンバスへ送ります
'            ・そこで Object.prototype に sandboxPermissions の getter を置き、この設定から読まれたときだけ、
'              設定そのものに { geolocation: true } を足します。ほかのオブジェクトには undefined を返します
'            ・キャンバスは、受け取った設定に geolocation があると、navigator.geolocation を差し替えます。
'              現在地を頼まれた Excel のページは、自分の設定に geolocation があるのを確かめてから、現在地を取って返します
'            ・window.__sandboxPermissionsAdded に、足した回数を残します(待つときと、様子を見るときに使います)
'* 注意事項：Excel の中のコードの作りに頼っているので、Office の更新で効かなくなることがあります。
'            そのときは位置情報が入らず、WaitReloaded が待ちきれずに終わります(キャンバスは位置情報なしで動きます)
'***************************************************************************************************
Private Function HookScript() As String
    Dim Js As String
    Js = "(function () {"
    Js = Js & "  var perms = { geolocation: true };"
    Js = Js & "  function own(o, v) { Object.defineProperty(o, 'sandboxPermissions', { value: v, enumerable: true, writable: true, configurable: true }); }"
    Js = Js & "  Object.defineProperty(Object.prototype, 'sandboxPermissions', {"
    Js = Js & "    configurable: true, enumerable: false,"
    Js = Js & "    get: function () {"
    Js = Js & "      if (this && this !== Object.prototype && this.browser && this.navigation && 'allowOpenExternal' in this.navigation) {"
    Js = Js & "        own(this, perms);"
    Js = Js & "        window.__sandboxPermissionsAdded = (window.__sandboxPermissionsAdded || 0) + 1;"
    Js = Js & "        return perms;"
    Js = Js & "      }"
    Js = Js & "      return undefined;"
    Js = Js & "    },"
    Js = Js & "    set: function (v) { own(this, v); }"
    Js = Js & "  });"
    Js = Js & "})();"
    HookScript = Js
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
        Debug.Print "[Geo] 接続できませんでした(" & IIf(UseWebExcel, "Edge のリモートデバッグの許可", "ポート " & DashDebugPort) & " を確かめてください)"
        Exit Function
    End If

    '2. WebSocket モードとして、CDPBrowser につなぐ
    ReattachOptions.Set_WebSocketMode(WebSocketCDP) = UserName
    Dim Browser As CDPBrowser: Set Browser = New CDPBrowser
    Browser.reattach ReattachOptions
    Set ConnectHostBrowser = Browser
    Exit Function

Failed:
    Debug.Print "[Geo] 接続できませんでした: " & Err.Description
    Set ConnectHostBrowser = Nothing
End Function

'***************************************************************************************************
'* 機能　　：起動済みの「コードエディター」に接続します
'---------------------------------------------------------------------------------------------------
'* 返り値　：コードエディターのページ(CDPContext)。見つからない・接続できないときは Nothing
'* 注意事項：使い終わったら、`CodeEditor.ThisCDPBrowser.DisconnectCDP`で切断してください
'***************************************************************************************************
Private Function ConnectCodeEditor() As CDPContext
    Dim Browser As CDPBrowser: Set Browser = ConnectHostBrowser()
    If Browser Is Nothing Then Exit Function
    If UseWebExcel Then
        Set ConnectCodeEditor = Browser.getTab(Url:="index.html#/edit", SearchTypeID:=kFrame)
    Else
        Set ConnectCodeEditor = Browser.getTab(Url:="$$$$16#/edit")
    End If
    If ConnectCodeEditor Is Nothing Then Browser.DisconnectCDP
End Function



'***************************************************************************************************
'                                   ■■■ キャンバスの中身 ■■■
'***************************************************************************************************
'* 機能　　：現在地を表示するキャンバスの HTML を作ります
'---------------------------------------------------------------------------------------------------
'* 詳細説明：・navigator.geolocation が差し替えられているか(ブラウザー本来の Geolocation ではないか)で、使えるかを表示します
'            ・地図は出しません(キャンバスの CSP で、外の地図の画像や通信が止められているため)
'***************************************************************************************************
Private Function GeoCanvasHtml() As String
    Dim H As String
    H = H & "<!DOCTYPE html>" & vbLf
    H = H & "<html lang='ja'>" & vbLf
    H = H & "<head>" & vbLf
    H = H & "<meta charset='utf-8'>" & vbLf
    H = H & "<title>位置情報</title>" & vbLf
    H = H & "<style>" & vbLf
    H = H & "body{margin:0;padding:20px 24px;background:#0f172a;color:#e2e8f0;font-family:'Segoe UI','Meiryo',sans-serif}" & vbLf
    H = H & "h1{margin:0 0 10px;font-size:20px;color:#7dd3fc}" & vbLf
    H = H & "#state{margin:0 0 14px;padding:8px 12px;border-radius:6px;font-size:13px;max-width:640px}" & vbLf
    H = H & ".ok{background:#064e3b;color:#a7f3d0}.ng{background:#7f1d1d;color:#fecaca}" & vbLf
    H = H & ".bar{display:flex;gap:16px;align-items:center;margin-bottom:14px;font-size:13px}" & vbLf
    H = H & "button{padding:6px 16px;border:0;border-radius:6px;background:#0284c7;color:#fff;font-size:14px;cursor:pointer}" & vbLf
    H = H & "button:disabled{background:#475569;cursor:default}" & vbLf
    H = H & "table{border-collapse:collapse;font-size:14px;min-width:460px}" & vbLf
    H = H & "th,td{padding:6px 10px;border-bottom:1px solid #334155;text-align:left}" & vbLf
    H = H & "th{color:#94a3b8;font-weight:normal;width:110px}" & vbLf
    H = H & "td{font-variant-numeric:tabular-nums}" & vbLf
    H = H & "#msg{margin-top:10px;font-size:13px;color:#fca5a5;min-height:1em}" & vbLf
    H = H & "h2{font-size:14px;color:#94a3b8;margin:18px 0 6px;font-weight:normal}" & vbLf
    H = H & "#log{font-size:12px;color:#cbd5e1;margin:0;padding-left:22px}" & vbLf
    H = H & "</style>" & vbLf
    H = H & "</head>" & vbLf
    H = H & "<body>" & vbLf
    H = H & "<h1>現在地(キャンバスの navigator.geolocation)</h1>" & vbLf
    H = H & "<div id='state'></div>" & vbLf
    H = H & "<div class='bar'>" & vbLf
    H = H & "<button id='get'>現在地を取得</button>" & vbLf
    H = H & "<label><input type='checkbox' id='high'> 高い精度で測る(enableHighAccuracy)</label>" & vbLf
    H = H & "<label><input type='checkbox' id='auto'> " & AutoRefreshSec & " 秒ごとに取り直す</label>" & vbLf
    H = H & "</div>" & vbLf
    H = H & "<table>" & vbLf
    H = H & "<tr><th>緯度</th><td id='lat'>-</td></tr>" & vbLf
    H = H & "<tr><th>経度</th><td id='lon'>-</td></tr>" & vbLf
    H = H & "<tr><th>誤差</th><td id='acc'>-</td></tr>" & vbLf
    H = H & "<tr><th>高度</th><td id='alt'>-</td></tr>" & vbLf
    H = H & "<tr><th>向き・速さ</th><td id='move'>-</td></tr>" & vbLf
    H = H & "<tr><th>測った時刻</th><td id='time'>-</td></tr>" & vbLf
    H = H & "</table>" & vbLf
    H = H & "<div id='msg'></div>" & vbLf
    H = H & "<h2>取得の記録(新しい順に 10 件まで)</h2>" & vbLf
    H = H & "<ol id='log'></ol>" & vbLf
    H = H & "<script>" & vbLf
    H = H & "(function () {" & vbLf
    H = H & "  var $ = function (id) { return document.getElementById(id); };" & vbLf
    H = H & "  var canUse = !(typeof Geolocation === 'function' && navigator.geolocation instanceof Geolocation);" & vbLf
    H = H & "  var busy = false, timer = 0;" & vbLf
    H = H & "  $('state').className = canUse ? 'ok' : 'ng';" & vbLf
    H = H & "  $('state').textContent = canUse" & vbLf
    H = H & "    ? 'このキャンバスは位置情報を使えます(Excel のページが、代わりに現在地を取って返します)'" & vbLf
    H = H & "    : 'このキャンバスは、まだ位置情報を使えません。VBA の「位置情報キャンバスを作る」か「開いているキャンバスで位置情報を使えるようにする」を実行してください';" & vbLf
    H = H & "  function num(v, digits, unit) { return (typeof v === 'number' && isFinite(v)) ? v.toFixed(digits) + unit : '-'; }" & vbLf
    H = H & "  function show(p) {" & vbLf
    H = H & "    var c = p.coords || {}, t = new Date(p.timestamp || Date.now());" & vbLf
    H = H & "    $('lat').textContent = (c.latitude < 0 ? '南緯 ' : '北緯 ') + num(Math.abs(c.latitude), 6, '°');" & vbLf
    H = H & "    $('lon').textContent = (c.longitude < 0 ? '西経 ' : '東経 ') + num(Math.abs(c.longitude), 6, '°');" & vbLf
    H = H & "    $('acc').textContent = '± ' + num(c.accuracy, 0, ' m');" & vbLf
    H = H & "    $('alt').textContent = num(c.altitude, 1, ' m') + (typeof c.altitudeAccuracy === 'number' ? '(± ' + num(c.altitudeAccuracy, 0, ' m') + ')' : '');" & vbLf
    H = H & "    $('move').textContent = num(c.heading, 0, '°') + ' / ' + num(c.speed, 1, ' m/s');" & vbLf
    H = H & "    $('time').textContent = t.toLocaleString();" & vbLf
    H = H & "    var li = document.createElement('li');" & vbLf
    H = H & "    li.textContent = t.toLocaleTimeString() + '  ' + num(c.latitude, 6, '') + ', ' + num(c.longitude, 6, '') + '  (± ' + num(c.accuracy, 0, ' m') + ')';" & vbLf
    H = H & "    $('log').insertBefore(li, $('log').firstChild);" & vbLf
    H = H & "    while ($('log').children.length > 10) $('log').removeChild($('log').lastChild);" & vbLf
    H = H & "  }" & vbLf
    H = H & "  function locate() {" & vbLf
    H = H & "    if (busy) return;" & vbLf
    H = H & "    busy = true; $('get').disabled = true; $('msg').textContent = '測っています…';" & vbLf
    H = H & "    function done(text) { busy = false; $('get').disabled = false; $('msg').textContent = text; }" & vbLf
    H = H & "    try {" & vbLf
    H = H & "      navigator.geolocation.getCurrentPosition(" & vbLf
    H = H & "        function (p) { show(p); done(''); }," & vbLf
    H = H & "        function (e) { done('取れませんでした(' + e.code + '): ' + e.message); }," & vbLf
    H = H & "        { enableHighAccuracy: $('high').checked, timeout: 20000, maximumAge: 0 });" & vbLf
    H = H & "    } catch (e) { done('取れませんでした: ' + e); }" & vbLf
    H = H & "  }" & vbLf
    H = H & "  $('get').onclick = locate;" & vbLf
    H = H & "  $('auto').onchange = function () {" & vbLf
    H = H & "    clearInterval(timer); timer = 0;" & vbLf
    H = H & "    if (this.checked) { locate(); timer = setInterval(locate, " & AutoRefreshSec * 1000 & "); }" & vbLf
    H = H & "  };" & vbLf
    H = H & "  if (canUse) locate();" & vbLf
    H = H & "})();" & vbLf
    H = H & "</script>" & vbLf
    H = H & "</body>" & vbLf
    H = H & "</html>"
    GeoCanvasHtml = H
End Function
