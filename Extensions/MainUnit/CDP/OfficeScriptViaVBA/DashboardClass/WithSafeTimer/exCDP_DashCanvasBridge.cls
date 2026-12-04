VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "exCDP_DashCanvasBridge"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'***************************************************************************************************
'       Excel キャンバス(WebView2ワークシート)からワークシートへ書き戻す「橋渡し」の拡張クラスです
'   `exCDP_TemplateWithSafeTimer`(dev-xlflow：ForDevelopers/TemplateExtensions/CDP/Advanced)を元にしています
'                      https://github.com/cristianbuse/VBA-SafeTimer
'***************************************************************************************************
'* 機能　　：キャンバスから届いた行を、Office.js でテーブルへ書き込みます
'
'                キャンバス(#dash=名前 の子フレーム)                このClass                     コードエディター
'            ・window.__dashNotify('{"id", "rows"}')  → Runtime.bindingCalled → 行を預かる
'                                                                  SafeTimer(50ms)で TakeEvents
'                                                                  預かった行があれば    →  Office.js でテーブルへ書き込む
'---------------------------------------------------------------------------------------------------
'* 使い方　：Dim Bridge As exCDP_DashCanvasBridge: Set Bridge = New exCDP_DashCanvasBridge
'            Bridge.Init コードエディターのCDPContext           '接続はこのClassに預けます(StopBridge で切ります)
'            Bridge.StartBridge "survey", "SurveyAnswers"       '#dash=survey のキャンバス → テーブル SurveyAnswers
'            …
'            Bridge.StopBridge
'---------------------------------------------------------------------------------------------------
'* 詳細説明：・Application.OnTime(1秒ごと)の代わりに、SetTimer(VBA-SafeTimer)で 50ms ごとに非同期イベントを取り出します
'            ・キャンバスの中身は、iframe(target)のさらに内側の、sandbox の子フレーム(location.hash が「#dash=名前」)です。
'              外から JavaScript を流し込めないので、キャンバス側から行を渡してもらいます。
'              iframe(target)に Runtime.addBinding で window.__dashNotify を足すと、子フレームからも呼べて、
'              呼ばれると Runtime.bindingCalled(payload に渡した文字列)が届きます
'            ・payload は {"id": "名前", "rows": 行の2次元配列} の JSON 文字列です。id が違うものは無視します
'            ・キャンバスの iframe(target)は、どれも同じ URL なので、iframe を1つずつ Page.getFrameTree で覗いて、
'              子フレームの URL に「#dash=名前」があるものを探します
'            ・FallbackSecond ごとに、まだキャンバスがそこにあるか確かめ、見失っていたら探し直して、つなぎ直します
'            ・書き込みは Office.js(コードエディター)で行います。セルの編集中(Application.Ready が False)は書かずに待ちます
'* 注意事項：・SafeTimer.cls / LibTimers.bas / TimerForm.frm(.frx) を一緒にインポートしてください
'            ・橋渡しの動作中に、同じコードエディターへ別に接続し直すと、こちらの接続が切れて止まります
'            ・行は、キャンバスから受け取ったあとは、書き込めるまでこのClassが持っています(StopBridge のときに残っていれば表示します)
'            ・VBA を編集・リセットすると、タイマーごと止まります(SafeTimer の仕組み上、Excel は落ちません)
'***************************************************************************************************
Option Explicit



'***************************************************************************************************
'                               ■■■ 共通定義変数/定数 ■■■
'***************************************************************************************************
'ブラウザ制御オブジェクト
Private WithEvents ex_CDPContext    As CDPContext   'キャンバスの iframe(target)。Runtime.bindingCalled がここに届く
Attribute ex_CDPContext.VB_VarHelpID = -1
Private ex_CodeEditor               As CDPContext   'Office.js で書き込む先(コードエディター)。キャンバスを探すのにも使う
Private m_Scanner                   As CDPContext   'キャンバスを探すときに、iframe を1つずつ覗く用(見つかったら ex_CDPContext になる)

'定期実行オブジェクト
Private WithEvents st               As SafeTimer
Attribute st.VB_VarHelpID = -1

'内部使用用
Private Const ThisClassName         As String = "exCDP_DashCanvasBridge"
Private Const NotifyBindingName     As String = "__dashNotify"  'キャンバスから VBA へ行を渡す関数の名前(Runtime.addBinding)
Private Const MaxErrors             As Long = 5                 '続けてこの回数失敗したら止める

'ステート管理
Private m_LogID                     As String   'ログ識別ID
Private EnableBrowserEvents         As Boolean  'この拡張機能によるブラウザ非同期イベント処理を有効化するかしないかのスイッチング

'JavaScript を組み立てる用(InitJSList / SetJS)
Private JSList()                    As String
Private CurrentIndex                As Long
Private SetSplit                    As String

'橋渡しの設定
Private m_CanvasId                  As String   '「#dash=名前」の名前
Private m_TableName                 As String   '書き込むテーブル名
Private m_UpsertById                As Boolean  'True:1列目の ID で上書き(無ければ追加)　False:末尾に追加
Private m_FallbackMsec              As Double   'キャンバスを確かめる間隔・書き込みに失敗したときに書き直す間隔(ms)

'橋渡しの状態
Private m_Running                   As Boolean
Private m_Pending                   As String   'キャンバスから受け取って、まだ書き込めていない行(JSON の2次元配列)
Private m_Arrived                   As Boolean  '新しく行が届いた(次の回ですぐ書き込む)
Private m_LastCheck                 As Double   '最後にキャンバスを確かめた時刻(CDPHelpers.TimerCounter)
Private m_LastWrite                 As Double   '最後に書き込みを試みた時刻(CDPHelpers.TimerCounter)
Private m_Errors                    As Long     '続けての失敗回数
Private m_Received                  As Long     '受け取った行数の合計
Private m_Written                   As Long     '書き込んだ行数の合計



'***************************************************************************************************
'                               ■■■ 公開プロパティ ■■■
'***************************************************************************************************
'* 機能　　：非同期イベント処理を行うかのスイッチングです
'---------------------------------------------------------------------------------------------------
'* 詳細説明：スコープ範囲の調整にどうぞ。名称は、「Application.EnableEvents」から取りました
'***************************************************************************************************
Public Property Get EnableEvents() As Boolean
    EnableEvents = EnableBrowserEvents
End Property
Public Property Let EnableEvents(ByVal v As Boolean)
    EnableBrowserEvents = v
End Property

'***************************************************************************************************
'* 機能　　：橋渡しが動いているかを返します
'***************************************************************************************************
Public Property Get IsRunning() As Boolean
    IsRunning = m_Running
End Property

'***************************************************************************************************
'* 機能　　：これまでに書き込んだ行数の合計を返します
'***************************************************************************************************
Public Property Get WrittenRows() As Long
    WrittenRows = m_Written
End Property



'***************************************************************************************************
'                     ■■■ メインとなる機能拡張部分 非同期イベント編 ■■■
'***************************************************************************************************
'* 機能　　：キャンバスの iframe(target)向けの非同期イベントを処理します
'---------------------------------------------------------------------------------------------------
'* 詳細説明：Runtime.bindingCalled(キャンバスが window.__dashNotify を呼んだ)が来たら、行を預かるだけにします。
'            書き込むのは st_TimerCall の側で行います(イベント処理の中で、さらに CDP の結果待ちをしないため)
'***************************************************************************************************
Private Sub ex_CDPContext_ExEvent(methodName As String, RawJson As String)
    Const FromProcedureName As String = ThisClassName & ".ex_CDPContext_ExEvent"


    '1. 非同期イベント処理自体が無効状態なら、即抜け
    If Not EnableBrowserEvents Then Exit Sub

    '2. 処理したい対象の非同期イベント名を、各Case に記述してください。
    Select Case methodName
        Case "Runtime.bindingCalled"
            '3. 名前が違うもの(ほかの拡張が足した関数)は見ない
            Dim Params As BiDiCDPJConv: Set Params = BiDiCDPJConv.Parse(RawJson).NodeKey("params")
            If Params.StringKey("name") <> NotifyBindingName Then Exit Sub
            printMsg Trace_, "`" & methodName & "` was detected. Raw-Json : " & RawJson, FromProcedureName

            '4. payload {"id": "名前", "rows": [[…], …]} を読む。ほかのキャンバス宛て・読めないものは捨てる
            On Error GoTo Ignore
            Dim Payload As BiDiCDPJConv: Set Payload = BiDiCDPJConv.Parse(Params.StringKey("payload"))
            If Payload.StringKey("id") <> m_CanvasId Then Exit Sub
            Dim NewRows As BiDiCDPJConv: Set NewRows = Payload.NodeKey("rows")
            If NewRows Is Nothing Then Exit Sub
            If NewRows.Count = 0 Then Exit Sub

            '5. 預かる(書き込めていない行があれば、その後ろにつなげる)
            AppendPending NewRows.Stringify
            m_Received = m_Received + NewRows.Count
            m_Arrived = True

        Case Else
            Exit Sub

    End Select
    Exit Sub

Ignore:
    Debug.Print "[Bridge] 読めない payload を捨てました: " & Err.description
End Sub



'***************************************************************************************************
'                               ■■■ VBA-SafeTimer 機能 ■■■
'***************************************************************************************************
'* 機能　　：橋渡しの1回分です。SetTimer から TickMsec ごとに呼ばれます
'---------------------------------------------------------------------------------------------------
'* 詳細説明：1. 届いている非同期イベントを取り出す(キャンバスから行が届いていれば、m_Pending に積まれる)
'            2. FallbackSecond ごとに、キャンバスがまだそこにあるか確かめる。見失っていたら探し直す
'            3. 預かった行があれば、テーブルへ書き込む(届いたらすぐ。失敗したときは FallbackSecond ごとに書き直す)
'* 注意事項：`TakeEvents`プロシージャ内にて`DoEvents`が呼ばれると、`SetTimer`のイベント処理の仕様で、このプロシージャが再度呼ばれスタックが積み重なります。
'           スタック領域不足を防ぐため常に1スタック分にすること
'***************************************************************************************************
Private Sub st_TimerCall(ByVal wTime As Long, varData As Variant)
    '1. 既に`TakeEvents`プロシージャに入ってる場合は、多重介入によるスタック領域不足を防ぐため即抜け
    Static isInnerTakeEvents As Boolean
    If isInnerTakeEvents Then Exit Sub
    If Not m_Running Then Exit Sub

    '2. フラグを`True`にして、多重介入を阻止し、イベント取り出し処理へ
    isInnerTakeEvents = True
    On Error GoTo Failed

    '2-1. 届いている非同期イベントを取り出す
    TakeEvents

    '2-2. ときどき、キャンバスがまだそこにあるか確かめる。見失っていたら探し直す
    If CDPHelpers.TimerCounter - m_LastCheck >= m_FallbackMsec Then
        m_LastCheck = CDPHelpers.TimerCounter
        If Not HasCanvas(ex_CDPContext) Then AttachCanvas
    End If

    '2-3. 預かった行があれば、テーブルへ書き込む
    If Len(m_Pending) > 2 Then
        If m_Arrived Or CDPHelpers.TimerCounter - m_LastWrite >= m_FallbackMsec Then WritePending
    End If

    '3. 終わったら、元に戻す
    m_Errors = 0
    isInnerTakeEvents = False
    Exit Sub

Failed:
    m_Errors = m_Errors + 1
    Debug.Print "[Bridge] " & Format$(Now, "hh:nn:ss") & " 失敗(" & m_Errors & "回目): " & Err.description
    isInnerTakeEvents = False
    If m_Errors >= MaxErrors Then
        Debug.Print "[Bridge] 続けて失敗したので止めます"
        StopBridge
    End If
End Sub

'***************************************************************************************************
'* 機能　　：WindowsAPI - SetTimer による定期的なブラウザ非同期イベントの監視を開始します
'---------------------------------------------------------------------------------------------------
'* 引数    ：msec       イベント監視間隔(ms) ※デフォルトは50ms
'            varData    `st_TimerCall`に渡したい追加データ  ※このClassでは未使用です
'***************************************************************************************************
Private Sub StartAsyncTakeEvents(Optional msec As Long = 50, Optional addData As Variant)
    Set st = New SafeTimer
    st.StartTimer msec, addData
End Sub



'***************************************************************************************************
'                           ■■■ メインとなる機能拡張部分編 ■■■
'***************************************************************************************************
'* 機能　　：橋渡しを始めます
'---------------------------------------------------------------------------------------------------
'* 返り値　：始められたら True(Init していないときは False)
'* 引数　　：CanvasId       行を受け取るキャンバスの「#dash=名前」の名前(例："survey")。キャンバスが payload の id に入れる名前と同じ
'            TableName      書き込むテーブル名
'            UpsertById     False(既定)：受け取った行を、テーブルの末尾に書き足します
'                           True　　　　：1列目を ID として、同じ ID の行を上書きします。無ければ書き足します
'            TickMsec       非同期イベントを取り出す間隔(ms)
'            FallbackSecond キャンバスを確かめる間隔・書き込みに失敗したときに書き直す間隔(秒)
'---------------------------------------------------------------------------------------------------
'* 詳細説明：キャンバスが見つからなくても始めて、FallbackSecond ごとに探し直します(表示されたら受け取り始めます)
'***************************************************************************************************
Public Function StartBridge(CanvasId As String, TableName As String, Optional UpsertById As Boolean, Optional TickMsec As Long = 50, Optional FallbackSecond As Double = 2) As Boolean
    Const FromProcedureName As String = ThisClassName & ".StartBridge"


    '1. Init で受け取った接続が無ければ、始めない
    If ex_CodeEditor Is Nothing Then Debug.Print "[Bridge] Init で、コードエディターの CDPContext を渡してください": Exit Function
    If m_Running Then StopTimer

    '2. 状態を初期化
    m_CanvasId = CanvasId
    m_TableName = TableName
    m_UpsertById = UpsertById
    m_FallbackMsec = IIf(FallbackSecond < 0.2, 0.2, FallbackSecond) * 1000
    m_Pending = vbNullString
    m_Arrived = False
    m_Errors = 0
    m_Received = 0
    m_Written = 0
    m_LastWrite = 0
    m_LastCheck = CDPHelpers.TimerCounter

    '3. キャンバスを探して、行を渡す関数を足す(表示した直後は読み込みを待つため、数秒探す)
    If Not AttachCanvas(5) Then Debug.Print "[Bridge] まだキャンバス(#dash=" & CanvasId & ")が見つかりません。表示されたら受け取り始めます"

    '4. 開始
    m_Running = True
    StartAsyncTakeEvents IIf(TickMsec < 10, 10, TickMsec)
    Debug.Print "[Bridge] 開始しました(キャンバス #dash=" & CanvasId & " → テーブル " & TableName & "、" & IIf(UpsertById, "ID で上書き", "末尾に追加") & ")"
    printMsg info_, "The bridge has started. canvas: #dash=" & CanvasId & " table: " & TableName, FromProcedureName
    StartBridge = True
End Function

'***************************************************************************************************
'* 機能　　：橋渡しを止めて、接続を切ります
'---------------------------------------------------------------------------------------------------
'* 注意事項：タイマーの中(st_TimerCall)からも呼ばれるので、SafeTimer 自体は捨てずにタイマーだけ止めます
'***************************************************************************************************
Public Sub StopBridge()
    If Not m_Running And ex_CodeEditor Is Nothing Then Exit Sub

    '1. タイマーを止める
    StopTimer
    m_Running = False

    '2. 書き込めずに残った行があれば、見えるようにしておく
    If Len(m_Pending) > 2 Then Debug.Print "[Bridge] 書き込めなかった行: " & m_Pending

    '3. キャンバスから、行を渡す関数を外して、切断
    On Error Resume Next
    If Not ex_CDPContext Is Nothing Then ex_CDPContext.ExecuteCDP "Runtime.removeBinding", BindingParams(), False
    If Not ex_CodeEditor Is Nothing Then ex_CodeEditor.ThisCDPBrowser.DisconnectCDP
    On Error GoTo 0
    Set ex_CDPContext = Nothing
    Set m_Scanner = Nothing
    Set ex_CodeEditor = Nothing
    Debug.Print "[Bridge] 止めました(受け取った行: " & m_Received & "、書き込んだ行: " & m_Written & ")"
End Sub

'***************************************************************************************************
'* 機能　　：キャンバス(#dash=名前)を持つ iframe(target)を探して、行を渡す関数(window.__dashNotify)を足します
'---------------------------------------------------------------------------------------------------
'* 返り値　：見つかって、つなげたら True
'* 引数　　：RetrySecond    見つかるまで探し続ける秒数(0 なら1回だけ)
'---------------------------------------------------------------------------------------------------
'* 詳細説明：1. getTab で、どれか1つの iframe(target)の CDPContext を作る(覗く用。ここで1つだけ)
'            2. Target.getTargets の iframe を順に、CurrentSessionID を付け替えて覗き、子フレームに「#dash=名前」があるかを見る
'            3. 見つかったら Runtime.addBinding で window.__dashNotify を足し、非同期イベントの受け取り先にする
'***************************************************************************************************
Private Function AttachCanvas(Optional RetrySecond As Double) As Boolean
    Dim Browser As CDPBrowser: Set Browser = ex_CodeEditor.ThisCDPBrowser
    Dim timerStart As Double: timerStart = CDPHelpers.TimerCounter

    '0. 前につないでいたもの(見失ったもの)は、覗く用に回す
    If Not ex_CDPContext Is Nothing Then
        If m_Scanner Is Nothing Then Set m_Scanner = ex_CDPContext
        Set ex_CDPContext = Nothing
    End If

    Do
        '1. 覗く用の CDPContext を用意する(iframe が1つも無ければ、まだ探せない)
        If m_Scanner Is Nothing Then Set m_Scanner = Browser.getTab(SearchTypeID:=kFrame)

        If Not m_Scanner Is Nothing Then
            '2. iframe(target)を順に覗く
            Dim Targets As BiDiCDPJConv, i As Long, TargetId As String, SessionId As String
            Set Targets = Browser.ExecuteCDP("Target.getTargets").NodeKey("targetInfos")
            For i = 0 To Targets.Count - 1
                If Targets.NodeAt(i).StringKey("type") = "iframe" Then
                    TargetId = Targets.NodeAt(i).StringKey("targetId")
                    If m_Scanner.CurrentTargetID <> TargetId Then
                        '消えかけの iframe などで失敗しても、次の iframe を覗く
                        On Error Resume Next
                        SessionId = vbNullString
                        SessionId = Browser.attachToTab(TargetId)
                        If LenB(SessionId) Then m_Scanner.CurrentSessionID = SessionId
                        On Error GoTo 0
                    End If
                    If m_Scanner.CurrentTargetID = TargetId Then
                        If HasCanvas(m_Scanner) Then
                            '3. 見つかった。行を渡す関数を足して、非同期イベントの受け取り先にする
                            m_Scanner.ExecuteCDP "Runtime.addBinding", BindingParams()
                            Set ex_CDPContext = m_Scanner
                            Set m_Scanner = Nothing
                            Debug.Print "[Bridge] " & Format$(Now, "hh:nn:ss") & " キャンバス(#dash=" & m_CanvasId & ")につなぎました"
                            AttachCanvas = True
                            Exit Function
                        End If
                    End If
                End If
            Next
        End If

        '4. 見つからなければ、少し待って探し直す(RetrySecond まで)
        If CDPHelpers.TimerCounter - timerStart >= RetrySecond * 1000 Then Exit Function
        CDPHelpers.Sleep 0.3
    Loop
End Function

'***************************************************************************************************
'* 機能　　：その iframe(target)の子フレームに、このキャンバス(#dash=名前)があるかを返します
'***************************************************************************************************
Private Function HasCanvas(Frame As CDPContext) As Boolean
    If Frame Is Nothing Then Exit Function
    Dim Tree As BiDiCDPJConv
    Set Tree = Frame.ExecuteCDP("Page.getFrameTree", StopCDPError:=False)
    If Tree Is Nothing Then Exit Function
    HasCanvas = InStr(Tree.Stringify, "#dash=" & m_CanvasId & """") > 0
End Function

'***************************************************************************************************
'* 機能　　：預かった行を、テーブルへ書き込みます
'---------------------------------------------------------------------------------------------------
'* 詳細説明：・セルの編集中(Application.Ready が False)は、書かずに次の回へ回します
'            ・書き込みの間に届いた行は、書き込んだ分の後ろに残ります
'***************************************************************************************************
Private Sub WritePending()
    m_Arrived = False
    m_LastWrite = CDPHelpers.TimerCounter

    '1. セルの編集中は書かない(Office.js が編集の終わりを待つため)
    If Not Application.Ready Then Exit Sub

    '2. テーブルへ書き込む
    Dim Sending As String: Sending = m_Pending
    Dim result As String: result = WriteRows(Sending)
    Debug.Print "[Bridge] " & Format$(Now, "hh:nn:ss") & " " & result & " " & Sending

    '3. 書けた分を外す(失敗したら残しておき、FallbackSecond ののちに書き直す)
    If Left$(result, 3) = "OK:" Then
        m_Written = m_Written + Val(Mid$(result, 4))
        If Len(m_Pending) > Len(Sending) Then
            m_Pending = "[" & Mid$(m_Pending, Len(Sending) + 1)
        Else
            m_Pending = vbNullString
        End If
    End If
End Sub

'***************************************************************************************************
'* 機能　　：受け取った行(JSON の2次元配列)を、預かっている行の後ろにつなげます
'***************************************************************************************************
Private Sub AppendPending(RowsJson As String)
    If Len(m_Pending) <= 2 Then
        m_Pending = RowsJson
    Else
        m_Pending = Left$(m_Pending, Len(m_Pending) - 1) & "," & Mid$(RowsJson, 2)
    End If
End Sub

'***************************************************************************************************
'* 機能　　：行の2次元配列の JSON を、Office.js でテーブルへ書き込みます
'---------------------------------------------------------------------------------------------------
'* 返り値　："OK: 書き込んだ行数 …" / "NG: …"
'***************************************************************************************************
Private Function WriteRows(RowsJson As String) As String
    Dim args(1) As Dictionary
    Set args(0) = Arg(m_TableName)
    Set args(1) = Arg(RowsJson)

    Dim FunctionJs As String
    If m_UpsertById Then FunctionJs = JS_UpsertRows() Else FunctionJs = JS_AppendRows()

    Dim result
    CDPHelpers.SetVar(result) = ex_CodeEditor.jsEval(FunctionJs, objectArguments:=args, awaitPromise:=True)
    If IsError(result) Then
        WriteRows = "NG: JavaScript exception: " & ex_CodeEditor.LastJavaScriptException.Stringify
    Else
        WriteRows = CStr(result)
    End If
End Function

'***************************************************************************************************
'* 機能　　：タイマーだけを止めます(SafeTimer 自体は捨てません)
'***************************************************************************************************
Private Sub StopTimer()
    If Not st Is Nothing Then st.StartTimer 0
End Sub

'***************************************************************************************************
'* 機能　　：Runtime.addBinding / removeBinding の引数({"name": "__dashNotify"})を作ります
'***************************************************************************************************
Private Function BindingParams() As Dictionary
    Set BindingParams = New Dictionary
    BindingParams.Add "name", NotifyBindingName
End Function

'***************************************************************************************************
'* 機能　　：Runtime.callFunctionOn の arguments の1要素({"value": 値})を作ります
'***************************************************************************************************
Private Function Arg(value As Variant) As Dictionary
    Dim Item As Dictionary: Set Item = New Dictionary
    Item.Add "value", value
    Set Arg = Item
End Function



'***************************************************************************************************
'                         ■■■ Office.js を呼ぶ JavaScript(テーブルへの書き込み) ■■■
'***************************************************************************************************
'* 詳細説明：DashCanvas_Common の JS_AppendRows / JS_UpsertRows と同じものです。結果は "OK: …" / "NG: …" の文字列で返します
'***************************************************************************************************
'* 機能　　：テーブルの末尾に行を書き足す
'---------------------------------------------------------------------------------------------------
'* 引数　　：tableName, rowsJson(行の2次元配列の JSON)
'***************************************************************************************************
Private Function JS_AppendRows() As String
    InitJSList(vbLf) = 22    '行数 - 1(JSList の上限)
    SetJS = "async function (tableName, rowsJson) {"
    SetJS = "    try {"
    SetJS = "        const rows = JSON.parse(rowsJson);"
    SetJS = "        if (!rows.length) { return ""OK: 0""; }"
    SetJS = "        return await Excel.run(async (context) => {"
    SetJS = "            const t = context.workbook.tables.getItem(tableName);"
    SetJS = "            const body = t.getDataBodyRange();"
    SetJS = "            body.load(""values,rowCount"");"
    SetJS = "            await context.sync();"
    SetJS = "            // 作ったばかりのテーブルは空の1行があるので、最初の1行はそこへ書く"
    SetJS = "            let rest = rows;"
    SetJS = "            if (body.rowCount === 1 && body.values[0].every((c) => String(c).trim() === """")) {"
    SetJS = "                body.values = [rows[0]];"
    SetJS = "                rest = rows.slice(1);"
    SetJS = "            }"
    SetJS = "            if (rest.length) { t.rows.add(null, rest); }"
    SetJS = "            await context.sync();"
    SetJS = "            return ""OK: "" + rows.length;"
    SetJS = "        });"
    SetJS = "    } catch (e) {"
    SetJS = "        return ""NG: "" + String((e && (e.code || e.message)) || e);"
    SetJS = "    }"
    SetJS = "}"
    JS_AppendRows = SetJS
End Function

'***************************************************************************************************
'* 機能　　：1列目の ID で上書きし、無ければ書き足す
'---------------------------------------------------------------------------------------------------
'* 引数　　：tableName, rowsJson(行の2次元配列の JSON)
'***************************************************************************************************
Private Function JS_UpsertRows() As String
    InitJSList(vbLf) = 30    '行数 - 1(JSList の上限)
    SetJS = "async function (tableName, rowsJson) {"
    SetJS = "    // 行の1列目を ID として、テーブルの同じ ID の行を上書きする。無ければ末尾に足す"
    SetJS = "    try {"
    SetJS = "        const rows = JSON.parse(rowsJson);"
    SetJS = "        if (!rows.length) { return ""OK: 0""; }"
    SetJS = "        return await Excel.run(async (context) => {"
    SetJS = "            const t = context.workbook.tables.getItem(tableName);"
    SetJS = "            const body = t.getDataBodyRange();"
    SetJS = "            body.load(""values,rowCount"");"
    SetJS = "            await context.sync();"
    SetJS = "            const idx = {};"
    SetJS = "            body.values.forEach((r, i) => { idx[String(r[0])] = i; });"
    SetJS = "            let updated = 0;"
    SetJS = "            const adds = [];"
    SetJS = "            for (const r of rows) {"
    SetJS = "                const i = idx[String(r[0])];"
    SetJS = "                if (i !== undefined) { body.getRow(i).values = [r]; updated++; } else { adds.push(r); }"
    SetJS = "            }"
    SetJS = "            // 作ったばかりのテーブルは空の1行があるので、最初の1行はそこへ書く"
    SetJS = "            if (adds.length && body.rowCount === 1 && body.values[0].every((c) => String(c).trim() === """")) {"
    SetJS = "                body.getRow(0).values = [adds.shift()];"
    SetJS = "                updated++;"
    SetJS = "            }"
    SetJS = "            if (adds.length) { t.rows.add(null, adds); }"
    SetJS = "            await context.sync();"
    SetJS = "            return ""OK: "" + rows.length + "" (updated "" + updated + "", added "" + adds.length + "")"";"
    SetJS = "        });"
    SetJS = "    } catch (e) {"
    SetJS = "        return ""NG: "" + String((e && (e.code || e.message)) || e);"
    SetJS = "    }"
    SetJS = "}"
    JS_UpsertRows = SetJS
End Function



'***************************************************************************************************
'                           ■■■ `CDPContext,CDPBrowser`直通メソッド ■■■
'***************************************************************************************************
'* 機能　　：親クラスへの直通ラッパーです。
'---------------------------------------------------------------------------------------------------
'* 詳細説明：下記は一例です。待機は`CDPHelpers.Sleep` / `CDPHelpers.TimerCounter`を直接使ってください。必要に応じて削除や追加も可能です
'* 注意事項：各種メソッドを行う前後の処理等も出来ますが基本は、1行だけに留めておき、Private化すること
'***************************************************************************************************
Private Sub printMsg(LogLevel_ As LogLevelName, strMsg As String, From As String, Optional isHeader As Boolean = False, Optional doRaiseError As Boolean)
    Const LogFileExtension  As String = ".cdp.log"  'ログファイル拡張子


    CDPHelpers.printMsg LogLevel_, strMsg, From, LogFileExtension, m_LogID, isHeader, doRaiseError, CDPHelpers.currentLog.logPath
End Sub

Private Sub TakeEvents(Optional StopPipeError As Boolean = True, Optional destruction As Boolean)
    '※ブラウザ向けコマンドが必要な場合にのみ、このようなヘルパーをもうけること
    ex_CodeEditor.ThisCDPBrowser.TakeEvents StopPipeError, destruction
End Sub



'***************************************************************************************************
'                               ■■■ 初期設定プロシージャ ■■■
'***************************************************************************************************
'* 機能　　：書き込みに使うコードエディター(CDPContext)を預かります
'---------------------------------------------------------------------------------------------------
'* 詳細説明：キャンバス(iframe)は、StartBridge のときに、このコードエディターと同じ接続から探します
'* 注意事項：接続はこのClassに預けたものとして扱い、StopBridge で切ります
'***************************************************************************************************
Friend Sub Init(CodeEditor As CDPContext)
    '必要なCDPオブジェクトを継承
    Set ex_CodeEditor = CodeEditor
End Sub

'***************************************************************************************************
'* 機能　　：`LogID`を採番します
'***************************************************************************************************
Private Sub Class_Initialize()
    'ブラウザ非同期処理を有効化
    EnableBrowserEvents = True

    m_LogID = "STID" & Format(Rnd * 1000, "000")
End Sub

'***************************************************************************************************
'* 機能　　：捨てられるときは、橋渡しを止めて、タイマーも片付けます
'***************************************************************************************************
Private Sub Class_Terminate()
    StopBridge
    Set st = Nothing
End Sub



'***************************************************************************************************
'                 ■■■ なが～いJavaScriptコードの設定をスマートにする用 ■■■
'***************************************************************************************************
Private Property Let InitJSList(Optional JsJoin As String, Num As Long)
    ReDim JSList(Num)
    CurrentIndex = 0
    SetSplit = JsJoin
End Property
Private Property Let SetJS(JSStr As String)
    JSList(CurrentIndex) = JSStr
    CurrentIndex = CurrentIndex + 1
End Property
Private Property Get SetJS() As String
    SetJS = Join(JSList, SetSplit)
End Property
