Attribute VB_Name = "Test_WV2TakeEventsLimit"
'==============================================================================================================
'   WebView2版：`CDPBrowser.SetLimitReceive`と`CDPBrowser.SetLimitTakeEvents`、
'   および破棄モード(`TakeEvents destruction:=True`)の動作確認
'--------------------------------------------------------------------------------------------------------------
' 上限値の意味
'   SetLimitReceive    : -1以下=上限なし(既定) / 0=受信API(`DoEvents`)を呼ばない / 1以上=`DoEvents`の回数上限
'   SetLimitTakeEvents : 0以下=上限なし(既定) / 1以上=RaiseEvent回数上限
'
' ・CDP版(Test_TakeEventsLimit)と同じ観点。ただしWebView2は、Pipe/WebSocketと受信の仕組みが違う
'     - 受信はWebView2のコールバックで行われ、1件ずつ「完成したJson + ヌル文字」として書き込まれる
'       → 「メッセージ欠け」は起きない
'     - 受信上限(`SetLimitReceive`)が数えるのは`DoEvents`の回数。1回の`DoEvents`で、溜まっていた
'       コールバックが何件も届くことがある
'     - `CDPHelpers.Sleep`等、bas側の`DoEvents`でもコールバックは届く
'       → 受信=0でも、それまでに届いていた分は処理される
' ・① 上限なし                 ：溜まった結果を、1回の`TakeEvents`で全件受け取れること
' ・② RaiseEvent上限           ：溜まった結果を、1回の`TakeEvents`でちょうど上限件数だけ受け取れること
' ・③ 受信API上限              ：小さいメッセージを大量に撃ち、取りこぼし・混線がないこと
' ・⑥ 受信=0                   ：`TakeEvents`自身は`DoEvents`で受信しないこと。bas側の`DoEvents`で届いた分は処理すること
' ・⑤ 破棄モード               ：届いた分も、溜まっていた未処理分も全部捨てること。
'                                破棄の後、bas側の`DoEvents`で届いた新しい結果が捨てられないこと
' ・④ 欠けがないこと           ：大きなメッセージを受信上限ありで受け取っても、`TakeEvents`の後に
'                                処理できない断片が残らない(`UnprocessedCDP`がTrueで戻らない)こと
' ・⑦ 大きなメッセージの破棄   ：数MBの結果を破棄しても、その後の受信が壊れないこと
' ・フォームをモードレスで表示した状態で実行します。`RunAll_WV2TakeEventsLimit_Tests`を実行
'==============================================================================================================
Option Explicit

Private Const NUM_COMMANDS      As Long = 100       '③で撃つ非同期コマンド数
Private Const NUM_ACCUMULATE    As Long = 60        '①②⑤⑥で溜める非同期コマンド数
Private Const NUM_EXTRA         As Long = 10        '⑤⑥で後から撃つ非同期コマンド数
Private Const NUM_MULTI         As Long = 20        '④-Cで撃つ、中くらいのメッセージ数
Private Const NUM_AFTER         As Long = 20        '破棄後に撃つ非同期コマンド数
Private Const TIMEOUT_MS        As Double = 60000   '回収待ちの上限(ミリ秒)
Private Const SHORT_TIMEOUT_MS  As Double = 10000   '取りこぼしが疑われるケースの回収待ちの上限(ミリ秒)
Private Const RECEIVE_UNLIMITED As Long = -1        '受信APIの呼び出し回数：上限なし
Private Const RECEIVE_NONE      As Long = 0         '受信APIの呼び出し回数：呼ばない

Private passCount As Long
Private failCount As Long

'`TakeEvents`で発生したエラーの記録（ケースごとにリセット）
Private errCount As Long
Private firstErr As String

Private Function EOk() As String
    EOk = WorksheetFunction.Unichar(9989)
End Function

'==============================================================================
' エントリ
'==============================================================================
Public Sub RunAll_WV2TakeEventsLimit_Tests()
    Dim chrome As CDPBrowser: Set chrome = WebView2Form.StartCDPModeWebView2
    Dim ctx As CDPContext: Set ctx = WebView2Form.ThisCDPContext
    WebView2Form.Show vbModeless

    passCount = 0: failCount = 0

    PrintHeader "[WebView2] SetLimitReceive / SetLimitTakeEvents / 破棄モード 検証テスト 開始"

    Test01_Unlimited ctx, chrome
    Test02_RaiseEventLimit ctx, chrome
    Test03_ReceiveLimitNoLoss ctx, chrome
    Test06_ReceiveNone ctx, chrome
    Test05_Destruction ctx, chrome
    Test04_NoPartialMessage ctx, chrome
    Test07_DestroyLarge ctx, chrome

    '既定(上限なし)に戻しておく
    SetLimits chrome, RECEIVE_UNLIMITED, 0

    PrintHeader "テスト結果: PASS=" & passCount & " / FAIL=" & failCount & " / 合計=" & (passCount + failCount)

    chrome.CloseBrowser
    Unload WebView2Form
End Sub

'==============================================================================
' ① 上限なし
'==============================================================================
Private Sub Test01_Unlimited(ctx As CDPContext, chrome As CDPBrowser)
    PrintSection "① 上限なし: 溜まった " & NUM_ACCUMULATE & " 件を TakeEvents 1回で受け取る"

    PrepareCase chrome, RECEIVE_UNLIMITED, 0

    Dim ids() As Long, got() As Boolean
    FireAccumulate ctx, ids, got

    Dim ret As Long: ret = SafeTakeEvents(chrome)
    Dim firstCount As Long: firstCount = CollectResults(ctx, ids, got)

    Dim label As String: label = "[受信=-1, RaiseEvent=0] "
    AssertEq label & "1回目で全件受け取れること", firstCount, NUM_ACCUMULATE
    '※戻り値はコマンド結果だけでなく、混ざっていたCDPイベントの`RaiseEvent`も数える
    AssertTrue label & "TakeEventsの戻り値が、受け取った結果件数以上であること(戻り値:" & ret & ")", (ret >= firstCount)
    AssertEq label & "1回目の後、未処理メッセージが残っていないこと(UnprocessedCDP)", chrome.UnprocessedCDP, False
    AssertErrors label
End Sub

'==============================================================================
' ② RaiseEvent上限
'==============================================================================
Private Sub Test02_RaiseEventLimit(ctx As CDPContext, chrome As CDPBrowser)
    PrintSection "② RaiseEvent上限: 溜まった " & NUM_ACCUMULATE & " 件に対する TakeEvents 1回分"

    Dim limits As Variant: limits = Array(1, 5, 20, 100)
    Dim li As Long
    For li = LBound(limits) To UBound(limits)
        RunRaiseEventCase ctx, chrome, CLng(limits(li))
    Next
End Sub

Private Sub RunRaiseEventCase(ctx As CDPContext, chrome As CDPBrowser, limitCount As Long)
    PrepareCase chrome, RECEIVE_UNLIMITED, limitCount

    Dim ids() As Long, got() As Boolean
    FireAccumulate ctx, ids, got

    Dim ret As Long: ret = SafeTakeEvents(chrome)
    Dim firstCount As Long: firstCount = CollectResults(ctx, ids, got)
    Dim backlog As Boolean: backlog = chrome.UnprocessedCDP

    Dim calls As Long, mismatch As Long
    Dim total As Long: total = CollectUntilDone(ctx, chrome, ids, got, calls, mismatch)

    Dim expected As Long: expected = IIf(limitCount < NUM_ACCUMULATE, limitCount, NUM_ACCUMULATE)
    Dim label As String: label = "[受信=-1, RaiseEvent=" & limitCount & "] "
    AssertEq label & "1回目でちょうど上限件数を受け取ること", firstCount, expected
    If limitCount < NUM_ACCUMULATE Then
        AssertEq label & "TakeEventsの戻り値が、ちょうど上限件数であること", ret, limitCount
    End If
    AssertEq label & "1回目の後の未処理メッセージ有無(UnprocessedCDP)", backlog, (limitCount < NUM_ACCUMULATE)
    AssertEq label & "最終的に全件回収できること", firstCount + total, NUM_ACCUMULATE
    AssertEq label & "値の取り違えがないこと", mismatch, 0
    AssertErrors label
    Debug.Print "    (情報) " & label & "全件回収までのTakeEvents呼び出し回数: " & (calls + 1)
End Sub

'==============================================================================
' ③ 受信API上限（小さいメッセージ大量）
'==============================================================================
Private Sub Test03_ReceiveLimitNoLoss(ctx As CDPContext, chrome As CDPBrowser)
    PrintSection "③ 受信API上限: ExecuteCDPAsync × " & NUM_COMMANDS & " 件の取りこぼし・混線チェック"

    RunNoLossCase ctx, chrome, 1, 0
    RunNoLossCase ctx, chrome, 3, 0
    RunNoLossCase ctx, chrome, 1, 5
End Sub

Private Sub RunNoLossCase(ctx As CDPContext, chrome As CDPBrowser, receiveLimit As Long, raiseLimit As Long)
    PrepareCase chrome, receiveLimit, raiseLimit

    Dim ids() As Long, got() As Boolean
    FireMany ctx, ids, got, NUM_COMMANDS, 7

    Dim calls As Long, mismatch As Long
    Dim total As Long: total = CollectUntilDone(ctx, chrome, ids, got, calls, mismatch, 7)

    Dim label As String: label = "[受信=" & receiveLimit & ", RaiseEvent=" & raiseLimit & "] "
    AssertEq label & "全件回収できること", total, NUM_COMMANDS
    AssertEq label & "値の取り違えがないこと", mismatch, 0
    AssertErrors label
    Debug.Print "    (情報) " & label & "全件回収までのTakeEvents呼び出し回数: " & calls
End Sub

'==============================================================================
' ⑥ 受信=0
'==============================================================================
Private Sub Test06_ReceiveNone(ctx As CDPContext, chrome As CDPBrowser)
    PrintSection "⑥ 受信=0: TakeEvents自身はDoEventsで受信せず、バッファーに溜まった分だけ処理する"

    Dim ids() As Long, got() As Boolean, label As String
    Dim k As Long, ret As Long, got0 As Long, calls As Long, mismatch As Long, total As Long

    '⑥-1 撃った直後(bas側の`DoEvents`なし)なら、受信=0のTakeEventsは何も受け取らない
    PrepareCase chrome, RECEIVE_NONE, 0
    FireMany ctx, ids, got, NUM_ACCUMULATE, 1
    ret = SafeTakeEvents(chrome)
    got0 = CollectResults(ctx, ids, got)
    Dim backlog As Boolean: backlog = chrome.UnprocessedCDP

    SetLimits chrome, RECEIVE_UNLIMITED, 0
    total = CollectUntilDone(ctx, chrome, ids, got, calls, mismatch)

    label = "[⑥-1 受信=0 / 撃った直後] "
    AssertEq label & "TakeEventsの戻り値が0であること", ret, 0
    AssertEq label & "結果を1件も受け取らないこと", got0, 0
    AssertEq label & "未処理メッセージなし扱いであること(UnprocessedCDP)", backlog, False
    AssertEq label & "受信を再開すると、全件届くこと", got0 + total, NUM_ACCUMULATE
    AssertEq label & "値の取り違えがないこと", mismatch, 0
    AssertErrors label

    '⑥-2 bas側の`DoEvents`(Sleep)中にコールバックで届いた分は、受信=0でも処理される
    PrepareCase chrome, RECEIVE_NONE, 0
    FireAccumulate ctx, ids, got
    ret = 0: got0 = 0
    For k = 1 To 3
        ret = ret + SafeTakeEvents(chrome)
        got0 = got0 + CollectResults(ctx, ids, got)
    Next

    label = "[⑥-2 受信=0 / Sleep中に届いた分] "
    AssertEq label & "Sleep中に届いていた結果は、受信=0でも全部受け取れること", got0, NUM_ACCUMULATE
    AssertTrue label & "TakeEventsの戻り値の合計が、受け取った結果件数以上であること(戻り値:" & ret & ")", (ret >= got0)
    AssertEq label & "未処理メッセージが残っていないこと(UnprocessedCDP)", chrome.UnprocessedCDP, False
    AssertErrors label

    '⑥-3 RaiseEvent上限で残った未処理分を、受信=0で処理し切る
    PrepareCase chrome, RECEIVE_UNLIMITED, 5
    FireAccumulate ctx, ids, got
    SafeTakeEvents chrome
    Dim got1 As Long: got1 = CollectResults(ctx, ids, got)

    SetLimits chrome, RECEIVE_NONE, 0
    Dim ret2 As Long: ret2 = SafeTakeEvents(chrome)
    Dim got2 As Long: got2 = CollectResults(ctx, ids, got)

    label = "[⑥-3 受信=-1→0, RaiseEvent=5→0 / 未処理あり] "
    AssertEq label & "(前提) 1回目は上限の5件だけ受け取ること", got1, 5
    AssertEq label & "受信=0のTakeEventsで、残りの結果を全部受け取ること", got1 + got2, NUM_ACCUMULATE
    AssertTrue label & "受信=0のTakeEventsの戻り値が、残りの結果件数以上であること(戻り値:" & ret2 & ")", (ret2 >= NUM_ACCUMULATE - got1)
    AssertEq label & "未処理メッセージが残っていないこと(UnprocessedCDP)", chrome.UnprocessedCDP, False
    AssertErrors label
End Sub

'==============================================================================
' ⑤ 破棄モード
'==============================================================================
Private Sub Test05_Destruction(ctx As CDPContext, chrome As CDPBrowser)
    PrintSection "⑤ 破棄モード: 届いた分も、溜まっていた未処理分も全部捨てる"

    Dim ids() As Long, got() As Boolean, label As String, ret As Long

    '⑤-1 受信上限ありでも、届いている分を全部捨てる
    PrepareCase chrome, 1, 1
    FireAccumulate ctx, ids, got
    ret = SafeTakeEvents(chrome, destruction:=True)

    label = "[⑤-1 受信=1, RaiseEvent=1 / 届いている分を破棄] "
    AssertEq label & "破棄モードのTakeEventsはRaiseEventしないこと(戻り値)", ret, 0
    AssertEq label & "破棄後、未処理メッセージが残っていないこと(UnprocessedCDP)", chrome.UnprocessedCDP, False
    AssertEq label & "捨てた結果が後から出てこないこと(出てきた件数)", CountLeaked(ctx, chrome, ids, got), 0
    CheckNewCommands ctx, chrome, label
    AssertErrors label

    '⑤-2 RaiseEvent上限で残った未処理分も捨てる
    PrepareCase chrome, RECEIVE_UNLIMITED, 1
    FireAccumulate ctx, ids, got
    SafeTakeEvents chrome
    Dim got1 As Long: got1 = CollectResults(ctx, ids, got)
    Dim backlog As Boolean: backlog = chrome.UnprocessedCDP
    ret = SafeTakeEvents(chrome, destruction:=True)
    Dim afterDestroy As Boolean: afterDestroy = chrome.UnprocessedCDP

    label = "[⑤-2 受信=-1, RaiseEvent=1 / 未処理分を破棄] "
    AssertEq label & "(前提) 破棄前は1件だけ受け取り、未処理が残っていること", got1 & "/" & backlog, "1/True"
    AssertEq label & "破棄モードのTakeEventsはRaiseEventしないこと(戻り値)", ret, 0
    AssertEq label & "破棄後、未処理メッセージが残っていないこと(UnprocessedCDP)", afterDestroy, False
    AssertEq label & "未処理だった結果が後から出てこないこと(出てきた件数)", CountLeaked(ctx, chrome, ids, got), 0
    CheckNewCommands ctx, chrome, label
    AssertErrors label

    '⑤-3 破棄の直後、bas側の`DoEvents`(Sleep)中に届いた新しい結果が、捨てられずに受け取れること
    '    ※`TakeEvents`を呼ぶ前に届いたコールバックが対象
    PrepareCase chrome, RECEIVE_UNLIMITED, 0
    FireAccumulate ctx, ids, got
    SafeTakeEvents chrome, destruction:=True
    RunAfterDestroyCase ctx, chrome, "[⑤-3 破棄 → 撃つ → Sleep → 受信=-1] ", RECEIVE_UNLIMITED

    '⑤-4 破棄の後、受信=0のまま使い続けても、Sleep中に届いた新しい結果が捨てられないこと
    PrepareCase chrome, RECEIVE_UNLIMITED, 0
    FireAccumulate ctx, ids, got
    SafeTakeEvents chrome, destruction:=True
    RunAfterDestroyCase ctx, chrome, "[⑤-4 破棄 → 撃つ → Sleep → 受信=0] ", RECEIVE_NONE
End Sub

'破棄の後にコマンドを撃ち、Sleep(=`DoEvents`)してから、指定の受信上限で受け取る
Private Sub RunAfterDestroyCase(ctx As CDPContext, chrome As CDPBrowser, label As String, receiveLimit As Long)
    Dim ids() As Long, got() As Boolean
    FireMany ctx, ids, got, NUM_AFTER, 13
    CDPHelpers.Sleep 1

    SetLimits chrome, receiveLimit, 0
    Dim ret As Long: ret = SafeTakeEvents(chrome)
    Dim got1 As Long: got1 = CollectResults(ctx, ids, got)

    '取りこぼしていれば、上限なしにして待っても届かない
    SetLimits chrome, RECEIVE_UNLIMITED, 0
    Dim calls As Long, mismatch As Long
    Dim total As Long: total = CollectUntilDone(ctx, chrome, ids, got, calls, mismatch, 13, SHORT_TIMEOUT_MS)

    AssertEq label & "Sleep中に届いた結果を、次のTakeEvents 1回で全部受け取れること", got1, NUM_AFTER
    AssertEq label & "最終的に全件受け取れること(捨てられていないこと)", got1 + total, NUM_AFTER
    AssertErrors label
    Debug.Print "    (情報) " & label & "1回目のTakeEventsの戻り値: " & ret & "、その後に届いた件数: " & total
End Sub

'==============================================================================
' ④ 欠けがないこと
'==============================================================================
Private Sub Test04_NoPartialMessage(ctx As CDPContext, chrome As CDPBrowser)
    PrintSection "④ 欠けがないこと: 大きなメッセージを、受信API上限ありで受け取る"

    Dim jsUnit As String, vbUnit As String
    MultiByteUnit jsUnit, vbUnit

    RunLargeCase ctx, chrome, "④-D 対照（上限なし）160KB × " & NUM_MULTI & "件", RECEIVE_UNLIMITED, 0, jsUnit, vbUnit, 10000, NUM_MULTI
    RunLargeCase ctx, chrome, "④-A ASCII 3MB × 1件", 1, 0, "abcdefghij", "abcdefghij", 300000, 1
    RunLargeCase ctx, chrome, "④-B マルチバイト 2.4MB × 1件", 1, 0, jsUnit, vbUnit, 150000, 1
    RunLargeCase ctx, chrome, "④-C マルチバイト 160KB × " & NUM_MULTI & "件", 1, 1, jsUnit, vbUnit, 10000, NUM_MULTI
End Sub

'マルチバイト(3バイト)×3 + サロゲートペア(4バイト) + ASCII の組み合わせ
'JavaScript側は`\uXXXX`のエスケープで渡す（VBAソースにマルチバイト文字を直書きしないため）
Private Sub MultiByteUnit(ByRef jsUnit As String, ByRef vbUnit As String)
    Dim bs As String: bs = Chr$(92)
    jsUnit = bs & "u65E5" & bs & "u672C" & bs & "u8A9E" & bs & "uD83C" & bs & "uDF63abc"
    vbUnit = ChrW(&H65E5) & ChrW(&H672C) & ChrW(&H8A9E) & ChrW(&HD83C) & ChrW(&HDF63) & "abc"
End Sub

Private Sub RunLargeCase(ctx As CDPContext, chrome As CDPBrowser, caseName As String, _
                         receiveLimit As Long, raiseLimit As Long, _
                         jsUnit As String, vbUnit As String, repeatCount As Long, messageCount As Long)
    Debug.Print "    (開始) " & caseName & " / 受信=" & receiveLimit & ", RaiseEvent=" & raiseLimit
    PrepareCase chrome, receiveLimit, raiseLimit

    Dim ids() As Long, got() As Boolean, i As Long
    ReDim ids(1 To messageCount): ReDim got(1 To messageCount)
    For i = 1 To messageCount
        ids(i) = FireEvaluate(ctx, "String(" & i & ") + ':' + '" & jsUnit & "'.repeat(" & repeatCount & ")")
    Next

    '期待値は、デコード後の表記と、`\uXXXX`のままの表記の2通りを用意
    Dim bodyDecoded As String: bodyDecoded = Replace(Space$(repeatCount), " ", vbUnit)
    Dim bodyRaw As String: bodyRaw = LCase$(Replace(Space$(repeatCount), " ", jsUnit))

    '※WebView2は、この間の`DoEvents`でも受信が進む
    CDPHelpers.Sleep 1

    'RaiseEvent上限なしの場合、`TakeEvents`の後に`UnprocessedCDP`がTrueなら、処理できない断片が残っている
    Dim calls As Long, emptyReturns As Long, leftovers As Long, mismatch As Long, remaining As Long
    Dim resJson As String, raw As String, newCount As Long
    Dim t0 As Double, maxCallMs As Double
    remaining = messageCount
    Dim startMs As Double: startMs = CDPHelpers.TimerCounter
    Do While remaining > 0 And CDPHelpers.TimerCounter - startMs < TIMEOUT_MS
        t0 = CDPHelpers.TimerCounter
        SafeTakeEvents chrome
        If CDPHelpers.TimerCounter - t0 > maxCallMs Then maxCallMs = CDPHelpers.TimerCounter - t0
        calls = calls + 1
        If raiseLimit = 0 And chrome.UnprocessedCDP Then leftovers = leftovers + 1

        newCount = 0
        For i = 1 To messageCount
            If Not got(i) Then
                resJson = ctx.TakeResultCDP(ids(i))
                If StrPtr(resJson) Then
                    got(i) = True
                    remaining = remaining - 1
                    newCount = newCount + 1

                    raw = RawStringValue(resJson)
                    If StrComp(raw, CStr(i) & ":" & bodyDecoded, vbBinaryCompare) = 0 Then
                        'デコード後の表記で一致
                    ElseIf StrComp(LCase$(raw), CStr(i) & ":" & bodyRaw, vbBinaryCompare) = 0 Then
                        '`\uXXXX`のままで一致
                    Else
                        mismatch = mismatch + 1
                        Debug.Print "    (詳細) " & i & "件目の不一致: 長さ 期待=" & (Len(CStr(i) & ":") + Len(bodyDecoded)) & " 実際=" & Len(raw)
                    End If
                End If
            End If
        Next
        If newCount = 0 Then emptyReturns = emptyReturns + 1
    Loop

    Dim label As String: label = "[" & caseName & " / 受信=" & receiveLimit & ", RaiseEvent=" & raiseLimit & "] "
    AssertEq label & "全件回収できること", messageCount - remaining, messageCount
    AssertEq label & "中身が1文字も欠けず、化けていないこと(不一致件数)", mismatch, 0
    AssertErrors label
    If raiseLimit = 0 Then
        AssertEq label & "TakeEventsの後に、処理できない断片が残っていないこと(UnprocessedCDP=Trueで戻った回数)", leftovers, 0
    End If
    Debug.Print "    (情報) " & label & "TakeEvents呼び出し回数: " & calls & "（うち結果なしで戻った回数: " & emptyReturns & "）、1回の最長: " & Format(maxCallMs, "0") & "ms"
End Sub

'==============================================================================
' ⑦ 大きなメッセージの破棄
'==============================================================================
Private Sub Test07_DestroyLarge(ctx As CDPContext, chrome As CDPBrowser)
    PrintSection "⑦ 大きなメッセージの破棄: 数MBの結果を破棄しても、その後の受信が壊れない"

    Dim jsUnit As String, vbUnit As String
    MultiByteUnit jsUnit, vbUnit

    RunDestroyLargeCase ctx, chrome, "⑦-A ASCII 3MB", "abcdefghij", 300000
    RunDestroyLargeCase ctx, chrome, "⑦-B マルチバイト 2.4MB", jsUnit, 150000
End Sub

Private Sub RunDestroyLargeCase(ctx As CDPContext, chrome As CDPBrowser, caseName As String, jsUnit As String, repeatCount As Long)
    Debug.Print "    (開始) " & caseName
    PrepareCase chrome, 1, 0

    Dim ids() As Long, got() As Boolean
    ReDim ids(1 To 1): ReDim got(1 To 1)
    ids(1) = FireEvaluate(ctx, "'1:' + '" & jsUnit & "'.repeat(" & repeatCount & ")")
    CDPHelpers.Sleep 1
    Dim ret As Long: ret = SafeTakeEvents(chrome, destruction:=True)
    Dim afterDestroy As Boolean: afterDestroy = chrome.UnprocessedCDP

    Dim label As String: label = "[" & caseName & " / 破棄] "
    AssertEq label & "破棄モードのTakeEventsはRaiseEventしないこと(戻り値)", ret, 0
    AssertEq label & "破棄後、未処理メッセージが残っていないこと(UnprocessedCDP)", afterDestroy, False
    AssertEq label & "破棄した大きな結果が後から出てこないこと(出てきた件数)", CountLeaked(ctx, chrome, ids, got), 0
    CheckNewCommands ctx, chrome, label
    AssertErrors label
End Sub

'==============================================================================
' ヘルパー
'==============================================================================
'2種類の上限を設定する
Private Sub SetLimits(chrome As CDPBrowser, receiveLimit As Long, raiseLimit As Long)
    chrome.SetLimitReceive = receiveLimit
    chrome.SetLimitTakeEvents = raiseLimit
End Sub

'前のケースの残りを上限なしで受け取り切ってから、このケースの上限を設定する
Private Sub PrepareCase(chrome As CDPBrowser, receiveLimit As Long, raiseLimit As Long)
    SetLimits chrome, RECEIVE_UNLIMITED, 0

    Dim k As Long
    For k = 1 To 10
        SafeTakeEvents chrome
        CDPHelpers.Sleep 0.05
    Next
    k = 0
    Do While chrome.UnprocessedCDP And k < 1000
        SafeTakeEvents chrome
        k = k + 1
    Loop

    errCount = 0: firstErr = vbNullString
    SetLimits chrome, receiveLimit, raiseLimit
End Sub

'`TakeEvents`を呼び、`RaiseEvent`した回数を返す。エラーが起きても止めずに記録する
Private Function SafeTakeEvents(chrome As CDPBrowser, Optional destruction As Boolean) As Long
    On Error GoTo ErrHandler
    SafeTakeEvents = chrome.TakeEvents(destruction:=destruction)
    Exit Function
ErrHandler:
    errCount = errCount + 1
    If LenB(firstErr) = 0 Then firstErr = Err.Number & ": " & Left$(Err.Description, 200)
End Function

'i番目は`i`を返す非同期コマンドを`NUM_ACCUMULATE`件撃ち、結果が届き切るまで待つ
'※WebView2は、このSleep中の`DoEvents`で、結果がバッファーまで届く
Private Sub FireAccumulate(ctx As CDPContext, ids() As Long, got() As Boolean)
    FireMany ctx, ids, got, NUM_ACCUMULATE, 1
    CDPHelpers.Sleep 1
End Sub

'i番目は`i * factor`を返す非同期コマンドを`count`件撃つ（届き切るのは待たない）
Private Sub FireMany(ctx As CDPContext, ids() As Long, got() As Boolean, count As Long, factor As Long)
    ReDim ids(1 To count): ReDim got(1 To count)
    Dim i As Long
    For i = 1 To count
        ids(i) = FireEvaluate(ctx, CStr(i * factor))
    Next
End Sub

'`expression`を評価する`Runtime.evaluate`を非同期で撃ち、コマンドIDを返す
Private Function FireEvaluate(ctx As CDPContext, expression As String) As Long
    Dim params As New Dictionary
    params.Add "expression", expression
    params.Add "returnByValue", True
    FireEvaluate = ctx.ExecuteCDPAsync("Runtime.evaluate", params)
End Function

'`Runtime.evaluate`の結果Jsonから`value`を取り出す。取れない場合は`Null`
Private Function ResultValue(resJson As String) As Variant
    ResultValue = Null

    Dim doc As BiDiCDPJConv: Set doc = BiDiCDPJConv.Parse(resJson)
    If Not doc.ExistsKey("result") Then Exit Function
    With doc.NodeKey("result")
        If Not .ExistsKey("result") Then Exit Function
        If Not .NodeKey("result").ExistsKey("value") Then Exit Function
        If .NodeKey("result").StringKey("type") = "string" Then
            ResultValue = .NodeKey("result").StringKey("value")
        Else
            ResultValue = .NodeKey("result").NumberKey("value")
        End If
    End With
End Function

'`Runtime.evaluate`の結果Jsonから、文字列`value`の中身を、エスケープを解かずにそのまま取り出す
'※値に`"`を含まない前提（このテストの文字列は含まない）
Private Function RawStringValue(resJson As String) As String
    Const KEY_VALUE As String = """value"":"""
    Dim startPos As Long: startPos = InStr(1, resJson, KEY_VALUE, vbBinaryCompare)
    If startPos = 0 Then Exit Function
    startPos = startPos + Len(KEY_VALUE)

    Dim endPos As Long: endPos = InStr(startPos, resJson, """", vbBinaryCompare)
    If endPos = 0 Then Exit Function
    RawStringValue = Mid$(resJson, startPos, endPos - startPos)
End Function

'まだ回収していないIDの結果を取り出し、今回回収できた件数を返す
Private Function CollectResults(ctx As CDPContext, ids() As Long, got() As Boolean) As Long
    Dim i As Long, resJson As String
    For i = LBound(ids) To UBound(ids)
        If Not got(i) Then
            resJson = ctx.TakeResultCDP(ids(i))
            If StrPtr(resJson) Then
                got(i) = True
                CollectResults = CollectResults + 1
            End If
        End If
    Next
End Function

'上限なしに戻し、しばらく受け取り続けて、捨てたはずの結果が出てきた件数を返す
Private Function CountLeaked(ctx As CDPContext, chrome As CDPBrowser, ids() As Long, got() As Boolean) As Long
    SetLimits chrome, RECEIVE_UNLIMITED, 0
    Dim k As Long
    For k = 1 To 10
        SafeTakeEvents chrome
        CountLeaked = CountLeaked + CollectResults(ctx, ids, got)
        CDPHelpers.Sleep 0.1
    Next
End Function

'破棄した後でも、新しいコマンドが取りこぼし・混線なく返ってくること
Private Sub CheckNewCommands(ctx As CDPContext, chrome As CDPBrowser, label As String)
    SetLimits chrome, RECEIVE_UNLIMITED, 0

    Dim ids() As Long, got() As Boolean
    FireMany ctx, ids, got, NUM_AFTER, 11

    Dim calls As Long, mismatch As Long
    Dim total As Long: total = CollectUntilDone(ctx, chrome, ids, got, calls, mismatch, 11)
    AssertEq label & "破棄後の新しいコマンド" & NUM_AFTER & "件が全部返ってくること", total, NUM_AFTER
    AssertEq label & "破棄後の新しいコマンド結果に、値の取り違えがないこと", mismatch, 0
End Sub

'全件そろうまで`TakeEvents`→回収を繰り返し、今回回収できた件数を返す
'i番目の値が`i * factor`かも確認し、違えば`mismatch`に数える
Private Function CollectUntilDone(ctx As CDPContext, chrome As CDPBrowser, ids() As Long, got() As Boolean, _
                                  ByRef calls As Long, ByRef mismatch As Long, Optional factor As Long = 1, _
                                  Optional timeoutMs As Double = TIMEOUT_MS) As Long
    Dim remaining As Long, i As Long
    For i = LBound(got) To UBound(got)
        If Not got(i) Then remaining = remaining + 1
    Next

    Dim resJson As String, v As Variant
    Dim startMs As Double: startMs = CDPHelpers.TimerCounter
    Do While remaining > 0 And CDPHelpers.TimerCounter - startMs < timeoutMs
        SafeTakeEvents chrome
        calls = calls + 1

        For i = LBound(ids) To UBound(ids)
            If Not got(i) Then
                resJson = ctx.TakeResultCDP(ids(i))
                If StrPtr(resJson) Then
                    got(i) = True
                    remaining = remaining - 1
                    CollectUntilDone = CollectUntilDone + 1

                    v = ResultValue(resJson)
                    If IsNull(v) Then
                        mismatch = mismatch + 1
                    ElseIf CDbl(v) <> i * factor Then
                        mismatch = mismatch + 1
                    End If
                End If
            End If
        Next
    Loop
End Function

'このケースで`TakeEvents`がエラーを出していないか
Private Sub AssertErrors(label As String)
    If errCount = 0 Then
        passCount = passCount + 1
        Debug.Print "  " & EOk() & " PASS | " & label & "TakeEventsでエラーが出ないこと → 0件"
    Else
        failCount = failCount + 1
        Debug.Print "  FAIL | " & label & "TakeEventsでエラーが " & errCount & " 件発生。最初のエラー: " & firstErr
    End If
End Sub

Private Sub AssertEq(Name As String, actual As Variant, expected As Variant)
    If CStr(actual) = CStr(expected) Then
        passCount = passCount + 1
        Debug.Print "  " & EOk() & " PASS | " & Name & " → """ & CStr(actual) & """"
    Else
        failCount = failCount + 1
        Debug.Print "  FAIL | " & Name & " 期待:""" & CStr(expected) & """ 実際:""" & CStr(actual) & """"
    End If
End Sub

Private Sub AssertTrue(Name As String, actual As Boolean)
    If actual Then
        passCount = passCount + 1
        Debug.Print "  " & EOk() & " PASS | " & Name & " → True"
    Else
        failCount = failCount + 1
        Debug.Print "  FAIL | " & Name & " が True になりませんでした"
    End If
End Sub

Private Sub PrintHeader(msg As String)
    Debug.Print ""
    Debug.Print String(70, "=")
    Debug.Print "  " & msg
    Debug.Print String(70, "=")
End Sub

Private Sub PrintSection(msg As String)
    Debug.Print ""
    Debug.Print "  ── " & msg & " ──"
End Sub
