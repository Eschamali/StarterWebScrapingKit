Attribute VB_Name = "Test_BiDiTakeEventsLimit"
'==============================================================================================================
'   WebDriverBiDi版：`WebDriverBiDiMode.SetLimitReceive`（受信APIの呼び出し回数上限）と
'   `WebDriverBiDiMode.SetLimitTakeEvents`（1回の`TakeEvents`で`RaiseEvent`する回数上限）、
'   および破棄モード(`TakeEvents destruction:=True`)の動作確認
'--------------------------------------------------------------------------------------------------------------
' 上限値の意味
'   SetLimitReceive    : -1以下=上限なし(既定) / 0=受信APIを呼ばない / 1以上=受信APIの呼び出し回数上限
'   SetLimitTakeEvents : 0以下=上限なし(既定) / 1以上=RaiseEvent回数上限
'
' ・CDP版(Test_TakeEventsLimit)と同じ観点。ただしmapperTab経由のため、BiDiコマンド1件につき
'   CDPメッセージが「`Runtime.evaluate`の結果 + `Runtime.bindingCalled`(BiDi結果)」の2件届く想定。
'   上限・戻り値はCDPメッセージ単位のため、1回目で受け取れるBiDi結果は、上限の約半分になるはず
' ・① 上限なし                 ：溜まった結果を、1回の`TakeEvents`で全件受け取れること
' ・② RaiseEvent上限           ：1回の`TakeEvents`で受け取れるBiDi結果が上限以内であること
' ・③ 受信API上限              ：小さいメッセージを大量に撃ち、取りこぼし・混線がないこと
' ・⑥ 受信=0（受信APIを呼ばない）：パイプ/ソケットに届いている分には触らず、バッファーに溜まった分だけ処理すること
' ・⑤ 破棄モード               ：新しく届いた分も、バッファーに溜まっていた未処理分も、全部捨てること
' ・④ メッセージ欠け           ：受信API上限により、1件のメッセージが途中までしか届いていない状態になっても、
'                                エラーにならずにbas側へ戻り、最終的に中身が1文字も欠けずに届くこと
' ・⑦ 欠けたままの破棄         ：メッセージが欠けた状態で破棄しても、その後の受信が壊れないこと
' ・実行前に WebDriverBiDi が起動可であること。`RunAll_BiDiTakeEventsLimit_Tests`を実行
'==============================================================================================================
Option Explicit

Private Const NUM_COMMANDS      As Long = 100       '③で撃つ非同期コマンド数
Private Const NUM_ACCUMULATE    As Long = 60        '①②⑤⑥で溜める非同期コマンド数
Private Const NUM_EXTRA         As Long = 10        '⑤⑥で後から撃つ非同期コマンド数
Private Const NUM_MULTI         As Long = 20        '④-Cで撃つ、中くらいのメッセージ数
Private Const NUM_AFTER         As Long = 20        '破棄後に撃つ非同期コマンド数
Private Const TIMEOUT_MS        As Double = 60000   '回収待ちの上限(ミリ秒)
Private Const CDP_PER_COMMAND   As Long = 2         'BiDiコマンド1件あたりのCDPメッセージ数(想定)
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
Public Sub RunAll_BiDiTakeEventsLimit_Tests()
    Dim ctx As WebDriverBiDiContext: Set ctx = ShSetting01_StartBrowser.StartBiDiModeContext
    Dim mode As WebDriverBiDiMode: Set mode = ctx.ThisWebDriverBiDiMode

    passCount = 0: failCount = 0

    PrintHeader "[BiDi] SetLimitReceive / SetLimitTakeEvents / 破棄モード 検証テスト 開始"

    Test01_Unlimited ctx, mode
    Test02_RaiseEventLimit ctx, mode
    Test03_ReceiveLimitNoLoss ctx, mode
    Test06_ReceiveNone ctx, mode
    Test05_Destruction ctx, mode
    '※VBEのエラートラップが「クラス モジュールで中断」の場合、`TakeEvents`内のエラーは
    '  `SafeTakeEvents`で受け止められず、ここで止まります。そのため欠けを扱う④⑦を最後にしています
    Test04_PartialMessage ctx, mode
    Test07_DestroyPartial ctx, mode

    '既定(上限なし)に戻しておく
    SetLimits mode, RECEIVE_UNLIMITED, 0

    PrintHeader "テスト結果: PASS=" & passCount & " / FAIL=" & failCount & " / 合計=" & (passCount + failCount)

    mode.CloseBrowser
End Sub

'==============================================================================
' ① 上限なし
'==============================================================================
Private Sub Test01_Unlimited(ctx As WebDriverBiDiContext, mode As WebDriverBiDiMode)
    PrintSection "① 上限なし: 溜まった " & NUM_ACCUMULATE & " 件を TakeEvents 1回で受け取る"

    PrepareCase mode, RECEIVE_UNLIMITED, 0

    Dim ids() As Long, got() As Boolean
    FireAccumulate ctx, ids, got

    Dim ret As Long: ret = SafeTakeEvents(mode)
    Dim firstCount As Long: firstCount = CollectResults(mode, ids, got)

    Dim label As String: label = "[受信=-1, RaiseEvent=0] "
    AssertEq label & "1回目で全件受け取れること", firstCount, NUM_ACCUMULATE
    '※戻り値はCDPメッセージ単位。混ざっていたCDPイベントの`RaiseEvent`も数える
    AssertTrue label & "TakeEventsの戻り値が、BiDi結果件数×" & CDP_PER_COMMAND & "以上であること(戻り値:" & ret & ")", (ret >= firstCount * CDP_PER_COMMAND)
    AssertEq label & "1回目の後、未処理メッセージが残っていないこと(UnprocessedBiDi)", mode.UnprocessedBiDi, False
    AssertErrors label
End Sub

'==============================================================================
' ② RaiseEvent上限
'==============================================================================
Private Sub Test02_RaiseEventLimit(ctx As WebDriverBiDiContext, mode As WebDriverBiDiMode)
    PrintSection "② RaiseEvent上限: 溜まった " & NUM_ACCUMULATE & " 件（CDPメッセージ約" & NUM_ACCUMULATE * CDP_PER_COMMAND & "件）に対する TakeEvents 1回分"

    Dim limits As Variant: limits = Array(1, 5, 20, 200)
    Dim li As Long
    For li = LBound(limits) To UBound(limits)
        RunRaiseEventCase ctx, mode, CLng(limits(li))
    Next
End Sub

Private Sub RunRaiseEventCase(ctx As WebDriverBiDiContext, mode As WebDriverBiDiMode, limitCount As Long)
    PrepareCase mode, RECEIVE_UNLIMITED, limitCount

    '1. i番目は`i`を返す非同期コマンドを撃ち、届き切るまで待つ
    Dim ids() As Long, got() As Boolean
    FireAccumulate ctx, ids, got

    '2. 1回だけ受け取る
    Dim ret As Long: ret = SafeTakeEvents(mode)
    Dim firstCount As Long: firstCount = CollectResults(mode, ids, got)
    Dim backlog As Boolean: backlog = mode.UnprocessedBiDi

    '3. 残りを回収しつつ、値の取り違えも確認
    Dim calls As Long, mismatch As Long
    Dim total As Long: total = CollectUntilDone(mode, ids, got, calls, mismatch)

    Dim label As String: label = "[受信=-1, RaiseEvent=" & limitCount & "] "
    If limitCount >= NUM_ACCUMULATE * CDP_PER_COMMAND Then
        AssertEq label & "上限が全メッセージ数以上なら、1回目で全件受け取ること", firstCount, NUM_ACCUMULATE
        AssertEq label & "1回目の後、未処理メッセージが残っていないこと(UnprocessedBiDi)", backlog, False
    Else
        AssertTrue label & "1回目のBiDi結果が上限以内であること(実際:" & firstCount & "件)", (firstCount <= limitCount)
        AssertEq label & "TakeEventsの戻り値が、ちょうど上限件数であること", ret, limitCount
        AssertEq label & "1回目の後、未処理メッセージが残っていること(UnprocessedBiDi)", backlog, True
    End If
    AssertEq label & "最終的に全件回収できること", firstCount + total, NUM_ACCUMULATE
    AssertEq label & "値の取り違えがないこと", mismatch, 0
    AssertErrors label
    Debug.Print "    (情報) " & label & "1回目のBiDi結果: " & firstCount & "件（上限÷" & CDP_PER_COMMAND & "=" & (limitCount \ CDP_PER_COMMAND) & "）、戻り値: " & ret & "、全件回収までのTakeEvents呼び出し回数: " & (calls + 1)
End Sub

'==============================================================================
' ③ 受信API上限（小さいメッセージ大量）
'==============================================================================
Private Sub Test03_ReceiveLimitNoLoss(ctx As WebDriverBiDiContext, mode As WebDriverBiDiMode)
    PrintSection "③ 受信API上限: jsEval(非同期) × " & NUM_COMMANDS & " 件の取りこぼし・混線チェック"

    RunNoLossCase ctx, mode, 1, 0
    RunNoLossCase ctx, mode, 3, 0
    RunNoLossCase ctx, mode, 1, 5
End Sub

Private Sub RunNoLossCase(ctx As WebDriverBiDiContext, mode As WebDriverBiDiMode, receiveLimit As Long, raiseLimit As Long)
    PrepareCase mode, receiveLimit, raiseLimit

    '1. i番目のコマンドは、`i * 7`を返すJavaScriptを評価させる（届き切るのは待たない）
    Dim ids() As Long, got() As Boolean
    FireMany ctx, ids, got, NUM_COMMANDS, 7

    '2. 全件そろうまで受け取る
    Dim calls As Long, mismatch As Long
    Dim total As Long: total = CollectUntilDone(mode, ids, got, calls, mismatch, 7)

    Dim label As String: label = "[受信=" & receiveLimit & ", RaiseEvent=" & raiseLimit & "] "
    AssertEq label & "全件回収できること", total, NUM_COMMANDS
    AssertEq label & "値の取り違えがないこと", mismatch, 0
    AssertErrors label
    Debug.Print "    (情報) " & label & "全件回収までのTakeEvents呼び出し回数: " & calls
End Sub

'==============================================================================
' ⑥ 受信=0（受信APIを呼ばない）
'==============================================================================
Private Sub Test06_ReceiveNone(ctx As WebDriverBiDiContext, mode As WebDriverBiDiMode)
    PrintSection "⑥ 受信=0: 受信APIを呼ばず、バッファーに溜まった分だけ処理する"

    '⑥-1 バッファーが空なら、届いている結果があっても何もしない
    PrepareCase mode, RECEIVE_NONE, 0
    Dim ids() As Long, got() As Boolean
    FireAccumulate ctx, ids, got

    Dim k As Long, ret As Long, got0 As Long
    For k = 1 To 3
        ret = ret + SafeTakeEvents(mode)
        got0 = got0 + CollectResults(mode, ids, got)
    Next
    Dim backlog As Boolean: backlog = mode.UnprocessedBiDi

    '受信を再開すれば、待たされていた結果が全部届く
    SetLimits mode, RECEIVE_UNLIMITED, 0
    Dim calls As Long, mismatch As Long
    Dim total As Long: total = CollectUntilDone(mode, ids, got, calls, mismatch)

    Dim label As String: label = "[⑥-1 受信=0, RaiseEvent=0 / バッファー空] "
    AssertEq label & "TakeEvents×3回の戻り値の合計が0であること", ret, 0
    AssertEq label & "結果を1件も受け取らないこと", got0, 0
    AssertEq label & "未処理メッセージなし扱いのままであること(UnprocessedBiDi)", backlog, False
    AssertEq label & "受信を再開すると、待たされていた結果が全件届くこと", total, NUM_ACCUMULATE
    AssertEq label & "値の取り違えがないこと", mismatch, 0
    AssertErrors label

    '⑥-2 RaiseEvent上限で残った未処理分だけを処理し、新しく届いた分には触らない
    PrepareCase mode, RECEIVE_UNLIMITED, 10
    FireAccumulate ctx, ids, got
    Dim ret1 As Long: ret1 = SafeTakeEvents(mode)
    Dim got1 As Long: got1 = CollectResults(mode, ids, got)

    '新しいコマンドを撃って、届き切るまで待つ（値は`i * 3`）
    Dim newIds() As Long, newGot() As Boolean
    FireMany ctx, newIds, newGot, NUM_EXTRA, 3
    CDPHelpers.Sleep 1

    SetLimits mode, RECEIVE_NONE, 0
    Dim ret2 As Long: ret2 = SafeTakeEvents(mode)
    Dim got2 As Long: got2 = CollectResults(mode, ids, got)
    Dim gotNew As Long: gotNew = CollectResults(mode, newIds, newGot)
    Dim backlog2 As Boolean: backlog2 = mode.UnprocessedBiDi

    '受信を再開すれば、新しい分が届く
    SetLimits mode, RECEIVE_UNLIMITED, 0
    calls = 0: mismatch = 0
    Dim totalNew As Long: totalNew = CollectUntilDone(mode, newIds, newGot, calls, mismatch, 3)

    label = "[⑥-2 受信=-1→0, RaiseEvent=10→0 / 未処理あり] "
    AssertEq label & "(前提) 1回目は上限の10件だけRaiseEventすること(戻り値)", ret1, 10
    AssertTrue label & "受信=0のTakeEventsの戻り値が、残りのBiDi結果件数以上であること(戻り値:" & ret2 & ")", (ret2 >= NUM_ACCUMULATE - got1)
    AssertEq label & "受信=0のTakeEventsで、残りの結果を全部受け取ること", got1 + got2, NUM_ACCUMULATE
    AssertEq label & "受信=0のTakeEventsでは、新しく届いた結果を受け取らないこと", gotNew, 0
    AssertEq label & "受信=0のTakeEventsの後、未処理メッセージが残っていないこと(UnprocessedBiDi)", backlog2, False
    AssertEq label & "受信を再開すると、新しい結果が全件届くこと", totalNew, NUM_EXTRA
    AssertEq label & "新しい結果の値の取り違えがないこと", mismatch, 0
    AssertErrors label
    Debug.Print "    (情報) " & label & "1回目のBiDi結果: " & got1 & "件、受信=0のTakeEventsの戻り値: " & ret2 & "（BiDi結果 " & got2 & "件）"
End Sub

'==============================================================================
' ⑤ 破棄モード
'==============================================================================
Private Sub Test05_Destruction(ctx As WebDriverBiDiContext, mode As WebDriverBiDiMode)
    PrintSection "⑤ 破棄モード: 新しく届いた分も、溜まっていた未処理分も全部捨てる"

    Dim ids() As Long, got() As Boolean, label As String, ret As Long

    '⑤-1 受信上限ありでも、届いている分を全部捨てる
    PrepareCase mode, 1, 1
    FireAccumulate ctx, ids, got
    ret = SafeTakeEvents(mode, destruction:=True)

    label = "[⑤-1 受信=1, RaiseEvent=1 / 届いている分を破棄] "
    AssertEq label & "破棄モードのTakeEventsはRaiseEventしないこと(戻り値)", ret, 0
    AssertEq label & "破棄後、未処理メッセージが残っていないこと(UnprocessedBiDi)", mode.UnprocessedBiDi, False
    AssertEq label & "捨てた結果が後から出てこないこと(出てきた件数)", CountLeaked(mode, ids, got), 0
    CheckNewCommands ctx, mode, label
    AssertErrors label

    '⑤-2 RaiseEvent上限で残った未処理分も捨てる
    PrepareCase mode, RECEIVE_UNLIMITED, 1
    FireAccumulate ctx, ids, got
    SafeTakeEvents mode
    Dim got1 As Long: got1 = CollectResults(mode, ids, got)
    Dim backlog As Boolean: backlog = mode.UnprocessedBiDi
    ret = SafeTakeEvents(mode, destruction:=True)
    Dim afterDestroy As Boolean: afterDestroy = mode.UnprocessedBiDi

    label = "[⑤-2 受信=-1, RaiseEvent=1 / 未処理分を破棄] "
    AssertEq label & "(前提) 破棄前は未処理が残っていること(UnprocessedBiDi)", backlog, True
    AssertEq label & "破棄モードのTakeEventsはRaiseEventしないこと(戻り値)", ret, 0
    AssertEq label & "破棄後、未処理メッセージが残っていないこと(UnprocessedBiDi)", afterDestroy, False
    AssertEq label & "未処理だった結果が後から出てこないこと(出てきた件数)", CountLeaked(mode, ids, got), 0
    CheckNewCommands ctx, mode, label
    AssertErrors label
    Debug.Print "    (情報) " & label & "破棄前に受け取れたBiDi結果: " & got1 & "件"

    '⑤-3 推奨フロー：受信=0で未処理分を処理し切ってから、破棄する
    PrepareCase mode, RECEIVE_UNLIMITED, 10
    FireAccumulate ctx, ids, got
    SafeTakeEvents mode
    got1 = CollectResults(mode, ids, got)

    Dim newIds() As Long, newGot() As Boolean
    FireMany ctx, newIds, newGot, NUM_EXTRA, 3
    CDPHelpers.Sleep 1

    SetLimits mode, RECEIVE_NONE, 0
    Dim ret2 As Long: ret2 = SafeTakeEvents(mode)
    Dim got2 As Long: got2 = CollectResults(mode, ids, got)
    ret = SafeTakeEvents(mode, destruction:=True)

    label = "[⑤-3 受信=0で処理し切ってから破棄] "
    AssertEq label & "破棄前に、溜めた結果を全件受け取れること", got1 + got2, NUM_ACCUMULATE
    AssertTrue label & "受信=0のTakeEventsの戻り値が、残りのBiDi結果件数以上であること(戻り値:" & ret2 & ")", (ret2 >= NUM_ACCUMULATE - got1)
    AssertEq label & "破棄モードのTakeEventsはRaiseEventしないこと(戻り値)", ret, 0
    AssertEq label & "後から撃った分は捨てられ、出てこないこと(出てきた件数)", CountLeaked(mode, newIds, newGot), 0
    CheckNewCommands ctx, mode, label
    AssertErrors label
End Sub

'==============================================================================
' ④ メッセージ欠け状態での復帰
'==============================================================================
Private Sub Test04_PartialMessage(ctx As WebDriverBiDiContext, mode As WebDriverBiDiMode)
    PrintSection "④ メッセージ欠け: 大きなメッセージを、受信API上限ありで分割受信する"

    'ASCII 1000文字ごとに、マルチバイト(3バイト) + サロゲートペア(4バイト)を1つずつ混ぜる
    'JavaScript側は`\uXXXX`のエスケープで渡す（VBAソースにマルチバイト文字を直書きしないため）
    Dim bs As String: bs = Chr$(92)
    Dim ascii1000 As String: ascii1000 = Replace(Space$(100), " ", "abcdefghij")
    Dim mbJs As String: mbJs = "('abcdefghij'.repeat(100) + '" & bs & "u65E5" & bs & "uD83C" & bs & "uDF63')"
    Dim mbVb As String: mbVb = ascii1000 & ChrW(&H65E5) & ChrW(&HD83C) & ChrW(&HDF63)
    Dim mbRaw As String: mbRaw = ascii1000 & bs & "u65e5" & bs & "ud83c" & bs & "udf63"

    '④-D 対照：上限なし（ここが通らない場合は、上限とは無関係の問題）
    RunPartialCase ctx, mode, "④-D 対照（上限なし）約120KB × " & NUM_MULTI & "件", RECEIVE_UNLIMITED, 0, mbJs, mbVb, mbRaw, 120, NUM_MULTI
    '④-A ASCIIのみ 約3MB
    RunPartialCase ctx, mode, "④-A ASCII 3MB × 1件", 1, 0, "'abcdefghij'", "abcdefghij", "abcdefghij", 300000, 1
    '④-B マルチバイト混在 約1.5MB
    RunPartialCase ctx, mode, "④-B マルチバイト混在 1.5MB × 1件", 1, 0, mbJs, mbVb, mbRaw, 1500, 1
    '④-C 中くらい(約120KB)を複数件。RaiseEvent上限も同時に掛ける
    RunPartialCase ctx, mode, "④-C マルチバイト混在 120KB × " & NUM_MULTI & "件", 1, 1, mbJs, mbVb, mbRaw, 120, NUM_MULTI

    '④-E マルチバイトだらけ 約2.4MB（CDP版の④-Bと同じ文字列）
    Dim denseJs As String, denseVb As String, denseRaw As String
    DenseUnit denseJs, denseVb, denseRaw
    RunPartialCase ctx, mode, "④-E マルチバイトだらけ 2.4MB × 1件", 1, 0, denseJs, denseVb, denseRaw, 150000, 1
End Sub

'マルチバイト(3バイト)×3 + サロゲートペア(4バイト) + ASCII の組み合わせ
Private Sub DenseUnit(ByRef jsExpr As String, ByRef vbUnit As String, ByRef rawUnit As String)
    Dim bs As String: bs = Chr$(92)
    jsExpr = "'" & bs & "u65E5" & bs & "u672C" & bs & "u8A9E" & bs & "uD83C" & bs & "uDF63abc'"
    vbUnit = ChrW(&H65E5) & ChrW(&H672C) & ChrW(&H8A9E) & ChrW(&HD83C) & ChrW(&HDF63) & "abc"
    rawUnit = bs & "u65e5" & bs & "u672c" & bs & "u8a9e" & bs & "ud83c" & bs & "udf63abc"
End Sub

Private Sub RunPartialCase(ctx As WebDriverBiDiContext, mode As WebDriverBiDiMode, caseName As String, _
                           receiveLimit As Long, raiseLimit As Long, _
                           jsUnitExpr As String, vbUnit As String, rawUnit As String, repeatCount As Long, messageCount As Long)
    Debug.Print "    (開始) " & caseName & " / 受信=" & receiveLimit & ", RaiseEvent=" & raiseLimit
    PrepareCase mode, receiveLimit, raiseLimit

    '1. i番目は「i: + 単位文字列 × repeatCount」を返す
    Dim ids() As Long, got() As Boolean, i As Long
    ReDim ids(1 To messageCount): ReDim got(1 To messageCount)
    For i = 1 To messageCount
        ids(i) = FireEvaluate(ctx, "String(" & i & ") + ':' + " & jsUnitExpr & ".repeat(" & repeatCount & ")")
    Next

    '期待値は、デコード後の表記と、`\uXXXX`のままの表記の2通りを用意
    Dim bodyDecoded As String: bodyDecoded = Replace(Space$(repeatCount), " ", vbUnit)
    Dim bodyRaw As String: bodyRaw = LCase$(Replace(Space$(repeatCount), " ", rawUnit))

    '2. ブラウザ側がPipe/ソケットを埋めるまで待つ
    CDPHelpers.Sleep 1

    '3. 全件そろうまで受け取る。結果がまだ無いのに戻ってきた回数も数える
    Dim calls As Long, partialReturns As Long, mismatch As Long, remaining As Long
    Dim resJson As String, raw As String, newCount As Long
    Dim t0 As Double, maxCallMs As Double
    remaining = messageCount
    Dim startMs As Double: startMs = CDPHelpers.TimerCounter
    Do While remaining > 0 And CDPHelpers.TimerCounter - startMs < TIMEOUT_MS
        t0 = CDPHelpers.TimerCounter
        SafeTakeEvents mode
        If CDPHelpers.TimerCounter - t0 > maxCallMs Then maxCallMs = CDPHelpers.TimerCounter - t0
        calls = calls + 1

        newCount = 0
        For i = 1 To messageCount
            If Not got(i) Then
                resJson = mode.TakeResultBiDi(ids(i))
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
        If newCount = 0 Then partialReturns = partialReturns + 1
    Loop

    Dim label As String: label = "[" & caseName & " / 受信=" & receiveLimit & ", RaiseEvent=" & raiseLimit & "] "
    AssertEq label & "全件回収できること", messageCount - remaining, messageCount
    AssertEq label & "中身が1文字も欠けず、化けていないこと(不一致件数)", mismatch, 0
    AssertErrors label
    '1件がPipe/受信バッファー(1MB)を超える場合、受信上限ありなら、完成前に一度はbas側へ戻るはず
    If receiveLimit > 0 And messageCount = 1 Then
        AssertTrue label & "完成前に一度はbas側へ戻っていること(結果なしで戻った回数:" & partialReturns & ")", (partialReturns > 0)
    End If
    Debug.Print "    (情報) " & label & "TakeEvents呼び出し回数: " & calls & "（うち結果なしで戻った回数: " & partialReturns & "）、1回の最長: " & Format(maxCallMs, "0") & "ms"
End Sub

'==============================================================================
' ⑦ 欠けたままの破棄
'==============================================================================
Private Sub Test07_DestroyPartial(ctx As WebDriverBiDiContext, mode As WebDriverBiDiMode)
    PrintSection "⑦ 欠けたままの破棄: メッセージが途中までの状態で破棄しても、その後の受信が壊れない"

    Dim denseJs As String, denseVb As String, denseRaw As String
    DenseUnit denseJs, denseVb, denseRaw

    RunDestroyPartialCase ctx, mode, "⑦-A ASCII 3MB", "'abcdefghij'", 300000
    RunDestroyPartialCase ctx, mode, "⑦-B マルチバイトだらけ 2.4MB", denseJs, 150000
End Sub

Private Sub RunDestroyPartialCase(ctx As WebDriverBiDiContext, mode As WebDriverBiDiMode, caseName As String, jsUnitExpr As String, repeatCount As Long)
    Debug.Print "    (開始) " & caseName
    PrepareCase mode, 1, 0

    '1. 大きな結果を1件撃ち、受信上限1で1回だけ受け取って「欠け」状態にする
    Dim ids() As Long, got() As Boolean
    ReDim ids(1 To 1): ReDim got(1 To 1)
    ids(1) = FireEvaluate(ctx, "'1:' + " & jsUnitExpr & ".repeat(" & repeatCount & ")")
    CDPHelpers.Sleep 1
    '※mapperTab経由では、先に小さい`Runtime.evaluate`の結果が届くため、1回目では大きいメッセージに
    '  手が付かないことがある。欠けた状態になるまで(最大20回)受信上限1で呼ぶ
    Dim got1 As Long, partialBefore As Boolean, tries As Long
    Do
        SafeTakeEvents mode
        tries = tries + 1
        got1 = got1 + CollectResults(mode, ids, got)
        partialBefore = mode.UnprocessedBiDi
    Loop Until partialBefore Or got1 > 0 Or tries >= 20

    '2. 受信=0なら、欠けたままでもエラーにならずに戻ること
    SetLimits mode, RECEIVE_NONE, 0
    Dim k As Long, retNone As Long
    For k = 1 To 3
        retNone = retNone + SafeTakeEvents(mode)
    Next
    Dim partialKept As Boolean: partialKept = mode.UnprocessedBiDi

    '3. 欠けたまま破棄する
    Dim ret As Long: ret = SafeTakeEvents(mode, destruction:=True)
    Dim afterDestroy As Boolean: afterDestroy = mode.UnprocessedBiDi

    Dim label As String: label = "[" & caseName & " / 欠けたまま破棄] "
    AssertEq label & "(前提) 1回目では結果が完成せず、欠けた状態であること", got1 & "/" & partialBefore, "0/True"
    AssertEq label & "受信=0のTakeEventsの後も、欠けた分は残っていること(UnprocessedBiDi)", partialKept, True
    AssertEq label & "破棄モードのTakeEventsはRaiseEventしないこと(戻り値)", ret, 0
    AssertEq label & "破棄後、未処理メッセージが残っていないこと(UnprocessedBiDi)", afterDestroy, False
    AssertEq label & "破棄した大きな結果が後から出てこないこと(出てきた件数)", CountLeaked(mode, ids, got), 0
    CheckNewCommands ctx, mode, label
    AssertErrors label
    '※欠けた大きなメッセージの手前に、`Runtime.evaluate`の結果(小さいCDPメッセージ)が完成していることがあるため、
    '  受信=0のTakeEventsの戻り値は0とは限らない
    Debug.Print "    (情報) " & label & "欠けた状態になるまでのTakeEvents呼び出し回数: " & tries & "、受信=0のTakeEvents×3回の戻り値の合計: " & retNone
End Sub

'==============================================================================
' ヘルパー
'==============================================================================
'2種類の上限を設定する
Private Sub SetLimits(mode As WebDriverBiDiMode, receiveLimit As Long, raiseLimit As Long)
    mode.SetLimitReceive = receiveLimit
    mode.SetLimitTakeEvents = raiseLimit
End Sub

'前のケースの残りを上限なしで受け取り切ってから、このケースの上限を設定する
Private Sub PrepareCase(mode As WebDriverBiDiMode, receiveLimit As Long, raiseLimit As Long)
    SetLimits mode, RECEIVE_UNLIMITED, 0

    Dim k As Long
    For k = 1 To 10
        SafeTakeEvents mode
        CDPHelpers.Sleep 0.05
    Next
    k = 0
    Do While mode.UnprocessedBiDi And k < 1000
        SafeTakeEvents mode
        k = k + 1
    Loop

    errCount = 0: firstErr = vbNullString
    SetLimits mode, receiveLimit, raiseLimit
End Sub

'`TakeEvents`を呼び、`RaiseEvent`した回数を返す。エラーが起きても止めずに記録する
Private Function SafeTakeEvents(mode As WebDriverBiDiMode, Optional destruction As Boolean) As Long
    On Error GoTo ErrHandler
    SafeTakeEvents = mode.TakeEvents(destruction:=destruction)
    Exit Function
ErrHandler:
    errCount = errCount + 1
    If LenB(firstErr) = 0 Then firstErr = Err.Number & ": " & Left$(Err.Description, 200)
End Function

'i番目は`i`を返す非同期コマンドを`NUM_ACCUMULATE`件撃ち、結果が届き切るまで待つ
Private Sub FireAccumulate(ctx As WebDriverBiDiContext, ids() As Long, got() As Boolean)
    FireMany ctx, ids, got, NUM_ACCUMULATE, 1
    CDPHelpers.Sleep 1
End Sub

'i番目は`i * factor`を返す非同期コマンドを`count`件撃つ（届き切るのは待たない）
Private Sub FireMany(ctx As WebDriverBiDiContext, ids() As Long, got() As Boolean, count As Long, factor As Long)
    ReDim ids(1 To count): ReDim got(1 To count)
    Dim i As Long
    For i = 1 To count
        ids(i) = FireEvaluate(ctx, CStr(i * factor))
    Next
End Sub

'`expression`を評価する`script.evaluate`を非同期で撃ち、コマンドIDを返す
Private Function FireEvaluate(ctx As WebDriverBiDiContext, expression As String) As Long
    FireEvaluate = ctx.jsEval(expression, RunAsyncBiDi:=True)
End Function

'`script.evaluate`の結果Jsonから`value`を取り出す。取れない場合は`Null`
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

'結果Jsonから、文字列`value`の中身を、エスケープを解かずにそのまま取り出す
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
Private Function CollectResults(mode As WebDriverBiDiMode, ids() As Long, got() As Boolean) As Long
    Dim i As Long, resJson As String
    For i = LBound(ids) To UBound(ids)
        If Not got(i) Then
            resJson = mode.TakeResultBiDi(ids(i))
            If StrPtr(resJson) Then
                got(i) = True
                CollectResults = CollectResults + 1
            End If
        End If
    Next
End Function

'上限なしに戻し、しばらく受け取り続けて、捨てたはずの結果が出てきた件数を返す
Private Function CountLeaked(mode As WebDriverBiDiMode, ids() As Long, got() As Boolean) As Long
    SetLimits mode, RECEIVE_UNLIMITED, 0
    Dim k As Long
    For k = 1 To 10
        SafeTakeEvents mode
        CountLeaked = CountLeaked + CollectResults(mode, ids, got)
        CDPHelpers.Sleep 0.1
    Next
End Function

'破棄した後でも、新しいコマンドが取りこぼし・混線なく返ってくること
Private Sub CheckNewCommands(ctx As WebDriverBiDiContext, mode As WebDriverBiDiMode, label As String)
    SetLimits mode, RECEIVE_UNLIMITED, 0

    Dim ids() As Long, got() As Boolean
    FireMany ctx, ids, got, NUM_AFTER, 11

    Dim calls As Long, mismatch As Long
    Dim total As Long: total = CollectUntilDone(mode, ids, got, calls, mismatch, 11)
    AssertEq label & "破棄後の新しいコマンド" & NUM_AFTER & "件が全部返ってくること", total, NUM_AFTER
    AssertEq label & "破棄後の新しいコマンド結果に、値の取り違えがないこと", mismatch, 0
End Sub

'全件そろうまで`TakeEvents`→回収を繰り返し、今回回収できた件数を返す
'i番目の値が`i * factor`かも確認し、違えば`mismatch`に数える
Private Function CollectUntilDone(mode As WebDriverBiDiMode, ids() As Long, got() As Boolean, _
                                  ByRef calls As Long, ByRef mismatch As Long, Optional factor As Long = 1) As Long
    Dim remaining As Long, i As Long
    For i = LBound(got) To UBound(got)
        If Not got(i) Then remaining = remaining + 1
    Next

    Dim resJson As String, v As Variant
    Dim startMs As Double: startMs = CDPHelpers.TimerCounter
    Do While remaining > 0 And CDPHelpers.TimerCounter - startMs < TIMEOUT_MS
        SafeTakeEvents mode
        calls = calls + 1

        For i = LBound(ids) To UBound(ids)
            If Not got(i) Then
                resJson = mode.TakeResultBiDi(ids(i))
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
