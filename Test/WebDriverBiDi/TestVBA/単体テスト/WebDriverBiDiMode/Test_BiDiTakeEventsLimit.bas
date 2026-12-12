Attribute VB_Name = "Test_BiDiTakeEventsLimit"
'==============================================================================================================
'   WebDriverBiDi版：`WebDriverBiDiMode.SetLimitReceive`（受信APIの呼び出し回数上限）と
'   `WebDriverBiDiMode.SetLimitTakeEvents`（1回の`TakeEvents`で`RaiseEvent`する回数上限）の動作確認
'--------------------------------------------------------------------------------------------------------------
' ・CDP版(Test_TakeEventsLimit)と同じ観点。ただしmapperTab経由のため、BiDiコマンド1件につき
'   CDPメッセージが「`Runtime.evaluate`の結果 + `Runtime.bindingCalled`(BiDi結果)」の2件届く想定。
'   上限はCDPメッセージ単位で効くため、②の1回目で受け取れるBiDi結果は、上限の約半分になるはず
' ・① 上限 0/0 は今まで通り    ：溜まった結果を、1回の`TakeEvents`で全件受け取れること
' ・② RaiseEvent上限           ：1回の`TakeEvents`で受け取れるBiDi結果が上限以内であること
' ・③ 受信API上限              ：小さいメッセージを大量に撃ち、取りこぼし・混線がないこと
' ・④ メッセージ欠け           ：受信API上限により、1件のメッセージが途中までしか届いていない状態になっても、
'                                エラーにならずにbas側へ戻り、最終的に中身が1文字も欠けずに届くこと
'                                ※BiDi結果は`Runtime.bindingCalled`の`payload`として、ライブラリ内部でデコードされる。
'                                  ④-B/Cはマルチバイトを「ASCIIの中にまばらに混ぜる」形、
'                                  ④-Eは非ASCII(=`\uXXXX`)だらけの形で、デコード速度も兼ねて確認する
' ・⑤ 破棄モード               ：受信API上限があっても、破棄モードは溜まった分を全部捨てること
' ・実行前に WebDriverBiDi が起動可であること。`RunAll_BiDiTakeEventsLimit_Tests`を実行
'==============================================================================================================
Option Explicit

Private Const NUM_COMMANDS      As Long = 100       '③で撃つ非同期コマンド数
Private Const NUM_ACCUMULATE    As Long = 60        '①②⑤で溜める非同期コマンド数
Private Const NUM_MULTI         As Long = 20        '④-Cで撃つ、中くらいのメッセージ数
Private Const TIMEOUT_MS        As Double = 60000   '回収待ちの上限(ミリ秒)
Private Const CDP_PER_COMMAND   As Long = 2         'BiDiコマンド1件あたりのCDPメッセージ数(想定)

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

    PrintHeader "[BiDi] SetLimitReceive / SetLimitTakeEvents 検証テスト 開始"

    Test01_ZeroMeansUnlimited ctx, mode
    Test02_RaiseEventLimit ctx, mode
    Test03_ReceiveLimitNoLoss ctx, mode
    Test05_DestructionIgnoresLimit ctx, mode
    '※VBEのエラートラップが「クラス モジュールで中断」の場合、`TakeEvents`内のエラーは
    '  `SafeTakeEvents`で受け止められず、ここで止まります。そのため④を最後にしています
    Test04_PartialMessage ctx, mode

    '既定(上限なし)に戻しておく
    SetLimits mode, 0, 0

    PrintHeader "テスト結果: PASS=" & passCount & " / FAIL=" & failCount & " / 合計=" & (passCount + failCount)

    mode.CloseBrowser
End Sub

'==============================================================================
' ① 上限 0/0 は今まで通り
'==============================================================================
Private Sub Test01_ZeroMeansUnlimited(ctx As WebDriverBiDiContext, mode As WebDriverBiDiMode)
    PrintSection "① 上限 0/0（今まで通り）: 溜まった " & NUM_ACCUMULATE & " 件を TakeEvents 1回で受け取る"

    PrepareCase mode, 0, 0

    Dim ids() As Long, got() As Boolean
    FireAccumulate ctx, ids, got

    SafeTakeEvents mode
    Dim firstCount As Long: firstCount = CollectResults(mode, ids, got)

    Dim label As String: label = "[受信=0, RaiseEvent=0] "
    AssertEq label & "1回目で全件受け取れること", firstCount, NUM_ACCUMULATE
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
    PrepareCase mode, 0, limitCount

    '1. i番目は`i`を返す非同期コマンドを撃ち、届き切るまで待つ
    Dim ids() As Long, got() As Boolean
    FireAccumulate ctx, ids, got

    '2. 1回だけ受け取る
    SafeTakeEvents mode
    Dim firstCount As Long: firstCount = CollectResults(mode, ids, got)
    Dim backlog As Boolean: backlog = mode.UnprocessedBiDi

    '3. 残りを回収しつつ、値の取り違えも確認
    Dim calls As Long, mismatch As Long
    Dim total As Long: total = CollectUntilDone(mode, ids, got, calls, mismatch)

    Dim label As String: label = "[受信=0, RaiseEvent=" & limitCount & "] "
    If limitCount >= NUM_ACCUMULATE * CDP_PER_COMMAND Then
        AssertEq label & "上限が全メッセージ数以上なら、1回目で全件受け取ること", firstCount, NUM_ACCUMULATE
        AssertEq label & "1回目の後、未処理メッセージが残っていないこと(UnprocessedBiDi)", backlog, False
    Else
        AssertTrue label & "1回目のBiDi結果が上限以内であること(実際:" & firstCount & "件)", (firstCount <= limitCount)
        AssertEq label & "1回目の後、未処理メッセージが残っていること(UnprocessedBiDi)", backlog, True
    End If
    AssertEq label & "最終的に全件回収できること", firstCount + total, NUM_ACCUMULATE
    AssertEq label & "値の取り違えがないこと", mismatch, 0
    AssertErrors label
    Debug.Print "    (情報) " & label & "1回目のBiDi結果: " & firstCount & "件（上限÷" & CDP_PER_COMMAND & "=" & (limitCount \ CDP_PER_COMMAND) & "）、全件回収までのTakeEvents呼び出し回数: " & (calls + 1)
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
    ReDim ids(1 To NUM_COMMANDS): ReDim got(1 To NUM_COMMANDS)
    Dim i As Long
    For i = 1 To NUM_COMMANDS
        ids(i) = FireEvaluate(ctx, CStr(i * 7))
    Next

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
    RunPartialCase ctx, mode, "④-D 対照（上限なし）約120KB × " & NUM_MULTI & "件", 0, 0, mbJs, mbVb, mbRaw, 120, NUM_MULTI
    '④-A ASCIIのみ 約3MB
    RunPartialCase ctx, mode, "④-A ASCII 3MB × 1件", 1, 0, "'abcdefghij'", "abcdefghij", "abcdefghij", 300000, 1
    '④-B マルチバイト混在 約1.5MB
    RunPartialCase ctx, mode, "④-B マルチバイト混在 1.5MB × 1件", 1, 0, mbJs, mbVb, mbRaw, 1500, 1
    '④-C 中くらい(約120KB)を複数件。RaiseEvent上限も同時に掛ける
    RunPartialCase ctx, mode, "④-C マルチバイト混在 120KB × " & NUM_MULTI & "件", 1, 1, mbJs, mbVb, mbRaw, 120, NUM_MULTI

    '④-E マルチバイトだらけ 約2.4MB（CDP版の④-Bと同じ文字列）
    '    `BiDiCDPJConv.Hex4ToLong`が`ByVal`だった頃は、`payload`のデコードだけで数分かかっていたケース
    Dim denseJs As String: denseJs = "'" & bs & "u65E5" & bs & "u672C" & bs & "u8A9E" & bs & "uD83C" & bs & "uDF63abc'"
    Dim denseVb As String: denseVb = ChrW(&H65E5) & ChrW(&H672C) & ChrW(&H8A9E) & ChrW(&HD83C) & ChrW(&HDF63) & "abc"
    Dim denseRaw As String: denseRaw = bs & "u65e5" & bs & "u672c" & bs & "u8a9e" & bs & "ud83c" & bs & "udf63abc"
    RunPartialCase ctx, mode, "④-E マルチバイトだらけ 2.4MB × 1件", 1, 0, denseJs, denseVb, denseRaw, 150000, 1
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
    '※数MBの文字列を`BiDiCDPJConv`でデコードすると極端に遅くなるため、結果Jsonの`value`部分をそのまま比較する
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
' ⑤ 破棄モード
'==============================================================================
Private Sub Test05_DestructionIgnoresLimit(ctx As WebDriverBiDiContext, mode As WebDriverBiDiMode)
    PrintSection "⑤ 破棄モード: 受信API上限ありでも、溜まった分を全部捨てる"

    PrepareCase mode, 1, 1

    '1. 結果を溜めてから、破棄モードで1回だけ呼ぶ
    Dim ids() As Long, got() As Boolean
    FireAccumulate ctx, ids, got
    SafeTakeEvents mode, destruction:=True

    '2. 上限なしに戻し、捨てたはずの結果が出てこないか確認
    SetLimits mode, 0, 0
    Dim k As Long, leaked As Long
    For k = 1 To 5
        SafeTakeEvents mode
        leaked = leaked + CollectResults(mode, ids, got)
        CDPHelpers.Sleep 0.05
    Next

    '3. 破棄した後でも、新しいコマンドが正常に返ってくること
    Dim id As Long: id = FireEvaluate(ctx, "12345")
    Dim resJson As String: resJson = mode.AutoWaitTakeResultBiDi(id)

    Dim label As String: label = "[破棄モード / 受信=1, RaiseEvent=1] "
    AssertEq label & "捨てた結果が後から出てこないこと(出てきた件数)", leaked, 0
    AssertEq label & "破棄後の新しいコマンド結果が正しいこと", ResultValue(resJson), 12345
    AssertErrors label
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
    SetLimits mode, 0, 0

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

'`TakeEvents`を呼ぶ。エラーが起きても止めずに記録する
Private Sub SafeTakeEvents(mode As WebDriverBiDiMode, Optional destruction As Boolean)
    On Error GoTo ErrHandler
    mode.TakeEvents destruction:=destruction
    Exit Sub
ErrHandler:
    errCount = errCount + 1
    If LenB(firstErr) = 0 Then firstErr = Err.Number & ": " & Left$(Err.Description, 200)
End Sub

'i番目は`i`を返す非同期コマンドを`NUM_ACCUMULATE`件撃ち、結果が届き切るまで待つ
Private Sub FireAccumulate(ctx As WebDriverBiDiContext, ids() As Long, got() As Boolean)
    ReDim ids(1 To NUM_ACCUMULATE): ReDim got(1 To NUM_ACCUMULATE)
    Dim i As Long
    For i = 1 To NUM_ACCUMULATE
        ids(i) = FireEvaluate(ctx, CStr(i))
    Next
    CDPHelpers.Sleep 1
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
