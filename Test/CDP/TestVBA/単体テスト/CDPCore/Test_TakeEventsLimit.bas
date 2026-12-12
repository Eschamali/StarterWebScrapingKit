Attribute VB_Name = "Test_TakeEventsLimit"
'==============================================================================================================
'   `CDPBrowser.SetLimitReceive`（受信APIの呼び出し回数上限）と
'   `CDPBrowser.SetLimitTakeEvents`（1回の`TakeEvents`で`RaiseEvent`する回数上限）の動作確認
'--------------------------------------------------------------------------------------------------------------
' ・① 上限 0/0 は今まで通り    ：溜まった結果を、1回の`TakeEvents`で全件受け取れること
' ・② RaiseEvent上限           ：溜まった結果を、1回の`TakeEvents`でちょうど上限件数だけ受け取れること
' ・③ 受信API上限              ：小さいメッセージを大量に撃ち、取りこぼし・混線がないこと
' ・④ メッセージ欠け           ：受信API上限により、1件のメッセージが途中までしか届いていない状態になっても、
'                                エラーにならずにbas側へ戻り、最終的に中身が1文字も欠けずに届くこと
'                                （ASCII／マルチバイト＋サロゲートペア／複数件の混在）
' ・⑤ 破棄モード               ：受信API上限があっても、破棄モードは溜まった分を全部捨てること
' ・実行前に CDP が起動可であること。`RunAll_TakeEventsLimit_Tests`を実行
'==============================================================================================================
Option Explicit

Private Const NUM_COMMANDS      As Long = 100       '③で撃つ非同期コマンド数
Private Const NUM_ACCUMULATE    As Long = 60        '①②⑤で溜める非同期コマンド数
Private Const NUM_MULTI         As Long = 20        '④-Cで撃つ、中くらいのメッセージ数
Private Const TIMEOUT_MS        As Double = 60000   '回収待ちの上限(ミリ秒)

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
Public Sub RunAll_TakeEventsLimit_Tests()
    Dim ctx As CDPContext: Set ctx = ShSetting01_StartBrowser.StartCDPModeContext
    Dim chrome As CDPBrowser: Set chrome = ctx.ThisCDPBrowser

    passCount = 0: failCount = 0

    PrintHeader "SetLimitReceive / SetLimitTakeEvents 検証テスト 開始"

    Test01_ZeroMeansUnlimited ctx, chrome
    Test02_RaiseEventLimit ctx, chrome
    Test03_ReceiveLimitNoLoss ctx, chrome
    Test05_DestructionIgnoresLimit ctx, chrome
    '※VBEのエラートラップが「クラス モジュールで中断」の場合、`TakeEvents`内のエラーは
    '  `SafeTakeEvents`で受け止められず、ここで止まります。そのため④を最後にしています
    Test04_PartialMessage ctx, chrome

    '既定(上限なし)に戻しておく
    SetLimits chrome, 0, 0

    PrintHeader "テスト結果: PASS=" & passCount & " / FAIL=" & failCount & " / 合計=" & (passCount + failCount)

    chrome.CloseBrowser
End Sub

'==============================================================================
' ① 上限 0/0 は今まで通り
'==============================================================================
Private Sub Test01_ZeroMeansUnlimited(ctx As CDPContext, chrome As CDPBrowser)
    PrintSection "① 上限 0/0（今まで通り）: 溜まった " & NUM_ACCUMULATE & " 件を TakeEvents 1回で受け取る"

    PrepareCase chrome, 0, 0

    Dim ids() As Long, got() As Boolean
    FireAccumulate ctx, ids, got

    SafeTakeEvents chrome
    Dim firstCount As Long: firstCount = CollectResults(ctx, ids, got)

    Dim label As String: label = "[受信=0, RaiseEvent=0] "
    AssertEq label & "1回目で全件受け取れること", firstCount, NUM_ACCUMULATE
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
    PrepareCase chrome, 0, limitCount

    '1. i番目は`i`を返す非同期コマンドを撃ち、届き切るまで待つ
    Dim ids() As Long, got() As Boolean
    FireAccumulate ctx, ids, got

    '2. 1回だけ受け取る
    SafeTakeEvents chrome
    Dim firstCount As Long: firstCount = CollectResults(ctx, ids, got)
    Dim backlog As Boolean: backlog = chrome.UnprocessedCDP

    '3. 残りを回収しつつ、値の取り違えも確認
    Dim calls As Long, mismatch As Long
    Dim total As Long: total = CollectUntilDone(ctx, chrome, ids, got, calls, mismatch)

    Dim expected As Long: expected = IIf(limitCount < NUM_ACCUMULATE, limitCount, NUM_ACCUMULATE)
    Dim label As String: label = "[受信=0, RaiseEvent=" & limitCount & "] "
    AssertEq label & "1回目でちょうど上限件数を受け取ること", firstCount, expected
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

    '1. i番目のコマンドは、`i * 7`を返すJavaScriptを評価させる（届き切るのは待たない）
    Dim ids() As Long, got() As Boolean
    ReDim ids(1 To NUM_COMMANDS): ReDim got(1 To NUM_COMMANDS)
    Dim i As Long
    For i = 1 To NUM_COMMANDS
        ids(i) = FireEvaluate(ctx, CStr(i * 7))
    Next

    '2. 全件そろうまで受け取る
    Dim calls As Long, mismatch As Long
    Dim total As Long: total = CollectUntilDone(ctx, chrome, ids, got, calls, mismatch, 7)

    Dim label As String: label = "[受信=" & receiveLimit & ", RaiseEvent=" & raiseLimit & "] "
    AssertEq label & "全件回収できること", total, NUM_COMMANDS
    AssertEq label & "値の取り違えがないこと", mismatch, 0
    AssertErrors label
    Debug.Print "    (情報) " & label & "全件回収までのTakeEvents呼び出し回数: " & calls
End Sub

'==============================================================================
' ④ メッセージ欠け状態での復帰
'==============================================================================
Private Sub Test04_PartialMessage(ctx As CDPContext, chrome As CDPBrowser)
    PrintSection "④ メッセージ欠け: 大きなメッセージを、受信API上限ありで分割受信する"

    'マルチバイト(3バイト)×3 + サロゲートペア(4バイト) + ASCII の組み合わせ。UTF-8で16バイト
    'JavaScript側は`\uXXXX`のエスケープで渡す（VBAソースにマルチバイト文字を直書きしないため）
    Dim bs As String: bs = Chr$(92)
    Dim jsUnit As String: jsUnit = bs & "u65E5" & bs & "u672C" & bs & "u8A9E" & bs & "uD83C" & bs & "uDF63abc"
    Dim vbUnit As String: vbUnit = ChrW(&H65E5) & ChrW(&H672C) & ChrW(&H8A9E) & ChrW(&HD83C) & ChrW(&HDF63) & "abc"

    '④-D 対照：上限なし（ここが通らない場合は、上限とは無関係の問題）
    RunPartialCase ctx, chrome, "④-D 対照（上限なし）160KB × " & NUM_MULTI & "件", 0, 0, jsUnit, vbUnit, 10000, NUM_MULTI
    '④-A ASCIIのみ 約3MB
    RunPartialCase ctx, chrome, "④-A ASCII 3MB × 1件", 1, 0, "abcdefghij", "abcdefghij", 300000, 1
    '④-B マルチバイト 約2.4MB
    RunPartialCase ctx, chrome, "④-B マルチバイト 2.4MB × 1件", 1, 0, jsUnit, vbUnit, 150000, 1
    '④-C 中くらい(約160KB)を複数件。RaiseEvent上限も同時に掛ける
    RunPartialCase ctx, chrome, "④-C マルチバイト 160KB × " & NUM_MULTI & "件", 1, 1, jsUnit, vbUnit, 10000, NUM_MULTI
End Sub

Private Sub RunPartialCase(ctx As CDPContext, chrome As CDPBrowser, caseName As String, _
                           receiveLimit As Long, raiseLimit As Long, _
                           jsUnit As String, vbUnit As String, repeatCount As Long, messageCount As Long)
    Debug.Print "    (開始) " & caseName & " / 受信=" & receiveLimit & ", RaiseEvent=" & raiseLimit
    PrepareCase chrome, receiveLimit, raiseLimit

    '1. i番目は「i: + 単位文字列 × repeatCount」を返す
    Dim ids() As Long, got() As Boolean, i As Long
    ReDim ids(1 To messageCount): ReDim got(1 To messageCount)
    For i = 1 To messageCount
        ids(i) = FireEvaluate(ctx, "String(" & i & ") + ':' + '" & jsUnit & "'.repeat(" & repeatCount & ")")
    Next
    '期待値は、受信したJson上の表記（CDPは非ASCIIを`\uXXXX`で送る）と、デコード後の表記の2通りを用意
    '※数MBの文字列を`BiDiCDPJConv`でデコードすると、ほぼサイズの2乗で遅くなる(2MBで約40秒)ため、
    '  受信したJsonの`value`部分を、そのまま比較する
    Dim bodyRaw As String: bodyRaw = LCase$(Replace(Space$(repeatCount), " ", jsUnit))
    Dim bodyDecoded As String: bodyDecoded = Replace(Space$(repeatCount), " ", vbUnit)

    '2. ブラウザ側がPipe/ソケットを埋めるまで待つ
    CDPHelpers.Sleep 1

    '3. 全件そろうまで受け取る。結果がまだ無いのに戻ってきた回数も数える
    Dim calls As Long, partialReturns As Long, mismatch As Long, remaining As Long
    Dim resJson As String, raw As String, newCount As Long, lastJson As String
    Dim t0 As Double, maxCallMs As Double
    remaining = messageCount
    Dim startMs As Double: startMs = CDPHelpers.TimerCounter
    Do While remaining > 0 And CDPHelpers.TimerCounter - startMs < TIMEOUT_MS
        t0 = CDPHelpers.TimerCounter
        SafeTakeEvents chrome
        If CDPHelpers.TimerCounter - t0 > maxCallMs Then maxCallMs = CDPHelpers.TimerCounter - t0
        calls = calls + 1

        newCount = 0
        For i = 1 To messageCount
            If Not got(i) Then
                resJson = ctx.TakeResultCDP(ids(i))
                If StrPtr(resJson) Then
                    got(i) = True
                    remaining = remaining - 1
                    newCount = newCount + 1
                    lastJson = resJson

                    raw = RawStringValue(resJson)
                    If StrComp(LCase$(raw), CStr(i) & ":" & bodyRaw, vbBinaryCompare) = 0 Then
                        '受信Json上の表記で一致
                    ElseIf StrComp(raw, CStr(i) & ":" & bodyDecoded, vbBinaryCompare) = 0 Then
                        '非ASCIIがそのまま送られてきた場合
                    Else
                        mismatch = mismatch + 1
                        Debug.Print "    (詳細) " & i & "件目の不一致: 長さ 期待=" & (Len(CStr(i) & ":") + Len(bodyRaw)) & " 実際=" & Len(raw)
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

    '1件だけのケースは、`BiDiCDPJConv`でデコードしても一致するかと、その時間も確認する
    '※`Hex4ToLong`が`ByVal`だった頃は、`\uXXXX`だらけの2MBで約40秒かかっていた
    If messageCount = 1 And StrPtr(lastJson) <> 0 Then
        t0 = CDPHelpers.TimerCounter
        Dim decoded As Variant: decoded = ResultValue(lastJson)
        Dim decodeMs As Double: decodeMs = CDPHelpers.TimerCounter - t0
        AssertTrue label & "BiDiCDPJConvでデコードしても一致すること(" & Format(decodeMs, "0") & "ms)", _
                   (StrComp(decoded & "", "1:" & bodyDecoded, vbBinaryCompare) = 0)
    End If
End Sub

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

'==============================================================================
' ⑤ 破棄モード
'==============================================================================
Private Sub Test05_DestructionIgnoresLimit(ctx As CDPContext, chrome As CDPBrowser)
    PrintSection "⑤ 破棄モード: 受信API上限ありでも、溜まった分を全部捨てる"

    PrepareCase chrome, 1, 1

    '1. 結果を溜めてから、破棄モードで1回だけ呼ぶ
    Dim ids() As Long, got() As Boolean
    FireAccumulate ctx, ids, got
    SafeTakeEvents chrome, destruction:=True

    '2. 上限なしに戻し、捨てたはずの結果が出てこないか確認
    SetLimits chrome, 0, 0
    Dim k As Long, leaked As Long
    For k = 1 To 5
        SafeTakeEvents chrome
        leaked = leaked + CollectResults(ctx, ids, got)
        CDPHelpers.Sleep 0.05
    Next

    '3. 破棄した後でも、新しいコマンドが正常に返ってくること
    Dim id As Long: id = FireEvaluate(ctx, "12345")
    Dim resJson As String: resJson = ctx.AutoWaitTakeResultCDP(id)

    Dim label As String: label = "[破棄モード / 受信=1, RaiseEvent=1] "
    AssertEq label & "捨てた結果が後から出てこないこと(出てきた件数)", leaked, 0
    AssertEq label & "破棄後の新しいコマンド結果が正しいこと", ResultValue(resJson), 12345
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
    SetLimits chrome, 0, 0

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

'`TakeEvents`を呼ぶ。エラーが起きても止めずに記録する
Private Sub SafeTakeEvents(chrome As CDPBrowser, Optional destruction As Boolean)
    On Error GoTo ErrHandler
    chrome.TakeEvents destruction:=destruction
    Exit Sub
ErrHandler:
    errCount = errCount + 1
    If LenB(firstErr) = 0 Then firstErr = Err.Number & ": " & Left$(Err.Description, 200)
End Sub

'i番目は`i`を返す非同期コマンドを`NUM_ACCUMULATE`件撃ち、結果が届き切るまで待つ
Private Sub FireAccumulate(ctx As CDPContext, ids() As Long, got() As Boolean)
    ReDim ids(1 To NUM_ACCUMULATE): ReDim got(1 To NUM_ACCUMULATE)
    Dim i As Long
    For i = 1 To NUM_ACCUMULATE
        ids(i) = FireEvaluate(ctx, CStr(i))
    Next
    CDPHelpers.Sleep 1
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

'全件そろうまで`TakeEvents`→回収を繰り返し、今回回収できた件数を返す
'i番目の値が`i * factor`かも確認し、違えば`mismatch`に数える
Private Function CollectUntilDone(ctx As CDPContext, chrome As CDPBrowser, ids() As Long, got() As Boolean, _
                                  ByRef calls As Long, ByRef mismatch As Long, Optional factor As Long = 1) As Long
    Dim remaining As Long, i As Long
    For i = LBound(got) To UBound(got)
        If Not got(i) Then remaining = remaining + 1
    Next

    Dim resJson As String, v As Variant
    Dim startMs As Double: startMs = CDPHelpers.TimerCounter
    Do While remaining > 0 And CDPHelpers.TimerCounter - startMs < TIMEOUT_MS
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
