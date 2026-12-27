Attribute VB_Name = "Test_BiDiElement_ShadowDOM"
'==============================================================================
' WebDriverBiDiElement.cls 動作確認（ShadowDOM-Open/Close内操作編・Test_CDPElement_ShadowDOM.basのBiDi版）
' ・流れ：
'     TOP層 → getElementByXPathでShadow-Root手前の要素(host)を発見
'           → GetShadowRootでShadow-Root(open/close)内に侵入（通り抜けフープ）
'           → 侵入先のShadow-Root内で、TOP層版(Test_BiDiElement.bas)と同じテストケースを実施
' ・Shadow-Root内のXPath検索（getElementByXPath / getElementsByXPath）は、SD⑱で確認しています。
' ・CDP版にしかない機能（getIFrame / GetShadowRoots の複数一括取得）は、WebDriverBiDiElementにないため対象外です。
' ・open/closedどちらのShadow-Rootも、GetShadowRootが返すWebDriverBiDiElementの扱いは同一（BiDiの
'   script.callFunction(serializationOptions.includeShadowTree:="all")経由で侵入するため、closed特有の分岐は不要）。
' ・HTML: ForDevelopers\OperationCheck\CDP\TestHtml\Test_CDPElement\CDPElementTest.html（CDP版と共用）
' ・WORKSPACE_PATH をルートに設定してから RunAll_BiDiElement_ShadowDOM_Tests を実行
' 　※空の場合は、このブックの1つ上の階層をルートとみなします（build\配下に置いてる想定）
'==============================================================================
Option Explicit

Private passCount As Long
Private failCount As Long
Private failNames As String

'ワークスペースパス（StarterWebScrapingKit ルート）
Private Const WORKSPACE_PATH As String = ""

Private Function EOk() As String
    EOk = WorksheetFunction.Unichar(9989)
End Function

Private Function WorkspacePath() As String
    If LenB(WORKSPACE_PATH) Then
        WorkspacePath = WORKSPACE_PATH
    Else
        WorkspacePath = Left$(ThisWorkbook.Path, InStrRev(ThisWorkbook.Path, "\") - 1)
    End If
End Function

'==============================================================================
' エントリ
'==============================================================================
Public Sub RunAll_BiDiElement_ShadowDOM_Tests()
    Dim br As WebDriverBiDiContext: Set br = ShSetting01_StartBrowser.StartBiDiModeContext

    br.navigate "file:///" & Replace(WorkspacePath & "\ForDevelopers\OperationCheck\CDP\TestHtml\Test_CDPElement\CDPElementTest.html", "\", "/")
    br.Wait

    passCount = 0: failCount = 0: failNames = vbNullString

    PrintHeader "WebDriverBiDiElement ShadowDOM内操作 検証テスト 開始"

    'TOP層：Shadow-Root手前の要素(host)をXPathで発見 → GetShadowRootで侵入
    Dim hostOpen As WebDriverBiDiElement: Set hostOpen = br.getElementByXPath("//*[@id='shadowHostOpen']")
    Dim rootOpen As WebDriverBiDiElement: Set rootOpen = hostOpen.GetShadowRoot()
    AssertTrue "GetShadowRoot(open)への侵入成功", Not (rootOpen Is Nothing)

    Dim hostClosed As WebDriverBiDiElement: Set hostClosed = br.getElementByXPath("//*[@id='shadowHostClosed']")
    Dim rootClosed As WebDriverBiDiElement: Set rootClosed = hostClosed.GetShadowRoot()
    AssertTrue "GetShadowRoot(closed)への侵入成功", Not (rootClosed Is Nothing)

    '侵入に失敗した場合は、以降のテストが成り立たないので打ち切る
    If rootOpen Is Nothing Or rootClosed Is Nothing Then
        br.ThisWebDriverBiDiMode.CloseBrowser
        Err.Raise vbObjectError + 513, "Test_BiDiElement_ShadowDOM", "Shadow-Rootへの侵入に失敗しました" & failNames
    End If

    Test01_Value_SendString_ClearValue br, rootOpen, rootClosed
    Test02_InnerText_InnerHTML br, rootOpen, rootClosed
    Test03_Checked br, rootOpen, rootClosed
    Test04_Selected_SetSelection br, rootOpen, rootClosed
    Test05_Click_SimpleClick_FireEvent br, rootOpen, rootClosed
    Test06_SendClick_SendKey br, rootOpen, rootClosed
    Test07_GetAttribute_SetAttribute br, rootOpen, rootClosed
    Test08_Focus_SelectText br, rootOpen, rootClosed
    Test09_Submit br, rootOpen, rootClosed
    Test10_Traversal_Parent_Siblings_FirstChild br, rootOpen, rootClosed
    Test11_GetChildren_ElementsByQuery br, rootOpen, rootClosed
    Test12_ElementByID_Query_Scoped br, rootOpen, rootClosed
    Test13_IsExist_IfExist_OnExist_OnExistNot br, rootOpen, rootClosed
    Test14_SetFileInputFiles br, rootOpen, rootClosed
    Test15_Diagnostics_And_Options br, rootOpen, rootClosed
    Test16_SendHover br, rootOpen, rootClosed
    Test17_HoverReveal_Click br, rootOpen, rootClosed
    Test18_XPath br, rootOpen, rootClosed

    PrintHeader "テスト結果: PASS=" & passCount & " / FAIL=" & failCount & " / 合計=" & (passCount + failCount)

    br.jsEval "updateStatus('s-sce-summary','PASS=" & passCount & " FAIL=" & failCount & " " & EOk() & "', true)"

    br.ThisWebDriverBiDiMode.CloseBrowser

    '自動実行時に結果を判別できるよう、失敗があればエラーで返す
    If failCount > 0 Then Err.Raise vbObjectError + 513, "Test_BiDiElement_ShadowDOM", "FAIL=" & failCount & " / PASS=" & passCount & failNames
End Sub

'==============================================================================
' SD① value / sendString / clearValue
'==============================================================================
Private Sub Test01_Value_SendString_ClearValue(br As WebDriverBiDiContext, rootOpen As WebDriverBiDiElement, rootClosed As WebDriverBiDiElement)
    PrintSection "SD① value / sendString / clearValue"

    RunValueTest rootOpen, "open"
    RunValueTest rootClosed, "closed"

    br.jsEval "updateStatus('s-sce01','SD① 完了 " & EOk() & " | value / sendString / clearValue（open+closed）', true)"
End Sub

Private Sub RunValueTest(root As WebDriverBiDiElement, modeLabel As String)
    Dim el As WebDriverBiDiElement: Set el = root.getElementByID("sInput")

    el.value = "Hello VBA"
    AssertEq "[" & modeLabel & "] value(Let→Get)", el.value, "Hello VBA"

    el.sendString "Real Key Input"
    AssertEq "[" & modeLabel & "] sendString後のvalue", el.value, "Real Key Input"

    el.clearValue
    AssertEq "[" & modeLabel & "] clearValue後のvalue", el.value, ""
End Sub

'==============================================================================
' SD② innerText / innerHTML
'==============================================================================
Private Sub Test02_InnerText_InnerHTML(br As WebDriverBiDiContext, rootOpen As WebDriverBiDiElement, rootClosed As WebDriverBiDiElement)
    PrintSection "SD② innerText / innerHTML"

    RunInnerTextHtmlTest rootOpen, "open"
    RunInnerTextHtmlTest rootClosed, "closed"

    br.jsEval "updateStatus('s-sce02','SD② 完了 " & EOk() & " | innerText / innerHTML（open+closed）', true)"
End Sub

Private Sub RunInnerTextHtmlTest(root As WebDriverBiDiElement, modeLabel As String)
    Dim txtEl As WebDriverBiDiElement: Set txtEl = root.getElementByID("sTextDiv")
    AssertEq "[" & modeLabel & "] innerText初期値", txtEl.innerText, "initial text"
    txtEl.innerText = "changed text"
    AssertEq "[" & modeLabel & "] innerText変更後", txtEl.innerText, "changed text"

    Dim htmlEl As WebDriverBiDiElement: Set htmlEl = root.getElementByID("sHtmlDiv")
    AssertContains "[" & modeLabel & "] innerHTML初期値", htmlEl.innerHTML, "bold"
    htmlEl.innerHTML = "<i>italic</i>"
    AssertContains "[" & modeLabel & "] innerHTML変更後", htmlEl.innerHTML, "italic"
End Sub

'==============================================================================
' SD③ checked（チェックボックス）
'==============================================================================
Private Sub Test03_Checked(br As WebDriverBiDiContext, rootOpen As WebDriverBiDiElement, rootClosed As WebDriverBiDiElement)
    PrintSection "SD③ checked"

    RunCheckedTest rootOpen, "open"
    RunCheckedTest rootClosed, "closed"

    br.jsEval "updateStatus('s-sce03','SD③ 完了 " & EOk() & " | checked（open+closed）', true)"
End Sub

Private Sub RunCheckedTest(root As WebDriverBiDiElement, modeLabel As String)
    Dim cb As WebDriverBiDiElement: Set cb = root.getElementByID("sCheckbox")

    cb.checked = True
    AssertTrue "[" & modeLabel & "] checked=True設定後", cb.checked

    cb.checked = False
    AssertFalse "[" & modeLabel & "] checked=False設定後", cb.checked
End Sub

'==============================================================================
' SD④ SelectOption / getSelection（セレクトボックス）
'==============================================================================
Private Sub Test04_Selected_SetSelection(br As WebDriverBiDiContext, rootOpen As WebDriverBiDiElement, rootClosed As WebDriverBiDiElement)
    PrintSection "SD④ SelectOption / getSelection"

    RunSelectedTest rootOpen, "open"
    RunSelectedTest rootClosed, "closed"

    br.jsEval "updateStatus('s-sce04','SD④ 完了 " & EOk() & " | SelectOption / getSelection（open+closed）', true)"
End Sub

Private Sub RunSelectedTest(root As WebDriverBiDiElement, modeLabel As String)
    Dim sel As WebDriverBiDiElement: Set sel = root.getElementByID("sSelect")

    '`SelectOption`(引数名なし＝Value)で、value属性で指定して選択する（旧`setSelection`相当）
    sel.SelectOption "opt2"
    AssertEq "[" & modeLabel & "] SelectOption(Value)後のvalue", sel.value, "opt2"

    '`SelectOption Index:=`で、0始まりの番号で選択する（旧`selected`Let相当）
    sel.SelectOption Index:=0
    AssertEq "[" & modeLabel & "] SelectOption(Index:=0)後のvalue", sel.value, "opt1"

    '`getSelection(seLabel)`で、選択中の表示文字を取得する（旧`selected`Get相当）
    AssertEq "[" & modeLabel & "] getSelection(seLabel)", sel.getSelection(seLabel), "Option 1"

    '`SelectOption`は、Value / Label / Index のどれか1つで選択する → `getSelection`で同じ基準を確認
    sel.SelectOption Value:="opt3"
    AssertEq "[" & modeLabel & "] SelectOption(Value)後のgetSelection(seValue)", sel.getSelection(seValue), "opt3"
    AssertEq "[" & modeLabel & "] SelectOption(Value)後のgetSelection(seLabel)", sel.getSelection(seLabel), "Option 3"
    AssertEq "[" & modeLabel & "] SelectOption(Value)後のgetSelection(seIndex)", sel.getSelection(seIndex), "2"

    sel.SelectOption Label:="Option 1"
    AssertEq "[" & modeLabel & "] SelectOption(Label)後のgetSelection(seValue)", sel.getSelection(seValue), "opt1"

    sel.SelectOption Index:=1
    AssertEq "[" & modeLabel & "] SelectOption(Index)後のgetSelection(seLabel)", sel.getSelection(seLabel), "Option 2"

    '名前付き引数なしの場合は、Value扱い
    sel.SelectOption "opt3"
    AssertEq "[" & modeLabel & "] SelectOption(引数名なし＝Value)後のgetSelection(seIndex)", sel.getSelection(seIndex), "2"
End Sub

'==============================================================================
' SD⑤ click / SimpleClick / fireEvent
'==============================================================================
Private Sub Test05_Click_SimpleClick_FireEvent(br As WebDriverBiDiContext, rootOpen As WebDriverBiDiElement, rootClosed As WebDriverBiDiElement)
    PrintSection "SD⑤ click / SimpleClick / fireEvent"

    RunClickTest rootOpen, "open"
    RunClickTest rootClosed, "closed"

    br.jsEval "updateStatus('s-sce05','SD⑤ 完了 " & EOk() & " | click / SimpleClick / fireEvent（open+closed）', true)"
End Sub

Private Sub RunClickTest(root As WebDriverBiDiElement, modeLabel As String)
    Dim btn As WebDriverBiDiElement: Set btn = root.getElementByID("sClickBtn")

    AssertEq "[" & modeLabel & "] 初期クリック回数", btn.PageAttribute("data-clickcount"), "0"

    btn.click
    AssertEq "[" & modeLabel & "] click後のクリック回数", btn.PageAttribute("data-clickcount"), "1"

    btn.SimpleClick
    AssertEq "[" & modeLabel & "] SimpleClick後のクリック回数", btn.PageAttribute("data-clickcount"), "2"

    btn.fireEvent "customtestevent"
    AssertEq "[" & modeLabel & "] fireEvent後のcustomfired", btn.PageAttribute("data-customfired"), "true"
End Sub

'==============================================================================
' SD⑥ sendClick / sendKey
'==============================================================================
Private Sub Test06_SendClick_SendKey(br As WebDriverBiDiContext, rootOpen As WebDriverBiDiElement, rootClosed As WebDriverBiDiElement)
    PrintSection "SD⑥ sendClick / sendKey"

    RunSendClickKeyTest rootOpen, "open"
    RunSendClickKeyTest rootClosed, "closed"

    br.jsEval "updateStatus('s-sce06','SD⑥ 完了 " & EOk() & " | sendClick / sendKey（open+closed）', true)"
End Sub

Private Sub RunSendClickKeyTest(root As WebDriverBiDiElement, modeLabel As String)
    Dim scBtn As WebDriverBiDiElement: Set scBtn = root.getElementByID("sSendClickBtn")
    AssertEq "[" & modeLabel & "] sendClick前のクリック回数", scBtn.PageAttribute("data-clickcount"), "0"
    scBtn.sendClick
    AssertEq "[" & modeLabel & "] sendClick後のクリック回数", scBtn.PageAttribute("data-clickcount"), "1"

    Dim ki As WebDriverBiDiElement: Set ki = root.getElementByID("sKeyInput")
    ki.sendKey keyEnter
    AssertEq "[" & modeLabel & "] sendKey(keyEnter)後のkeyCode", ki.PageAttribute("data-lastkeycode"), "13"

    ki.sendKey keyBackspace
    AssertEq "[" & modeLabel & "] sendKey(keyBackspace)後のkeyCode", ki.PageAttribute("data-lastkeycode"), "8"
End Sub

'==============================================================================
' SD⑦ getAttribute / setAttribute
'==============================================================================
Private Sub Test07_GetAttribute_SetAttribute(br As WebDriverBiDiContext, rootOpen As WebDriverBiDiElement, rootClosed As WebDriverBiDiElement)
    PrintSection "SD⑦ getAttribute / setAttribute"

    RunAttributeTest rootOpen, "open"
    RunAttributeTest rootClosed, "closed"

    br.jsEval "updateStatus('s-sce07','SD⑦ 完了 " & EOk() & " | getAttribute / setAttribute（open+closed）', true)"
End Sub

Private Sub RunAttributeTest(root As WebDriverBiDiElement, modeLabel As String)
    Dim el As WebDriverBiDiElement: Set el = root.getElementByID("sAttrTarget")

    AssertEq "[" & modeLabel & "] getAttribute初期値", el.PageAttribute("data-foo"), "bar"

    el.PageAttribute("data-foo") = "baz"
    AssertEq "[" & modeLabel & "] setAttribute後のgetAttribute", el.PageAttribute("data-foo"), "baz"
End Sub

'==============================================================================
' SD⑧ focus / selectText
'==============================================================================
Private Sub Test08_Focus_SelectText(br As WebDriverBiDiContext, rootOpen As WebDriverBiDiElement, rootClosed As WebDriverBiDiElement)
    PrintSection "SD⑧ focus / selectText"

    RunFocusSelectTextTest rootOpen, "open"
    RunFocusSelectTextTest rootClosed, "closed"

    br.jsEval "updateStatus('s-sce08','SD⑧ 完了 " & EOk() & " | focus / selectText（open+closed）', true)"
End Sub

Private Sub RunFocusSelectTextTest(root As WebDriverBiDiElement, modeLabel As String)
    Dim fi As WebDriverBiDiElement: Set fi = root.getElementByID("sFocusInput")
    fi.focus

    '`document.activeElement`はShadow-Root内までは追えない（hostが返る）ため、
    'Shadow-Root自身の`activeElement`（`this`＝Shadow-Root）で確認する
    Dim activeId As Variant
    activeId = root.jsEval("function(){ return this.activeElement ? this.activeElement.id : '' }", StopApiError:=False)
    AssertEq "[" & modeLabel & "] focus後のShadowRoot.activeElement.id", CStr(activeId), "sFocusInput"

    Dim st As WebDriverBiDiElement: Set st = root.getElementByID("sSelectTextTarget")
    st.selectText
    Dim selectedText As Variant
    selectedText = root.jsEval("function(){ return window.getSelection().toString() }", StopApiError:=False)
    AssertEq "[" & modeLabel & "] selectText後の選択文字列", CStr(selectedText), "Select this whole text"
End Sub

'==============================================================================
' SD⑨ submit
'==============================================================================
Private Sub Test09_Submit(br As WebDriverBiDiContext, rootOpen As WebDriverBiDiElement, rootClosed As WebDriverBiDiElement)
    PrintSection "SD⑨ submit"

    RunSubmitTest rootOpen, "open"
    RunSubmitTest rootClosed, "closed"

    br.jsEval "updateStatus('s-sce09','SD⑨ 完了 " & EOk() & " | submit（open+closed）', true)"
End Sub

Private Sub RunSubmitTest(root As WebDriverBiDiElement, modeLabel As String)
    '`submit`は`this.form.submit()`を呼ぶため、通常はページ遷移が発生する。
    'テストページを壊さず検証するため、HTML側で`<form>`インスタンスの`submit`メソッドを
    'JSでオーバーライドし、呼び出しがあったことだけを記録するようにしている（TOP層版と同じ仕掛け）。
    Dim el As WebDriverBiDiElement: Set el = root.getElementByID("sSubmitInput")
    el.submit

    Dim frm As WebDriverBiDiElement: Set frm = root.getElementByID("sForm")
    AssertEq "[" & modeLabel & "] submit呼び出し後のdata-submitted", frm.PageAttribute("data-submitted"), "true"
End Sub

'==============================================================================
' SD⑩ DOM階層: getParent / getNextSibling / getPrevSibling / getFirstChild
'==============================================================================
Private Sub Test10_Traversal_Parent_Siblings_FirstChild(br As WebDriverBiDiContext, rootOpen As WebDriverBiDiElement, rootClosed As WebDriverBiDiElement)
    PrintSection "SD⑩ getParent / getNextSibling / getPrevSibling / getFirstChild"

    RunTraversalTest rootOpen, "open"
    RunTraversalTest rootClosed, "closed"

    br.jsEval "updateStatus('s-sce10','SD⑩ 完了 " & EOk() & " | getParent / getNextSibling / getPrevSibling / getFirstChild（open+closed）', true)"
End Sub

Private Sub RunTraversalTest(root As WebDriverBiDiElement, modeLabel As String)
    Dim parentEl As WebDriverBiDiElement: Set parentEl = root.getElementByID("sTraversalParent")
    Dim child1 As WebDriverBiDiElement: Set child1 = parentEl.getFirstChild
    AssertEq "[" & modeLabel & "] getFirstChildのid", child1.PageAttribute("id"), "sChild1"

    Dim child2 As WebDriverBiDiElement: Set child2 = child1.getNextSibling
    AssertEq "[" & modeLabel & "] getNextSiblingのid", child2.PageAttribute("id"), "sChild2"

    Dim child3 As WebDriverBiDiElement: Set child3 = root.getElementByID("sChild3")
    Dim backToChild2 As WebDriverBiDiElement: Set backToChild2 = child3.getPrevSibling
    AssertEq "[" & modeLabel & "] getPrevSiblingのid", backToChild2.PageAttribute("id"), "sChild2"

    Dim parentBack As WebDriverBiDiElement: Set parentBack = child2.getParent
    AssertEq "[" & modeLabel & "] getParentのid", parentBack.PageAttribute("id"), "sTraversalParent"
End Sub

'==============================================================================
' SD⑪ getChildren / getElementsByQuery（要素スコープ、複数取得）
' ※XPath版（getElementsByXPath）は、SD⑱でまとめて確認
'==============================================================================
Private Sub Test11_GetChildren_ElementsByQuery(br As WebDriverBiDiContext, rootOpen As WebDriverBiDiElement, rootClosed As WebDriverBiDiElement)
    PrintSection "SD⑪ getChildren / getElementsByQuery"

    RunCollectionTest rootOpen, "open"
    RunCollectionTest rootClosed, "closed"

    br.jsEval "updateStatus('s-sce11','SD⑪ 完了 " & EOk() & " | getChildren / getElementsByQuery（open+closed）', true)"
End Sub

Private Sub RunCollectionTest(root As WebDriverBiDiElement, modeLabel As String)
    Dim ul As WebDriverBiDiElement: Set ul = root.getElementByID("sCollectionList")

    Dim children As Collection: Set children = ul.getChildren
    AssertEq "[" & modeLabel & "] getChildrenの件数", CStr(children.Count), "5"

    Dim byQuery As Collection: Set byQuery = ul.getElementsByQuery(".list-item")
    AssertEq "[" & modeLabel & "] getElementsByQueryの件数", CStr(byQuery.Count), "5"
    AssertEq "[" & modeLabel & "] getElementsByQuery[1]のdata-n", byQuery(1).PageAttribute("data-n"), "1"

    'Shadow-Root自身からも、複数取得できること
    Dim byQueryFromRoot As Collection: Set byQueryFromRoot = root.getElementsByQuery("#sCollectionList > li")
    AssertEq "[" & modeLabel & "] Shadow-Root起点のgetElementsByQueryの件数", CStr(byQueryFromRoot.Count), "5"
End Sub

'==============================================================================
' SD⑫ getElementByID / getElementByQuery（要素スコープ、単一取得）
' ※ShadowDOM圏内ではdocument.evaluateが機能しないため、getElementByXPathは対象外
'==============================================================================
Private Sub Test12_ElementByID_Query_Scoped(br As WebDriverBiDiContext, rootOpen As WebDriverBiDiElement, rootClosed As WebDriverBiDiElement)
    PrintSection "SD⑫ getElementByID / getElementByQuery（スコープ検索）"

    RunScopedSearchTest rootOpen, "open"
    RunScopedSearchTest rootClosed, "closed"

    br.jsEval "updateStatus('s-sce12','SD⑫ 完了 " & EOk() & " | getElementByID / getElementByQuery（スコープ・open+closed）', true)"
End Sub

Private Sub RunScopedSearchTest(root As WebDriverBiDiElement, modeLabel As String)
    Dim ul As WebDriverBiDiElement: Set ul = root.getElementByID("sCollectionList")

    Dim byId As WebDriverBiDiElement: Set byId = ul.getElementByID("sCollectionItem3")
    AssertEq "[" & modeLabel & "] getElementByID(スコープ)の内容", byId.innerText, "C"

    Dim byQuery As WebDriverBiDiElement: Set byQuery = ul.getElementByQuery("[data-n='2']")
    AssertEq "[" & modeLabel & "] getElementByQuery(スコープ)の内容", byQuery.innerText, "B"
End Sub

'==============================================================================
' SD⑬ isExist / ifExist / onExist / onExistNot
'==============================================================================
Private Sub Test13_IsExist_IfExist_OnExist_OnExistNot(br As WebDriverBiDiContext, rootOpen As WebDriverBiDiElement, rootClosed As WebDriverBiDiElement)
    PrintSection "SD⑬ isExist / ifExist / onExist / onExistNot"

    RunExistenceTest rootOpen, "open"
    RunExistenceTest rootClosed, "closed"

    br.jsEval "updateStatus('s-sce13','SD⑬ 完了 " & EOk() & " | isExist / ifExist / onExist / onExistNot（open+closed）', true)"
End Sub

Private Sub RunExistenceTest(root As WebDriverBiDiElement, modeLabel As String)
    '1. 追加前は存在しないこと
    Dim dyn As WebDriverBiDiElement: Set dyn = root.getElementByID("sDynamicElement")
    AssertFalse "[" & modeLabel & "] 追加前のisExist", dyn.isExist

    '2. ifExistチェーンは、存在しない要素へのメソッド呼び出しをエラーなく無視すること
    Dim errBefore As Long
    On Error Resume Next
    Err.Clear
    dyn.ifExist.focus
    errBefore = Err.Number
    On Error GoTo 0
    AssertTrue "[" & modeLabel & "] ifExistチェーン（未存在）でエラーが起きないこと", (errBefore = 0)

    '3. 追加ボタンを押す（HTML側で1秒後に要素を追加）→ onExistでポーリング検知できること
    root.getElementByID("sBtnAddDynamic").click
    Dim dyn2 As WebDriverBiDiElement: Set dyn2 = root.getElementByID("sDynamicElement")
    Set dyn2 = dyn2.onExist(timeOutInSeconds:=5)
    AssertTrue "[" & modeLabel & "] 追加後のonExist成功", Not (dyn2 Is Nothing)
    If Not (dyn2 Is Nothing) Then AssertTrue "[" & modeLabel & "] onExist後のisExist", dyn2.isExist

    '4. 削除ボタンを押す（HTML側で1秒後に要素を削除）→ onExistNotで消滅検知できること
    root.getElementByID("sBtnRemoveDynamic").click
    AssertTrue "[" & modeLabel & "] 削除後のonExistNot成功", dyn2.onExistNot(timeOutInSeconds:=5)

    '5. 存在し得ないID指定時、onExist(raiseTimeoutError:=False)がタイムアウトでNothingを返すこと
    Dim ghost As WebDriverBiDiElement
    Set ghost = root.getElementByID("doesNotExist12345").onExist(timeOutInSeconds:=1, raiseTimeoutError:=False)
    AssertTrue "[" & modeLabel & "] 存在しない要素のonExistタイムアウトでNothingが返ること", (ghost Is Nothing)
End Sub

'==============================================================================
' SD⑭ SetFileInputFiles
'==============================================================================
Private Sub Test14_SetFileInputFiles(br As WebDriverBiDiContext, rootOpen As WebDriverBiDiElement, rootClosed As WebDriverBiDiElement)
    PrintSection "SD⑭ SetFileInputFiles"

    RunFileInputTest rootOpen, "open"
    RunFileInputTest rootClosed, "closed"

    br.jsEval "updateStatus('s-sce14','SD⑭ 完了 " & EOk() & " | SetFileInputFiles（open+closed）', true)"
End Sub

Private Sub RunFileInputTest(root As WebDriverBiDiElement, modeLabel As String)
    Dim dummyFile As String
    dummyFile = WorkspacePath & "\ForDevelopers\OperationCheck\CDP\TestHtml\Test_CDPElement\CDPElementTest.html"

    Dim files As New Collection
    files.Add dummyFile

    Dim fileInput As WebDriverBiDiElement: Set fileInput = root.getElementByID("sFileInput")
    fileInput.SetFileInputFiles files

    Dim FileName As Variant
    FileName = fileInput.jsEval("function(){ return this.files.length > 0 ? this.files[0].name : '' }")
    AssertEq "[" & modeLabel & "] SetFileInputFiles後のfiles[0].name", CStr(FileName), "CDPElementTest.html"
End Sub

'==============================================================================
' SD⑮ 診断プロパティ（UseSearchJS / varResult / CurrentElementId / ExposeDevTools）
'     と実行オプション（SetOptionStopException / SetOptionRunAsyncBiDi / SetOptionUserGesture）
'==============================================================================
Private Sub Test15_Diagnostics_And_Options(br As WebDriverBiDiContext, rootOpen As WebDriverBiDiElement, rootClosed As WebDriverBiDiElement)
    PrintSection "SD⑮ 診断プロパティ / 実行オプション"

    RunDiagnosticsTest rootOpen, "open"
    RunDiagnosticsTest rootClosed, "closed"

    br.jsEval "updateStatus('s-sce15','SD⑮ 完了 " & EOk() & " | 診断プロパティ / 実行オプション（open+closed）', true)"
End Sub

Private Sub RunDiagnosticsTest(root As WebDriverBiDiElement, modeLabel As String)
    Dim el As WebDriverBiDiElement: Set el = root.getElementByID("sInput")

    'TOP層版と異なり、Shadow-Root圏内のスコープ検索は`document.getElementById`ではなく
    '`querySelector` + `CSS.escape`で行われる（WebDriverBiDiElement.getElementByID内部の仕様）
    AssertContains "[" & modeLabel & "] UseSearchJSがquerySelectorベースであること", el.UseSearchJS, "querySelector"
    AssertTrue "[" & modeLabel & "] varResultがvbStringであること", (el.varResult = vbString)
    AssertNotEmpty "[" & modeLabel & "] CurrentElementIdが取得できていること", el.CurrentElementId

    el.ExposeDevTools "__vbaShadowTestExposed_" & modeLabel
    Dim exposedCheck As Variant
    exposedCheck = root.jsEval("function(){ return typeof window['__vbaShadowTestExposed_" & modeLabel & "'] !== 'undefined' ? 'yes' : 'no' }", StopApiError:=False)
    AssertEq "[" & modeLabel & "] ExposeDevTools後にwindowへ公開されていること", CStr(exposedCheck), "yes"

    'SetOptionRunAsyncBiDi: Trueにすると、jsEvalの戻り値が結果値ではなく非同期コマンドIDになる
    el.SetOptionRunAsyncBiDi = True
    Dim asyncResult As Variant
    asyncResult = el.jsEval("function(){ return 1 }")
    AssertTrue "[" & modeLabel & "] SetOptionRunAsyncBiDi=True時、戻り値が数値の非同期コマンドIDであること", (IsNumeric(asyncResult) And CLng(asyncResult) > 0)
    el.SetOptionRunAsyncBiDi = False

    'SetOptionStopException: Trueにすると、JS例外発生時にVBA側でErr.Raiseされる
    '※エラートラップ：`クラスモジュールで中断`では止まります。設定で変更願います
    el.SetOptionStopException = True
    Dim exNumber As Long
    On Error Resume Next
    Err.Clear
    el.jsEval "function(){ throw new Error('WebDriverBiDiElement-ShadowDOM-test'); }"
    exNumber = Err.Number
    On Error GoTo 0
    el.SetOptionStopException = False
    AssertTrue "[" & modeLabel & "] SetOptionStopException=True時、JS例外がVBAエラーになること", (exNumber <> 0)

    'SetOptionUserGesture: エラーなく設定・使用・解除できること
    Dim errUserGesture As Long
    On Error Resume Next
    Err.Clear
    el.SetOptionUserGesture = True
    el.jsEval "function(){ return 1 }"
    el.SetOptionUserGesture = False
    errUserGesture = Err.Number
    On Error GoTo 0
    AssertTrue "[" & modeLabel & "] SetOptionUserGestureの設定・解除でエラーが起きないこと", (errUserGesture = 0)
End Sub

'==============================================================================
' SD⑯ sendHover
'==============================================================================
Private Sub Test16_SendHover(br As WebDriverBiDiContext, rootOpen As WebDriverBiDiElement, rootClosed As WebDriverBiDiElement)
    PrintSection "SD⑯ sendHover"

    RunSendHoverTest rootOpen, "open"
    RunSendHoverTest rootClosed, "closed"

    br.jsEval "updateStatus('s-sce16','SD⑯ 完了 " & EOk() & " | sendHover（open+closed）', true)"
End Sub

Private Sub RunSendHoverTest(root As WebDriverBiDiElement, modeLabel As String)
    Dim hv As WebDriverBiDiElement: Set hv = root.getElementByID("sHoverTarget")
    AssertEq "[" & modeLabel & "] sendHover前のhovered状態", hv.PageAttribute("data-hovered"), "false"
    AssertEq "[" & modeLabel & "] sendHover前のhover回数", hv.PageAttribute("data-hovercount"), "0"

    hv.sendHover
    AssertEq "[" & modeLabel & "] sendHover後のhovered状態", hv.PageAttribute("data-hovered"), "true"
    AssertEq "[" & modeLabel & "] sendHover後のhover回数", hv.PageAttribute("data-hovercount"), "1"
End Sub

'==============================================================================
' SD⑰ ホバーで出現するボタン（sendHover → sendClick）
'==============================================================================
Private Sub Test17_HoverReveal_Click(br As WebDriverBiDiContext, rootOpen As WebDriverBiDiElement, rootClosed As WebDriverBiDiElement)
    PrintSection "SD⑰ ホバーで出現するボタン"

    RunHoverRevealTest rootOpen, "open"
    RunHoverRevealTest rootClosed, "closed"

    br.jsEval "updateStatus('s-sce17','SD⑰ 完了 " & EOk() & " | ホバーで出現するボタン（open+closed）', true)"
End Sub

Private Sub RunHoverRevealTest(root As WebDriverBiDiElement, modeLabel As String)
    Dim container As WebDriverBiDiElement: Set container = root.getElementByID("sHoverRevealContainer")
    Dim revealBtn As WebDriverBiDiElement: Set revealBtn = root.getElementByID("sHoverRevealBtn")

    AssertEq "[" & modeLabel & "] ホバー前のクリック回数", revealBtn.PageAttribute("data-clickcount"), "0"

    container.sendHover
    Dim waitResult As String: waitResult = WaitUntilClickable(revealBtn)
    AssertTrue "[" & modeLabel & "] ホバー後、ボタンがクリック可能になること(DOM安定待機)" & IIf(waitResult = "OK", "", " / " & waitResult), (waitResult = "OK")
    revealBtn.sendClick
    AssertEq "[" & modeLabel & "] ホバー→sendClick後のクリック回数", revealBtn.PageAttribute("data-clickcount"), "1"
End Sub


'==============================================================================
' SD⑱ XPath検索（getElementByXPath / getElementsByXPath）
' ・Shadow-Root起点：`./○○`(直下) / `.//○○`(配下の子孫) で検索できること
'   ※内部では、Shadow-Rootの最初の子ノードを起点に、先頭へ`.`を足して評価している
' ・先頭が`/`の場合は、先頭に`.`が自動付与され、相対検索になること
' ・Shadow-Root内の要素起点：通常の相対XPathで検索できること
' ・XPathで得た要素でも、onExist / onExistNot のポーリングが機能すること
'==============================================================================
Private Sub Test18_XPath(br As WebDriverBiDiContext, rootOpen As WebDriverBiDiElement, rootClosed As WebDriverBiDiElement)
    PrintSection "SD⑱ getElementByXPath / getElementsByXPath（Shadow-Root内）"

    RunXPathTest rootOpen, "open"
    RunXPathTest rootClosed, "closed"
End Sub

Private Sub RunXPathTest(root As WebDriverBiDiElement, modeLabel As String)
    '1. Shadow-Root起点（単一取得）
    AssertEq "[" & modeLabel & "] Shadow-Root起点 `./`(直下)", root.getElementByXPath("./span[@class='shadow-content']").innerText, "Shadow content (" & modeLabel & ")"
    AssertEq "[" & modeLabel & "] Shadow-Root起点 `.//`(子孫)", root.getElementByXPath(".//ul[@id='sCollectionList']/li[3]").innerText, "C"
    AssertEq "[" & modeLabel & "] Shadow-Root起点 `//`(`.`自動付与)", root.getElementByXPath("//li[@data-n='2']").innerText, "B"
    AssertEq "[" & modeLabel & "] Shadow-Root起点 `\`区切り補正", root.getElementByXPath(".\\div[@id='sTraversalParent']\div[1]").PageAttribute("id"), "sChild1"
    AssertFalse "[" & modeLabel & "] Shadow-Root起点 存在しないXPathはisExist=False", root.getElementByXPath(".//li[@data-n='99']").isExist

    '2. Shadow-Root起点（複数取得）
    Dim itemsFromRoot As Collection: Set itemsFromRoot = root.getElementsByXPath(".//li[@class='list-item']")
    AssertEq "[" & modeLabel & "] Shadow-Root起点 getElementsByXPathの件数", CStr(itemsFromRoot.Count), "5"
    AssertEq "[" & modeLabel & "] Shadow-Root起点 getElementsByXPath[5]のdata-n", itemsFromRoot(5).PageAttribute("data-n"), "5"

    '3. Shadow-Root内の要素起点
    Dim ul As WebDriverBiDiElement: Set ul = root.getElementByXPath(".//ul[@id='sCollectionList']")
    AssertEq "[" & modeLabel & "] 要素起点 getElementByXPath", ul.getElementByXPath("./li[@data-n='4']").innerText, "D"
    AssertEq "[" & modeLabel & "] 要素起点 getElementsByXPathの件数", CStr(ul.getElementsByXPath("./li").Count), "5"

    '4. XPathで得た要素でのポーリング（親情報＋引数付きの再検索）
    root.getElementByID("sBtnAddDynamic").click
    Dim dyn As WebDriverBiDiElement: Set dyn = root.getElementByXPath(".//*[@id='sDynamicElement']")
    Set dyn = dyn.onExist(timeOutInSeconds:=5, raiseTimeoutError:=False)
    AssertTrue "[" & modeLabel & "] XPath検索でのonExist成功", Not (dyn Is Nothing)
    If Not (dyn Is Nothing) Then
        root.getElementByID("sBtnRemoveDynamic").click
        AssertTrue "[" & modeLabel & "] XPath検索でのonExistNot成功", dyn.onExistNot(timeOutInSeconds:=5)
    End If
End Sub

'==============================================================================
' ヘルパー
'==============================================================================
Private Sub RecordFail(Name As String)
    failCount = failCount + 1
    failNames = failNames & vbLf & "  - " & Name
End Sub

'==============================================================================
' DOMが落ち着いた(要素がクリック可能になった)かの待機
'  ・実行中のアニメーション/トランジションがない
'  ・visibility:visible かつ opacity:1
'  ・要素の中心座標の最前面が、その要素自身(Shadow DOM内は、そのShadow-root側で判定)
'  上記を満たした時点で即 "OK" を返す。上限時間内に満たさない場合は、失敗時の状態(診断情報)を返す(固定秒数の待機ではない)
'  診断情報：ページの表示/フォーカス状態、親要素の:hover状態、ボタンのスタイル、各中心座標の最前面要素 等
'  【メモ】失敗時の診断で visibilityState=hidden かつ runningAnimations>0 のまま opacity=0 の場合は、ホバーは届いているが、
'          ブラウザの画面が他のウィンドウの裏に隠れているか、最小化されていて、アニメーションの描画が止まっている状態
'          (環境要因・テスト対象の不具合ではない)
'          → 裏に隠れている場合：起動時の追加引数に `--disable-backgrounding-occluded-windows` を付ける(これだけで直る)
'          → 最小化の場合      ：起動引数では直らない。CDPの `Emulation.setFocusEmulationEnabled`(enabled=True) を実行する
'                                ただし、0.2秒のアニメーションの完了に1～2秒かかることがあるため、待機の上限は3秒以上にする
'          ※`--disable-renderer-backgrounding` は、どちらの場合も効果なし
'            (2026/12/27 Edge Canary 162・CDP経由で計測した合格数。待機の上限は1.5秒、setFocusEmulationEnabledのみ5秒)
'              裏に隠れた状態：引数なし 0/15、occluded-windowsのみ 15/15、renderer-backgroundingのみ 0/15、両方 15/15
'              最小化        ：引数なし 0/15、上記の引数はいずれも 0/15、setFocusEmulationEnabled 30/30
'==============================================================================
Private Function WaitUntilClickable(el As WebDriverBiDiElement, Optional timeoutMs As Long = 5000) As String
    Dim waitJS As String
    waitJS = "function(){" & _
             "  const el = this, root = el.getRootNode(), parent = el.parentElement, deadline = performance.now() + " & timeoutMs & ";" & _
             "  const desc = n => !n ? 'null' : (n.tagName || n.nodeName) + (n.id ? '#' + n.id : '') + (n.className && typeof n.className === 'string' ? '.' + n.className.trim().replace(/\s+/g, '.') : '');" & _
             "  const center = n => { const r = n.getBoundingClientRect(); return [r.left + r.width / 2, r.top + r.height / 2]; };" & _
             "  const hitAt = n => { const c = center(n); return root.elementFromPoint(c[0], c[1]); };" & _
             "  const running = () => el.getAnimations().filter(a => a.playState === 'running').length;" & _
             "  const diag = () => { const s = getComputedStyle(el), r = el.getBoundingClientRect(); return [" & _
             "    'visibilityState=' + document.visibilityState, 'hasFocus=' + document.hasFocus()," & _
             "    'viewport=' + window.innerWidth + 'x' + window.innerHeight," & _
             "    'parentHover=' + (parent ? parent.matches(':hover') : 'n/a'), 'parentClass=' + (parent ? parent.className : 'n/a')," & _
             "    'btnVisibility=' + s.visibility, 'btnOpacity=' + s.opacity, 'runningAnimations=' + running()," & _
             "    'btnRect=' + [r.left, r.top, r.width, r.height].map(Math.round).join(',')," & _
             "    'hitAtBtn=' + desc(hitAt(el)), 'hitAtParent=' + (parent ? desc(hitAt(parent)) : 'n/a')" & _
             "  ].join(' | '); };" & _
             "  return new Promise(resolve => {" & _
             "    const check = () => {" & _
             "      const s = getComputedStyle(el), hit = hitAt(el);" & _
             "      const ok = running() === 0 && s.visibility === 'visible' && Number(s.opacity) >= 1 && !!hit && (hit === el || el.contains(hit));" & _
             "      if (ok) { resolve('OK'); } else if (performance.now() > deadline) { resolve(diag()); } else { setTimeout(check, 16); }" & _
             "    };" & _
             "    check();" & _
             "  });" & _
             "}"

    WaitUntilClickable = CStr(el.jsEval(waitJS, IFEXCEPTION:="exception while waiting", awaitPromise:=True))
End Function

Private Sub AssertEq(Name As String, actual As Variant, expected As Variant)
    If CStr(actual) = CStr(expected) Then
        passCount = passCount + 1
        Debug.Print "  " & EOk() & " PASS | " & Name & " → """ & CStr(actual) & """"
    Else
        RecordFail Name & " 期待:""" & CStr(expected) & """ 実際:""" & CStr(actual) & """"
        Debug.Print "  FAIL | " & Name & " 期待:""" & CStr(expected) & """ 実際:""" & CStr(actual) & """"
    End If
End Sub

Private Sub AssertNotEmpty(Name As String, actual As String)
    If Len(actual) > 0 Then
        passCount = passCount + 1
        Debug.Print "  " & EOk() & " PASS | " & Name & " → NOT EMPTY"
    Else
        RecordFail Name
        Debug.Print "  FAIL | " & Name & " が空です"
    End If
End Sub

Private Sub AssertContains(Name As String, actual As String, substring As String)
    If InStr(actual, substring) > 0 Then
        passCount = passCount + 1
        Debug.Print "  " & EOk() & " PASS | " & Name & " → """ & substring & """ を含む"
    Else
        RecordFail Name
        Debug.Print "  FAIL | " & Name & " に """ & substring & """ が含まれません。実際:""" & actual & """"
    End If
End Sub

Private Sub AssertTrue(Name As String, actual As Boolean)
    If actual Then
        passCount = passCount + 1
        Debug.Print "  " & EOk() & " PASS | " & Name & " → True"
    Else
        RecordFail Name
        Debug.Print "  FAIL | " & Name & " が True になりませんでした"
    End If
End Sub

Private Sub AssertFalse(Name As String, actual As Boolean)
    If Not actual Then
        passCount = passCount + 1
        Debug.Print "  " & EOk() & " PASS | " & Name & " → False"
    Else
        RecordFail Name
        Debug.Print "  FAIL | " & Name & " が False になりませんでした"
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
