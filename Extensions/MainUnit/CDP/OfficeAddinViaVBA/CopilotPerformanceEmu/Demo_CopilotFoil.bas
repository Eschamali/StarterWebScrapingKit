Attribute VB_Name = "Demo_CopilotFoil"
'***************************************************************************************************
'               Copilot が編集したセルに出る「虹色の枠」を、好きな範囲に付ける Demo です
'
'   Copilot がブックを編集すると、変えたセルの外周に、緑・青・紫と色が変わる枠が出ます。
'   この枠は、Office.js(beta 版)の Worksheet.gridFoils で付けられます。Copilot と同じ設定
'   (borderColor: "copilotBorder" など)を渡すと、Copilot が付けたものと同じ見た目になります。
'   付け外しは、コードエディターのページの Office.js を CDP で呼んで行います。
'   「Copilotの枠の画面を開く」で、コードエディターの上に、ボタンで付け外しできる画面をかぶせることもできます。
'
'       ・Desktop 版は、OpenDesktopExcelDebugPort でデバッグポートを開けた状態で、コードエディターを開いておいてください
'         (この bas の DebugModeCodeEditorInit で開けられます)
'       ・Web 版は、Edge の「edge://inspect/#remote-debugging」でリモートデバッグを許可し、コードエディターを開いておいてください
'       ・対象は、コードエディターを開いているブック(CDP でつないだブック)です。このマクロのブックではありません
'       ・gridFoils は、ドキュメントにも型定義にも載っていない beta の API です(2026/12/09 時点)
'       ・動きを確かめたのは Desktop 版だけです(2026/12/09 時点、16.0.20802)
'***************************************************************************************************
Option Explicit



'***************************************************************************************************
'                                   ■■■ 共通設定用 ■■■
'***************************************************************************************************
'共通設定

'Desktop版用設定
Private Const AddinWebView2Path         As String = "\Microsoft\Office\16.0\Wef\webview2\2\1"
Private Const OpenDesktopExcelDebugPort As Long = 9222  '`0`にすると、`DevToolsActivePort`ファイル接続モードとして機能します



'***************************************************************************************************
'                                   ■■■ 枠の見た目 ■■■
'***************************************************************************************************
'Copilot が付ける枠と同じ設定です。色の値(#107C41 や red など)を入れても見た目は変わらず、薄い青の塗りと黒い枠になります
Private Const FoilBorderColor   As String = "copilotBorder"         '枠の色
Private Const FoilGradientColor As String = "copilotGradient"       '枠のグラデーション
Private Const FoilTintColor     As String = "copilotTint"           '中の塗り



'***************************************************************************************************
'                 ■■■ 長いJavaScriptコードを見やすくするためのヘルパー変数 ■■■
'***************************************************************************************************
Private JSList()        As String
Private CurrentIndex    As Long
Private SetSplit        As String



'***************************************************************************************************
'                                   ■■■ 接続儀式 ■■■
'***************************************************************************************************
'* 機能　　：環境変数を適用させた状態のコードエディターを起動させます
'---------------------------------------------------------------------------------------------------
'* 注意事項：・現状、初回起動時はこれを2回、叩かないとうまくいかないようです
'            ・Desktop版Excelの場合のみ最初にこの儀式が必要です
'***************************************************************************************************
Private Sub DebugModeCodeEditorInit()
    '1. Portを開ける環境変数を適用
    Dim WebView2Debug As CDPCoreViaWebSocket: Set WebView2Debug = New CDPCoreViaWebSocket
    WebView2Debug.EnsureWebView2DebugPort = OpenDesktopExcelDebugPort

    '2. WebView2をクリーン処理させるパスを指定する
    Dim DropWebView2 As WebView2Host: Set DropWebView2 = New WebView2Host
    BrowserCapabilities.Set_UserDataDirName = Environ("LOCALAPPDATA") & AddinWebView2Path
    DropWebView2.Init BrowserCapabilities, 0

    '3. プロセスを落とす
    DropWebView2.cleanUpSessions
    Set BrowserCapabilities = Nothing

    '4. コードエディタを、遅延起動
    CommandBars.ExecuteMso "CreateInEditor"
End Sub

'***************************************************************************************************
'* 機能　　：起動済み「コードエディタ」に接続します
'---------------------------------------------------------------------------------------------------
'* 引数　　：UseWeb         True:Web版Excelに接続　False(省略時):Desktop版Excelに接続
'---------------------------------------------------------------------------------------------------
'* 注意事項：・WebExcelの場合は、普段使いのブラウザとして常に接続します
'            ・Desktop版Excelの場合は、`OpenDesktopExcelDebugPort`に応じて分岐します
'***************************************************************************************************
Private Function ConnectCodeEditor(Optional UseWeb As Boolean) As CDPContext
    '1. 探す目印となるUserNameを指定
    '※ローカルブラウザ依存の「DevToolsActivePort」探索の都合により「BrowserCapabilities」を使用します
    If UseWeb Then
        'Web版の場合、普段使いとして、「User Data」とする
        '※`UserDataDir`ポリシーがある場合は、今はここでは自動対応できません
        BrowserCapabilities.Set_UserDataDirName = "User Data"
    Else
        'DesktopExcelの場合は、内部で使ってる「UserDataDir」の絶対パスを指定
        '※お使いの環境によっては違う場合があるためその場合は、上部の定数にて、調整が必要です
        BrowserCapabilities.Set_UserDataDirName = Environ("LOCALAPPDATA") & AddinWebView2Path & "\EBWebView"
    End If

    '2. 指定のユーザ名のWebSocketForDevToolsActivePortへ接続
    Dim UserName As String: UserName = BrowserCapabilities.Set_UserDataDirName
    Dim WebSocketCDP As CDPCoreViaWebSocket: Set WebSocketCDP = New CDPCoreViaWebSocket
    If UseWeb Or OpenDesktopExcelDebugPort = 0 Then
        WebSocketCDP.AutoConnectDevToolsActivePort BrowserCapabilities
    Else
        WebSocketCDP.AutoConnectBrowserCDP UserName, OpenDesktopExcelDebugPort
    End If

    '3. WebSocketモードとして設定
    ReattachOptions.Set_WebSocketMode(WebSocketCDP) = UserName

    '4. 再接続情報を`reattach`メソッドに渡す
    Dim WebSocketChromium As CDPBrowser: Set WebSocketChromium = New CDPBrowser
    WebSocketChromium.reattach ReattachOptions

    '5. モードに応じて、`Office.js`がある場所を特定させる
    '※複数ある場合は、最初に見つかったタブを返します。そのため、なるべく1つしかない状態にしてください
    If UseWeb Then
        'Web版は、`index.html#/edit`が、コードエディタです
        Set ConnectCodeEditor = WebSocketChromium.getTab(Url:="index.html#/edit", SearchTypeID:=kFrame)
    Else
        'Desktop版は、`$$$$16#/edit`が、コードエディタです
        Set ConnectCodeEditor = WebSocketChromium.getTab(Url:="$$$$16#/edit")
    End If
End Function



'***************************************************************************************************
'                                   ■■■ 実行用 ■■■
'***************************************************************************************************
'* 機能　　：コードエディターを開いているブックの選択範囲に、Copilot と同じ虹色の枠を付けます
'---------------------------------------------------------------------------------------------------
'* 注意事項：・セルの値や書式は変えません
'            ・枠は、「Copilotの枠をすべて消す」を実行するまで残ります(ブックを閉じると消えます)
'***************************************************************************************************
Sub 選択範囲にCopilotの枠を付ける()
    ShowResult AddCopilotFoil(), "Copilot の枠を付ける"
End Sub

'***************************************************************************************************
'* 機能　　：選択範囲に、Copilot と同じ虹色の枠を 3 秒だけ付けて、自動で消します
'***************************************************************************************************
Sub 選択範囲にCopilotの枠を3秒だけ付ける()
    ShowResult AddCopilotFoil(DurationSec:=3), "Copilot の枠を 3 秒だけ付ける"
End Sub

'***************************************************************************************************
'* 機能　　：この Demo(コードエディター)で付けた枠を、すべてのシートから消します
'---------------------------------------------------------------------------------------------------
'* 注意事項：Copilot が付けた枠は消えません(枠は、付けたアドインごとに分かれているため)
'***************************************************************************************************
Sub Copilotの枠をすべて消す()
    ShowResult RemoveAllCopilotFoils(), "Copilot の枠を消す"
End Sub

'***************************************************************************************************
'* 機能　　：コードエディターの上に、枠を付け外しする画面をかぶせます
'---------------------------------------------------------------------------------------------------
'* 詳細説明：画面では、範囲の入力・枠を付ける・3 秒だけ付ける・付けた枠をすべて消す ができます。
'            選んでいる範囲も表示します(Excel で選択を変えると、表示も変わります)
'* 注意事項：・画面はコードエディターのページの中で動くので、このマクロが終わって CDP を切断したあとも使えます
'            ・コードエディターの画面に戻すときは、画面の × か「Copilotの枠の画面を閉じる」を使ってください
'***************************************************************************************************
Sub Copilotの枠の画面を開く()
    Const AppTitle As String = "Copilot の枠の画面"

    '1. コードエディターに接続
    Dim CodeEditor As CDPContext: Set CodeEditor = ConnectCodeEditor(UseWeb:=False)     'Web版Excelで試す場合は、True にします
    If CodeEditor Is Nothing Then MsgBox "コードエディターに接続できませんでした(開いているか、ポートを確かめてください)", vbCritical, AppTitle: Exit Sub

    '2. 枠の見た目を引数として渡して、画面を作る(画面は Excel.run を待つので、完了まで待つ)
    Dim Args(2) As Dictionary
    Set Args(0) = ArgValue(FoilBorderColor)
    Set Args(1) = ArgValue(FoilGradientColor)
    Set Args(2) = ArgValue(FoilTintColor)
    Dim Result As Variant
    CDPHelpers.SetVar(Result) = CodeEditor.jsEval(JS_FoilPane(), objectArguments:=Args, awaitPromise:=True, StopApiError:=False)
    CodeEditor.ThisCDPBrowser.DisconnectCDP

    '3. 結果
    If IsError(Result) Or IsObject(Result) Then MsgBox "画面を開けませんでした", vbCritical, AppTitle: Exit Sub
    Debug.Print "[CopilotFoil] 画面: " & CStr(Result)
End Sub

'***************************************************************************************************
'* 機能　　：「Copilotの枠の画面を開く」でかぶせた画面を外して、コードエディターの画面に戻します
'---------------------------------------------------------------------------------------------------
'* 注意事項：付けた枠は消えません。消すときは、先に画面の「付けた枠をすべて消す」か「Copilotの枠をすべて消す」を使ってください
'***************************************************************************************************
Sub Copilotの枠の画面を閉じる()
    Const AppTitle As String = "Copilot の枠の画面"

    Dim CodeEditor As CDPContext: Set CodeEditor = ConnectCodeEditor(UseWeb:=False)     'Web版Excelで試す場合は、True にします
    If CodeEditor Is Nothing Then MsgBox "コードエディターに接続できませんでした(開いているか、ポートを確かめてください)", vbCritical, AppTitle: Exit Sub

    '引数が無いので、即時実行の形の JavaScript を渡す
    Dim Result As Variant
    CDPHelpers.SetVar(Result) = CodeEditor.jsEval(JS_CloseFoilPane(), awaitPromise:=True, StopApiError:=False)
    CodeEditor.ThisCDPBrowser.DisconnectCDP
    If Not (IsError(Result) Or IsObject(Result)) Then Debug.Print "[CopilotFoil] 画面: " & CStr(Result)
End Sub



'***************************************************************************************************
'                                   ■■■ 本体 ■■■
'***************************************************************************************************
'* 機能　　：コードエディターを開いているブックの範囲に、Copilot と同じ虹色の枠を付けます
'---------------------------------------------------------------------------------------------------
'* 返り値　：付けられたら "OK " で始まる説明(付けた範囲と枠の ID)。付けられなかったら理由
'* 引数　　：Address        範囲のアドレス(例: "B2:D10")。省略すると選択範囲
'            SheetName      シート名。省略するとアクティブなシート(Address を省略したときは使いません)
'            DurationSec    0 より大きいと、その秒数だけ待ってから枠を消します。0 なら付けたまま
'---------------------------------------------------------------------------------------------------
'* 詳細説明：Worksheet.gridFoils.add(range, options) で付け、DurationSec のあとに GridFoil.dismiss() で消します
'***************************************************************************************************
Public Function AddCopilotFoil(Optional Address As String, Optional SheetName As String, Optional DurationSec As Double) As String
    '1. コードエディターに接続
    Dim CodeEditor As CDPContext: Set CodeEditor = ConnectCodeEditor(UseWeb:=False)     'Web版Excelで試す場合は、True にします
    If CodeEditor Is Nothing Then AddCopilotFoil = "コードエディターに接続できませんでした(開いているか、ポートを確かめてください)": Exit Function

    '2. 範囲・枠の設定・消すまでの時間を、引数として渡して実行(Excel.run は Promise を返すので、完了まで待つ)
    Dim Args(5) As Dictionary
    Set Args(0) = ArgValue(SheetName)
    Set Args(1) = ArgValue(Address)
    Set Args(2) = ArgValue(FoilBorderColor)
    Set Args(3) = ArgValue(FoilGradientColor)
    Set Args(4) = ArgValue(FoilTintColor)
    Set Args(5) = ArgValue(CLng(DurationSec * 1000))
    Dim Result As Variant
    CDPHelpers.SetVar(Result) = CodeEditor.jsEval(JS_AddFoil(), objectArguments:=Args, awaitPromise:=True, StopApiError:=False)
    CodeEditor.ThisCDPBrowser.DisconnectCDP

    '3. 結果({ok, address, id, dismissed} の JSON)を読む
    If IsError(Result) Or IsObject(Result) Then AddCopilotFoil = "JavaScript の実行に失敗しました": Exit Function
    Dim Json As BiDiCDPJConv: Set Json = BiDiCDPJConv.Parse(CStr(Result))
    If Not Json.BoolKey("ok") Then AddCopilotFoil = "付けられませんでした: " & Json.StringKey("message"): Exit Function

    Dim Msg As String
    Msg = Json.StringKey("address") & " に枠を付けました" & vbLf & "ID: " & Json.StringKey("id")
    If Json.BoolKey("dismissed") Then Msg = Msg & vbLf & CStr(DurationSec) & " 秒後に消しました"
    Debug.Print "[CopilotFoil] " & Replace(Msg, vbLf, " / ")
    AddCopilotFoil = "OK " & Msg
End Function

'***************************************************************************************************
'* 機能　　：この Demo(コードエディター)で付けた枠を、すべてのシートから消します
'---------------------------------------------------------------------------------------------------
'* 返り値　：消せたら "OK " で始まる説明(シートごとに消した数)。消せなかったら理由
'* 詳細説明：シートごとに Worksheet.gridFoils.removeAll() を呼びます
'***************************************************************************************************
Public Function RemoveAllCopilotFoils() As String
    '1. コードエディターに接続
    Dim CodeEditor As CDPContext: Set CodeEditor = ConnectCodeEditor(UseWeb:=False)     'Web版Excelで試す場合は、True にします
    If CodeEditor Is Nothing Then RemoveAllCopilotFoils = "コードエディターに接続できませんでした(開いているか、ポートを確かめてください)": Exit Function

    '2. 実行(引数が無いので、即時実行の形の JavaScript を渡す)
    Dim Result As Variant
    CDPHelpers.SetVar(Result) = CodeEditor.jsEval(JS_RemoveAllFoils(), awaitPromise:=True, StopApiError:=False)
    CodeEditor.ThisCDPBrowser.DisconnectCDP

    '3. 結果({ok, removed} の JSON)を読む
    If IsError(Result) Or IsObject(Result) Then RemoveAllCopilotFoils = "JavaScript の実行に失敗しました": Exit Function
    Dim Json As BiDiCDPJConv: Set Json = BiDiCDPJConv.Parse(CStr(Result))
    If Not Json.BoolKey("ok") Then RemoveAllCopilotFoils = "消せませんでした: " & Json.StringKey("message"): Exit Function

    Dim Msg As String: Msg = Json.StringKey("removed")
    If LenB(Msg) = 0 Then Msg = "消す枠はありませんでした"
    Debug.Print "[CopilotFoil] " & Replace(Msg, vbLf, " / ")
    RemoveAllCopilotFoils = "OK " & Msg
End Function



'***************************************************************************************************
'                                   ■■■ JavaScript素材 ■■■
'***************************************************************************************************
'* 機能　　：範囲に枠を付けます。durationMs が 0 より大きいと、その時間だけ待ってから消します
'---------------------------------------------------------------------------------------------------
'* 引数　　：(JavaScript 側) sheetName, address, borderColor, gradientColor, tintColor, durationMs
'* 返り値　：(JavaScript 側) {ok, address, id, dismissed} か {ok: false, message} の JSON 文字列
'***************************************************************************************************
Private Function JS_AddFoil() As String
    '確保数
    InitJSList(vbLf) = 27    '行数 - 1(JSList の上限)

    '本体コード
    SetJS = "async function (sheetName, address, borderColor, gradientColor, tintColor, durationMs) {"
    SetJS = "  try {"
    SetJS = "    var added = await Excel.run(async function (context) {"
    SetJS = "      var book = context.workbook;"
    SetJS = "      var range = address === '' ? book.getSelectedRange() : (sheetName === '' ? book.worksheets.getActiveWorksheet() : book.worksheets.getItem(sheetName)).getRange(address);"
    SetJS = "      range.load('address');"
    SetJS = "      var sheet = range.worksheet;"
    SetJS = "      if (!sheet.gridFoils) throw new Error('この Excel の Office.js には gridFoils がありません(beta 版の API です)');"
    SetJS = "      var foil = sheet.gridFoils.add(range, { borderColor: borderColor, gradientColor: gradientColor, tintColor: tintColor });"
    SetJS = "      foil.load('id');"
    SetJS = "      sheet.load('name');"
    SetJS = "      await context.sync();"
    SetJS = "      return { address: range.address, id: foil.id, sheetName: sheet.name };"
    SetJS = "    });"
    SetJS = "    var dismissed = false;"
    SetJS = "    if (durationMs > 0) {"
    SetJS = "      await new Promise(function (resolve) { setTimeout(resolve, durationMs); });"
    SetJS = "      await Excel.run(async function (context) {"
    SetJS = "        context.workbook.worksheets.getItem(added.sheetName).gridFoils.getItem(added.id).dismiss();"
    SetJS = "        await context.sync();"
    SetJS = "      });"
    SetJS = "      dismissed = true;"
    SetJS = "    }"
    SetJS = "    return JSON.stringify({ ok: true, address: added.address, id: added.id, dismissed: dismissed });"
    SetJS = "  } catch (e) {"
    SetJS = "    return JSON.stringify({ ok: false, message: String((e && e.message) || e) });"
    SetJS = "  }"
    SetJS = "}"

    '返却
    JS_AddFoil = SetJS
End Function

'***************************************************************************************************
'* 機能　　：すべてのシートで、このページ(コードエディター)が付けた枠を消します
'---------------------------------------------------------------------------------------------------
'* 返り値　：(JavaScript 側) {ok, removed} か {ok: false, message} の JSON 文字列。removed は「シート名: n 個」を改行でつないだもの
'* 注意事項：引数なしの jsEval は Runtime.evaluate で実行されるため、即時実行(IIFE)の形にしています
'***************************************************************************************************
Private Function JS_RemoveAllFoils() As String
    '確保数
    InitJSList(vbLf) = 17    '行数 - 1(JSList の上限)

    '本体コード
    SetJS = "(async function () {"
    SetJS = "  try {"
    SetJS = "    return await Excel.run(async function (context) {"
    SetJS = "      var sheets = context.workbook.worksheets;"
    SetJS = "      sheets.load('items/name');"
    SetJS = "      await context.sync();"
    SetJS = "      if (!sheets.items.length || !sheets.items[0].gridFoils) throw new Error('この Excel の Office.js には gridFoils がありません(beta 版の API です)');"
    SetJS = "      var foils = sheets.items.map(function (s) { var f = s.gridFoils; f.load('items/id'); return { name: s.name, f: f }; });"
    SetJS = "      await context.sync();"
    SetJS = "      sheets.items.forEach(function (s) { s.gridFoils.removeAll(); });"
    SetJS = "      await context.sync();"
    SetJS = "      var removed = foils.filter(function (x) { return x.f.items.length > 0; }).map(function (x) { return x.name + ': ' + x.f.items.length + ' 個'; }).join('\n');"
    SetJS = "      return JSON.stringify({ ok: true, removed: removed });"
    SetJS = "    });"
    SetJS = "  } catch (e) {"
    SetJS = "    return JSON.stringify({ ok: false, message: String((e && e.message) || e) });"
    SetJS = "  }"
    SetJS = "})()"

    '返却
    JS_RemoveAllFoils = SetJS
End Function

'***************************************************************************************************
'* 機能　　：コードエディターの上にかぶせる、枠を付け外しする画面です
'---------------------------------------------------------------------------------------------------
'* 引数　　：(JavaScript 側) borderColor, gradientColor, tintColor
'* 返り値　：(JavaScript 側) "開きました"
'* 詳細説明：・画面は #xfp の div です。window.__xlflowFoilPane に close / addFoil / removeAll を置きます
'            ・もう開いているときは、いったん閉じてから開き直します
'            ・選んでいる範囲は workbook.onSelectionChanged で表示します(使えないときは 1.5 秒ごとに読む)
'***************************************************************************************************
Private Function JS_FoilPane() As String
    '確保数
    InitJSList(vbLf) = 130    '行数 - 1(JSList の上限)

    '本体コード
    SetJS = "async function (borderColor, gradientColor, tintColor) {"
    SetJS = "  if (window.__xlflowFoilPane) { try { await window.__xlflowFoilPane.close(); } catch (e) {} }"
    SetJS = "  var options = { borderColor: borderColor, gradientColor: gradientColor, tintColor: tintColor };"
    SetJS = ""
    SetJS = "  // ---- 画面を作る ----"
    SetJS = "  var css = ["
    SetJS = "    '#xfp{position:fixed;inset:0;z-index:2147483000;background:#f3f6f4;color:#1b1b1b;font:13px Segoe UI,Meiryo,sans-serif;display:flex;flex-direction:column}',"
    SetJS = "    '#xfp *{box-sizing:border-box}',"
    SetJS = "    '#xfp header{background:#107c41;color:#fff;padding:10px 12px;display:flex;align-items:flex-start;gap:8px}',"
    SetJS = "    '#xfp header b{font-size:15px;flex:1}',"
    SetJS = "    '#xfp header small{display:block;font-weight:400;opacity:.85;font-size:11px;margin-top:2px}',"
    SetJS = "    '#xfp .x{background:none;border:0;color:#fff;font-size:20px;cursor:pointer;line-height:1;padding:0 2px}',"
    SetJS = "    '#xfp main{flex:1;overflow:auto;padding:12px;display:flex;flex-direction:column;gap:10px}',"
    SetJS = "    '#xfp .card{background:#fff;border:1px solid #dfe5e1;border-radius:8px;padding:10px}',"
    SetJS = "    '#xfp .lbl{font-size:11px;color:#5f6b63;margin-bottom:4px}',"
    SetJS = "    '#xfp .addr{font-weight:600;font-size:14px;word-break:break-all}',"
    SetJS = "    '#xfp input{width:100%;padding:6px;border:1px solid #c8d1cb;border-radius:4px;font-size:13px}',"
    SetJS = "    '#xfp .go{width:100%;padding:9px;border:0;border-radius:6px;background:#107c41;color:#fff;font-size:13px;font-weight:600;cursor:pointer;margin-top:6px}',"
    SetJS = "    '#xfp .go:disabled{background:#a9c7b5;cursor:default}',"
    SetJS = "    '#xfp .sub{background:#fff;color:#107c41;border:1px solid #107c41}',"
    SetJS = "    '#xfp .log{font-size:12px;white-space:pre-wrap;max-height:220px;overflow:auto}',"
    SetJS = "    '#xfp .ng{color:#c50f1f}'"
    SetJS = "  ].join('\n');"
    SetJS = "  var style = document.createElement('style');"
    SetJS = "  style.id = 'xfp-style';"
    SetJS = "  style.textContent = css;"
    SetJS = "  document.head.appendChild(style);"
    SetJS = ""
    SetJS = "  var root = document.createElement('div');"
    SetJS = "  root.id = 'xfp';"
    SetJS = "  root.innerHTML ="
    SetJS = "    '<header><div><b>Copilot の枠</b><small>Copilot が編集したセルに出る虹色の枠を、好きな範囲に付けます。セルの値や書式は変えません</small></div><button class=""x"" title=""閉じる"">×</button></header>' +"
    SetJS = "    '<main>' +"
    SetJS = "    '<div class=""card""><div class=""lbl"">選んでいる範囲</div><div class=""addr"">-</div></div>' +"
    SetJS = "    '<div class=""card""><div class=""lbl"">範囲 (空なら選んでいる範囲。例: B2:D10、売上データ!A1:C5)</div><input class=""rng"" placeholder=""選んでいる範囲"">' +"
    SetJS = "    '<button class=""go add"">枠を付ける</button><button class=""go add3"">3 秒だけ付ける</button><button class=""go sub rm"">付けた枠をすべて消す</button></div>' +"
    SetJS = "    '<div class=""card""><div class=""lbl"">ログ</div><div class=""log""></div></div>' +"
    SetJS = "    '</main>';"
    SetJS = "  document.body.appendChild(root);"
    SetJS = ""
    SetJS = "  function q(sel) { return root.querySelector(sel); }"
    SetJS = "  function log(text, ng) {"
    SetJS = "    var line = document.createElement('div');"
    SetJS = "    if (ng) line.className = 'ng';"
    SetJS = "    line.textContent = new Date().toLocaleTimeString() + '  ' + text;"
    SetJS = "    q('.log').insertBefore(line, q('.log').firstChild);"
    SetJS = "  }"
    SetJS = "  function busy(on) { root.querySelectorAll('.go').forEach(function (b) { b.disabled = on; }); }"
    SetJS = "  async function run(fn) {"
    SetJS = "    busy(true);"
    SetJS = "    try { await fn(); } catch (e) { log('エラー: ' + ((e && e.message) || e), true); } finally { busy(false); }"
    SetJS = "  }"
    SetJS = ""
    SetJS = "  // ---- 枠を付ける・消す ----"
    SetJS = "  // 範囲の欄が空なら選んでいる範囲、入っていればアクティブなシートのその範囲 (シート名!A1:B2 の形も可)"
    SetJS = "  async function addFoil(durationMs) {"
    SetJS = "    var address = q('.rng').value.trim();"
    SetJS = "    var added = await Excel.run(async function (context) {"
    SetJS = "      var book = context.workbook, range;"
    SetJS = "      if (address === '') range = book.getSelectedRange();"
    SetJS = "      else if (address.indexOf('!') >= 0) {"
    SetJS = "        var p = address.lastIndexOf('!');"
    SetJS = "        range = book.worksheets.getItem(address.slice(0, p).replace(/^'|'$/g, '')).getRange(address.slice(p + 1));"
    SetJS = "      } else range = book.worksheets.getActiveWorksheet().getRange(address);"
    SetJS = "      var sheet = range.worksheet;"
    SetJS = "      if (!sheet.gridFoils) throw new Error('この Excel の Office.js には gridFoils がありません (beta 版の API です)');"
    SetJS = "      var foil = sheet.gridFoils.add(range, options);"
    SetJS = "      foil.load('id');"
    SetJS = "      range.load('address');"
    SetJS = "      sheet.load('name');"
    SetJS = "      await context.sync();"
    SetJS = "      return { id: foil.id, address: range.address, sheetName: sheet.name };"
    SetJS = "    });"
    SetJS = "    log(added.address + ' に枠を付けました');"
    SetJS = "    if (durationMs > 0) {"
    SetJS = "      await new Promise(function (resolve) { setTimeout(resolve, durationMs); });"
    SetJS = "      await Excel.run(async function (context) {"
    SetJS = "        context.workbook.worksheets.getItem(added.sheetName).gridFoils.getItem(added.id).dismiss();"
    SetJS = "        await context.sync();"
    SetJS = "      });"
    SetJS = "      log(added.address + ' の枠を ' + (durationMs / 1000) + ' 秒後に消しました');"
    SetJS = "    }"
    SetJS = "  }"
    SetJS = "  // このページ (コードエディター) で付けた枠を、すべてのシートから消す (Copilot が付けた枠は消えない)"
    SetJS = "  async function removeAll() {"
    SetJS = "    var removed = await Excel.run(async function (context) {"
    SetJS = "      var sheets = context.workbook.worksheets;"
    SetJS = "      sheets.load('items/name');"
    SetJS = "      await context.sync();"
    SetJS = "      var foils = sheets.items.map(function (s) { var f = s.gridFoils; f.load('items/id'); return { name: s.name, f: f }; });"
    SetJS = "      await context.sync();"
    SetJS = "      foils.forEach(function (x) { x.f.removeAll(); });"
    SetJS = "      await context.sync();"
    SetJS = "      return foils.filter(function (x) { return x.f.items.length > 0; }).map(function (x) { return x.name + ': ' + x.f.items.length + ' 個'; });"
    SetJS = "    });"
    SetJS = "    log(removed.length ? '消しました (' + removed.join(', ') + ')' : '消す枠はありませんでした');"
    SetJS = "  }"
    SetJS = ""
    SetJS = "  q('.add').onclick = function () { run(function () { return addFoil(0); }); };"
    SetJS = "  q('.add3').onclick = function () { run(function () { return addFoil(3000); }); };"
    SetJS = "  q('.rm').onclick = function () { run(removeAll); };"
    SetJS = ""
    SetJS = "  // ---- 選んでいる範囲を表示する (選択の変更イベント。使えないときは 1.5 秒ごとに読む) ----"
    SetJS = "  async function showSelection() {"
    SetJS = "    try {"
    SetJS = "      var a = await Excel.run(async function (context) { var r = context.workbook.getSelectedRange(); r.load('address'); await context.sync(); return r.address; });"
    SetJS = "      q('.addr').textContent = a;"
    SetJS = "    } catch (e) { q('.addr').textContent = '(読めませんでした)'; }"
    SetJS = "  }"
    SetJS = "  var handler = null, timer = null;"
    SetJS = "  try {"
    SetJS = "    handler = await Excel.run(async function (context) {"
    SetJS = "      var h = context.workbook.onSelectionChanged.add(showSelection);"
    SetJS = "      await context.sync();"
    SetJS = "      return h;"
    SetJS = "    });"
    SetJS = "  } catch (e) { timer = setInterval(showSelection, 1500); }"
    SetJS = "  showSelection();"
    SetJS = ""
    SetJS = "  // ---- 閉じる ----"
    SetJS = "  async function close() {"
    SetJS = "    if (timer) clearInterval(timer);"
    SetJS = "    if (handler) { try { await Excel.run(handler.context, async function (context) { handler.remove(); await context.sync(); }); } catch (e) {} }"
    SetJS = "    root.remove();"
    SetJS = "    style.remove();"
    SetJS = "    delete window.__xlflowFoilPane;"
    SetJS = "  }"
    SetJS = "  q('.x').onclick = close;"
    SetJS = "  window.__xlflowFoilPane = { close: close, addFoil: addFoil, removeAll: removeAll };"
    SetJS = "  return '開きました';"
    SetJS = "}"

    '返却
    JS_FoilPane = SetJS
End Function

'***************************************************************************************************
'* 機能　　：かぶせた画面を外します
'---------------------------------------------------------------------------------------------------
'* 返り値　：(JavaScript 側) "閉じました" か "もともと開いていません"
'* 注意事項：引数なしの jsEval は Runtime.evaluate で実行されるため、即時実行(IIFE)の形にしています
'***************************************************************************************************
Private Function JS_CloseFoilPane() As String
    '確保数
    InitJSList(vbLf) = 4    '行数 - 1(JSList の上限)

    '本体コード
    SetJS = "(async function () {"
    SetJS = "  if (!window.__xlflowFoilPane) return 'もともと開いていません';"
    SetJS = "  await window.__xlflowFoilPane.close();"
    SetJS = "  return '閉じました';"
    SetJS = "})()"

    '返却
    JS_CloseFoilPane = SetJS
End Function



'***************************************************************************************************
'                                   ■■■ 部品 ■■■
'***************************************************************************************************
'* 機能　　：AddCopilotFoil / RemoveAllCopilotFoils の結果を、MsgBox で見せます
'***************************************************************************************************
Private Sub ShowResult(Result As String, AppTitle As String)
    If Left$(Result, 3) = "OK " Then
        MsgBox Mid$(Result, 4), vbInformation, AppTitle
    Else
        MsgBox Result, vbCritical, AppTitle
    End If
End Sub

'***************************************************************************************************
'* 機能　　：Runtime.callFunctionOn の arguments の 1 つ({"value": 値})を作ります
'***************************************************************************************************
Private Function ArgValue(Value As Variant) As Dictionary
    Dim Item As Dictionary: Set Item = New Dictionary
    Item.Add "value", Value
    Set ArgValue = Item
End Function



'***************************************************************************************************
'                 ■■■ なが～いJavaScriptコードの設定をスマートにする用 ■■■
'***************************************************************************************************
Private Property Let InitJSList(Optional JsJoin As String, Num As Long)
    ReDim JSList(Num)
    CurrentIndex = 0
    SetSplit = JsJoin
End Property
Private Property Let SetJS(JsStr As String)
    JSList(CurrentIndex) = JsStr
    CurrentIndex = CurrentIndex + 1
End Property
Private Property Get SetJS() As String
    SetJS = Join(JSList, SetSplit)
End Property
