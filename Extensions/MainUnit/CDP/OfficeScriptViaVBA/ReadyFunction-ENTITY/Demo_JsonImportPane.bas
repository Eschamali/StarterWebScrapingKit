Attribute VB_Name = "Demo_JsonImportPane"
'***************************************************************************************************
'          コードエディターの上に「JSON 取り込み」画面をかぶせて、JSON ファイルを Entity として置く Demo です
'
'   VBA は CDP で画面を差し込むだけです。あとの操作(ファイル選び・置き方・置く)は、すべて画面の中で行います。
'   画面は、コードエディターのページの Office.js(range.valuesAsJson)で、アクティブなセルに「値そのもの」を書きます。
'   コードエディターは、画面を載せるための台として使うだけです(画面を閉じると、元のコードエディターに戻ります)。
'
'   画面でできること
'       ・JSON ファイルを、ドロップかクリックで選ぶ(複数可)
'       ・置き方を選ぶ
'           ファイルごとに 1 セル  : ファイル名の Entity にまとめて置く。2 つ目からは下のセルへ
'           配列を、1 件 1 行に展開: 一番外側の配列(オブジェクトなら、中のレコードの配列で一番長いもの)を、1 件ずつ下のセルへ
'       ・置き先(アクティブなセル)は、選択を変えると画面にも反映されます
'       ・入れ子が深すぎて Excel が受け付けないファイルは、置く前に知らせて外します
'       ・置き先に中身のあるセルがあれば、もう一度押すまで上書きしません
'
'       ・Desktop 版は、OpenDesktopExcelDebugPort でデバッグポートを開けた状態で、コードエディターを開いておいてください
'         (この bas の DebugModeCodeEditorInit で開けられます)
'       ・Web 版は、Edge の「edge://inspect/#remote-debugging」でリモートデバッグを許可し、コードエディターを開いておいてください
'       ・置き換えの決まりは、Demo_JsonToEntity と同じです
'       ・動きを確かめたのは Desktop 版だけです(2026/12/09 時点、ExcelApi 1.21)
'***************************************************************************************************
Option Explicit



'***************************************************************************************************
'                                   ■■■ 接続設定 ■■■
'***************************************************************************************************
'共通設定

'Desktop版用設定
Private Const AddinWebView2Path         As String = "\Microsoft\Office\16.0\Wef\webview2\2\1"
Private Const OpenDesktopExcelDebugPort As Long = 9222  '`0`にすると、`DevToolsActivePort`ファイル接続モードとして機能します



'***************************************************************************************************
'                                   ■■■ 置き換えの設定 ■■■
'***************************************************************************************************
Private Const RootValueKey      As String = "値"                    'JSON の一番外側が配列や文字などのとき、ファイル名の Entity の下に置くプロパティ名
Private Const EmptyListText     As String = "[]"                    '空の配列の代わりに置く文字(Excel のリストは、要素が 0 個だと置けないため)
Private Const EmptyKeyText      As String = "(空のキー)"            '空のキー("")の代わりに使う名前(Excel のプロパティ名は 1～255 文字のため)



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
'* 機能　　：コードエディターの上に「JSON 取り込み」画面をかぶせます
'---------------------------------------------------------------------------------------------------
'* 注意事項：・すでに画面がある場合は、作り直します
'            ・VBA は差し込んだらすぐ終わります。画面は、閉じるかコードエディターを閉じるまで残ります
'***************************************************************************************************
Sub JSON取り込み画面を開く()
    Const AppTitle As String = "JSON 取り込み画面"

    '1. コードエディターに接続
    Dim CodeEditor As CDPContext: Set CodeEditor = ConnectCodeEditor(UseWeb:=False)     'Web版Excelで試す場合は、True にします
    If CodeEditor Is Nothing Then MsgBox "コードエディターに接続できませんでした(開いているか、ポートを確かめてください)", vbCritical, AppTitle: Exit Sub

    '2. 画面を差し込む(置き換えの設定を引数として渡します)
    Dim Args(2) As Dictionary
    Set Args(0) = ArgValue(RootValueKey)
    Set Args(1) = ArgValue(EmptyListText)
    Set Args(2) = ArgValue(EmptyKeyText)
    Dim Result As Variant
    CDPHelpers.SetVar(Result) = CodeEditor.jsEval(JS_ImportPane(), objectArguments:=Args, awaitPromise:=True, StopApiError:=False)
    CodeEditor.ThisCDPBrowser.DisconnectCDP

    '3. 結果({ok, watch, address} の JSON)
    If IsError(Result) Or IsObject(Result) Then MsgBox "画面を差し込めませんでした", vbCritical, AppTitle: Exit Sub
    Dim Json As BiDiCDPJConv: Set Json = BiDiCDPJConv.Parse(CStr(Result))
    If Not Json.BoolKey("ok") Then MsgBox "画面を差し込めませんでした", vbCritical, AppTitle: Exit Sub
    MsgBox "コードエディターの上に、JSON 取り込み画面をかぶせました。" & vbLf & _
           "置き先: " & Json.StringKey("address") & vbLf & vbLf & _
           "ファイル選びから置くまで、画面の中で操作してください。", vbInformation, AppTitle
End Sub

'***************************************************************************************************
'* 機能　　：かぶせた「JSON 取り込み」画面を外して、元のコードエディターに戻します
'---------------------------------------------------------------------------------------------------
'* 注意事項：画面右上の × でも閉じられます
'***************************************************************************************************
Sub JSON取り込み画面を閉じる()
    Dim CodeEditor As CDPContext: Set CodeEditor = ConnectCodeEditor(UseWeb:=False)     'Web版Excelで試す場合は、True にします
    If CodeEditor Is Nothing Then MsgBox "コードエディターに接続できませんでした", vbCritical: Exit Sub

    Dim Result As Variant
    CDPHelpers.SetVar(Result) = CodeEditor.jsEval(JS_CloseImportPane(), awaitPromise:=True, StopApiError:=False)
    CodeEditor.ThisCDPBrowser.DisconnectCDP
    If Not IsError(Result) And Not IsObject(Result) Then Debug.Print "[JsonImportPane] " & CStr(Result)
End Sub



'***************************************************************************************************
'                                   ■■■ JavaScript素材 ■■■
'***************************************************************************************************
'* 機能　　：コードエディターにかぶせる「JSON 取り込み」画面です(画面の部品・置き換え・書き込みまで、すべてこの中にあります)
'---------------------------------------------------------------------------------------------------
'* 引数　　：(JavaScript 側) rootKey, emptyListText, emptyKeyText
'* 返り値　：(JavaScript 側) {ok, watch, address} の JSON 文字列
'            watch は、置き先の追いかけ方("event": 選択の変更イベント、"poll": 1.5 秒ごとに読む)
'---------------------------------------------------------------------------------------------------
'* 詳細説明：・置き換えの決まりは、Demo_JsonToEntity の JS_PutJsonAsEntity と同じです
'            ・置いたときの深さ(valuesAsJson の括弧の深さ)が 120 を超えるファイルは、Excel が受け付けないため置きません
'              (Entity なら 59 段、リストなら 39 段まで。2026/12/09 に試した上限)
'            ・画面を閉じるときに、選択の変更イベントも外します
'***************************************************************************************************
Private Function JS_ImportPane() As String
    '確保数
    InitJSList(vbLf) = 302    '行数 - 1(JSList の上限)

    '本体コード
    SetJS = "async function (rootKey, emptyListText, emptyKeyText) {"
    SetJS = "  var MAX_TEXT = 32767, MAX_KEY = 255, MAX_DEPTH = 120;"
    SetJS = "  if (window.__xlflowJsonPane) { try { await window.__xlflowJsonPane.close(); } catch (e) {} }"
    SetJS = ""
    SetJS = "  // ---- JSON をセルの値(valuesAsJson の形)に置き換える ----"
    SetJS = "  function converter() {"
    SetJS = "    var c = { count: { entity: 0, list: 0 }, fixes: { emptyList: 0, emptyKey: 0, longKey: 0, sameKey: 0, longText: 0 } };"
    SetJS = "    function text(s) {"
    SetJS = "      s = String(s);"
    SetJS = "      if (s.length > MAX_TEXT) { c.fixes.longText++; s = s.slice(0, MAX_TEXT); }"
    SetJS = "      return { type: 'String', basicValue: s };"
    SetJS = "    }"
    SetJS = "    function keyName(k, used) {"
    SetJS = "      if (k === '') { c.fixes.emptyKey++; k = emptyKeyText; }"
    SetJS = "      if (k.length > MAX_KEY) { c.fixes.longKey++; k = k.slice(0, MAX_KEY); }"
    SetJS = "      var name = k, n = 1;"
    SetJS = "      while (used[name.toLowerCase()]) { n++; name = k.slice(0, MAX_KEY - 8) + ' (' + n + ')'; }"
    SetJS = "      if (n > 1) c.fixes.sameKey++;"
    SetJS = "      used[name.toLowerCase()] = true;"
    SetJS = "      return name;"
    SetJS = "    }"
    SetJS = "    function title(o, key) {"
    SetJS = "      var names = ['name', 'title', 'Name', 'Title', 'id', 'ID', 'Id'];"
    SetJS = "      for (var i = 0; i < names.length; i++) {"
    SetJS = "        var v = o[names[i]];"
    SetJS = "        if ((typeof v === 'string' && v !== '') || typeof v === 'number') return String(v).slice(0, MAX_TEXT);"
    SetJS = "      }"
    SetJS = "      return String(key).slice(0, MAX_TEXT);"
    SetJS = "    }"
    SetJS = "    function cell(v, key) {"
    SetJS = "      if (v === null) return { type: 'Empty', basicValue: '' };"
    SetJS = "      if (Array.isArray(v)) {"
    SetJS = "        if (!v.length) { c.fixes.emptyList++; return text(emptyListText); }"
    SetJS = "        c.count.list++;"
    SetJS = "        return { type: 'Array', elements: v.map(function (x) { return [cell(x, key)]; }) };"
    SetJS = "      }"
    SetJS = "      if (typeof v === 'object') {"
    SetJS = "        var props = {}, used = {};"
    SetJS = "        Object.keys(v).forEach(function (k) { props[keyName(k, used)] = cell(v[k], k); });"
    SetJS = "        c.count.entity++;"
    SetJS = "        return { type: 'Entity', text: title(v, key), properties: props };"
    SetJS = "      }"
    SetJS = "      if (typeof v === 'number') return { type: 'Double', basicValue: v };"
    SetJS = "      if (typeof v === 'boolean') return { type: 'Boolean', basicValue: v };"
    SetJS = "      return text(v);"
    SetJS = "    }"
    SetJS = "    c.cell = cell;"
    SetJS = "    c.text = text;"
    SetJS = "    c.root = function (data, fileName) {"
    SetJS = "      var r;"
    SetJS = "      if (data && typeof data === 'object' && !Array.isArray(data)) {"
    SetJS = "        r = cell(data, fileName);"
    SetJS = "      } else {"
    SetJS = "        var p = {}; p[rootKey] = cell(data, rootKey); c.count.entity++;"
    SetJS = "        r = { type: 'Entity', text: '', properties: p };"
    SetJS = "      }"
    SetJS = "      r.text = fileName;"
    SetJS = "      return r;"
    SetJS = "    };"
    SetJS = "    c.notes = function () {"
    SetJS = "      var labels = { emptyList: '空の配列 → ' + emptyListText, emptyKey: '空のキー → ' + emptyKeyText, longKey: '256 文字以上のキー → 255 文字で切った', sameKey: '大文字・小文字だけが違うキー → 番号を付けた', longText: '32,768 文字以上の文字 → 32,767 文字で切った' };"
    SetJS = "      return Object.keys(c.fixes).filter(function (k) { return c.fixes[k] > 0; }).map(function (k) { return labels[k] + '(' + c.fixes[k] + ' 件)'; });"
    SetJS = "    };"
    SetJS = "    return c;"
    SetJS = "  }"
    SetJS = ""
    SetJS = "  // ---- 置いたときの深さ(valuesAsJson の括弧の深さ)。Excel は 120 までしか受け付けない ----"
    SetJS = "  function depthOf(v) {"
    SetJS = "    if (v === null || typeof v !== 'object') return 1;"
    SetJS = "    var d = 0, k;"
    SetJS = "    if (Array.isArray(v)) {"
    SetJS = "      if (!v.length) return 1;"
    SetJS = "      for (k = 0; k < v.length; k++) d = Math.max(d, depthOf(v[k]));"
    SetJS = "      return 3 + d;"
    SetJS = "    }"
    SetJS = "    for (k in v) d = Math.max(d, depthOf(v[k]));"
    SetJS = "    return 2 + d;"
    SetJS = "  }"
    SetJS = "  function rootDepth(data) {"
    SetJS = "    return (data && typeof data === 'object' && !Array.isArray(data)) ? depthOf(data) : 2 + depthOf(data);"
    SetJS = "  }"
    SetJS = "  function rowsDepth(data) {"
    SetJS = "    var d = 0;"
    SetJS = "    for (var i = 0; i < data.length; i++) d = Math.max(d, depthOf(data[i]));"
    SetJS = "    return d;"
    SetJS = "  }"
    SetJS = ""
    SetJS = "  // ---- 画面 ----"
    SetJS = "  var css = ["
    SetJS = "    '#xjp{position:fixed;inset:0;z-index:2147483000;background:#f3f6f4;color:#1b1b1b;font:13px Segoe UI,Meiryo,sans-serif;display:flex;flex-direction:column}',"
    SetJS = "    '#xjp *{box-sizing:border-box}',"
    SetJS = "    '#xjp header{background:#107c41;color:#fff;padding:10px 12px;display:flex;align-items:flex-start;gap:8px}',"
    SetJS = "    '#xjp header b{font-size:15px;flex:1}',"
    SetJS = "    '#xjp header small{display:block;font-weight:400;opacity:.85;font-size:11px;margin-top:2px}',"
    SetJS = "    '#xjp .x{background:none;border:0;color:#fff;font-size:20px;cursor:pointer;line-height:1;padding:0 2px}',"
    SetJS = "    '#xjp main{flex:1;overflow:auto;padding:12px;display:flex;flex-direction:column;gap:10px}',"
    SetJS = "    '#xjp .card{background:#fff;border:1px solid #dfe5e1;border-radius:8px;padding:10px}',"
    SetJS = "    '#xjp .lbl{font-size:11px;color:#5f6b63;margin-bottom:4px}',"
    SetJS = "    '#xjp .addr{font-weight:600;font-size:14px;word-break:break-all}',"
    SetJS = "    '#xjp .drop{border:2px dashed #9cc5ac;border-radius:8px;padding:18px 10px;text-align:center;color:#3d6b4f;cursor:pointer;background:#f8fcf9}',"
    SetJS = "    '#xjp .drop.on{background:#e3f3e9;border-color:#107c41}',"
    SetJS = "    '#xjp .file{display:flex;gap:6px;align-items:flex-start;padding:8px 0;border-top:1px solid #eef1ef}',"
    SetJS = "    '#xjp .file:first-child{border-top:0;padding-top:0}',"
    SetJS = "    '#xjp .nm{font-weight:600;word-break:break-all}',"
    SetJS = "    '#xjp .meta{font-size:11px;color:#5f6b63}',"
    SetJS = "    '#xjp .st{font-size:11px;margin-top:2px;white-space:pre-wrap}',"
    SetJS = "    '#xjp .ok{color:#107c41}',"
    SetJS = "    '#xjp .ng{color:#c50f1f}',"
    SetJS = "    '#xjp .warn{color:#9d5d00}',"
    SetJS = "    '#xjp .rm{margin-left:auto;background:none;border:0;color:#8a948e;cursor:pointer;font-size:15px;line-height:1}',"
    SetJS = "    '#xjp label.opt{display:flex;gap:6px;align-items:flex-start;padding:3px 0;cursor:pointer}',"
    SetJS = "    '#xjp label.opt small{color:#5f6b63}',"
    SetJS = "    '#xjp footer{padding:10px 12px;background:#fff;border-top:1px solid #dfe5e1}',"
    SetJS = "    '#xjp .go{width:100%;padding:10px;border:0;border-radius:6px;background:#107c41;color:#fff;font-size:14px;font-weight:600;cursor:pointer}',"
    SetJS = "    '#xjp .go:disabled{background:#a9c7b5;cursor:default}',"
    SetJS = "    '#xjp .go.danger{background:#c50f1f}',"
    SetJS = "    '#xjp .log{font-size:12px;white-space:pre-wrap;margin-top:6px;max-height:120px;overflow:auto}'"
    SetJS = "  ].join('\n');"
    SetJS = "  var root = document.createElement('div');"
    SetJS = "  root.id = 'xjp';"
    SetJS = "  root.innerHTML = ["
    SetJS = "    '<style>' + css + '</style>',"
    SetJS = "    '<header><b>JSON 取り込み<small>入れ子のまま、Entity とリストとしてセルに置きます</small></b><button class=x title=閉じる>×</button></header>',"
    SetJS = "    '<main>',"
    SetJS = "    '<div class=card><div class=lbl>置き先(アクティブなセル)</div><div class=addr>-</div></div>',"
    SetJS = "    '<div class=drop tabindex=0>JSON ファイルをここにドロップ<br>またはクリックして選ぶ</div><input type=file accept=.json,application/json multiple hidden>',"
    SetJS = "    '<div class=card><div class=lbl>置き方</div>',"
    SetJS = "    '<label class=opt><input type=radio name=xjpmode value=file checked><span>ファイルごとに 1 セル<br><small>ファイル名の Entity にまとめます。2 つ目からは下のセルへ</small></span></label>',"
    SetJS = "    '<label class=opt><input type=radio name=xjpmode value=rows><span>配列を、1 件 1 行に展開<br><small>一番外側の配列(オブジェクトなら、中のレコードの配列で一番長いもの)を、テーブルのように 1 件ずつ下のセルへ並べます</small></span></label>',"
    SetJS = "    '</div>',"
    SetJS = "    '<div class=card><div class=lbl>ファイル</div><div class=files></div></div>',"
    SetJS = "    '</main>',"
    SetJS = "    '<footer><button class=go disabled>置く</button><div class=log></div></footer>'"
    SetJS = "  ].join('');"
    SetJS = "  document.body.appendChild(root);"
    SetJS = ""
    SetJS = "  var $ = function (s) { return root.querySelector(s); };"
    SetJS = "  var addrEl = $('.addr'), drop = $('.drop'), input = $('input[type=file]'), list = $('.files'), go = $('.go'), log = $('.log');"
    SetJS = "  var files = [], pendingOverwrite = 0, busy = false, evt = null, timer = null;"
    SetJS = ""
    SetJS = "  function mode() { return root.querySelector('input[name=xjpmode]:checked').value; }"
    SetJS = "  function el(tag, cls, txt) { var e = document.createElement(tag); if (cls) e.className = cls; if (txt !== undefined) e.textContent = txt; return e; }"
    SetJS = "  function sizeText(n) { return n < 1024 ? n + ' B' : n < 1048576 ? (n / 1024).toFixed(1) + ' KB' : (n / 1048576).toFixed(1) + ' MB'; }"
    SetJS = "  function shapeText(d) {"
    SetJS = "    if (Array.isArray(d)) return '配列(' + d.length + ' 件)';"
    SetJS = "    if (d && typeof d === 'object') return 'オブジェクト(キー ' + Object.keys(d).length + ' 個)';"
    SetJS = "    return d === null ? 'null' : typeof d;"
    SetJS = "  }"
    SetJS = "  // 1 件 1 行に展開する配列: 一番外側が配列ならそれ、オブジェクトなら中のオブジェクトを含む配列のうち一番長いもの"
    SetJS = "  function rowsSource(d) {"
    SetJS = "    if (Array.isArray(d)) return { key: '', arr: d };"
    SetJS = "    if (!d || typeof d !== 'object') return null;"
    SetJS = "    var best = null;"
    SetJS = "    Object.keys(d).forEach(function (k) {"
    SetJS = "      var a = d[k];"
    SetJS = "      if (Array.isArray(a) && a.some(function (x) { return x && typeof x === 'object' && !Array.isArray(x); }) && (!best || a.length > best.arr.length)) best = { key: k, arr: a };"
    SetJS = "    });"
    SetJS = "    return best;"
    SetJS = "  }"
    SetJS = "  function expand(f) { return mode() === 'rows' && !f.error ? rowsSource(f.data) : null; }"
    SetJS = "  function rowsOf(f) { var x = expand(f); return x ? x.arr.length : 1; }"
    SetJS = "  function depthNow(f) { var x = expand(f); return x ? rowsDepth(x.arr) : rootDepth(f.data); }"
    SetJS = "  function placeable(f) { return !f.error && rowsOf(f) > 0 && depthNow(f) <= MAX_DEPTH; }"
    SetJS = ""
    SetJS = "  function render() {"
    SetJS = "    list.textContent = '';"
    SetJS = "    if (!files.length) list.appendChild(el('div', 'meta', 'まだありません'));"
    SetJS = "    files.forEach(function (f, i) {"
    SetJS = "      var row = el('div', 'file'), body = el('div');"
    SetJS = "      body.appendChild(el('div', 'nm', f.name));"
    SetJS = "      body.appendChild(el('div', 'meta', sizeText(f.size) + (f.error ? '' : ' ・ ' + shapeText(f.data))));"
    SetJS = "      var st;"
    SetJS = "      if (f.error) st = el('div', 'st ng', f.error);"
    SetJS = "      else if (depthNow(f) > MAX_DEPTH) st = el('div', 'st ng', '入れ子が深すぎて置けません(深さ ' + depthNow(f) + ' / 上限 ' + MAX_DEPTH + ')');"
    SetJS = "      else if (rowsOf(f) === 0) st = el('div', 'st warn', '配列が空なので、置くものがありません');"
    SetJS = "      else if (f.result) st = el('div', 'st ' + (f.result.ok ? 'ok' : 'ng'), f.result.text);"
    SetJS = "      else st = el('div', 'st meta', expand(f) ? (expand(f).key ? expand(f).key + ' の ' : '') + rowsOf(f) + ' 件を 1 行ずつ置きます' : (mode() === 'rows' ? '展開する配列がないので、1 セルに置きます' : '1 セルに置きます'));"
    SetJS = "      body.appendChild(st);"
    SetJS = "      var rm = el('button', 'rm', '×');"
    SetJS = "      rm.title = '外す';"
    SetJS = "      rm.onclick = function () { files.splice(i, 1); resetPending(); render(); };"
    SetJS = "      row.appendChild(body);"
    SetJS = "      row.appendChild(rm);"
    SetJS = "      list.appendChild(row);"
    SetJS = "    });"
    SetJS = "    var n = files.filter(placeable).reduce(function (s, f) { return s + rowsOf(f); }, 0);"
    SetJS = "    go.disabled = busy || n === 0;"
    SetJS = "    go.classList.toggle('danger', pendingOverwrite > 0);"
    SetJS = "    go.textContent = busy ? '置いています…' : pendingOverwrite > 0 ? '上書きして置く(中身のあるセル ' + pendingOverwrite + ' 個)' : (n > 1 ? n + ' 行に置く' : '置く');"
    SetJS = "  }"
    SetJS = "  function resetPending() { pendingOverwrite = 0; }"
    SetJS = ""
    SetJS = "  async function addFiles(fileList) {"
    SetJS = "    for (var i = 0; i < fileList.length; i++) {"
    SetJS = "      var file = fileList[i], f = { name: file.name, size: file.size, data: null, error: '' };"
    SetJS = "      try {"
    SetJS = "        var txt = await file.text();"
    SetJS = "        f.data = JSON.parse(txt.replace(/^\uFEFF/, ''));"
    SetJS = "      } catch (e) {"
    SetJS = "        f.error = (e instanceof SyntaxError ? 'JSON として読めません: ' : '読めません: ') + e.message;"
    SetJS = "      }"
    SetJS = "      files.push(f);"
    SetJS = "    }"
    SetJS = "    resetPending();"
    SetJS = "    render();"
    SetJS = "  }"
    SetJS = ""
    SetJS = "  async function refreshAddr() {"
    SetJS = "    try {"
    SetJS = "      await Excel.run(async function (ctx) {"
    SetJS = "        var r = ctx.workbook.getActiveCell();"
    SetJS = "        r.load('address');"
    SetJS = "        await ctx.sync();"
    SetJS = "        addrEl.textContent = r.address;"
    SetJS = "      });"
    SetJS = "    } catch (e) { addrEl.textContent = '(読めません: ' + e.message + ')'; }"
    SetJS = "    if (pendingOverwrite) { resetPending(); render(); }"
    SetJS = "  }"
    SetJS = ""
    SetJS = "  async function place() {"
    SetJS = "    var targets = files.filter(placeable);"
    SetJS = "    if (!targets.length) return;"
    SetJS = "    var t0 = Date.now();"
    SetJS = "    busy = true; render();"
    SetJS = "    log.className = 'log'; log.textContent = '';"
    SetJS = "    try {"
    SetJS = "      var rows = [], plan = [];"
    SetJS = "      targets.forEach(function (f) {"
    SetJS = "        var c = converter(), vals;"
    SetJS = "        var x = expand(f);"
    SetJS = "        if (x) vals = x.arr.map(function (v) { return c.cell(v, x.key || f.name); });"
    SetJS = "        else vals = [c.root(f.data, f.name)];"
    SetJS = "        plan.push({ f: f, c: c, from: rows.length, n: vals.length });"
    SetJS = "        vals.forEach(function (v) { rows.push([v]); });"
    SetJS = "      });"
    SetJS = "      var address = '';"
    SetJS = "      var stopped = await Excel.run(async function (ctx) {"
    SetJS = "        var start = ctx.workbook.getActiveCell();"
    SetJS = "        var target = start.getResizedRange(rows.length - 1, 0);"
    SetJS = "        target.load('address,formulas');"
    SetJS = "        await ctx.sync();"
    SetJS = "        var used = target.formulas.filter(function (r) { return r[0] !== ''; }).length;"
    SetJS = "        if (used && pendingOverwrite !== used) { pendingOverwrite = used; return true; }"
    SetJS = "        target.valuesAsJson = rows;"
    SetJS = "        await ctx.sync();"
    SetJS = "        address = target.address;"
    SetJS = "        return false;"
    SetJS = "      });"
    SetJS = "      if (stopped) {"
    SetJS = "        log.className = 'log warn';"
    SetJS = "        log.textContent = '置き先に中身のあるセルが ' + pendingOverwrite + ' 個あります。上書きしてよければ、もう一度押してください。';"
    SetJS = "        return;"
    SetJS = "      }"
    SetJS = "      resetPending();"
    SetJS = "      plan.forEach(function (p) {"
    SetJS = "        var notes = p.c.notes();"
    SetJS = "        p.f.result = { ok: true, text: 'OK: ' + p.n + ' 行(Entity ' + p.c.count.entity + ' 個・リスト ' + p.c.count.list + ' 個)' + (notes.length ? '\n置き換え: ' + notes.join('、') : '') };"
    SetJS = "      });"
    SetJS = "      log.className = 'log ok';"
    SetJS = "      log.textContent = address + ' に置きました(' + ((Date.now() - t0) / 1000).toFixed(1) + ' 秒)';"
    SetJS = "    } catch (e) {"
    SetJS = "      log.className = 'log ng';"
    SetJS = "      log.textContent = '置けませんでした: ' + (e.code ? e.code + ': ' : '') + (e.message || e);"
    SetJS = "    } finally {"
    SetJS = "      busy = false;"
    SetJS = "      render();"
    SetJS = "    }"
    SetJS = "  }"
    SetJS = ""
    SetJS = "  // ---- 操作 ----"
    SetJS = "  drop.onclick = function () { input.click(); };"
    SetJS = "  drop.onkeydown = function (e) { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); input.click(); } };"
    SetJS = "  input.onchange = function () { addFiles(input.files).then(function () { input.value = ''; }); };"
    SetJS = "  root.addEventListener('dragover', function (e) { e.preventDefault(); drop.classList.add('on'); });"
    SetJS = "  root.addEventListener('dragleave', function (e) { if (e.target === drop) drop.classList.remove('on'); });"
    SetJS = "  root.addEventListener('drop', function (e) { e.preventDefault(); drop.classList.remove('on'); addFiles(e.dataTransfer.files); });"
    SetJS = "  root.querySelectorAll('input[name=xjpmode]').forEach(function (r) { r.onchange = function () { resetPending(); files.forEach(function (f) { f.result = null; }); render(); }; });"
    SetJS = "  go.onclick = function () { place(); };"
    SetJS = "  $('.x').onclick = function () { close(); };"
    SetJS = ""
    SetJS = "  async function close() {"
    SetJS = "    if (timer) clearInterval(timer);"
    SetJS = "    if (evt) { try { await Excel.run(evt.context, async function (ctx) { evt.remove(); await ctx.sync(); }); } catch (e) {} }"
    SetJS = "    root.remove();"
    SetJS = "    delete window.__xlflowJsonPane;"
    SetJS = "  }"
    SetJS = "  window.__xlflowJsonPane = { close: close, addFiles: addFiles, place: place, files: files };"
    SetJS = ""
    SetJS = "  // ---- 置き先を追いかける(使えなければ 1.5 秒ごとに読む) ----"
    SetJS = "  var watch = 'event';"
    SetJS = "  try {"
    SetJS = "    await Excel.run(async function (ctx) {"
    SetJS = "      evt = ctx.workbook.onSelectionChanged.add(function () { return refreshAddr(); });"
    SetJS = "      await ctx.sync();"
    SetJS = "    });"
    SetJS = "  } catch (e) {"
    SetJS = "    evt = null; watch = 'poll';"
    SetJS = "    timer = setInterval(refreshAddr, 1500);"
    SetJS = "  }"
    SetJS = "  await refreshAddr();"
    SetJS = "  render();"
    SetJS = "  return JSON.stringify({ ok: true, watch: watch, address: addrEl.textContent });"
    SetJS = "}"

    '返却
    JS_ImportPane = SetJS
End Function

'***************************************************************************************************
'* 機能　　：かぶせた画面を閉じる JavaScript です(引数なしの jsEval は Runtime.evaluate になるため、その場で呼ぶ形にしています)
'***************************************************************************************************
Private Function JS_CloseImportPane() As String
    '確保数
    InitJSList(vbLf) = 4    '行数 - 1(JSList の上限)

    '本体コード
    SetJS = "(async function () {"
    SetJS = "  if (!window.__xlflowJsonPane) return 'もともと開いていません';"
    SetJS = "  await window.__xlflowJsonPane.close();"
    SetJS = "  return '閉じました';"
    SetJS = "})()"

    '返却
    JS_CloseImportPane = SetJS
End Function



'***************************************************************************************************
'                                   ■■■ 部品 ■■■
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
