Attribute VB_Name = "Demo_JsonToEntity"
'***************************************************************************************************
'               JSON ファイルを、データ型(Entity / リスト)のセル 1 つとして置く Demo です
'
'   JSON のオブジェクトを Entity、配列をリスト(リストインセル)に置き換えて、アクティブなセルに「値そのもの」として書きます。
'   数式(ENTITY 関数など)を使わないので、セルには数式が残りません。セルのアイコンからカードを開くと、入れ子のまま中をたどれます。
'   書き込みは、コードエディターのページの Office.js(range.valuesAsJson)を CDP で呼んで行います。
'
'       ・Desktop 版は、OpenDesktopExcelDebugPort でデバッグポートを開けた状態で、コードエディターを開いておいてください
'         (この bas の DebugModeCodeEditorInit で開けられます)
'       ・Web 版は、Edge の「edge://inspect/#remote-debugging」でリモートデバッグを許可し、コードエディターを開いておいてください
'       ・置く先は、コードエディターを開いているブック(CDP でつないだブック)のアクティブなセルです。このマクロのブックではありません
'       ・JSON ファイルは、CharacterCodeConversion.cls で UTF-8 として読みます
'       ・動きを確かめたのは Desktop 版だけです(2026/12/09 時点、ExcelApi 1.20)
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
'* 機能　　：JSON ファイルを 1 つ選んで、コードエディターを開いているブックのアクティブなセルに、Entity として置きます
'---------------------------------------------------------------------------------------------------
'* 注意事項：・アクティブなセルの中身は上書きされます
'            ・セルのアイコンからカードを開くと、「ファイル名 > キー > …」の順に中をたどれます
'***************************************************************************************************
Sub JSONファイルをアクティブセルに置く()
    Const AppTitle As String = "JSON を Entity として置く"

    '1. JSON ファイルを選ぶ
    Dim FilePath As String
    With Application.FileDialog(msoFileDialogFilePicker)
        .Title = "セルに置く JSON ファイルを選んでください"
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "JSON ファイル", "*.json"
        .Filters.Add "すべてのファイル", "*.*"
        If .show <> -1 Then Exit Sub
        FilePath = .SelectedItems(1)
    End With

    '2. 置く
    Dim Result As String: Result = PutJsonFileAsEntity(FilePath)

    '3. 結果
    If Left$(Result, 3) = "OK " Then
        MsgBox Mid$(Result, 4), vbInformation, AppTitle
    Else
        MsgBox Result, vbCritical, AppTitle
    End If
End Sub



'***************************************************************************************************
'                                   ■■■ 本体 ■■■
'***************************************************************************************************
'* 機能　　：JSON ファイルを読み、コードエディターを開いているブックのアクティブなセルに、Entity として置きます
'---------------------------------------------------------------------------------------------------
'* 返り値　：置けたら "OK " で始まる説明(置いたセルと、置き換えた件数)。置けなかったら理由
'* 引数　　：FilePath       JSON ファイルのパス(UTF-8)
'---------------------------------------------------------------------------------------------------
'* 詳細説明：・一番外側は、ファイル名を表示名にした Entity です。JSON がオブジェクトならそのキーを、
'              配列や文字などなら RootValueKey を、その Entity のプロパティにします
'            ・JSON の読み取りと置き換えは、コードエディターのページの JavaScript(JS_PutJsonAsEntity)で行います
'***************************************************************************************************
Private Function PutJsonFileAsEntity(FilePath As String) As String
    '1. ファイルを UTF-8 で読む
    Dim JsonText As String
    On Error Resume Next
    JsonText = ReadUtf8File(FilePath)
    If Err.Number <> 0 Then PutJsonFileAsEntity = "ファイルを読めませんでした: " & Err.Description: Exit Function
    On Error GoTo 0

    '2. コードエディターに接続
    Dim CodeEditor As CDPContext: Set CodeEditor = ConnectCodeEditor(UseWeb:=False)     'Web版Excelで試す場合は、True にします
    If CodeEditor Is Nothing Then PutJsonFileAsEntity = "コードエディターに接続できませんでした(開いているか、ポートを確かめてください)": Exit Function

    '3. ファイル名・JSON の文字列・置き換えの設定を、引数として渡して実行(Excel.run は Promise を返すので、完了まで待つ)
    Dim Args(4) As Dictionary
    Set Args(0) = ArgValue(Mid$(FilePath, InStrRev(FilePath, "\") + 1))
    Set Args(1) = ArgValue(JsonText)
    Set Args(2) = ArgValue(RootValueKey)
    Set Args(3) = ArgValue(EmptyListText)
    Set Args(4) = ArgValue(EmptyKeyText)
    Dim Result As Variant
    CDPHelpers.SetVar(Result) = CodeEditor.jsEval(JS_PutJsonAsEntity(), objectArguments:=Args, awaitPromise:=True, StopApiError:=False)
    CodeEditor.ThisCDPBrowser.DisconnectCDP

    '4. 結果({ok, address, rows, …} の JSON)を読む
    If IsError(Result) Or IsObject(Result) Then PutJsonFileAsEntity = "JavaScript の実行に失敗しました": Exit Function
    Dim Json As BiDiCDPJConv: Set Json = BiDiCDPJConv.Parse(CStr(Result))
    If Not Json.BoolKey("ok") Then PutJsonFileAsEntity = "置けませんでした: " & Json.StringKey("message"): Exit Function

    Dim Msg As String
    Msg = Json.StringKey("address") & " に置きました(" & Json.StringKey("fileName") & ")"
    Msg = Msg & vbLf & "Entity: " & CStr(Json.NodeKey("count").NumberKey("entity")) & " 個、リスト: " & CStr(Json.NodeKey("count").NumberKey("list")) & " 個"
    If LenB(Json.StringKey("notes")) Then Msg = Msg & vbLf & vbLf & "Excel に合わせて置き換えたもの:" & vbLf & Json.StringKey("notes")
    Debug.Print "[JsonToEntity] " & Replace(Msg, vbLf, " / ")
    PutJsonFileAsEntity = "OK " & Msg
End Function



'***************************************************************************************************
'                                   ■■■ JavaScript素材 ■■■
'***************************************************************************************************
'* 機能　　：コードエディターで実行する JavaScript です。JSON をセルの値(valuesAsJson の形)に置き換えて、アクティブなセルに書きます
'---------------------------------------------------------------------------------------------------
'* 引数　　：(JavaScript 側) fileName, jsonText, rootKey, emptyListText, emptyKeyText
'* 返り値　：(JavaScript 側) {ok, address, fileName, count: {entity, list}, notes} か {ok: false, message} の JSON 文字列
'---------------------------------------------------------------------------------------------------
'* 詳細説明：置き換えの決まり
'              オブジェクト → Entity(表示名は name / title / id の順に探し、無ければそのキー名)
'              配列         → リスト(n 行 1 列。要素が配列でも、そのままリストの中のリストになります)
'              文字・数値・真偽値・null → String / Double / Boolean / Empty
'            Excel が受け付けない形は、置き換えて件数を notes に残します(2026/12/09 に試した上限)
'              ・空の配列           → EmptyListText の文字(要素が 0 個のリストは置けない)
'              ・空のキー           → EmptyKeyText(プロパティ名は 1～255 文字)
'              ・256 文字以上のキー → 255 文字で切る
'              ・大文字・小文字だけが違うキー → 2 つ目から " (2)" などを付ける(Excel は同じキーとみなす)
'              ・32,768 文字以上の文字 → 32,767 文字で切る
'***************************************************************************************************
Private Function JS_PutJsonAsEntity() As String
    '確保数
    InitJSList(vbLf) = 58    '行数 - 1(JSList の上限)

    '本体コード
    SetJS = "async function (fileName, jsonText, rootKey, emptyListText, emptyKeyText) {"
    SetJS = "  var MAX_TEXT = 32767, MAX_KEY = 255;"
    SetJS = "  var count = { entity: 0, list: 0 }, fixes = { emptyList: 0, emptyKey: 0, longKey: 0, sameKey: 0, longText: 0 };"
    SetJS = "  function text(s) {"
    SetJS = "    s = String(s);"
    SetJS = "    if (s.length > MAX_TEXT) { fixes.longText++; s = s.slice(0, MAX_TEXT); }"
    SetJS = "    return { type: 'String', basicValue: s };"
    SetJS = "  }"
    SetJS = "  function keyName(k, used) {"
    SetJS = "    if (k === '') { fixes.emptyKey++; k = emptyKeyText; }"
    SetJS = "    if (k.length > MAX_KEY) { fixes.longKey++; k = k.slice(0, MAX_KEY); }"
    SetJS = "    var name = k, n = 1;"
    SetJS = "    while (used[name.toLowerCase()]) { n++; name = k.slice(0, MAX_KEY - 8) + ' (' + n + ')'; }"
    SetJS = "    if (n > 1) fixes.sameKey++;"
    SetJS = "    used[name.toLowerCase()] = true;"
    SetJS = "    return name;"
    SetJS = "  }"
    SetJS = "  function title(o, key) {"
    SetJS = "    var names = ['name', 'title', 'Name', 'Title', 'id', 'ID', 'Id'];"
    SetJS = "    for (var i = 0; i < names.length; i++) {"
    SetJS = "      var v = o[names[i]];"
    SetJS = "      if ((typeof v === 'string' && v !== '') || typeof v === 'number') return String(v).slice(0, MAX_TEXT);"
    SetJS = "    }"
    SetJS = "    return key;"
    SetJS = "  }"
    SetJS = "  function cell(v, key) {"
    SetJS = "    if (v === null) return { type: 'Empty', basicValue: '' };"
    SetJS = "    if (Array.isArray(v)) {"
    SetJS = "      if (!v.length) { fixes.emptyList++; return text(emptyListText); }"
    SetJS = "      count.list++;"
    SetJS = "      return { type: 'Array', elements: v.map(function (x) { return [cell(x, key)]; }) };"
    SetJS = "    }"
    SetJS = "    if (typeof v === 'object') {"
    SetJS = "      var props = {}, used = {};"
    SetJS = "      Object.keys(v).forEach(function (k) { props[keyName(k, used)] = cell(v[k], k); });"
    SetJS = "      count.entity++;"
    SetJS = "      return { type: 'Entity', text: title(v, key), properties: props };"
    SetJS = "    }"
    SetJS = "    if (typeof v === 'number') return { type: 'Double', basicValue: v };"
    SetJS = "    if (typeof v === 'boolean') return { type: 'Boolean', basicValue: v };"
    SetJS = "    return text(v);"
    SetJS = "  }"
    SetJS = "  try {"
    SetJS = "    var data = JSON.parse(jsonText.replace(/^\uFEFF/, ''));"
    SetJS = "    var root = (data && typeof data === 'object' && !Array.isArray(data)) ? cell(data, fileName) : (function () { var p = {}; p[rootKey] = cell(data, rootKey); count.entity++; return { type: 'Entity', text: '', properties: p }; })();"
    SetJS = "    root.text = fileName;"
    SetJS = "    return await Excel.run(async function (context) {"
    SetJS = "      var r = context.workbook.getActiveCell();"
    SetJS = "      r.valuesAsJson = [[root]];"
    SetJS = "      r.load('address');"
    SetJS = "      await context.sync();"
    SetJS = "      var labels = { emptyList: '空の配列 → ' + emptyListText, emptyKey: '空のキー → ' + emptyKeyText, longKey: '256 文字以上のキー → 255 文字で切った', sameKey: '大文字・小文字だけが違うキー → 番号を付けた', longText: '32,768 文字以上の文字 → 32,767 文字で切った' };"
    SetJS = "      var notes = Object.keys(fixes).filter(function (k) { return fixes[k] > 0; }).map(function (k) { return '・' + labels[k] + '(' + fixes[k] + ' 件)'; }).join('\n');"
    SetJS = "      return JSON.stringify({ ok: true, address: r.address, fileName: fileName, count: count, notes: notes });"
    SetJS = "    });"
    SetJS = "  } catch (e) {"
    SetJS = "    return JSON.stringify({ ok: false, message: (e instanceof SyntaxError ? 'JSON として読めません: ' : '') + String((e && e.message) || e) });"
    SetJS = "  }"
    SetJS = "}"

    '返却
    JS_PutJsonAsEntity = SetJS
End Function



'***************************************************************************************************
'                                   ■■■ 部品 ■■■
'***************************************************************************************************
'* 機能　　：UTF-8 のテキストファイルを読みます
'---------------------------------------------------------------------------------------------------
'* 詳細説明：CharacterCodeConversion.cls でバイト配列として読み、UTF-8 として VBA の文字列に戻します
'* 注意事項：先頭の BOM は文字として残ります(JS_PutJsonAsEntity の JavaScript で外します)
'***************************************************************************************************
Private Function ReadUtf8File(FilePath As String) As String
    Dim Pos As Long: Pos = InStrRev(FilePath, "\")
    Dim Converter As CharacterCodeConversion: Set Converter = New CharacterCodeConversion
    Converter.CodePage = CodePageParam.UTF8

    Dim Bytes() As Byte
    Bytes = Converter.BytesFromSavedFile(Left$(FilePath, Pos - 1), Mid$(FilePath, Pos + 1))
    ReadUtf8File = Converter.BytesToString(Bytes)
End Function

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
