Attribute VB_Name = "Demo_WebView2Shape"
'***************************************************************************************************
'          自作の HTML を、Excel のシートの上に「HTML の図形」として差し込む Demo です(Office.js 経由)
'
'   PowerPoint の対話型スライドと同じ部品(Copilot の Content Block アドイン)を、Excel のシートに置きます。
'   HTML の図形が 1 つ載ったシートを、コードエディターのページの JavaScript で xlsx(無圧縮の zip)に組み、
'   Office.js の workbook.insertWorksheetsFromBase64 で差し込みます(VBA の Sheets.Add の Type 引数と同じことを、Office.js で行います)
'
'       ・差し込み先は、コードエディターを開いているブックです(マクロを書いたブックでも、アクティブブックでもありません)
'       ・新しいシートとして入ります。今あるシートの好きな場所に置く方法は、Office.js にはありません
'         (この図形は Office.js から見ると Unsupported で、shape.copyTo が InvalidOperation になります)
'       ・描画されるのは、デスクトップ版の Excel for Microsoft 365 だけです(2026/12/14 時点)。
'         Web 版の Excel では「この機能のカタログ サーバーに接続できませんでした」と出て、描画されません
'       ・HTML からセルは読めず、書けません。見せるだけの図形です(キャンバスのデータ連携はありません)
'       ・必要なもの: CharacterCodeConversion.cls(Demo_HTMLファイルを図形シートとして追加 だけ)
'***************************************************************************************************
Option Explicit



'***************************************************************************************************
'                                   ■■■ 接続設定 ■■■
'***************************************************************************************************
'Desktop版用設定
Private Const OpenDesktopExcelDebugPort As Long = 9222                          '`0`にすると、`DevToolsActivePort`ファイル接続モードとして機能します
Private Const AddinWebView2Path         As String = "\Microsoft\Office\16.0\Wef\webview2\2\1"



'***************************************************************************************************
'                                   ■■■ 図形の設定 ■■■
'***************************************************************************************************
Private Const ShapeWidth    As Double = 480         '図形の幅(ポイント)。図形は B2 に置きます
Private Const ShapeHeight   As Double = 320         '図形の高さ(ポイント)
Private Const FitToShape    As Boolean = True       'True: html と body を図形いっぱい(100vw × 100vh)にする CSS を足す



'***************************************************************************************************
'                 ■■■ 長いJavaScriptコードを見やすくするためのヘルパー変数 ■■■
'***************************************************************************************************
Private JSList()        As String
Private CurrentIndex    As Long
Private SetSplit        As String



'***************************************************************************************************
'                                   ■■■ 接続儀式 ■■■
'***************************************************************************************************
'* 機能　　：Desktop版用。デバッグポートを開ける環境変数を適用した状態で、コードエディターを起動させます
'---------------------------------------------------------------------------------------------------
'* 注意事項：・現状、初回起動時はこれを2回、叩かないとうまくいかないようです
'            ・WebView2 を一度片付けて起動し直すため、開いていた作業ウィンドウやキャンバス・HTML の図形の表示も読み直されます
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
'                                   ■■■ Demo ■■■
'***************************************************************************************************
'* 機能　　：このモジュールの中に書いた小さな HTML を、HTML の図形が 1 つ載ったシートとして差し込みます
'***************************************************************************************************
Sub Demo_HTML図形シートを追加()
    '1. コードエディタpageへ接続
    Dim CodeEditor As CDPContext
    Set CodeEditor = ConnectCodeEditor(UseWeb:=False)     'Web版Excelでは描画されません(差し込むことはできます)
    If CodeEditor Is Nothing Then MsgBox "コードエディタへの接続の確認ができませんでした", vbCritical, "HTML の図形": Exit Sub

    '2. 差し込む
    InsertHtmlShapeSheet CodeEditor, SampleHtml(), "HTML図形", "VBAから差し込んだHTML図形"

    '3. CDP切断
    CodeEditor.ThisCDPBrowser.DisconnectCDP
End Sub

'***************************************************************************************************
'* 機能　　：HTML ファイル(UTF-8)を選んで、HTML の図形が 1 つ載ったシートとして差し込みます
'---------------------------------------------------------------------------------------------------
'* 機能説明：拡張子を除いたファイル名を、シートと図形の名前にします(シートの名前は 31 文字を超える分を切ります)
'***************************************************************************************************
Sub Demo_HTMLファイルを図形シートとして追加()
    '1. HTML ファイルを選んで読む
    Dim HtmlPath As Variant
    HtmlPath = Application.GetOpenFilename("HTML ファイル (*.html;*.htm),*.html;*.htm", , "差し込む HTML ファイルを選んでください")
    If VarType(HtmlPath) = vbBoolean Then Exit Sub

    Dim Converter As New CharacterCodeConversion
    Dim Bytes() As Byte: Bytes = Converter.BytesFromSavedFile(Left$(HtmlPath, InStrRev(HtmlPath, "\") - 1), Mid$(HtmlPath, InStrRev(HtmlPath, "\") + 1))
    Dim Html As String: Html = Converter.BytesToString(Bytes)

    Dim Name As String: Name = Mid$(HtmlPath, InStrRev(HtmlPath, "\") + 1)
    If InStrRev(Name, ".") > 0 Then Name = Left$(Name, InStrRev(Name, ".") - 1)

    '2. コードエディタpageへ接続
    Dim CodeEditor As CDPContext
    Set CodeEditor = ConnectCodeEditor(UseWeb:=False)     'Web版Excelでは描画されません(差し込むことはできます)
    If CodeEditor Is Nothing Then MsgBox "コードエディタへの接続の確認ができませんでした", vbCritical, "HTML の図形": Exit Sub

    '3. 差し込む
    InsertHtmlShapeSheet CodeEditor, Html, Left$(Name, 31), Name

    '4. CDP切断
    CodeEditor.ThisCDPBrowser.DisconnectCDP
End Sub



'***************************************************************************************************
'                            ■■■ プライベートメソッド ■■■
'***************************************************************************************************
'* 機能　　：HTML の図形が 1 つ載ったシートを、Office.js で差し込みます
'---------------------------------------------------------------------------------------------------
'* 返り値　：差し込めたら True
'* 引数　　：CodeEditor  コードエディターのページ
'            Html        HTML(<!DOCTYPE html> から </html> まで)
'            SheetName   シートの名前。同じ名前があると、Excel が「名前 (2)」のように付け直します
'            ShapeName   図形の名前(代替テキストにも使います)
'---------------------------------------------------------------------------------------------------
'* 機能説明：・可変の値は、すべて Runtime.callFunctionOn の arguments で渡します(HTML のエスケープを気にしなくて済みます)
'            ・結果は {"ok": true, "sheet": 入ったシートの名前, "shape": 図形の名前, ...} の JSON で返ってきます
'***************************************************************************************************
Private Function InsertHtmlShapeSheet(CodeEditor As CDPContext, Html As String, SheetName As String, ShapeName As String) As Boolean
    '1. 引数を、Runtime.callFunctionOn の arguments の形にする
    Dim Args(5) As Dictionary
    Set Args(0) = Arg(Html)
    Set Args(1) = Arg(SheetName)
    Set Args(2) = Arg(ShapeName)
    Set Args(3) = Arg(ShapeWidth)
    Set Args(4) = Arg(ShapeHeight)
    Set Args(5) = Arg(FitToShape)

    '2. 実行(Excel.run は Promise を返すので、awaitPromise で完了まで待つ)
    Dim Result As Variant
    CDPHelpers.SetVar(Result) = CodeEditor.jsEval(JS_InsertHtmlShapeSheet(), objectArguments:=Args, awaitPromise:=True)
    Debug.Print "[HTML の図形] " & Result

    '3. 結果を見る
    Dim Json As BiDiCDPJConv: Set Json = BiDiCDPJConv.Parse(CStr(Result))
    If Json.BoolKey("ok") Then
        InsertHtmlShapeSheet = True
    Else
        MsgBox "差し込めませんでした" & vbLf & Json.StringKey("code") & ": " & Json.StringKey("message"), vbExclamation, "HTML の図形"
    End If
End Function

'***************************************************************************************************
'* 機能　　：Runtime.callFunctionOn の arguments の1要素({"value": 値})を作ります
'***************************************************************************************************
Private Function Arg(Value As Variant) As Dictionary
    Dim Item As Dictionary: Set Item = New Dictionary
    Item.Add "value", Value
    Set Arg = Item
End Function



'***************************************************************************************************
'                         ■■■ Office.js を呼ぶ JavaScript ■■■
'***************************************************************************************************
'* 機能　　：HTML の図形が 1 つ載ったシートを xlsx に組み、workbook.insertWorksheetsFromBase64 で差し込みます
'* 引数　　：html, sheetName, shapeName, width, height, fitToShape
'---------------------------------------------------------------------------------------------------
'* 詳細説明：・図形の正体は、Bing マップなどと同じコンテンツ アドインです。アドインは PowerPoint の対話型スライドと同じ
'              Copilot の Content Block(fa000000210)を借り、その設定値(contentBlockHtml)に HTML を JSON の文字列として入れます
'            ・xlsx は、部品を並べて CRC32 を付けただけの無圧縮の zip です
'            ・図形の位置・大きさ・名前は、差し込んだ後に Office.js の shape で直します
'***************************************************************************************************
Private Function JS_InsertHtmlShapeSheet() As String
    InitJSList(vbLf) = 117    '行数 - 1(JSList の上限)
    SetJS = "async function (html, sheetName, shapeName, width, height, fitToShape) {"
    SetJS = "    // HTML の図形(Copilot の Content Block アドイン)が 1 つ載ったシートを xlsx に組み、insertWorksheetsFromBase64 で差し込む"
    SetJS = "    try {"
    SetJS = "        const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';"
    SetJS = "        const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';"
    SetJS = "        const WE = 'http://schemas.microsoft.com/office/webextensions/webextension/2010/11';"
    SetJS = "        const SS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';"
    SetJS = "        const OD = 'application/vnd.openxmlformats-officedocument.';"
    SetJS = "        const PNG = 'iVBORw0KGgoAAAANSUhEUgAAABAAAAAJCAIAAAC0SDtlAAAAEklEQVR4nGN4RiJgGNUwKDQAAGLbhDAsRAhbAAAAAElFTkSuQmCC';"
    SetJS = "        const esc = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/""/g, '&quot;')"
    SetJS = "            .replace(/\r/g, '&#xD;').replace(/\n/g, '&#xA;').replace(/\t/g, '&#x9;');"
    SetJS = "        const xml = (...s) => '<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>\r\n' + s.join('');"
    SetJS = "        const rels = (...r) => xml('<Relationships xmlns=""' + PR + '"">', ...r.map((x, i) => '<Relationship Id=""rId' + (i + 1) + '"" ' + x + '/>'), '</Relationships>');"
    SetJS = ""
    SetJS = "        // 1. HTML を整える(fitToShape: html と body を図形いっぱいにする CSS を足す)"
    SetJS = "        let body = String(html).replace(/^\uFEFF/, '');"
    SetJS = "        if (fitToShape) {"
    SetJS = "            const css = '<style>html,body{width:100vw!important;height:100vh!important}</style>';"
    SetJS = "            const head = body.search(/<\/head>/i);"
    SetJS = "            const at = head >= 0 ? head : Math.max(body.search(/<body/i), 0);"
    SetJS = "            body = body.slice(0, at) + css + body.slice(at);"
    SetJS = "        }"
    SetJS = ""
    SetJS = "        // 2. 部品を並べる(図形は B2:I20。差し込んだ後に位置と大きさを直す)"
    SetJS = "        const cNvPr = '<xdr:cNvPr id=""2"" name=""' + esc(shapeName) + '"" descr=""' + esc(shapeName) + '""/>';"
    SetJS = "        const drawing = xml("
    SetJS = "            '<xdr:wsDr xmlns:xdr=""http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing""',"
    SetJS = "            ' xmlns:a=""http://schemas.openxmlformats.org/drawingml/2006/main""><xdr:twoCellAnchor>',"
    SetJS = "            '<xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>',"
    SetJS = "            '<xdr:to><xdr:col>9</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>20</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>',"
    SetJS = "            '<mc:AlternateContent xmlns:mc=""http://schemas.openxmlformats.org/markup-compatibility/2006"">',"
    SetJS = "            '<mc:Choice xmlns:we=""' + WE + '"" Requires=""we""><xdr:graphicFrame macro=""""><xdr:nvGraphicFramePr>' + cNvPr,"
    SetJS = "            '<xdr:cNvGraphicFramePr><a:graphicFrameLocks noGrp=""1""/></xdr:cNvGraphicFramePr></xdr:nvGraphicFramePr>',"
    SetJS = "            '<xdr:xfrm><a:off x=""0"" y=""0""/><a:ext cx=""0"" cy=""0""/></xdr:xfrm><a:graphic><a:graphicData uri=""' + WE + '"">',"
    SetJS = "            '<we:webextensionref xmlns:we=""' + WE + '"" xmlns:r=""' + R + '"" r:id=""rId2""/></a:graphicData></a:graphic>',"
    SetJS = "            '</xdr:graphicFrame></mc:Choice>',"
    SetJS = "            '<mc:Fallback><xdr:pic><xdr:nvPicPr>' + cNvPr + '<xdr:cNvPicPr/></xdr:nvPicPr>',"
    SetJS = "            '<xdr:blipFill><a:blip xmlns:r=""' + R + '"" r:embed=""rId1""/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>',"
    SetJS = "            '<xdr:spPr><a:prstGeom prst=""rect""><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic></mc:Fallback>',"
    SetJS = "            '</mc:AlternateContent><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>');"
    SetJS = "        const webextension = xml("
    SetJS = "            '<we:webextension xmlns:we=""' + WE + '"" id=""{' + crypto.randomUUID().toUpperCase() + '}"">',"
    SetJS = "            '<we:reference id=""fa000000210"" version=""1.0.0.0"" store=""en-US"" storeType=""sdxcatalog""/><we:alternateReferences/>',"
    SetJS = "            '<we:properties><we:property name=""contentBlockHtml"" value=""' + esc(JSON.stringify(body)) + '""/>',"
    SetJS = "            '<we:property name=""contentBlockInitialState"" value=""' + esc(JSON.stringify('{}')) + '""/></we:properties>',"
    SetJS = "            '<we:bindings/><we:snapshot xmlns:r=""' + R + '"" r:embed=""rId1""/></we:webextension>');"
    SetJS = "        const types = xml("
    SetJS = "            '<Types xmlns=""http://schemas.openxmlformats.org/package/2006/content-types"">',"
    SetJS = "            '<Default Extension=""rels"" ContentType=""application/vnd.openxmlformats-package.relationships+xml""/>',"
    SetJS = "            '<Default Extension=""xml"" ContentType=""application/xml""/><Default Extension=""png"" ContentType=""image/png""/>',"
    SetJS = "            '<Override PartName=""/xl/workbook.xml"" ContentType=""' + OD + 'spreadsheetml.sheet.main+xml""/>',"
    SetJS = "            '<Override PartName=""/xl/worksheets/sheet1.xml"" ContentType=""' + OD + 'spreadsheetml.worksheet+xml""/>',"
    SetJS = "            '<Override PartName=""/xl/drawings/drawing1.xml"" ContentType=""' + OD + 'drawing+xml""/>',"
    SetJS = "            '<Override PartName=""/xl/webextensions/webextension1.xml"" ContentType=""application/vnd.ms-office.webextension+xml""/>',"
    SetJS = "            '</Types>');"
    SetJS = "        const parts = ["
    SetJS = "            ['[Content_Types].xml', types],"
    SetJS = "            ['_rels/.rels', rels('Type=""' + R + '/officeDocument"" Target=""xl/workbook.xml""')],"
    SetJS = "            ['xl/workbook.xml', xml('<workbook xmlns=""' + SS + '"" xmlns:r=""' + R + '""><sheets><sheet name=""' + esc(sheetName) + '"" sheetId=""1"" r:id=""rId1""/></sheets></workbook>')],"
    SetJS = "            ['xl/_rels/workbook.xml.rels', rels('Type=""' + R + '/worksheet"" Target=""worksheets/sheet1.xml""')],"
    SetJS = "            ['xl/worksheets/sheet1.xml', xml('<worksheet xmlns=""' + SS + '"" xmlns:r=""' + R + '""><sheetData/><drawing r:id=""rId1""/></worksheet>')],"
    SetJS = "            ['xl/worksheets/_rels/sheet1.xml.rels', rels('Type=""' + R + '/drawing"" Target=""../drawings/drawing1.xml""')],"
    SetJS = "            ['xl/drawings/drawing1.xml', drawing],"
    SetJS = "            ['xl/drawings/_rels/drawing1.xml.rels', rels('Type=""' + R + '/image"" Target=""../media/image1.png""',"
    SetJS = "                'Type=""http://schemas.microsoft.com/office/2011/relationships/webextension"" Target=""../webextensions/webextension1.xml""')],"
    SetJS = "            ['xl/webextensions/webextension1.xml', webextension],"
    SetJS = "            ['xl/webextensions/_rels/webextension1.xml.rels', rels('Type=""' + R + '/image"" Target=""../media/image1.png""')],"
    SetJS = "            ['xl/media/image1.png', Uint8Array.from(atob(PNG), (c) => c.charCodeAt(0))],"
    SetJS = "        ];"
    SetJS = ""
    SetJS = "        // 3. 無圧縮の zip に組む(CRC32 を計算して並べるだけ)"
    SetJS = "        const table = new Uint32Array(256).map((_, n) => {"
    SetJS = "            let c = n;"
    SetJS = "            for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1;"
    SetJS = "            return c >>> 0;"
    SetJS = "        });"
    SetJS = "        const crc32 = (b) => { let c = 0xFFFFFFFF; for (const x of b) c = table[(c ^ x) & 255] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; };"
    SetJS = "        const enc = new TextEncoder(), locals = [], centrals = [];"
    SetJS = "        let offset = 0;"
    SetJS = "        for (const [name, data] of parts) {"
    SetJS = "            const n = enc.encode(name), d = typeof data === 'string' ? enc.encode(data) : data, crc = crc32(d);"
    SetJS = "            const h = new DataView(new ArrayBuffer(30)), ch = new DataView(new ArrayBuffer(46));"
    SetJS = "            h.setUint32(0, 0x04034B50, true); h.setUint16(4, 20, true); h.setUint16(6, 0x800, true); h.setUint16(12, 0x21, true);"
    SetJS = "            h.setUint32(14, crc, true); h.setUint32(18, d.length, true); h.setUint32(22, d.length, true); h.setUint16(26, n.length, true);"
    SetJS = "            ch.setUint32(0, 0x02014B50, true); ch.setUint16(4, 20, true); ch.setUint16(6, 20, true); ch.setUint16(8, 0x800, true);"
    SetJS = "            ch.setUint16(14, 0x21, true); ch.setUint32(16, crc, true); ch.setUint32(20, d.length, true); ch.setUint32(24, d.length, true);"
    SetJS = "            ch.setUint16(28, n.length, true); ch.setUint32(42, offset, true);"
    SetJS = "            locals.push(new Uint8Array(h.buffer), n, d);"
    SetJS = "            centrals.push(new Uint8Array(ch.buffer), n);"
    SetJS = "            offset += 30 + n.length + d.length;"
    SetJS = "        }"
    SetJS = "        const end = new DataView(new ArrayBuffer(22));"
    SetJS = "        end.setUint32(0, 0x06054B50, true); end.setUint16(8, parts.length, true); end.setUint16(10, parts.length, true);"
    SetJS = "        end.setUint32(12, centrals.reduce((s, b) => s + b.length, 0), true); end.setUint32(16, offset, true);"
    SetJS = "        const zip = new Uint8Array(await new Blob([...locals, ...centrals, new Uint8Array(end.buffer)]).arrayBuffer());"
    SetJS = "        let bin = '';"
    SetJS = "        for (let i = 0; i < zip.length; i += 0x8000) bin += String.fromCharCode(...zip.subarray(i, i + 0x8000));"
    SetJS = ""
    SetJS = "        // 4. 差し込んで、図形の位置・大きさを整える"
    SetJS = "        return await Excel.run(async (context) => {"
    SetJS = "            const wb = context.workbook;"
    SetJS = "            const ids = wb.insertWorksheetsFromBase64(btoa(bin), { positionType: Excel.WorksheetPositionType.end });"
    SetJS = "            await context.sync();"
    SetJS = "            const sheet = wb.worksheets.getItem(ids.value[0]);"
    SetJS = "            const shape = sheet.shapes.getItemAt(0);"
    SetJS = "            const cell = sheet.getRange('B2');"
    SetJS = "            cell.load('left,top');"
    SetJS = "            await context.sync();"
    SetJS = "            shape.left = cell.left; shape.top = cell.top; shape.width = width; shape.height = height;"
    SetJS = "            sheet.activate();"
    SetJS = "            sheet.load('name'); shape.load('name,width,height');"
    SetJS = "            await context.sync();"
    SetJS = "            return JSON.stringify({ ok: true, sheet: sheet.name, shape: shape.name, width: shape.width, height: shape.height });"
    SetJS = "        });"
    SetJS = "    } catch (e) {"
    SetJS = "        return JSON.stringify({ ok: false, code: String((e && e.code) || 'JavaScriptError'), message: String((e && e.message) || e) });"
    SetJS = "    }"
    SetJS = "}"
    JS_InsertHtmlShapeSheet = SetJS
End Function



'***************************************************************************************************
'                                   ■■■ html素材 ■■■
'***************************************************************************************************
'* 機能　　：Demo 用の小さな HTML を返します(タブの切り替え)
'***************************************************************************************************
Private Function SampleHtml() As String
    Dim H As String
    H = H & "<!DOCTYPE html><html lang='ja'><head><meta charset='utf-8'>" & vbLf
    H = H & "<style>" & vbLf
    H = H & "html,body{margin:0;background:#0f172a;color:#e2e8f0;font-family:'Yu Gothic UI','Segoe UI',sans-serif}" & vbLf
    H = H & "main{box-sizing:border-box;height:100%;display:grid;grid-template-rows:auto auto 1fr;gap:16px;padding:24px 28px}" & vbLf
    H = H & "h1{margin:0;font-size:24px}" & vbLf
    H = H & "nav{display:flex;gap:10px}" & vbLf
    H = H & "button{font:inherit;font-size:15px;padding:6px 16px;border-radius:999px;border:1px solid #475569;background:#1e293b;color:#e2e8f0;cursor:pointer}" & vbLf
    H = H & "button[aria-selected=true]{background:#38bdf8;border-color:#38bdf8;color:#0f172a}" & vbLf
    H = H & "section{background:#1e293b;border-radius:14px;padding:20px;font-size:16px;line-height:1.7}" & vbLf
    H = H & "</style></head><body><main>" & vbLf
    H = H & "<h1>Office.js から差し込んだ HTML の図形</h1>" & vbLf
    H = H & "<nav role='tablist'><button role='tab' data-i='0'>しくみ</button><button role='tab' data-i='1'>手順</button><button role='tab' data-i='2'>注意</button></nav>" & vbLf
    H = H & "<section id='card' role='tabpanel' aria-live='polite'></section>" & vbLf
    H = H & "</main><script>(function(){" & vbLf
    H = H & "var cards=[" & vbLf
    H = H & "'この図形は、Bing マップなどと同じコンテンツ アドインです。PowerPoint の対話型スライドと同じ部品(Content Block)が、自作の HTML を描いています。'," & vbLf
    H = H & "'コードエディターのページの JavaScript で、この図形が載ったシートを xlsx に組み、Office.js の insertWorksheetsFromBase64 で差し込みました。'," & vbLf
    H = H & "'HTML からセルは読めず、書けません。見せるだけの図形です。描画には Microsoft のサーバーのページを使うので、オフラインでは描かれません。']" & vbLf
    H = H & "var tabs=document.querySelectorAll('button'),card=document.getElementById('card');" & vbLf
    H = H & "function show(i){tabs.forEach(function(t,j){t.setAttribute('aria-selected',String(i===j));});card.textContent=cards[i];}" & vbLf
    H = H & "tabs.forEach(function(t){t.addEventListener('click',function(){show(Number(t.dataset.i));});});" & vbLf
    H = H & "show(0);" & vbLf
    H = H & "})();</script></body></html>"
    SampleHtml = H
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
