VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ExcelDashboardCollection"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'***************************************************************************************************
'       Excel キャンバス(workbook.dashboards)を操作しやすくするためのラッパーClassです
'                           あくまでもAPI操作アシストのみ提供します
'***************************************************************************************************
'* 機能　　：Office.js(beta)の Excel.DashboardCollection(workbook.dashboards)を、同じ名前・同じ引数で呼べるようにしたものです。
'            1回の呼び出しが、そのまま1回の Excel.run(load と sync 込み)になります
'
'                Office.js                                       このClass
'            ・dashboards.getCount()                          → GetCount()                       As Long
'            ・dashboards.items                               → Items                            As Collection(ExcelDashboard)
'            ・dashboards.add(name, properties)               → Add(Name, Content, DataBindings, ContentType) As ExcelDashboard
'            ・dashboards.getItem(name)                       → GetItem(Name)                    As ExcelDashboard
'            ・dashboards.getItemAt(index)                    → GetItemAt(Index)                 As ExcelDashboard
'            ・dashboards.getItemOrNullObject(name)           → GetItemOrNullObject(Name)        As ExcelDashboard
'            ・workbook.getActiveDashboardOrNullObject()      → GetActiveDashboardOrNullObject() As ExcelDashboard
'              (Workbook のメンバーですが、キャンバスを返すので、ここに置いています)
'            ・(VBA 用)                                       → For Each Canvas In Dashboards(Items と同じものを回します)
'            ・(VBA 用)                                       → Dashboards("名前")(GetItem を既定メンバーにしています)
'
'            キャンバス1つ(Excel.Dashboard)の操作は、ExcelDashboard の方にあります
'---------------------------------------------------------------------------------------------------
'* 使い方　：Dim Dashboards As New ExcelDashboardCollection
'            Dashboards.Init CodeEditor        'ConnectCodeEditor などで取得済みの、コードエディターの CDPContext
'
'            With Dashboards.GetItemOrNullObject("Reactカンバン")
'                If Not .IsNullObject Then .Activate
'            End With
'
'            Dashboards("Reactカンバン").Activate                      'Worksheets("名前") と同じ書き方
'
'            Dim Canvas As ExcelDashboard
'            For Each Canvas In Dashboards
'                Debug.Print Canvas.Name
'            Next
'---------------------------------------------------------------------------------------------------
'* 詳細説明：・Office.js の properties(設定)は {"contentType", "content", "dataBindings": [{"name", "address"}]} の形です。
'              このClassでは、上の層の3つを引数にしています(Content / DataBindings / ContentType)。
'              ネストしている dataBindings だけは、Dictionary の配列で渡します(キーは "name" と "address")
'                  Dim Bindings(1) As Dictionary
'                  Set Bindings(0) = New Dictionary: Bindings(0).Add "name", "libs":  Bindings(0).Add "address", "LibraryJavaScript"
'                  Set Bindings(1) = New Dictionary: Bindings(1).Add "name", "tasks": Bindings(1).Add "address", "タスク"
'                  Dashboards.Add "Reactカンバン", Html, Bindings
'            ・省いた引数は、properties に入れずに渡します。Office.js 側の既定値(contentType は Html、dataBindings は [])になります
'            ・Office.js が例外を出したときは、VBA のエラーとして上げます。Err.Description は「コード: メッセージ」です
'              例：GetItem で無い名前 → "ItemNotFound: 要求されたリソースは存在しません。"
'            ・メンバー名と引数名は、Office.js と同じ綴りで、先頭だけ大文字にしています。VBA は大文字小文字を区別しないので、
'              dashboards.getItem("…") と書いても動きます(VBE が GetItem に直します)。
'              小文字で宣言すると、VBE がプロジェクト中の .Add / .Name / .Delete なども小文字に書き換えてしまうためです
'* 注意事項：・workbook.dashboards は、ドキュメントにも型定義にも載っていない beta の API です(2026/12/04 時点)
'            ・Add は、既にあるキャンバスやシートと同じ名前、シート名に使えない文字、長すぎる名前、空の名前のとき、
'              どれも InvalidArgument で失敗します(理由は返ってきません)
'            ・キャンバスの名前を変える API はありません
'***************************************************************************************************
Option Explicit



'***************************************************************************************************
'                                   ■■■ 各種定数 ■■■
'***************************************************************************************************
Private Const ThisClassName As String = "ExcelDashboardCollection"
Private Const ErrBase       As Long = vbObjectError + 5100    'このClassが上げるエラーの番号の起点



'***************************************************************************************************
'                                 ■■■ 各種クラス変数 ■■■
'***************************************************************************************************
Private m_dashboards    As CDPContext
Private m_enumItems     As Collection    'For Each の間、列挙中の Collection を生かしておく用(NewEnum)

'長いJavaScriptコードを扱いやすくするためのヘルパー変数
Private JSList()        As String
Private CurrentIndex    As Long
Private SetSplit        As String



'***************************************************************************************************
'                                   ■■■ 各種構造体 ■■■
'***************************************************************************************************
'---------------------------------------------------------------------------------------------------
' [ SECTION ] ContentType の種類
'---------------------------------------------------------------------------------------------------'
'1 から始めています。0(引数を省いたとき)は「指定なし」として、properties に contentType を入れません(Office.js 側で Html になる)
Public Enum ExcelDashboard_ContentType
    cHtml = 1
    cJavaScript
    cJsx
    cJsxWithTailwinds
End Enum



'***************************************************************************************************
'                       ■■■ Enum → 文字列 変換プロシージャ ■■■
'***************************************************************************************************
'---------------------------------------------------------------------------------------------------
' [ SECTION ]  ContentType の種類を文字列で返します。0(指定なし)のときは空文字。ExcelDashboard からも使います
'---------------------------------------------------------------------------------------------------
Friend Function EnumToStringExcelDashboard_ContentType(param As ExcelDashboard_ContentType) As String
    Select Case param
        Case ExcelDashboard_ContentType.cHtml:              EnumToStringExcelDashboard_ContentType = "Html"
        Case ExcelDashboard_ContentType.cJavaScript:        EnumToStringExcelDashboard_ContentType = "JavaScript"
        Case ExcelDashboard_ContentType.cJsx:               EnumToStringExcelDashboard_ContentType = "Jsx"
        Case ExcelDashboard_ContentType.cJsxWithTailwinds:  EnumToStringExcelDashboard_ContentType = "JsxWithTailwinds"
    End Select
End Function



'***************************************************************************************************
'                                   ■■■ 初期化 ■■■
'***************************************************************************************************
'* 機能　　：操作に使う、コードエディター(Office.js があるページ)の CDPContext を預けます
'***************************************************************************************************
Friend Sub Init(CodeEditor As CDPContext)
    Set m_dashboards = CodeEditor
End Sub



'***************************************************************************************************
'                         ■■■ Excel.DashboardCollection - API ■■■
'***************************************************************************************************
'* 機能　　：キャンバスの数を返します(dashboards.getCount())
'***************************************************************************************************
Public Function GetCount() As Long
    GetCount = CLng(CallApi("getCount", JS_GetCount()).NumberKey("value"))
End Function

'***************************************************************************************************
'* 機能　　：すべてのキャンバスを、ExcelDashboard の Collection で返します(dashboards.items)
'***************************************************************************************************
Public Property Get Items() As Collection
    Dim NameList As BiDiCDPJConv: Set NameList = CallApi("items", JS_Items()).NodeKey("value")
    Dim List As Collection: Set List = New Collection

    Dim i As Long
    For i = 0 To NameList.Count - 1
        List.Add NewDashboard(NameList.StringAt(i))
    Next
    Set Items = List
End Property

'***************************************************************************************************
'* 機能　　：For Each Canvas In Dashboards と書けるようにするための列挙子です(VB_UserMemId = -4)
'---------------------------------------------------------------------------------------------------
'* 詳細説明：・Items の Collection の列挙子を返しています。For Each のたびに、Office.js へ1回問い合わせます
'            ・Collection はクラス変数(m_enumItems)に持たせています。Items.[_NewEnum] とその場で返すと、
'              NewEnum を抜けたときに Collection が解放され、For Each がエラーなしで1回も回りません
'            ・VB_UserMemId / VB_MemberFlags の属性は、VBE の画面では書けません。この .cls を取り込んだときだけ効きます
'              (VB_MemberFlags = "40" で、オブジェクト ブラウザーには出さないようにしています)
'* 注意事項：直接は呼ばないでください
'***************************************************************************************************
Public Function NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
Attribute NewEnum.VB_MemberFlags = "40"
    Set m_enumItems = Items
    Set NewEnum = m_enumItems.[_NewEnum]
End Function

'***************************************************************************************************
'* 機能　　：キャンバスを作ります(dashboards.add(name, properties))
'---------------------------------------------------------------------------------------------------
'* 引数　　：Name           キャンバスの名前(シート見出しに出る名前)
'            Content        properties.content      キャンバスの中身(HTML)。必須
'            DataBindings   properties.dataBindings データ連携。Dictionary の配列(各要素のキーは "name" と "address")。
'                                                   省くと、データ連携なし
'            ContentType    properties.contentType  cHtml / cJavaScript / cJsx / cJsxWithTailwinds。
'                                                   省くと properties に入れず、Office.js 側で Html になります
'                                                   (2026/12/04 時点で、Excel が表示できるのは Html だけです)
'---------------------------------------------------------------------------------------------------
'* 注意事項：既にあるキャンバスやシートと同じ名前、シート名に使えない文字、長すぎる名前、空の名前、Content が空のときは、
'            どれも InvalidArgument のエラーになります
'***************************************************************************************************
Public Function Add(Name As String, content As String, Optional dataBindings As Variant, Optional contentType As ExcelDashboard_ContentType) As ExcelDashboard
    Set Add = NewDashboard(CallApi("add", JS_Add(), Name, BuildProperties("add", content, dataBindings, EnumToStringExcelDashboard_ContentType(contentType))).StringKey("value"))
End Function

'***************************************************************************************************
'* 機能　　：名前でキャンバスを取ります。無ければエラー(ItemNotFound)です(dashboards.getItem(name))
'---------------------------------------------------------------------------------------------------
'* 詳細説明：既定メンバー(VB_UserMemId = 0)にしてあるので、Worksheets("名前") と同じく Dashboards("名前") とも書けます
'            (属性は、この .cls を取り込んだときだけ効きます)
'* 注意事項：受け取るのは名前だけです。Dashboards(1) のように番号を渡すと、"1" という名前を探して ItemNotFound になります。
'            番号で取るときは GetItemAt(0 から数える)を使ってください
'***************************************************************************************************
Public Function GetItem(Name As String) As ExcelDashboard
Attribute GetItem.VB_UserMemId = 0
    Set GetItem = NewDashboard(CallApi("getItem", JS_GetItem(), Name).StringKey("value"))
End Function

'***************************************************************************************************
'* 機能　　：何番目かでキャンバスを取ります。0 から数えます(dashboards.getItemAt(index))
'* 注意事項：並びは、作った順とは限りません(後から作ったものが、途中に入ることがありました)
'***************************************************************************************************
Public Function GetItemAt(Index As Long) As ExcelDashboard
    Set GetItemAt = NewDashboard(CallApi("getItemAt", JS_GetItemAt(), Index).StringKey("value"))
End Function

'***************************************************************************************************
'* 機能　　：名前でキャンバスを取ります。無ければ IsNullObject が True のものを返します(dashboards.getItemOrNullObject(name))
'***************************************************************************************************
Public Function GetItemOrNullObject(Name As String) As ExcelDashboard
    Set GetItemOrNullObject = FromResult(CallApi("getItemOrNullObject", JS_GetItemOrNullObject(), Name))
End Function



'***************************************************************************************************
'                         ■■■ Excel.Workbook(キャンバスに関わるもの) ■■■
'***************************************************************************************************
'* 機能　　：いま前面にあるキャンバスを返します。無ければ IsNullObject が True のものを返します
'            (workbook.getActiveDashboardOrNullObject())
'***************************************************************************************************
Public Function GetActiveDashboardOrNullObject() As ExcelDashboard
    Set GetActiveDashboardOrNullObject = FromResult(CallApi("getActiveDashboardOrNullObject", JS_GetActiveDashboardOrNullObject()))
End Function



'***************************************************************************************************
'                                ■■■ 内部用 ■■■
'***************************************************************************************************
'* 機能　　：Office.js の呼び出し1回分です。ExcelDashboard からも使います
'---------------------------------------------------------------------------------------------------
'* 返り値　：結果の JSON(BiDiCDPJConv)。{"ok": true, "found": 値があるか, "value": 値}
'* 引数　　：Op             操作の名前(Office.js のメンバー名と同じ)。エラーの Source に使います
'            FunctionJs     実行する JavaScript(JS_xxx の返り値)
'            Values         JavaScript の関数に、前から順に渡す引数(name / index / propertiesJson など)
'---------------------------------------------------------------------------------------------------
'* 注意事項：Office.js が例外を出したとき({"ok": false, …})は、エラーを上げます
'***************************************************************************************************
Friend Function CallApi(Op As String, FunctionJs As String, ParamArray Values() As Variant) As BiDiCDPJConv
    If m_dashboards Is Nothing Then Err.Raise ErrBase, ThisClassName & "." & Op, "NotInitialized: Init で、コードエディターの CDPContext を渡してください"

    '1. コードエディターの Office.js で実行
    '   引数があるときは Runtime.callFunctionOn の arguments で渡し、無いときはそのまま呼ぶ
    Dim result
    If UBound(Values) >= 0 Then
        Dim args() As Dictionary: ReDim args(UBound(Values))
        Dim i As Long
        For i = 0 To UBound(Values)
            Set args(i) = Arg(Values(i))
        Next
        CDPHelpers.SetVar(result) = m_dashboards.jsEval(FunctionJs, objectArguments:=args, awaitPromise:=True)
    Else
        CDPHelpers.SetVar(result) = m_dashboards.jsEval("(" & FunctionJs & ")()", awaitPromise:=True)
    End If
    If IsError(result) Then Err.Raise ErrBase + 1, ThisClassName & "." & Op, "JavaScriptError: " & m_dashboards.LastJavaScriptException.Stringify

    '2. Office.js の例外は、VBA のエラーにする
    Dim Json As BiDiCDPJConv: Set Json = BiDiCDPJConv.Parse(CStr(result))
    If Not Json.BoolKey("ok") Then Err.Raise ErrBase + 2, ThisClassName & "." & Op, Json.StringKey("code") & ": " & Json.StringKey("message")
    Set CallApi = Json
End Function

'***************************************************************************************************
'* 機能　　：引数から、Office.js の properties(JSON の文字列)を組み立てます。ExcelDashboard からも使います
'---------------------------------------------------------------------------------------------------
'* 詳細説明：省いた引数(ContentType が空、DataBindings が省略)は、properties に入れません
'* 注意事項：DataBindings が Dictionary の配列でないときは、エラー(InvalidArgument)を上げます
'***************************************************************************************************
Friend Function BuildProperties(Op As String, content As String, Optional dataBindings As Variant, Optional contentType As String) As String
    Dim Props As Dictionary: Set Props = New Dictionary
    If Len(contentType) Then Props.Add "contentType", contentType
    Props.Add "content", content

    If Not IsMissing(dataBindings) Then
        If Not IsArray(dataBindings) Then Err.Raise ErrBase + 3, ThisClassName & "." & Op, "InvalidArgument: DataBindings は Dictionary の配列で渡してください"
        Dim i As Long
        For i = LBound(dataBindings) To UBound(dataBindings)
            If Not IsObject(dataBindings(i)) Then Err.Raise ErrBase + 3, ThisClassName & "." & Op, "InvalidArgument: DataBindings(" & i & ") が Dictionary ではありません"
            If Not TypeOf dataBindings(i) Is Dictionary Then Err.Raise ErrBase + 3, ThisClassName & "." & Op, "InvalidArgument: DataBindings(" & i & ") が Dictionary ではありません"
        Next
        Props.Add "dataBindings", dataBindings
    End If

    BuildProperties = BiDiCDPJConv.StringifyValue(Props)
End Function

'***************************************************************************************************
'* 機能　　：OrNullObject 系の結果から、ExcelDashboard を作ります
'***************************************************************************************************
Private Function FromResult(Json As BiDiCDPJConv) As ExcelDashboard
    If Json.BoolKey("found") Then
        Set FromResult = NewDashboard(Json.StringKey("value"))
    Else
        Set FromResult = NewDashboard(vbNullString, True)
    End If
End Function

'***************************************************************************************************
'* 機能　　：ExcelDashboard を作ります
'***************************************************************************************************
Private Function NewDashboard(DashboardName As String, Optional NullObject As Boolean) As ExcelDashboard
    Dim Canvas As ExcelDashboard: Set Canvas = New ExcelDashboard
    Canvas.Init Me, DashboardName, NullObject
    Set NewDashboard = Canvas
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
'                ■■■ Office.js を呼ぶ JavaScript(API ごとに1つ) ■■■
'***************************************************************************************************
'* 詳細説明：・どれも async function (引数…) { … } の関数宣言です。CallApi に渡して、コードエディターで実行します
'            ・結果は、次のどちらかの JSON 文字列で返します
'                成功  {"ok": true, "found": 値があるか, "value": 値}
'                失敗  {"ok": false, "code": Office.js のエラーコード, "message": メッセージ}
'            ・ExcelDashboard の分(properties / updateProperties / activate / delete)は、ExcelDashboard にあります
'***************************************************************************************************
'* 機能　　：workbook.dashboards.getCount() を呼びます
'***************************************************************************************************
Private Function JS_GetCount() As String
    InitJSList(vbLf) = 11    '行数 - 1(JSList の上限)
    SetJS = "async function () {"
    SetJS = "    // workbook.dashboards.getCount()"
    SetJS = "    try {"
    SetJS = "        return await Excel.run(async (context) => {"
    SetJS = "            const n = context.workbook.dashboards.getCount();"
    SetJS = "            await context.sync();"
    SetJS = "            return JSON.stringify({ ok: true, found: true, value: n.value });"
    SetJS = "        });"
    SetJS = "    } catch (e) {"
    SetJS = "        return JSON.stringify({ ok: false, code: String((e && e.code) || 'JavaScriptError'), message: String((e && e.message) || e) });"
    SetJS = "    }"
    SetJS = "}"
    JS_GetCount = SetJS
End Function

'***************************************************************************************************
'* 機能　　：workbook.dashboards.items を読みます(名前の配列で返します)
'***************************************************************************************************
Private Function JS_Items() As String
    InitJSList(vbLf) = 12    '行数 - 1(JSList の上限)
    SetJS = "async function () {"
    SetJS = "    // workbook.dashboards.items(名前の配列で返す)"
    SetJS = "    try {"
    SetJS = "        return await Excel.run(async (context) => {"
    SetJS = "            const ds = context.workbook.dashboards;"
    SetJS = "            ds.load('items/name');"
    SetJS = "            await context.sync();"
    SetJS = "            return JSON.stringify({ ok: true, found: true, value: ds.items.map((d) => d.name) });"
    SetJS = "        });"
    SetJS = "    } catch (e) {"
    SetJS = "        return JSON.stringify({ ok: false, code: String((e && e.code) || 'JavaScriptError'), message: String((e && e.message) || e) });"
    SetJS = "    }"
    SetJS = "}"
    JS_Items = SetJS
End Function

'***************************************************************************************************
'* 機能　　：workbook.dashboards.add(name, properties) を呼びます(作ったキャンバスの名前を返します)
'* 引数　　：name, propertiesJson(properties の JSON 文字列)
'***************************************************************************************************
Private Function JS_Add() As String
    InitJSList(vbLf) = 12    '行数 - 1(JSList の上限)
    SetJS = "async function (name, propertiesJson) {"
    SetJS = "    // workbook.dashboards.add(name, properties)"
    SetJS = "    try {"
    SetJS = "        return await Excel.run(async (context) => {"
    SetJS = "            const d = context.workbook.dashboards.add(name, JSON.parse(propertiesJson));"
    SetJS = "            d.load('name');"
    SetJS = "            await context.sync();"
    SetJS = "            return JSON.stringify({ ok: true, found: true, value: d.name });"
    SetJS = "        });"
    SetJS = "    } catch (e) {"
    SetJS = "        return JSON.stringify({ ok: false, code: String((e && e.code) || 'JavaScriptError'), message: String((e && e.message) || e) });"
    SetJS = "    }"
    SetJS = "}"
    JS_Add = SetJS
End Function

'***************************************************************************************************
'* 機能　　：workbook.dashboards.getItem(name) を呼びます(キャンバスの名前を返します)
'* 引数　　：name
'***************************************************************************************************
Private Function JS_GetItem() As String
    InitJSList(vbLf) = 12    '行数 - 1(JSList の上限)
    SetJS = "async function (name) {"
    SetJS = "    // workbook.dashboards.getItem(name)"
    SetJS = "    try {"
    SetJS = "        return await Excel.run(async (context) => {"
    SetJS = "            const d = context.workbook.dashboards.getItem(name);"
    SetJS = "            d.load('name');"
    SetJS = "            await context.sync();"
    SetJS = "            return JSON.stringify({ ok: true, found: true, value: d.name });"
    SetJS = "        });"
    SetJS = "    } catch (e) {"
    SetJS = "        return JSON.stringify({ ok: false, code: String((e && e.code) || 'JavaScriptError'), message: String((e && e.message) || e) });"
    SetJS = "    }"
    SetJS = "}"
    JS_GetItem = SetJS
End Function

'***************************************************************************************************
'* 機能　　：workbook.dashboards.getItemAt(index) を呼びます(キャンバスの名前を返します)
'* 引数　　：index
'***************************************************************************************************
Private Function JS_GetItemAt() As String
    InitJSList(vbLf) = 12    '行数 - 1(JSList の上限)
    SetJS = "async function (index) {"
    SetJS = "    // workbook.dashboards.getItemAt(index)"
    SetJS = "    try {"
    SetJS = "        return await Excel.run(async (context) => {"
    SetJS = "            const d = context.workbook.dashboards.getItemAt(index);"
    SetJS = "            d.load('name');"
    SetJS = "            await context.sync();"
    SetJS = "            return JSON.stringify({ ok: true, found: true, value: d.name });"
    SetJS = "        });"
    SetJS = "    } catch (e) {"
    SetJS = "        return JSON.stringify({ ok: false, code: String((e && e.code) || 'JavaScriptError'), message: String((e && e.message) || e) });"
    SetJS = "    }"
    SetJS = "}"
    JS_GetItemAt = SetJS
End Function

'***************************************************************************************************
'* 機能　　：workbook.dashboards.getItemOrNullObject(name) を呼びます(無ければ found が false)
'* 引数　　：name
'***************************************************************************************************
Private Function JS_GetItemOrNullObject() As String
    InitJSList(vbLf) = 12    '行数 - 1(JSList の上限)
    SetJS = "async function (name) {"
    SetJS = "    // workbook.dashboards.getItemOrNullObject(name)"
    SetJS = "    try {"
    SetJS = "        return await Excel.run(async (context) => {"
    SetJS = "            const d = context.workbook.dashboards.getItemOrNullObject(name);"
    SetJS = "            d.load('name');"
    SetJS = "            await context.sync();"
    SetJS = "            return JSON.stringify({ ok: true, found: !d.isNullObject, value: d.isNullObject ? null : d.name });"
    SetJS = "        });"
    SetJS = "    } catch (e) {"
    SetJS = "        return JSON.stringify({ ok: false, code: String((e && e.code) || 'JavaScriptError'), message: String((e && e.message) || e) });"
    SetJS = "    }"
    SetJS = "}"
    JS_GetItemOrNullObject = SetJS
End Function

'***************************************************************************************************
'* 機能　　：workbook.getActiveDashboardOrNullObject() を呼びます(無ければ found が false)
'***************************************************************************************************
Private Function JS_GetActiveDashboardOrNullObject() As String
    InitJSList(vbLf) = 12    '行数 - 1(JSList の上限)
    SetJS = "async function () {"
    SetJS = "    // workbook.getActiveDashboardOrNullObject()"
    SetJS = "    try {"
    SetJS = "        return await Excel.run(async (context) => {"
    SetJS = "            const d = context.workbook.getActiveDashboardOrNullObject();"
    SetJS = "            d.load('name');"
    SetJS = "            await context.sync();"
    SetJS = "            return JSON.stringify({ ok: true, found: !d.isNullObject, value: d.isNullObject ? null : d.name });"
    SetJS = "        });"
    SetJS = "    } catch (e) {"
    SetJS = "        return JSON.stringify({ ok: false, code: String((e && e.code) || 'JavaScriptError'), message: String((e && e.message) || e) });"
    SetJS = "    }"
    SetJS = "}"
    JS_GetActiveDashboardOrNullObject = SetJS
End Function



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
