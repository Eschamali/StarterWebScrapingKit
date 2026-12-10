VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ExcelDashboard"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'***************************************************************************************************
'       Excel キャンバス1つ(Excel.Dashboard)を操作しやすくするためのラッパーClassです
'                           あくまでもAPI操作アシストのみ提供します
'***************************************************************************************************
'* 機能　　：Office.js(beta)の Excel.Dashboard を、同じ名前・同じ引数で呼べるようにしたものです。
'            ExcelDashboardCollection の Add / GetItem / GetItemAt / GetItemOrNullObject / Items などから受け取って使います
'
'                Office.js                                   このClass
'            ・dashboard.name                             → Name                          As String(読み取り専用)
'            ・dashboard.properties                       → Properties                    As BiDiCDPJConv(読み取り専用)
'            ・dashboard.updateProperties(properties)     → UpdateProperties(Content, DataBindings, ContentType)
'            ・dashboard.activate()                       → Activate()
'            ・dashboard.delete()                         → Delete()
'            ・dashboard.isNullObject                     → IsNullObject                  As Boolean
'---------------------------------------------------------------------------------------------------
'* 使い方　：Dim Canvas As ExcelDashboard
'            Set Canvas = Dashboards.GetItem("Reactカンバン")
'            Debug.Print Canvas.Properties.StringKey("contentType")      'Html
'            Canvas.Activate
'---------------------------------------------------------------------------------------------------
'* 詳細説明：・このClassが持っているのは名前だけです。Properties などを読むたびに、Office.js へ問い合わせます
'            ・Properties は {"contentType", "content", "dataBindings": [{"name", "address"}]} の形です(型名の @odata.type は外してあります)
'* 注意事項：・UpdateProperties は、Office.js と同じく設定を丸ごと置き換えます。DataBindings を省くと、データ連携が外れます
'            ・Properties で読み戻した contentType は、Jsx で作ったものでも Html と返ってきました。当てにしないでください
'            ・Delete の後も、このClassは名前を持ったままです。その後に呼ぶと、ItemNotFound のエラーになります
'            ・IsNullObject が True のときに Name 以外を呼ぶと、エラー(NullObject)になります
'***************************************************************************************************
Option Explicit



Private Const ThisClassName As String = "ExcelDashboard"
Private Const ErrNullObject As Long = vbObjectError + 5103    'IsNullObject のものを操作したとき

Private m_parent As ExcelDashboardCollection
Private m_name   As String
Private m_isNull As Boolean

'JavaScript を組み立てる用(InitJSList / SetJS)
Private JSList()        As String
Private CurrentIndex    As Long
Private SetSplit        As String



'***************************************************************************************************
'* 機能　　：ExcelDashboardCollection から呼ばれて、操作に使うものを受け取ります
'***************************************************************************************************
Friend Sub Init(Parent As ExcelDashboardCollection, DashboardName As String, NullObject As Boolean)
    Set m_parent = Parent
    m_name = DashboardName
    m_isNull = NullObject
End Sub



'***************************************************************************************************
'                                ■■■ Excel.Dashboard ■■■
'***************************************************************************************************
'* 機能　　：キャンバスの名前です(dashboard.name)。IsNullObject のときは空文字
'***************************************************************************************************
Public Property Get Name() As String
    Name = m_name
End Property

'***************************************************************************************************
'* 機能　　：キャンバスが見つからなかったときに True です(dashboard.isNullObject)
'***************************************************************************************************
Public Property Get IsNullObject() As Boolean
    IsNullObject = m_isNull
End Property

'***************************************************************************************************
'* 機能　　：キャンバスの設定を返します(dashboard.properties)
'---------------------------------------------------------------------------------------------------
'* 返り値　：{"contentType": "Html", "content": HTML, "dataBindings": [{"name": キー, "address": 範囲}]}
'* 使い方　：Canvas.Properties.StringKey("content")                       'HTML
'            Canvas.Properties.NodeKey("dataBindings").Stringify          'データ連携の JSON
'***************************************************************************************************
Public Property Get Properties() As BiDiCDPJConv
    EnsureNotNull "properties"
    Set Properties = m_parent.CallApi("properties", JS_Properties(), m_name).NodeKey("value")
End Property

'***************************************************************************************************
'* 機能　　：キャンバスの設定を書き換えます(dashboard.updateProperties(properties))
'---------------------------------------------------------------------------------------------------
'* 引数　　：Content        properties.content      キャンバスの中身(HTML)。必須
'            DataBindings   properties.dataBindings データ連携。Dictionary の配列(各要素のキーは "name" と "address")
'            ContentType    properties.contentType  cHtml / cJavaScript / cJsx / cJsxWithTailwinds(ExcelDashboard_ContentType)。
'                                                   省くと properties に入れず、Office.js 側で Html になります
'---------------------------------------------------------------------------------------------------
'* 注意事項：設定を丸ごと置き換えます。DataBindings を省くと、データ連携が外れます(Office.js のまま)
'***************************************************************************************************
Public Sub UpdateProperties(content As String, Optional dataBindings As Variant, Optional contentType As ExcelDashboard_ContentType)
    EnsureNotNull "updateProperties"
    m_parent.CallApi "updateProperties", JS_UpdateProperties(), m_name, m_parent.BuildProperties("updateProperties", content, dataBindings, m_parent.EnumToStringExcelDashboard_ContentType(contentType))
End Sub

'***************************************************************************************************
'* 機能　　：キャンバスを前面に出します(dashboard.activate())
'***************************************************************************************************
Public Sub Activate()
    EnsureNotNull "activate"
    m_parent.CallApi "activate", JS_Activate(), m_name
End Sub

'***************************************************************************************************
'* 機能　　：キャンバスを削除します(dashboard.delete())
'* 注意事項：元に戻せません
'***************************************************************************************************
Public Sub Delete()
    EnsureNotNull "delete"
    m_parent.CallApi "delete", JS_Delete(), m_name
End Sub



'***************************************************************************************************
'                                ■■■ 内部用 ■■■
'***************************************************************************************************
'* 機能　　：IsNullObject のものを操作しようとしたら、エラーを上げます
'***************************************************************************************************
Private Sub EnsureNotNull(Op As String)
    If m_isNull Then Err.Raise ErrNullObject, ThisClassName & "." & Op, "NullObject: キャンバスが見つからなかったので、操作できません"
End Sub



'***************************************************************************************************
'                ■■■ Office.js を呼ぶ JavaScript(API ごとに1つ) ■■■
'***************************************************************************************************
'* 詳細説明：・どれも async function (引数…) { … } の関数宣言です。CallApi に渡して、コードエディターで実行します
'            ・結果は、次のどちらかの JSON 文字列で返します
'                成功  {"ok": true, "found": 値があるか, "value": 値}
'                失敗  {"ok": false, "code": Office.js のエラーコード, "message": メッセージ}
'            ・ExcelDashboardCollection の分(getCount / items / add / getItem …)は、ExcelDashboardCollection にあります
'***************************************************************************************************
'* 機能　　：dashboard.properties を読みます(型名の @odata.type は外して返します)
'* 引数　　：name
'***************************************************************************************************
Private Function JS_Properties() As String
    InitJSList(vbLf) = 14    '行数 - 1(JSList の上限)
    SetJS = "async function (name) {"
    SetJS = "    // dashboard.properties(型名の @odata.type は外して、そのまま updateProperties に渡せる形にする)"
    SetJS = "    try {"
    SetJS = "        return await Excel.run(async (context) => {"
    SetJS = "            const d = context.workbook.dashboards.getItem(name);"
    SetJS = "            d.load('properties');"
    SetJS = "            await context.sync();"
    SetJS = "            const p = d.properties;"
    SetJS = "            const value = { contentType: p.contentType, content: p.content, dataBindings: (p.dataBindings || []).map((b) => ({ name: b.name, address: b.address })) };"
    SetJS = "            return JSON.stringify({ ok: true, found: true, value: value });"
    SetJS = "        });"
    SetJS = "    } catch (e) {"
    SetJS = "        return JSON.stringify({ ok: false, code: String((e && e.code) || 'JavaScriptError'), message: String((e && e.message) || e) });"
    SetJS = "    }"
    SetJS = "}"
    JS_Properties = SetJS
End Function

'***************************************************************************************************
'* 機能　　：dashboard.updateProperties(properties) を呼びます
'* 引数　　：name, propertiesJson(properties の JSON 文字列)
'***************************************************************************************************
Private Function JS_UpdateProperties() As String
    InitJSList(vbLf) = 11    '行数 - 1(JSList の上限)
    SetJS = "async function (name, propertiesJson) {"
    SetJS = "    // dashboard.updateProperties(properties)"
    SetJS = "    try {"
    SetJS = "        return await Excel.run(async (context) => {"
    SetJS = "            context.workbook.dashboards.getItem(name).updateProperties(JSON.parse(propertiesJson));"
    SetJS = "            await context.sync();"
    SetJS = "            return JSON.stringify({ ok: true, found: false, value: null });"
    SetJS = "        });"
    SetJS = "    } catch (e) {"
    SetJS = "        return JSON.stringify({ ok: false, code: String((e && e.code) || 'JavaScriptError'), message: String((e && e.message) || e) });"
    SetJS = "    }"
    SetJS = "}"
    JS_UpdateProperties = SetJS
End Function

'***************************************************************************************************
'* 機能　　：dashboard.activate() を呼びます
'* 引数　　：name
'***************************************************************************************************
Private Function JS_Activate() As String
    InitJSList(vbLf) = 11    '行数 - 1(JSList の上限)
    SetJS = "async function (name) {"
    SetJS = "    // dashboard.activate()"
    SetJS = "    try {"
    SetJS = "        return await Excel.run(async (context) => {"
    SetJS = "            context.workbook.dashboards.getItem(name).activate();"
    SetJS = "            await context.sync();"
    SetJS = "            return JSON.stringify({ ok: true, found: false, value: null });"
    SetJS = "        });"
    SetJS = "    } catch (e) {"
    SetJS = "        return JSON.stringify({ ok: false, code: String((e && e.code) || 'JavaScriptError'), message: String((e && e.message) || e) });"
    SetJS = "    }"
    SetJS = "}"
    JS_Activate = SetJS
End Function

'***************************************************************************************************
'* 機能　　：dashboard.delete() を呼びます
'* 引数　　：name
'***************************************************************************************************
Private Function JS_Delete() As String
    InitJSList(vbLf) = 11    '行数 - 1(JSList の上限)
    SetJS = "async function (name) {"
    SetJS = "    // dashboard.delete()"
    SetJS = "    try {"
    SetJS = "        return await Excel.run(async (context) => {"
    SetJS = "            context.workbook.dashboards.getItem(name).delete();"
    SetJS = "            await context.sync();"
    SetJS = "            return JSON.stringify({ ok: true, found: false, value: null });"
    SetJS = "        });"
    SetJS = "    } catch (e) {"
    SetJS = "        return JSON.stringify({ ok: false, code: String((e && e.code) || 'JavaScriptError'), message: String((e && e.message) || e) });"
    SetJS = "    }"
    SetJS = "}"
    JS_Delete = SetJS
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
