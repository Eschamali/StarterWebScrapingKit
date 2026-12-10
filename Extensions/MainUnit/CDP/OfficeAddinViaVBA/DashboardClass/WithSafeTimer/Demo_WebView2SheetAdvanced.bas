Attribute VB_Name = "Demo_WebView2SheetAdvanced"
'***************************************************************************************************
'               Excel キャンバス(workbook.dashboards)操作を学ぶDemoです
'   こちらは、双方向処理を考慮した高度な処理版です。Excel 側には、書き込みを受け付ける`dashboard-writeback.js`がありますが現時点では
'   まだ非対応なので、先行でこのVBA×CDPを橋渡し役として、双方向処理を再現します。
'
'       `ExcelDashboardCollection.cls/ExcelDashboard.cls`をインポートし更新層として、`SafeTimer`ライブラリも導入してください
'       (SafeTimer.cls / LibTimers.bas / TimerForm.frm と、橋渡し役の exCDP_DashCanvasBridge.cls)
'***************************************************************************************************
Option Explicit



'***************************************************************************************************
'                                   ■■■ 接続設定 ■■■
'***************************************************************************************************
Private Const DashDebugPort As Long = 9222                              'CDPポート
Private Const ConnectBookName As String = "WebView2OnWorkSheet.xlsx"    'サンプルデータを置くブック名先 ※CDP接続先と一致させるように



'***************************************************************************************************
'                    ■■■ 長いhtmlコードを見やすくするためのヘルパー変数 ■■■
'***************************************************************************************************
Private htmlList()      As String
Private CurrentIndex    As Long
Private SetSplit        As String



'***************************************************************************************************
'                                ■■■ キャンバスと表の名前 ■■■
'***************************************************************************************************
Private Const SurveyCanvasName  As String = "アンケート"           'アンケートの WebView2ワークシート名
Private Const SurveySheet       As String = "アンケート回答"       '回答テーブルを置くシート名
Private Const SurveyTable       As String = "SurveyAnswers"        '回答テーブル名(データ連携キー answers)

Private Const KanbanCanvasName  As String = "Reactカンバン"        'カンバンの WebView2ワークシート名
Private Const TasksSheet        As String = "タスク"               'タスク表を置くシート名
Private Const TasksTable        As String = "タスク"               'タスク表のテーブル名(データ連携キー tasks)

Private Const LibSheet          As String = "LibraryJavaScript"    'ライブラリ表を置くシート名
Private Const LibTable          As String = "LibraryJavaScript"    'ライブラリ表のテーブル名(データ連携キー libs。列は ToolName / JavaScriptStr)
Private Const LibReact          As String = "https://cdnjs.cloudflare.com/ajax/libs/react/18.3.1/umd/react.production.min.js"
Private Const LibReactDom       As String = "https://cdnjs.cloudflare.com/ajax/libs/react-dom/18.3.1/umd/react-dom.production.min.js"
Private Const LibHtm            As String = "https://cdn.jsdelivr.net/npm/htm@3.1.1/dist/htm.umd.js"
Private Const LibDnd            As String = "https://cdn.jsdelivr.net/npm/@hello-pangea/dnd@16.6.0/dist/dnd.min.js"



'***************************************************************************************************
'                                  ■■■ 動作中の橋渡し ■■■
'***************************************************************************************************
'同じコードエディターへの接続は1つにしたいので、橋渡しも1つだけ動かします(次を始めると、前のは止めます)
Private RunningBridge   As exCDP_DashCanvasBridge



'***************************************************************************************************
'                                   ■■■ 接続儀式 ■■■
'***************************************************************************************************
'* 機能　　：Desktop版用。デバッグポートを開ける環境変数を適用した状態で、コードエディターを起動させます
'---------------------------------------------------------------------------------------------------
'* 注意事項：・現状、初回起動時はこれを2回、叩かないとうまくいかないようです
'            ・WebView2 を一度片付けて起動し直すため、開いていた作業ウィンドウやキャンバスの表示も読み直されます
'***************************************************************************************************
Private Sub Dash_CodeEditorInit()
    '1. Portを開ける環境変数を適用
    Dim WebView2Debug As CDPCoreViaWebSocket: Set WebView2Debug = New CDPCoreViaWebSocket
    WebView2Debug.EnsureWebView2DebugPort = DashDebugPort

    '2. WebView2をクリーン処理させるパスを指定する
    Dim DropWebView2 As WebView2Host: Set DropWebView2 = New WebView2Host
    BrowserCapabilities.Set_UserDataDirName = Environ("LOCALAPPDATA") & "\Microsoft\Office\16.0\Wef\webview2\2\1"
    DropWebView2.Init BrowserCapabilities, 0
    DropWebView2.cleanUpSessions
    Set BrowserCapabilities = Nothing

    '3. コードエディタを、遅延起動
    CommandBars.ExecuteMso "CreateInEditor"
End Sub

'***************************************************************************************************
'* 機能　　：起動済みの「コードエディター」に接続します
'---------------------------------------------------------------------------------------------------
'* 返り値　：コードエディターのページ(CDPContext)。見つからない・接続できないときは Nothing
'* 引数　　：WebMode        True:Web版Excel　False:Desktop版Excel　省略時は False(Desktop版Excel)
'---------------------------------------------------------------------------------------------------
'* 詳細説明：Desktop版で DashDebugPort を指定しているときは、そのポートの /json/version から接続します。
'            それ以外(Web版、ポート 0)は、DevToolsActivePort ファイルからポートを探して接続します
'* 注意事項：・同じ相手に ConnectCodeEditor し直すと、前の接続は閉じられます。橋渡しの動作中に別の Demo を動かすと、
'              橋渡しの接続が切れます(橋渡しは次の回でつなぎ直します)
'            ・使い終わったら、`CodeEditor.ThisCDPBrowser.DisconnectCDP`で切断してください
'***************************************************************************************************
Private Function ConnectCodeEditor(Optional WebMode As Boolean) As CDPContext
    '1. 探す目印となるUserNameを指定
    If WebMode Then
        'Web版の場合、普段使いとして、「User Data」とする
        BrowserCapabilities.Set_UserDataDirName = "User Data"
    Else
        'DesktopExcelの場合は、内部で使ってる「UserDataDir」の絶対パスを指定
        '※お使いの環境によっては違う場合があるためその場合は、調整が必要です
        BrowserCapabilities.Set_UserDataDirName = Environ("LOCALAPPDATA") & "\Microsoft\Office\16.0\Wef\webview2\2\1\EBWebView"
    End If
    Dim UserName As String: UserName = BrowserCapabilities.Set_UserDataDirName

    '2. WebSocketで接続
    Dim WebSocketCDP As CDPCoreViaWebSocket: Set WebSocketCDP = New CDPCoreViaWebSocket
    If Not WebMode And DashDebugPort > 0 Then
        Set BrowserCapabilities = Nothing
        WebSocketCDP.AutoConnectBrowserCDP UserName, DashDebugPort
    Else
        WebSocketCDP.AutoConnectDevToolsActivePort BrowserCapabilities
    End If

    '3. WebSocketモードとして設定し、再接続情報を`reattach`メソッドに渡す
    ReattachOptions.Set_WebSocketMode(WebSocketCDP) = UserName
    Dim WebSocketChromium As CDPBrowser: Set WebSocketChromium = New CDPBrowser
    WebSocketChromium.reattach ReattachOptions

    '4. モードに応じて、`Office.js`がある場所(コードエディター)を特定させる
    If WebMode Then
        Set ConnectCodeEditor = WebSocketChromium.getTab(Url:="index.html#/edit", SearchTypeID:=kFrame)
    Else
        Set ConnectCodeEditor = WebSocketChromium.getTab(Url:="$$$$16#/edit")
    End If
    Exit Function

Failed:
    Debug.Print "[ConnectCodeEditor] 接続できませんでした: " & Err.description
    WebSocketChromium.DisconnectCDP
    Set ConnectCodeEditor = Nothing
End Function



'***************************************************************************************************
'                      ■■■ 双方向(WebView2ワークシート → ワークシート)Demo ■■■
'***************************************************************************************************
'* 機能　　：アンケートの WebView2ワークシートを作り、回答を回答テーブルへ書き込む橋渡しを始めます
'---------------------------------------------------------------------------------------------------
'* 詳細説明：1. 回答テーブル(SurveySheet / SurveyTable)がなければ作る
'            2. アンケートの WebView2ワークシートを作る(あれば中身を置き換える)。データ連携キー「answers」に回答テーブルをつなぐ
'            3. 橋渡しを始める
'            → キャンバスで「回答する」を押すと、すぐ回答テーブルに行が増え、キャンバスの集計も更新されます
'* 注意事項：・終わったら「WebView2ワークシート橋渡し停止」で止めてください
'            ・橋渡しの動作中に、ほかの Demo(コードエディターへの接続)を動かすと、橋渡しの接続が切れて止まります
'***************************************************************************************************
Sub アンケートhtml挿入と橋渡し開始()
    '0. 動いている橋渡しがあれば止める
    WebView2ワークシート橋渡し停止

    '1. コードエディタpageへ接続
    Dim キャンバステスト As CDPContext
    Set キャンバステスト = ConnectCodeEditor
    If キャンバステスト Is Nothing Then MsgBox "コードエディタへの接続の確認ができませんでした", vbCritical, "Excel interactive-canvas": Exit Sub

    '2. 接続したpageを`workbook.dashboards`API操作アシスト用Classへ預ける
    Dim ExcelDashbords As New ExcelDashboardCollection
    ExcelDashbords.Init キャンバステスト


    '3. 回答テーブルを用意する(列は、キャンバスの送信待ちの行と同じ並び)
    SampleDataGeneraterForSurvey Workbooks(ConnectBookName)

    '4. 紐づけ情報をセット
    Dim Bindings(0) As Dictionary: Set Bindings(0) = New Dictionary
    Bindings(0).Add "name", "answers": Bindings(0).Add "address", SurveyTable   '`name`は、html素材に合わせるように

    '5. WebView2ワークシートを作る(あれば置き換える)
    PutWebView2Sheet ExcelDashbords, SurveyCanvasName, Html_Survey, Bindings

    '6. 橋渡しを始める(#dash=survey のキャンバス → 回答テーブルの末尾に追加)。接続は橋渡しに預けます
    StartBridge キャンバステスト, "survey", SurveyTable, False
End Sub

'***************************************************************************************************
'* 機能　　：React のカンバンの WebView2ワークシートを作り、カードの動きをタスク表へ書き戻す橋渡しを始めます
'---------------------------------------------------------------------------------------------------
'* 詳細説明：1. ライブラリ表(LibTable)に react / react-dom / htm / dnd が無ければ、URL から取ってきて置く
'               (取ってくるのはコードエディターのページです。一度置けば、ブックに保存されます)
'            2. タスク表(TasksSheet / TasksTable)がなければ、サンプルを作る
'            3. カンバンの WebView2ワークシートを作る(あれば中身を置き換える)。
'               データ連携キー「libs」にライブラリ表、「tasks」にタスク表をつなぐ
'            4. 橋渡しを始める(キャンバスの差分を拾って、タスク表の同じ ID の行を上書きする)
'            → カードをドラッグすると、すぐタスク表の「状態」「並び」が変わります。
'              逆に、タスク表のセルを書き換えると、カードが動きます
'* 注意事項：・終わったら「WebView2ワークシート橋渡し停止」で止めてください
'            ・ライブラリのライセンスは、配布する前に各自で確認してください
'***************************************************************************************************
Sub Reactカンバンhtml挿入と橋渡し開始()
    '0. 動いている橋渡しがあれば止める
    WebView2ワークシート橋渡し停止

    '1. コードエディタpageへ接続
    Dim キャンバステスト As CDPContext
    Set キャンバステスト = ConnectCodeEditor
    If キャンバステスト Is Nothing Then MsgBox "コードエディタへの接続の確認ができませんでした", vbCritical, "Excel interactive-canvas": Exit Sub

    '2. 接続したpageを`workbook.dashboards`API操作アシスト用Classへ預ける
    Dim ExcelDashbords As New ExcelDashboardCollection
    ExcelDashbords.Init キャンバステスト


    '3. ライブラリ表に、足りないライブラリを置く
    Dim LibNames As Variant, LibUrls As Variant, i As Long
    LibNames = Array("react", "react-dom", "htm", "dnd")
    LibUrls = Array(LibReact, LibReactDom, LibHtm, LibDnd)
    For i = LBound(LibNames) To UBound(LibNames)
        If Not PutLibrary(キャンバステスト, Workbooks(ConnectBookName), CStr(LibNames(i)), CStr(LibUrls(i))) Then
            MsgBox "ライブラリを置けませんでした：" & LibNames(i), vbCritical, "Excel interactive-canvas"
            キャンバステスト.ThisCDPBrowser.DisconnectCDP: Exit Sub
        End If
    Next

    '4. タスク表を用意する
    SampleDataGeneraterForKanban Workbooks(ConnectBookName)

    '5. 紐づけ情報をセット
    Dim Bindings(1) As Dictionary
    Set Bindings(0) = New Dictionary: Bindings(0).Add "name", "libs": Bindings(0).Add "address", LibTable     '`name`は、html素材に合わせるように
    Set Bindings(1) = New Dictionary: Bindings(1).Add "name", "tasks": Bindings(1).Add "address", TasksTable

    '6. WebView2ワークシートを作る(あれば置き換える)
    PutWebView2Sheet ExcelDashbords, KanbanCanvasName, Html_ReactKanban, Bindings

    '7. 橋渡しを始める(#dash=kanban のキャンバス → タスク表を ID で上書き)。接続は橋渡しに預けます
    StartBridge キャンバステスト, "kanban", TasksTable, True
End Sub

'***************************************************************************************************
'* 機能　　：動いている橋渡しを止めて、コードエディターへの接続を切ります(動いていなければ何もしません)
'***************************************************************************************************
Sub WebView2ワークシート橋渡し停止()
    If RunningBridge Is Nothing Then Exit Sub
    RunningBridge.StopBridge
    Set RunningBridge = Nothing
End Sub

'***************************************************************************************************
'* 機能　　：WebView2ワークシートを作ります。同じ名前があれば、中身とデータ連携を置き換えます。最後に前面に出します
'---------------------------------------------------------------------------------------------------
'* 注意事項：キャンバスは、一度表示しないと中身(iframe)が読み込まれず、橋渡しから見つけられません。そのため前面に出しています
'***************************************************************************************************
Private Sub PutWebView2Sheet(ExcelDashbords As ExcelDashboardCollection, SheetName As String, Html As String, Bindings As Variant)
    Dim WebView2Sheet As ExcelDashboard
    Set WebView2Sheet = ExcelDashbords.GetItemOrNullObject(SheetName)
    If WebView2Sheet.IsNullObject Then
        Set WebView2Sheet = ExcelDashbords.Add(SheetName, Html, Bindings)
    Else
        WebView2Sheet.UpdateProperties Html, Bindings
    End If
    WebView2Sheet.Activate
End Sub

'***************************************************************************************************
'* 機能　　：橋渡し(exCDP_DashCanvasBridge)を始めて、RunningBridge に持たせます
'---------------------------------------------------------------------------------------------------
'* 引数　　：CodeEditor     コードエディター。この接続は橋渡しに預け、止めるときに切ります
'            CanvasId       キャンバスの html が location.hash に入れている「dash=名前」の名前
'            TableName      書き込むテーブル名
'            UpsertById     True:1列目の ID で上書き(無ければ追加)　False:末尾に追加
'***************************************************************************************************
Private Sub StartBridge(CodeEditor As CDPContext, CanvasId As String, TableName As String, UpsertById As Boolean)
    Set RunningBridge = New exCDP_DashCanvasBridge
    RunningBridge.Init CodeEditor
    If Not RunningBridge.StartBridge(CanvasId, TableName, UpsertById) Then
        MsgBox "橋渡しを始められませんでした(イミディエイト ウィンドウを見てください)", vbCritical, "Excel interactive-canvas"
        WebView2ワークシート橋渡し停止
    End If
End Sub



'***************************************************************************************************
'                                   ■■■ html素材 ■■■
'***************************************************************************************************
'* 機能　　：かんたん社内アンケート。左が回答フォーム、右が集計(回答数・平均満足度・分布・部署別・最近のひとこと)です
'---------------------------------------------------------------------------------------------------
'* データ連携：answers  回答テーブル(テーブル名。見出しを除いた本体)
'              列：回答日時, 名前, 部署, 満足度, 気に入った機能, コメント
'* 詳細説明：・「回答する」を押すと、まず Excel 本来の書き戻し(setDataBindingValue の addRecord)を試し、
'              だめなら送信待ちの箱に積みます(2026/12/03 時点では、Desktop版・Web版とも必ず箱に積まれます)
'            ・箱に積んだら、外(VBA の橋渡し)へ行を渡します。window.__dashNotify に {"id": "survey", "rows": 行の2次元配列} の
'              JSON を渡します。この関数は、橋渡し(exCDP_DashCanvasBridge)が Runtime.addBinding で足します。
'              無ければ箱に残しておき、1秒ごとに渡し直します
'            ・箱は、外から window.__takeOutbox() で取り出せます(行の2次元配列の JSON 文字列。取り出すと空になる)
'            ・状態は window.__surveyState() で JSON として見られます
'***************************************************************************************************
Private Function Html_Survey() As String
    InitHtmlList(vbLf) = 174    '行数 - 1(JSList の上限)
    Html_Survey_Part1
    Html_Survey_Part2
    Html_Survey = SetHtml
End Function
Private Sub Html_Survey_Part1()
    SetHtml = "<!DOCTYPE html>"
    SetHtml = "<html lang=""ja"">"
    SetHtml = "<head>"
    SetHtml = "<meta charset=""utf-8"">"
    SetHtml = "<title>かんたん社内アンケート</title>"
    SetHtml = "<style>"
    SetHtml = "*{box-sizing:border-box}"
    SetHtml = "html,body{margin:0;background:#f1f5f9;color:#0f172a;font-family:""Segoe UI"",""Meiryo"",sans-serif}"
    SetHtml = ".wrap{display:grid;grid-template-columns:minmax(300px,420px) 1fr;gap:20px;padding:24px;min-height:760px}"
    SetHtml = ".card{background:#fff;border-radius:14px;box-shadow:0 2px 10px rgba(15,23,42,.08);padding:20px 22px}"
    SetHtml = "h1{margin:0 0 4px;font-size:22px;color:#0369a1}"
    SetHtml = ".sub{font-size:13px;color:#64748b;margin-bottom:16px}"
    SetHtml = "label{display:block;font-size:13px;font-weight:600;margin:14px 0 6px;color:#334155}"
    SetHtml = "input[type=text],select,textarea{width:100%;padding:9px 10px;border:1px solid #cbd5e1;border-radius:8px;font:inherit;background:#fff}"
    SetHtml = "textarea{height:80px;resize:vertical}"
    SetHtml = ".stars{display:flex;gap:6px}"
    SetHtml = ".stars button{flex:1;padding:8px 0;border:1px solid #cbd5e1;border-radius:8px;background:#fff;font-size:20px;cursor:pointer;color:#cbd5e1}"
    SetHtml = ".stars button.on{color:#f59e0b;border-color:#f59e0b;background:#fffbeb}"
    SetHtml = ".send{margin-top:18px;width:100%;padding:12px;border:0;border-radius:10px;background:#0284c7;color:#fff;font-size:16px;font-weight:700;cursor:pointer}"
    SetHtml = ".send:disabled{background:#94a3b8;cursor:default}"
    SetHtml = "#msg{margin-top:10px;font-size:13px;min-height:1.4em}"
    SetHtml = ".ok{color:#15803d}.ng{color:#b91c1c}.wait{color:#b45309}"
    SetHtml = ".kpis{display:grid;grid-template-columns:repeat(3,1fr);gap:12px;margin-bottom:16px}"
    SetHtml = ".kpi{background:#f8fafc;border-radius:10px;padding:12px 14px}"
    SetHtml = ".kpi span{font-size:12px;color:#64748b}"
    SetHtml = ".kpi b{display:block;font-size:30px;color:#0369a1;font-variant-numeric:tabular-nums}"
    SetHtml = "h2{font-size:15px;margin:16px 0 8px;color:#334155}"
    SetHtml = ".bar{display:grid;grid-template-columns:110px 1fr 40px;align-items:center;gap:8px;font-size:13px;margin:4px 0}"
    SetHtml = ".bar i{display:block;height:14px;border-radius:7px;background:linear-gradient(90deg,#38bdf8,#0284c7);transition:width .6s}"
    SetHtml = ".bar em{font-style:normal;text-align:right;color:#475569}"
    SetHtml = ".two{display:grid;grid-template-columns:1fr 1fr;gap:18px}"
    SetHtml = ".chips span{display:inline-block;margin:3px 4px 3px 0;padding:3px 10px;border-radius:999px;background:#e0f2fe;color:#075985;font-size:12px}"
    SetHtml = ".cm{font-size:13px;border-left:3px solid #38bdf8;padding:4px 10px;margin:6px 0;background:#f8fafc}"
    SetHtml = ".cm small{color:#64748b}"
    SetHtml = ".foot{font-size:11px;color:#94a3b8;margin-top:12px}"
    SetHtml = ".flash{animation:fl 1.2s}"
    SetHtml = "@keyframes fl{from{background:#fef9c3}to{background:#fff}}"
    SetHtml = "</style>"
    SetHtml = "</head>"
    SetHtml = "<body>"
    SetHtml = "<div class=""wrap"">"
    SetHtml = "  <div class=""card"">"
    SetHtml = "    <h1>かんたん社内アンケート</h1>"
    SetHtml = "    <div class=""sub"">新しい Excel キャンバスの使い心地を教えてください（回答は「アンケート回答」シートのテーブルに保存されます）</div>"
    SetHtml = "    <label for=""name"">お名前</label>"
    SetHtml = "    <input type=""text"" id=""name"" placeholder=""例: 山田 太郎"">"
    SetHtml = "    <label for=""dept"">部署</label>"
    SetHtml = "    <select id=""dept""><option value="""">選んでください</option><option>営業</option><option>開発</option><option>総務</option><option>経理</option><option>企画</option></select>"
    SetHtml = "    <label>満足度</label>"
    SetHtml = "    <div class=""stars"" id=""stars""></div>"
    SetHtml = "    <label for=""feat"">気に入った機能</label>"
    SetHtml = "    <select id=""feat""><option value="""">選んでください</option><option>リアルタイム演出</option><option>データ連携</option><option>Web 版でも動く</option><option>VBA から作れる</option><option>見た目の自由度</option>"
    AddHtml = "</select>"
    SetHtml = "    <label for=""comment"">ひとこと</label>"
    SetHtml = "    <textarea id=""comment"" placeholder=""自由にどうぞ""></textarea>"
    SetHtml = "    <button class=""send"" id=""send"">回答する</button>"
    SetHtml = "    <div id=""msg""></div>"
    SetHtml = "  </div>"
    SetHtml = "  <div class=""card"" id=""tally"">"
    SetHtml = "    <div class=""kpis"">"
    SetHtml = "      <div class=""kpi""><span>回答数</span><b id=""kCount"">-</b></div>"
    SetHtml = "      <div class=""kpi""><span>平均満足度</span><b id=""kAvg"">-</b></div>"
    SetHtml = "      <div class=""kpi""><span>書き込み待ち</span><b id=""kWait"">0</b></div>"
    SetHtml = "    </div>"
    SetHtml = "    <div class=""two"">"
    SetHtml = "      <div><h2>満足度の分布</h2><div id=""dist""></div></div>"
    SetHtml = "      <div><h2>気に入った機能</h2><div id=""feats""></div></div>"
    SetHtml = "    </div>"
    SetHtml = "    <h2>部署別</h2><div class=""chips"" id=""depts""></div>"
    SetHtml = "    <h2>最近のひとこと</h2><div id=""comments""></div>"
    SetHtml = "    <div class=""foot"" id=""foot""></div>"
    SetHtml = "  </div>"
    SetHtml = "</div>"
    SetHtml = "<script>"
    SetHtml = "try { location.hash = ""dash=survey""; } catch (e) { }"
    SetHtml = "(function () {"
    SetHtml = "  var COLS = ['回答日時', '名前', '部署', '満足度', '気に入った機能', 'コメント'];"
    SetHtml = "  var score = 0, outbox = [], inflight = 0, lastRaw = null, reads = 0, events = 0, mode = '-';"
    SetHtml = "  var $ = function (id) { return document.getElementById(id); };"
    SetHtml = "  function esc(v) { return String(v).replace(/[&<>]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;' }[c]; }); }"
    SetHtml = "  var stars = $('stars');"
    SetHtml = "  for (var i = 1; i <= 5; i++) {"
    SetHtml = "    (function (n) {"
    SetHtml = "      var b = document.createElement('button'); b.type = 'button'; b.textContent = '★'; b.title = n + ' 点';"
    SetHtml = "      b.addEventListener('click', function () { score = n; paintStars(); });"
    SetHtml = "      stars.appendChild(b);"
    SetHtml = "    })(i);"
    SetHtml = "  }"
    SetHtml = "  function paintStars() { [].forEach.call(stars.children, function (b, i) { b.className = i < score ? 'on' : ''; }); }"
    SetHtml = "  function pad(n) { return (n < 10 ? '0' : '') + n; }"
    SetHtml = "  function nowText() { var d = new Date(); return d.getFullYear() + '/' + pad(d.getMonth() + 1) + '/' + pad(d.getDate()) + ' ' + pad(d.getHours()) + ':' + pad(d.getMinutes()"
    AddHtml = ") + ':' + pad(d.getSeconds()); }"
    SetHtml = "  function showTime(v) {"
    SetHtml = "    if (/^\d+(\.\d+)?$/.test(String(v))) { var d = new Date(Math.round((Number(v) - 25569) * 86400000)); return d.getUTCMonth() + 1 + '/' + d.getUTCDate() + ' ' + pad(d.getUTCHours()"
    AddHtml = ") + ':' + pad(d.getUTCMinutes()); }"
    SetHtml = "    return String(v);"
    SetHtml = "  }"
    SetHtml = "  function msg(text, cls) { var m = $('msg'); m.textContent = text; m.className = cls || ''; }"
    SetHtml = "  // 外(VBA の橋渡し)へ、送信待ちの行を渡す。window.__dashNotify は、橋渡しが Runtime.addBinding で足す関数(無ければ箱に残す)"
    SetHtml = "  function flush() {"
    SetHtml = "    if (!window.__dashNotify || !outbox.length) return;"
    SetHtml = "    var rows = JSON.parse(window.__takeOutbox());"
    SetHtml = "    try { window.__dashNotify(JSON.stringify({ id: 'survey', rows: rows })); } catch (e) { outbox = rows.concat(outbox); inflight -= rows.length; paintWait(); }"
    SetHtml = "  }"
    SetHtml = "  setInterval(flush, 1000);"
    SetHtml = ""
    SetHtml = "  // ---- 読み込み: データ連携 answers(テーブル SurveyAnswers の本体行) ----"
    SetHtml = "  async function load() {"
    SetHtml = "    var v = await window.getDataBindingValue('answers');"
    SetHtml = "    lastRaw = v; reads++;"
    SetHtml = "    var rows = typeof v === 'string' ? JSON.parse(v) : (v && typeof v.values === 'string' ? JSON.parse(v.values) : (v && v.values) || []);"
    SetHtml = "    rows = rows.filter(function (r) { return r.some(function (c) { return String(c).trim() !== ''; }); });"
    SetHtml = "    render(rows);"
    SetHtml = "  }"
    SetHtml = "  function bars(el, map, order, max) {"
    SetHtml = "    el.innerHTML = order.map(function (k) { var n = map[k] || 0; return '<div class=""bar""><span>' + esc(k) + '</span><i style=""width:' + (max ? Math.round(n / max * 100)"
    AddHtml = " : 0) + '%""></i><em>' + n + '</em></div>'; }).join('');"
    SetHtml = "  }"
    SetHtml = "  function render(rows) {"
    SetHtml = "    var n = rows.length, sum = 0, dist = {}, feats = {}, depts = {};"
    SetHtml = "    rows.forEach(function (r) {"
    SetHtml = "      var s = Number(r[3]) || 0; sum += s;"
    SetHtml = "      var sk = '★'.repeat(s) || '(なし)'; dist[sk] = (dist[sk] || 0) + 1;"
    SetHtml = "      if (r[4]) feats[r[4]] = (feats[r[4]] || 0) + 1;"
    SetHtml = "      if (r[2]) depts[r[2]] = (depts[r[2]] || 0) + 1;"
    SetHtml = "    });"
    SetHtml = "    $('kCount').textContent = n;"
End Sub
Private Sub Html_Survey_Part2()
    SetHtml = "    $('kAvg').textContent = n ? (sum / n).toFixed(2) : '-';"
    SetHtml = "    var dOrder = ['★★★★★', '★★★★', '★★★', '★★', '★'];"
    SetHtml = "    bars($('dist'), dist, dOrder, Math.max.apply(null, dOrder.map(function (k) { return dist[k] || 0; }).concat([1])));"
    SetHtml = "    var fOrder = Object.keys(feats).sort(function (a, b) { return feats[b] - feats[a]; });"
    SetHtml = "    bars($('feats'), feats, fOrder, Math.max.apply(null, fOrder.map(function (k) { return feats[k]; }).concat([1])));"
    SetHtml = "    $('depts').innerHTML = Object.keys(depts).map(function (k) { return '<span>' + esc(k) + ' ' + depts[k] + '</span>'; }).join('') || '<span>まだありません</span>';"
    SetHtml = "    $('comments').innerHTML = rows.filter(function (r) { return r[5]; }).slice(-5).reverse().map(function (r) {"
    SetHtml = "      return '<div class=""cm"">' + esc(r[5]) + '<br><small>' + esc(r[1] || '匿名') + '（' + esc(r[2] || '-') + '）' + esc(showTime(r[0])) + '</small></div>';"
    SetHtml = "    }).join('') || '<div class=""cm"">まだありません</div>';"
    SetHtml = "    $('tally').classList.remove('flash'); void $('tally').offsetWidth; $('tally').classList.add('flash');"
    SetHtml = "    paintWait();"
    SetHtml = "  }"
    SetHtml = "  function paintWait() {"
    SetHtml = "    $('kWait').textContent = outbox.length + inflight;"
    SetHtml = "    $('foot').textContent = '読み込み ' + reads + ' 回 / 変更通知 ' + events + ' 回 / 直近の書き込み方式: ' + mode + ' / 最終更新 ' + new Date().toLocaleTimeString('ja-JP');"
    SetHtml = "  }"
    SetHtml = ""
    SetHtml = "  // ---- 書き込み: まず Excel 本来の書き戻し(addRecord)。ダメなら送信待ちの箱に積む(外側の VBA/CDP が拾う) ----"
    SetHtml = "  async function send() {"
    SetHtml = "    var name = $('name').value.trim(), dept = $('dept').value, feat = $('feat').value, comment = $('comment').value.trim();"
    SetHtml = "    if (!dept || !score) { msg('部署と満足度は必須です', 'ng'); return; }"
    SetHtml = "    var row = [nowText(), name || '匿名', dept, score, feat, comment];"
    SetHtml = "    var rec = {}; COLS.forEach(function (c, i) { rec[c] = row[i]; });"
    SetHtml = "    $('send').disabled = true;"
    SetHtml = "    var ok = false;"
    SetHtml = "    try {"
    SetHtml = "      var op = { type: 'addRecord', newValues: rec };"
    SetHtml = "      if (lastRaw && typeof lastRaw === 'object' && lastRaw.sourceVersion) { op.sourceVersion = lastRaw.sourceVersion; op.sourceVersionLifetime = lastRaw.sourceVersionLifetime;"
    AddHtml = " }"
    SetHtml = "      ok = await window.setDataBindingValue('answers', op);"
    SetHtml = "    } catch (e) { ok = false; }"
    SetHtml = "    if (ok) { mode = 'Excel に直接（addRecord）'; msg('ありがとうございました！（Excel に直接保存）', 'ok'); }"
    SetHtml = "    else { outbox.push(row); mode = '送信待ち → VBA/CDP 経由'; msg('ありがとうございました！ 保存を待っています…', 'wait'); flush(); }"
    SetHtml = "    $('name').value = ''; $('comment').value = ''; $('dept').value = ''; $('feat').value = ''; score = 0; paintStars();"
    SetHtml = "    $('send').disabled = false; paintWait();"
    SetHtml = "  }"
    SetHtml = "  $('send').addEventListener('click', send);"
    SetHtml = ""
    SetHtml = "  // 外側(VBA/CDP)が呼ぶ: 送信待ちを取り出す"
    SetHtml = "  window.__takeOutbox = function () { var a = outbox.splice(0); inflight += a.length; paintWait(); return JSON.stringify(a); };"
    SetHtml = "  window.__surveyState = function () { return JSON.stringify({ outbox: outbox.length, inflight: inflight, reads: reads, events: events, mode: mode, raw: typeof lastRaw })"
    AddHtml = "; };"
    SetHtml = ""
    SetHtml = "  addEventListener('dataBindingKeyChanged', function (ev) {"
    SetHtml = "    if (!ev.detail || ev.detail.key !== 'answers') return;"
    SetHtml = "    events++; inflight = 0;"
    SetHtml = "    if (/待って/.test($('msg').textContent)) msg('保存しました（テーブルに反映済み）', 'ok');"
    SetHtml = "    load();"
    SetHtml = "  });"
    SetHtml = "  load();"
    SetHtml = "})();"
    SetHtml = "</script>"
    SetHtml = "</body>"
    SetHtml = "</html>"
End Sub

'***************************************************************************************************
'* 機能　　：React のカンバン。テーブルの1行が1枚のカードで、ドラッグで列(状態)と並びを変えられます
'---------------------------------------------------------------------------------------------------
'* データ連携：libs   ライブラリ表(DashLibTable)。react / react-dom / htm / dnd の4つが入っていること
'              tasks  タスク表(テーブル名。見出しを除いた本体)
'                     列：ID, タスク, 担当, 状態(未着手 / 進行中 / レビュー / 完了), 優先度(高 / 中 / 低), 並び
'* 詳細説明：・React 18 と @hello-pangea/dnd(React 用のドラッグ＆ドロップ部品)は、キャンバスに同梱されていないので、
'              ライブラリ表から読み、ToolName ごとに行をつなげて eval します。JSX は使えないので、htm で書いています
'            ・担当での絞り込み、Enter でタスクの追加、「元に戻す」(Ctrl+Z)、「進行中」の WIP 上限(3)の表示つき
'            ・シートのセルを直接書き換えると、カードが動きます。手元の、まだシートに書いていない変更は残します
'              (前回読んだシートと比べて、シート側で変わったものだけを取り込む)
'            ・window.__takeOutbox() は、シートとの差分の行を JSON 文字列で返します。橋渡しは、
'              exCDP_DashCanvasBridge の UpsertById:=True(ID で上書き)で動かします
'            ・差分ができたら、外(VBA の橋渡し)へ行を渡します。window.__dashNotify に {"id": "kanban", "rows": 行の2次元配列} の
'              JSON を渡します。この関数は、橋渡しが Runtime.addBinding で足します。無ければ何もせず、1秒ごとに渡し直します
'            ・状態は window.__kanban で見られます
'* 注意事項：・ドラッグ中に iframe の大きさが変わると、ドラッグが取り消されます(resize イベント)。
'              そのため、ボードの高さを固定して、列の中だけスクロールする作りにしています
'            ・キャンバスの iframe では <form> の送信が動かないので、入力欄は Enter キーを直接拾っています
'***************************************************************************************************
Private Function Html_ReactKanban() As String
    InitHtmlList(vbLf) = 264    '行数 - 1(JSList の上限)
    Html_ReactKanban_Part1
    Html_ReactKanban_Part2
    Html_ReactKanban_Part3
    Html_ReactKanban = SetHtml
End Function
Private Sub Html_ReactKanban_Part1()
    SetHtml = "<!DOCTYPE html>"
    SetHtml = "<html lang=""ja"">"
    SetHtml = "<head>"
    SetHtml = "<meta charset=""utf-8"">"
    SetHtml = "<title>Reactカンバン</title>"
    SetHtml = "<script src=""https://cdn.tailwindcss.com""></script>"
    SetHtml = "<style>:root { color-scheme: dark; } #app button, #app input, #app select { color: inherit; } #app td, #app th { color: inherit; }</style>"
    SetHtml = "</head>"
    SetHtml = "<body>"
    SetHtml = "<div class=""p-5 h-[820px] overflow-hidden font-sans bg-slate-950 text-slate-100""><div id=""app"" class=""h-full""><p id=""boot"" class=""text-slate-400"">ライブラリをシートから読み込んでいます…</p>"
    AddHtml = "</div></div>"
    SetHtml = "<script>"
    SetHtml = "try { location.hash = ""dash=kanban""; } catch (e) { }"
    SetHtml = "window.__kanban = { stage: 'boot', error: null, resizes: 0 };"
    SetHtml = "addEventListener('resize', function () { window.__kanban.resizes++; }, true);"
    SetHtml = "(async function () {"
    SetHtml = "  var st = window.__kanban;"
    SetHtml = "  try {"
    SetHtml = "    // テーブル LibraryJavaScript(ToolName, JavaScriptStr)から読み、ToolName ごとに結合して評価する"
    SetHtml = "    var t0 = performance.now();"
    SetHtml = "    var rows = JSON.parse(await window.getDataBindingValue('libs'));"
    SetHtml = "    var lib = {};"
    SetHtml = "    rows.forEach(function (r) { lib[r[0]] = (lib[r[0]] || '') + r[1]; });"
    SetHtml = "    ['react', 'react-dom', 'htm'].forEach(function (n) { (0, eval)(lib[n]); });"
    SetHtml = "    // @hello-pangea/dnd の UMD は、グローバルの shim.useSyncExternalStore を見に行く。React 18 には本物があるので、それを渡す"
    SetHtml = "    window.shim = { useSyncExternalStore: React.useSyncExternalStore };"
    SetHtml = "    (0, eval)(lib['dnd']);"
    SetHtml = "    st.loadMs = Math.round(performance.now() - t0);"
    SetHtml = "    st.libs = { React: React.version, dnd: typeof window.ReactBeautifulDnd };"
    SetHtml = "    startApp();"
    SetHtml = "    st.stage = 'rendered';"
    SetHtml = "  } catch (e) {"
    SetHtml = "    st.error = String(e && e.stack || e);"
    SetHtml = "    document.getElementById('boot').textContent = 'NG: ' + e;"
    SetHtml = "  }"
    SetHtml = "})();"
    SetHtml = ""
    SetHtml = "function startApp() {"
    SetHtml = "  var h = React.createElement, html = htm.bind(h);"
    SetHtml = "  var useState = React.useState, useEffect = React.useEffect, useMemo = React.useMemo, useRef = React.useRef;"
    SetHtml = "  var DnD = window.ReactBeautifulDnd, DragDropContext = DnD.DragDropContext, Droppable = DnD.Droppable, Draggable = DnD.Draggable;"
    SetHtml = "  var COLS = ['未着手', '進行中', 'レビュー', '完了'];"
    SetHtml = "  var WIP = { '進行中': 3 };"
    SetHtml = "  var PRIO = { '高': 'bg-rose-500', '中': 'bg-amber-400', '低': 'bg-emerald-500' };"
    SetHtml = "  var FACE = ['bg-sky-600', 'bg-fuchsia-600', 'bg-teal-600', 'bg-orange-600', 'bg-indigo-600'];"
    SetHtml = "  var faceOf = function (name) { var s = 0; for (var i = 0; i < name.length; i++) s += name.charCodeAt(i); return FACE[s % FACE.length]; };"
    SetHtml = ""
    SetHtml = "  // シートの1行 [ID, タスク, 担当, 状態, 優先度, 並び] と、カードの相互変換"
    SetHtml = "  var toCard = function (r) { return { id: String(r[0]), title: String(r[1]), who: String(r[2]), status: String(r[3]), prio: String(r[4]), order: Number(r[5]) || 0 }; };"
    SetHtml = "  var toRow = function (c) { return [c.id, c.title, c.who, c.status, c.prio, c.order]; };"
    SetHtml = "  var same = function (a, b) { return a && b && a.title === b.title && a.who === b.who && a.status === b.status && a.prio === b.prio && a.order === b.order; };"
    SetHtml = "  var mapOf = function (rows) { var m = {}; rows.filter(function (r) { return String(r[0]).trim() !== ''; }).forEach(function (r) { var c = toCard(r); m[c.id] = c; }); return "
    AddHtml = "m; };"
    SetHtml = ""
    SetHtml = "  // 3者マージ: 前回のシート、今回のシート、手元のカード。シート側で変わったものだけ取り込み、手元の未反映の変更は残す"
    SetHtml = "  function merge(prevSheet, nextSheet, local) {"
    SetHtml = "    var out = Object.assign({}, local);"
    SetHtml = "    Object.keys(nextSheet).forEach(function (id) {"
    SetHtml = "      if (!prevSheet[id] || !same(prevSheet[id], nextSheet[id])) out[id] = nextSheet[id];"
    SetHtml = "    });"
    SetHtml = "    Object.keys(prevSheet).forEach(function (id) { if (!nextSheet[id]) delete out[id]; });"
    SetHtml = "    return out;"
    SetHtml = "  }"
    SetHtml = ""
    SetHtml = "  // 列ごとに並べ直し、並びを 1 から振り直す"
    SetHtml = "  function renumber(cards, status) {"
    SetHtml = "    var list = Object.values(cards).filter(function (c) { return c.status === status; }).sort(function (a, b) { return a.order - b.order || a.id.localeCompare(b.id); });"
    SetHtml = "    list.forEach(function (c, i) { if (c.order !== i + 1) cards[c.id] = Object.assign({}, c, { order: i + 1 }); });"
    SetHtml = "  }"
    SetHtml = ""
    SetHtml = "  function Card(p) {"
    SetHtml = "    var c = p.card;"
    SetHtml = "    return html`<${Draggable} draggableId=${c.id} index=${p.index}>${function (prov, snap) {"
    SetHtml = "      return html`<div ref=${prov.innerRef} ...${prov.draggableProps} ...${prov.dragHandleProps} style=${prov.draggableProps.style}"
    SetHtml = "        class=${'rounded-xl p-3 mb-2 bg-slate-800 border shadow transition-opacity ' + (snap.isDragging ? 'border-violet-400 shadow-violet-900/60 shadow-xl rotate-1' : 'border-slate-700')"
    AddHtml = " + (p.dim ? ' opacity-25' : '')}>"
    SetHtml = "        <div class=""flex items-center gap-2 mb-1"">"
    SetHtml = "          <span class=${'w-2 h-2 rounded-full ' + (PRIO[c.prio] || 'bg-slate-500')}></span>"
    SetHtml = "          <span class=""text-[11px] text-slate-400"">${c.id}</span>"
    SetHtml = "          ${p.pending ? html`<span class=""text-[10px] px-1.5 rounded bg-amber-500/20 text-amber-300"">未反映</span>` : null}"
    SetHtml = "        </div>"
    SetHtml = "        <div class=""text-sm leading-snug"">${c.title}</div>"
    SetHtml = "        <div class=""flex items-center justify-between mt-2"">"
    SetHtml = "          <span class=""text-[11px] text-slate-400"">優先度 ${c.prio}</span>"
    SetHtml = "          <span class=${'w-6 h-6 rounded-full text-[11px] flex items-center justify-center text-white ' + faceOf(c.who)} title=${c.who}>${c.who.slice(0, 1)}</span>"
    SetHtml = "        </div>"
    SetHtml = "      </div>`;"
    SetHtml = "    }}<//>`;"
    SetHtml = "  }"
    SetHtml = ""
    SetHtml = "  function Column(p) {"
    SetHtml = "    var over = WIP[p.name] && p.cards.length > WIP[p.name];"
    SetHtml = "    return html`<div class=""flex-1 min-w-0 min-h-0 flex flex-col"">"
    SetHtml = "      <div class=""flex items-center justify-between mb-2 px-1"">"
    SetHtml = "        <span class=""font-semibold text-slate-200"">${p.name}</span>"
    SetHtml = "        <span class=${'text-xs px-2 py-0.5 rounded-full ' + (over ? 'bg-rose-600 text-white' : 'bg-slate-800 text-slate-400')}>"
    SetHtml = "          ${p.cards.length}${WIP[p.name] ? ' / ' + WIP[p.name] : ''}</span>"
    SetHtml = "      </div>"
    SetHtml = "      <${Droppable} droppableId=${p.name}>${function (prov, snap) {"
    SetHtml = "        return html`<div ref=${prov.innerRef} ...${prov.droppableProps}"
    SetHtml = "          class=${'flex-1 min-h-0 overflow-y-auto rounded-2xl p-2 transition-colors ' + (snap.isDraggingOver ? 'bg-violet-950/70 ring-1 ring-violet-500' : over ? 'bg-rose-950/40' "
    AddHtml = ": 'bg-slate-900')}>"
    SetHtml = "          ${p.cards.map(function (c, i) { return html`<${Card} key=${c.id} card=${c} index=${i} dim=${p.who !== 'すべて' && c.who !== p.who} pending=${p.pending.has(c.id)} />"
    AddHtml = "`; })}"
    SetHtml = "          ${prov.placeholder}"
    SetHtml = "        </div>`;"
    SetHtml = "      }}<//>"
    SetHtml = "    </div>`;"
    SetHtml = "  }"
    SetHtml = ""
    SetHtml = "  function App() {"
    SetHtml = "    var sheetRef = useRef({});"
    SetHtml = "    var s1 = useState({}), cards = s1[0], setCards = s1[1];"
    SetHtml = "    var s2 = useState([]), hist = s2[0], setHist = s2[1];"
    SetHtml = "    var s3 = useState('すべて'), who = s3[0], setWho = s3[1];"
    SetHtml = "    var s4 = useState(''), draft = s4[0], setDraft = s4[1];"
    SetHtml = "    var s5 = useState(0), sheetTick = s5[0], setSheetTick = s5[1];"
    SetHtml = "    var cardsRef = useRef(cards); cardsRef.current = cards;"
    SetHtml = ""
    SetHtml = "    // データ連携「tasks」を読み、変更通知が来たら3者マージで取り込む"
End Sub
Private Sub Html_ReactKanban_Part2()
    SetHtml = "    useEffect(function () {"
    SetHtml = "      var alive = true;"
    SetHtml = "      async function load() {"
    SetHtml = "        var next = mapOf(JSON.parse(await window.getDataBindingValue('tasks')));"
    SetHtml = "        if (!alive) return;"
    SetHtml = "        var prev = sheetRef.current;"
    SetHtml = "        sheetRef.current = next;"
    SetHtml = "        setCards(function (local) { return merge(prev, next, local); });"
    SetHtml = "        setSheetTick(function (n) { return n + 1; });"
    SetHtml = "      }"
    SetHtml = "      load();"
    SetHtml = "      var on = function (ev) { if (!ev.detail || ev.detail.key === 'tasks') load(); };"
    SetHtml = "      addEventListener('dataBindingKeyChanged', on);"
    SetHtml = "      return function () { alive = false; removeEventListener('dataBindingKeyChanged', on); };"
    SetHtml = "    }, []);"
    SetHtml = ""
    SetHtml = "    // シートとの差分(=まだシートに書けていないカード)"
    SetHtml = "    var pending = useMemo(function () {"
    SetHtml = "      var sh = sheetRef.current, set = new Set();"
    SetHtml = "      Object.keys(cards).forEach(function (id) { if (!same(cards[id], sh[id])) set.add(id); });"
    SetHtml = "      return set;"
    SetHtml = "    }, [cards, sheetTick]);"
    SetHtml = ""
    SetHtml = "    // VBA の橋渡し用: シートとの差分の行を、2次元配列の JSON 文字列で渡す(VBA 側は ID で探して上書き、無ければ追加)"
    SetHtml = "    // 一度渡した行は、シートに反映されるまでの間、同じ内容ではもう渡さない(渡した後に動かしたカードは、また渡す)"
    SetHtml = "    var sentRef = useRef({});"
    SetHtml = "    useEffect(function () {"
    SetHtml = "      window.__takeOutbox = function () {"
    SetHtml = "        var sh = sheetRef.current, cur = cardsRef.current, sent = sentRef.current;"
    SetHtml = "        var rows = Object.keys(cur).filter(function (id) {"
    SetHtml = "          if (same(cur[id], sh[id])) { delete sent[id]; return false; }"
    SetHtml = "          return !same(cur[id], sent[id]);"
    SetHtml = "        }).map(function (id) { sent[id] = cur[id]; return toRow(cur[id]); });"
    SetHtml = "        return JSON.stringify(rows);"
    SetHtml = "      };"
    SetHtml = "    }, []);"
    SetHtml = ""
    SetHtml = "    // 外(VBA の橋渡し)へ、差分の行を渡す。window.__dashNotify は、橋渡しが Runtime.addBinding で足す関数(無ければ何もしない)"
    SetHtml = "    useEffect(function () {"
    SetHtml = "      window.__flushToVba = function () {"
    SetHtml = "        if (!window.__dashNotify || !window.__takeOutbox) return;"
    SetHtml = "        var rows = JSON.parse(window.__takeOutbox());"
    SetHtml = "        if (!rows.length) return;"
    SetHtml = "        try { window.__dashNotify(JSON.stringify({ id: 'kanban', rows: rows })); } catch (e) { sentRef.current = {}; }"
    SetHtml = "      };"
    SetHtml = "      var timer = setInterval(window.__flushToVba, 1000);"
    SetHtml = "      return function () { clearInterval(timer); };"
    SetHtml = "    }, []);"
    SetHtml = "    useEffect(function () { if (pending.size && window.__flushToVba) window.__flushToVba(); }, [pending]);"
    SetHtml = ""
    SetHtml = "    var columns = useMemo(function () {"
    SetHtml = "      var m = {}; COLS.forEach(function (c) { m[c] = []; });"
    SetHtml = "      Object.values(cards).forEach(function (c) { (m[c.status] || (m[c.status] = [])).push(c); });"
    SetHtml = "      Object.keys(m).forEach(function (k) { m[k].sort(function (a, b) { return a.order - b.order || a.id.localeCompare(b.id); }); });"
    SetHtml = "      return m;"
    SetHtml = "    }, [cards]);"
    SetHtml = "    var people = useMemo(function () { return ['すべて'].concat(Array.from(new Set(Object.values(cards).map(function (c) { return c.who; }))).sort()); }, [cards]);"
    SetHtml = ""
    SetHtml = "    // 元に戻す用に「この操作で変わったカードの、変わる前の値」だけを積む(シート側の変更は巻き戻さない)"
    SetHtml = "    function commit(next) {"
    SetHtml = "      var before = {};"
    SetHtml = "      Object.keys(next).forEach(function (id) { if (next[id] !== cards[id]) before[id] = cards[id] || null; });"
    SetHtml = "      Object.keys(cards).forEach(function (id) { if (!next[id]) before[id] = cards[id]; });"
    SetHtml = "      setHist(function (hs) { return hs.concat([before]).slice(-50); });"
    SetHtml = "      setCards(next);"
    SetHtml = "    }"
    SetHtml = ""
    SetHtml = "    function onDragEnd(r) {"
    SetHtml = "      window.__kanban.lastDrop = r && { id: r.draggableId, from: r.source && r.source.droppableId, to: r.destination && r.destination.droppableId, index: r.destination && "
    AddHtml = "r.destination.index };"
    SetHtml = "      if (!r.destination) return;"
    SetHtml = "      var src = r.source, dst = r.destination;"
    SetHtml = "      if (src.droppableId === dst.droppableId && src.index === dst.index) return;"
    SetHtml = "      var next = Object.assign({}, cards);"
    SetHtml = "      var list = columns[dst.droppableId].filter(function (c) { return c.id !== r.draggableId; });"
    SetHtml = "      list.splice(dst.index, 0, Object.assign({}, cards[r.draggableId], { status: dst.droppableId }));"
    SetHtml = "      list.forEach(function (c, i) { next[c.id] = Object.assign({}, c, { order: i + 1 }); });"
    SetHtml = "      if (src.droppableId !== dst.droppableId) renumber(next, src.droppableId);"
    SetHtml = "      commit(next);"
    SetHtml = "    }"
    SetHtml = ""
    SetHtml = "    function undo() {"
    SetHtml = "      if (!hist.length) return;"
    SetHtml = "      var before = hist[hist.length - 1];"
    SetHtml = "      setCards(function (cur) {"
    SetHtml = "        var next = Object.assign({}, cur);"
    SetHtml = "        Object.keys(before).forEach(function (id) { if (before[id]) next[id] = before[id]; else delete next[id]; });"
    SetHtml = "        return next;"
    SetHtml = "      });"
    SetHtml = "      setHist(hist.slice(0, -1));"
    SetHtml = "    }"
    SetHtml = "    useEffect(function () {"
    SetHtml = "      var k = function (e) { if ((e.ctrlKey || e.metaKey) && e.key === 'z' && e.target.tagName !== 'INPUT') { e.preventDefault(); undo(); } };"
    SetHtml = "      addEventListener('keydown', k);"
    SetHtml = "      return function () { removeEventListener('keydown', k); };"
    SetHtml = "    });"
    SetHtml = ""
    SetHtml = "    // サンドボックスの iframe なので <form> の送信は使わず、Enter キーを直接拾う"
    SetHtml = "    function add(e) {"
    SetHtml = "      if (e.key !== 'Enter' || e.isComposing) return;"
    SetHtml = "      e.preventDefault();"
    SetHtml = "      var title = draft.trim();"
    SetHtml = "      if (!title) return;"
    SetHtml = "      var max = Object.keys(cards).reduce(function (m, id) { var n = parseInt(id.replace(/\D/g, ''), 10) || 0; return Math.max(m, n); }, 0);"
    SetHtml = "      var id = 'T' + String(max + 1).padStart(2, '0');"
    SetHtml = "      var next = Object.assign({}, cards);"
    SetHtml = "      next[id] = { id: id, title: title, who: who === 'すべて' ? '未割当' : who, status: '未着手', prio: '中', order: columns['未着手'].reduce(function (m, c) { return Math.max(m, c.order)"
    AddHtml = "; }, 0) + 1 };"
    SetHtml = "      commit(next);"
    SetHtml = "      setDraft('');"
    SetHtml = "    }"
    SetHtml = ""
    SetHtml = "    window.__kanban.view = {"
    SetHtml = "      counts: COLS.map(function (c) { return c + ':' + columns[c].map(function (x) { return x.id; }).join(','); }).join(' | '),"
    SetHtml = "      pending: Array.from(pending), hist: hist.length, who: who, sheetLoads: sheetTick"
    SetHtml = "    };"
    SetHtml = ""
    SetHtml = "    return html`<div class=""h-full flex flex-col"">"
    SetHtml = "      <div class=""flex items-end justify-between mb-4"">"
    SetHtml = "        <div>"
    SetHtml = "          <h1 class=""text-3xl font-bold text-violet-300"">React カンバン</h1>"
    SetHtml = "          <p class=""text-sm text-slate-400"">React ${React.version} と @hello-pangea/dnd をシートから読み込んで動かしています</p>"
    SetHtml = "        </div>"
    SetHtml = "        <div class=""text-right text-xs text-slate-400 whitespace-nowrap"">"
    SetHtml = "          <div>シートの読み込み ${sheetTick} 回</div>"
    SetHtml = "          <div class=${pending.size ? 'text-amber-300' : 'text-emerald-400'}>${pending.size ? 'シートに未反映 ' + pending.size + ' 件' : 'シートと一致'}</div>"
    SetHtml = "        </div>"
    SetHtml = "      </div>"
    SetHtml = "      <div class=""flex flex-wrap items-center gap-2 mb-4"">"
    SetHtml = "        ${people.map(function (n) {"
    SetHtml = "          return html`<button key=${n} onClick=${function () { setWho(n); }}"
    SetHtml = "            class=${'px-3 py-1.5 rounded-full text-sm ' + (n === who ? 'bg-violet-500 text-white' : 'bg-slate-800 text-slate-300 hover:bg-slate-700')}>${n}</button>`;"
    SetHtml = "        })}"
End Sub
Private Sub Html_ReactKanban_Part3()
    SetHtml = "        <div class=""flex gap-2 ml-auto"">"
    SetHtml = "          <input class=""px-3 py-1.5 rounded-lg bg-slate-800 border border-slate-600 w-64 text-sm"" placeholder=""新しいタスク（Enter で未着手に追加）"" value=${draft} onInput=${function "
    AddHtml = "(e) { setDraft(e.target.value); }} onKeyDown=${add} />"
    SetHtml = "          <button type=""button"" onClick=${undo} disabled=${!hist.length}"
    SetHtml = "            class=${'px-3 py-1.5 rounded-lg text-sm ' + (hist.length ? 'bg-slate-700 hover:bg-slate-600' : 'bg-slate-800 text-slate-500')}>元に戻す（${hist.length}）</button>"
    SetHtml = "        </div>"
    SetHtml = "      </div>"
    SetHtml = "      <${DragDropContext} onDragEnd=${onDragEnd}>"
    SetHtml = "        <div class=""flex gap-3 flex-1 min-h-0"">"
    SetHtml = "          ${COLS.map(function (n) { return html`<${Column} key=${n} name=${n} cards=${columns[n]} who=${who} pending=${pending} />`; })}"
    SetHtml = "        </div>"
    SetHtml = "      <//>"
    SetHtml = "    </div>`;"
    SetHtml = "  }"
    SetHtml = ""
    SetHtml = "  ReactDOM.createRoot(document.getElementById('app')).render(h(App));"
    SetHtml = "}"
    SetHtml = "</script>"
    SetHtml = "</body>"
    SetHtml = "</html>"
End Sub



'***************************************************************************************************
'                           ■■■ サンプルデータ貼り付け用 ■■■
'***************************************************************************************************
'* 機能　　：アンケートの回答テーブル(SurveySheet / SurveyTable)を用意します。テーブルがあれば何もしません
'---------------------------------------------------------------------------------------------------
'* 詳細説明：列は、キャンバスの送信待ちの行と同じ並び(回答日時・名前・部署・満足度・気に入った機能・コメント)です
'* 注意事項：Office.js は使わず、VBA の Excel オブジェクトだけで書いています(キャンバスの表示中でも書けます)
'***************************************************************************************************
Private Sub SampleDataGeneraterForSurvey(InsertBook As Workbook)
    '1. テーブルを用意する(既にあれば、そのまま)
    Dim Created As Boolean
    Dim Table As ListObject
    Set Table = EnsureTable(InsertBook, SurveySheet, SurveyTable, Array("回答日時", "名前", "部署", "満足度", "気に入った機能", "コメント"), Created)
    If Not Created Then Exit Sub

    '2. 作ったときだけ、見た目を整える
    Table.ListColumns(1).DataBodyRange.NumberFormat = "yyyy/mm/dd hh:mm:ss"
    Table.Range.Columns.AutoFit

    Debug.Print "[SampleData] " & SurveySheet & " に、テーブル " & SurveyTable & " を作りました"
End Sub

'***************************************************************************************************
'* 機能　　：カンバン用のサンプルのタスク表(ID・タスク・担当・状態・優先度・並び の12行)を用意します。テーブルがあれば何もしません
'---------------------------------------------------------------------------------------------------
'* 注意事項：Office.js は使わず、VBA の Excel オブジェクトだけで書いています(キャンバスの表示中でも書けます)
'***************************************************************************************************
Private Sub SampleDataGeneraterForKanban(InsertBook As Workbook)
    '1. テーブルを用意する(既にあれば、そのまま)
    Dim Created As Boolean
    Dim Table As ListObject
    Set Table = EnsureTable(InsertBook, TasksSheet, TasksTable, Array("ID", "タスク", "担当", "状態", "優先度", "並び"), Created)
    If Not Created Then Exit Sub

    '2. 12行分の値を、2次元配列に作る
    Dim Tasks(1 To 12) As Variant
    Tasks(1) = Array("T01", "キャンバス作成を VBA から呼ぶ", "佐藤", "完了", "高", 1)
    Tasks(2) = Array("T02", "データ連携の変更通知を調べる", "鈴木", "完了", "中", 2)
    Tasks(3) = Array("T03", "React をシートから読み込む", "高橋", "完了", "高", 3)
    Tasks(4) = Array("T04", "カンバンの試作", "佐藤", "進行中", "高", 1)
    Tasks(5) = Array("T05", "書き込みの橋渡しを VBA で作る", "鈴木", "進行中", "中", 2)
    Tasks(6) = Array("T06", "Web 版での動作確認", "田中", "レビュー", "中", 1)
    Tasks(7) = Array("T07", "docs に React の章を足す", "高橋", "レビュー", "低", 2)
    Tasks(8) = Array("T08", "ライブラリ表の容量を測る", "田中", "未着手", "低", 1)
    Tasks(9) = Array("T09", "Recharts も載るか試す", "佐藤", "未着手", "中", 2)
    Tasks(10) = Array("T10", "キャンバスを複数開いたときの挙動", "鈴木", "未着手", "高", 3)
    Tasks(11) = Array("T11", "サンプルのブックを配布用に整える", "高橋", "未着手", "低", 4)
    Tasks(12) = Array("T12", "メモに結果を追記する", "田中", "未着手", "中", 5)

    Dim Data(1 To 12, 1 To 6) As Variant
    Dim i As Long, j As Long
    For i = 1 To 12
        For j = 1 To 6
            Data(i, j) = Tasks(i)(j - 1)
        Next
    Next

    '3. テーブルを12行に広げて、まとめて書き込む
    Table.Resize Table.Range.Resize(13)
    Table.DataBodyRange.value = Data
    Table.Range.Columns.AutoFit

    Debug.Print "[SampleData] " & TasksSheet & " に、テーブル " & TasksTable & " を作りました"
End Sub

'***************************************************************************************************
'* 機能　　：テーブルを用意します。ブックのどこかに同じ名前のテーブルがあれば、それを返します
'---------------------------------------------------------------------------------------------------
'* 返り値　：テーブル(ListObject)
'* 引数　　：SheetName      テーブルを作るシート名(無ければ末尾に足す)
'            TableName      テーブル名
'            Headers        見出しの配列。例：Array("回答日時", "名前", "点数")
'            Created        作ったときに True が入ります
'---------------------------------------------------------------------------------------------------
'* 注意事項：作ったばかりのテーブルは、見出しの下に空の1行があります(橋渡しの書き込みは、その行から使います)
'***************************************************************************************************
Private Function EnsureTable(InsertBook As Workbook, SheetName As String, TableName As String, Headers As Variant, Optional Created As Boolean) As ListObject
    '1. 同じ名前のテーブルがあれば、それを使う
    Set EnsureTable = FindTable(InsertBook, TableName)
    If Not EnsureTable Is Nothing Then Exit Function

    '2. シートを用意する(無ければ末尾に足す)
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = InsertBook.Worksheets(SheetName)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = InsertBook.Worksheets.Add(After:=InsertBook.Worksheets(InsertBook.Worksheets.Count))
        ws.Name = SheetName
    End If

    '3. 見出しを書いて、見出し＋空の1行をテーブルにする
    Dim Header As Range
    Set Header = ws.Range("A1").Resize(1, UBound(Headers) - LBound(Headers) + 1)
    Header.value = Headers
    Header.Font.Bold = True
    Set EnsureTable = ws.ListObjects.Add(xlSrcRange, Header.Resize(2), , xlYes)
    EnsureTable.Name = TableName
    Created = True
End Function

'***************************************************************************************************
'* 機能　　：ブックの中から、名前でテーブルを探します。無ければ Nothing
'***************************************************************************************************
Private Function FindTable(InsertBook As Workbook, TableName As String) As ListObject
    Dim ws As Worksheet
    For Each ws In InsertBook.Worksheets
        On Error Resume Next
        Set FindTable = ws.ListObjects(TableName)
        On Error GoTo 0
        If Not FindTable Is Nothing Then Exit Function
    Next
End Function



'***************************************************************************************************
'                   ■■■ ライブラリ表(JavaScript をシートのテーブルに置く) ■■■
'***************************************************************************************************
'* 機能　　：URL から JavaScript のライブラリを取ってきて、ライブラリ表(LibTable)に置きます。同じ ToolName があれば何もしません
'---------------------------------------------------------------------------------------------------
'* 返り値　：置けた(または既にあった)ら True
'* 引数　　：ToolName       ライブラリの名前(キャンバス側で、この名前で探します。例："react")
'            Url            ライブラリの URL(UMD 版)
'---------------------------------------------------------------------------------------------------
'* 詳細説明：・取ってくるのは、コードエディターのページの fetch です(キャンバスはブックの外へ通信できないため)
'            ・置き方は ShLibrary01_JS(Excel 版)と同じです。列は ToolName / JavaScriptStr で、1セルの上限(32,767 文字)に
'              収まるよう 32,766 文字ずつ、先頭に「'」を付けて1行ずつ入れます
'            ・キャンバス側は、データ連携でこのテーブルを読み、ToolName ごとに行をつなげて eval します
'* 注意事項：ライブラリ表は、ブックに保存されます。一度置けば、ブックを開いた先(Web 版を含む)で、そのまま読み込めます
'***************************************************************************************************
Private Function PutLibrary(CodeEditor As CDPContext, InsertBook As Workbook, ToolName As String, Url As String) As Boolean
    '1. ライブラリ表に同じ ToolName があれば、何もしない
    Dim Table As ListObject
    Set Table = FindTable(InsertBook, LibTable)
    If Not Table Is Nothing Then
        If Not Table.DataBodyRange Is Nothing Then
            If Application.WorksheetFunction.CountIf(Table.ListColumns(1).DataBodyRange, ToolName) > 0 Then
                Debug.Print "[Library] ライブラリ表にあります: " & ToolName
                PutLibrary = True
                Exit Function
            End If
        End If
    End If

    '2. コードエディターで取ってきて、Office.js でライブラリ表に置く
    Dim args(4) As Dictionary
    Set args(0) = JsArg(LibSheet)
    Set args(1) = JsArg(LibTable)
    Set args(2) = JsArg(ToolName)
    Set args(3) = JsArg(Url)
    Set args(4) = JsArg(vbNullString)

    Dim result
    CDPHelpers.SetVar(result) = CodeEditor.jsEval(JS_LibWrite(), objectArguments:=args, awaitPromise:=True)
    If IsError(result) Then result = "NG: JavaScript exception: " & CodeEditor.LastJavaScriptException.Stringify
    Debug.Print "[Library] " & result
    PutLibrary = (Left$(result, 3) = "OK:")
End Function

'***************************************************************************************************
'* 機能　　：Runtime.callFunctionOn の arguments の1要素({"value": 値})を作ります
'***************************************************************************************************
Private Function JsArg(value As Variant) As Dictionary
    Set JsArg = New Dictionary
    JsArg.Add "value", value
End Function

'***************************************************************************************************
'* 機能　　：ライブラリを URL(または文字列)から取り、ライブラリ表に置く JavaScript です(コードエディターで実行)
'---------------------------------------------------------------------------------------------------
'* 引数　　：sheetName, tableName, toolName, url, sourceText(url が空のときに使う)
'* 返り値　："OK: 名前 文字数 chars, 行数 rows" / "NG: …"
'* 注意事項：html 用のヘルパー(InitHtmlList / SetHtml)を、そのまま JavaScript の組み立てにも使っています
'***************************************************************************************************
Private Function JS_LibWrite() As String
    InitHtmlList(vbLf) = 45    '行数 - 1(JSList の上限)
    SetHtml = "async function (sheetName, tableName, toolName, url, sourceText) {"
    SetHtml = "    // ShLibrary01_JS(Excel 版)と同じ形でライブラリをテーブルに置く: 列は ToolName / JavaScriptStr。"
    SetHtml = "    // 1セルに入るのは 32,767 文字までなので、32,766 文字ずつ先頭に「'」を付けて1行ずつ入れる(「=」で始まっても数式にならない)。"
    SetHtml = "    // 同じ ToolName の行は、消してから入れ直す"
    SetHtml = "    try {"
    SetHtml = "        let src = sourceText || """";"
    SetHtml = "        if (url) {"
    SetHtml = "            const res = await fetch(url);"
    SetHtml = "            if (!res.ok) { return ""NG: HTTP "" + res.status + "" "" + url; }"
    SetHtml = "            src = await res.text();"
    SetHtml = "        }"
    SetHtml = "        if (!src) { return ""NG: empty source "" + toolName; }"
    SetHtml = "        const LIMIT = 32767 - 1;"
    SetHtml = "        return await Excel.run(async (context) => {"
    SetHtml = "            const wb = context.workbook;"
    SetHtml = "            let ws = wb.worksheets.getItemOrNullObject(sheetName);"
    SetHtml = "            await context.sync();"
    SetHtml = "            if (ws.isNullObject) { ws = wb.worksheets.add(sheetName); }"
    SetHtml = "            // キャンバスが前面にあると、テーブルの追加・行の削除ができないので、普通のシートを前面に出す"
    SetHtml = "            ws.activate();"
    SetHtml = "            await context.sync();"
    SetHtml = "            let t = wb.tables.getItemOrNullObject(tableName);"
    SetHtml = "            await context.sync();"
    SetHtml = "            if (t.isNullObject) {"
    SetHtml = "                ws.getRange(""A1:B1"").values = [[""ToolName"", ""JavaScriptStr""]];"
    SetHtml = "                t = ws.tables.add(ws.getRange(""A1:B2""), true);"
    SetHtml = "                t.name = tableName;"
    SetHtml = "                await context.sync();"
    SetHtml = "            }"
    SetHtml = "            const body = t.getDataBodyRange();"
    SetHtml = "            body.load(""values,rowCount"");"
    SetHtml = "            await context.sync();"
    SetHtml = "            const rows = body.values.filter((r) => String(r[0]).trim() !== """" && r[0] !== toolName);"
    SetHtml = "            let added = 0;"
    SetHtml = "            for (let i = 0; i < src.length; i += LIMIT) { rows.push([toolName, ""'"" + src.slice(i, i + LIMIT)]); added++; }"
    SetHtml = "            // 本体を空にしてから、全部入れ直す"
    SetHtml = "            if (body.rowCount > 1) { t.getDataBodyRange().getRow(1).getResizedRange(body.rowCount - 2, 0).delete(""Up""); await context.sync(); }"
    SetHtml = "            t.getDataBodyRange().values = [rows[0]];"
    SetHtml = "            if (rows.length > 1) { t.rows.add(null, rows.slice(1)); }"
    SetHtml = "            await context.sync();"
    SetHtml = "            return ""OK: "" + toolName + "" "" + src.length + "" chars, "" + added + "" rows"";"
    SetHtml = "        });"
    SetHtml = "    } catch (e) {"
    SetHtml = "        return ""NG: "" + String((e && (e.code || e.message)) || e);"
    SetHtml = "    }"
    SetHtml = "}"
    JS_LibWrite = SetHtml
End Function



'***************************************************************************************************
'                 ■■■ なが～いhtmlコードの設定をスマートにする用 ■■■
'***************************************************************************************************
Private Property Let InitHtmlList(Optional JsJoin As String, Num As Long)
    ReDim htmlList(Num)
    CurrentIndex = 0
    SetSplit = JsJoin
End Property
Private Property Let SetHtml(HtmlStr As String)
    htmlList(CurrentIndex) = HtmlStr
    CurrentIndex = CurrentIndex + 1
End Property
Private Property Get SetHtml() As String
    SetHtml = Join(htmlList, SetSplit)
End Property
Private Property Let AddHtml(HtmlStr As String)
    '長い1行を、直前の行に継ぎ足す(改行を入れない)
    htmlList(CurrentIndex - 1) = htmlList(CurrentIndex - 1) & HtmlStr
End Property
