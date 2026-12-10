Attribute VB_Name = "Demo_WebView2Sheet"
'***************************************************************************************************
'               Excel キャンバス(workbook.dashboards)操作を学ぶDemoです
'   Worksheets/Worksheet の操作感を再現しつつ、`workbook.dashboards`に搭載中のAPI名で呼び出せるように簡略化しています
'
'       `ExcelDashboardCollection.cls/ExcelDashboard.cls`をインポートしたうえでご利用ください
'           サンプルデータを配置するDemoもあるため基本はDesktop版Excelで行ってください。
'***************************************************************************************************
Option Explicit



'***************************************************************************************************
'                                   ■■■ Dump用のAPI ■■■
'***************************************************************************************************
Declare PtrSafe Function SHCreateDirectoryEx Lib "shell32" _
    Alias "SHCreateDirectoryExA" _
    (ByVal hWnd As LongPtr, _
     ByVal pszPath As String, _
     ByVal psa As LongPtr) As Long



'***************************************************************************************************
'                                   ■■■ 接続設定 ■■■
'***************************************************************************************************
'共通設定

'Desktop版用設定
Private Const OpenDesktopExcelDebugPort As Long = 9222                          '`0`にすると、`DevToolsActivePort`ファイル接続モードとして機能します
Private Const AddinWebView2Path         As String = "\Microsoft\Office\16.0\Wef\webview2\2\1"
Private Const ConnectBookName           As String = "WebView2OnWorkSheet.xlsx"  'サンプルデータを置くブック名先 ※CDP接続先と一致させるように



'***************************************************************************************************
'                    ■■■ 長いhtmlコードを見やすくするためのヘルパー変数 ■■■
'***************************************************************************************************
Private htmlList()      As String
Private CurrentIndex    As Long
Private SetSplit        As String



'***************************************************************************************************
'                                   ■■■ 接続儀式 ■■■
'***************************************************************************************************
'* 機能　　：Desktop版用。デバッグポートを開ける環境変数を適用した状態で、コードエディターを起動させます
'---------------------------------------------------------------------------------------------------
'* 注意事項：・現状、初回起動時はこれを2回、叩かないとうまくいかないようです
'            ・WebView2 を一度片付けて起動し直すため、開いていた作業ウィンドウやキャンバスの表示も読み直されます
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
'                               ■■■ 色んな操作を学ぶDemo ■■■
'***************************************************************************************************
'* 機能　　：時計とマウス追従の演出のキャンバスを作り、挿入します
'---------------------------------------------------------------------------------------------------
'* 注意事項：既にあるシート名に対して実行しようとするとエラーになります
'***************************************************************************************************
Sub 任意の単純なhtmlシートを追加()
    '1. コードエディタpageへ接続
    Dim キャンバステスト As CDPContext
    Set キャンバステスト = ConnectCodeEditor(UseWeb:=True)     'Desktop版Excelで試す場合は、False にします
    If キャンバステスト Is Nothing Then MsgBox "コードエディタへの接続の確認ができませんでした", vbCritical, "Excel interactive-canvas": Exit Sub

    '2. 接続したpageを`workbook.dashboards`API操作アシスト用Classへ預ける
    Dim ExcelDashbords As New ExcelDashboardCollection
    ExcelDashbords.Init キャンバステスト


    '3. WebView2ワークシートを挿入
    Dim ClockSheet As ExcelDashboard
    Set ClockSheet = ExcelDashbords.Add("クロック", html時計とマウスカーソル追従演出)


    '4. CDP切断
    キャンバステスト.ThisCDPBrowser.DisconnectCDP
End Sub

'***************************************************************************************************
'* 機能　　：時計＋変更履歴のキャンバスを作ります。データバインディングDemoです
'---------------------------------------------------------------------------------------------------
'* 詳細説明：キャンバスを表示したまま、表のセル(SalesAddress / サンプル表)を書き換えると、
'            変わったセルが「C5(商品) 旧 → 新」のように履歴に積まれます
'***************************************************************************************************
Sub 履歴演出html挿入()
    '1. コードエディタpageへ接続
    Dim キャンバステスト As CDPContext
    Set キャンバステスト = ConnectCodeEditor(UseWeb:=True)     'Desktop版Excelで試す場合は、False にします
    If キャンバステスト Is Nothing Then MsgBox "コードエディタへの接続の確認ができませんでした", vbCritical, "Excel interactive-canvas": Exit Sub

    '2. 接続したpageを`workbook.dashboards`API操作アシスト用Classへ預ける
    Dim ExcelDashbords As New ExcelDashboardCollection
    ExcelDashbords.Init キャンバステスト


    '3. 予め、サンプルデータを仕込む
    SampleDataGeneraterFor時計とマウスカーソル追従と編集イベントキャッチ演出 Workbooks(ConnectBookName)

    '4. 紐づけ情報をセット
    Dim Bindings(0) As Dictionary: Set Bindings(0) = New Dictionary
    Bindings(0).Add "name", "sales": Bindings(0).Add "address", "キャンバス用サンプル!A1:F13"   '`name`は、html素材に合わせるように

    '5. 変更履歴つきWebView2ワークシートを挿入
    Dim ClockAndHistorySheet As ExcelDashboard
    Set ClockAndHistorySheet = ExcelDashbords.Add("時計と変更履歴", html時計とマウスカーソル追従と編集イベントキャッチ演出, Bindings)


    '6. CDP切断
    キャンバステスト.ThisCDPBrowser.DisconnectCDP
End Sub

'***************************************************************************************************
'* 機能　　：現在あるキャンバス情報を列挙します
'---------------------------------------------------------------------------------------------------
'* 注意事項：・0個の場合は、以降の処理はしません
'            ・CDPの仕組み上、アクティブブックではなく、CDPとして接続しているブック先として考える必要があります
'***************************************************************************************************
Sub WebView2ワークシート情報列挙()
    '1. コードエディタpageへ接続
    Dim キャンバステスト As CDPContext
    Set キャンバステスト = ConnectCodeEditor(UseWeb:=True)     'Desktop版Excelで試す場合は、False にします
    If キャンバステスト Is Nothing Then MsgBox "コードエディタへの接続の確認ができませんでした", vbCritical, "Excel interactive-canvas": Exit Sub

    '2. 接続したpageを`workbook.dashboards`API操作アシスト用Classへ預ける
    Dim ExcelDashbords As New ExcelDashboardCollection
    ExcelDashbords.Init キャンバステスト


    '3. 今あるキャンバス数
    Dim WebView2SheetCount As Long: WebView2SheetCount = ExcelDashbords.GetCount
    Debug.Print "このExcelには、" & ExcelDashbords.GetCount & "個のWebView2ワークシートがあります。"
    If WebView2SheetCount = 0 Then キャンバステスト.ThisCDPBrowser.DisconnectCDP: Exit Sub

    '4. For Each で取り出す
    Dim WebView2Sheet As ExcelDashboard
    Dim i As Long, n As Long
    For Each WebView2Sheet In ExcelDashbords
        n = n + 1

        'Properties は読むたびに Office.js へ問い合わせるので、1回だけ取って使い回す
        Dim Props As BiDiCDPJConv: Set Props = WebView2Sheet.Properties

        Debug.Print "■" & n & "：" & WebView2Sheet.Name                                                                                                    'Git管理するならこれをファイル名推奨
        Debug.Print "    contentType : " & Props.StringKey("contentType")                                                                                   'Git管理するならこれを拡張子推奨
        Debug.Print "    content     : " & Len(Props.StringKey("content")) & "文字  " & Left$(Replace(Props.StringKey("content"), vbLf, " "), 950) & "…"   'これがWebView2ワークシートを構成してる本体です。これを例えば、Git管理等をするといいでしょう

        Dim Bindings As BiDiCDPJConv: Set Bindings = Props.NodeKey("dataBindings")
        If Bindings.Count = 0 Then
            Debug.Print "    dataBindings: ※なし"
        Else
            For i = 0 To Bindings.Count - 1
                Debug.Print "    dataBindings: " & Bindings.NodeAt(i).StringKey("name") & " → " & Bindings.NodeAt(i).StringKey("address")
            Next
        End If
    Next


    '5. CDP切断
    キャンバステスト.ThisCDPBrowser.DisconnectCDP
End Sub

'***************************************************************************************************
'* 機能　　：現在選択中のキャンバス情報を表示します
'---------------------------------------------------------------------------------------------------
'* 注意事項：・WebView2ワークシートではない場合はエラーメッセージを出します
'            ・CDPの仕組み上、アクティブシートではなく、CDPとして接続しているブック先のアクティブシートとして考える必要があります
'***************************************************************************************************
Sub ActiveWebView2ワークシート情報表示()
    '1. コードエディタpageへ接続
    Dim キャンバステスト As CDPContext
    Set キャンバステスト = ConnectCodeEditor(UseWeb:=True)     'Desktop版Excelで試す場合は、False にします
    If キャンバステスト Is Nothing Then MsgBox "コードエディタへの接続の確認ができませんでした", vbCritical, "Excel interactive-canvas": Exit Sub

    '2. 接続したpageを`workbook.dashboards`API操作アシスト用Classへ預ける
    Dim ExcelDashbords As New ExcelDashboardCollection
    ExcelDashbords.Init キャンバステスト


    '3. 今目の前のWebView2ワークシート情報の取得を試みる
    Dim ActiveWebView2Sheet As ExcelDashboard
    Set ActiveWebView2Sheet = ExcelDashbords.GetActiveDashboardOrNullObject

    'そのアクティブシートはちゃんと、WebView2ワークシートかチェック
    If ActiveWebView2Sheet.IsNullObject Then MsgBox "前面はWebView2ワークシートではありません", vbCritical, "Excel interactive-canvas": キャンバステスト.ThisCDPBrowser.DisconnectCDP: Exit Sub

    '4. 情報列挙
    'Properties は読むたびに Office.js へ問い合わせるので、1回だけ取って使い回す
    Dim Props As BiDiCDPJConv: Set Props = ActiveWebView2Sheet.Properties

    '4-1. WebView2構成情報
    Debug.Print "■アクティブWebView2シート：" & ActiveWebView2Sheet.Name                                                                               'Git管理するならこれをファイル名推奨
    Debug.Print "    contentType : " & Props.StringKey("contentType")                                                                                   'Git管理するならこれを拡張子推奨
    Debug.Print "    content     : " & Len(Props.StringKey("content")) & "文字  " & Left$(Replace(Props.StringKey("content"), vbLf, " "), 950) & "…"   'これがWebView2ワークシートを構成してる本体です。これを例えば、Git管理等をするといいでしょう

    '4-2. 動的データ情報
    Dim i As Long
    Dim Bindings As BiDiCDPJConv: Set Bindings = Props.NodeKey("dataBindings")
    If Bindings.Count = 0 Then
        Debug.Print "    dataBindings: ※なし"
    Else
        For i = 0 To Bindings.Count - 1
            Debug.Print "    dataBindings: " & Bindings.NodeAt(i).StringKey("name") & " → " & Bindings.NodeAt(i).StringKey("address")
        Next
    End If


    '5. CDP切断
    キャンバステスト.ThisCDPBrowser.DisconnectCDP
End Sub

'***************************************************************************************************
'* 機能　　：ワークシート名あるいは、インデックス位置を基にそれをアクティブとします
'---------------------------------------------------------------------------------------------------
'* 注意事項：・実体はグラフシートですが現時点では、`Chart`を経由したアクティブ操作などができないため、Office.js経由でアクティブ操作となります
'            ・CDPの仕組み上、アクティブブックではなく、CDPとして接続しているブック先のWebView2シートとして考える必要があります
'***************************************************************************************************
Sub 選択名称WebView2ワークシートを表示()
    '1. コードエディタpageへ接続
    Dim キャンバステスト As CDPContext
    Set キャンバステスト = ConnectCodeEditor(UseWeb:=True)     'Desktop版Excelで試す場合は、False にします
    If キャンバステスト Is Nothing Then MsgBox "コードエディタへの接続の確認ができませんでした", vbCritical, "Excel interactive-canvas": Exit Sub

    '2. 接続したpageを`workbook.dashboards`API操作アシスト用Classへ預ける
    Dim ExcelDashbords As New ExcelDashboardCollection
    ExcelDashbords.Init キャンバステスト


    '3. アクティブ操作
    ExcelDashbords("時計と変更履歴").Activate   '指定名称をアクティブにしようと試みる ※名前検索なら、既定メンバー仕様により、メソッド名不要
'    ExcelDashbords.GetItemAt(0).Activate        'インデックスとしてアクティブにしようと試みる ※0始まり


    '4. CDP切断
    キャンバステスト.ThisCDPBrowser.DisconnectCDP
End Sub

'***************************************************************************************************
'* 機能　　：指定WebView2ワークシート名に、html情報を更新します
'***************************************************************************************************
Sub 既存WebView2ワークシートを更新()
    Const 書き換え先WebView2ワークシート名 As String = "クロック"


    '1. コードエディタpageへ接続
    Dim キャンバステスト As CDPContext
    Set キャンバステスト = ConnectCodeEditor(UseWeb:=True)     'Desktop版Excelで試す場合は、False にします
    If キャンバステスト Is Nothing Then MsgBox "コードエディタへの接続の確認ができませんでした", vbCritical, "Excel interactive-canvas": Exit Sub

    '2. 接続したpageを`workbook.dashboards`API操作アシスト用Classへ預ける
    Dim ExcelDashbords As New ExcelDashboardCollection
    ExcelDashbords.Init キャンバステスト


    '3. 予め、サンプルデータを仕込む
    SampleDataGeneraterFor時計とマウスカーソル追従と編集イベントキャッチ演出 Workbooks(ConnectBookName)

    '4. 書き換え先のWebView2ワークシートを取得
    Dim UpdateWebView2Sheet As ExcelDashboard
    Set UpdateWebView2Sheet = ExcelDashbords.GetItemOrNullObject(書き換え先WebView2ワークシート名)

    'その名前のWebView2ワークシートは、ちゃんととれたか？
    If UpdateWebView2Sheet.IsNullObject Then MsgBox "書き換え先のWebView2ワークシートの検出ができませんでした。" & vbCrLf & "> " & 書き換え先WebView2ワークシート名, vbCritical, "Excel interactive-canvas": キャンバステスト.ThisCDPBrowser.DisconnectCDP: Exit Sub

    '5. 紐づけ情報をセット
    Dim Bindings(0) As Dictionary: Set Bindings(0) = New Dictionary
    Bindings(0).Add "name", "sales": Bindings(0).Add "address", "キャンバス用サンプル!A1:F13"   '`name`は、html素材に合わせるように

    '6. 更新する
    UpdateWebView2Sheet.UpdateProperties html時計とマウスカーソル追従と編集イベントキャッチ演出, Bindings   '※データバインディングあり
'    UpdateWebView2Sheet.UpdateProperties Html_Piano                                                         '※データバインディングなし


    '7. CDP切断
    キャンバステスト.ThisCDPBrowser.DisconnectCDP
End Sub

'***************************************************************************************************
'* 機能　　：指定名称のWebView2ワークシートを削除します
'***************************************************************************************************
Sub 既存WebView2ワークシートを削除()
    '1. コードエディタpageへ接続
    Dim キャンバステスト As CDPContext
    Set キャンバステスト = ConnectCodeEditor(UseWeb:=True)     'Desktop版Excelで試す場合は、False にします
    If キャンバステスト Is Nothing Then MsgBox "コードエディタへの接続の確認ができませんでした", vbCritical, "Excel interactive-canvas": Exit Sub

    '2. 接続したpageを`workbook.dashboards`API操作アシスト用Classへ預ける
    Dim ExcelDashbords As New ExcelDashboardCollection
    ExcelDashbords.Init キャンバステスト


    '3. 簡易ダイアログBoxを開き、何を消すか尋ねる
    Dim DeleteWebView2SheetName As String
    DeleteWebView2SheetName = InputBox("削除するWebView2ワークシートを入力してください", "Excel interactive-canvas")
    If LenB(DeleteWebView2SheetName) = 0 Then キャンバステスト.ThisCDPBrowser.DisconnectCDP: Exit Sub '空 or キャンセル時はここで抜ける

    '4. 削除先のWebView2ワークシートを取得
    Dim DeleteWebView2Sheet As New ExcelDashboard
    Set DeleteWebView2Sheet = ExcelDashbords.GetItemOrNullObject(DeleteWebView2SheetName)

    'その名前のWebView2ワークシートは、ちゃんととれたか？
    If DeleteWebView2Sheet.IsNullObject Then MsgBox "削除先のWebView2ワークシートの検出ができませんでした。" & vbCrLf & "> " & DeleteWebView2SheetName, vbCritical, "Excel interactive-canvas": キャンバステスト.ThisCDPBrowser.DisconnectCDP: Exit Sub

    '5. 削除する
    DeleteWebView2Sheet.Delete


    '6. CDP切断
    キャンバステスト.ThisCDPBrowser.DisconnectCDP
End Sub



'***************************************************************************************************
'                            ■■■ 作ったhtmlをとりあえず置くDemo ■■■
'***************************************************************************************************
Sub 通信テスト()
    '1. コードエディタpageへ接続
    Dim キャンバステスト As CDPContext
    Set キャンバステスト = ConnectCodeEditor(UseWeb:=True)     'Desktop版Excelで試す場合は、False にします
    If キャンバステスト Is Nothing Then MsgBox "コードエディタへの接続の確認ができませんでした", vbCritical, "Excel interactive-canvas": Exit Sub

    '2. 接続したpageを`workbook.dashboards`API操作アシスト用Classへ預ける
    Dim ExcelDashbords As New ExcelDashboardCollection
    ExcelDashbords.Init キャンバステスト


    '3. WebView2ワークシートを挿入
    Dim ClockSheet As ExcelDashboard
'    Set ClockSheet = ExcelDashbords.Add("通信テスト", Html_NetTest)
    Set ClockSheet = ExcelDashbords.Add("ファイル選択ダイアログ", Html_FileImport)


    '4. CDP切断
    キャンバステスト.ThisCDPBrowser.DisconnectCDP
End Sub



'***************************************************************************************************
'                                   ■■■ DumpDemo ■■■
'***************************************************************************************************
'* 機能　　：CDP接続先のブックにあるWebView2ワークシートのhtml情報を指定フォルダへ保存します
'---------------------------------------------------------------------------------------------------
'* 注意事項：・ワークシートから別途情報を取ってる組み方をしてるhtmlの場合はその依存先までは追いません
'            ・CDPの仕組み上、アクティブブックではなく、CDPとして接続しているブック先として考える必要があります
'***************************************************************************************************
Sub StartWebView2SheetDump()
    '1. フォルダパスを、ダイアログで指定
    Dim SaveFolderPath As String
    With Application.FileDialog(4)   'msoFileDialogFolderPicker
        ' 1-1. ダイアログのタイトルを設定
        .Title = "Excel interactive-canvas の保存先を指定してください"

        ' 1-2. ダイアログを表示して、ファイルが選択されたら（-1が返ってきたら）パスを回収
        If .show = -1 Then SaveFolderPath = .SelectedItems(1) Else Exit Sub
    End With

    '1. コードエディタpageへ接続
    Dim キャンバステスト As CDPContext
    Set キャンバステスト = ConnectCodeEditor(UseWeb:=True)     'Desktop版Excelで試す場合は、False にします
    If キャンバステスト Is Nothing Then MsgBox "コードエディタへの接続の確認ができませんでした", vbCritical, "Excel interactive-canvas": Exit Sub

    '2. 接続したpageを`workbook.dashboards`API操作アシスト用Classへ預ける
    Dim ExcelDashbords As New ExcelDashboardCollection
    ExcelDashbords.Init キャンバステスト

    '3. 今あるキャンバス数をチェック
    Dim WebView2SheetCount As Long: WebView2SheetCount = ExcelDashbords.GetCount
    If WebView2SheetCount = 0 Then MsgBox "対象のExcelには1つも、`interactive-canvas`がありません。", vbCritical, "Excel interactive-canvas Dumper": キャンバステスト.ThisCDPBrowser.DisconnectCDP: Exit Sub

    '4. フォルダを作成
    SHCreateDirectoryEx 0, SaveFolderPath, 0

    '5. For Each で取り出す
    Dim WebView2Sheet As ExcelDashboard
    Dim SaveHtmlFile As New CharacterCodeConversion
    Dim i As Long
    For Each WebView2Sheet In ExcelDashbords
        '5-1. Properties は読むたびに Office.js へ問い合わせるので、1回だけ取って使い回す
        Dim Props As BiDiCDPJConv: Set Props = WebView2Sheet.Properties

        '5-2. 保存
        SaveHtmlFile.BytesToSaveFile SaveHtmlFile.BytesFromString(Props.StringKey("content")), SaveFolderPath, WebView2Sheet.Name & "." & Props.StringKey("contentType")    'html保存。見た目の構成コード
        SaveHtmlFile.BytesToSaveFile SaveHtmlFile.BytesFromString(Props.NodeKey("dataBindings").Stringify), SaveFolderPath, WebView2Sheet.Name & ".json"                    'json保存。データバインディング情報
    Next

    '6. 終了サイン
    MsgBox "WebView2ワークシートを構成してるhtmlファイルを保存しました", vbInformation, "Excel interactive-canvas Dumper"
    Shell "C:\windows\explorer.exe """ & SaveFolderPath & "\""", vbNormalFocus

    '7. CDP切断
    キャンバステスト.ThisCDPBrowser.DisconnectCDP
End Sub



'***************************************************************************************************
'                                   ■■■ PDF出力Demo ■■■
'***************************************************************************************************
'* 機能　　：指定のキャンバスを前面に出して、表示中の見た目を PDF で保存します
'---------------------------------------------------------------------------------------------------
'* 詳細説明：・キャンバスの中(sandbox="allow-scripts" の iframe)からは、PDF を出せません。
'              blob の <a download> は `allow-downloads` が無いので保存されず、window.print() は `allow-modals` が無いので無視されます
'            ・そこで VBA から、キャンバスを表示している WebView2 のページ(タイトル「キャンバス」)に、CDP の Page.printToPDF を送ります。
'              Page.printToPDF は、ページでは使えますが、iframe(target)では使えません
'            ・「キャンバス」のページは、読み込んだキャンバスごとに1つあり、URL もタイトルも同じです。そこで、
'              キャンバスの印(#dash=名前)を持つ iframe(target)を探し、その iframe を中に持つページを選びます
'            ・用紙は、キャンバスの iframe の大きさ(CSS px / 96 = インチ)に合わせた、余白 0 の1ページです。文字は文字のまま入ります
'* 注意事項：・PDF になるのは、その時点の画面です。動きのある演出は、その瞬間の1コマになります
'            ・印(location.hash = "dash=名前")を付けていないキャンバス(Copilot が作ったものなど)は、
'              「キャンバス」のページが1つだけのときに限り、印を空文字にして出力できます
'            ・キャンバスのあるブックをアクティブにしてから実行してください。別のブックがアクティブだと、Office.js が InactiveWorkbook で失敗します
'***************************************************************************************************
Sub WebView2ワークシートをPDF出力()
    Const 出力するWebView2ワークシート名 As String = "クロック"
    Const キャンバスの印 As String = "clock"     'html の最初で location.hash = "dash=clock" にしているキャンバス。空文字なら、ページが1つだけのときに使う


    '1. 保存先を、ダイアログで指定
    Dim SavePath As Variant
    SavePath = Application.GetSaveAsFilename(InitialFileName:=出力するWebView2ワークシート名 & ".pdf", FileFilter:="PDF ファイル (*.pdf),*.pdf", Title:="キャンバスの PDF の保存先を指定してください")
    If VarType(SavePath) = vbBoolean Then Exit Sub   'キャンセル

    '2. PDF にして保存
    Dim ErrMsg As String
    ErrMsg = WebView2SheetToPdf(出力するWebView2ワークシート名, キャンバスの印, CStr(SavePath))
    If LenB(ErrMsg) Then
        MsgBox ErrMsg, vbCritical, "Excel interactive-canvas"
    Else
        MsgBox "キャンバスを PDF で保存しました" & vbCrLf & "> " & SavePath, vbInformation, "Excel interactive-canvas"
    End If
End Sub

'***************************************************************************************************
'* 機能　　：指定のキャンバスを前面に出して、PDF で保存します(ダイアログを出さない本体)
'---------------------------------------------------------------------------------------------------
'* 返り値　：うまくいったら空文字。だめだったら、その理由
'* 引数　　：WebView2SheetName  キャンバス名
'            CanvasId           キャンバスの印(#dash=名前 の「名前」)。空文字なら、「キャンバス」のページが1つだけのときに使う
'            SavePath           保存先のフルパス(.pdf)
'***************************************************************************************************
Function WebView2SheetToPdf(WebView2SheetName As String, CanvasId As String, SavePath As String) As String
    '1. コードエディタpageへ接続
    Dim キャンバステスト As CDPContext
    Set キャンバステスト = ConnectCodeEditor(UseWeb:=True)     'Desktop版Excelで試す場合は、False にします
    If キャンバステスト Is Nothing Then WebView2SheetToPdf = "コードエディタへの接続の確認ができませんでした": Exit Function

    '2. 接続したpageを`workbook.dashboards`API操作アシスト用Classへ預ける
    Dim ExcelDashboards As New ExcelDashboardCollection
    ExcelDashboards.Init キャンバステスト

    '3. 出力するキャンバスを取って、前面に出す(捨てられていたキャンバスは、ここで読み込み直されます)
    Dim PdfWebView2Sheet As ExcelDashboard
    Set PdfWebView2Sheet = ExcelDashboards.GetItemOrNullObject(WebView2SheetName)
    If PdfWebView2Sheet.IsNullObject Then
        WebView2SheetToPdf = "出力するWebView2ワークシートの検出ができませんでした。" & vbCrLf & "> " & WebView2SheetName
    Else
        PdfWebView2Sheet.Activate

        '4. そのキャンバスを表示しているページを探す(読み込みを待つため、数秒探します)
        Dim CanvasPage As CDPContext
        Set CanvasPage = FindCanvasPage(キャンバステスト.ThisCDPBrowser, CanvasId, 10)

        '5. PDF にして保存
        If CanvasPage Is Nothing Then
            WebView2SheetToPdf = "キャンバスを表示しているページが見つかりませんでした。" & vbCrLf & "> #dash=" & CanvasId
        ElseIf Not SaveCanvasPdf(CanvasPage, SavePath) Then
            WebView2SheetToPdf = "PDF にできませんでした(キャンバスの大きさが取れない、または Page.printToPDF が失敗しました)"
        End If
    End If

    '6. CDP切断
    キャンバステスト.ThisCDPBrowser.DisconnectCDP
End Function

'***************************************************************************************************
'* 機能　　：キャンバスを表示している WebView2 のページ(タイトル「キャンバス」)を探して、その CDPContext を返します
'---------------------------------------------------------------------------------------------------
'* 返り値　：見つかったページの CDPContext。見つからなければ Nothing
'* 引数　　：Browser        コードエディターと同じ接続の CDPBrowser
'            CanvasId       キャンバスの印(#dash=名前 の「名前」)。空文字なら、「キャンバス」のページが1つだけのときに、それを返します
'            RetrySecond    見つかるまで探し続ける秒数(0 なら1回だけ)
'---------------------------------------------------------------------------------------------------
'* 詳細説明：1. iframe(target)を順に Page.getFrameTree で覗き、子フレームに「#dash=名前」がある iframe の targetId を控える
'            2. 「キャンバス」のページを順に覗き、iframe 要素の frameId(DOM.describeNode)が 1. の targetId と同じページを選ぶ
'               (別プロセスの iframe では、iframe 要素の frameId と、その iframe(target)の targetId が同じ値になります)
'            覗く用の CDPContext は1つだけ作り、SessionID を付け替えて使い回します
'***************************************************************************************************
Private Function FindCanvasPage(Browser As CDPBrowser, CanvasId As String, Optional RetrySecond As Double) As CDPContext
    Dim timerStart As Double: timerStart = CDPHelpers.TimerCounter
    Dim Scanner As CDPContext, Targets As BiDiCDPJConv, Info As BiDiCDPJConv
    Dim i As Long, FrameTargetId As String, PageCount As Long, LastPageId As String

    Do
        '0. 覗く用の CDPContext を用意する(「キャンバス」のページが1つも無ければ、まだ探せない)
        If Scanner Is Nothing Then Set Scanner = Browser.getTab(tabName:="キャンバス")

        If Not Scanner Is Nothing Then
            Set Targets = Browser.ExecuteCDP("Target.getTargets").NodeKey("targetInfos")

            '1. 印のある iframe(target)を探す
            FrameTargetId = vbNullString
            If LenB(CanvasId) Then
                For i = 0 To Targets.Count - 1
                    Set Info = Targets.NodeAt(i)
                    If Info.StringKey("type") = "iframe" Then
                        If PointTo(Browser, Scanner, Info.StringKey("targetId")) Then
                            If HasCanvasMark(Scanner, CanvasId) Then FrameTargetId = Info.StringKey("targetId"): Exit For
                        End If
                    End If
                Next
            End If

            '2. 「キャンバス」のページを順に覗いて、1. の iframe を持つページを選ぶ
            PageCount = 0
            For i = 0 To Targets.Count - 1
                Set Info = Targets.NodeAt(i)
                If Info.StringKey("type") = "page" And Info.StringKey("title") = "キャンバス" Then
                    PageCount = PageCount + 1
                    LastPageId = Info.StringKey("targetId")
                    If LenB(FrameTargetId) Then
                        If PointTo(Browser, Scanner, LastPageId) Then
                            If IframeFrameId(Scanner) = FrameTargetId Then Set FindCanvasPage = Scanner: Exit Function
                        End If
                    End If
                End If
            Next

            '3. 印が空文字なら、「キャンバス」のページが1つだけのときに限り、それを返す
            If LenB(CanvasId) = 0 And PageCount = 1 Then
                If PointTo(Browser, Scanner, LastPageId) Then Set FindCanvasPage = Scanner: Exit Function
            End If
        End If

        '4. 見つからなければ、少し待って探し直す(RetrySecond まで)
        If CDPHelpers.TimerCounter - timerStart >= RetrySecond * 1000 Then Exit Function
        CDPHelpers.Sleep 0.5
    Loop
End Function

'***************************************************************************************************
'* 機能　　：覗く用の CDPContext を、指定の target に付け替えます
'---------------------------------------------------------------------------------------------------
'* 返り値　：付け替えられた(または既にその target だった)ら True
'***************************************************************************************************
Private Function PointTo(Browser As CDPBrowser, Scanner As CDPContext, TargetId As String) As Boolean
    If Scanner.CurrentTargetID <> TargetId Then
        '消えかけの target などで失敗しても、呼び出し元は次の target へ進む
        Dim SessionId As String
        On Error Resume Next
        SessionId = Browser.attachToTab(TargetId)
        If LenB(SessionId) Then Scanner.CurrentSessionID = SessionId
        On Error GoTo 0
    End If
    PointTo = (Scanner.CurrentTargetID = TargetId)
End Function

'***************************************************************************************************
'* 機能　　：その iframe(target)の子フレームに、キャンバスの印(#dash=名前)があるかを返します
'***************************************************************************************************
Private Function HasCanvasMark(Frame As CDPContext, CanvasId As String) As Boolean
    Dim Tree As BiDiCDPJConv
    Set Tree = Frame.ExecuteCDP("Page.getFrameTree", StopCDPError:=False)
    If Tree Is Nothing Then Exit Function
    HasCanvasMark = InStr(Tree.Stringify, "#dash=" & CanvasId & """") > 0
End Function

'***************************************************************************************************
'* 機能　　：「キャンバス」のページにある iframe 要素の frameId を返します(無ければ空文字)
'***************************************************************************************************
Private Function IframeFrameId(PageCtx As CDPContext) As String
    Dim params As Dictionary, r As BiDiCDPJConv, NodeId As Double

    '1. ドキュメントの根
    Set r = PageCtx.ExecuteCDP("DOM.getDocument", StopCDPError:=False)
    If r Is Nothing Then Exit Function
    NodeId = r.NodeKey("root").NumberKey("nodeId")

    '2. iframe 要素
    Set params = New Dictionary
    params.Add "nodeId", CLng(NodeId)
    params.Add "selector", "iframe"
    Set r = PageCtx.ExecuteCDP("DOM.querySelector", params, False)
    If r Is Nothing Then Exit Function
    NodeId = r.NumberKey("nodeId")
    If NodeId = 0 Then Exit Function

    '3. その frameId
    Set params = New Dictionary
    params.Add "nodeId", CLng(NodeId)
    Set r = PageCtx.ExecuteCDP("DOM.describeNode", params, False)
    If r Is Nothing Then Exit Function
    If r.NodeKey("node").ExistsKey("frameId") Then IframeFrameId = r.NodeKey("node").StringKey("frameId")
End Function

'***************************************************************************************************
'* 機能　　：「キャンバス」のページを、キャンバスの iframe の大きさの PDF にして保存します
'---------------------------------------------------------------------------------------------------
'* 返り値　：保存できたら True
'* 引数　　：CanvasPage     FindCanvasPage で見つけたページ
'            SavePath       保存先のフルパス(.pdf)
'---------------------------------------------------------------------------------------------------
'* 詳細説明：iframe の高さは、キャンバスの中身の高さに合わせて伸びるので、縦に長いキャンバスも1ページに収まります
'***************************************************************************************************
Private Function SaveCanvasPdf(CanvasPage As CDPContext, SavePath As String) As Boolean
    Dim params As Dictionary, r As BiDiCDPJConv, Size() As String
    Dim timerStart As Double: timerStart = CDPHelpers.TimerCounter

    '1. キャンバスの iframe の大きさ(CSS px)を測る。前面に出した直後は 0 のことがあるので、数秒待つ
    Set params = New Dictionary
    params.Add "expression", "(() => { const f = document.querySelector('iframe'); if (!f) return '0,0'; const b = f.getBoundingClientRect(); return Math.ceil(b.width) + ',' + Math.ceil(b.height); })()"
    params.Add "returnByValue", True
    Do
        Set r = CanvasPage.ExecuteCDP("Runtime.evaluate", params, False)
        If Not r Is Nothing Then
            Size = Split(r.NodeKey("result").StringKey("value"), ",")
            If UBound(Size) >= 1 Then
                If Val(Size(0)) > 0 And Val(Size(1)) > 0 Then Exit Do
            End If
        End If
        If CDPHelpers.TimerCounter - timerStart >= 5000 Then Exit Function
        CDPHelpers.Sleep 0.3
    Loop
    CDPHelpers.Sleep 0.5   '描き終わるのを少し待つ

    '2. 用紙をその大きさにして、余白 0 の1ページで PDF にする
    Set params = New Dictionary
    params.Add "printBackground", True
    params.Add "paperWidth", Val(Size(0)) / 96
    params.Add "paperHeight", Val(Size(1)) / 96
    params.Add "marginTop", 0
    params.Add "marginBottom", 0
    params.Add "marginLeft", 0
    params.Add "marginRight", 0
    params.Add "pageRanges", "1"
    Set r = CanvasPage.ExecuteCDP("Page.printToPDF", params, False)
    If r Is Nothing Then Exit Function

    '3. base64 をバイト配列に戻して保存する
    Dim PdfBytes() As Byte: PdfBytes = WebCrypto.Decode(r.StringKey("data"), edfBase64)
    Dim SaveFile As New CharacterCodeConversion
    SaveFile.BytesToSaveFile PdfBytes, Left$(SavePath, InStrRev(SavePath, "\") - 1), Mid$(SavePath, InStrRev(SavePath, "\") + 1)
    SaveCanvasPdf = True
End Function



'***************************************************************************************************
'                                   ■■■ html素材 ■■■
'***************************************************************************************************
Private Function html時計とマウスカーソル追従演出() As String
    '確保数
    InitHtmlList(vbLf) = 69    '行数 - 1(JSList の上限)

    '本体コード
    SetHtml = "<!DOCTYPE html>"
    SetHtml = "<html lang=""ja"">"
    SetHtml = "<head>"
    SetHtml = "<meta charset=""utf-8"">"
    SetHtml = "<title>リアルタイム演出テスト</title>"
    SetHtml = "<style>"
    SetHtml = "html,body{margin:0;overflow:hidden;background:#0b1020;color:#e2e8f0;font-family:""Segoe UI"",""Meiryo"",sans-serif;cursor:none}"
    SetHtml = "#stage{position:relative;height:640px;overflow:hidden}"
    SetHtml = "#fx{position:absolute;left:0;top:0}"
    SetHtml = ".hud{position:absolute;left:32px;top:28px;pointer-events:none}"
    SetHtml = "h1{margin:0;font-size:22px;color:#7dd3fc;letter-spacing:.05em}"
    SetHtml = "#digital{font-size:72px;font-weight:700;font-variant-numeric:tabular-nums;color:#fde68a;text-shadow:0 0 18px rgba(253,230,138,.6)}"
    SetHtml = "#date{opacity:.75}"
    SetHtml = "#stat{margin-top:10px;font-size:12px;opacity:.6}"
    SetHtml = "#analog{position:absolute;right:40px;top:30px;pointer-events:none}"
    SetHtml = "</style>"
    SetHtml = "</head>"
    SetHtml = "<body>"
    SetHtml = "<div id=""stage""><canvas id=""fx""></canvas>"
    SetHtml = "<div class=""hud"">"
    SetHtml = "<h1>Excel のシートの中で JavaScript が動いています</h1>"
    SetHtml = "<div id=""digital"">--:--:--</div>"
    SetHtml = "<div id=""date""></div>"
    SetHtml = "<div id=""stat""></div>"
    SetHtml = "</div>"
    SetHtml = "<canvas id=""analog"" width=""220"" height=""220""></canvas></div>"
    SetHtml = "<script>"
    SetHtml = "try { location.hash = ""dash=clock""; } catch (e) { }"
    SetHtml = "(function () {"
    SetHtml = "  var fx = document.getElementById('fx'), g = fx.getContext('2d');"
    SetHtml = "  var an = document.getElementById('analog'), ag = an.getContext('2d');"
    SetHtml = "  var W, H, parts = [], mouse = { x: -999, y: -999, moves: 0 }, frames = 0, t0 = performance.now();"
    SetHtml = "  var stage = document.getElementById('stage');"
    SetHtml = "  function size() { W = fx.width = stage.clientWidth; H = fx.height = stage.clientHeight; }"
    SetHtml = "  size(); addEventListener('resize', size);"
    SetHtml = "  addEventListener('mousemove', function (e) {"
    SetHtml = "    var b = stage.getBoundingClientRect(); mouse.x = e.clientX - b.left; mouse.y = e.clientY - b.top; mouse.moves++;"
    SetHtml = "    for (var i = 0; i < 4; i++) parts.push({ x: mouse.x, y: mouse.y, vx: (Math.random() - .5) * 3, vy: (Math.random() - .5) * 3 - 1, life: 1, hue: (performance.now() / 10) % 360 });"
    SetHtml = "  });"
    SetHtml = "  function analog(d) {"
    SetHtml = "    var c = 110, r = 100; ag.clearRect(0, 0, 220, 220);"
    SetHtml = "    ag.strokeStyle = 'rgba(125,211,252,.5)'; ag.lineWidth = 3; ag.beginPath(); ag.arc(c, c, r, 0, Math.PI * 2); ag.stroke();"
    SetHtml = "    for (var i = 0; i < 12; i++) { var a = i * Math.PI / 6; ag.beginPath(); ag.moveTo(c + Math.sin(a) * 88, c - Math.cos(a) * 88); ag.lineTo(c + Math.sin(a) * 98, c - Math.cos(a) * 98); ag.stroke(); }"
    SetHtml = "    var ms = d.getMilliseconds(), s = d.getSeconds() + ms / 1000, m = d.getMinutes() + s / 60, h = (d.getHours() % 12) + m / 60;"
    SetHtml = "    function hand(v, len, w, col) { var a = v * Math.PI * 2; ag.strokeStyle = col; ag.lineWidth = w; ag.lineCap = 'round'; ag.beginPath(); ag.moveTo(c, c); ag.lineTo(c + Math.sin(a) * len, c - Math.cos(a) * len); ag.stroke(); }"
    SetHtml = "    hand(h / 12, 52, 6, '#e2e8f0'); hand(m / 60, 76, 4, '#7dd3fc'); hand(s / 60, 88, 2, '#f472b6');"
    SetHtml = "  }"
    SetHtml = "  function loop(now) {"
    SetHtml = "    frames++;"
    SetHtml = "    g.fillStyle = 'rgba(11,16,32,.22)'; g.fillRect(0, 0, W, H);"
    SetHtml = "    for (var i = parts.length - 1; i >= 0; i--) {"
    SetHtml = "      var p = parts[i]; p.x += p.vx; p.y += p.vy; p.vy += .04; p.life -= .015;"
    SetHtml = "      if (p.life <= 0) { parts.splice(i, 1); continue; }"
    SetHtml = "      g.fillStyle = 'hsla(' + p.hue + ',90%,65%,' + p.life + ')'; g.beginPath(); g.arc(p.x, p.y, 3 + p.life * 5, 0, Math.PI * 2); g.fill();"
    SetHtml = "    }"
    SetHtml = "    if (mouse.moves) { g.strokeStyle = 'rgba(253,230,138,.9)'; g.lineWidth = 2; g.beginPath(); g.arc(mouse.x, mouse.y, 14 + Math.sin(now / 150) * 4, 0, Math.PI * 2); g.stroke(); }"
    SetHtml = "    var d = new Date();"
    SetHtml = "    document.getElementById('digital').textContent = d.toLocaleTimeString('ja-JP');"
    SetHtml = "    document.getElementById('date').textContent = d.toLocaleDateString('ja-JP', { year: 'numeric', month: 'long', day: 'numeric', weekday: 'long' });"
    SetHtml = "    analog(d);"
    SetHtml = "    var fps = Math.round(frames * 1000 / (now - t0 + 1));"
    SetHtml = "    document.getElementById('stat').textContent = 'frames ' + frames + ' / 約' + fps + 'fps / mousemove ' + mouse.moves + ' 回 / 粒 ' + parts.length;"
    SetHtml = "    window.__fx = { h: document.documentElement.scrollHeight, frames: frames, fps: fps, moves: mouse.moves, x: mouse.x, y: mouse.y, parts: parts.length, clock: d.toLocaleTimeString('ja-JP') };"
    SetHtml = "    requestAnimationFrame(loop);"
    SetHtml = "  }"
    SetHtml = "  requestAnimationFrame(loop);"
    SetHtml = "})();"
    SetHtml = "</script>"
    SetHtml = "</body>"
    SetHtml = "</html>"

    '返却
    html時計とマウスカーソル追従演出 = SetHtml
End Function

Private Function html時計とマウスカーソル追従と編集イベントキャッチ演出() As String
    '確保数
    InitHtmlList(vbLf) = 113    '行数 - 1(JSList の上限)

    SetHtml = "<!DOCTYPE html>"
    SetHtml = "<html lang=""ja"">"
    SetHtml = "<head>"
    SetHtml = "<meta charset=""utf-8"">"
    SetHtml = "<title>リアルタイム演出＋変更履歴</title>"
    SetHtml = "<style>"
    SetHtml = "html,body{margin:0;overflow:hidden;background:#0b1020;color:#e2e8f0;font-family:""Segoe UI"",""Meiryo"",sans-serif;cursor:none}"
    SetHtml = "#stage{position:relative;height:700px;overflow:hidden}"
    SetHtml = "#fx{position:absolute;left:0;top:0}"
    SetHtml = ".hud{position:absolute;left:32px;top:28px;pointer-events:none}"
    SetHtml = "h1{margin:0;font-size:22px;color:#7dd3fc;letter-spacing:.05em}"
    SetHtml = "#digital{font-size:72px;font-weight:700;font-variant-numeric:tabular-nums;color:#fde68a;text-shadow:0 0 18px rgba(253,230,138,.6)}"
    SetHtml = "#date{opacity:.75}"
    SetHtml = "#stat{margin-top:10px;font-size:12px;opacity:.6}"
    SetHtml = "#analog{position:absolute;right:40px;top:30px;pointer-events:none}"
    SetHtml = "#hist{position:absolute;left:32px;right:32px;top:270px;bottom:24px;background:rgba(15,23,42,.78);border:1px solid rgba(125,211,252,.35);border-radius:10px;padding:10px 14px;overflow:auto;cursor:default}"
    SetHtml = "#hist h2{margin:0 0 4px;font-size:15px;color:#7dd3fc}"
    SetHtml = "#hstat{font-size:12px;opacity:.7;margin-bottom:6px}"
    SetHtml = "#htab{border-collapse:collapse;width:100%;font-size:13px}"
    SetHtml = "#htab td{padding:4px 8px;border-bottom:1px solid rgba(255,255,255,.08);vertical-align:top}"
    SetHtml = "#htab tr.new td{background:rgba(253,230,138,.18)}"
    SetHtml = ".chg{color:#fde68a}"
    SetHtml = "</style>"
    SetHtml = "</head>"
    SetHtml = "<body>"
    SetHtml = "<div id=""stage""><canvas id=""fx""></canvas>"
    SetHtml = "<div class=""hud"">"
    SetHtml = "<h1>Excel のシートの中で JavaScript が動いています</h1>"
    SetHtml = "<div id=""digital"">--:--:--</div>"
    SetHtml = "<div id=""date""></div>"
    SetHtml = "<div id=""stat""></div>"
    SetHtml = "</div>"
    SetHtml = "<canvas id=""analog"" width=""220"" height=""220""></canvas>"
    SetHtml = "<div id=""hist""><h2>変更履歴（dataBindingKeyChanged）</h2><div id=""hstat""></div><table id=""htab""></table></div></div>"
    SetHtml = "<script>"
    SetHtml = "try { location.hash = ""dash=history""; } catch (e) { }"
    SetHtml = "(function () {"
    SetHtml = "  var fx = document.getElementById('fx'), g = fx.getContext('2d');"
    SetHtml = "  var an = document.getElementById('analog'), ag = an.getContext('2d');"
    SetHtml = "  var W, H, parts = [], mouse = { x: -999, y: -999, moves: 0 }, frames = 0, t0 = performance.now();"
    SetHtml = "  var stage = document.getElementById('stage');"
    SetHtml = "  function size() { W = fx.width = stage.clientWidth; H = fx.height = stage.clientHeight; }"
    SetHtml = "  size(); addEventListener('resize', size);"
    SetHtml = "  addEventListener('mousemove', function (e) {"
    SetHtml = "    var b = stage.getBoundingClientRect(); mouse.x = e.clientX - b.left; mouse.y = e.clientY - b.top; mouse.moves++;"
    SetHtml = "    for (var i = 0; i < 4; i++) parts.push({ x: mouse.x, y: mouse.y, vx: (Math.random() - .5) * 3, vy: (Math.random() - .5) * 3 - 1, life: 1, hue: (performance.now() / 10) % 360 });"
    SetHtml = "  });"
    SetHtml = "  function analog(d) {"
    SetHtml = "    var c = 110, r = 100; ag.clearRect(0, 0, 220, 220);"
    SetHtml = "    ag.strokeStyle = 'rgba(125,211,252,.5)'; ag.lineWidth = 3; ag.beginPath(); ag.arc(c, c, r, 0, Math.PI * 2); ag.stroke();"
    SetHtml = "    for (var i = 0; i < 12; i++) { var a = i * Math.PI / 6; ag.beginPath(); ag.moveTo(c + Math.sin(a) * 88, c - Math.cos(a) * 88); ag.lineTo(c + Math.sin(a) * 98, c - Math.cos(a) * 98); ag.stroke(); }"
    SetHtml = "    var ms = d.getMilliseconds(), s = d.getSeconds() + ms / 1000, m = d.getMinutes() + s / 60, h = (d.getHours() % 12) + m / 60;"
    SetHtml = "    function hand(v, len, w, col) { var a = v * Math.PI * 2; ag.strokeStyle = col; ag.lineWidth = w; ag.lineCap = 'round'; ag.beginPath(); ag.moveTo(c, c); ag.lineTo(c + Math.sin(a) * len, c - Math.cos(a) * len); ag.stroke(); }"
    SetHtml = "    hand(h / 12, 52, 6, '#e2e8f0'); hand(m / 60, 76, 4, '#7dd3fc'); hand(s / 60, 88, 2, '#f472b6');"
    SetHtml = "  }"
    SetHtml = "  function loop(now) {"
    SetHtml = "    frames++;"
    SetHtml = "    g.fillStyle = 'rgba(11,16,32,.22)'; g.fillRect(0, 0, W, H);"
    SetHtml = "    for (var i = parts.length - 1; i >= 0; i--) {"
    SetHtml = "      var p = parts[i]; p.x += p.vx; p.y += p.vy; p.vy += .04; p.life -= .015;"
    SetHtml = "      if (p.life <= 0) { parts.splice(i, 1); continue; }"
    SetHtml = "      g.fillStyle = 'hsla(' + p.hue + ',90%,65%,' + p.life + ')'; g.beginPath(); g.arc(p.x, p.y, 3 + p.life * 5, 0, Math.PI * 2); g.fill();"
    SetHtml = "    }"
    SetHtml = "    if (mouse.moves) { g.strokeStyle = 'rgba(253,230,138,.9)'; g.lineWidth = 2; g.beginPath(); g.arc(mouse.x, mouse.y, 14 + Math.sin(now / 150) * 4, 0, Math.PI * 2); g.stroke(); }"
    SetHtml = "    var d = new Date();"
    SetHtml = "    document.getElementById('digital').textContent = d.toLocaleTimeString('ja-JP');"
    SetHtml = "    document.getElementById('date').textContent = d.toLocaleDateString('ja-JP', { year: 'numeric', month: 'long', day: 'numeric', weekday: 'long' });"
    SetHtml = "    analog(d);"
    SetHtml = "    var fps = Math.round(frames * 1000 / (now - t0 + 1));"
    SetHtml = "    document.getElementById('stat').textContent = 'frames ' + frames + ' / 約' + fps + 'fps / mousemove ' + mouse.moves + ' 回 / 粒 ' + parts.length;"
    SetHtml = "    window.__fx = { h: document.documentElement.scrollHeight, frames: frames, fps: fps, moves: mouse.moves, x: mouse.x, y: mouse.y, parts: parts.length, clock: d.toLocaleTimeString('ja-JP') };"
    SetHtml = "    requestAnimationFrame(loop);"
    SetHtml = "  }"
    SetHtml = "  requestAnimationFrame(loop);"
    SetHtml = "  // ---- 変更履歴: dataBindingKeyChanged を受けたら読み直して、前回との差分セルを並べる ----"
    SetHtml = "  var prev = null, evCount = 0, msgTypes = {}, hist = [];"
    SetHtml = "  function colName(i) { var s = ''; i++; while (i > 0) { var m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); } return s; }"
    SetHtml = "  function esc(v) { return String(v).replace(/[&<>]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;' }[c]; }); }"
    SetHtml = "  function render() {"
    SetHtml = "    document.getElementById('hstat').textContent = 'イベント ' + evCount + ' 回 / 受信メッセージ ' + JSON.stringify(msgTypes);"
    SetHtml = "    document.getElementById('htab').innerHTML = hist.map(function (h, i) {"
    SetHtml = "      var chg = h.changes.length ? h.changes.slice(0, 6).map(function (c) { return '<span class=""chg"">' + esc(c.addr) + '</span>(' + esc(c.head) + ') ' + esc(c.from) + ' → ' + esc(c.to); }).join('<br>') + (h.changes.length > 6 ? '<br>…ほか ' + (h.changes.length - 6) + ' セル' : '') : '(差分なし)';"
    SetHtml = "      return '<tr' + (i === 0 ? ' class=""new""' : '') + '><td>' + esc(h.time) + '</td><td>' + esc(h.src) + '</td><td>' + esc(h.detail) + '</td><td>' + chg + '</td></tr>';"
    SetHtml = "    }).join('');"
    SetHtml = "    window.__hist = { evCount: evCount, msgTypes: msgTypes, hist: hist.slice(0, 10) };"
    SetHtml = "  }"
    SetHtml = "  async function snapshot(src, detail) {"
    SetHtml = "    var t = new Date().toLocaleTimeString('ja-JP'), changes = [];"
    SetHtml = "    try {"
    SetHtml = "      var rows = JSON.parse(await window.getDataBindingValue('sales'));"
    SetHtml = "      if (prev) {"
    SetHtml = "        for (var r = 0; r < Math.max(prev.length, rows.length); r++) {"
    SetHtml = "          var a = prev[r] || [], b = rows[r] || [];"
    SetHtml = "          for (var c = 0; c < Math.max(a.length, b.length); c++) {"
    SetHtml = "            var x = a[c] == null ? '' : String(a[c]), y = b[c] == null ? '' : String(b[c]);"
    SetHtml = "            if (x !== y) changes.push({ addr: colName(c) + (r + 1), head: rows[0] ? rows[0][c] : '', from: x, to: y });"
    SetHtml = "          }"
    SetHtml = "        }"
    SetHtml = "      } else {"
    SetHtml = "        changes.push({ addr: 'A1:' + colName((rows[0] || []).length - 1) + rows.length, head: '初期', from: '', to: rows.length + ' 行を取得' });"
    SetHtml = "      }"
    SetHtml = "      prev = rows;"
    SetHtml = "    } catch (e) { changes.push({ addr: '-', head: 'NG', from: '', to: String(e) }); }"
    SetHtml = "    hist.unshift({ time: t, src: src, detail: detail == null ? '' : JSON.stringify(detail), changes: changes });"
    SetHtml = "    if (hist.length > 50) hist.pop();"
    SetHtml = "    render();"
    SetHtml = "  }"
    SetHtml = "  addEventListener('dataBindingKeyChanged', function (ev) { evCount++; snapshot('event', ev.detail); });"
    SetHtml = "  addEventListener('message', function (ev) { var d = ev.data, k = d && d.type ? String(d.type) : typeof d; msgTypes[k] = (msgTypes[k] || 0) + 1; render(); });"
    SetHtml = "  snapshot('初期読み込み', null);"
    SetHtml = "})();"
    SetHtml = "</script>"
    SetHtml = "</body>"
    SetHtml = "</html>"

    '返却
    html時計とマウスカーソル追従と編集イベントキャッチ演出 = SetHtml
End Function

'***************************************************************************************************
'* 機能　　：キャンバスピアノ。2オクターブの鍵盤を、クリックかキーボード(A W S E D F T G Y H U J K …)で弾けます
'---------------------------------------------------------------------------------------------------
'* データ連携：なし
'* 詳細説明：・音色は ピアノ風 / サイン波 / ファミコン風 / シンセ。音は Web Audio でその場で合成します
'            ・「音階を鳴らす」「和音を鳴らす」ボタン付き。下に、出ている音の波形を表示します
'            ・状態は window.__piano で見られます
'* 注意事項：ブラウザーの決まりで、最初にクリックするまで音は出ません。VBA から鳴らすときは、jsEval の userGesture:=True を付けます
'***************************************************************************************************
Private Function Html_Piano() As String
    InitHtmlList(vbLf) = 136    '行数 - 1(JSList の上限)

    SetHtml = "<!DOCTYPE html>"
    SetHtml = "<html lang=""ja"">"
    SetHtml = "<head>"
    SetHtml = "<meta charset=""utf-8"">"
    SetHtml = "<title>キャンバスピアノ</title>"
    SetHtml = "<style>"
    SetHtml = "*{box-sizing:border-box}"
    SetHtml = "html,body{margin:0;background:#1e1b4b;color:#e0e7ff;font-family:""Segoe UI"",""Meiryo"",sans-serif;user-select:none}"
    SetHtml = ".w{padding:20px 28px;min-height:560px}"
    SetHtml = "h1{margin:0 0 4px;font-size:22px;color:#c4b5fd}"
    SetHtml = ".sub{font-size:13px;opacity:.75;margin-bottom:12px}"
    SetHtml = ".bar{display:flex;gap:10px;align-items:center;flex-wrap:wrap;margin-bottom:14px;font-size:13px}"
    SetHtml = ".bar button,.bar select{padding:7px 14px;border-radius:8px;border:1px solid #6366f1;background:#312e81;color:#e0e7ff;font:inherit;cursor:pointer}"
    SetHtml = ".bar button:hover{background:#4338ca}"
    SetHtml = "#state{padding:4px 10px;border-radius:999px;background:#334155}"
    SetHtml = "#state.run{background:#15803d}"
    SetHtml = ".piano{position:relative;height:220px;display:flex;border-radius:0 0 10px 10px;overflow:hidden;box-shadow:0 10px 30px rgba(0,0,0,.4)}"
    SetHtml = ".white{flex:1;background:linear-gradient(#fff,#e5e7eb);border-right:1px solid #9ca3af;position:relative;display:flex;align-items:flex-end;justify-content:center;padding-bottom:10px;color:#64748b;font-size:12px;cursor:pointer}"
    SetHtml = ".white.on{background:linear-gradient(#c7d2fe,#a5b4fc)}"
    SetHtml = ".black{position:absolute;top:0;height:62%;background:linear-gradient(#111827,#374151);border-radius:0 0 6px 6px;z-index:2;display:flex;align-items:flex-end;justify-content:center;padding-bottom:8px;color:#9ca3af;font-size:11px;cursor:pointer}"
    SetHtml = ".black.on{background:linear-gradient(#4338ca,#6366f1)}"
    SetHtml = "#viz{width:100%;height:90px;margin-top:16px;background:#0f0d2e;border-radius:10px}"
    SetHtml = "#log{margin-top:10px;font-size:12px;opacity:.8;min-height:1.4em}"
    SetHtml = "</style>"
    SetHtml = "</head>"
    SetHtml = "<body>"
    SetHtml = "<div class=""w"">"
    SetHtml = "<h1>キャンバスピアノ（Web Audio）</h1>"
    SetHtml = "<div class=""sub"">鍵盤をクリック、またはキーボードで演奏（下段 A W S E D F T G Y H U J K … / 上段 O L P ;）。音は Web Audio でその場で合成しています</div>"
    SetHtml = "<div class=""bar"">"
    SetHtml = "  <span id=""state"">音声: 未開始</span>"
    SetHtml = "  <label>音色 <select id=""wave""><option value=""piano"">ピアノ風</option><option value=""sine"">サイン波</option><option value=""square"">ファミコン風</option><option value=""sawtooth"">シンセ</option></select></label>"
    SetHtml = "  <button id=""scale"">音階を鳴らす</button>"
    SetHtml = "  <button id=""chord"">和音を鳴らす</button>"
    SetHtml = "</div>"
    SetHtml = "<div class=""piano"" id=""piano""></div>"
    SetHtml = "<canvas id=""viz""></canvas>"
    SetHtml = "<div id=""log""></div>"
    SetHtml = "</div>"
    SetHtml = "<script>"
    SetHtml = "try { location.hash = ""dash=piano""; } catch (e) { }"
    SetHtml = "(function () {"
    SetHtml = "  var st = { ctxState: 'none', played: 0, errors: [], sampleRate: 0, last: '' };"
    SetHtml = "  window.__piano = st;"
    SetHtml = "  var ctx = null, master = null, analyser = null;"
    SetHtml = "  var NAMES = ['ド', 'ド#', 'レ', 'レ#', 'ミ', 'ファ', 'ファ#', 'ソ', 'ソ#', 'ラ', 'ラ#', 'シ'];"
    SetHtml = "  var KEYS = ['a', 'w', 's', 'e', 'd', 'f', 't', 'g', 'y', 'h', 'u', 'j', 'k', 'o', 'l', 'p', ';'];"
    SetHtml = "  var START = 60, COUNT = 24, keyEls = {};"
    SetHtml = "  function freq(m) { return 440 * Math.pow(2, (m - 69) / 12); }"
    SetHtml = "  function ensure() {"
    SetHtml = "    try {"
    SetHtml = "      if (!ctx) {"
    SetHtml = "        ctx = new (window.AudioContext || window.webkitAudioContext)();"
    SetHtml = "        master = ctx.createGain(); master.gain.value = 0.5;"
    SetHtml = "        analyser = ctx.createAnalyser(); analyser.fftSize = 1024;"
    SetHtml = "        master.connect(analyser); analyser.connect(ctx.destination);"
    SetHtml = "        st.sampleRate = ctx.sampleRate;"
    SetHtml = "        ctx.onstatechange = paintState;"
    SetHtml = "      }"
    SetHtml = "      if (ctx.state === 'suspended') ctx.resume();"
    SetHtml = "    } catch (e) { st.errors.push(String(e)); }"
    SetHtml = "    paintState();"
    SetHtml = "  }"
    SetHtml = "  function paintState() {"
    SetHtml = "    st.ctxState = ctx ? ctx.state : 'none';"
    SetHtml = "    var el = document.getElementById('state');"
    SetHtml = "    el.textContent = '音声: ' + (ctx ? ctx.state : '未開始') + (ctx ? '（' + ctx.sampleRate + ' Hz）' : '');"
    SetHtml = "    el.className = ctx && ctx.state === 'running' ? 'run' : '';"
    SetHtml = "  }"
    SetHtml = "  function play(m, when, dur) {"
    SetHtml = "    ensure(); if (!ctx) return;"
    SetHtml = "    var t = (when || ctx.currentTime) + 0.005, d = dur || 1.4, f = freq(m), wave = document.getElementById('wave').value;"
    SetHtml = "    var g = ctx.createGain(); g.connect(master);"
    SetHtml = "    var parts = wave === 'piano' ? [[1, 1, 'triangle'], [2, 0.35, 'sine'], [3, 0.12, 'sine'], [4, 0.06, 'sine']] : [[1, wave === 'sine' ? 0.9 : 0.35, wave]];"
    SetHtml = "    parts.forEach(function (p) {"
    SetHtml = "      var o = ctx.createOscillator(), og = ctx.createGain();"
    SetHtml = "      o.type = p[2]; o.frequency.value = f * p[0]; og.gain.value = p[1];"
    SetHtml = "      o.connect(og); og.connect(g); o.start(t); o.stop(t + d + 0.1);"
    SetHtml = "    });"
    SetHtml = "    g.gain.setValueAtTime(0.0001, t);"
    SetHtml = "    g.gain.exponentialRampToValueAtTime(0.6, t + 0.01);"
    SetHtml = "    g.gain.exponentialRampToValueAtTime(0.25, t + 0.25);"
    SetHtml = "    g.gain.exponentialRampToValueAtTime(0.0001, t + d);"
    SetHtml = "    st.played++; st.last = NAMES[m % 12] + (Math.floor(m / 12) - 1);"
    SetHtml = "    var el = keyEls[m];"
    SetHtml = "    if (el) { setTimeout(function () { el.classList.add('on'); }, Math.max(0, (t - ctx.currentTime) * 1000)); setTimeout(function () { el.classList.remove('on'); }, Math.max(0,(t - ctx.currentTime) * 1000) + 180); }"
    SetHtml = "    document.getElementById('log').textContent = '最後の音: ' + st.last + '（' + f.toFixed(1) + ' Hz） / 鳴らした数: ' + st.played;"
    SetHtml = "  }"
    SetHtml = "  // 鍵盤を作る"
    SetHtml = "  var piano = document.getElementById('piano'), whites = [];"
    SetHtml = "  for (var m = START; m < START + COUNT; m++) if ([1, 3, 6, 8, 10].indexOf(m % 12) < 0) whites.push(m);"
    SetHtml = "  whites.forEach(function (m) {"
    SetHtml = "    var k = document.createElement('div'); k.className = 'white'; k.textContent = NAMES[m % 12];"
    SetHtml = "    k.addEventListener('mousedown', function () { play(m); });"
    SetHtml = "    piano.appendChild(k); keyEls[m] = k;"
    SetHtml = "  });"
    SetHtml = "  for (var b = START; b < START + COUNT; b++) {"
    SetHtml = "    if ([1, 3, 6, 8, 10].indexOf(b % 12) < 0) continue;"
    SetHtml = "    (function (m) {"
    SetHtml = "      var left = whites.indexOf(m - 1);"
    SetHtml = "      var k = document.createElement('div'); k.className = 'black';"
    SetHtml = "      k.style.left = 'calc(' + ((left + 1) * 100 / whites.length) + '% - ' + (100 / whites.length * 0.3) + '%)';"
    SetHtml = "      k.style.width = (100 / whites.length * 0.6) + '%';"
    SetHtml = "      k.addEventListener('mousedown', function (e) { e.stopPropagation(); play(m); });"
    SetHtml = "      piano.appendChild(k); keyEls[m] = k;"
    SetHtml = "    })(b);"
    SetHtml = "  }"
    SetHtml = "  addEventListener('keydown', function (e) {"
    SetHtml = "    if (e.repeat || e.target.tagName === 'SELECT') return;"
    SetHtml = "    var i = KEYS.indexOf(e.key.toLowerCase());"
    SetHtml = "    if (i >= 0) play(START + i);"
    SetHtml = "  });"
    SetHtml = "  document.getElementById('scale').addEventListener('click', function () {"
    SetHtml = "    ensure(); if (!ctx) return;"
    SetHtml = "    [60, 62, 64, 65, 67, 69, 71, 72].forEach(function (m, i) { play(m, ctx.currentTime + i * 0.28, 0.5); });"
    SetHtml = "  });"
    SetHtml = "  document.getElementById('chord').addEventListener('click', function () {"
    SetHtml = "    ensure(); if (!ctx) return;"
    SetHtml = "    [[60, 64, 67], [65, 69, 72], [67, 71, 74], [60, 64, 67, 72]].forEach(function (c, i) { c.forEach(function (m) { play(m, ctx.currentTime + i * 0.7, 1.2); }); });"
    SetHtml = "  });"
    SetHtml = "  // 波形表示"
    SetHtml = "  var cv = document.getElementById('viz'), g2 = cv.getContext('2d'), buf = new Uint8Array(1024);"
    SetHtml = "  function draw() {"
    SetHtml = "    cv.width = cv.clientWidth; cv.height = cv.clientHeight;"
    SetHtml = "    g2.fillStyle = '#0f0d2e'; g2.fillRect(0, 0, cv.width, cv.height);"
    SetHtml = "    g2.strokeStyle = '#a78bfa'; g2.lineWidth = 2; g2.beginPath();"
    SetHtml = "    if (analyser) analyser.getByteTimeDomainData(buf); else buf.fill(128);"
    SetHtml = "    for (var i = 0; i < buf.length; i++) { var x = i / buf.length * cv.width, y = buf[i] / 255 * cv.height; i ? g2.lineTo(x, y) : g2.moveTo(x, y); }"
    SetHtml = "    g2.stroke();"
    SetHtml = "    if (ctx) st.currentTime = ctx.currentTime;"
    SetHtml = "    requestAnimationFrame(draw);"
    SetHtml = "  }"
    SetHtml = "  draw(); paintState();"
    SetHtml = "})();"
    SetHtml = "</script>"
    SetHtml = "</body>"
    SetHtml = "</html>"

    '返却
    Html_Piano = SetHtml
End Function

'***************************************************************************************************
'* 機能　　：通信テスト。外部の画像・script・CSS・fetch・WebSocket などを試し、結果と CSP 違反の記録を表に出します
'---------------------------------------------------------------------------------------------------
'* データ連携：なし
'* 詳細説明：data URI の画像だけが表示され、外部への通信はすべて止められる様子が見られます
'***************************************************************************************************
Private Function Html_NetTest() As String
    InitHtmlList(vbLf) = 90    '行数 - 1(JSList の上限)

    SetHtml = "<!DOCTYPE html>"
    SetHtml = "<html lang=""ja"">"
    SetHtml = "<head>"
    SetHtml = "<meta charset=""utf-8"">"
    SetHtml = "<title>通信テスト</title>"
    SetHtml = "<style>"
    SetHtml = "body{margin:0;font-family:""Segoe UI"",""Meiryo"",sans-serif;background:#f8fafc;color:#0f172a}"
    SetHtml = ".w{padding:20px 24px;min-height:640px}"
    SetHtml = "h1{margin:0 0 12px;font-size:20px;color:#0369a1}"
    SetHtml = "table{border-collapse:collapse;width:100%;font-size:13px;background:#fff}"
    SetHtml = "td,th{border-bottom:1px solid #e2e8f0;padding:6px 8px;text-align:left;vertical-align:top}"
    SetHtml = ".ok{color:#15803d;font-weight:700}.ng{color:#b91c1c;font-weight:700}"
    SetHtml = ".imgs img{height:40px;margin-right:12px;border:1px solid #e2e8f0;background:#fff}"
    SetHtml = "pre{white-space:pre-wrap;font-size:11px;background:#fff;border:1px solid #e2e8f0;padding:8px;max-height:200px;overflow:auto}"
    SetHtml = "</style>"
    SetHtml = "</head>"
    SetHtml = "<body>"
    SetHtml = "<div class=""w"">"
    SetHtml = "<h1>キャンバスからの通信テスト</h1>"
    SetHtml = "<div class=""imgs"" id=""imgs""></div>"
    SetHtml = "<table id=""t""><tr><th>テスト</th><th>対象</th><th>結果</th><th>詳細</th></tr></table>"
    SetHtml = "<h1 style=""margin-top:16px;font-size:16px"">CSP 違反の記録</h1>"
    SetHtml = "<pre id=""csp"">（なし）</pre>"
    SetHtml = "</div>"
    SetHtml = "<script>"
    SetHtml = "try { location.hash = ""dash=net""; } catch (e) { }"
    SetHtml = "(function () {"
    SetHtml = "  var results = [], csp = [];"
    SetHtml = "  window.__net = { results: results, csp: csp, done: false };"
    SetHtml = "  document.addEventListener('securitypolicyviolation', function (e) {"
    SetHtml = "    csp.push({ blocked: e.blockedURI, directive: e.violatedDirective, effective: e.effectiveDirective, policy: e.originalPolicy });"
    SetHtml = "    document.getElementById('csp').textContent = JSON.stringify(csp.map(function (c) { return c.directive + ' <- ' + c.blocked; }), null, 1) + '\n\n' + (csp[0] ? csp[0].policy : '');"
    SetHtml = "  });"
    SetHtml = "  function add(test, target, ok, detail) {"
    SetHtml = "    results.push({ test: test, target: target, ok: ok, detail: detail });"
    SetHtml = "    var tr = document.createElement('tr');"
    SetHtml = "    [test, target, ok ? 'OK' : 'NG', detail].forEach(function (v, i) { var td = document.createElement('td'); td.textContent = v; if (i === 2) td.className = ok ? 'ok' : 'ng'; tr.appendChild(td); });"
    SetHtml = "    document.getElementById('t').appendChild(tr);"
    SetHtml = "  }"
    SetHtml = "  function withTimeout(p, ms) { return Promise.race([p, new Promise(function (_, ng) { setTimeout(function () { ng(new Error('timeout ' + ms + 'ms')); }, ms); })]); }"
    SetHtml = "  function img(src) {"
    SetHtml = "    return withTimeout(new Promise(function (ok, ng) {"
    SetHtml = "      var i = new Image(); i.onload = function () { ok(i.naturalWidth + 'x' + i.naturalHeight); }; i.onerror = function () { ng(new Error('onerror')); };"
    SetHtml = "      i.src = src; document.getElementById('imgs').appendChild(i);"
    SetHtml = "    }), 6000);"
    SetHtml = "  }"
    SetHtml = "  function script(src, check) {"
    SetHtml = "    return withTimeout(new Promise(function (ok, ng) {"
    SetHtml = "      var s = document.createElement('script'); s.src = src; s.onload = function () { ok('loaded, ' + check()); }; s.onerror = function () { ng(new Error('onerror')); };"
    SetHtml = "      document.head.appendChild(s);"
    SetHtml = "    }), 6000);"
    SetHtml = "  }"
    SetHtml = "  function css(href) {"
    SetHtml = "    return withTimeout(new Promise(function (ok, ng) {"
    SetHtml = "      var l = document.createElement('link'); l.rel = 'stylesheet'; l.href = href; l.onload = function () { ok('loaded'); }; l.onerror = function () { ng(new Error('onerror')); };"
    SetHtml = "      document.head.appendChild(l);"
    SetHtml = "    }), 6000);"
    SetHtml = "  }"
    SetHtml = "  async function f(url) {"
    SetHtml = "    var r = await withTimeout(fetch(url), 6000);"
    SetHtml = "    var t = await r.text();"
    SetHtml = "    return 'HTTP ' + r.status + ' / ' + t.slice(0, 60).replace(/\s+/g, ' ');"
    SetHtml = "  }"
    SetHtml = "  var svg = 'data:image/svg+xml;utf8,' + encodeURIComponent('<svg xmlns=""http://www.w3.org/2000/svg"" width=""40"" height=""40""><circle cx=""20"" cy=""20"" r=""18"" fill=""#0284c7""/></svg>');"
    SetHtml = "  var tests = ["
    SetHtml = "    ['画像 data URI', 'data:image/svg+xml', function () { return img(svg); }],"
    SetHtml = "    ['画像 https', 'cdnjs (twemoji svg)', function () { return img('https://cdnjs.cloudflare.com/ajax/libs/twemoji/14.0.2/svg/1f600.svg'); }],"
    SetHtml = "    ['画像 https', 'upload.wikimedia.org', function () { return img('https://upload.wikimedia.org/wikipedia/commons/thumb/4/44/Microsoft_logo.svg/120px-Microsoft_logo.svg.png'); }],"
    SetHtml = "    ['画像 https', 'github favicon', function () { return img('https://github.githubassets.com/favicons/favicon.png'); }],"
    SetHtml = "    ['画像 https', 'res.cdn.office.net', function () { return img('https://res.cdn.office.net/assets/mail/pwa/v1/pngs/apple-touch-icon.png'); }],"
    SetHtml = "    ['script', 'cdnjs dayjs', function () { return script('https://cdnjs.cloudflare.com/ajax/libs/dayjs/1.11.10/dayjs.min.js', function () { return 'dayjs=' + typeof window.dayjs;}); }],"
    SetHtml = "    ['script', 'jsdelivr chart.js', function () { return script('https://cdn.jsdelivr.net/npm/chart.js@4.4.1/dist/chart.umd.min.js', function () { return 'Chart=' + typeof window.Chart; }); }],"
    SetHtml = "    ['CSS', 'Google Fonts', function () { return css('https://fonts.googleapis.com/css2?family=Noto+Sans+JP&display=swap'); }],"
    SetHtml = "    ['fetch', 'api.github.com/zen', function () { return f('https://api.github.com/zen'); }],"
    SetHtml = "    ['fetch', 'cdnjs (dayjs)', function () { return f('https://cdnjs.cloudflare.com/ajax/libs/dayjs/1.11.10/dayjs.min.js'); }],"
    SetHtml = "    ['fetch', 'graph.microsoft.com/v1.0/me', function () { return f('https://graph.microsoft.com/v1.0/me'); }],"
    SetHtml = "    ['WebSocket', 'wss://echo.websocket.org', function () {"
    SetHtml = "      return withTimeout(new Promise(function (ok, ng) { var w = new WebSocket('wss://echo.websocket.org'); w.onopen = function () { w.close(); ok('open'); }; w.onerror = function () { ng(new Error('onerror')); }; }), 6000);"
    SetHtml = "    }]"
    SetHtml = "  ];"
    SetHtml = "  (async function () {"
    SetHtml = "    for (var i = 0; i < tests.length; i++) {"
    SetHtml = "      var t = tests[i];"
    SetHtml = "      try { add(t[0], t[1], true, await t[2]()); } catch (e) { add(t[0], t[1], false, String(e && e.message || e)); }"
    SetHtml = "    }"
    SetHtml = "    window.__net.done = true;"
    SetHtml = "  })();"
    SetHtml = "})();"
    SetHtml = "</script>"
    SetHtml = "</body>"
    SetHtml = "</html>"

    Html_NetTest = SetHtml
End Function

'***************************************************************************************************
'* 機能　　：ファイル取り込み。ボタンからファイルを選ぶと、CSV / TSV / テキストは表に、画像はそのまま、動画(mp4 等)はプレーヤーで表示します
'---------------------------------------------------------------------------------------------------
'* データ連携：なし
'* 詳細説明：・Excel が自分のファイル選択ダイアログ(開く)を出します
'            ・読み込んだ中身はキャンバスの中にあるだけです。シートに残すなら、橋渡しが必要です
'            ・動画は FileReader で data: URL にして再生します。キャンバスの CSP が「media-src 'self' data:」で
'              blob: を許していないため、URL.createObjectURL(file) では再生できません
'* 注意事項：ドロップ用の枠もありますが、ドラッグ＆ドロップすると Excel 本体がそのファイルを開いてしまうため使えません
'            動画はファイルまるごとを data: URL(元の約1.33倍の文字列)としてメモリに持つので、大きな動画は重くなります
'***************************************************************************************************
Private Function Html_FileImport() As String
    InitHtmlList(vbLf) = 102    '行数 - 1(JSList の上限)

    SetHtml = "<!DOCTYPE html>"
    SetHtml = "<html lang=""ja"">"
    SetHtml = "<head>"
    SetHtml = "<meta charset=""utf-8"">"
    SetHtml = "<title>ファイル取り込みテスト</title>"
    SetHtml = "<style>"
    SetHtml = "*{box-sizing:border-box}"
    SetHtml = "body{margin:0;font-family:""Segoe UI"",""Meiryo"",sans-serif;background:#f8fafc;color:#0f172a}"
    SetHtml = ".w{padding:20px 24px;min-height:680px}"
    SetHtml = "h1{margin:0 0 6px;font-size:20px;color:#0369a1}"
    SetHtml = ".sub{font-size:13px;color:#64748b;margin-bottom:14px}"
    SetHtml = ".row{display:flex;gap:12px;align-items:center;flex-wrap:wrap}"
    SetHtml = ".pick{display:inline-block;padding:10px 18px;border-radius:10px;background:#0284c7;color:#fff;font-weight:700;cursor:pointer}"
    SetHtml = "#file{display:none}"
    SetHtml = "#drop{margin-top:14px;border:2px dashed #94a3b8;border-radius:12px;padding:22px;text-align:center;color:#64748b;background:#fff}"
    SetHtml = "#drop.over{border-color:#0284c7;background:#e0f2fe;color:#0369a1}"
    SetHtml = "#info{margin-top:12px;font-size:13px}"
    SetHtml = "table{border-collapse:collapse;margin-top:10px;background:#fff;font-size:13px}"
    SetHtml = "td,th{border:1px solid #e2e8f0;padding:4px 8px}"
    SetHtml = "th{background:#f1f5f9}"
    SetHtml = "pre{white-space:pre-wrap;background:#fff;border:1px solid #e2e8f0;padding:10px;max-height:300px;overflow:auto;font-size:12px}"
    SetHtml = "img{max-width:320px;max-height:240px;margin-top:10px;border:1px solid #e2e8f0}"
    SetHtml = "video{display:block;max-width:640px;max-height:400px;margin-top:10px;background:#000;border-radius:8px}"
    SetHtml = "</style>"
    SetHtml = "</head>"
    SetHtml = "<body>"
    SetHtml = "<div class=""w"">"
    SetHtml = "<h1>ファイル取り込みテスト</h1>"
    SetHtml = "<div class=""sub"">CSV・テキスト・JSON・画像・動画(mp4)を選ぶか、下の枠にドラッグ＆ドロップしてください（中身はこの画面に表示するだけで、どこにも送りません）</div>"
    SetHtml = "<div class=""row"">"
    SetHtml = "  <label class=""pick"" for=""file"">ファイルを選ぶ</label>"
    SetHtml = "  <input type=""file"" id=""file"" accept="".csv,.txt,.json,.tsv,image/*,video/*,.mp4"">"
    SetHtml = "  <span id=""status"">未選択</span>"
    SetHtml = "</div>"
    SetHtml = "<div id=""drop"">ここにファイルをドロップ</div>"
    SetHtml = "<div id=""info""></div>"
    SetHtml = "<div id=""out""></div>"
    SetHtml = "</div>"
    SetHtml = "<script>"
    SetHtml = "try { location.hash = ""dash=file""; } catch (e) { }"
    SetHtml = "(function () {"
    SetHtml = "  var st = { inputExists: !!document.getElementById('file'), clicks: 0, picked: [], error: null };"
    SetHtml = "  window.__file = st;"
    SetHtml = "  function esc(v) { return String(v).replace(/[&<>]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;' }[c]; }); }"
    SetHtml = "  function parseCsv(text) {"
    SetHtml = "    var rows = [], row = [], cell = '', q = false;"
    SetHtml = "    for (var i = 0; i < text.length; i++) {"
    SetHtml = "      var ch = text[i];"
    SetHtml = "      if (q) { if (ch === '""') { if (text[i + 1] === '""') { cell += '""'; i++; } else q = false; } else cell += ch; }"
    SetHtml = "      else if (ch === '""') q = true;"
    SetHtml = "      else if (ch === ',' || ch === '\t') { row.push(cell); cell = ''; }"
    SetHtml = "      else if (ch === '\n') { row.push(cell.replace(/\r$/, '')); rows.push(row); row = []; cell = ''; }"
    SetHtml = "      else cell += ch;"
    SetHtml = "    }"
    SetHtml = "    if (cell !== '' || row.length) { row.push(cell); rows.push(row); }"
    SetHtml = "    return rows;"
    SetHtml = "  }"
    SetHtml = "  function show(file) {"
    SetHtml = "    st.picked.push({ name: file.name, size: file.size, type: file.type });"
    SetHtml = "    document.getElementById('status').textContent = file.name + '（' + file.size + ' バイト）';"
    SetHtml = "    document.getElementById('info').textContent = '種類: ' + (file.type || '不明') + ' / 最終更新: ' + new Date(file.lastModified).toLocaleString('ja-JP');"
    SetHtml = "    var out = document.getElementById('out');"
    SetHtml = "    var r = new FileReader();"
    SetHtml = "    if (/^image\//.test(file.type)) {"
    SetHtml = "      r.onload = function () { out.innerHTML = '<img alt="""">'; out.firstChild.src = r.result; st.last = 'image ' + String(r.result).slice(0, 40); };"
    SetHtml = "      r.readAsDataURL(file);"
    SetHtml = "    } else if (/^video\//.test(file.type) || /\.mp4$/i.test(file.name)) {"
    SetHtml = "      out.textContent = '動画を読み込み中…';"
    SetHtml = "      r.onload = function () {"
    SetHtml = "        out.innerHTML = '<video controls playsinline></video>';"
    SetHtml = "        out.firstChild.src = String(r.result).replace(/^data:[^;,]*/, 'data:' + (file.type || 'video/mp4'));"
    SetHtml = "        out.firstChild.onerror = function () { st.error = 'video ' + (out.firstChild.error && out.firstChild.error.code); out.insertAdjacentHTML('beforeend', '<div>この動画は再生できませんでした（形式が対応外の可能性があります）</div>'); };"
    SetHtml = "        st.last = 'video ' + String(r.result).slice(0, 40);"
    SetHtml = "      };"
    SetHtml = "      r.onerror = function () { st.error = String(r.error); };"
    SetHtml = "      r.readAsDataURL(file);"
    SetHtml = "    } else {"
    SetHtml = "      r.onload = function () {"
    SetHtml = "        var text = String(r.result);"
    SetHtml = "        if (/\.(csv|tsv)$/i.test(file.name)) {"
    SetHtml = "          var rows = parseCsv(text).filter(function (x) { return x.join('') !== ''; });"
    SetHtml = "          out.innerHTML = '<div>' + rows.length + ' 行（先頭20行を表示）</div><table>' + rows.slice(0, 20).map(function (x, i) { var t = i ? 'td' : 'th'; return '<tr>' + x.map(function (c) { return '<' + t + '>' + esc(c) + '</' + t + '>'; }).join('') + '</tr>'; }).join('') + '</table>';"
    SetHtml = "          st.last = 'csv rows=' + rows.length + ' head=' + JSON.stringify(rows[0]);"
    SetHtml = "        } else {"
    SetHtml = "          out.innerHTML = '<pre></pre>'; out.firstChild.textContent = text.slice(0, 5000);"
    SetHtml = "          st.last = 'text len=' + text.length + ' head=' + text.slice(0, 40);"
    SetHtml = "        }"
    SetHtml = "      };"
    SetHtml = "      r.onerror = function () { st.error = String(r.error); };"
    SetHtml = "      r.readAsText(file, 'utf-8');"
    SetHtml = "    }"
    SetHtml = "  }"
    SetHtml = "  var input = document.getElementById('file');"
    SetHtml = "  input.addEventListener('click', function () { st.clicks++; });"
    SetHtml = "  input.addEventListener('change', function () { if (input.files[0]) show(input.files[0]); });"
    SetHtml = "  var drop = document.getElementById('drop');"
    SetHtml = "  drop.addEventListener('dragover', function (e) { e.preventDefault(); drop.className = 'over'; });"
    SetHtml = "  drop.addEventListener('dragleave', function () { drop.className = ''; });"
    SetHtml = "  drop.addEventListener('drop', function (e) { e.preventDefault(); drop.className = ''; st.dropped = true; if (e.dataTransfer.files[0]) show(e.dataTransfer.files[0]); });"
    SetHtml = "})();"
    SetHtml = "</script>"
    SetHtml = "</body>"
    SetHtml = "</html>"

    Html_FileImport = SetHtml
End Function



'***************************************************************************************************
'                           ■■■ サンプルデータ貼り付け用 ■■■
'***************************************************************************************************
'* 機能　　：「時計とマウスカーソル追従と編集イベントキャッチ演出」のデータ連携(キー sales)で読む、サンプルの売上表を作ります
'---------------------------------------------------------------------------------------------------
'* 詳細説明：・シート「キャンバス用サンプル」の A1:F13 に、見出し＋12行(日付・店舗・商品・数量・単価・売上)を書きます
'              データ連携の address は "キャンバス用サンプル!A1:F13" にしてください(見出しを含めて A1 から)
'            ・シートが無ければ作り、あれば A1:F13 を書き直します(数量は実行のたびに乱数で変わります)
'            ・売上は「=数量*単価」の数式です。数量を書き換えると売上も変わり、履歴に2セル分の変化が出ます
'* 注意事項：・コードエディターが開いているブック(ActiveWorkbook)に作ります
'            ・Office.js は使わず、VBA の Excel オブジェクトだけで書いています(キャンバスの表示中でも書けます)
'***************************************************************************************************
Private Sub SampleDataGeneraterFor時計とマウスカーソル追従と編集イベントキャッチ演出(Optional InsertBook As Workbook)
    Const SheetName As String = "キャンバス用サンプル"

    If InsertBook Is Nothing Then Set InsertBook = WebDriverEmulation.ThisWorkbook

    '1. シートを用意する(無ければ末尾に足す)
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = InsertBook.Worksheets(SheetName)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = InsertBook.Worksheets.Add(After:=ActiveWorkbook.Worksheets(ActiveWorkbook.Worksheets.Count))
        ws.Name = SheetName
    End If

    '2. 12行分の値を、2次元配列に作る(日付・店舗・商品・数量・単価。売上は後で数式を入れる)
    Dim Stores As Variant, Products As Variant, Prices As Variant
    Stores = Array("本店", "駅前店", "大学前店")
    Products = Array("ブレンド", "カフェラテ", "抹茶ラテ", "コールドブリュー")
    Prices = Array(450, 520, 580, 560)

    Dim Data(1 To 13, 1 To 6) As Variant
    Data(1, 1) = "日付": Data(1, 2) = "店舗": Data(1, 3) = "商品": Data(1, 4) = "数量": Data(1, 5) = "単価": Data(1, 6) = "売上"

    Randomize
    Dim i As Long, p As Long
    For i = 1 To 12
        p = (i - 1) Mod 4
        Data(i + 1, 1) = DateSerial(Year(Date), Month(Date), i)
        Data(i + 1, 2) = Stores((i - 1) Mod 3)
        Data(i + 1, 3) = Products(p)
        Data(i + 1, 4) = Int(Rnd * 26) + 10
        Data(i + 1, 5) = Prices(p)
        Data(i + 1, 6) = "=D" & (i + 1) & "*E" & (i + 1)
    Next

    '3. まとめて書き込み、見た目を整える
    With ws.Range("A1:F13")
        .ClearContents
        .Value = Data
        .Rows(1).Font.Bold = True
        .Columns(1).Offset(1, 0).Resize(12, 1).NumberFormat = "m/d"
        .Columns(6).Offset(1, 0).Resize(12, 1).NumberFormat = "#,##0"
        .Columns.AutoFit
    End With

    Debug.Print "[SampleData] " & SheetName & "!A1:F13 にサンプルの売上表を書きました"
End Sub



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
