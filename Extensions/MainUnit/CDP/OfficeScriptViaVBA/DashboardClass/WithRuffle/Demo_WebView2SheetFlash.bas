Attribute VB_Name = "Demo_WebView2SheetFlash"
'***************************************************************************************************
'               Excel キャンバス(WebView2ワークシート)で Flash(SWF)を動かす Demo です
'   Flash エミュレーター「Ruffle」の本体と SWF をセルに置き、キャンバスへはデータ連携だけで渡します。
'   キャンバスの中は純粋な HTML / CSS / JavaScript で、通信は一切しません(できません)
'
'       `ExcelDashboardCollection.cls/ExcelDashboard.cls`をインポートしたうえでご利用ください
'       Ruffle は、https://ruffle.rs/ の「ウェブ版(selfhosted)」の zip を各自で入手してください
'---------------------------------------------------------------------------------------------------
'   使い方(上から順に)
'       1. Flash用Ruffle本体をシートに置く   … Ruffle の zip(または展開したフォルダー)から、ruffle.js と wasm を表に置く(最初の1回)
'       2. Flash用SWFをシートに置く          … SWF と、SWF の場所として見せる URL を表に置く(SWF を替えるたび)
'       3. Flash用追加ファイルをシートに置く … SWF が後から読み込むファイル(別の SWF・XML・画像など)を表に置く(必要なときだけ)
'          Flash用追加フォルダーをシートに置く … 3 をフォルダーごと。中のファイルを全部、そのフォルダーからの相対パスで置く
'       4. Flashワークシート挿入             … データ連携を組み直して、キャンバス「Flash」を作る(1・2・3 の後に自動でも動きます)
'   置き場所は ConnectBookName のブックです。キャンバスもそのブックに作るので、保存すればそのブックだけで動きます
'---------------------------------------------------------------------------------------------------
'   仕組みと制限
'       ・データは表 FlashData(列は Name / Data)に、1セル CellChars 文字ずつ並べます。wasm と SWF は Base64 です
'       ・データ連携(getDataBindingValue)1つで運べる量は、Desktop版で約 20MiB、Web版で約 5MiB まででした(2026/12/05 時点の実測)。
'         超えるとエラーにならず、Desktop版は待ったまま、Web版は 30 秒後に undefined が返ります。
'         そのため、どちらでも動くように、表を KeyChars 文字ごとの行範囲に分けて、別々のキー(flash1, flash2, …)でつなぎます
'       ・キャンバスは通信できない(connect-src 'none')ので、Ruffle が wasm や SWF を取りに行く fetch を差し替えて、
'         セルから持ってきたバイト列を返します。SWF の場所(_url)は、表の swf-url の URL に見せかけます
'         (置き場所を確かめる SWF 向け。自作の SWF なら空欄で構いません)
'       ・SWF が別のファイルを読み込む(loadMovie など)ときは、そのファイルも「file:名前」の行として表に置きます。
'         名前は SWF の場所から見た相対パスか URL です。表に無いファイルを読もうとすると、キャンバスの下に置くべき名前が出ます
'         サイトの作りどおりに保存したフォルダー(SWF と同じ階層が起点)があれば、フォルダーごと置けます
'       ・日本語について: 端末のフォントで描く文字はブラウザーのフォント(既定は MS ゴシック)で描かせます。
'         文字が欄からはみ出すときは、キャンバスの下の「文字」ボタンで、フォントと大きさを変えられます。
'         Shift_JIS の XML などは UTF-8 に直して渡します
'* 注意事項：・Ruffle のライセンス(MIT / Apache-2.0)の表記は、配布するときに同梱してください
'            ・SWF を配布するときは、その SWF の権利者の許可を確認してください
'***************************************************************************************************
Option Explicit



'***************************************************************************************************
'                                   ■■■ 接続設定 ■■■
'***************************************************************************************************
Private Const DashDebugPort As Long = 9222                              'CDPポート
Private Const ConnectBookName As String = "FlashPlayerBook.xlsx"        'データとキャンバスを置くブック名 ※CDP接続先(コードエディターを開いたブック)と一致させるように



'***************************************************************************************************
'                                ■■■ キャンバスと表の名前 ■■■
'***************************************************************************************************
Private Const FlashCanvasName   As String = "Flash"                 'Flash を描く WebView2ワークシート名
Private Const FlashDataSheet    As String = "FlashData"             'Ruffle 本体と SWF を置くシート名(キャンバスと同じ名前にはできません)
Private Const FlashDataTable    As String = "FlashData"             '上のシートに作る表の名前(列は Name / Data)
Private Const FlashKeyPrefix    As String = "flash"                 'データ連携キーの頭(flash1, flash2, …)
Private Const CellChars         As Long = 32000                     '1セルに入れる文字数(上限 32,767 より少し小さく)
Private Const KeyChars          As Long = 4000000                   '1キーで運ぶ文字数の目安(Web版の約 5MiB に余裕を持たせる)
Private Const ExtractFolderName As String = "RuffleForExcelCanvas"  'zip を展開する一時フォルダー名(%TEMP% の下)



'***************************************************************************************************
'                    ■■■ 長いhtmlコードを見やすくするためのヘルパー変数 ■■■
'***************************************************************************************************
Private htmlList()      As String
Private CurrentIndex    As Long
Private SetSplit        As String



'***************************************************************************************************
'                                   ■■■ 接続儀式 ■■■
'***************************************************************************************************
'* 機能　　：起動済みの「コードエディター」に接続します
'---------------------------------------------------------------------------------------------------
'* 返り値　：コードエディターのページ(CDPContext)。見つからない・接続できないときは Nothing
'* 注意事項：・使い終わったら、`CodeEditor.ThisCDPBrowser.DisconnectCDP`で切断してください
'            ・コードエディターは、ConnectBookName のブックで開いておいてください
'***************************************************************************************************
Private Function ConnectCodeEditor() As CDPContext
    On Error GoTo Failed

    '1. 探す目印となるUserName(DesktopExcelが内部で使ってる「UserDataDir」の絶対パス)を指定
    '※お使いの環境によっては違う場合があるためその場合は、調整が必要です
    BrowserCapabilities.Set_UserDataDirName = Environ("LOCALAPPDATA") & "\Microsoft\Office\16.0\Wef\webview2\2\1\EBWebView"
    Dim UserName As String: UserName = BrowserCapabilities.Set_UserDataDirName

    '2. WebSocketで接続
    Dim WebSocketCDP As CDPCoreViaWebSocket: Set WebSocketCDP = New CDPCoreViaWebSocket
    Set BrowserCapabilities = Nothing
    WebSocketCDP.AutoConnectBrowserCDP UserName, DashDebugPort

    '3. WebSocketモードとして設定し、再接続情報を`reattach`メソッドに渡す
    ReattachOptions.Set_WebSocketMode(WebSocketCDP) = UserName
    Dim WebSocketChromium As CDPBrowser: Set WebSocketChromium = New CDPBrowser
    WebSocketChromium.reattach ReattachOptions

    '4. `Office.js`がある場所(コードエディター)を特定させる
    Set ConnectCodeEditor = WebSocketChromium.getTab(Url:="$$$$16#/edit")
    Exit Function

Failed:
    Debug.Print "[Flash] コードエディターに接続できませんでした: " & Err.Description
    If Not WebSocketChromium Is Nothing Then WebSocketChromium.DisconnectCDP
    Set ConnectCodeEditor = Nothing
End Function



'***************************************************************************************************
'                                  ■■■ Flash を動かす Demo ■■■
'***************************************************************************************************
'* 機能　　：Ruffle の zip を選び、ruffle.js と wasm を表 FlashData に置きます
'---------------------------------------------------------------------------------------------------
'* 詳細説明：SWF も置いてあれば、続けてキャンバス「Flash」を作り直します(データ連携の行範囲が変わるため)
'***************************************************************************************************
Sub Flash用Ruffle本体をシートに置く()
    Dim ZipPath As Variant
    ZipPath = Application.GetOpenFilename("Ruffle ウェブ版(selfhosted)の zip,*.zip", , "Ruffle の zip を選んでください")
    If VarType(ZipPath) = vbBoolean Then Exit Sub   'キャンセル

    If Not PutRuffle(CStr(ZipPath)) Then MsgBox "Ruffle を置けませんでした(イミディエイト ウィンドウを見てください)", vbCritical, "Flash on Excel": Exit Sub
    If HasFlashData("swf") Then
        If Not BuildFlashCanvas() Then MsgBox "キャンバスを作れませんでした(イミディエイト ウィンドウを見てください)", vbCritical, "Flash on Excel"
    Else
        MsgBox "Ruffle を置きました。次に「Flash用SWFをシートに置く」を実行してください", vbInformation, "Flash on Excel"
    End If
End Sub

'***************************************************************************************************
'* 機能　　：SWF を選び、SWF の場所として見せる URL と一緒に、表 FlashData に置きます
'---------------------------------------------------------------------------------------------------
'* 詳細説明：Ruffle も置いてあれば、続けてキャンバス「Flash」を作り直します
'* 注意事項：URL は、置き場所を確かめる SWF(サイトロック)向けです。空欄なら movie.swf として読み込みます
'***************************************************************************************************
Sub Flash用SWFをシートに置く()
    Dim SwfPath As Variant
    SwfPath = Application.GetOpenFilename("Flash(SWF),*.swf", , "SWF を選んでください")
    If VarType(SwfPath) = vbBoolean Then Exit Sub   'キャンセル

    Dim SwfUrl As String
    SwfUrl = InputBox("SWF の場所として見せる URL を入れてください(置き場所を確かめる SWF 向け。無ければ空欄のまま OK)", "Flash on Excel")

    If Not PutSwf(CStr(SwfPath), SwfUrl) Then MsgBox "SWF を置けませんでした(イミディエイト ウィンドウを見てください)", vbCritical, "Flash on Excel": Exit Sub
    If HasFlashData("ruffle.js") Then
        If Not BuildFlashCanvas() Then MsgBox "キャンバスを作れませんでした(イミディエイト ウィンドウを見てください)", vbCritical, "Flash on Excel"
    Else
        MsgBox "SWF を置きました。次に「Flash用Ruffle本体をシートに置く」を実行してください", vbInformation, "Flash on Excel"
    End If
End Sub

'***************************************************************************************************
'* 機能　　：SWF が後から読み込むファイル(別の SWF・XML・画像など)を選び、表 FlashData に「file:名前」の行で置きます
'---------------------------------------------------------------------------------------------------
'* 詳細説明：・ファイルは複数選べます。1つずつ、SWF から見た名前を聞きます(最初はファイル名が入っています)
'            ・名前は、キャンバスの下に「表に無いファイルを読もうとしています: file:○○」と出たときの ○○ です
'              ファイルを元の名前のまま保存しておけば、聞かれた名前は変えずに OK で済みます
'            ・Ruffle と SWF も置いてあれば、続けてキャンバス「Flash」を作り直します
'* 注意事項：追加ファイルの行を外すときは、表 FlashData の行を消してから「Flashワークシート挿入」を実行してください
'***************************************************************************************************
Sub Flash用追加ファイルをシートに置く()
    Dim Paths As Variant
    Paths = Application.GetOpenFilename("すべてのファイル,*.*", , "SWF が後から読み込むファイルを選んでください(複数可)", , True)
    If Not IsArray(Paths) Then Exit Sub   'キャンセル

    Dim Path As Variant, RequestName As String
    For Each Path In Paths
        RequestName = InputBox("SWF から見た名前(SWF の場所からの相対パス、または URL)を入れてください" & vbLf & CStr(Path), "Flash on Excel", Dir(CStr(Path)))
        If Len(RequestName) = 0 Then Exit Sub   'キャンセル
        If Not PutExtraFile(CStr(Path), RequestName) Then MsgBox "追加ファイルを置けませんでした(イミディエイト ウィンドウを見てください)", vbCritical, "Flash on Excel": Exit Sub
    Next

    If HasFlashData("ruffle.js") And HasFlashData("swf") Then
        If Not BuildFlashCanvas() Then MsgBox "キャンバスを作れませんでした(イミディエイト ウィンドウを見てください)", vbCritical, "Flash on Excel"
    Else
        MsgBox "追加ファイルを置きました。Ruffle と SWF も置いてください", vbInformation, "Flash on Excel"
    End If
End Sub

'***************************************************************************************************
'* 機能　　：フォルダーを選び、中のファイルを全部(下のフォルダーも)、表 FlashData に「file:相対パス」の行で置きます
'---------------------------------------------------------------------------------------------------
'* 詳細説明：・選ぶのは、SWF と同じ階層にあたるフォルダーです。サイトの作りどおりに保存しておいてください
'              例) SWF が http://example.com/game/main.swf で、http://example.com/game/Parameters/text.xml を読むなら、
'                  game にあたるフォルダーを選ぶと「file:Parameters/text.xml」で置かれます
'            ・置く前に、今ある追加ファイル(file:)の行を全部外すかを聞きます
'            ・Ruffle と SWF も置いてあれば、続けてキャンバス「Flash」を作り直します
'***************************************************************************************************
Sub Flash用追加フォルダーをシートに置く()
    Dim FolderPath As String
    With Application.FileDialog(msoFileDialogFolderPicker)
        .Title = "SWF と同じ階層にあたるフォルダーを選んでください(中のファイルを全部置きます)"
        If .Show <> -1 Then Exit Sub   'キャンセル
        FolderPath = .SelectedItems(1)
    End With

    Dim Answer As VbMsgBoxResult
    Answer = MsgBox("今ある追加ファイル(file:)の行を全部外してから置きますか？" & vbLf & _
                    "「いいえ」なら、同じ名前の分だけ置き換えて、ほかは残します", vbYesNoCancel + vbQuestion, "Flash on Excel")
    If Answer = vbCancel Then Exit Sub

    If Not PutExtraFolder(FolderPath, Answer = vbYes) Then MsgBox "フォルダーの中身を置けませんでした(イミディエイト ウィンドウを見てください)", vbCritical, "Flash on Excel": Exit Sub
    If HasFlashData("ruffle.js") And HasFlashData("swf") Then
        If Not BuildFlashCanvas() Then MsgBox "キャンバスを作れませんでした(イミディエイト ウィンドウを見てください)", vbCritical, "Flash on Excel"
    Else
        MsgBox "フォルダーの中身を置きました。Ruffle と SWF も置いてください", vbInformation, "Flash on Excel"
    End If
End Sub

'***************************************************************************************************
'* 機能　　：表 FlashData の行数に合わせてデータ連携を組み直し、キャンバス「Flash」を作ります(あれば置き換えます)
'***************************************************************************************************
Sub Flashワークシート挿入()
    If Not BuildFlashCanvas() Then MsgBox "キャンバスを作れませんでした(イミディエイト ウィンドウを見てください)", vbCritical, "Flash on Excel"
End Sub



'***************************************************************************************************
'                              ■■■ 表にデータを置く処理 ■■■
'***************************************************************************************************
'* 機能　　：Ruffle の ruffle.js と wasm を、表 FlashData に置きます(前の分は置き換えます)
'---------------------------------------------------------------------------------------------------
'* 返り値　：置けたら True
'* 引数　　：RuffleSource   Ruffle ウェブ版(selfhosted)の zip、または展開したフォルダー
'---------------------------------------------------------------------------------------------------
'* 詳細説明：・wasm は2つ入っています。拡張機能つきの ruffle_web_bg.*.wasm だけを使います
'              (ruffle_web-wasm_mvp_bg.*.wasm は古いブラウザー用。Edge の WebView2 では使われません)
'            ・ruffle.js は UTF-8 のテキストのまま、wasm は Base64 にして置きます
'***************************************************************************************************
Function PutRuffle(RuffleSource As String) As Boolean
    '1. zip なら一時フォルダーに展開する
    Dim Folder As String
    If LCase$(Right$(RuffleSource, 4)) = ".zip" Then
        Folder = ExtractZip(RuffleSource)
    Else
        Folder = RuffleSource
    End If
    If Len(Folder) = 0 Then Exit Function
    If Right$(Folder, 1) <> "\" Then Folder = Folder & "\"

    '2. ruffle.js と wasm を探す
    Dim JsName As String, WasmName As String
    JsName = Dir(Folder & "ruffle.js")
    WasmName = Dir(Folder & "ruffle_web_bg*.wasm")
    If Len(JsName) = 0 Or Len(WasmName) = 0 Then
        Debug.Print "[Flash] ruffle.js か ruffle_web_bg*.wasm が見つかりません: " & Folder
        Exit Function
    End If

    '3. 読み込んで、表に置く
    Dim Rows As Collection: Set Rows = New Collection
    AddChunks Rows, "ruffle.js", ReadUtf8Text(Folder & JsName)
    AddChunks Rows, "ruffle.wasm", BytesToBase64(ReadBinary(Folder & WasmName))
    PutRuffle = WriteFlashData(Array("ruffle.js", "ruffle.wasm"), Rows)
    If PutRuffle Then Debug.Print "[Flash] Ruffle を置きました: " & JsName & " / " & WasmName & " (" & Rows.Count & " 行)"
End Function

'***************************************************************************************************
'* 機能　　：SWF と、SWF の場所として見せる URL を、表 FlashData に置きます(前の分は置き換えます)
'---------------------------------------------------------------------------------------------------
'* 返り値　：置けたら True
'* 引数　　：SwfPath        SWF ファイル
'            SwfUrl         SWF の場所(_url)として見せる URL。空なら movie.swf
'***************************************************************************************************
Function PutSwf(SwfPath As String, Optional SwfUrl As String) As Boolean
    If Len(Dir(SwfPath)) = 0 Then Debug.Print "[Flash] SWF が見つかりません: " & SwfPath: Exit Function

    Dim Rows As Collection: Set Rows = New Collection
    AddChunks Rows, "swf", BytesToBase64(ReadBinary(SwfPath))
    Rows.Add Array("swf-url", Trim$(SwfUrl))
    PutSwf = WriteFlashData(Array("swf", "swf-url"), Rows)
    If PutSwf Then Debug.Print "[Flash] SWF を置きました: " & SwfPath & " (" & Rows.Count & " 行) URL=" & SwfUrl
End Function

'***************************************************************************************************
'* 機能　　：SWF が後から読み込むファイルを、表 FlashData に「file:名前」の行で置きます(同じ名前の分は置き換えます)
'---------------------------------------------------------------------------------------------------
'* 返り値　：置けたら True
'* 引数　　：FilePath       置くファイル
'            RequestName    SWF から見た名前。SWF の場所(swf-url)からの相対パス、または URL(例: viridian_game.swf)
'---------------------------------------------------------------------------------------------------
'* 詳細説明：キャンバスは、読み込もうとした URL と比べて、URL が同じ → ?や#より前が同じ → ファイル名だけ同じ、の順で探します
'***************************************************************************************************
Function PutExtraFile(FilePath As String, RequestName As String) As Boolean
    If Len(Dir(FilePath)) = 0 Then Debug.Print "[Flash] ファイルが見つかりません: " & FilePath: Exit Function
    If Len(Trim$(RequestName)) = 0 Then Debug.Print "[Flash] SWF から見た名前が空です: " & FilePath: Exit Function

    Dim Name As String: Name = "file:" & Trim$(RequestName)
    Dim Rows As Collection: Set Rows = New Collection
    AddChunks Rows, Name, BytesToBase64(ReadBinary(FilePath))
    PutExtraFile = WriteFlashData(Array(Name), Rows)
    If PutExtraFile Then Debug.Print "[Flash] 追加ファイルを置きました: " & Name & " ← " & FilePath & " (" & Rows.Count & " 行)"
End Function

'***************************************************************************************************
'* 機能　　：フォルダーの中のファイルを全部(下のフォルダーも)、表 FlashData に「file:相対パス」の行で置きます
'---------------------------------------------------------------------------------------------------
'* 返り値　：置けたら True
'* 引数　　：FolderPath     SWF と同じ階層にあたるフォルダー
'            ReplaceAll     True なら、今ある追加ファイル(file:)の行を全部外してから置く。False なら同じ名前の分だけ置き換える
'---------------------------------------------------------------------------------------------------
'* 詳細説明：・名前は、FolderPath からの相対パスを「/」区切りにしたものです(例: file:Parameters/text.xml)
'            ・desktop.ini と Thumbs.db は置きません
'            ・表にはまとめて1回で書きます。データ連携は BuildFlashCanvas が KeyChars 文字ごとの行範囲に分けるので、
'              合計が大きくても、1キーあたりは Web 版の上限(約 5MiB)に収まります
'***************************************************************************************************
Function PutExtraFolder(FolderPath As String, Optional ReplaceAll As Boolean) As Boolean
    Dim Fso As Object: Set Fso = CreateObject("Scripting.FileSystemObject")
    If Not Fso.FolderExists(FolderPath) Then Debug.Print "[Flash] フォルダーが見つかりません: " & FolderPath: Exit Function

    '1. ファイルを集める(各要素は Array(相対パス, フルパス, 大きさ))
    Dim Base As String: Base = Fso.GetFolder(FolderPath).Path
    If Right$(Base, 1) <> "\" Then Base = Base & "\"
    Dim Found As Collection: Set Found = New Collection
    CollectFiles Fso.GetFolder(Base), Base, Found
    If Found.Count = 0 Then Debug.Print "[Flash] フォルダーにファイルがありません: " & FolderPath: Exit Function

    '2. Base64 にして行を作る。外す Name の一覧も作る
    Dim Rows As Collection: Set Rows = New Collection
    Dim Names() As String: ReDim Names(0 To Found.Count - 1)
    Dim Item As Variant, i As Long, Name As String
    For Each Item In Found
        Name = "file:" & Item(0)
        Names(i) = Name: i = i + 1
        If Item(2) = 0 Then
            Rows.Add Array(Name, vbNullString)   '空のファイルも1行置く(読み込まれたら空で返すため)
        Else
            AddChunks Rows, Name, BytesToBase64(ReadBinary(CStr(Item(1))))
        End If
        Debug.Print "[Flash]   " & Name & " (" & Item(2) & " バイト)"
    Next
    If ReplaceAll Then
        ReDim Preserve Names(0 To Found.Count)
        Names(Found.Count) = "file:*"   'file: で始まる行を全部外す(KeepRows で前方一致)
    End If

    '3. 表に書く
    PutExtraFolder = WriteFlashData(Names, Rows)
    If PutExtraFolder Then Debug.Print "[Flash] フォルダーの中身を置きました: " & Found.Count & " ファイル (" & Rows.Count & " 行) ← " & FolderPath
End Function

'***************************************************************************************************
'* 機能　　：表 FlashData に、その Name の行があるかを返します
'***************************************************************************************************
Private Function HasFlashData(Name As String) As Boolean
    Dim Table As ListObject: Set Table = FindFlashTable()
    If Table Is Nothing Then Exit Function
    If Table.DataBodyRange Is Nothing Then Exit Function
    HasFlashData = Application.WorksheetFunction.CountIf(Table.ListColumns(1).DataBodyRange, Name) > 0
End Function

'***************************************************************************************************
'* 機能　　：表 FlashData を書き直します。Names の行は NewRows に置き換え、それ以外の行は残します
'---------------------------------------------------------------------------------------------------
'* 返り値　：書けたら True
'* 引数　　：Names          置き換える Name の配列
'            NewRows        新しい行(各要素は Array(Name, Data))
'---------------------------------------------------------------------------------------------------
'* 詳細説明：・シート FlashData の中身を消して、A1 から書き直し、表 FlashData を作り直します
'            ・セルの頭に「'」を付けて書きます(Base64 が「+」「=」で始まっても、数式にならないように)
'***************************************************************************************************
Private Function WriteFlashData(Names As Variant, NewRows As Collection) As Boolean
    Dim Book As Workbook: Set Book = FlashBook()
    If Book Is Nothing Then Exit Function

    '1. 残す行を集め、新しい行を後ろに足す
    Dim Rows As Collection: Set Rows = KeepRows(Names)
    Dim Item As Variant
    For Each Item In NewRows
        Rows.Add Item
    Next

    '2. シートを用意して、中身を消す
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Book.Worksheets(FlashDataSheet)
    On Error GoTo Failed
    If ws Is Nothing Then
        Set ws = Book.Worksheets.Add(After:=Book.Worksheets(Book.Worksheets.Count))
        ws.Name = FlashDataSheet
    End If
    Dim Table As ListObject
    For Each Table In ws.ListObjects
        Table.Unlist
    Next
    ws.Cells.Clear

    '3. 1セルずつ書く(1セル 32,000 文字前後の文字列なので、配列でまとめて書かずに1つずつ)
    Application.ScreenUpdating = False
    ws.Range("A1:B1").Value = Array("Name", "Data")
    Dim r As Long: r = 1
    For Each Item In Rows
        r = r + 1
        ws.Cells(r, 1).Value = Item(0)
        ws.Cells(r, 2).Value = "'" & Item(1)
    Next

    '4. 表にする
    Set Table = ws.ListObjects.Add(xlSrcRange, ws.Range("A1").Resize(r, 2), , xlYes)
    Table.Name = FlashDataTable
    ws.Columns(1).ColumnWidth = 14
    ws.Columns(2).ColumnWidth = 60
    Application.ScreenUpdating = True

    WriteFlashData = True
    Exit Function

Failed:
    Application.ScreenUpdating = True
    Debug.Print "[Flash] 表に書けませんでした: " & Err.Description
End Function

'***************************************************************************************************
'* 機能　　：表 FlashData の行のうち、Names 以外の Name の行を Collection(各要素は Array(Name, Data))で返します
'* 注意事項：Names の要素が「*」で終わるときは、その前までが同じ Name の行を全部外します(例: file:*)
'***************************************************************************************************
Private Function KeepRows(Names As Variant) As Collection
    Set KeepRows = New Collection
    Dim Table As ListObject: Set Table = FindFlashTable()
    If Table Is Nothing Then Exit Function
    If Table.DataBodyRange Is Nothing Then Exit Function

    Dim Values As Variant: Values = Table.DataBodyRange.Value
    Dim i As Long, n As Variant, Skip As Boolean
    For i = 1 To UBound(Values, 1)
        Skip = (Len(CStr(Values(i, 1))) = 0)
        For Each n In Names
            If Right$(n, 1) = "*" Then
                If Left$(CStr(Values(i, 1)), Len(n) - 1) = Left$(n, Len(n) - 1) Then Skip = True   '「file:*」なら file: で始まる行全部
            ElseIf CStr(Values(i, 1)) = n Then
                Skip = True
            End If
        Next
        If Not Skip Then KeepRows.Add Array(CStr(Values(i, 1)), CStr(Values(i, 2)))
    Next
End Function

'***************************************************************************************************
'* 機能　　：Text を CellChars 文字ずつに分けて、Rows に Array(Name, 分けた文字列) で足します
'***************************************************************************************************
Private Sub AddChunks(Rows As Collection, Name As String, Text As String)
    Dim i As Long
    For i = 1 To Len(Text) Step CellChars
        Rows.Add Array(Name, Mid$(Text, i, CellChars))
    Next
End Sub

'***************************************************************************************************
'* 機能　　：データとキャンバスを置くブック(ConnectBookName)を返します。開いていなければ Nothing
'***************************************************************************************************
Private Function FlashBook() As Workbook
    On Error Resume Next
    Set FlashBook = Workbooks(ConnectBookName)
    On Error GoTo 0
    If FlashBook Is Nothing Then Debug.Print "[Flash] ブックが開いていません: " & ConnectBookName
End Function

'***************************************************************************************************
'* 機能　　：表 FlashData を返します。無ければ Nothing
'***************************************************************************************************
Private Function FindFlashTable() As ListObject
    Dim Book As Workbook: Set Book = FlashBook()
    If Book Is Nothing Then Exit Function
    On Error Resume Next
    Set FindFlashTable = Book.Worksheets(FlashDataSheet).ListObjects(FlashDataTable)
    On Error GoTo 0
End Function



'***************************************************************************************************
'                              ■■■ キャンバスを作る処理 ■■■
'***************************************************************************************************
'* 機能　　：表 FlashData の行数に合わせてデータ連携を組み、キャンバス「Flash」を作ります(あれば置き換えます)
'---------------------------------------------------------------------------------------------------
'* 返り値　：作れたら True
'---------------------------------------------------------------------------------------------------
'* 詳細説明：・表を KeyChars 文字ごと(CellChars 文字のセルなら 125 行ごと)の行範囲に分けて、
'              キー flash1, flash2, … にそれぞれつなぎます。html には、そのキーの一覧を差し込みます
'            ・Office.js はアクティブなブックに対して動くので、ConnectBookName のブックを前面に出してから作ります
'* 注意事項：コードエディターを開いておいてください(ConnectBookName のブックで)
'***************************************************************************************************
Function BuildFlashCanvas() As Boolean
    '1. 表を確かめる
    Dim Table As ListObject: Set Table = FindFlashTable()
    If Table Is Nothing Then Debug.Print "[Flash] 表 " & FlashDataTable & " がありません。先に Ruffle と SWF を置いてください": Exit Function
    Dim n As Variant
    For Each n In Array("ruffle.js", "ruffle.wasm", "swf")
        If Not HasFlashData(CStr(n)) Then Debug.Print "[Flash] 表に " & n & " がありません": Exit Function
    Next

    '2. 行範囲ごとのデータ連携と、キーの一覧(html に差し込む JSON の配列)を作る
    Dim RowCount As Long: RowCount = Table.DataBodyRange.Rows.Count
    Dim FirstRow As Long: FirstRow = Table.DataBodyRange.Row
    Dim KeyRows As Long: KeyRows = KeyChars \ CellChars
    Dim KeyCount As Long: KeyCount = (RowCount + KeyRows - 1) \ KeyRows
    Dim Bindings() As Dictionary: ReDim Bindings(KeyCount - 1)
    Dim Keys() As String: ReDim Keys(KeyCount - 1)
    Dim k As Long, StartRow As Long, EndRow As Long
    For k = 0 To KeyCount - 1
        StartRow = FirstRow + k * KeyRows
        EndRow = StartRow + KeyRows - 1
        If EndRow > FirstRow + RowCount - 1 Then EndRow = FirstRow + RowCount - 1
        Set Bindings(k) = New Dictionary
        Bindings(k).Add "name", FlashKeyPrefix & (k + 1)
        Bindings(k).Add "address", FlashDataSheet & "!A" & StartRow & ":B" & EndRow
        Keys(k) = """" & FlashKeyPrefix & (k + 1) & """"
    Next
    Dim Html As String: Html = Replace(Html_Flash(), "__FLASH_PARTS__", "[" & Join(Keys, ", ") & "]")

    '3. ブックを前面に出して、コードエディターへ接続
    Table.Parent.Parent.Activate
    Dim CodeEditor As CDPContext: Set CodeEditor = ConnectCodeEditor()
    If CodeEditor Is Nothing Then Debug.Print "[Flash] コードエディターが見つかりません。" & ConnectBookName & " でコードエディターを開いてください": Exit Function

    '4. キャンバスを作る(あれば中身とデータ連携を置き換える)。最後に前面に出す
    On Error GoTo Failed
    Dim ExcelDashbords As New ExcelDashboardCollection
    ExcelDashbords.Init CodeEditor
    Dim FlashSheet As ExcelDashboard
    Set FlashSheet = ExcelDashbords.GetItemOrNullObject(FlashCanvasName)
    If FlashSheet.IsNullObject Then
        Set FlashSheet = ExcelDashbords.Add(FlashCanvasName, Html, Bindings)
    Else
        FlashSheet.UpdateProperties Html, Bindings
    End If
    FlashSheet.Activate
    CodeEditor.ThisCDPBrowser.DisconnectCDP

    Debug.Print "[Flash] キャンバス「" & FlashCanvasName & "」を作りました(" & RowCount & " 行 → キー " & KeyCount & " 個)"
    BuildFlashCanvas = True
    Exit Function

Failed:
    Debug.Print "[Flash] キャンバスを作れませんでした: " & Err.Description
    CodeEditor.ThisCDPBrowser.DisconnectCDP
End Function



'***************************************************************************************************
'                              ■■■ ファイル読み込みの道具 ■■■
'***************************************************************************************************
'* 機能　　：zip を %TEMP%\ExtractFolderName に展開し、そのフォルダーを返します(失敗したら空文字)
'---------------------------------------------------------------------------------------------------
'* 詳細説明：Windows 標準の Shell.Application(エクスプローラーの zip 展開)を使います
'* 注意事項：前に展開した中身は、先に消します
'***************************************************************************************************
Private Function ExtractZip(ZipPath As String) As String
    Dim Folder As String: Folder = Environ("TEMP") & "\" & ExtractFolderName
    If Len(Dir(Folder, vbDirectory)) = 0 Then
        MkDir Folder
    Else
        On Error Resume Next
        Kill Folder & "\*.*"
        On Error GoTo 0
    End If

    Dim ShellApp As Object: Set ShellApp = CreateObject("Shell.Application")
    Dim Source As Object: Set Source = ShellApp.Namespace(CVar(ZipPath))
    If Source Is Nothing Then Debug.Print "[Flash] zip を開けませんでした: " & ZipPath: Exit Function
    ShellApp.Namespace(CVar(Folder)).CopyHere Source.Items, 4 + 16      '4:進行状況を出さない 16:すべて「はい」

    '展開が終わるまで待つ(最大 60 秒)
    Dim Limit As Single: Limit = Timer + 60
    Do While Len(Dir(Folder & "\ruffle.js")) = 0 Or Len(Dir(Folder & "\ruffle_web_bg*.wasm")) = 0
        If Timer > Limit Then Debug.Print "[Flash] zip の展開を待ちきれませんでした: " & Folder: Exit Function
        DoEvents
    Loop
    ExtractZip = Folder
End Function

'***************************************************************************************************
'* 機能　　：Folder の中のファイルを(下のフォルダーも)集めて、Found に Array(相対パス, フルパス, 大きさ) で足します
'---------------------------------------------------------------------------------------------------
'* 引数　　：Folder         FileSystemObject の Folder
'            Base           相対パスの起点(末尾は「\」)
'            Found          集めた結果を足す Collection
'* 注意事項：相対パスの区切りは「/」にします(URL と同じ)。desktop.ini と Thumbs.db は集めません
'***************************************************************************************************
Private Sub CollectFiles(Folder As Object, Base As String, Found As Collection)
    Dim File As Object, SubFolder As Object
    For Each File In Folder.Files
        Select Case LCase$(File.Name)
            Case "desktop.ini", "thumbs.db"
            Case Else
                Found.Add Array(Replace(Mid$(File.Path, Len(Base) + 1), "\", "/"), File.Path, File.Size)
        End Select
    Next
    For Each SubFolder In Folder.SubFolders
        CollectFiles SubFolder, Base, Found
    Next
End Sub

'***************************************************************************************************
'* 機能　　：ファイルをバイト列で読みます
'***************************************************************************************************
Private Function ReadBinary(Path As String) As Byte()
    With CreateObject("ADODB.Stream")
        .Type = 1   'adTypeBinary
        .Open
        .LoadFromFile Path
        ReadBinary = .Read
        .Close
    End With
End Function

'***************************************************************************************************
'* 機能　　：UTF-8 のテキストファイルを読みます
'***************************************************************************************************
Private Function ReadUtf8Text(Path As String) As String
    With CreateObject("ADODB.Stream")
        .Type = 2   'adTypeText
        .Charset = "utf-8"
        .Open
        .LoadFromFile Path
        ReadUtf8Text = .ReadText
        .Close
    End With
End Function

'***************************************************************************************************
'* 機能　　：バイト列を Base64 の文字列にします(改行なし)
'***************************************************************************************************
Private Function BytesToBase64(Bytes() As Byte) As String
    Dim Node As Object
    Set Node = CreateObject("MSXML2.DOMDocument.6.0").createElement("b64")
    Node.DataType = "bin.base64"
    Node.nodeTypedValue = Bytes
    BytesToBase64 = Replace(Replace(Node.Text, vbLf, vbNullString), vbCr, vbNullString)
End Function



'***************************************************************************************************
'                                   ■■■ html素材 ■■■
'***************************************************************************************************
'* 機能　　：Flash(Ruffle)を動かすキャンバスです
'---------------------------------------------------------------------------------------------------
'* データ連携：flash1, flash2, …  表 FlashData の行範囲(列は Name / Data)。キーの一覧は __FLASH_PARTS__ に差し込みます
'* 詳細説明：1. 全部のキーを読み、Name ごとにつなげる(ruffle.js / ruffle.wasm / swf / swf-url / file:名前)
'            2. fetch を差し替えて、wasm・SWF・追加ファイルはセルのバイト列を返す。表に無いファイルは、置く名前を画面の下に出す
'               (失敗するとすぐ読み直す SWF でキャンバスが落ちないよう、表に無いファイルに失敗を返すのは1回だけ)
'               テキストの追加ファイル(XML など)が UTF-8 でなければ、Shift_JIS とみなして UTF-8 に直して返す
'            3. ruffle.js を eval して、プレイヤーを置き、swf-url の場所として SWF を読み込む
'               端末のフォントで描く文字(デバイスフォント)は、ブラウザーのフォントで描かせる(Ruffle 内蔵のフォントには日本語が無いため)
'               そのフォントは既定で MS ゴシック。キャンバスの下の「文字」ボタンで、フォントと大きさを変えられる(PC に SWF ごとに保存)
'* 注意事項：・音は、プレイヤーをクリックしてミュートを解除すると鳴ります
'            ・iframe は中身の高さに合わせて伸びるので、表示域は流れの中で高さを持たせています
'***************************************************************************************************
Private Function Html_Flash() As String
    InitHtmlList(vbLf) = 228    '行数 - 1(JSList の上限)

    SetHtml = "<!DOCTYPE html>"
    SetHtml = "<html lang=""ja"">"
    SetHtml = "<head>"
    SetHtml = "<meta charset=""utf-8"">"
    SetHtml = "<title>Flash on Excel</title>"
    SetHtml = "<style>"
    SetHtml = "/* キャンバスの iframe は中身の高さに合わせて伸びるので、絶対配置にせず流れの中で高さを持たせる */"
    SetHtml = "html, body { margin: 0; background: #111; color: #ddd; font: 13px/1.5 ""Segoe UI"", ""Meiryo"", sans-serif; }"
    SetHtml = "#stage { width: min(100%, 960px); aspect-ratio: 4 / 3; margin: 0 auto; background: #000; }"
    SetHtml = "#stage ruffle-player { display: block; width: 100%; height: 100%; }"
    SetHtml = "/* 下のバーは2行。1行目が状態(足りないファイルの案内など)、2行目が直近の動き。右端に「文字」の設定ボタン */"
    SetHtml = "#bar { width: min(100%, 960px); margin: 0 auto; box-sizing: border-box; padding: 3px 10px; background: #1c1c1c; border-top: 1px solid #333; display: flex; align-items: center; gap: 10px; }"
    SetHtml = "#msg { flex: 1; min-width: 0; }"
    SetHtml = "#msg span { display: block; height: 19px; line-height: 19px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }"
    SetHtml = "button, input { font: inherit; color: #ddd; background: #2a2a2a; border: 1px solid #555; border-radius: 3px; }"
    SetHtml = "button { padding: 2px 10px; cursor: pointer; }"
    SetHtml = "button:hover { background: #3a3a3a; }"
    SetHtml = "/* 文字の設定欄(ふだんは隠す) */"
    SetHtml = "#cfg { width: min(100%, 960px); margin: 0 auto; box-sizing: border-box; padding: 8px 10px; background: #181818; border-top: 1px solid #333; display: flex; flex-wrap: wrap; align-items: center; gap: 8px 16px; }"
    SetHtml = "#cfg[hidden] { display: none; }"
    SetHtml = "#cfg label { display: flex; align-items: center; gap: 6px; }"
    SetHtml = "#cfgFont { width: 220px; padding: 2px 6px; }"
    SetHtml = "#cfgScale { width: 140px; }"
    SetHtml = "#cfgNote { color: #888; width: 100%; }"
    SetHtml = "#st { color: #9cdcfe; }"
    SetHtml = "#log { color: #888; }"
    SetHtml = "</style>"
    SetHtml = "</head>"
    SetHtml = "<body>"
    SetHtml = "<div id=""stage""></div>"
    SetHtml = "<div id=""bar""><div id=""msg""><span id=""st"">シートからデータを読み込み中…</span><span id=""log""></span></div><button id=""cfgBtn"" title=""端末のフォントで描く文字のフォントと大きさ"">文字</button></div>"
    SetHtml = "<div id=""cfg"" hidden>"
    SetHtml = "  <label>フォント <input id=""cfgFont"" list=""cfgFonts"" spellcheck=""false""></label>"
    SetHtml = "  <datalist id=""cfgFonts""><option value=""MS Gothic""><option value=""MS PGothic""><option value=""MS Mincho""><option value=""BIZ UDGothic""><option value=""Meiryo""><option value=""Yu Gothic""></datalist>"
    SetHtml = "  <label>大きさ <input id=""cfgScale"" type=""range"" min=""50"" max=""150"" step=""5""> <span id=""cfgScaleText""></span></label>"
    SetHtml = "  <button id=""cfgApply"">適用</button><button id=""cfgReset"">既定に戻す</button>"
    SetHtml = "  <span id=""cfgNote"">SWF の文字のうち、端末のフォントで描くもの(多くはメッセージ欄など)のフォントと大きさです。適用すると、ゲームは最初からになります。設定はこの PC に、SWF ごとに保存します。</span>"
    SetHtml = "</div>"
    SetHtml = "<script>"
    SetHtml = "try { location.hash = 'dash=flash'; } catch (e) { }"
    SetHtml = "(async function () {"
    SetHtml = "  // データ連携のキー(表 FlashData の行範囲ごと)。VBA が差し込む"
    SetHtml = "  var PARTS = __FLASH_PARTS__;"
    SetHtml = "  var st = document.getElementById('st'), logEl = document.getElementById('log'), logs = [];"
    SetHtml = "  window.__flashLog = logs;"
    SetHtml = "  function log(s) { logs.push(s); logEl.textContent = s; logEl.title = s; }"
    SetHtml = "  function status(s) { st.textContent = s; st.title = s; }"
    SetHtml = "  function b64(s) {"
    SetHtml = "    if (Uint8Array.fromBase64) { return Uint8Array.fromBase64(s); }"
    SetHtml = "    var bin = atob(s), u = new Uint8Array(bin.length);"
    SetHtml = "    for (var i = 0; i < bin.length; i++) { u[i] = bin.charCodeAt(i); }"
    SetHtml = "    return u;"
    SetHtml = "  }"
    SetHtml = "  try {"
    SetHtml = "    var t0 = performance.now();"
    SetHtml = "    // 1. 全部のキーを読み、同じ Name の行をつなげる(1キーで運べるのは、Web 版で約 5MiB まで)"
    SetHtml = "    var parts = await Promise.all(PARTS.map(function (k) { return window.getDataBindingValue(k); }));"
    SetHtml = "    var lib = {};"
    SetHtml = "    parts.forEach(function (v, i) {"
    SetHtml = "      if (typeof v !== 'string') { throw new Error('データ連携 ' + PARTS[i] + ' を読めませんでした'); }"
    SetHtml = "      JSON.parse(v).forEach(function (r) { var n = String(r[0]); lib[n] = (lib[n] || '') + String(r[1]); });"
    SetHtml = "    });"
    SetHtml = "    ['ruffle.js', 'ruffle.wasm', 'swf'].forEach(function (n) { if (!lib[n]) { throw new Error('表に ' + n + ' がありません'); } });"
    SetHtml = "    var wasm = b64(lib['ruffle.wasm']);"
    SetHtml = "    var swf = b64(lib['swf']);"
    SetHtml = "    // SWF の場所(_url)。空なら movie.swf(このキャンバスの場所からの相対)"
    SetHtml = "    var swfUrl = new URL(String(lib['swf-url'] || '').trim() || 'movie.swf', location.href).href;"
    SetHtml = "    // 追加ファイル(SWF が後から読み込む SWF・画像など)。Name は「file:名前」で、名前は swfUrl から見た相対パスか URL"
    SetHtml = "    var files = {}, fileCount = 0;"
    SetHtml = "    Object.keys(lib).forEach(function (n) {"
    SetHtml = "      if (n.indexOf('file:') !== 0) { return; }"
    SetHtml = "      files[new URL(n.slice(5).trim(), swfUrl).href] = b64(lib[n]);"
    SetHtml = "      fileCount++;"
    SetHtml = "    });"
    SetHtml = "    log('シート読込 ' + Math.round(performance.now() - t0) + 'ms / wasm ' + wasm.length + 'B / swf ' + swf.length + 'B / 追加ファイル ' + fileCount);"
    SetHtml = ""
    SetHtml = "    // 追加ファイルを探す。URL が完全に同じ → ?や#より前が同じ → ファイル名だけ同じ(大文字小文字は区別しない) の順"
    SetHtml = "    // 見つけたら、表の名前から作った URL を返す(読み込んだ SWF の _url になるので、SWF 自身の場所チェックが通る)"
    SetHtml = "    function bare(u) { return u.split(/[?#]/)[0]; }"
    SetHtml = "    function fileName(u) { var b = bare(u); return decodeURIComponent(b.slice(b.lastIndexOf('/') + 1)).toLowerCase(); }"
    SetHtml = "    // 表に置くときの名前。SWF のフォルダーの中なら、そこからの相対パス。外ならファイル名だけ"
    SetHtml = "    var swfDir = new URL('.', swfUrl).href;"
    SetHtml = "    function wantName(url) {"
    SetHtml = "      var b = bare(url);"
    SetHtml = "      return decodeURIComponent(b.indexOf(swfDir) === 0 ? b.slice(swfDir.length) : b.slice(b.lastIndexOf('/') + 1));"
    SetHtml = "    }"
    SetHtml = "    function findFile(url) {"
    SetHtml = "      if (files[url]) { return url; }"
    SetHtml = "      var u;"
    SetHtml = "      for (u in files) { if (bare(u) === bare(url)) { return u; } }"
    SetHtml = "      for (u in files) { if (fileName(u) === fileName(url)) { return u; } }"
    SetHtml = "      return null;"
    SetHtml = "    }"
    SetHtml = "    // テキストのファイル(XML など)が UTF-8 でなければ、Shift_JIS とみなして UTF-8 に直す"
    SetHtml = "    // (Ruffle は Shift_JIS を読めない。昔の日本の Flash は Shift_JIS のテキストを読むものが多い)"
    SetHtml = "    var textExt = /\.(xml|txt|csv|json|ini|html?|as)$/i;"
    SetHtml = "    function toUtf8(bytes, url) {"
    SetHtml = "      if (!textExt.test(bare(url))) { return bytes; }"
    SetHtml = "      try { new TextDecoder('utf-8', { fatal: true }).decode(bytes); return bytes; } catch (e) { }"
    SetHtml = "      log('Shift_JIS → UTF-8 に直しました: ' + wantName(url));"
    SetHtml = "      return new TextEncoder().encode(new TextDecoder('shift_jis').decode(bytes));"
    SetHtml = "    }"
    SetHtml = "    var missing = [];"
    SetHtml = "    window.__flashMissing = missing;"
    SetHtml = "    function reply(bytes, url, type) {"
    SetHtml = "      var res = new Response(bytes, { headers: { 'Content-Type': type } });"
    SetHtml = "      Object.defineProperty(res, 'url', { value: url });    // Ruffle は応答の URL を、読み込んだものの場所(_url)にする"
    SetHtml = "      return Promise.resolve(res);"
    SetHtml = "    }"
    SetHtml = ""
    SetHtml = "    // 2. fetch を差し替える。キャンバスは通信できない(connect-src 'none')ので、シートのバイト列を返す"
    SetHtml = "    var realFetch = window.fetch.bind(window);"
    SetHtml = "    window.fetch = function (input, init) {"
    SetHtml = "      var url = (input && typeof input === 'object' && 'url' in input) ? input.url : String(input);"
    SetHtml = "      if (/\.wasm(\?|$)/.test(url)) {"
    SetHtml = "        log('fetch wasm ← シート');"
    SetHtml = "        return Promise.resolve(new Response(wasm, { headers: { 'Content-Type': 'application/wasm' } }));"
    SetHtml = "      }"
    SetHtml = "      if (url === swfUrl) {"
    SetHtml = "        log('fetch ' + url + ' ← シート');"
    SetHtml = "        return reply(swf, swfUrl, 'application/x-shockwave-flash');"
    SetHtml = "      }"
    SetHtml = "      var found = findFile(url);"
    SetHtml = "      if (found) {"
    SetHtml = "        log('fetch ' + url + ' ← シート(追加ファイル)');"
    SetHtml = "        return reply(toUtf8(files[found], found), found, /\.swf$/i.test(bare(found)) ? 'application/x-shockwave-flash' : 'application/octet-stream');"
    SetHtml = "      }"
    SetHtml = "      // 表に無いファイル。キャンバスからは取りに行けないので、表に置く名前を知らせる"
    SetHtml = "      if (!/^https?:/i.test(url)) { return realFetch(input, init); }"
    SetHtml = "      var want = wantName(url);"
    SetHtml = "      var first = missing.indexOf(want) < 0;"
    SetHtml = "      if (first) { missing.push(want); }"
    SetHtml = "      status('表に無いファイルを読もうとしています: ' + missing.map(function (n) { return 'file:' + n; }).join(', '));"
    SetHtml = "      // 1回目は1秒待ってから失敗を返す。2回目からは返さずに待たせる"
    SetHtml = "      // (失敗するとすぐ読み直す SWF があり、失敗を返し続けると読み直しが増え続けてキャンバスが落ちるため)"
    SetHtml = "      if (!first) { return new Promise(function () { }); }"
    SetHtml = "      log('fetch (表に無いので読めません) ' + url);"
    SetHtml = "      return new Promise(function (resolve, reject) {"
    SetHtml = "        setTimeout(function () { reject(new TypeError('表に無いファイルです: ' + url)); }, 1000);"
    SetHtml = "      });"
    SetHtml = "    };"
    SetHtml = ""
    SetHtml = "    // 3. デバイスフォントのフォントを差し替える。Ruffle はどの文字も「""Noto Sans""」で描こうとするが、"
    SetHtml = "    //    Windows には無いので、ブラウザーが行の高さの大きい日本語フォントで代わりに描き、文字欄からはみ出す。"
    SetHtml = "    //    Flash 時代のフォント(既定は MS ゴシック)に差し替え、倍率で大きさも変えられるようにする(下の「文字」欄で設定)"
    SetHtml = "    var FONT_DEFAULT = { names: 'MS Gothic', scale: 100 };"
    SetHtml = "    var fontKey = 'flashOnExcel.font:' + swfUrl;   // 設定の保存先(SWF ごと)"
    SetHtml = "    function loadFont() {"
    SetHtml = "      try { var v = JSON.parse(localStorage.getItem(fontKey)); if (v && v.names && v.scale) { return v; } } catch (e) { }"
    SetHtml = "      return { names: FONT_DEFAULT.names, scale: FONT_DEFAULT.scale };"
    SetHtml = "    }"
    SetHtml = "    var font = loadFont(), fontFamily = '';"
    SetHtml = "    function setFamily() {"
    SetHtml = "      fontFamily = font.names.split(',').map(function (n) { return n.trim().replace(/""/g, ''); })"
    SetHtml = "        .filter(function (n) { return n; }).map(function (n) { return '""' + n + '""'; }).concat(['""Noto Sans""', 'sans-serif']).join(', ');"
    SetHtml = "    }"
    SetHtml = "    setFamily();"
    SetHtml = "    [window.CanvasRenderingContext2D, window.OffscreenCanvasRenderingContext2D].forEach(function (C) {"
    SetHtml = "      if (!C) { return; }"
    SetHtml = "      var d = Object.getOwnPropertyDescriptor(C.prototype, 'font');"
    SetHtml = "      Object.defineProperty(C.prototype, 'font', {"
    SetHtml = "        configurable: true, get: d.get,"
    SetHtml = "        set: function (v) {"
    SetHtml = "          var m = /^(.*?)([\d.]+)px ""Noto Sans""$/.exec(v);"
    SetHtml = "          d.set.call(this, m ? m[1] + (Number(m[2]) * font.scale / 100) + 'px ' + fontFamily : v);"
    SetHtml = "        }"
    SetHtml = "      });"
    SetHtml = "    });"
    SetHtml = ""
    SetHtml = "    // 4. Ruffle 本体を読み込む。publicPath は wasm の URL を組み立てるためだけの名前(実際には取りに行かない)"
    SetHtml = "    window.RufflePlayer = window.RufflePlayer || {};"
    SetHtml = "    window.RufflePlayer.config = {"
    SetHtml = "      publicPath: 'https://ruffle.invalid/',"
    SetHtml = "      polyfills: false,"
    SetHtml = "      autoplay: 'on',"
    SetHtml = "      unmuteOverlay: 'visible',"
    SetHtml = "      splashScreen: false,"
    SetHtml = "      letterbox: 'on',"
    SetHtml = "      upgradeToHttps: false,"
    SetHtml = "      deviceFontRenderer: 'canvas',   // 端末のフォントで描く文字(デバイスフォント)を、ブラウザーのフォントで描く。Ruffle 内蔵のフォントには日本語が無いため"
    SetHtml = "      base: swfDir,   // SWF が読み込む相対パスを、キャンバスではなく SWF のフォルダから解決させる(本物の Flash Player と同じ)"
    SetHtml = "      openUrlMode: 'deny',"
    SetHtml = "      logLevel: 'warn'"
    SetHtml = "    };"
    SetHtml = "    (0, eval)(lib['ruffle.js']);"
    SetHtml = ""
    SetHtml = "    // 5. プレイヤーを置き、SWF の場所として swfUrl を渡して読み込む(中身は fetch の差し替えでシートの SWF が返る)"
    SetHtml = "    //    文字の設定を変えたときは、作り直す(Ruffle は一度描いた文字を覚えているため)"
    SetHtml = "    var stage = document.getElementById('stage'), player = null;"
    SetHtml = "    async function startPlayer() {"
    SetHtml = "      if (player) { player.remove(); }"
    SetHtml = "      missing.length = 0;"
    SetHtml = "      player = window.RufflePlayer.newest().createPlayer();"
    SetHtml = "      stage.appendChild(player);"
    SetHtml = "      var api = (typeof player.ruffle === 'function') ? player.ruffle() : player;"
    SetHtml = "      player.addEventListener('loadedmetadata', function () {"
    SetHtml = "        var m = api.metadata;"
    SetHtml = "        if (m && m.width && m.height) { stage.style.aspectRatio = m.width + ' / ' + m.height; }"
    SetHtml = "      });"
    SetHtml = "      status('Ruffle 起動中…');"
    SetHtml = "      await api.load({ url: swfUrl });"
    SetHtml = "      if (!missing.length) { status('再生中: ' + swfUrl); }"
    SetHtml = "    }"
    SetHtml = "    await startPlayer();"
    SetHtml = ""
    SetHtml = "    // 6. 文字の設定欄"
    SetHtml = "    var cfg = document.getElementById('cfg'), cfgFont = document.getElementById('cfgFont');"
    SetHtml = "    var cfgScale = document.getElementById('cfgScale'), cfgScaleText = document.getElementById('cfgScaleText');"
    SetHtml = "    function showCfg() { cfgFont.value = font.names; cfgScale.value = font.scale; cfgScaleText.textContent = font.scale + '%'; }"
    SetHtml = "    cfgScale.addEventListener('input', function () { cfgScaleText.textContent = cfgScale.value + '%'; });"
    SetHtml = "    document.getElementById('cfgBtn').addEventListener('click', function () { cfg.hidden = !cfg.hidden; showCfg(); });"
    SetHtml = "    document.getElementById('cfgReset').addEventListener('click', function () { cfgFont.value = FONT_DEFAULT.names; cfgScale.value = FONT_DEFAULT.scale; cfgScaleText.textContent = FONT_DEFAULT.scale + '%'; });"
    SetHtml = "    document.getElementById('cfgApply').addEventListener('click', async function () {"
    SetHtml = "      font = { names: cfgFont.value.trim() || FONT_DEFAULT.names, scale: Number(cfgScale.value) || FONT_DEFAULT.scale };"
    SetHtml = "      setFamily();"
    SetHtml = "      try { localStorage.setItem(fontKey, JSON.stringify(font)); } catch (e) { log('設定を保存できませんでした(この回だけ使います)'); }"
    SetHtml = "      log('文字の設定: ' + font.names + ' / ' + font.scale + '%');"
    SetHtml = "      showCfg();"
    SetHtml = "      try { await startPlayer(); } catch (e) { status('エラー: ' + (e && (e.message || e))); }"
    SetHtml = "    });"
    SetHtml = "    window.__flashState = 'loaded';"
    SetHtml = "  } catch (e) {"
    SetHtml = "    status('エラー: ' + (e && (e.message || e)));"
    SetHtml = "    window.__flashState = 'error: ' + (e && (e.stack || e.message || e));"
    SetHtml = "  }"
    SetHtml = "})();"
    SetHtml = "</script>"
    SetHtml = "</body>"
    SetHtml = "</html>"

    Html_Flash = SetHtml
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
