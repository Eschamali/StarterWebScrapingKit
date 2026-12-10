Attribute VB_Name = "Demo_WebView2SheetFlash"
'***************************************************************************************************
'               Excel キャンバス(WebView2ワークシート)で Flash(SWF)を動かす Demo です
'   Flash エミュレーター「Ruffle」の本体と SWF をセルに置き、キャンバスへはデータ連携だけで渡します。
'   キャンバスの中は純粋な HTML / CSS / JavaScript で、通信は一切しません(できません)
'
'       `ExcelDashboardCollection.cls/ExcelDashboard.cls`をインポートしたうえでご利用ください
'       Ruffle は、https://ruffle.rs/ の「ウェブ版(selfhosted)」の zip を各自で入手してください
'---------------------------------------------------------------------------------------------------
'   前提：データの枠を用意したブック(FlashPlayerBook.xlsx)を使います。1ブック 1ゲームです
'       ・シート Setting … 名前「SWFのURL」のセル(SWF の場所として見せる URL。空欄でも OK)
'       ・シート Data    … 表 FlashPlayerRuntime(Ruffle 本体) / SWFData(起点の SWF) / AddData(追加データ) / SaveData(セーブデータ)。
'                          列はどれも Name / Data。SaveData は無くても動きます(セーブを表に残せないだけです)
'       このモジュールは、上の表の中身を書き換えるだけです。シートや表は作りません
'---------------------------------------------------------------------------------------------------
'   使い方(上から順に)
'       1. Flash用Ruffle本体をシートに置く   … Ruffle の zip(または展開したフォルダー)から、ruffle.js と wasm を表 FlashPlayerRuntime に置く(最初の1回)
'       2. Flash用SWFをシートに置く          … SWF を表 SWFData に、SWF の場所として見せる URL を「SWFのURL」に置く(SWF を替えるたび)
'       3. Flash用追加ファイルをシートに置く … SWF が後から読み込むファイル(別の SWF・XML・画像など)を表 AddData に置く(必要なときだけ)
'          Flash用追加フォルダーをシートに置く … 3 をフォルダーごと。中のファイルを全部、そのフォルダーからの相対パスで置く
'       4. Flashゲーム起動                   … データ連携を組み直して、キャンバス「Flash」を作る(ゲームが始まります)
'   キャンバスを作るのは 4 だけです(1 だけは、SWF も置いてあれば続けて作り直します)。2・3 は表に置くだけなので、
'   追加データを全部置き終えてから 4 を実行してください(途中でゲームが始まって、足りないファイルを読みに行かないように)
'   「SWFのURL」はセルを直接書き換えても構いません。キャンバスを開き直すと、その URL で読み込みます
'---------------------------------------------------------------------------------------------------
'   仕組みと制限
'       ・データは各表に、1セル CellChars 文字ずつ並べます。wasm と SWF と追加データは Base64 です
'       ・データ連携(getDataBindingValue)1つで運べる量は、Desktop版で約 20MiB、Web版で約 5MiB まででした(2026/12/05 時点の実測)。
'         超えるとエラーにならず、Desktop版は待ったまま、Web版は 30 秒後に undefined が返ります。
'         そのため、どちらでも動くように、表ごとに KeyChars 文字ごとの行範囲に分けて、別々のキー(runtime1, swf1, add1, …)でつなぎます
'       ・キャンバスは通信できない(connect-src 'none')ので、Ruffle が wasm や SWF を取りに行く fetch を差し替えて、
'         セルから持ってきたバイト列を返します。SWF の場所(_url)は、「SWFのURL」の URL に見せかけます
'         (置き場所を確かめる SWF 向け。空欄なら SWFData の Name(ファイル名)で読み込みます)
'       ・SWF が別のファイルを読み込む(loadMovie など)ときは、そのファイルも表 AddData に置きます。
'         Name は SWF の場所から見た相対パスか URL です。表に無いファイルを読もうとすると、キャンバスの下に置くべき名前が出ます
'         サイトの作りどおりに保存したフォルダー(SWF と同じ階層が起点)があれば、フォルダーごと置けます
'       ・セーブデータについて: Ruffle は SharedObject(Flash のセーブ)を localStorage に置きます(キーは「ホスト名/パス/名前」、値は .sol の Base64)。
'         キャンバスを作るとき、表 SaveData の行を localStorage に入れてから Ruffle を動かします。
'         キャンバスの右の欄には、localStorage のセーブを表 SaveData と同じ形でリアルタイムに出します。「表をコピー」して表に貼ると、次からはそのセーブで始まります。
'         Ruffle がセーブを書き出すのは、SWF が flush() を呼んだときと、ページを離れるとき(pagehide)・プレイヤーを閉じたときだけです。
'         そこで、Ruffle の pagehide の受け手を SaveFlushSec 秒ごと(既定 5 秒)と、欄の「今のセーブを書き出す」で呼び、ゲームを続けたまま書き出させます
'         (キャンバスからセルへは、まだ書き込めないため、表への貼り付けは手作業です)
'       ・日本語について: 端末のフォントで描く文字は、ブラウザーのフォントで描かせます。SWF が指定したフォントが PC に無いときは、
'         既定のフォント(MS ゴシック)で描きます。
'         文字が欄からはみ出すときは、キャンバスの下の「文字」ボタンで、フォントと大きさを変えられます。
'         Shift_JIS の XML などは UTF-8 に直して渡します
'       ・Excel は 5 秒ごとにキャンバスへ生存確認を送り、3 秒以内に返事がないとキャンバスを閉じます(画面が灰色になります)。
'         Ruffle は 1 フレーム分の ActionScript を続けて実行するので、1 フレームに数秒かかる SWF では返事ができません。
'         StopHealthCheck が True なら、キャンバスを作るときに、CDP で Excel のページに手を入れて生存確認を止めます。
'         Web 版の Excel では、「Flash生存確認を止める_Web版」をブラウザーに対して 1 回実行します
'* 注意事項：・Ruffle のライセンス(MIT / Apache-2.0)の表記は、配布するときに同梱してください
'            ・SWF を配布するときは、その SWF の権利者の許可を確認してください
'            ・表の並べ替えはしないでください(同じ Name の行を、上から順につなげて元に戻すため)
'***************************************************************************************************
Option Explicit



'***************************************************************************************************
'                                   ■■■ 接続設定 ■■■
'***************************************************************************************************
Private Const DashDebugPort As Long = 9222                              'CDPポート
Private Const ConnectBookName As String = "FlashPlayerBook.xlsx"        'データとキャンバスを置くブック名 ※CDP接続先(コードエディターを開いたブック)と一致させるように



'***************************************************************************************************
'                          ■■■ ブックの枠(シート・表・セル)の名前 ■■■
'***************************************************************************************************
Private Const SettingSheet      As String = "Setting"               '設定のシート名
Private Const SwfUrlName        As String = "SWFのURL"              '上のシートの名前付きセル(SWF の場所として見せる URL)
Private Const RuntimeTable      As String = "FlashPlayerRuntime"    'Ruffle 本体(ruffle.js / ruffle.wasm)を置く表
Private Const SwfTable          As String = "SWFData"               '起点の SWF を置く表(Name は SWF のファイル名)
Private Const AddTable          As String = "AddData"               '追加データを置く表(Name は SWF から見た相対パスか URL)
Private Const SaveTable         As String = "SaveData"              'セーブデータを置く表(Name は localStorage のキー、Data は .sol の Base64)



'***************************************************************************************************
'                                ■■■ キャンバスとデータ連携 ■■■
'***************************************************************************************************
Private Const FlashCanvasName   As String = "Flash"                 'Flash を描く WebView2ワークシート名(ほかのシートと同じ名前にはできません)
Private Const StopHealthCheck   As Boolean = False                  'True なら、キャンバスを作るときに Excel の生存確認を止める(1 フレームに 3 秒以上かかる SWF で、キャンバスが閉じられないように。CDP で Excel のページに手を入れます)
Private Const RuntimeKeyPrefix  As String = "runtime"               '表 FlashPlayerRuntime のデータ連携キーの頭(runtime1, runtime2, …)
Private Const SwfKeyPrefix      As String = "swf"                   '表 SWFData のデータ連携キーの頭(swf1, swf2, …)
Private Const AddKeyPrefix      As String = "add"                   '表 AddData のデータ連携キーの頭(add1, add2, …)
Private Const SaveKeyPrefix     As String = "save"                  '表 SaveData のデータ連携キーの頭(save1, save2, …)
Private Const SaveFlushSec      As Long = 5                         'Ruffle にセーブを自動で書き出させる間隔(秒)。0 なら自動では書き出さない(欄の「今のセーブを書き出す」だけ)
Private Const SwfUrlKey         As String = "swfurl"                '「SWFのURL」のデータ連携キー
Private Const CellChars         As Long = 32000                     '1セルに入れる文字数(上限 32,767 より少し小さく)
Private Const KeyChars          As Long = 4000000                   '1キーで運ぶ文字数の目安(Web版の約 5MiB に余裕を持たせる)
Private Const ExtractFolderName As String = "RuffleForExcelCanvas"  'zip を展開する一時フォルダー名(%TEMP% の下)
Private Const YieldFiles        As Long = 10                        'ファイルをこの数だけ読むごとに、DoEvents で Excel に操作を返す(ファイルが多いときに固まらないように)
Private Const YieldRows         As Long = 20                        'セルをこの行数だけ書くごとに、DoEvents で Excel に操作を返す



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
'* 機能　　：Ruffle の zip を選び、ruffle.js と wasm を表 FlashPlayerRuntime に置きます
'---------------------------------------------------------------------------------------------------
'* 詳細説明：SWF も置いてあれば、続けてキャンバス「Flash」を作り直します(データ連携の行範囲が変わるため)
'***************************************************************************************************
Sub Flash用Ruffle本体をシートに置く()
    Dim ZipPath As Variant
    ZipPath = Application.GetOpenFilename("Ruffle ウェブ版(selfhosted)の zip,*.zip", , "Ruffle の zip を選んでください")
    If VarType(ZipPath) = vbBoolean Then Exit Sub   'キャンセル

    If Not PutRuffle(CStr(ZipPath)) Then MsgBox "Ruffle を置けませんでした(イミディエイト ウィンドウを見てください)", vbCritical, "Flash on Excel": Exit Sub
    If HasRows(SwfTable) Then
        If Not BuildFlashCanvas() Then MsgBox "キャンバスを作れませんでした(イミディエイト ウィンドウを見てください)", vbCritical, "Flash on Excel"
    Else
        MsgBox "Ruffle を置きました。次に「Flash用SWFをシートに置く」を実行してください", vbInformation, "Flash on Excel"
    End If
End Sub

'***************************************************************************************************
'* 機能　　：SWF を選んで表 SWFData に置き、SWF の場所として見せる URL を「SWFのURL」に置きます
'---------------------------------------------------------------------------------------------------
'* 詳細説明：・URL の入力欄には、今の「SWFのURL」が入っています。そのままなら OK で構いません
'            ・表に置くだけで、キャンバスは作りません。追加データも置いてから「Flashゲーム起動」を実行してください
'* 注意事項：URL は、置き場所を確かめる SWF(サイトロック)向けです。空欄なら SWF のファイル名で読み込みます
'***************************************************************************************************
Sub Flash用SWFをシートに置く()
    Dim SwfPath As Variant
    SwfPath = Application.GetOpenFilename("Flash(SWF),*.swf", , "SWF を選んでください")
    If VarType(SwfPath) = vbBoolean Then Exit Sub   'キャンセル

    Dim UrlCell As Range: Set UrlCell = SwfUrlCell()
    If UrlCell Is Nothing Then MsgBox "「" & SwfUrlName & "」のセルが見つかりません(イミディエイト ウィンドウを見てください)", vbCritical, "Flash on Excel": Exit Sub
    Dim SwfUrl As String
    SwfUrl = InputBox("SWF の場所として見せる URL を入れてください(置き場所を確かめる SWF 向け。無ければ空欄のまま OK)", "Flash on Excel", CStr(UrlCell.Value))
    If StrPtr(SwfUrl) = 0 Then Exit Sub   'キャンセル

    If Not PutSwf(CStr(SwfPath), SwfUrl) Then MsgBox "SWF を置けませんでした(イミディエイト ウィンドウを見てください)", vbCritical, "Flash on Excel": Exit Sub
    ShowNextStep "SWF を置きました。"
End Sub

'***************************************************************************************************
'* 機能　　：SWF が後から読み込むファイル(別の SWF・XML・画像など)を選び、表 AddData に置きます
'---------------------------------------------------------------------------------------------------
'* 詳細説明：・ファイルは複数選べます。1つずつ、SWF から見た名前を聞きます(最初はファイル名が入っています)
'            ・名前は、キャンバスの下に「追加データに無いファイルを読もうとしています: ○○」と出たときの ○○ です
'              ファイルを元の名前のまま保存しておけば、聞かれた名前は変えずに OK で済みます
'            ・ファイルが少ないとき向けです。多いときは「Flash用追加フォルダーをシートに置く」を使ってください
'            ・表に置くだけで、キャンバスは作りません。置き終えたら「Flashゲーム起動」を実行してください
'* 注意事項：追加データの行を外すときは、表 AddData の行を消してから「Flashゲーム起動」を実行してください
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
    ShowNextStep "追加ファイルを置きました。"
End Sub

'***************************************************************************************************
'* 機能　　：フォルダーを選び、中のファイルを全部(下のフォルダーも)、表 AddData に相対パスの Name で置きます
'---------------------------------------------------------------------------------------------------
'* 詳細説明：・選ぶのは、SWF と同じ階層にあたるフォルダーです。サイトの作りどおりに保存しておいてください
'              例) SWF が http://example.com/game/main.swf で、http://example.com/game/Parameters/text.xml を読むなら、
'                  game にあたるフォルダーを選ぶと Name「Parameters/text.xml」で置かれます
'            ・置く前に、今ある追加データの行を全部外すかを聞きます
'            ・ファイルが多いとき(大量データ)向けです
'            ・表に置くだけで、キャンバスは作りません。置き終えたら「Flashゲーム起動」を実行してください
'***************************************************************************************************
Sub Flash用追加フォルダーをシートに置く()
    Dim FolderPath As String
    With Application.FileDialog(msoFileDialogFolderPicker)
        .Title = "SWF と同じ階層にあたるフォルダーを選んでください(中のファイルを全部置きます)"
        If .show <> -1 Then Exit Sub   'キャンセル
        FolderPath = .SelectedItems(1)
    End With

    Dim Answer As VbMsgBoxResult
    Answer = MsgBox("今ある追加データの行を全部外してから置きますか？" & vbLf & _
                    "「いいえ」なら、同じ名前の分だけ置き換えて、ほかは残します", vbYesNoCancel + vbQuestion, "Flash on Excel")
    If Answer = vbCancel Then Exit Sub

    If Not PutExtraFolder(FolderPath, Answer = vbYes) Then MsgBox "フォルダーの中身を置けませんでした(イミディエイト ウィンドウを見てください)", vbCritical, "Flash on Excel": Exit Sub
    ShowNextStep "フォルダーの中身を置きました。"
End Sub

'***************************************************************************************************
'* 機能　　：各表の行数に合わせてデータ連携を組み直し、キャンバス「Flash」を作ります(あれば置き換えます)。ゲームが始まります
'---------------------------------------------------------------------------------------------------
'* 詳細説明：SWF や追加データを置き直したときも、これで作り直してください(データ連携の行範囲が変わるため)
'***************************************************************************************************
Sub Flashゲーム起動()
    If Not BuildFlashCanvas() Then MsgBox "キャンバスを作れませんでした(イミディエイト ウィンドウを見てください)", vbCritical, "Flash on Excel"
End Sub

'***************************************************************************************************
'* 機能　　：Web 版の Excel で、キャンバスの生存確認を止めます(必要なときに 1 回だけ実行します)
'---------------------------------------------------------------------------------------------------
'* 詳細説明：・普段使いのブラウザー(「User Data」)に DevToolsActivePort ファイルから接続し、Web 版の Excel で
'              キャンバスを表示しているページ(excel.html。iframe として入っています)に、TurnOffHealthCheck と同じ手を入れます
'            ・事前に、ブラウザーの「edge://inspect/#remote-debugging」で、リモートデバッグを許可してください
'            ・キャンバスのブックは、Web 版の Excel で開いておいてください(このブックや ConnectBookName は使いません)
'* 注意事項：・ブックのタブを再読み込みしたり、開き直したりすると元に戻るので、そのときはもう一度実行してください
'            ・excel.html が複数あるとき(Web 版のブックを複数のタブで開いているときなど)は、
'              最初に見つかった 1 つだけに手を入れます。止めたいブックのタブだけを開いて実行してください
'***************************************************************************************************
Sub Flash生存確認を止める_Web版()
    On Error GoTo Failed
    Const UserName As String = "User Data"

    '1. 普段使いのブラウザーに、DevToolsActivePort ファイルから接続
    BrowserCapabilities.Set_UserDataDirName = UserName
    Dim WebSocketCDP As CDPCoreViaWebSocket: Set WebSocketCDP = New CDPCoreViaWebSocket
    WebSocketCDP.AutoConnectDevToolsActivePort BrowserCapabilities
    ReattachOptions.Set_WebSocketMode(WebSocketCDP) = UserName
    Dim Browser As CDPBrowser: Set Browser = New CDPBrowser
    Browser.reattach ReattachOptions

    '2. excel.html(iframe)の生存確認を止めて、切断
    Dim Stopped As Boolean: Stopped = TurnOffHealthCheck(Browser, kFrame)
    Browser.DisconnectCDP
    If Stopped Then
        MsgBox "Web 版の Excel の生存確認を止めました", vbInformation, "Flash on Excel"
    Else
        MsgBox "生存確認を止められませんでした(イミディエイト ウィンドウを見てください)", vbExclamation, "Flash on Excel"
    End If
    Exit Sub

Failed:
    Debug.Print "[Flash] ブラウザーに接続できませんでした: " & Err.Description
    If Not Browser Is Nothing Then Browser.DisconnectCDP
    MsgBox "ブラウザーに接続できませんでした(イミディエイト ウィンドウを見てください)", vbCritical, "Flash on Excel"
End Sub

'***************************************************************************************************
'* 機能　　：表に置いたあとの案内を出します。足りないもの(Ruffle 本体・SWF)があればそれを、そろっていれば次の手順を案内します
'---------------------------------------------------------------------------------------------------
'* 引数　　：Placed         置いたものの一文(例: "SWF を置きました。")
'***************************************************************************************************
Private Sub ShowNextStep(Placed As String)
    If Not HasRows(RuntimeTable, "ruffle.js") Then
        MsgBox Placed & "次に「Flash用Ruffle本体をシートに置く」を実行してください", vbInformation, "Flash on Excel"
    ElseIf Not HasRows(SwfTable) Then
        MsgBox Placed & "次に「Flash用SWFをシートに置く」を実行してください", vbInformation, "Flash on Excel"
    Else
        MsgBox Placed & vbLf & "追加データがあれば続けて置き、置き終えたら「Flashゲーム起動」を実行してください", vbInformation, "Flash on Excel"
    End If
End Sub



'***************************************************************************************************
'                              ■■■ 表にデータを置く処理 ■■■
'***************************************************************************************************
'* 機能　　：Ruffle の ruffle.js と wasm を、表 FlashPlayerRuntime に置きます(表の中身は全部置き換えます)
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
    PutRuffle = WriteTable(RuntimeTable, Empty, Rows, True)
    If PutRuffle Then Debug.Print "[Flash] Ruffle を置きました: " & JsName & " / " & WasmName & " (" & Rows.Count & " 行)"
End Function

'***************************************************************************************************
'* 機能　　：SWF を表 SWFData に置きます(表の中身は全部置き換えます)。URL を渡したときは「SWFのURL」も書き換えます
'---------------------------------------------------------------------------------------------------
'* 返り値　：置けたら True
'* 引数　　：SwfPath        SWF ファイル。表の Name は、このファイル名になります
'            SwfUrl         SWF の場所(_url)として見せる URL。空文字なら「SWFのURL」を空にします(SWF のファイル名で読み込む)
'                           省くと「SWFのURL」はそのままです
'***************************************************************************************************
Function PutSwf(SwfPath As String, Optional SwfUrl As Variant) As Boolean
    Dim SwfName As String: SwfName = Dir(SwfPath)
    If Len(SwfName) = 0 Then Debug.Print "[Flash] SWF が見つかりません: " & SwfPath: Exit Function

    '1. URL のセル(省いたときは触らない)
    If Not IsMissing(SwfUrl) Then
        Dim UrlCell As Range: Set UrlCell = SwfUrlCell()
        If UrlCell Is Nothing Then Exit Function
        If Len(Trim$(CStr(SwfUrl))) = 0 Then
            UrlCell.ClearContents
        Else
            UrlCell.Value = "'" & Trim$(CStr(SwfUrl))
        End If
    End If

    '2. SWF の表
    Dim Rows As Collection: Set Rows = New Collection
    AddChunks Rows, SwfName, BytesToBase64(ReadBinary(SwfPath))
    PutSwf = WriteTable(SwfTable, Empty, Rows, True)
    If PutSwf Then Debug.Print "[Flash] SWF を置きました: " & SwfPath & " (" & Rows.Count & " 行) URL=" & CStr(SwfUrlCell().Value)
End Function

'***************************************************************************************************
'* 機能　　：SWF が後から読み込むファイルを、表 AddData に置きます(同じ Name の分は置き換えます)
'---------------------------------------------------------------------------------------------------
'* 返り値　：置けたら True
'* 引数　　：FilePath       置くファイル
'            RequestName    SWF から見た名前。SWF の場所(SWFのURL)からの相対パス、または URL(例: viridian_game.swf)
'---------------------------------------------------------------------------------------------------
'* 詳細説明：キャンバスは、読み込もうとした URL と比べて、URL が同じ → ?や#より前が同じ → ファイル名だけ同じ、の順で探します
'***************************************************************************************************
Function PutExtraFile(FilePath As String, RequestName As String) As Boolean
    If Len(Dir(FilePath)) = 0 Then Debug.Print "[Flash] ファイルが見つかりません: " & FilePath: Exit Function
    Dim Name As String: Name = Trim$(RequestName)
    If LCase$(Left$(Name, 5)) = "file:" Then Name = Trim$(Mid$(Name, 6))   '前の版の「file:名前」で渡されても受け付ける
    If Len(Name) = 0 Then Debug.Print "[Flash] SWF から見た名前が空です: " & FilePath: Exit Function

    Dim Rows As Collection: Set Rows = New Collection
    If FileLen(FilePath) = 0 Then
        Rows.Add Array(Name, vbNullString)   '空のファイルも1行置く(読み込まれたら空で返すため)
    Else
        AddChunks Rows, Name, BytesToBase64(ReadBinary(FilePath))
    End If
    PutExtraFile = WriteTable(AddTable, Array(Name), Rows)
    If PutExtraFile Then Debug.Print "[Flash] 追加ファイルを置きました: " & Name & " ← " & FilePath & " (" & Rows.Count & " 行)"
End Function

'***************************************************************************************************
'* 機能　　：フォルダーの中のファイルを全部(下のフォルダーも)、表 AddData に相対パスの Name で置きます
'---------------------------------------------------------------------------------------------------
'* 返り値　：置けたら True
'* 引数　　：FolderPath     SWF と同じ階層にあたるフォルダー
'            ReplaceAll     True なら、今ある追加データの行を全部外してから置く。False なら同じ名前の分だけ置き換える
'---------------------------------------------------------------------------------------------------
'* 詳細説明：・Name は、FolderPath からの相対パスを「/」区切りにしたものです(例: Parameters/text.xml)
'            ・desktop.ini と Thumbs.db は置きません
'            ・表にはまとめて1回で書きます。データ連携は BuildFlashCanvas が KeyChars 文字ごとの行範囲に分けるので、
'              合計が大きくても、1キーあたりは Web 版の上限(約 5MiB)に収まります
'            ・ファイルが多くても固まらないよう、YieldFiles 個ごとにステータスバーに進み具合を出して、DoEvents を挟みます
'***************************************************************************************************
Function PutExtraFolder(FolderPath As String, Optional ReplaceAll As Boolean) As Boolean
    Dim Fso As Object: Set Fso = CreateObject("Scripting.FileSystemObject")
    If Not Fso.FolderExists(FolderPath) Then Debug.Print "[Flash] フォルダーが見つかりません: " & FolderPath: Exit Function

    '1. ファイルを集める(各要素は Array(相対パス, フルパス, 大きさ))
    Dim Base As String: Base = Fso.GetFolder(FolderPath).Path
    If Right$(Base, 1) <> "\" Then Base = Base & "\"
    Dim Found As Collection: Set Found = New Collection
    CollectFiles Fso.GetFolder(Base), Base, Found
    If Found.Count = 0 Then Application.StatusBar = False: Debug.Print "[Flash] フォルダーにファイルがありません: " & FolderPath: Exit Function

    '2. Base64 にして行を作る。置き換える Name の一覧も作る
    Dim Rows As Collection: Set Rows = New Collection
    Dim Names() As String: ReDim Names(0 To Found.Count - 1)
    Dim Item As Variant, i As Long
    For Each Item In Found
        Names(i) = CStr(Item(0)): i = i + 1
        If Item(2) = 0 Then
            Rows.Add Array(CStr(Item(0)), vbNullString)   '空のファイルも1行置く(読み込まれたら空で返すため)
        Else
            AddChunks Rows, CStr(Item(0)), BytesToBase64(ReadBinary(CStr(Item(1))))
        End If
        Debug.Print "[Flash]   " & Item(0) & " (" & Item(2) & " バイト)"
        If i Mod YieldFiles = 0 Then Progress "ファイルを読み込み中… " & i & " / " & Found.Count
    Next

    '3. 表に書く
    PutExtraFolder = WriteTable(AddTable, Names, Rows, ReplaceAll)
    Application.StatusBar = False
    If PutExtraFolder Then Debug.Print "[Flash] フォルダーの中身を置きました: " & Found.Count & " ファイル (" & Rows.Count & " 行) ← " & FolderPath
End Function

'***************************************************************************************************
'* 機能　　：表に、その Name の行があるかを返します。Name を省くと、Name が空でない行が1つでもあるかを返します
'***************************************************************************************************
Private Function HasRows(TableName As String, Optional Name As String) As Boolean
    Dim Table As ListObject: Set Table = FindTable(TableName)
    If Table Is Nothing Then Exit Function
    If Table.DataBodyRange Is Nothing Then Exit Function
    If Len(Name) = 0 Then
        HasRows = Application.WorksheetFunction.CountA(Table.ListColumns(1).DataBodyRange) > 0
    Else
        HasRows = Application.WorksheetFunction.CountIf(Table.ListColumns(1).DataBodyRange, Name) > 0
    End If
End Function

'***************************************************************************************************
'* 機能　　：表の中身を書き直します。Names の行は NewRows に置き換え、それ以外の行は残します
'---------------------------------------------------------------------------------------------------
'* 返り値　：書けたら True
'* 引数　　：TableName      書き直す表(FlashPlayerRuntime / SWFData / AddData)
'            Names          置き換える Name の配列(ReplaceAll のときは使いません)
'            NewRows        新しい行(各要素は Array(Name, Data))
'            ReplaceAll     True なら、今ある行を全部外して NewRows だけにする
'---------------------------------------------------------------------------------------------------
'* 詳細説明：・表の位置・見た目はそのままで、行数だけ変えます(表を作り直しません)。行が無いときは空の1行を残します
'            ・表は横に並んでいるので、行を挿入せずに、表の下の空いたセルへ広げます(ほかの表はずれません)
'              縮めたときは、表から外れた行(その表の列だけ)を消します
'            ・セルの頭に「'」を付けて書きます(Base64 が「+」「=」で始まっても、数式にならないように)
'            ・YieldRows 行ごとに、ステータスバーに進み具合を出して、DoEvents で Excel に操作を返します
'***************************************************************************************************
Private Function WriteTable(TableName As String, Names As Variant, NewRows As Collection, Optional ReplaceAll As Boolean) As Boolean
    Dim Table As ListObject: Set Table = FindTable(TableName)
    If Table Is Nothing Then Exit Function

    '1. 残す行を集め、新しい行を後ろに足す
    Dim Rows As Collection, Item As Variant
    If ReplaceAll Then
        Set Rows = New Collection
    Else
        Set Rows = KeepRows(Table, Names)
    End If
    For Each Item In NewRows
        Rows.Add Item
    Next

    '2. 今の中身を消して、行数を合わせる
    On Error GoTo Failed
    Application.ScreenUpdating = False
    Dim OldBody As Range: Set OldBody = Table.DataBodyRange
    Dim NewCount As Long: NewCount = Rows.Count
    If NewCount = 0 Then NewCount = 1   '空の1行を残す
    If Not OldBody Is Nothing Then OldBody.ClearContents
    Table.Resize Table.HeaderRowRange.Resize(NewCount + 1)
    If Not OldBody Is Nothing Then
        If OldBody.Rows.Count > NewCount Then OldBody.Offset(NewCount).Resize(OldBody.Rows.Count - NewCount).Clear
    End If

    '3. 1セルずつ書く(1セル 32,000 文字前後の文字列なので、配列でまとめて書かずに1つずつ)
    '※書き込み先は、見出しの下から数えて取る。表が見出しと空の1行だけになると、DataBodyRange は Nothing を返すため
    Dim Body As Range: Set Body = Table.HeaderRowRange.Offset(1).Resize(NewCount)
    Dim r As Long
    For Each Item In Rows
        r = r + 1
        Body.Cells(r, 1).Value = "'" & Item(0)
        Body.Cells(r, 2).Value = "'" & Item(1)
        If r Mod YieldRows = 0 Then Progress "表 " & TableName & " に書き込み中… " & r & " / " & Rows.Count & " 行"
    Next
    Application.ScreenUpdating = True
    Application.StatusBar = False

    WriteTable = True
    Exit Function

Failed:
    Application.ScreenUpdating = True
    Application.StatusBar = False
    Debug.Print "[Flash] 表 " & TableName & " に書けませんでした: " & Err.Description
End Function

'***************************************************************************************************
'* 機能　　：表の行のうち、Names 以外の Name の行を Collection(各要素は Array(Name, Data))で返します。Name が空の行は外します
'***************************************************************************************************
Private Function KeepRows(Table As ListObject, Names As Variant) As Collection
    Set KeepRows = New Collection
    If Table.DataBodyRange Is Nothing Then Exit Function

    Dim Values As Variant: Values = Table.DataBodyRange.Value
    Dim i As Long, n As Variant, Skip As Boolean
    For i = 1 To UBound(Values, 1)
        Skip = (Len(CStr(Values(i, 1))) = 0)
        If IsArray(Names) Then
            For Each n In Names
                If CStr(Values(i, 1)) = CStr(n) Then Skip = True
            Next
        End If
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
'* 機能　　：ブックの中から、その名前の表を返します。無ければ Nothing
'***************************************************************************************************
Private Function FindTable(TableName As String) As ListObject
    Dim Book As Workbook: Set Book = FlashBook()
    If Book Is Nothing Then Exit Function
    Dim ws As Worksheet
    On Error Resume Next
    For Each ws In Book.Worksheets
        Set FindTable = ws.ListObjects(TableName)
        If Not FindTable Is Nothing Then Exit For
    Next
    On Error GoTo 0
    If FindTable Is Nothing Then Debug.Print "[Flash] 表 " & TableName & " がありません(" & ConnectBookName & " は、データの枠を用意したブックを使ってください)"
End Function

'***************************************************************************************************
'* 機能　　：シート Setting の「SWFのURL」のセルを返します。無ければ Nothing
'***************************************************************************************************
Private Function SwfUrlCell() As Range
    Dim Book As Workbook: Set Book = FlashBook()
    If Book Is Nothing Then Exit Function
    On Error Resume Next
    Set SwfUrlCell = Book.Worksheets(SettingSheet).Range(SwfUrlName)
    On Error GoTo 0
    If SwfUrlCell Is Nothing Then Debug.Print "[Flash] シート " & SettingSheet & " に「" & SwfUrlName & "」のセルがありません"
End Function



'***************************************************************************************************
'                              ■■■ キャンバスを作る処理 ■■■
'***************************************************************************************************
'* 機能　　：各表の行数に合わせてデータ連携を組み、キャンバス「Flash」を作ります(あれば置き換えます)
'---------------------------------------------------------------------------------------------------
'* 返り値　：作れたら True
'---------------------------------------------------------------------------------------------------
'* 詳細説明：・表ごとに KeyChars 文字ごと(CellChars 文字のセルなら 125 行ごと)の行範囲に分けて、
'              キー runtime1…、swf1…、add1…、save1… にそれぞれつなぎます。「SWFのURL」はキー swfurl につなぎます
'              html には、そのキーの一覧を差し込みます。追加データは、Name ごとに、その行があるキーの一覧(目次)を差し込みます
'              (html は追加データを起動時には読まず、SWF が読もうとしたときに、目次のキーだけを読みます)
'            ・Office.js はアクティブなブックに対して動くので、ConnectBookName のブックを前面に出してから作ります
'            ・StopHealthCheck が True なら、作った後に Excel の生存確認を止めます(TurnOffHealthCheck)
'* 注意事項：コードエディターを開いておいてください(ConnectBookName のブックで)
'***************************************************************************************************
Function BuildFlashCanvas() As Boolean
    '1. 表とセルを確かめる
    Dim Runtime As ListObject: Set Runtime = FindTable(RuntimeTable)
    Dim Swf As ListObject: Set Swf = FindTable(SwfTable)
    Dim Extra As ListObject: Set Extra = FindTable(AddTable)
    Dim UrlCell As Range: Set UrlCell = SwfUrlCell()
    If Runtime Is Nothing Or Swf Is Nothing Or Extra Is Nothing Or UrlCell Is Nothing Then Exit Function
    Dim n As Variant
    For Each n In Array("ruffle.js", "ruffle.wasm")
        If Not HasRows(RuntimeTable, CStr(n)) Then Debug.Print "[Flash] 表 " & RuntimeTable & " に " & n & " がありません。先に Ruffle を置いてください": Exit Function
    Next
    If Not HasRows(SwfTable) Then Debug.Print "[Flash] 表 " & SwfTable & " に SWF がありません。先に SWF を置いてください": Exit Function
    Dim Saves As ListObject: Set Saves = FindTable(SaveTable)   '無くても動く(セーブを表に残せないだけ)
    If Saves Is Nothing Then Debug.Print "[Flash] セーブデータは表に読み書きしません(キャンバスの右の欄には出ます)"

    '2. 行範囲ごとのデータ連携と、キーの一覧(html に差し込む JSON)を作る
    Dim List As Collection: Set List = New Collection
    Dim SaveKeys As String: SaveKeys = "[]"
    If Not Saves Is Nothing Then SaveKeys = AddSaveBindings(List, Saves, SaveKeyPrefix)   '行が増えても作り直さずに済むよう、空の行も先に連携する
    Dim Parts As String
    Parts = "{""runtime"": " & AddTableBindings(List, Runtime, RuntimeKeyPrefix) & _
            ", ""swf"": " & AddTableBindings(List, Swf, SwfKeyPrefix) & _
            ", ""add"": " & AddFileIndex(Extra, AddTableBindings(List, Extra, AddKeyPrefix)) & _
            ", ""save"": " & SaveKeys & _
            ", ""saveChunk"": " & CellChars & _
            ", ""saveFlushSec"": " & SaveFlushSec & _
            ", ""url"": """ & SwfUrlKey & """}"
    AddBinding List, SwfUrlKey, UrlCell
    Dim Bindings() As Dictionary: ReDim Bindings(List.Count - 1)
    Dim i As Long
    For i = 1 To List.Count
        Set Bindings(i - 1) = List(i)
    Next
    Dim Html As String: Html = Replace(Html_Flash(), "__FLASH_PARTS__", Parts)

    '3. ブックを前面に出して、コードエディターへ接続
    Runtime.Parent.Parent.activate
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
    FlashSheet.activate
    If StopHealthCheck Then TurnOffHealthCheck CodeEditor.ThisCDPBrowser
    CodeEditor.ThisCDPBrowser.DisconnectCDP

    Debug.Print "[Flash] キャンバス「" & FlashCanvasName & "」を作りました(データ連携 " & List.Count & " 個: " & Parts & ")"
    BuildFlashCanvas = True
    Exit Function

Failed:
    Debug.Print "[Flash] キャンバスを作れませんでした: " & Err.Description
    CodeEditor.ThisCDPBrowser.DisconnectCDP
End Function

'***************************************************************************************************
'* 機能　　：Excel がキャンバスに送る生存確認を止めます(キャンバスが数秒止まっても、閉じられないようにします)
'---------------------------------------------------------------------------------------------------
'* 返り値　：止めた(止め済みだった)なら True
'* 引数　　：Browser        Excel のページがあるブラウザーにつないだ CDPBrowser
'            SearchTypeID   excel.html の種類。Desktop 版はページ(kPage)、Web 版は iframe(kFrame)
'---------------------------------------------------------------------------------------------------
'* 詳細説明：・Excel は、キャンバスを表示しているページ(excel.html)から 5 秒ごとに生存確認(HEALTH_CHECK_PING)を送り、
'              3 秒以内に返事がないとキャンバスを閉じます。生存確認は、キャンバスを作るたびに setInterval で仕掛けます
'            ・そのページの setInterval / setTimeout を差し替えて、生存確認を仕掛ける setInterval(5 秒)と、
'              キャンバスを閉じる setTimeout(3 秒)だけを捨てます。どちらも、関数の中身の文字列と秒数で見分けます。
'              setTimeout も捨てるので、差し替える前から動いている生存確認でも、キャンバスは閉じられません
'            ・差し替えは、CDP を切ってもページに残ります。シートを切り替えても残ります
'* 注意事項：・ブックを閉じるとページも閉じるので、開き直したら「Flashゲーム起動」(Web 版は「Flash生存確認を止める_Web版」)を
'              もう一度実行してください
'            ・そのページのキャンバスすべてで、生存確認が無くなります。本当に固まったキャンバスも閉じられないので、
'              そのときはブックを開き直してください
'            ・Excel の中のコード(関数の中身)で見分けるので、Office の更新で効かなくなることがあります。
'              そのときは、今までどおり生存確認が付くだけです
'***************************************************************************************************
Private Function TurnOffHealthCheck(Browser As CDPBrowser, Optional SearchTypeID As DevToolsAgentHost_KType = kPage) As Boolean
    On Error GoTo Failed

    '1. キャンバスを表示しているページを探す(キャンバスを表示した直後は、まだ無いことがあるので待つ)
    Dim Host As CDPContext: Set Host = Browser.getTab(Url:="/excel.html", SearchTypeID:=SearchTypeID, doRetrySecond:=10)
    If Host Is Nothing Then Debug.Print "[Flash] キャンバスのページが見つからないので、生存確認は止めていません": Exit Function

    '2. setInterval / setTimeout を差し替える(差し替え済みなら何もしない)
    Dim Js As String
    Js = "(function () {" & _
         "  if (window.__flashNoHealthCheck) { return 'already'; }" & _
         "  function hit(fn, ms, wantMs, word) {" & _
         "    try { return typeof fn === 'function' && ms === wantMs && Function.prototype.toString.call(fn).indexOf(word) >= 0; } catch (e) { return false; }" & _
         "  }" & _
         "  var si = window.setInterval, st = window.setTimeout;" & _
         "  window.setInterval = function (fn, ms) { return hit(fn, ms, 5000, 'HEALTH_CHECK_PING') ? 0 : si.apply(this, arguments); };" & _
         "  window.setTimeout = function (fn, ms) { return hit(fn, ms, 3000, 'Iframe health check failed') ? 0 : st.apply(this, arguments); };" & _
         "  window.__flashNoHealthCheck = true;" & _
         "  return 'stopped';" & _
         "})()"
    Dim Result As Variant: Result = Host.jsEval(Js, returnByValue:=True)
    Debug.Print "[Flash] Excel の生存確認を止めました(" & Result & ")"
    TurnOffHealthCheck = (Result = "stopped" Or Result = "already")
    Exit Function

Failed:
    Debug.Print "[Flash] 生存確認を止められませんでした: " & Err.Description
End Function

'***************************************************************************************************
'* 機能　　：表の行を KeyChars 文字ごとの行範囲に分けて、データ連携を List に足します
'---------------------------------------------------------------------------------------------------
'* 返り値　：足したキーの一覧(JSON の配列。例: ["swf1", "swf2"])
'* 引数　　：List           データ連携を足す Collection(各要素は Dictionary。キーは "name" と "address")
'            Table          分ける表
'            Prefix         キーの頭(runtime / swf / add / save)
'***************************************************************************************************
Private Function AddTableBindings(List As Collection, Table As ListObject, Prefix As String) As String
    Dim Body As Range: Set Body = Table.DataBodyRange
    If Body Is Nothing Then AddTableBindings = "[]": Exit Function   '行が無い表(AddData を全部消したときなど)はキー無し
    Dim KeyRows As Long: KeyRows = KeyChars \ CellChars
    Dim KeyCount As Long: KeyCount = (Body.Rows.Count + KeyRows - 1) \ KeyRows
    Dim Keys() As String: ReDim Keys(KeyCount - 1)
    Dim k As Long, PartRows As Long
    For k = 0 To KeyCount - 1
        PartRows = Body.Rows.Count - k * KeyRows
        If PartRows > KeyRows Then PartRows = KeyRows
        AddBinding List, Prefix & (k + 1), Body.Rows(k * KeyRows + 1).Resize(PartRows)
        Keys(k) = """" & Prefix & (k + 1) & """"
    Next
    AddTableBindings = "[" & Join(Keys, ", ") & "]"
End Function

'***************************************************************************************************
'* 機能　　：表 SaveData のデータ連携を List に足します。行が無くても、空の行まで先に連携します
'---------------------------------------------------------------------------------------------------
'* 返り値　：足したキーの一覧(JSON の配列。例: ["save1"])。キーは必ず1つ以上
'* 引数　　：List           データ連携を足す Collection(各要素は Dictionary。キーは "name" と "address")
'            Table          表 SaveData
'            Prefix         キーの頭(save)
'---------------------------------------------------------------------------------------------------
'* 詳細説明：・データ連携の範囲は、キャンバスを作るときに決まります。表の行だけを連携すると、
'              あとで表にセーブを貼って行が増えても、増えた行はキャンバスから読めません(作り直しが要る)
'            ・そこで、見出しの下から、1キーで運べる行数(KeyChars \ CellChars = 125 行)の単位で、
'              今の行数より多く(少なくとも1キー分)連携します。空の行は、キャンバスが読むときに飛ばします
'            ・連携した範囲の最後の行まで埋まっているときは、キャンバスが「作り直してください」と出します
'* 注意事項：・連携の範囲は表の下の空いたセルにも広がります。表 SaveData の下には、ほかのものを置かないでください
'***************************************************************************************************
Private Function AddSaveBindings(List As Collection, Table As ListObject, Prefix As String) As String
    Dim KeyRows As Long: KeyRows = KeyChars \ CellChars
    Dim KeyCount As Long: KeyCount = Table.ListRows.Count \ KeyRows + 1   '今の行数より多く(少なくとも1キー分の空きを残す)
    Dim Keys() As String: ReDim Keys(KeyCount - 1)
    Dim k As Long
    For k = 0 To KeyCount - 1
        AddBinding List, Prefix & (k + 1), Table.HeaderRowRange.Offset(1 + k * KeyRows).Resize(KeyRows)
        Keys(k) = """" & Prefix & (k + 1) & """"
    Next
    AddSaveBindings = "[" & Join(Keys, ", ") & "]"
End Function

'***************************************************************************************************
'* 機能　　：表 AddData の目次を作ります。Name ごとに、その行があるデータ連携のキーの一覧です
'---------------------------------------------------------------------------------------------------
'* 返り値　：JSON のオブジェクト(例: {"sub/a.swf": ["add1", "add2"], "data.xml": ["add2"]})。行が無ければ {}
'* 引数　　：Table          表 AddData
'            KeysJson       AddTableBindings が返したキーの一覧(キーを足し終えてから目次を作るために受け取るだけで、中は見ません)
'---------------------------------------------------------------------------------------------------
'* 詳細説明：キーの分け方(KeyChars \ CellChars 行ごと)は、AddTableBindings と同じです
'***************************************************************************************************
Private Function AddFileIndex(Table As ListObject, KeysJson As String) As String
    AddFileIndex = "{}"
    If Table.DataBodyRange Is Nothing Then Exit Function

    '1. Name の列を読む(1行だけのときは配列にならないので、配列に直す)
    Dim Values As Variant: Values = Table.ListColumns(1).DataBodyRange.Value
    If Not IsArray(Values) Then
        Dim One(1 To 1, 1 To 1) As Variant: One(1, 1) = Values
        Values = One
    End If

    '2. Name ごとに、キーを並べる(同じ Name の行は続いているので、最後のキーと違うときだけ足す)
    Dim KeyRows As Long: KeyRows = KeyChars \ CellChars
    Dim Index As Dictionary: Set Index = New Dictionary
    Dim i As Long, Name As String, Key As String
    For i = 1 To UBound(Values, 1)
        Name = Trim$(CStr(Values(i, 1)))
        If Len(Name) > 0 Then
            Key = """" & AddKeyPrefix & ((i - 1) \ KeyRows + 1) & """"
            If Not Index.Exists(Name) Then
                Index.Add Name, Key
            ElseIf Right$(Index(Name), Len(Key)) <> Key Then
                Index(Name) = Index(Name) & ", " & Key
            End If
        End If
    Next
    If Index.Count = 0 Then Exit Function

    '3. JSON にする
    Dim Items() As String: ReDim Items(Index.Count - 1)
    Dim n As Variant
    i = 0
    For Each n In Index.Keys
        Items(i) = JsonText(CStr(n)) & ": [" & Index(n) & "]"
        i = i + 1
    Next
    AddFileIndex = "{" & Join(Items, ", ") & "}"
End Function

'***************************************************************************************************
'* 機能　　：文字列を JSON の文字列(前後の「"」つき)にします
'* 注意事項：「<」は < にします(Name に「</script>」が入っていても、html の script が終わらないように)
'***************************************************************************************************
Private Function JsonText(Text As String) As String
    Dim t As String: t = Replace(Text, "\", "\\")
    t = Replace(t, """", "\""")
    t = Replace(t, vbCr, "\r")
    t = Replace(t, vbLf, "\n")
    t = Replace(t, vbTab, "\t")
    t = Replace(t, "<", "<")
    JsonText = """" & t & """"
End Function


'***************************************************************************************************
'* 機能　　：データ連携1つ(キー Name と、Target の「シート名!アドレス」)を List に足します
'***************************************************************************************************
Private Sub AddBinding(List As Collection, Name As String, Target As Range)
    Dim Binding As Dictionary: Set Binding = New Dictionary
    Binding.Add "name", Name
    Binding.Add "address", Target.Worksheet.Name & "!" & Target.Address(False, False)
    List.Add Binding
End Sub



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
'* 注意事項：・相対パスの区切りは「/」にします(URL と同じ)。desktop.ini と Thumbs.db は集めません
'            ・フォルダーごとに、ステータスバーに進み具合を出して、DoEvents で Excel に操作を返します
'***************************************************************************************************
Private Sub CollectFiles(Folder As Object, Base As String, Found As Collection)
    Progress "ファイルを集めています… " & Found.Count & " 個"
    Dim File As Object, SubFolder As Object
    For Each File In Folder.files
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
'* 機能　　：ステータスバーに進み具合を出して、DoEvents で Excel に操作を返します
'---------------------------------------------------------------------------------------------------
'* 注意事項：ループの中で毎回呼ぶと遅くなるので、YieldFiles / YieldRows ごとに呼びます。
'            終わったら、呼んだ側で Application.StatusBar = False に戻してください
'***************************************************************************************************
Private Sub Progress(Text As String)
    Application.StatusBar = "[Flash] " & Text
    DoEvents
End Sub



'***************************************************************************************************
'                                   ■■■ html素材 ■■■
'***************************************************************************************************
'* 機能　　：Flash(Ruffle)を動かすキャンバスです
'---------------------------------------------------------------------------------------------------
'* データ連携：runtime1…  表 FlashPlayerRuntime の行範囲(Name は ruffle.js / ruffle.wasm)
'              swf1…      表 SWFData の行範囲(Name は SWF のファイル名)
'              add1…      表 AddData の行範囲(Name は SWF から見た相対パスか URL)。起動時には読まず、SWF が読もうとしたときに読む
'              save1…     表 SaveData の行範囲(Name は localStorage のキー、Data は .sol の Base64)。Ruffle を動かす前に localStorage に入れる
'                         表の行が無くても、空の行まで 125 行単位で先に連携する(あとで表に貼っても作り直さずに済むように)。
'                         連携した最後の行まで埋まっていたら、作り直しを案内する
'              swfurl     シート Setting の「SWFのURL」
'              キーの一覧は __FLASH_PARTS__ に差し込みます。add は目次(追加データの Name ごとに、その行があるキーの一覧)です
'              saveChunk は、右の欄でセーブを分ける文字数(表の1セルの文字数 CellChars)です
'              saveFlushSec は、Ruffle にセーブを自動で書き出させる間隔(秒。定数 SaveFlushSec)です。0 なら自動では書き出しません
'              (例: {"runtime": ["runtime1"], "swf": ["swf1"], "add": {"sub/a.swf": ["add1", "add2"]}, "save": ["save1"], "saveChunk": 32000, "saveFlushSec": 5, "url": "swfurl"})
'* 詳細説明：1. Ruffle 本体・SWF・URL のキーを読み、表ごとに、同じ Name の行をつなげる。追加データは目次だけ覚える
'               (追加データの多いゲームで全部を先に読むと、数 GB になってキャンバスが落ちるため。読むのは使う分だけ)
'            2. fetch を差し替えて、wasm・SWF・追加データはセルのバイト列を返す。表に無いファイルは、置く名前を画面の下に出す
'               (失敗するとすぐ読み直す SWF でキャンバスが落ちないよう、表に無いファイルに失敗を返すのは1回だけ)
'               テキストの追加データ(XML など)が UTF-8 でなければ、Shift_JIS とみなして UTF-8 に直して返す
'            3. ruffle.js を eval して、プレイヤーを置き、「SWFのURL」の場所として SWF を読み込む
'               端末のフォントで描く文字(デバイスフォント)は、ブラウザーのフォントで描かせる(Ruffle 内蔵のフォントには日本語が無いため)
'               SWF が指定したフォントが PC に無いときは、既定のフォント(MS ゴシック)で描く。
'               キャンバスの下の「文字」ボタンで、既定のフォントと、文字の大きさを変えられる(PC に SWF ごとに保存)
'            4. 表 SaveData のセーブを、Ruffle を動かす前に localStorage に入れる(localStorage が使えなければ、メモリーで代わりをする)
'               Ruffle は localStorage[キー] の形で読み書きするが、Excel のキャンバスの localStorage は Excel が用意した代わりのもので、
'               中身を getItem / setItem でしか扱えない。そこで localStorage を、getItem / setItem につなぐ Proxy に差し替える
'               右の欄に、localStorage のセーブを表 SaveData と同じ形(Name / Data。Data は saveChunk 文字ごとの行)で出す。
'               1 秒ごとに見比べて、変わったら出し直す
'               Ruffle は、ページを離れるとき(pagehide)にセーブを書き出す。ruffle.js を動かす前に window.addEventListener を包んで、
'               Ruffle の pagehide の受け手を覚えておき、saveFlushSec 秒ごと(0 なら呼ばない)と「今のセーブを書き出す」で呼ぶ(ゲームはそのまま続く)。
'               window に pagehide を送らないのは、Excel がキャンバスに入れたコードにも届いてしまうため。
'               受け手が見つからない Ruffle では、前のとおりプレイヤーを作り直して書き出させる(ゲームは最初からになるので、2 回押したときだけ)
'               「表をコピー」は、タブ区切りでクリップボードに入れる(入れられなければ、表を選択して Ctrl+C を案内する)
'               Excel のキャンバスは、クリップボードへの書き込みが許されていない iframe(sandbox="allow-scripts")の中にあり、
'               ボタンからは書き込めない。人が押した Ctrl+C は使えるので、欄の表にかかる選択で Ctrl+C を押したときは、
'               コピーの中身を書式なしのタブ区切り(欄の表全部)に差し替える(欄の黒い背景やフォントを、セルに持ち込まないため)
'               欄はふだん隠し、下のバーの「セーブ」ボタンで出し入れする。「ゲームで更新」のセーブがあり、まだコピーしていない
'               (コピーしたあとに、また変わった)ときは、「セーブ」ボタンを光らせて、表へのコピーが要ることを知らせる。
'               コピーしたとみなすのは、「表をコピー」でクリップボードに入れられたときと、欄の表で Ctrl+C を押したとき
'               欄の「出どころ」は、表から入れたまま(表) / ゲームが書いたが中身は表と同じ(表と同じ) / ゲームが書いて中身が変わった(ゲームで更新)。
'               ゲームが書いたかは、Ruffle が Proxy を通して書いたキーで見分ける(表のセーブは、キャンバスが setItem で直接入れるので Proxy を通らない)。
'               Ruffle は、開いたセーブを中身が同じでも書き直すので、表から入れた中身とも見比べる。コピーするのは Name / Data の 2 列だけ
'* 注意事項：・音は、プレイヤーをクリックしてミュートを解除すると鳴ります
'            ・iframe は中身の高さに合わせて伸びるので、表示域は流れの中で高さを持たせています
'***************************************************************************************************
Private Function Html_Flash() As String
    InitHtmlList(vbLf) = 516    '行数 - 1(JSList の上限)

    SetHtml = "<!DOCTYPE html>"
    SetHtml = "<html lang=""ja"">"
    SetHtml = "<head>"
    SetHtml = "<meta charset=""utf-8"">"
    SetHtml = "<title>Flash on Excel</title>"
    SetHtml = "<style>"
    SetHtml = "/* キャンバスの iframe は中身の高さに合わせて伸びるので、絶対配置にせず流れの中で高さを持たせる */"
    SetHtml = "html, body { margin: 0; background: #111; color: #ddd; font: 13px/1.5 ""Segoe UI"", ""Meiryo"", sans-serif; }"
    SetHtml = "/* 左にゲーム(画面・下のバー・文字の設定欄)、右にセーブデータの欄 */"
    SetHtml = "#wrap { display: flex; justify-content: center; align-items: flex-start; gap: 8px; }"
    SetHtml = "#main { flex: 0 1 960px; min-width: 0; }"
    SetHtml = "#stage { width: 100%; aspect-ratio: 4 / 3; background: #000; }"
    SetHtml = "#stage ruffle-player { display: block; width: 100%; height: 100%; }"
    SetHtml = "/* 下のバーは2行。1行目が状態(足りないファイルの案内など)、2行目が直近の動き。右端に「文字」の設定ボタン */"
    SetHtml = "#bar { box-sizing: border-box; padding: 3px 10px; background: #1c1c1c; border-top: 1px solid #333; display: flex; align-items: center; gap: 10px; }"
    SetHtml = "#msg { flex: 1; min-width: 0; }"
    SetHtml = "#msg span { display: block; height: 19px; line-height: 19px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }"
    SetHtml = "button, input { font: inherit; color: #ddd; background: #2a2a2a; border: 1px solid #555; border-radius: 3px; }"
    SetHtml = "button { padding: 2px 10px; cursor: pointer; }"
    SetHtml = "button:hover { background: #3a3a3a; }"
    SetHtml = "/* 文字の設定欄(ふだんは隠す) */"
    SetHtml = "#cfg { box-sizing: border-box; padding: 8px 10px; background: #181818; border-top: 1px solid #333; display: flex; flex-wrap: wrap; align-items: center; gap: 8px 16px; }"
    SetHtml = "#cfg[hidden] { display: none; }"
    SetHtml = "#cfg label { display: flex; align-items: center; gap: 6px; }"
    SetHtml = "#cfgFont { width: 220px; padding: 2px 6px; }"
    SetHtml = "#cfgScale { width: 140px; }"
    SetHtml = "#cfgNote { color: #888; width: 100%; }"
    SetHtml = "#st { color: #9cdcfe; }"
    SetHtml = "#log { color: #888; }"
    SetHtml = "/* セーブデータの欄。表は、表 SaveData にそのまま貼れる形(Name / Data) */"
    SetHtml = "#save { flex: 0 0 340px; box-sizing: border-box; padding: 8px; background: #181818; border: 1px solid #333; display: flex; flex-direction: column; gap: 6px; }"
    SetHtml = "#save[hidden] { display: none; }"
    SetHtml = "/* 下のバーの「セーブ」ボタン。欄を出しているときは押した見た目、コピーが要るセーブがあるときは緑に光る */"
    SetHtml = "#saveBtn.on { background: #3a3a3a; border-color: #888; }"
    SetHtml = "#saveBtn.glow { color: #98c379; border-color: #98c379; animation: saveGlow 1.2s ease-in-out infinite; }"
    SetHtml = "@keyframes saveGlow { 50% { background: #2d4a22; box-shadow: 0 0 8px #98c379; } }"
    SetHtml = "#save h2 { margin: 0; font-size: 13px; font-weight: 600; color: #9cdcfe; }"
    SetHtml = "#saveBtns { display: flex; flex-wrap: wrap; gap: 6px; }"
    SetHtml = "#saveInfo { color: #888; font-size: 12px; }"
    SetHtml = "#saveWarn { color: #e5c07b; font-size: 12px; }"
    SetHtml = "#saveWarn:empty { display: none; }"
    SetHtml = "#saveTable { width: 100%; border-collapse: collapse; table-layout: fixed; font: 11px/1.4 Consolas, ""MS Gothic"", monospace; }"
    SetHtml = "#saveTable th, #saveTable td { border: 1px solid #333; padding: 2px 4px; text-align: left; vertical-align: top; word-break: break-all; }"
    SetHtml = "#saveTable th { background: #222; color: #aaa; font-weight: normal; }"
    SetHtml = "#saveTable th:first-child { width: 32%; }"
    SetHtml = "#saveTable th:nth-child(3) { width: 7.5em; }   /* 「ゲームで更新」(太字の 6 文字)が収まる幅 */"
    SetHtml = "/* 出どころ。表から入れたままは灰色、表と同じはふつう、ゲームで更新は緑 */"
    SetHtml = "#saveTable td.from { white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }"
    SetHtml = "#saveTable td.from-table { color: #888; }"
    SetHtml = "#saveTable td.from-game { color: #98c379; font-weight: 600; }"
    SetHtml = "#saveTable td div { max-height: 5.6em; overflow: auto; }"
    SetHtml = "#saveTable td { transition: background 2s; }"
    SetHtml = "#saveTable tr.new td { background: #2d4a22; transition: none; }"
    SetHtml = "</style>"
    SetHtml = "</head>"
    SetHtml = "<body>"
    SetHtml = "<div id=""wrap""><div id=""main"">"
    SetHtml = "<div id=""stage""></div>"
    SetHtml = "<div id=""bar""><div id=""msg""><span id=""st"">シートからデータを読み込み中…</span><span id=""log""></span></div><button id=""saveBtn"" title=""セーブデータ(localStorage)の欄を出し入れします"">セーブ</button><button id=""cfgBtn"" title=""端末のフォントで描く文字のフォントと大きさ"">文字</button></div>"
    SetHtml = "<div id=""cfg"" hidden>"
    SetHtml = "  <label>フォント <input id=""cfgFont"" list=""cfgFonts"" spellcheck=""false""></label>"
    SetHtml = "  <datalist id=""cfgFonts""><option value=""MS Gothic""><option value=""MS PGothic""><option value=""MS Mincho""><option value=""BIZ UDGothic""><option value=""Meiryo""><option value=""Yu Gothic""></datalist>"
    SetHtml = "  <label>大きさ <input id=""cfgScale"" type=""range"" min=""50"" max=""150"" step=""5""> <span id=""cfgScaleText""></span></label>"
    SetHtml = "  <button id=""cfgApply"">適用</button><button id=""cfgReset"">既定に戻す</button>"
    SetHtml = "  <span id=""cfgNote"">SWF の文字のうち、端末のフォントで描くもの(多くはメッセージ欄など)のフォントと大きさです。フォントは、SWF が指定したフォントが PC に無いときに使います。適用すると、ゲームは最初からになります。設定はこの PC に、SWF ごとに保存します。</span>"
    SetHtml = "</div>"
    SetHtml = "</div>"
    SetHtml = "<div id=""save"" hidden>"
    SetHtml = "  <h2>セーブデータ(localStorage)</h2>"
    SetHtml = "  <div id=""saveBtns""><button id=""saveFlush"" title=""Ruffle に今のセーブを localStorage へ書き出させます。ゲームはそのまま続きます"">今のセーブを書き出す</button><button id=""saveCopy"" title=""下の表を、表 SaveData に貼れる形(タブ区切り)でコピーします"">表をコピー</button></div>"
    SetHtml = "  <div id=""saveWarn""></div>"
    SetHtml = "  <div id=""saveInfo"">読み込み中…</div>"
    SetHtml = "  <table id=""saveTable""><thead><tr><th>Name</th><th>Data</th><th title=""表から入れたまま / ゲームが書いたが中身は表と同じ / ゲームが書いて中身が変わった"">出どころ</th></tr></thead><tbody id=""saveBody""></tbody></table>"
    SetHtml = "</div>"
    SetHtml = "</div>"
    SetHtml = "<script>"
    SetHtml = "try { location.hash = 'dash=flash'; } catch (e) { }"
    SetHtml = "(async function () {"
    SetHtml = "  // データ連携のキー(表ごとの行範囲と、SWF の URL のセル)。VBA が差し込む"
    SetHtml = "  //   add は目次。追加データの Name ごとに、その行があるキーの一覧(中身は使うときに読む)"
    SetHtml = "  var PARTS = __FLASH_PARTS__;"
    SetHtml = "  var st = document.getElementById('st'), logEl = document.getElementById('log'), logs = [];"
    SetHtml = "  window.__flashLog = logs;"
    SetHtml = "  function log(s) { logs.push(s); if (logs.length > 200) { logs.shift(); } logEl.textContent = s; logEl.title = s; }"
    SetHtml = "  function status(s) { st.textContent = s; st.title = s; }"
    SetHtml = "  function b64(s) {"
    SetHtml = "    if (Uint8Array.fromBase64) { return Uint8Array.fromBase64(s); }"
    SetHtml = "    var bin = atob(s), u = new Uint8Array(bin.length);"
    SetHtml = "    for (var i = 0; i < bin.length; i++) { u[i] = bin.charCodeAt(i); }"
    SetHtml = "    return u;"
    SetHtml = "  }"
    SetHtml = "  function cell(v) { return v == null ? '' : String(v); }"
    SetHtml = "  // データ連携を1つ読み、行の配列で返す。同時に読むのは4つまで(追加データをまとめて読むときに詰まらせないため)"
    SetHtml = "  var readQueue = [], reading = 0;"
    SetHtml = "  function readKey(k) { return new Promise(function (resolve, reject) { readQueue.push([k, resolve, reject]); pump(); }); }"
    SetHtml = "  function pump() { while (reading < 4 && readQueue.length) { runRead(readQueue.shift()); } }"
    SetHtml = "  function runRead(q) {"
    SetHtml = "    reading++;"
    SetHtml = "    Promise.resolve().then(function () { return window.getDataBindingValue(q[0]); }).then(function (v) {"
    SetHtml = "      if (typeof v !== 'string') { throw new Error('データ連携 ' + q[0] + ' を読めませんでした'); }"
    SetHtml = "      var rows; try { rows = JSON.parse(v); } catch (e) { rows = v; }"
    SetHtml = "      q[1](rows);"
    SetHtml = "    }).catch(q[2]).then(function () { reading--; pump(); });"
    SetHtml = "  }"
    SetHtml = "  try {"
    SetHtml = "    var t0 = performance.now();"
    SetHtml = "    // 1. Ruffle 本体・SWF・URL のキーを読み、表ごとに、同じ Name の行をつなげる(1キーで運べるのは、Web 版で約 5MiB まで)"
    SetHtml = "    var jobs = [];"
    SetHtml = "    ['runtime', 'swf', 'save'].forEach(function (g) { (PARTS[g] || []).forEach(function (k) { jobs.push([g, k]); }); });"
    SetHtml = "    jobs.push(['url', PARTS.url]);"
    SetHtml = "    var lib = { runtime: {}, swf: {}, save: {} }, swfName = '', urlText = '';"
    SetHtml = "    var saveFull = false, saveRowsRead = 0;   // セーブの連携の最後の行まで埋まっているか(表の行がもっとあるかもしれない)"
    SetHtml = "    (await Promise.all(jobs.map(function (j) { return readKey(j[1]); }))).forEach(function (rows, i) {"
    SetHtml = "      var g = jobs[i][0];"
    SetHtml = "      if (g === 'url') { while (Array.isArray(rows)) { rows = rows[0]; } urlText = cell(rows).trim(); return; }"
    SetHtml = "      if (g === 'save') {"
    SetHtml = "        saveRowsRead += rows.length;"
    SetHtml = "        if (jobs[i][1] === PARTS.save[PARTS.save.length - 1] && rows.length && cell(rows[rows.length - 1][0]).trim()) { saveFull = true; }"
    SetHtml = "      }"
    SetHtml = "      rows.forEach(function (r) {"
    SetHtml = "        var n = cell(r[0]).trim();"
    SetHtml = "        if (!n) { return; }"
    SetHtml = "        if (g === 'swf') { if (!swfName) { swfName = n; } if (n !== swfName) { return; } }   // 起点の SWF は1つ(最初の Name)だけ"
    SetHtml = "        lib[g][n] = (lib[g][n] || '') + cell(r[1]);"
    SetHtml = "      });"
    SetHtml = "    });"
    SetHtml = "    ['ruffle.js', 'ruffle.wasm'].forEach(function (n) { if (!lib.runtime[n]) { throw new Error('表 FlashPlayerRuntime に ' + n + ' がありません'); } });"
    SetHtml = "    if (!swfName) { throw new Error('表 SWFData に SWF がありません'); }"
    SetHtml = "    var wasm = b64(lib.runtime['ruffle.wasm']);"
    SetHtml = "    var swf = b64(lib.swf[swfName]);"
    SetHtml = "    var ruffleJs = lib.runtime['ruffle.js'];"
    SetHtml = "    var saves = lib.save;   // セーブデータ(Name は localStorage のキー)"
    SetHtml = "    lib = null;   // Base64 の文字列はもう使わないので手放す"
    SetHtml = "    // SWF の場所(_url)。Setting の「SWFのURL」が空なら、SWFData の Name(ファイル名。このキャンバスの場所からの相対)"
    SetHtml = "    var swfUrl = new URL(urlText || swfName, location.href).href;"
    SetHtml = "    // 追加データ(SWF が後から読み込む SWF・XML・画像など)。Name は swfUrl から見た相対パスか URL(前の版の「file:」が付いていても外す)"
    SetHtml = "    // ここでは目次(Name と、その行があるキー)だけを覚え、中身は SWF が読もうとしたときに、そのキーだけ読む。"
    SetHtml = "    // 全部を先に読むと、追加データの多いゲームでは数 GB になり、キャンバスが落ちるため(本物のサイトと同じく、使う分だけ読む)"
    SetHtml = "    var files = {}, fileCount = 0;"
    SetHtml = "    Object.keys(PARTS.add).forEach(function (n) {"
    SetHtml = "      files[new URL(n.replace(/^file:/i, '').trim(), swfUrl).href] = { row: n, keys: PARTS.add[n], loading: null, ms: 0 };"
    SetHtml = "      fileCount++;"
    SetHtml = "    });"
    SetHtml = "    function loadFile(f) {"
    SetHtml = "      if (f.loading) { return f.loading; }   // 読んでいる途中なら、それを待つ"
    SetHtml = "      var t1 = performance.now();"
    SetHtml = "      f.loading = Promise.all(f.keys.map(readKey)).then(function (parts) {"
    SetHtml = "        var s = [];"
    SetHtml = "        parts.forEach(function (rows) { rows.forEach(function (r) { if (cell(r[0]).trim() === f.row) { s.push(cell(r[1])); } }); });"
    SetHtml = "        f.loading = null;   // 読み終えたら手放す(Ruffle が自分で持つので、ここでは覚えない)"
    SetHtml = "        f.ms = Math.round(performance.now() - t1);"
    SetHtml = "        return b64(s.join(''));"
    SetHtml = "      }, function (e) { f.loading = null; throw e; });"
    SetHtml = "      return f.loading;"
    SetHtml = "    }"
    SetHtml = "    log('シート読込 ' + Math.round(performance.now() - t0) + 'ms / wasm ' + wasm.length + 'B / swf ' + swf.length + 'B / 追加データ ' + fileCount + ' ファイル(使うときに読む)');"
    SetHtml = ""
    SetHtml = "    // 追加データを探す。URL が完全に同じ → ?や#より前が同じ → ファイル名だけ同じ(大文字小文字は区別しない) の順"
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
    SetHtml = "        var f = files[found];"
    SetHtml = "        return loadFile(f).then(function (bytes) {"
    SetHtml = "          log('fetch ' + url + ' ← シート(追加データ ' + Math.round(bytes.length / 1024) + 'KB / ' + f.ms + 'ms)');"
    SetHtml = "          return reply(toUtf8(bytes, found), found, /\.swf$/i.test(bare(found)) ? 'application/x-shockwave-flash' : 'application/octet-stream');"
    SetHtml = "        });"
    SetHtml = "      }"
    SetHtml = "      // 追加データに無いファイル。キャンバスからは取りに行けないので、表 AddData に置く名前を知らせる"
    SetHtml = "      if (!/^https?:/i.test(url)) { return realFetch(input, init); }"
    SetHtml = "      var want = wantName(url);"
    SetHtml = "      var first = missing.indexOf(want) < 0;"
    SetHtml = "      if (first) { missing.push(want); }"
    SetHtml = "      status('追加データ(AddData)に無いファイルを読もうとしています: ' + missing.join(', '));"
    SetHtml = "      // 1回目は1秒待ってから失敗を返す。2回目からは返さずに待たせる"
    SetHtml = "      // (失敗するとすぐ読み直す SWF があり、失敗を返し続けると読み直しが増え続けてキャンバスが落ちるため)"
    SetHtml = "      if (!first) { return new Promise(function () { }); }"
    SetHtml = "      log('fetch (表に無いので読めません) ' + url);"
    SetHtml = "      return new Promise(function (resolve, reject) {"
    SetHtml = "        setTimeout(function () { reject(new TypeError('表に無いファイルです: ' + url)); }, 1000);"
    SetHtml = "      });"
    SetHtml = "    };"
    SetHtml = ""
    SetHtml = "    // セーブデータ。Ruffle は SharedObject(Flash のセーブ)を localStorage に置く(キーは「ホスト名/パス/名前」、値は .sol の Base64)"
    SetHtml = "    // Ruffle は getItem / setItem を使わず、localStorage[キー] の形で読み書きする。"
    SetHtml = "    // ところが Excel のキャンバスの localStorage は Excel が用意した代わりのもので、中身は getItem / setItem でしか読み書きできない"
    SetHtml = "    // (localStorage[キー] で書くと、ただのプロパティになり、getItem からは見えない)。"
    SetHtml = "    // そこで localStorage を、localStorage[キー] を getItem / setItem につなぐ Proxy に差し替える。"
    SetHtml = "    // localStorage が使えないときは、メモリーで代わりをする"
    SetHtml = "    var store = null, memOnly = false;"
    SetHtml = "    try { store = window.localStorage; store.setItem('flashOnExcel.probe', '1'); store.removeItem('flashOnExcel.probe'); } catch (e) { store = null; }"
    SetHtml = "    if (!store) {"
    SetHtml = "      var mem = {};"
    SetHtml = "      store = {"
    SetHtml = "        getItem: function (k) { k = String(k); return Object.prototype.hasOwnProperty.call(mem, k) ? mem[k] : null; },"
    SetHtml = "        setItem: function (k, v) { mem[String(k)] = String(v); },"
    SetHtml = "        removeItem: function (k) { delete mem[String(k)]; },"
    SetHtml = "        key: function (i) { return Object.keys(mem)[i] || null; },"
    SetHtml = "        clear: function () { mem = {}; },"
    SetHtml = "        get length() { return Object.keys(mem).length; }"
    SetHtml = "      };"
    SetHtml = "      memOnly = true;"
    SetHtml = "    }"
    SetHtml = "    function storeKeys() {"
    SetHtml = "      var a = [], i, k;"
    SetHtml = "      for (i = 0; i < store.length; i++) { k = store.key(i); if (k != null) { a.push(k); } }"
    SetHtml = "      return a;"
    SetHtml = "    }"
    SetHtml = "    function isItem(t, k) { return typeof k === 'string' && !(k in Object.getPrototypeOf(t)) && t.getItem(k) !== null; }"
    SetHtml = "    var written = {};   // Ruffle(ゲーム)が Proxy を通して書いたキー。表のセーブは setItem で直接入れるので、ここには入らない"
    SetHtml = "    var storeProxy = new Proxy(store, {"
    SetHtml = "      get: function (t, k) {"
    SetHtml = "        if (isItem(t, k)) { return t.getItem(k); }"
    SetHtml = "        var v = Reflect.get(t, k);"
    SetHtml = "        return typeof v === 'function' ? v.bind(t) : v;   // Excel の代わりのものは、自分自身から呼ばないと動かない"
    SetHtml = "      },"
    SetHtml = "      set: function (t, k, v) {"
    SetHtml = "        if (typeof k !== 'string' || k in Object.getPrototypeOf(t)) { return Reflect.set(t, k, v); }"
    SetHtml = "        try { t.setItem(k, v); written[k] = true; } catch (e) { log('localStorage に置けませんでした(' + k + '): ' + (e && e.message)); }"
    SetHtml = "        return true;"
    SetHtml = "      },"
    SetHtml = "      deleteProperty: function (t, k) { if (isItem(t, k)) { t.removeItem(k); return true; } return Reflect.deleteProperty(t, k); },"
    SetHtml = "      has: function (t, k) { return isItem(t, k) || Reflect.has(t, k); },"
    SetHtml = "      ownKeys: function () { return storeKeys(); },"
    SetHtml = "      getOwnPropertyDescriptor: function (t, k) {"
    SetHtml = "        if (isItem(t, k)) { return { value: t.getItem(k), writable: true, enumerable: true, configurable: true }; }"
    SetHtml = "        return undefined;"
    SetHtml = "      }"
    SetHtml = "    });"
    SetHtml = "    try { Object.defineProperty(window, 'localStorage', { configurable: true, enumerable: true, get: function () { return storeProxy; } }); }"
    SetHtml = "    catch (e) { log('localStorage を差し替えられませんでした。セーブは表と行き来できないことがあります'); }"
    SetHtml = "    // 表 SaveData のセーブを、Ruffle を動かす前に入れる(同じキーは表の中身で上書き。表に無いキーはそのまま)"
    SetHtml = "    var seeded = 0, fromTable = {};   // fromTable: 表から入れたキーと、そのときの中身(ゲームが書いた中身と見比べる)"
    SetHtml = "    Object.keys(saves).forEach(function (n) {"
    SetHtml = "      try { store.setItem(n, saves[n]); seeded++; fromTable[n] = saves[n]; } catch (e) { log('セーブデータを入れられませんでした: ' + n); }"
    SetHtml = "    });"
    SetHtml = "    saves = null;"
    SetHtml = "    if (seeded) { log('セーブデータ ' + seeded + ' 件を表から入れました'); }"
    SetHtml = "    // 3. デバイスフォントのフォントを差し替える。Ruffle は SWF が指定したフォント名をそのままブラウザーに渡す(指定が無ければ「""Noto Sans""」)。"
    SetHtml = "    //    PC に無いフォント名だと、ブラウザーが行の高さの大きい日本語フォントで代わりに描くので、行が文字欄に収まらず、下の行が隠れる。"
    SetHtml = "    //    そこで、指定のフォント → 名前の末尾の「_13pt_st」など(Flash のビットマップ文字の印)を外したフォント → 既定のフォント(MS ゴシック) の順に探させる。"
    SetHtml = "    //    倍率で大きさも変えられるようにする(下の「文字」欄で設定)"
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
    SetHtml = "    function familyFor(name) {   // Ruffle が渡したフォント名から、ブラウザーに探させるフォントの並びを作る"
    SetHtml = "      if (name === 'Noto Sans') { return fontFamily; }"
    SetHtml = "      var names = [name], base = name.replace(/_\d+pt_st$/i, '');"
    SetHtml = "      if (base && base !== name) { names.push(base); }"
    SetHtml = "      return names.map(function (n) { return JSON.stringify(n); }).join(', ') + ', ' + fontFamily;"
    SetHtml = "    }"
    SetHtml = "    [window.CanvasRenderingContext2D, window.OffscreenCanvasRenderingContext2D].forEach(function (C) {"
    SetHtml = "      if (!C) { return; }"
    SetHtml = "      var d = Object.getOwnPropertyDescriptor(C.prototype, 'font');"
    SetHtml = "      Object.defineProperty(C.prototype, 'font', {"
    SetHtml = "        configurable: true, get: d.get,"
    SetHtml = "        set: function (v) {"
    SetHtml = "          var m = /^((?:italic )?(?:bold )?)([\d.]+)px (""(?:[^""\\]|\\.)*"")$/.exec(v);   // Ruffle が渡す形は、[italic ][bold ]64px ""名前"" の文字列"
    SetHtml = "          d.set.call(this, m ? m[1] + (Number(m[2]) * font.scale / 100) + 'px ' + familyFor(JSON.parse(m[3])) : v);"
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
    SetHtml = "    // Ruffle は、ページを離れるとき(pagehide)にセーブを localStorage に書き出す(SWF が flush() を呼ばなくても)。"
    SetHtml = "    // その受け手を覚えておき、ゲームを続けたままセーブを書き出させるときに呼ぶ。"
    SetHtml = "    // window に pagehide を送らないのは、Excel がキャンバスに入れたコードにも届いてしまうため"
    SetHtml = "    var flushers = [], realAdd = window.addEventListener, realRemove = window.removeEventListener;"
    SetHtml = "    window.addEventListener = function (type, fn) {"
    SetHtml = "      if (type === 'pagehide' && fn && flushers.indexOf(fn) < 0) { flushers.push(fn); }"
    SetHtml = "      return realAdd.apply(this, arguments);"
    SetHtml = "    };"
    SetHtml = "    window.removeEventListener = function (type, fn) {"
    SetHtml = "      var i = type === 'pagehide' ? flushers.indexOf(fn) : -1;"
    SetHtml = "      if (i >= 0) { flushers.splice(i, 1); }"
    SetHtml = "      return realRemove.apply(this, arguments);"
    SetHtml = "    };"
    SetHtml = "    function flushSaves() {   // 書き出させたら true。受け手が無ければ false"
    SetHtml = "      if (!flushers.length) { return false; }"
    SetHtml = "      var ev;"
    SetHtml = "      try { ev = new PageTransitionEvent('pagehide', { persisted: true }); } catch (e) { ev = new Event('pagehide'); }   // persisted: ページは残る(閉じない)"
    SetHtml = "      flushers.slice().forEach(function (fn) {"
    SetHtml = "        try { if (typeof fn === 'function') { fn.call(window, ev); } else { fn.handleEvent(ev); } } catch (e) { log('セーブを書き出せませんでした: ' + (e && e.message)); }"
    SetHtml = "      });"
    SetHtml = "      return true;"
    SetHtml = "    }"
    SetHtml = "    (0, eval)(ruffleJs);"
    SetHtml = "    ruffleJs = null;"
    SetHtml = ""
    SetHtml = "    // 5. プレイヤーを置き、SWF の場所として swfUrl を渡して読み込む(中身は fetch の差し替えでシートの SWF が返る)"
    SetHtml = "    //    文字の設定を変えたときは、作り直す(Ruffle は一度描いた文字を覚えているため)"
    SetHtml = "    var stage = document.getElementById('stage'), player = null;"
    SetHtml = "    async function startPlayer() {"
    SetHtml = "      if (player) { player.remove(); }   // 取り外すと、Ruffle がセーブを localStorage に書き出す"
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
    SetHtml = "    // 7. セーブデータの欄。localStorage のセーブを、表 SaveData に貼れる形(Name / Data。Data は saveChunk 文字ごとの行)で出す"
    SetHtml = "    //    1 秒ごとに見比べて、変わったら出し直す。Ruffle には saveFlushSec 秒ごとに書き出させる(SWF が flush() を呼ばなくても欄に出るように。0 なら書き出させない)"
    SetHtml = "    var saveBody = document.getElementById('saveBody'), saveInfo = document.getElementById('saveInfo');"
    SetHtml = "    var saveSeen = null, saveSig = '', chunk = PARTS.saveChunk || 32000;"
    SetHtml = "    var saveWarns = [];"
    SetHtml = "    if (memOnly) { saveWarns.push('このキャンバスでは localStorage が使えないので、セーブはキャンバスを閉じると消えます。表に貼って残してください'); }"
    SetHtml = "    if (saveFull) { saveWarns.push('表 SaveData の行が、このキャンバスが読む範囲(' + saveRowsRead + ' 行)の最後まで埋まっています。表の行がもっとあるときは、マクロ「Flashゲーム起動」で作り直してください'); log('表 SaveData の行が、読む範囲(' + saveRowsRead + ' 行)の最後まで埋まっています'); }"
    SetHtml = "    document.getElementById('saveWarn').textContent = saveWarns.join(' / ');"
    SetHtml = "    function isSave(k) { return k.indexOf('/') >= 0 && k.indexOf('flashOnExcel.') !== 0; }   // Ruffle のキーは「ホスト名/パス/名前」"
    SetHtml = "    function saveRows() {"
    SetHtml = "      var rows = [];"
    SetHtml = "      storeKeys().filter(isSave).sort().forEach(function (k) {"
    SetHtml = "        var v = String(store.getItem(k) || '');"
    SetHtml = "        for (var i = 0; i === 0 || i < v.length; i += chunk) { rows.push([k, v.slice(i, i + chunk)]); }"
    SetHtml = "      });"
    SetHtml = "      return rows;"
    SetHtml = "    }"
    SetHtml = "    // 「セーブ」ボタン: 欄を出し入れする。コピーが要るセーブ(ゲームで更新され、まだコピーしていない)があれば光らせる"
    SetHtml = "    var saveBox = document.getElementById('save'), saveBtn = document.getElementById('saveBtn'), saveBtnTitle = saveBtn.title;"
    SetHtml = "    var copied = {};   // 最後にコピーしたときの、セーブごとの中身"
    SetHtml = "    saveBtn.addEventListener('click', function () { saveBox.hidden = !saveBox.hidden; saveBtn.classList.toggle('on', !saveBox.hidden); });"
    SetHtml = "    function gameUpdated(k, v) { return !!written[k] && fromTable[k] !== v; }   // 出どころが「ゲームで更新」"
    SetHtml = "    function needCopy() {"
    SetHtml = "      return storeKeys().filter(isSave).filter(function (k) { var v = String(store.getItem(k) || ''); return gameUpdated(k, v) && copied[k] !== v; });"
    SetHtml = "    }"
    SetHtml = "    function updateSaveBtn() {"
    SetHtml = "      var keys = needCopy();"
    SetHtml = "      saveBtn.classList.toggle('glow', keys.length > 0);"
    SetHtml = "      saveBtn.textContent = keys.length ? 'セーブ ●' : 'セーブ';"
    SetHtml = "      saveBtn.title = keys.length ? '新しいセーブ・変わったセーブが ' + keys.length + ' 件あります。欄の「表をコピー」で、表 SaveData に貼ってください' : saveBtnTitle;"
    SetHtml = "    }"
    SetHtml = "    function markCopied() {   // 今の中身をコピーしたとみなす"
    SetHtml = "      copied = {};"
    SetHtml = "      storeKeys().filter(isSave).forEach(function (k) { copied[k] = String(store.getItem(k) || ''); });"
    SetHtml = "      updateSaveBtn();"
    SetHtml = "    }"
    SetHtml = "    function scanSaves() {"
    SetHtml = "      var now = {}, changed = [];"
    SetHtml = "      storeKeys().filter(isSave).forEach(function (k) {"
    SetHtml = "        now[k] = String(store.getItem(k) || '');"
    SetHtml = "        if (saveSeen && saveSeen[k] !== now[k]) { changed.push(k); }"
    SetHtml = "      });"
    SetHtml = "      var gone = saveSeen ? Object.keys(saveSeen).filter(function (k) { return !(k in now); }) : [];"
    SetHtml = "      var sig = Object.keys(written).sort().join('\n');   // ゲームが書いたキーが増えたときも出し直す(出どころが変わるため)"
    SetHtml = "      if (saveSeen && !changed.length && !gone.length && sig === saveSig) { return; }"
    SetHtml = "      saveSig = sig;"
    SetHtml = "      // 出どころ: 表から入れたまま / ゲームが書いたが中身は表と同じ / ゲームが書いて中身が変わった(表に無かったセーブも)"
    SetHtml = "      function from(k) {"
    SetHtml = "        if (!written[k]) { return k in fromTable ? ['表', 'from-table', '表から入れたままです。ゲームはまだ書いていません(読んだかどうかは分かりません)'] : ['前から', 'from-table', 'キャンバスに前から入っていたセーブです'] ; }"
    SetHtml = "        return fromTable[k] === now[k] ? ['表と同じ', '', 'ゲームが書きましたが、中身は表から入れたものと同じです'] : ['ゲームで更新', 'from-game', 'ゲームが書いて、中身が表と変わりました(表に無かったセーブも含みます)。表に貼り直すとき'];"
    SetHtml = "      }"
    SetHtml = "      var firstRow = {}, updated = 0;"
    SetHtml = "      saveBody.textContent = '';"
    SetHtml = "      saveRows().forEach(function (r) {"
    SetHtml = "        var tr = document.createElement('tr');"
    SetHtml = "        if (changed.indexOf(r[0]) >= 0) { tr.className = 'new'; }"
    SetHtml = "        r.forEach(function (c) { var td = document.createElement('td'), d = document.createElement('div'); d.textContent = c; td.appendChild(d); tr.appendChild(td); });"
    SetHtml = "        var f = from(r[0]), td = document.createElement('td');   // 出どころは、そのセーブの最初の行にだけ出す"
    SetHtml = "        td.className = 'from ' + f[1];"
    SetHtml = "        if (!firstRow[r[0]]) { firstRow[r[0]] = true; td.textContent = f[0]; td.title = f[2]; if (f[1] === 'from-game') { updated++; } }"
    SetHtml = "        tr.appendChild(td);"
    SetHtml = "        saveBody.appendChild(tr);"
    SetHtml = "      });"
    SetHtml = "      setTimeout(function () { Array.prototype.forEach.call(saveBody.querySelectorAll('tr.new'), function (tr) { tr.className = ''; }); }, 1500);"
    SetHtml = "      var n = Object.keys(now).length;"
    SetHtml = "      saveInfo.textContent = n ? 'セーブ ' + n + ' 件' + (updated ? '(ゲームで更新 ' + updated + ' 件)' : '') + '。「表をコピー」して、表 SaveData の Name の最初のセルに貼り付けると、次からはこのセーブで始まります'"
    SetHtml = "        : 'まだセーブはありません。SWF がセーブを書き出すと、ここに出ます';"
    SetHtml = "      if (changed.length) { log('セーブが書き出されました: ' + changed.join(', ')); }"
    SetHtml = "      saveSeen = now;"
    SetHtml = "      updateSaveBtn();"
    SetHtml = "    }"
    SetHtml = "    scanSaves();"
    SetHtml = "    setInterval(scanSaves, 1000);"
    SetHtml = "    var flushSec = Number(PARTS.saveFlushSec) || 0;"
    SetHtml = "    if (flushSec > 0) { setInterval(flushSaves, flushSec * 1000); document.getElementById('saveFlush').title += '(' + flushSec + ' 秒ごとにも書き出しています)'; }"
    SetHtml = "    // 今のセーブを書き出す。ゲームはそのまま続く。"
    SetHtml = "    // Ruffle の受け手が見つからないときは、プレイヤーを作り直して書き出させる。ゲームが最初からになるので、2回押したときだけ(確認のダイアログは、キャンバスでは出せないことがあるため)"
    SetHtml = "    var flushBtn = document.getElementById('saveFlush'), flushLabel = flushBtn.textContent, flushTimer = 0;"
    SetHtml = "    flushBtn.addEventListener('click', async function () {"
    SetHtml = "      if (flushSaves()) { scanSaves(); log('今のセーブを書き出しました(ゲームはそのまま)'); return; }"
    SetHtml = "      if (!flushTimer) {"
    SetHtml = "        flushBtn.textContent = 'もう一度押すと書き出します(ゲームは最初から)';"
    SetHtml = "        flushTimer = setTimeout(function () { flushTimer = 0; flushBtn.textContent = flushLabel; }, 4000);"
    SetHtml = "        return;"
    SetHtml = "      }"
    SetHtml = "      clearTimeout(flushTimer); flushTimer = 0; flushBtn.textContent = flushLabel;"
    SetHtml = "      try { await startPlayer(); } catch (e) { status('エラー: ' + (e && (e.message || e))); }"
    SetHtml = "      scanSaves();"
    SetHtml = "    });"
    SetHtml = "    // 表をコピー。タブ区切りでクリップボードに入れる。入れられなければ、表を選択して Ctrl+C を案内する"
    SetHtml = "    function saveText() { return saveRows().map(function (r) { return r.join('\t'); }).join('\r\n'); }"
    SetHtml = "    document.getElementById('saveCopy').addEventListener('click', async function () {"
    SetHtml = "      var rows = saveRows();"
    SetHtml = "      if (!rows.length) { saveInfo.textContent = 'コピーするセーブがありません'; return; }"
    SetHtml = "      var text = saveText();"
    SetHtml = "      var done = 'コピーしました。表 SaveData の Name の最初のセルに貼り付けてください';"
    SetHtml = "      try { await navigator.clipboard.writeText(text); saveInfo.textContent = done; markCopied(); return; } catch (e) { }"
    SetHtml = "      var ta = document.createElement('textarea'), ok = false;"
    SetHtml = "      ta.value = text; ta.style.position = 'fixed'; ta.style.opacity = '0';"
    SetHtml = "      document.body.appendChild(ta); ta.select();"
    SetHtml = "      try { ok = document.execCommand('copy'); } catch (e) { }"
    SetHtml = "      ta.remove();"
    SetHtml = "      if (ok) { saveInfo.textContent = done; markCopied(); return; }"
    SetHtml = "      var sel = window.getSelection(), range = document.createRange();"
    SetHtml = "      range.selectNodeContents(saveBody); sel.removeAllRanges(); sel.addRange(range);"
    SetHtml = "      saveInfo.textContent = 'キャンバスからはクリップボードに書き込めないので、表を選択しました。Ctrl+C を押すと、書式なしのタブ区切りでコピーします。表 SaveData の Name の最初のセルに貼り付けてください';"
    SetHtml = "    });"
    SetHtml = "    // 欄の表にかかる選択で Ctrl+C を押したら、中身を書式なしのタブ区切り(欄の表全部)に差し替える"
    SetHtml = "    var saveTable = document.getElementById('saveTable');"
    SetHtml = "    document.addEventListener('copy', function (e) {"
    SetHtml = "      var sel = window.getSelection();"
    SetHtml = "      if (!sel || !sel.rangeCount || !sel.getRangeAt(0).intersectsNode(saveTable) || !e.clipboardData) { return; }"
    SetHtml = "      var text = saveText();"
    SetHtml = "      if (!text) { return; }"
    SetHtml = "      e.clipboardData.setData('text/plain', text);"
    SetHtml = "      e.preventDefault();"
    SetHtml = "      saveInfo.textContent = 'コピーしました(書式なしのタブ区切り)。表 SaveData の Name の最初のセルに貼り付けてください';"
    SetHtml = "      markCopied();"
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
