Attribute VB_Name = "Test_ExcelControl"
Option Explicit


Private Const ProjectFolderPath As String = ""

Private testCore As CDPCoreViaWebView2
Private testCtx As CDPContext


Sub Excel連携Demo()
    With WebView2Form
        '1. WebView2プロセスを起動
        .StartCDPModeWebView2

        '2. 遷移前の事前設定を施す
        .ThisWebView2.DevToolsEnabled = False       'DevToolsウィンドウ起動禁止
        .ThisWebView2.ContextMenuEnabled = False    '右クリック禁止
        .ThisWebView2.StatusBarEnabled = False      '左下に出るステータステキストを表示しない
        
        '3. ★ブリッジクラスを生成して、"vba" という名前で WebView2 に公開！
        Dim bridge As clsWebBridge: Set bridge = New clsWebBridge
        .ThisWebView2.AddHostObjectToScript "vba", bridge

        '4. 指定のhtmlファイルを読み込む
        Dim htmlStr As New CharacterCodeConversion
        Dim params As New Dictionary
        params.Add "frameId", .ThisCDPContext.CurrentTargetID
        params.Add "html", htmlStr.BytesToString(htmlStr.BytesFromSavedFile(ProjectFolderPath & "\Test\WebView2\WebView2HostObject\Excel連携", "UserFormWebView2UI.html"))
        .ThisCDPContext.ExecuteCDP "Page.setDocumentContent", params

        '5. フォームを表示
        .show vbModeless
    End With
End Sub

Sub TestApplicationHwndRoute()
    Dim caps As BrowserCapabilities
    Set caps = New BrowserCapabilities
    caps.Set_UserDataDirName = "HwndRouteTest"

    '貼り付け先(SetWebView2_AttachHwnd)を指定しない = Excel本体に貼る
    Set testCore = New CDPCoreViaWebView2
    Set caps.SetWebView2Mode = testCore
    testCore.EnvironmentOptions.Set_AdditionalBrowserArguments = caps.Set_AdditionalBrowserArguments


    Set testCtx = New CDPContext
    testCtx.OpenBrowserAndConnectTab caps

    '引数の順番は 右, 下, 上, 左, 倍率
    testCore.SetBoundsAndZoomFactor 900, 700, 250, 100, 1
    testCore.Visible = True

        '3. ★ブリッジクラスを生成して、"vba" という名前で WebView2 に公開！
        Dim bridge As clsWebBridge: Set bridge = New clsWebBridge
        testCore.AddHostObjectToScript "vba", bridge

        '4. 指定のhtmlファイルを読み込む
        Dim htmlStr As New CharacterCodeConversion
        Dim params As New Dictionary
        params.Add "frameId", testCtx.CurrentTargetID
        params.Add "html", htmlStr.BytesToString(htmlStr.BytesFromSavedFile(ProjectFolderPath & "\Test\WebView2\WebView2HostObject\Excel連携", "UserFormWebView2UI.html"))
        testCtx.ExecuteCDP "Page.setDocumentContent", params
End Sub
