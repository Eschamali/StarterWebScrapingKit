Attribute VB_Name = "Demo_CDP"
'===================================================================================================
' Automating Chromium-Based Browsers with Chrome Dev Protocol API and VBA
'---------------------------------------------------------------------------------------------------
' Author(s)   :
'       ChrisK23 (Code Project)
' Contributors:
'       Long Vh (long.hoang.vu@hsbc.com.sg)
' Last Update :
'       22/01/26 Long Vh: added demoMultiProfileOperation and demoReattachment examples
'       07/01/26 Long Vh: update the sub procedures to show case the new .notify function
'       27/04/23 Long Vh: made many improvements with v2.5 to make methods even more intuitive.
'       07/06/22 Long Vh: corrected typos in comments + more examples
'       03/06/22 Long Vh: codes edited + notes added + added extensive comments for HSBC colleagues
' References  :
'       Microsoft Scripting Runtime
' Notes       :
'       The framework does not need a matching webdriver as this is not a webdriver-based API.
'       This module includes a few examples of automating browsers using CDP. For the
'       engine codes, refer to the class modules CDPBrowser, CDPCore, CDPElement, and WebJsonConverter
'       For original examples, refer to Chris' article on CodeProject:
'       https://www.codeproject.com/Tips/5307593/Automate-Chrome-Edge-using-VBA
'       For the latest update of the CDP Framework by Long Vh:
'       https://github.com/longvh211/Chromium-Automation-with-CDP-for-VBA
'===================================================================================================
Option Explicit
Option Private Module



'***************************************************************************************************
'                                  ■■■ Hello World ■■■
'***************************************************************************************************
Sub CDPによる冒険の始まり()
    '設定シートに基づくブラウザ立ち上げ
    Dim HelloWorldAutomationBrowser As CDPContext
    Set HelloWorldAutomationBrowser = ShSetting01_StartBrowser.StartCDPModeContext

    '↓ここから、あなたのイメージをコードに落とし込む↓




    'ブラウザを正常に閉じる
    HelloWorldAutomationBrowser.ThisCDPBrowser.CloseBrowser
End Sub



'***************************************************************************************************
'                               ■■■ Demoプロシージャ ■■■
'***************************************************************************************************
'* 機能　　：イベントキャプチャに関するDemoコードです
'---------------------------------------------------------------------------------------------------
'* 詳細説明：例えば、認証用URLのNetwork.loadingFinished を検知したら、そこの requestId から `Network.getResponseBody` を実行しToken入手なんてことが可能です。(でも、Token抽出とかはNetwork.getCookies や DOMStorage.getDOMStorageItems 等が楽です。)
'* 注意事項：ここでは、ネットワークイベントのデモですが、他のイベントも同じ操作でとらえることができます
'***************************************************************************************************
Sub checkNetworkEvents()
    '必要な変換オブジェクトを用意
    Dim CharConvObj As New CharacterCodeConversion

    '設定シートに基づくブラウザ立ち上げ
    Dim Demo_NetworkEvent As CDPContext: Set Demo_NetworkEvent = ShSetting01_StartBrowser.StartCDPModeContext

    '一部の非同期イベントのみキャプチャするようにフィルターを設定
    '※未設定の場合は、全キャプチャとなります。このDemoの場合は、下記2つをコメントアウトすると、全キャプチャとなります
    Demo_NetworkEvent.SetFilterEvents = "Network.requestWillBeSent"
    Demo_NetworkEvent.SetFilterEvents = "Network.loadingFinished"


    '-------------------------------- 機能1：イベントキャプチャを有効化する --------------------------------
    Set Demo_NetworkEvent.BrowserEvents = New Dictionary        '`New Dictionary`を渡すことで、新規イベントキャプチャが可能になる。


    'ネットワークイベント受信を有効化する
    Demo_NetworkEvent.ExecuteCDP "Network.enable"

    'URL遷移して、読み込み終わるまで待機
    Demo_NetworkEvent.navigate "http://officetanaka.net/excel/vba/file/file11.htm"

    '先ほどのURL遷移で発生した非同期イベントを取り出す処理を行う
    Demo_NetworkEvent.ThisCDPBrowser.TakeEvents

    'イベント情報をDownloadsフォルダに保存
    CharConvObj.BytesToSaveFile CharConvObj.BytesFromString(WebJsonConverter.serialize(Demo_NetworkEvent.BrowserEvents)), Environ("UserProfile") & "\Downloads", "Event.json"


    '-------------------------------- 機能2：セーブデータを作成し、イベントキャプチャを無効化する --------------------------------
    Dim SaveDataEvents As Dictionary: Set SaveDataEvents = Demo_NetworkEvent.BrowserEvents  'セーブデータ作成
    Set Demo_NetworkEvent.BrowserEvents = Nothing               '`Nothing`を渡すことで、イベントを破棄するようになる


    'URL遷移して、読み込み終わるまで待機
    Demo_NetworkEvent.navigate "http://officetanaka.net/youtube/20200714b.htm"

    '先ほどのURL遷移で発生した非同期イベントを取り出す処理を行う
    Demo_NetworkEvent.ThisCDPBrowser.TakeEvents

    'イベント情報をDownloadsフォルダに保存しますが、無効中なので0バイトになります
    CharConvObj.BytesToSaveFile CharConvObj.BytesFromString(WebJsonConverter.serialize(Demo_NetworkEvent.BrowserEvents)), Environ("UserProfile") & "\Downloads", "NotEvent.json"


    '-------------------------------- 機能3：セーブデータを読み込み、そこからイベントキャプチャを再開する --------------------------------
    Set Demo_NetworkEvent.BrowserEvents = SaveDataEvents        '既存のセーブデータを読み込む


    'URL遷移して、読み込み終わるまで待機
    Demo_NetworkEvent.navigate "http://officetanaka.net/index.stm"

    '先ほどのURL遷移で発生した非同期イベントを取り出す処理を行う
    Demo_NetworkEvent.ThisCDPBrowser.TakeEvents

    'イベント情報をDownloadsフォルダに保存
    CharConvObj.BytesToSaveFile CharConvObj.BytesFromString(WebJsonConverter.serialize(Demo_NetworkEvent.BrowserEvents)), Environ("UserProfile") & "\Downloads", "EventFromSaveData.json"


    'ブラウザを閉じる。demo終了
    Demo_NetworkEvent.ThisCDPBrowser.CloseBrowser
End Sub

'***************************************************************************************************
'* 機能　　：日本語に関するDemoコードです
'---------------------------------------------------------------------------------------------------
'* 詳細説明：id属性やname属性に日本語が使われてるサイトでの動作テストです。コードは、`https://qiita.com/yaju/items/0807cc762af4a0568806`を参考にしてます。
'* 注意事項：このテストを行う際は、シート：ブラウザ起動設定 にて、`常にUTF-8でCDP-Json送信`をONにしてください
'***************************************************************************************************
Sub JapaneseElementTest()
    '設定シートに基づくブラウザ立ち上げ、体脂肪率計算サイトへアクセスします
    Dim Demo_Japanese As CDPContext: Set Demo_Japanese = ShSetting01_StartBrowser.StartCDPModeContext("https://keisan.site/exec/system/1161228728")

    ' 身長をセット
    Dim height As CDPElement
    Set height = Demo_Japanese.getElementByID("var_身長")

    '日本語と絵文字入力テスト
    height.sendString "うみねこ！" & WorksheetFunction.Unichar(128566) & WorksheetFunction.Unichar(8205) & WorksheetFunction.Unichar(127787) & WorksheetFunction.Unichar(65039) & "みゃ～お！" & WorksheetFunction.Unichar(129442)  '日本語兼サロゲートペア絵文字入力テスト(U+1F636 U+200D U+1F32B U+FE0F、U+1F9A2)
    Demo_Japanese.notify "身長を入力しました" & WorksheetFunction.Unichar(129418)       '日本語兼絵文字通知表示テスト(U+1F98A)
    CDPHelpers.Sleep 3

    'ちゃんと数字で入力しなおす
    height.sendString "170.5"
    Demo_Japanese.notify "身長を入力し直しました" & WorksheetFunction.Unichar(128397) & WorksheetFunction.Unichar(65039)    '日本語兼サロゲートペア絵文字通知表示テスト(U+1F58D U+FE0F)
    CDPHelpers.Sleep 3

    ' 体重をセット
    Dim weight As CDPElement
    Set weight = Demo_Japanese.getElementByID("var_体重")
    weight.sendString "48.5"
    Demo_Japanese.notify "体重を入力しました" & WorksheetFunction.Unichar(9878) & WorksheetFunction.Unichar(65039)    '日本語兼サロゲートペア絵文字通知表示テスト(U+2696 U+FE0F)
    CDPHelpers.Sleep 3

    ' ボタンクリック
    Demo_Japanese.ResetWaitState
    Demo_Japanese.getElementByXPath("//button[text()='計算' and @type='submit']").SimpleClick

    ' 体脂肪率を取得
    Dim tmp
    Dim 体脂肪率 As Double
    Dim timerStart As Double: timerStart = CDPHelpers.TimerCounter
    Do
        If CDPHelpers.TimerCounter - timerStart > 10000 Then Err.Raise vbObjectError, , "時間内に有効な数値が出ませんでした"
        tmp = Demo_Japanese.getElementByID("ans1").onExist.innerText
    Loop Until IsNumeric(tmp)
    体脂肪率 = tmp
    Demo_Japanese.notify "体脂肪率を計算しました" & WorksheetFunction.Unichar(129518)    '日本語兼絵文字通知表示テスト(U+1F9EE)
    CDPHelpers.Sleep 3

    Debug.Print "体脂肪率は、" & 体脂肪率 & "% です。"


    'ブラウザを閉じる。demo終了
    Demo_Japanese.ThisCDPBrowser.CloseBrowser
End Sub

'***************************************************************************************************
'* 機能　　：拡張機能を読み込むDemoコードです
'---------------------------------------------------------------------------------------------------
'* 詳細説明：ブラウザ自身をターゲットとした`ExecuteCDP`の使用例です
'* 注意事項：・このテストを行う際は、シート：ブラウザ起動設定 にて、`CDP-Jsonで拡張機能を制御`をONにしてください
'            ・`Extensions`は実験的ドメインですが、Class内Err.Raiseでは止めずに、ここの自力判定でエラーハンドリングします
'***************************************************************************************************
Sub UseExtensions()
    '拡張機能があるアンパックフォルダパスを、ダイアログで指定
    '参考 → https://qiita.com/studio_haneya/items/9f5141b667efc3bfa615
    Dim ExtensionsFolderPath As String
    With Application.FileDialog(4)  'msoFileDialogFolderPicker
        .Title = "拡張機能の基となる`manifest.json`を含むフォルダを選択してください"
        .InitialFileName = Environ("LOCALAPPDATA")    '初期位置

        If .show = -1 Then ExtensionsFolderPath = .SelectedItems(1) Else Exit Sub
    End With


    '設定シートに基づくブラウザ立ち上げ
    Dim controlExtensions As CDPContext: Set controlExtensions = ShSetting01_StartBrowser.StartCDPModeContext

    '拡張機能のページへ遷移
    controlExtensions.navigate "edge://extensions/"

    '拡張機能を読み込む
    Dim CDPparams As Dictionary, ResultCDP As BiDiCDPJConv
    Set CDPparams = New Dictionary
    CDPparams.Add "path", ExtensionsFolderPath
    Set ResultCDP = controlExtensions.ThisCDPBrowser.ExecuteCDP("Extensions.loadUnpacked", CDPparams, False)    '今回は、エラー無視で設定

    '読み込まれたか確認する
    '※コマンド実行に失敗すると、`nothing`で返るので、この仕様を利用します
    If ResultCDP Is Nothing Then
        'CDP-Json結果に`error`要素あり
        MsgBox "拡張機能のインストールに失敗しました。" & vbCrLf & vbCrLf & "＜原因＞" & vbCrLf & controlExtensions.ThisCDPBrowser.LastCDPJsonError("message"), vbCritical, "ErrorCode:" & controlExtensions.ThisCDPBrowser.LastCDPJsonError("code")

        'ブラウザを閉じる。demo終了
        controlExtensions.ThisCDPBrowser.CloseBrowser
        Exit Sub

    ElseIf ResultCDP.ExistsKey("id") Then
        MsgBox "拡張機能のインストールに成功しました。ブラウザをご確認ください。" & vbCrLf & "なお、OKを押すと、アンインストールします。", vbInformation, "ExtensionsID：" & ResultCDP("id")

    Else
        MsgBox "インストールIDの確認が取れませんでした。" & vbCrLf & vbCrLf & "<RawResult>" & vbCrLf & ResultCDP.Stringify, vbExclamation, "Not found id"

        'ブラウザを閉じる。demo終了
        controlExtensions.ThisCDPBrowser.CloseBrowser
    End If


    '拡張機能をアンインストール
    Set CDPparams = New Dictionary
    CDPparams.Add "id", ResultCDP("id")
    Set ResultCDP = controlExtensions.ThisCDPBrowser.ExecuteCDP("Extensions.uninstall", CDPparams, False)

    '消えたか確認する
    If ResultCDP Is Nothing Then
        'CDP-Json結果に`error`要素あり
        MsgBox "拡張機能のアンインストールに失敗しました。" & vbCrLf & vbCrLf & "＜原因＞" & vbCrLf & controlExtensions.ThisCDPBrowser.LastCDPJsonError("message"), vbCritical, "ErrorCode:" & controlExtensions.ThisCDPBrowser.LastCDPJsonError("code")

    Else
        MsgBox "拡張機能のアンインストールに成功しました。ブラウザをご確認ください。", vbInformation, "Uninstall Done!"
    End If


    'ブラウザを閉じる。demo終了
    controlExtensions.ThisCDPBrowser.CloseBrowser
End Sub

'***************************************************************************************************
'* 機能　　：JavaScript関数、`alert`処理に関するDemoです
'---------------------------------------------------------------------------------------------------
'* 詳細説明：非同期実行、イベントキャプチャした内容をもとにコマンド実行といったことをデモンストレーションします
'* 注意事項：ここでの非同期clickは`jsEval`で表現します
'***************************************************************************************************
Sub TestAlert()
    '設定シートに基づくブラウザ立ち上げ。`selenium`の独自テストページに遷移します
    Dim Demo_alerts As CDPContext: Set Demo_alerts = ShSetting01_StartBrowser.StartCDPModeContext("https://www.selenium.dev/selenium/web/alerts.html")


    '必要な変数を用意
    Dim paramsCDP As New Dictionary
    Dim resCDP As BiDiCDPJConv
    Dim searchId As String
    Dim nodeId As Long
    Dim x As Double, y As Double

    'テキスト入力用のAlertに入力させる文字列の指定
    Dim 入力文字内容 As String: 入力文字内容 = "VBAから入力したテスト文字列です！" & WorksheetFunction.Unichar(129418)


    With Demo_alerts
        Dim i As Long
        For i = 1 To 3
            Dim TargetXpath As String
            Select Case i
                Case 1: TargetXpath = "alert"
                Case 2: TargetXpath = "empty-alert"
                Case 3: TargetXpath = "prompt"
            End Select


            ' --- 6. 非同期でコマンド実行(Jsのクリック処理) ---
            'この瞬間、JavaScriptの`alert`関数が発動されます
            '※非同期処理を行うため、`CDPElement.cls`を使わない形で取ります
            Dim AsyncID As Long
            AsyncID = .jsEval("document.getElementById('" & TargetXpath & "').click()", RunAsyncCDP:=True)


            ' --- 7. イベントキャプチャを有効化 ---
            Set .BrowserEvents = New Dictionary


            ' --- 8. 特定のイベント名が出るまでループ ---
            Const SearchEventName As String = "Page.javascriptDialogOpening"
            Do
                '非同期イベントを取り出す
                .ThisCDPBrowser.TakeEvents

                'イベント名の確認
                If .BrowserEvents("EventMethods").Exists(SearchEventName) Then
                    '出ているダイアログの情報の確認
                    Dim tmp
                    For Each tmp In .BrowserEvents("EventMethods")(SearchEventName)
                        Debug.Print "url    :"; tmp("params")("url")
                        Debug.Print "message:"; tmp("params")("message")
                        Debug.Print "type   :"; tmp("params")("type") & vbCrLf
                    Next

                    '見つかったので抜ける
                    Exit Do
                End If
            Loop While True


            ' --- 9. ダイアログに反応しておく ---
            paramsCDP.RemoveAll
            paramsCDP.Add "accept", True
            paramsCDP.Add "promptText", 入力文字内容
            .ExecuteCDP "Page.handleJavaScriptDialog", paramsCDP


            ' --- 10. 以前、非同期で実行した結果も拝見する ---
'            Dim ErrorExist As Boolean
'            Dim resCDPAsync As Dictionary
'            Dim jsonconv As New WebJsonConverter
'            Set resCDPAsync = .ResultCDPForAsync(AsyncID, ErrorExist)
'            If Not (ErrorExist) Then Debug.Print "resCDPAsync - " & jsonconv.ConvertToJson(resCDPAsync)
        Next


        ' --- 11. ブラウザを閉じる ---
        Dim Htmlの表示内容 As String: Htmlの表示内容 = .getElementByXPath("//*[@id='text']/p").innerText
        Debug.Print "htmlの出力文字列：" & Htmlの表示内容
        Debug.Assert Htmlの表示内容 = 入力文字内容
        .ThisCDPBrowser.CloseBrowser
    End With
End Sub

'***************************************************************************************************
'* 機能　　：ShadowRootに関するDemoです。シンプル版です
'---------------------------------------------------------------------------------------------------
'* 詳細説明：・Open/Close 問わず、メソッドチェーン操作で利用できます
'            ・ここではあえて、`CDPContext`から直接呼ぶ手法で記述します
'* 注意事項：ここでの非同期clickは`CDPElement`で表現します
'***************************************************************************************************
Sub SimpleShadowRootTest()
    '0. 自力で`BrowserCapabilities`を用意
    BrowserCapabilities.SetPreferences_PresetWebDriver                              'WebDriverに準拠した`Preference`設定を行う
    BrowserCapabilities.Set_StartURL = "https://jec.fish/demo/shadow-open-close"    'テスト先URLをセット

    '1. ShadowRootページを開く
    Dim ShadowRootTest As CDPContext: Set ShadowRootTest = New CDPContext
    ShadowRootTest.OpenBrowserAndConnectTab BrowserCapabilities
    With ShadowRootTest
        '2. Shadow-Root(Open) 内のボタンをクリック
        .getElementByXPath("//*[@id='open']/open-dom").GetShadowRoot.getElementByQuery("div > button").click

        '3. Shadow-Root(Close) 内のボタン要素を取得(`.click`にしない理由は以降のコメントに)
        Dim JavaScriptAlertButton As CDPElement
        Set JavaScriptAlertButton = .getElementByXPath("//*[@id='closed']/closed-dom").GetShadowRoot.getElementByQuery("div > button")

        '4. 次の操作前に下準備
        Set .BrowserEvents = New Dictionary   'イベントキャプチャを有効化

        '5. ボタン押下後、JavaScriptアラートが発動するため非同期実行するように設定(先述にて、直で`.click`をしないのはこのため)
        JavaScriptAlertButton.SetOptionRunAsyncCDP = True

        '改めてクリック処理
        JavaScriptAlertButton.SimpleClick
        JavaScriptAlertButton.SetOptionRunAsyncCDP = False  '元に戻しておく

        ' --- 6. 特定のイベント名が出るまでループ ---
        Const SearchEventName As String = "Page.javascriptDialogOpening"    'JavaScriptアラートが出るのでその検知
        Do
            '非同期イベントを取り出す
            .ThisCDPBrowser.TakeEvents

            'イベント名の確認
            If .BrowserEvents("EventMethods").Exists(SearchEventName) Then
                '出ているダイアログの情報の確認
                Dim tmp
                For Each tmp In .BrowserEvents("EventMethods")(SearchEventName)
                    Debug.Print "url    :"; tmp("params")("url")
                    Debug.Print "message:"; tmp("params")("message")
                    Debug.Print "type   :"; tmp("params")("type") & vbCrLf
                Next

                '1件、見つかったので少し待って、抜ける
                CDPHelpers.Sleep 2
                Exit Do
            End If
        Loop While True

        ' --- 7. ダイアログに反応しておく ---
        Dim paramsCDP As New Dictionary
        paramsCDP.Add "accept", True
        .ExecuteCDP "Page.handleJavaScriptDialog", paramsCDP
        CDPHelpers.Sleep

        '8. ブラウザを正常に閉じる
        .ThisCDPBrowser.CloseBrowser
    End With
End Sub

'***************************************************************************************************
'* 機能　　：ShadowRootに関するDemoです。iframe内のShadowRoot操作編です
'---------------------------------------------------------------------------------------------------
'* 詳細説明：iframe自体の`Target.getTargets`を取得して、そこのShadowRoot操作を行うイメージです
'***************************************************************************************************
Sub iframeShadowRootTest()
    '1. captchaDemoページを開く
    Dim captchaDemo As CDPBrowser: Set captchaDemo = ShSetting01_StartBrowser.StartCDPMode("https://2captcha.com/demo/cloudflare-turnstile")
    With captchaDemo
        '2. cloudflare 用のiframeにアタッチする
        Dim CloudflareTurnstile As CDPContext
        Set CloudflareTurnstile = .getTab(Url:="https://challenges.cloudflare.com/cdn-cgi/challenge-platform/", SearchTypeID:=kFrame, doRetrySecond:=5)     '※見つかるまで、5秒間内部でループされます

        '3. そのiframe内にあるチェックBoxをクリックする
        CloudflareTurnstile.Wait
        CloudflareTurnstile.getElementByQuery("body").GetShadowRoots(1).getElementByQuery("input").click    '本当は1個しかないですが、ここのDemoではあえて、複数用メソッドを使用します

        '4. 少し待って、閉じる
        CDPHelpers.Sleep 2
        .CloseBrowser
    End With
End Sub

'***************************************************************************************************
'* 機能　　：子ウィンドウの捉え方を学ぶDemoです
'***************************************************************************************************
Sub PopupWindowDemo()
    Dim TopPage As CDPContext
    Set TopPage = ShSetting01_StartBrowser.StartCDPModeContext("https://www.customs.go.jp/toukei/srch/index.htm?M=01&P=0")
    TopPage.show , 0, 30, 1280, 720

    '1. iframe を探す
    TopPage.printChildIframes (3)
    Dim iframeele As CDPElement
    Set iframeele = TopPage.getElementByIframe("FR_DISP", , 3)

    '2. ポップアップウィンドウ捕獲準備
    Dim SelectWindow As CDPContext
    Set TopPage.ThisCDPBrowser.RunCollect_TargetCreated = New Collection                            'TargetCreatedイベントのみ確保させる枠を用意
    iframeele.getElementByXPath("//input[@type='BUTTON' and @value='参照']").onExist.SimpleClick    'ここをクリックすることで別ウィンドウが開く
    Set SelectWindow = TopPage.PopupCatch(5)                                                        '5s以内に出る子ウィンドウを捕獲
    Set TopPage.ThisCDPBrowser.RunCollect_TargetCreated = Nothing                                   '用済みなので壊す

    '------------------------------- ポップアップウィンドウエリア -------------------------------
    '3. 指定の`Select-Option`要素を選ぶ
    Dim SelectEle As CDPElement, SelectedItem As String
    Set SelectEle = SelectWindow.getElementByXPath("//select[@class='center' and @name='LstHSGroup']").onExist
    SelectEle.SelectOption "01"                        '`value`属性で選んで...
    SelectedItem = SelectEle.GetSelection(seLabel)
    Debug.Print "「" & SelectedItem & "」を選びました" '選んだラベルを確認
    Set SelectEle = Nothing                            '用済みなので破棄

    '4. 適用する
    SelectWindow.getElementByXPath("//input[@type='BUTTON' and @value='決定']").SimpleClick

    '5. 子ウィンドウが消えるまで待機
    Dim timerStart As Double: timerStart = CDPHelpers.TimerCounter
    Do Until SelectWindow.isTargetClosed
        SelectWindow.ThisCDPBrowser.TakeEvents          'イベントを取り出す

        '6. 一定時間経っても`Target.targetDestroyed`が来ないなら、エラーで停止します
        If CDPHelpers.TimerCounter - timerStart > 30000 Then Err.Raise CDPCustomErrorCodes.TIMEOUT, "Demo", "Timeout waiting for browser to return message."
    Loop
    Debug.Print "子ウィンドウが閉じられました"
    Set SelectWindow = Nothing                          '閉じられたので、破棄
    '---------------------------------------------------------------------------------------------

    '7. ちゃんと選んだ内容が表示されてるか？
    Dim ActualDisplay As String
    ActualDisplay = iframeele.getElementByXPath("//input[@type='TEXT' and @name='TxtHSGroupNames']").value
    Debug.Assert ActualDisplay = SelectedItem

    '8. ページ遷移されてるので待機ステータスをリセット後、検索！
    TopPage.ResetWaitState
    iframeele.getElementByXPath("//input[@type='SUBMIT']").SimpleClick

    '9. イベントによる待機をする
    TopPage.WaitEvents

    '10. 検索結果が出るiframeを捕獲し、結果が出るまで待機
    Debug.Print TopPage.getElementByIframe(Url:="https://www.customs.go.jp/JCWSV01/servlet/JCWSV01", doRetrySecond:=30).getElementByXPath("//*[@id='maincolumn']/h2").onExist.innerText & " がでました！"
End Sub

Sub RunChromium()
'------------------------------------------------------
' This is an example of how to use the browser classes
' This demo tries to access a webpage of a famous movie
' and retrieve its current view count.
'------------------------------------------------------

   'Start Browser
   'If no browser name is indicated, chrome is started by default.
   'Homepage has been disabled to speed up by default.
   'To skip cleaning active sessions, set cleanActive to False.
   'This will make browser starts faster but at the risk of pipe error if
   'there are other chrome instances already running.
   'If reAttach = False, .start will not automatically try to reattach
   'to previous instances open by CDP but will start a brand new instead.
    Dim edge As CDPContext
    Set edge = ShSetting01_StartBrowser.StartCDPModeContext

   'Navigate and wait
   'If till argument is omitted, will by default wait until ReadyState = complete
    edge.navigate "https://livingwaters.com/movie/the-atheist-delusion/", isInteractive

   'Get view count via the new notify method
    Dim viewCount As Long
    viewCount = edge.getElementByQuery("[data-id='4b9a4b19']").innerText
    edge.notify "This free movie has already reached " & viewCount & " views! Wow!"

End Sub

Sub runHidden()
'---------------------------------------------------------------------------------
' Demonstrate background running of an automated session.
' This demo will try to open Google in the background, then search for an article
' of CodeProject and retrieve its vote count. Once done, it will prompt a message
' to display the browser window.
' It is recommended to make Immediate Window visible so that you can see the
' activity that is running in the background.
' To confirm the result, you can perform the following steps:
'   1. Go to Google.com
'   2. Type "automate edge vba" and click Search
'   3. Click on the first result to reach the CodeProject's article
'   4. The vote count is seen there.
'
' ※日本国では、正しく機能しません。恐らく、検索地域の問題と思われます。
'---------------------------------------------------------------------------------

    Dim chrome As CDPContext

   'Start and hide
    Set chrome = ShSetting01_StartBrowser.StartCDPModeContext
    chrome.hide

   'Perform automation in the background
    chrome.navigate "https://google.com", isInteractive
    chrome.getElementByQuery("[name='q']").value = "automate edge vba"
    chrome.ResetWaitState
    chrome.getElementByQuery("[name='q']").submit
    chrome.WaitEvents

   'Click the target result link
    chrome.getElementByXPath("//h3[text()='Automate Chrome / Edge using VBA']").click

   'Get the vote count only once the target element appears on screen
   'The onExists method is needed as this element appears after ReadyState = "complete"
    Dim voteCount As Long
    voteCount = chrome.getElementByID("ctl00_RateArticle_VoteCountNoHist").onExist.innerHTML

   'Confirm result and display
    Dim userChoice
    userChoice = MsgBox("Automation completed. Current vote counts: " & voteCount & ". Do you want to see the window?", vbYesNo)
    If userChoice = vbYes Then chrome.showWindowMode Else chrome.ThisCDPBrowser.CloseBrowser

End Sub

Sub runHiddenForJapan()
'---------------------------------------------------------------------------------
' Demonstrate background running of an automated session.
' This demo will try to open Google in the background, then search for an article
' of CodeProject and retrieve its vote count. Once done, it will prompt a message
' to display the browser window.
' It is recommended to make Immediate Window visible so that you can see the
' activity that is running in the background.
' To confirm the result, you can perform the following steps:
'   1. Go to Google.com
'   2. Type "automate edge vba" and click Search
'   3. Click on the first result to reach
'
' ※日本国向けに改良します。
'---------------------------------------------------------------------------------

    Dim chrome As CDPContext

    'Start and hide
    Set chrome = ShSetting01_StartBrowser.StartCDPModeContext
    chrome.hide

    'Perform automation in the background
    chrome.navigate "https://google.com", isInteractive
    chrome.getElementByQuery("[name='q']").value = "automate edge vba"
    chrome.ResetWaitState
    chrome.getElementByQuery("[name='q']").submit
    chrome.WaitEvents

    'Click the target result link
    chrome.getElementByXPath("//h3[text()='Chrome DevTools ProtocolでEdgeを操作するVBAマクロ']").click      '2026/02/16 時点での、最上位結果

    'Confirm result and display
    Dim userChoice As Long
    userChoice = MsgBox("Automation completed. Do you want to see the window?", vbYesNo)
    If userChoice = vbYes Then chrome.showWindowMode Else chrome.ThisCDPBrowser.CloseBrowser

End Sub

Sub runTabsAsOne()
'--------------------------------------------------------------------------
' Demonstrate the automation of multiple tabs in a single browser instance.
' Similar to the runInstances example but this is with multiple tabs in
' the same instance instead.
'--------------------------------------------------------------------------

    Dim chrome As CDPContext
    Set chrome = ShSetting01_StartBrowser.StartCDPModeContext
    chrome.show

   'Automate Tabs
    chrome.Url = "https://google.com"   'or [chrome.navigate "https://google.com"]
    chrome.ThisCDPBrowser.newTab "https://sg.yahoo.com"
    chrome.ThisCDPBrowser.newTab "https://bing.com"

   'Resize to complete
    chrome.show x:=0, y:=20, w:=1000, h:=700

End Sub

Sub runTabsAsMany()
'-------------------------------------------------------------------------------
' Demonstrate the automation of multiple tabs in a single browser instance.
' This is like having 3 automation instances running together like runInstances.
' However, each tab will have to share the same start settings, unlike
' the case of runInstances where each instance can be setup with a different
' settings to each other.
'-------------------------------------------------------------------------------

    Dim chrome As New CDPBrowser
    Set chrome = ShSetting01_StartBrowser.StartCDPMode

   'Create and assign tabs
    Dim tab1 As CDPContext
    Dim tab2 As CDPContext
    Dim tab3 As CDPContext
    Set tab1 = chrome.getTab(setMain:=True)     'The first tab is open by default after .start
    Set tab2 = chrome.newTab(newWindow:=True)   'newWindow: open tab as a new window instead of a tab
    Set tab3 = chrome.newTab(newWindow:=True)

   'Automate each tabs
    tab1.navigate "https://google.com"
    tab2.navigate "https://sg.yahoo.com"
    tab3.navigate "https://bing.com"

   'Resize to complete
    tab1.show , 0, 10, 1000, 700
    tab2.show , 0, 45, 1000, 700
    tab3.show , 0, 90, 1000, 700

End Sub

Sub runNewTab()
'--------------------------------------------------------------------------
' This example demonstrates:
' 1. The use of advanced arguments feature added by Long Vh to
'    allow the choice of additional settings for the automation pipe. See
'    https://peter.sh/experiments/chromium-command-line-switches/
' 2. The xPath technique to directly modify the current HTML element
'    so that it will behave in a new way that it was not so before.
' 3. The technique employed to integrate the new tab open spontaneously
'    by interaction with the webpage (instead of using .newTab) into the
'    automation pipe for further processing on the new tab.
'--------------------------------------------------------------------------

   'Init browser with custom arguments
    Dim chrome As CDPContext
    Set chrome = ShSetting01_StartBrowser.StartCDPModeContext
    'chrome.start addArgs:="--disable-popup-blocking"    'The disable-popup-blocking argument is needed to allow opening link in a new tab
    chrome.show br_maximized

   'Perform standard google search
    chrome.navigate "https://google.com"
    chrome.getElementByQuery("[name='q']").value = "newstarget.com"
    chrome.ResetWaitState
    chrome.getElementByQuery("[name='q']").submit
    chrome.WaitEvents

   'Google search result returns links that open in the same tab window
   'For this demonstration, we need to make it open in a new tab window instead
    Dim targetElement As CDPElement
    '※2026/10/17確認時、Googleの検索結果リンクは`href="/goto?url=..."`(リダイレクト)形式に変わったため、リンク内に表示されるURL(`cite`)でも判定する
    Set targetElement = chrome.getElementByXPath("//a[contains(@href, 'https://www.newstarget.com/') or .//cite[contains(., 'https://www.newstarget.com')]]")
    targetElement.PageAttribute("target") = "_blank"    'Modify the element attribute to open in a new tab instead
    targetElement.click                                 'Click the link, a new tab will be spontaneously open. 別タブで開いてしまうため、ここは待機なしクリックにする

   'Use getTabNew to quickly refer to the next newly open tab
    Dim targetTab As New CDPContext
    Set targetTab = chrome.ThisCDPBrowser.getTab
    targetTab.Wait  '別タブで開いてURL遷移するためここは、JavaScriptによる待機にする

   'Feed the top news title for today
    Dim firstTitle As String
    firstTitle = targetTab.getElementByQuery("div[class='Headline']").innerText
    targetTab.notify "Top popular headline for the day is """ & firstTitle & """."

End Sub

Sub runIFrame()
'--------------------------------------------------------------------------
' This example demonstrates the CDP Framework v2.5 getIFrame technique for
' accessing iFrame element intuitively, an improvement over 1.0:
' ついでに、任意の`SetPreference`の設定方法もここで記述します
' 1. The use of App Mode via appUrl argument of the .start method.
' 2. The use of getIframe to easily access iFrame elements on the web page.
' 3. Working with a complex web design where nested iFrames are employed.
'--------------------------------------------------------------------------

    '1. テスト先のURLを入力
    Dim demoUrl As String
    demoUrl = "https://www.w3schools.com/html/tryit.asp?filename=tryhtml_iframe_height_width"

    '2. 自力で`BrowserCapabilities`を用意
    '-------- `Dictionary`で変更する`Preference`を記述 --------
    Dim activate            As New Dictionary: activate.Add "enabled", True '`False`にしてもう一度実行しなおすと、翻訳ポップアップが消えます
    Dim Setting_translate   As New Dictionary: Setting_translate.Add "translate", activate

    Set BrowserCapabilities.SetPreferences = Setting_translate
    '----------------------------------------------------------

    '-------- Json文字列で、変更する`Preference`を記述 --------
'    Set BrowserCapabilities.SetPreferences = WebJsonConverter.Parse("{""translate"": {""enabled"": true}}").value
    '----------------------------------------------------------

    BrowserCapabilities.Set_StartURL = demoUrl

    Dim chrome As New CDPContext
    chrome.OpenBrowserAndConnectTab BrowserCapabilities

    Dim iFrame1 As CDPElement
    Dim iFrame2 As CDPElement
    Set iFrame1 = chrome.getElementByID("iframeResult").getIFrame
    Set iFrame2 = iFrame1.getElementByQuery("iframe[title='Iframe Example']").getIFrame

    Dim txt As String
    txt = iFrame2.getElementByQuery("h1").innerText
    chrome.notify "Retrieved text from the iFrame: """ & txt & """"

End Sub

Sub getSnapShot()
'--------------------------------------------------------------------------
' This example demonstrates the easy handling of capturing a screenshot of
' the current page under CDP method. The second argument of the snapPage
' method can be set to True to capture the entire page or to False (default)
' to capture only the current view section of the page.
'--------------------------------------------------------------------------

    Dim demoUrl As String
    demoUrl = "https://www.google.com/search?q=1sgd+to+vnd"

    Dim chrome As CDPContext
    Set chrome = ShSetting01_StartBrowser.StartCDPModeContext   'not App Mode as sometimes Chrome App Mode does not allow file downloading
    chrome.navigate demoUrl

   'Snap a portion of the page based on the element indicator
   'If the second argument is omitted, snapPage will snap the entire page
    chrome.snapPage Environ("UserProfile") & "\Downloads", "todaySGDvsVND.png" 'chrome.snapPage(fileName, True) to capture the entire page instead

    Dim FileName As String: FileName = Environ("UserProfile") & "\Downloads\todaySGDvsVND.png"
    chrome.notify "Screenshot captured under " & FileName

End Sub

Sub fillReactForm()
'-------------------------------------------------------------------------
' This example demonstrates the power of 2.6 on working natively
' with React form fields, which are notoriously complex to automate
' due to the fact that React form uses its own internal event handlings.
' The demo aims to:
' 1. Fill in the name field on the page.
' 2. Press submit.
' 3. If the field input is recognized by React, alert will tell its value.
' Updated: 07/01/26: .sendKeys has been replaced with .sendString
'
' ※残念ながら、404により検証不可
'-------------------------------------------------------------------------

    Dim demoUrl As String
    demoUrl = "https://cdpn.io/gaearon/fullpage/VmmPgp?anon=true&editors=0010&view="

    Dim chrome As CDPContext
    Set chrome = ShSetting01_StartBrowser.StartCDPModeContext
    chrome.navigate demoUrl

   'Get the target fields
    Dim ip As CDPElement
    Dim sb As CDPElement
    Set ip = chrome.getElementByID("result").getIFrame.getElementByQuery("input[type='text']")
    Set sb = chrome.getElementByID("result").getIFrame.getElementByQuery("input[type='submit']")

   'This traditional input method will fail as this is a React field
'    chrome.jsEval ip.varName & ".value = 'TEST1'"
'    chrome.jsEval ip.varName & ".dispatchEvent(new Event('input', { bubbles: true, simulated: true }))"
    sb.click 'you will not see "TEST1" in the alert result

   'This will succeed by using 2.6-enhanced .value property
    ip.value = "TEST2" '.value property is now overloaded with a smart React field detection & inputing
    sb.click

   'This will succeed as it mimicks sending raw keys but to a specific element
    ip.sendString "TEST3"
    sb.click

End Sub

Sub switchMain()
'---------------------------------------------------------------
' This example demonstrate the use of argument setMain to switch
' the main session tab to another tab so that future
' reattachment will hook this tab directly. This is useful if
' the main tab is supposed to be a tab open subsequently during
' the automation process by the target web link. The setMain
' method is preferrable to using "Set chrome = chrome.getTab..."
' because the latter method does not update the serial string
' for future reattachment.
'---------------------------------------------------------------

    Dim chrome As CDPContext
    Set chrome = ShSetting01_StartBrowser.StartCDPModeContext
    chrome.ThisCDPBrowser.newTab "http://google.com", setMain:=True 'the chrome object will now directly refer to the Google tab
    chrome.closeTab                                                 'prior 2.7, the next line will throw an error due to no main-switching mechanism
    chrome.printParams

End Sub

Sub demoMultiProfileOperation()
'----------------------------------------------------------------------------------------
' This example demonstrates a powerful feature of v3.1 called multi-instances operation.
' Under multi-instances, our framework can open browsers as separate independent
' instances; thereby enables advanced automation tactics such as robotic process
' automation and asynchronous operation. The procedure below attempts to open 2 CDP
' instances and runs at the same time asynchronously - something that VBA natively does
' not support. You will be able to see from the Immediate Window that (1) execBot2 is
' started first then execBot1 and (2) both bot operations run simultaneously and bot 1
' finishes first (likely as yahoo.com has less thing to load then finance.yahoo.com)
' even though it is started after bot 2. This implies that thanks to the multi-
' instances framework, we can achieve asynchronous operation.
'
' Without this feature, the closest to this application is to open a CDP session with
' multiple tabs but in that scenario, you can not achieve asynchronous operation as
' Chrome Devtools Protocol is tied to a single user profile so automation on a tab has
' to wait for one another. Additionally, if one tab causes the browser to crash, other
' running tabs will crash as well.
'----------------------------------------------------------------------------------------

    Application.OnTime Now + TimeValue("00:00:01"), "execBot1"
    execBot2

End Sub

Function execBot1()
'----------------------------------------------------------------------------------------
' Refer to the demoMultiProfileOperation
'----------------------------------------------------------------------------------------

    Debug.Print Format(Now, "hh:mm:ss") & " execBot1 started."

    Dim e1 As CDPContext
    Set e1 = ShSetting01_StartBrowser.StartCDPModeContext
    e1.navigate "https://yahoo.com"

    Debug.Print Format(Now, "hh:mm:ss") & " execBot1 completed."

End Function

Function execBot2()
'----------------------------------------------------------------------------------------
' Refer to the demoMultiProfileOperation
'----------------------------------------------------------------------------------------

    Debug.Print Format(Now, "hh:mm:ss") & " execBot2 started."

    Dim e2 As CDPContext
    Set e2 = ShSetting01_StartBrowser.StartCDPModeContext(SwitchUser:="CDP2")
    e2.TimeOutSecond = 120  'ページそのものが重いため、長めにする
    e2.navigate "https://finance.yahoo.com"

    Debug.Print Format(Now, "hh:mm:ss") & " execBot2 completed."

End Function



'***************************************************************************************************
'                               ■■■ リアタッチDemo ■■■
'***************************************************************************************************
'* 機能　　：複数プロシージャをまたがった段階的な処理を行う際の再接続Demoです
'---------------------------------------------------------------------------------------------------
'* 詳細説明：単一プロシージャで完結出来ない場面がきっとあるはずです。途中でセキュリティ認証による手作業が入ったりなど...
'            そういった場面でも、デバックブラウザで起動済みへ再接続するDemoです
'---------------------------------------------------------------------------------------------------
'* 注意事項：後続のDemoを試す際はこのプロシージャで実行した通信経路として続けること
'***************************************************************************************************
Sub demoReattachmentPart1()
    ' 起動
    Dim First As CDPContext
    Set First = ShSetting01_StartBrowser.StartCDPModeContext

    'GoogleTopページへ遷移
    First.navigate "https://google.com"

'    c.KeepSession = True    'もし、SessionIDを保持する場合はこれを最後に足して`demoReattachmentPart2ForTab`にてお試しください
End Sub

'***************************************************************************************************
'* 機能　　：ブラウザのパイプハンドルの接続まで担うリアタッチです
'---------------------------------------------------------------------------------------------------
'* 注意事項：・あくまでも、ブラウザの接続までです。その後のContext(タブ)接続は、手動で`getTab` OR `newTab`で出来ます
'            ・ブラウザのパイプハンドルが生きてない場合は、VBAエラーになります。`demoReattachmentPart1`からやり直しです
'            ・通信経路に応じた記述分岐が必要です
'***************************************************************************************************
Sub demoReattachmentPart2ForBrowser()
    '1. 設定セルから、ユーザ名を取得
    Dim UserName As String
    UserName = ShSetting01_StartBrowser.CurrentUserName

    '2. 制御経路に応じた分岐
    If ShSetting01_StartBrowser.isPipeRemote Then
        '2-1. Pipeモードで復帰する設定にする
        ReattachOptions.Set_PipeMode = UserName
    Else
        '2-1. WebSocketで再接続
        Dim CDPws As CDPCoreViaWebSocket: Set CDPws = New CDPCoreViaWebSocket   '※`As New`でやると`Nothing`判定で、`New`されるのでしないように
        CDPws.AutoConnectDevToolsActivePort BrowserCapabilities                 '`BrowserCapabilities`の役目は、ここだけ

        '2-2. 接続したWebSocketオブジェクトを渡し、WebSocketモードで復帰する設定にする
        ReattachOptions.Set_WebSocketMode(CDPws) = UserName
    End If

    '3. ブラウザオブジェクトに、接続情報を渡す
    Dim b As New CDPBrowser
    b.reattach ReattachOptions

    '4. 未接続のタブに接続
    '※この時、必ず`setMain:=True`とすること。必要に応じて検索条件(URLマッチ等)も設定して下さい
    Dim t As CDPContext
    Set t = b.getTab(setMain:=True)
'    Set t = b.newTab(setMain:=True) '新しいタブ生成からでもOK

    '5．別ページに遷移して終了
    t.navigate "https://kemono-friends.jp/"
End Sub

'***************************************************************************************************
'* 機能　　：Context(タブ)接続まで担うリアタッチです
'---------------------------------------------------------------------------------------------------
'* 注意事項：Context(タブ)情報が失ってる場合は、このDemoではエラーとなります
'***************************************************************************************************
Sub demoReattachmentPart2ForTab()
    '1. 設定セルから、ユーザ名を取得
    Dim UserName As String
    UserName = ShSetting01_StartBrowser.CurrentUserName

    '制御経路に応じた分岐
    If ShSetting01_StartBrowser.isPipeRemote Then
        '2-1. Pipeモードで復帰する設定にする
        ReattachOptions.Set_PipeMode = UserName
    Else
        '2-1. WebSocketで再接続
        Dim CDPws As CDPCoreViaWebSocket: Set CDPws = New CDPCoreViaWebSocket   '※`As New`でやると`Nothing`判定で、`New`されるのでしないように
        CDPws.AutoConnectDevToolsActivePort BrowserCapabilities                 '`BrowserCapabilities`の役目は、ここだけ

        '2-2. 接続したWebSocketオブジェクトを渡し、WebSocketモードで復帰する設定にする
        ReattachOptions.Set_WebSocketMode(CDPws) = UserName
    End If

    '3. コンテキスト(タブ)オブジェクトに、接続情報を渡す
    '※第2引数で、Excelに記録されてる`SessionId`の使いまわしの設定が可能です。事前に`KeepSession = True`と書く必要はあります。
    Dim t As New CDPContext
    If Not t.reattach(ReattachOptions, False) Then MsgBox "「" & UserName & "」に接続できませんでした。TargetID情報がお亡くなりです。", vbCritical, "Chrome DevTools Protocol": Exit Sub

    '4．再接続できたので、別ページに遷移して終了
    t.navigate "https://kemono-friends-20170110.jp/"
End Sub



'***************************************************************************************************
'                       ■■■ 起動済みWebSocketブラウザ経由版Demo ■■■
'***************************************************************************************************
'* 機能　　：タブ単位としてWebSocket接続を行います
'-------------------------------------------------------------------------------------------------
'* 詳細説明：このDemoは主に、既に起動中のデバックブラウザでの接続方法について学べます
'* 注意事項：・`WebSocket`という「後付け」の特性上、接続を確立後、`reattach`に渡す方式をとってます
'            ・事前に、`port=9222`でデバッグブラウザの起動を済ませる必要があります
'***************************************************************************************************
Sub AutoConnectTab()
    '1. 設定セルから、ユーザ名を取得
    Dim UserName As String
    UserName = ShSetting01_StartBrowser.CurrentUserName

    '2. 指定のWebSocketForCDP-pageへ接続
    Dim WebSocketCDP As CDPCoreViaWebSocket: Set WebSocketCDP = New CDPCoreViaWebSocket
    Debug.Print WebSocketCDP.AutoConnectPageCDP(UserName)

    '3. WebSocketモードとして設定
    ReattachOptions.Set_WebSocketMode(WebSocketCDP) = UserName

    '4. 再接続情報を`reattach`メソッドに渡す
    Dim t As New CDPContext
    If Not t.reattach(ReattachOptions) Then MsgBox "「" & UserName & "」に接続できませんでした。WebSocket情報がお亡くなりです。", vbCritical, "Chrome DevTools Protocol": Exit Sub

    '5. ページ遷移
    t.navigate "https://www.youtube.com/@islandfox6864"

    '6. WebSocketから切断
    t.ThisCDPBrowser.DisconnectCDP
End Sub

'***************************************************************************************************
'* 機能　　：ブラウザ単位としてWebSocket接続を行います
'-------------------------------------------------------------------------------------------------
'* 詳細説明：このDemoは主に、既に起動中のデバックブラウザでの接続方法について学べます
'* 注意事項：・`WebSocket`という「後付け」の特性上、接続を確立後、`reattach`に渡す方式をとってます
'            ・事前に、`port=9222`でデバッグブラウザの起動を済ませる必要があります
'***************************************************************************************************
Sub AutoConnectBrowser()
    '1. 設定セルから、ユーザ名を取得
    Dim UserName As String
    UserName = ShSetting01_StartBrowser.CurrentUserName

    '2. 指定のWebSocketForCDP-browserへ接続
    Dim WebSocketCDP As CDPCoreViaWebSocket: Set WebSocketCDP = New CDPCoreViaWebSocket
    Debug.Print WebSocketCDP.AutoConnectBrowserCDP(UserName)

    '3. WebSocketモードとして設定
    ReattachOptions.Set_WebSocketMode(WebSocketCDP) = UserName

    '4. 再接続情報を`reattach`メソッドに渡す
    Dim WebSocketChromium As New CDPBrowser
    WebSocketChromium.reattach ReattachOptions

    '5. 新規タブに接続
    Dim t As CDPContext
    Set t = WebSocketChromium.newTab(setMain:=True)

    '6. ページ遷移
    t.navigate "https://www.youtube.com/@direwolf8958/"

    '7. 終了
    WebSocketChromium.CloseBrowser
End Sub

'***************************************************************************************************
'* 機能　　：「DevToolsActivePort」ファイルモードで起動したブラウザに対するWebSocket接続を行います
'---------------------------------------------------------------------------------------------------
'* 詳細説明：「DevToolsActivePort」ファイルモードは、下記のいずれかで使用されます。それを利用したDemoとなります
'            ・`remote-debugging-port=0`で起動したブラウザ(demoReattachmentPart2ForBrowser/Tab も実はこれ)
'            ・「edge://inspect/#remote-debugging」にて、リモートデバッグを許可する
'
'            [!NOTE]
'            「WebSocketから切断」の処理を飛ばして、1回処理を通した後、`reuseMode`を`True`にして再度処理をすると、
'            「リモートデバッグの接続を許可しますか？（Allow / Cancel）」ダイアログをPASSできます
'
'* 注意事項：このDemoは、普段のブラウザを制御するDemoとしても兼ねてるため、「edge://inspect/#remote-debugging」にて事前準備が必要です
'***************************************************************************************************
Sub AutoConnectDevToolsActivePort()
    '0. 事前設定
    Const UserNameBrowser   As String = "User Data"
    Const reuseMode         As Boolean = False  '内部ハンドルを使いまわすか？


    '1. 分岐に応じたWebSocketへ接続
    Dim WebSocketCDP As CDPCoreViaWebSocket: Set WebSocketCDP = New CDPCoreViaWebSocket
    If reuseMode Then
        '1-1. 指定のユーザ名に記録済みのWinSockハンドルを取り出す
        WebSocketCDP.ReConnectCDP UserNameBrowser
    Else
        '1-1. 探す目印となるUserNameを指定
        '※ローカルブラウザ依存の「DevToolsActivePort」探索の都合により「BrowserCapabilities」を使用します
        BrowserCapabilities.Set_UserDataDirName = UserNameBrowser

        '1-2. 指定のユーザ名のWebSocketForDevToolsActivePortへ接続
        WebSocketCDP.AutoConnectDevToolsActivePort BrowserCapabilities
    End If

    '2. いくつか初期設定を設ける
    With ReattachOptions
        '2-1. WebSocketモードとして設定
        .Set_WebSocketMode(WebSocketCDP) = UserNameBrowser

        '2-2. WinSockハンドル使いまわしの場合は、WebSocketヘッダー情報の整合性を保つため、`False`にします
        .Set_Destruction = Not reuseMode
    End With

    '3. 再接続情報を`reattach`メソッドに渡す
    Dim b As New CDPBrowser
    b.reattach ReattachOptions

    '4. 新規タブに接続
    Dim t As CDPContext
    Set t = b.newTab(setMain:=True) '※既存タブからでもOK

    '5. ページ遷移
    t.navigate "https://www.youtube.com/@large-spottedgenet4617/"

    '6. WebSocketから切断
    '※下記をコメントアウト後、処理を済ませ、`reuseMode:=True`にすると、このプロシージャを実行するたびに、新規タブが湧き出します
    b.DisconnectCDP
End Sub

'***************************************************************************************************
'* 機能　　：このExcelで起動中のWebView2を乗っ取って、新規タブからスクレイピング操作を開始します
'---------------------------------------------------------------------------------------------------
'* 詳細説明：・Excelの一部の操作はWebView2が動いてます。この仕様を利用して、デバッグポートを開けてそこから制御を行います
'            ・ここからの制御の場合、「RemoteDebuggingAllowed」のポリシー規制をスルー出来るようです
'
'* 注意事項：・VBEからの起動では失敗します。ワークシート上にある図形に「マクロの登録」でこのプロシージャを登録して、その図形から起動しないと機能しません
'            ・裏技チックのため、いつか使えなくなるかもしれません
'            ・起動に失敗する場合は、該当のWebView2プロセスをKillして下さい
'            ・既存タブではURL遷移に制限があるため、新しいタブを生成しそこからスクレイピングを始めれば今まで通りのスクレイピングが可能です
'***************************************************************************************************
Sub OpenExcelWebView2()
    '1. デバッグ用のポートをOpen
    Dim HelpWebView2 As CDPCoreViaWebSocket: Set HelpWebView2 = New CDPCoreViaWebSocket
    HelpWebView2.EnsureWebView2DebugPort = 9222

    '2. Helpを開いて、疑似的にWebView2を始動させる
    CommandBars.ExecuteMso "Help"

    '3. 設定セルから、ユーザ名を取得
    Dim UserName As String
    UserName = ShSetting01_StartBrowser.CurrentUserName

    '4. 指定のWebSocketForCDPへ接続
    Debug.Print HelpWebView2.AutoConnectBrowserCDP(UserName)

    '5. WebSocketモードとして適用
    ReattachOptions.Set_WebSocketMode(HelpWebView2) = UserName

    '6. 再接続情報を`reattach`メソッドに渡す
    Dim b As New CDPBrowser
    b.reattach ReattachOptions

    '7. 新しいタブに接続
    Dim t As CDPContext
    Set t = b.newTab(setMain:=True)

    '8. ページ遷移
    t.navigate "https://www.youtube.com/@humboldtpenguin2619"

    '9. WebSocketから切断
    b.DisconnectCDP
    HelpWebView2.EnsureWebView2DebugPort = -1
End Sub
