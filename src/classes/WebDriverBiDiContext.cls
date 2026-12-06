VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "WebDriverBiDiContext"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'==============================================================================================================
'           WebDriverBiDi制御のうち、Context(タブ等)操作としてのメソッドやパラメータ運用を行います
'               必要最低限のメソッドを提供しますが実際の送信は、`WebDriverBiDiMode`側で行います
'==============================================================================================================
Option Explicit



'***************************************************************************************************
'                                   ■■■ 各種定数 ■■■
'***************************************************************************************************
Private Const ThisClassName As String = "WebDriverBiDiContext" 'ログのトレース用



'***************************************************************************************************
'                                 ■■■ 各種クラス変数 ■■■
'***************************************************************************************************
'WebDriverBiDi全体制御用クラスオブジェクト
Private WithEvents m_BiDiCore   As WebDriverBiDiCore    'イベント受け取りオブジェクト
Attribute m_BiDiCore.VB_VarHelpID = -1
Private m_BiDiMode              As WebDriverBiDiMode    'BiDi全体

'各種ステータス
Private Type browsingContextInfo
    context          As String   '現在、制御中のContext(タブ)パラメーター
    Url              As String   '現時点でのURL
    contextDestroyed As Boolean  'お亡くなりサイン
    ReadState        As ReadyState   'ページの読み込み状況(document.readyState相当)
End Type
Private InfoList As browsingContextInfo

'その他
Private lastExceptionDetailsJS  As BiDiCDPJConv 'JavaScript実行時の最後のエラー情報(Node情報方式)
Private m_LogID              As String     'ログ識別ID



'***************************************************************************************************
'                              ■■■ ブラウザ起動関連処理 ■■■
'***************************************************************************************************
'* 機能　　：ブラウザに対する所定の起動引数をつけて、WebDriverBiDiとして、起動させ、非同期イベント：`browsingContext.contextCreated`を利用した初回タブ接続処理を行います
'---------------------------------------------------------------------------------------------------
'* 引数　　：caps   ブラウザ起動時のオプション設定オブジェクト。ワンショットで、最終的に`Nothing`になります
'***************************************************************************************************
Public Sub OpenBrowserAndConnectTab(caps As BrowserCapabilities)
    '1. プロトコルコアオブジェクトを受けとる
    Set m_BiDiCore = caps.ClsGet_WebDriverBiDiCore

    '2. ブラウザ起動前の一部設定の反映
    caps.ClsSet_SplashScreenMode = True    'レースコンディション対策としてスプラッシュ画面モードにしておく

    '3. 起動後に使う設定値を確保
    Dim FirstURL As String: FirstURL = caps.Set_StartURL

    '4. WebDriverBiDi としてブラウザを起動させ、`Session`を確立
    Dim InitURL As String
    Set m_BiDiMode = New WebDriverBiDiMode
    InitURL = m_BiDiMode.OpenBrowser(caps)

    '5. Complete initialization ------------------------------------------------------
    InitAttachToContext InitURL                     'Find and attach the newly open Session ID
    m_BiDiMode.serializeMainTab = InfoList.context  'Excelのテーブルにメインコンテキストとして記録させる
    '------------------------------------------------------------------------------

    '6. Make sure the page is fully loaded for inAppMode ------------------------------------------------------------------------------------
    If LenB(FirstURL) Then navigate FirstURL
    '-------------------------------------------------------------------------------------------------------------------------------------

End Sub

'***************************************************************************************************
'* 機能　　：初回の`browsingContext.contextCreated`にある`context`を取り出します
'***************************************************************************************************
Private Sub InitAttachToContext(InitURL As String)
    Const FromProcedureName As String = ThisClassName & ".InitAttachToContext"


    '1. 'browsingContext.contextCreated`を収集できるように初期化
    Dim FirstTabs As Collection
    Set FirstTabs = New Collection                  '箱を用意して
    Set m_BiDiMode.RunCollect_InfoList = FirstTabs  'それを、ブラウザに渡して
    m_BiDiMode.EnableDiscoverContexts = True        '購読開始
    printMsg info_, "Now looking for the browser window", FromProcedureName

    '2. 初回購読は直ぐに、`browsingContext.contextCreated`が来るので、それを拝見
    Dim result
    Dim boolFound As Boolean, FirstTab As BiDiCDPJConv
    For Each result In FirstTabs
        '2-1. Jsonパース処理
        Set FirstTab = BiDiCDPJConv.Parse(CStr(result)).NodeKey("params")

        '2-2. URL検索で、目的のページを見つける
        '※Tree情報となってるがTOP層(普段目にするタブとして)の接続しか考慮しないことにする
        If IsNull(FirstTab("parent")) And FirstTab("url") = InitURL Then
            With InfoList
                boolFound = True

                '必要な制御パラメーターを付与し、抜ける
                .context = FirstTab.StringKey("context")
                .Url = FirstTab("url")
            End With
            Exit For
        End If
    Next

    '3. `context`が取れてない場合は停止
    If boolFound Then
        printMsg info_, "I was able to obtain a valid `context` from `browsingContext.contextCreated`. → " & InfoList.context, FromProcedureName
    Else
        printMsg ERROR_, "A valid `context` could not be obtained from `browsingContext.contextCreated`.", FromProcedureName, doRaiseError:=True
    End If

    '4. 後始末
    Set m_BiDiMode.RunCollect_InfoList = Nothing

End Sub



'***************************************************************************************************
'                               ■■■ 再接続処理系 ■■■
'***************************************************************************************************
'* 機能　　：Excelテーブルにある既存のBiDi-contextタブ情報を利用して、再接続を試みます
'* 引数　　：reattachInfo               リアタッチ系のオプションオブジェクト
'---------------------------------------------------------------------------------------------------
'* 注意事項：・パイプが生きてない場合は、このメソッドから再開できません
'            ・`sessionCapabilitiesRequest`は、新規に`BiDi-CDP Mapper`が起動された時のみ適用されます
'***************************************************************************************************
Public Function reattach(reattachInfo As ReattachOptions) As Boolean
    Const FromProcedureName As String = ThisClassName & ".reattach"

    '1. プロトコルコアオブジェクトを受けとる
    Set m_BiDiCore = reattachInfo.ClsGet_WebDriverBiDiCore

    '2. 識別名称に紐づく「BiDi-CDP Mapper」への再接続処理
    Set m_BiDiMode = New WebDriverBiDiMode
    m_BiDiMode.reattach reattachInfo

    '3. タブ情報を再セット
    InfoList.context = m_BiDiMode.serializeMainTab

    '4. 生存確認
    Dim BiDiparams As New Dictionary, BiDiResult As BiDiCDPJConv
    BiDiparams.Add "root", InfoList.context
    BiDiparams.Add "maxDepth", 0
    Set BiDiResult = m_BiDiMode.ExecuteBiDi("browsingContext.getTree", BiDiparams, False)

    '5. 判定
    If BiDiResult Is Nothing Then
        '6. エラーログを出す
        printMsg ERROR_, "Failed to reattach to Previous BiDi-context.", FromProcedureName: Exit Function
        reattach = False
    Else
        '6. 購読処理
        m_BiDiMode.EnableDiscoverContexts = True
        reattach = True
    End If
End Function



'***************************************************************************************************
'                              ■■■ BiDi非同期イベント関連 ■■■
'***************************************************************************************************
'* 機能　　：BiDiの非同期イベント
'---------------------------------------------------------------------------------------------------
'* 機能説明：`Context`の生存確認に使います
'***************************************************************************************************
Private Sub m_BiDiCore_detectionBiDiEvent(methodName As String, RawJson As String)
    Const FromProcedureName As String = ThisClassName & ".m_BiDiCore_detectionBiDiEvent"


    '------------------ この`Context`のステータスの更新を行います ------------------
    Dim BiDiEventNode As BiDiCDPJConv
    Select Case methodName
        '------------------ `Context`自体の生存ステータス ------------------
        '`context`が消えた
        Case "browsingContext.contextDestroyed"
            '1. 自分の`context`か確認し、そうであれば、フラグ更新
            Set BiDiEventNode = BiDiCDPJConv.Parse(RawJson).NodeKey("params")
            If BiDiEventNode.StringKey("context") = InfoList.context Then InfoList.contextDestroyed = True: printMsg ERROR_, "The tab has been closed. This Class object is no longer usable. Please discard it.", FromProcedureName


        '------------------ `Context`のページ読み込み状況 ------------------
        Case "browsingContext.navigationStarted"
            '※CDPと違いこちらは、1遷移1回
            Set BiDiEventNode = BiDiCDPJConv.Parse(RawJson).NodeKey("params")
            If BiDiEventNode.StringKey("context") = InfoList.context Then InfoList.ReadState = isLoading

        Case "browsingContext.domContentLoaded"
            Set BiDiEventNode = BiDiCDPJConv.Parse(RawJson).NodeKey("params")
            If BiDiEventNode.StringKey("context") = InfoList.context Then InfoList.ReadState = isInteractive

        Case "browsingContext.load"
            Set BiDiEventNode = BiDiCDPJConv.Parse(RawJson).NodeKey("params")
            If BiDiEventNode.StringKey("context") = InfoList.context Then InfoList.ReadState = isComplete

    End Select
End Sub



'***************************************************************************************************
'                              ■■■ BiDicommand操作関連 ■■■
'***************************************************************************************************
'* 機能　　：BiDiコマンドの送信 (同期)
'---------------------------------------------------------------------------------------------------
'* 引数　　：methodName    メソッド名 (例: "browsingContext.navigate")
'*           params        引数を持ったDictionary (省略時、`context`の付与)
'*           StopBiDiError 実行失敗時に`Err.Raise`で停止し、以降の処理を止めるか
'
'* 返値    ：ブラウザから返却されたBiDi結果 (パースされたDictionary)    ※失敗時は`Nothing`
'---------------------------------------------------------------------------------------------------
'* 機能説明：`params`に、`context`を付け足した上で実行されます
'***************************************************************************************************
Public Function ExecuteBiDi(methodName As String, Optional params As Dictionary, Optional StopBiDiError As Boolean = True) As BiDiCDPJConv
    '`context`情報の追加
    If params Is Nothing Then Set params = New Dictionary
    params.Add "context", InfoList.context

    '実行
    Set ExecuteBiDi = m_BiDiMode.ExecuteBiDi(methodName, params, StopBiDiError)
End Function

'***************************************************************************************************
'* 機能　　：BiDiコマンドの送信 (非同期)
'---------------------------------------------------------------------------------------------------
'* 引数　　：methodName    メソッド名 (例: "browsingContext.navigate")
'*           params        引数を持ったDictionary (省略時、`context`の付与)
'*           StopError     内部エラーで停止し、以降の処理を止めるか
'
'* 返値    ：送信したメッセージの ID    ※API失敗時は0で、成功時は1以上です。
'---------------------------------------------------------------------------------------------------
'* 機能説明：`params`に、`context`を付け足した上で実行し、結果の待機は行いません。
'***************************************************************************************************
Public Function ExecuteBiDiAsync(methodName As String, Optional params As Dictionary, Optional StopError As Boolean = True) As Long
    '`context`情報の追加
    If params Is Nothing Then Set params = New Dictionary
    params.Add "context", InfoList.context

    '実行
    ExecuteBiDiAsync = m_BiDiMode.ExecuteBiDiAsync(methodName, params, StopError)
End Function

'***************************************************************************************************
'* 機能　　：BiDiコマンド、`session.subscribe/unsubscribe`を実行します
'---------------------------------------------------------------------------------------------------
'* SET引数 ：`events`に渡すCollection変数
'     引数 ：subscribe  `True` :`session.subscribe`として実行   ※既定
'                       `False`:`session.unsubscribe`として実行
'---------------------------------------------------------------------------------------------------
'* 注意事項：ここでの実行の場合は、context単位となります
'***************************************************************************************************
Property Set SubscribeBiDiEvent(Optional subscribe As Boolean = True, events As Collection)
    'paramsに格納
    Dim params As New Dictionary
    params.Add "events", events

    '実行
    ExecuteBiDi IIf(subscribe, "session.subscribe", "session.unsubscribe"), params, False
End Property

'***************************************************************************************************
'* 機能　　：BiDiコマンド、`session.subscribe/unsubscribe`を実行します
'---------------------------------------------------------------------------------------------------
'* LET引数 ：`events`に渡す1次元配列 or 文字列
'     引数 ：subscribe  `True` :`session.subscribe`として実行   ※既定
'                       `False`:`session.unsubscribe`として実行
'---------------------------------------------------------------------------------------------------
'* 注意事項：何を購読中かは、ここでは管理しません
'***************************************************************************************************
Property Let SubscribeBiDiEvent(Optional subscribe As Boolean = True, events)
    'paramsに格納
    Dim params As New Dictionary
    params.Add "events", IIf(IsArray(events), events, Array(events))

    '実行
    ExecuteBiDi IIf(subscribe, "session.subscribe", "session.unsubscribe"), params, False
End Property



'***************************************************************************************************
'                              ■■■ JavaScript コア機能 ■■■
'***************************************************************************************************
'* 機能　　：記述したJavaScriptをブラウザ内で実行します。JavaScript版低レベル操作としての位置付けです。
'            Webスクレイピングに関わる引数は全て設けています。
'---------------------------------------------------------------------------------------------------
'* 返り値　：value属性の中身を評価して、Variant型で返却。実行したJavaScriptコード、引数:Ownership や、IFEXCEPTION に依存します。
'* 引数　　：strString                      実行したいJavaScriptコードそのもの。`As Is`として実行されます。※ほとんどのエスケープ処理は、`WebJsonConverter`が担うため、ここでわざわざ手動エスケープの記述は必要ありません。
'
'            scriptSharedId                 実行の基準`script.SharedId`を指定します。これを指定すると`script.callFunction`として優先実行されます。
'
'            objectArguments                これを指定すると`script.callFunction`として優先実行されます。
'                                           予め、呼び出し側にて`Collection` OR `Array(... , ...)` OR `hoge(0) as Dictionary(Dictionary型 1次元配列)`で組み立てて渡してください。なお、後者ほどパフォーマンスが向上します
'                                           参考となる組み立て手法：https://w3c.github.io/webdriver-bidi/#cddl-type-scriptlocalvalue
'
'            IFEXCEPTION                    JavaScript実行中に「例外（Exception）」が発生した場合の代替値を指定します。名前の通り、IFERROR関数チックに使えます。
'            RealmTarget                    `iframe`内で、JavaScript実行をしたいときに指定します。
'
'            Ownership                      True ：script.ResultOwnership = "root"として扱い、type:"object" 等の場合は、`{"handle": "-4985739485.1.3"}`にある`-4985739485.1.3`というブラウザ内変数名的なものとして返えります。`objectArguments`で`{"handle": ...}`として指定すると、再度`jsEval`で利用できます。※nodeの場合は、`script.SharedId`が優先して返ります「このJSコードは`SET`で...」という意識は不要です。
'                                           False：script.ResultOwnership = "none"として扱い、type:"object" 等の場合でも、`value`で受け取れるように試みます。実行コードによっては、`BiDiCDPJConv.cls`形式で返されるため、`SET`で受け取る必要があります。なお、空のオブジェクトで返る場合は、対応してないデータ型の可能性があるためその際は、`True`に切り替えてください。
'
'            awaitPromise                   True ：JavaScriptそのものの実行結果が非同期処理であっても、処理が終わるまで待ってから結果を返すことができます
'                                           False：JavaScriptそのものの実行結果が非同期処理の場合、結果を待たずに続行されます
'
'            userActivation                 True ：ページを「ユーザーがクリックやキー入力をした直後」の状態(user activation)にしてから実行します。ファイル選択ダイアログやポップアップなど、ユーザー操作が要る機能で必要です
'                                           False：特に施しません
'                                           ※Chromiumでは、CDPの`userGesture`と同じ動きです。詳しくは`CDPContext.jsEval`の`userGesture`の説明を参照
'
'            serializationOptions           意地でも、type:"object" 等となっても、`value`で受け取れるように、細かい調整をします。予め、呼び出し側にてDictionaryを組み立てて渡してください。
'
'            returnByDetails                True ：専用のJavaScript実行結果関連情報Classオブジェトとして返却します。`script.RemoteValue`内のパラメーターとして呼ぶ必要がありますが、より詳細なパラメータ情報に`Get`として、アクセスしやすくします
'                                           False：基本は、`script.RemoteValue - value`のみ返却し、優先順位に応じて最適な値を返します。VarType等である程度のJavaScript結果の型判定が可能です(既定)
'                                           ※`RunAsyncBiDi:=True`時は無視されます
'
'            RunAsyncBiDi                   True ：結果を待たないBiDiで実行します。実行時のIDが返却されます。主に、「この操作、`alert`関数が発動するな...」という場面で使用します。
'                                           False：結果を待つCDPで実行します。基本はこれでOK
'
'            StopException                  `True`で、JavaScriptコード内で例外が起こった場合、Err.Raiseで止まります。基本は、開発時のみ使用する想定です
'            StopBiDiError                  `True`で、BiDiエラー時、エラーで停止します
'---------------------------------------------------------------------------------------------------
'* 機能説明：This function commands the attached browser instance to execute a Javascript expression to perform required tasks.
'            Note: the original function has a bool retry variable which was removed for simplicity.
'            Added dbgMsg to read debug line on the go when needed.
'
'* 注意事項：・利用時は、「名前付き引数`xxx:=yyy`」として運用することをお勧めします
'            ・JavaScript実行中の例外確認は、「IsError関数」で判断してください。詳細の確認は、`LastJavaScriptException`プロパティで確認できます。「IsError関数」での確認が面倒なら、引数`IFEXCEPTION`を活用してください。
'            ・`Ownership:=true` の場合は、SET or LET で受け取る意識が必要になります。結果によって、`SET`or`LET`が変わって静的にできない場合は、Array関数で一旦受け止めて、VarType(hoge(0))で`SET`or`LET`判定することも可能です
'
'            ・「このJavaScriptコードの場合は、こういう返り値が来るな」といった知識がないと、返り値に困惑します。
'               開発時は、デバッグログを活用した試行錯誤をすることをお勧めします。
'
'            ・`scriptSharedId`や`objectArguments`を指定する`script.callFunction`方式の場合は、`JavaScriptStr`を 「function() { this... }」 形式で記述する必要があります
'            ・`scriptSharedId`はCDPの`ObjectID`と違い、要素操作専用です。要素以外の操作をしたい場合は、`objectArguments`側で`script.Handle`を手動で指定してください
'
'            ・実行したJavaScriptコードの結果が、プリミティブ型の場合、`Ownership`の設定問わずそのプリミティブ型の中身が返ります。
'              常に`script.SharedId`/`script.Handle`で返したい場合は、JavaScriptコードそのものを工夫する必要があります。
'
'            ・JavaScriptの場合、例外を利用した処理が多々あるため、運用時は`StopException`を省略しておくことを推奨します
'            ・BiDi実行自体のエラーキャッチは常に`True`となります
'            ・`IFEXCEPTION`はあくまでも、「例外」時のみ機能します。JavaScript自体は成功してるけど、結果がエラーの場合はISERROR関数で対処する必要があります。
'---------------------------------------------------------------------------------------------------
'* 参考URL ：https://w3c.github.io/webdriver-bidi/#command-script-evaluate
'***************************************************************************************************
Public Function jsEval(JavaScriptStr As String, Optional scriptSharedId As String, Optional objectArguments As Variant, Optional IFEXCEPTION As Variant, _
                       Optional RealmTarget As String, _
                       Optional Ownership As Boolean, _
                       Optional awaitPromise As Boolean, _
                       Optional userActivation As Boolean, _
                       Optional serializationOptions As Dictionary, _
                       Optional returnByDetails As Boolean, _
                       Optional RunAsyncBiDi As Boolean, _
                       Optional StopException As Boolean, _
                       Optional StopBiDiError As Boolean = True) As Variant
    Const FromProcedureName As String = ThisClassName & ".jsEval"

    Dim scriptEvaluateResult As BiDiCDPJConv
    Dim BiDiCommand  As New Dictionary
    Dim BiDiparams   As New Dictionary, scriptTarget As New Dictionary


    'Construct message for sending ----------------------------------------------------------
    '`callFunction`か`evaluate`を決める判定に入ります
    Dim UseJsMethod As String

    ' 【パターン1】特定の要素を操作する場合
    Dim RemoteReference As New Dictionary
    If StrPtr(scriptSharedId) Then
        UseJsMethod = "script.callFunction"

        '必要なパラメーターをセット
        BiDiparams.Add "functionDeclaration", JavaScriptStr
        If Not IsMissing(objectArguments) Then BiDiparams.Add "arguments", objectArguments  '引数があったら適用しておく

        '型情報をセットして、変数名に紐づし、基準をセット
        RemoteReference.Add "sharedId", scriptSharedId: BiDiparams.Add "this", RemoteReference

    ' 【パターン2】要素指定はないが、安全に引数(arguments)を渡したい場合
    ElseIf Not IsMissing(objectArguments) Then
        UseJsMethod = "script.callFunction"

        '必要なパラメーターをセット
        BiDiparams.Add "functionDeclaration", JavaScriptStr
        BiDiparams.Add "arguments", objectArguments

    ' 【パターン3】引数も要素指定もない、ただのコード実行
    Else
        ' 最もシンプルな evaluate を使う
        UseJsMethod = "script.evaluate"

        '必要なパラメーターをセット
        BiDiparams.Add "expression", JavaScriptStr
    End If

    '以降は、共通設定を施す
    If StrPtr(RealmTarget) Then scriptTarget.Add "realm", RealmTarget Else scriptTarget.Add "context", InfoList.context
    BiDiparams.Add "target", scriptTarget
    BiDiparams.Add "awaitPromise", awaitPromise

    '文字数節約により、IF文をかます
    If Ownership Then BiDiparams.Add "resultOwnership", "root"
    If Not serializationOptions Is Nothing Then BiDiparams.Add "serializationOptions", serializationOptions
    If userActivation Then BiDiparams.Add "userActivation", userActivation
    '----------------------------------------------------------------------------------------


    'Send and check BiDiResult -------------------------------------------------------------------------------------------
    '引数に応じて、BiDi自体を同期/非同期で実行し、分岐します
    If RunAsyncBiDi Then
        '非同期の場合は、実行IDを返して、即抜け
        jsEval = m_BiDiMode.ExecuteBiDiAsync(UseJsMethod, BiDiparams, StopBiDiError)
        Exit Function
    Else
        'BiDiエラー判定
        Set scriptEvaluateResult = m_BiDiMode.ExecuteBiDi(UseJsMethod, BiDiparams, StopBiDiError)
        If scriptEvaluateResult Is Nothing Then
            '「機能しないコマンド」という意味合いでエラー返却
            jsEval = CVErr(xlErrNA)
            Exit Function
        End If
    End If
    '----------------------------------------------------------------------------------------


    'JavaScript実行結果部分の解析を委託 -------------------------------------------------------------------------------------------
    Dim JsAnalysis As JsEvalResult
    If returnByDetails Then Set JsAnalysis = New JsEvalResult Else Set JsAnalysis = JsEvalResult    '引数に応じて新規オブジェクトするか使い回すかをする
    JsAnalysis.InitForReturnObject False, scriptEvaluateResult, IFEXCEPTION, JavaScriptStr          '※`IFEXCEPTION`は`Variant`なので、省略情報も引き継げるので、IF分岐せず直接代入

    '例外（JS側のエラー）が発生していないかチェックし、あったら、ログを表示し、抜けます
    Dim strLogValue As String
    If JsAnalysis.isException Then
        '最後の詳細例外情報を記録
        Set lastExceptionDetailsJS = JsAnalysis.rawException

        '実行したJavaScriptコードの改行を消して、長すぎる場合はカットする（整形）
        strLogValue = LogFormat(JavaScriptStr, 100)

        '例外による`Err.Raise`で止めるか？
        If StopException Then
            '`StopException`が有効の場合は、ログ表示用に、詳細の方を文字列化
            Dim exceptionDetails As String: exceptionDetails = lastExceptionDetailsJS.Stringify
            printMsg ERROR_, "An exception occurred while executing JavaScript: " & strLogValue & vbCrLf & vbCrLf & "<exceptionDetails>" & vbCrLf & exceptionDetails, FromProcedureName, doRaiseError:=True
        Else
            '`StopException`が無効の場合は、簡易部分の例外内容を出す
            printMsg WARN_, "ExceptionDescription: " & JsAnalysis.ExceptionText, FromProcedureName

            '詳細モードの場合は一律、専用オブジェクトとして返却し、抜けます
            If returnByDetails Then Set jsEval = JsAnalysis: Exit Function

            '返り値判定
            If IsMissing(IFEXCEPTION) Then
                '省略時は、エラー型として返します。https://learn.microsoft.com/ja-jp/office/vba/excel/Concepts/Cells-and-Ranges/cell-error-values
                '※例外の種類は一律「#VALUE!」扱いとします。あくまでも「JavaScript実行中に例外が起きた」という目印として判断してください
                jsEval = CVErr(xlErrValue)
                printMsg WARN_, "An exception occurred while executing JavaScript: " & strLogValue & "　It was returned as an error type.", FromProcedureName
            Else
                '引数:IFEXCEPTION が指定されてる場合はそっちを優先して返します
                If IsObject(IFEXCEPTION) Then Set jsEval = IFEXCEPTION Else jsEval = IFEXCEPTION
                printMsg WARN_, "An exception occurred while executing JavaScript: " & strLogValue & "　The argument `IFEXCEPTION` was specified, so it was returned.", FromProcedureName
            End If
        End If

        Exit Function
    End If

    'If the return type has a specific type we can return the result -------------------------------------------
    If returnByDetails Then
        '詳細モードの場合は、先ほどの結果オブジェクトを渡して、抜ける
        Set jsEval = JsAnalysis
        Exit Function
    Else
        If JsAnalysis.ResultTypeForVBA = vbObject Then Set jsEval = JsAnalysis.value Else jsEval = JsAnalysis.value
    End If
    '-----------------------------------------------------------------------------------------------------------

    'Output to Immediate Window if enabled -------------------------------------------------------------------
    ' VarTypeを使って型ごとにログ用の文字列を作る
    '※primitive values の場合は、結果値も付ける
    Select Case VarType(jsEval)
        Case vbDouble
            strLogValue = "[Double] " & jsEval

        Case vbString
            strLogValue = "[String] " & jsEval

        Case vbBoolean
            strLogValue = "[Boolean] " & jsEval

        Case vbDate
            strLogValue = "[Date] " & jsEval

        Case Else
            strLogValue = "[" & TypeName(jsEval) & "]"
    End Select

    'JavaScriptコードの実行結果の改行を消して、長すぎる場合はカットする（整形）
    strLogValue = LogFormat(strLogValue, 200)

    ' 最終的なデバッグ出力　※実行scriptも、100文字以内にしておく
    printMsg Debug_, "Script executed: " & LogFormat(JavaScriptStr, 100) & " | Returned: " & strLogValue, FromProcedureName
   '---------------------------------------------------------------------------------------------------------

End Function

'***************************************************************************************************
'* 機能　　：ログメッセージ用に整形を行います
'---------------------------------------------------------------------------------------------------
'* 引数　　：logMes     整形したいログメッセージ
'            lengthMes  メインメッセージの上限文字数
'
'* 返り値　：lengthMes を超える場合　：「[上限文字数までのメッセージ内容]...  (Total: [文字数] chars)」。例：neko!umineko!ki... (Total: 1000 chars)
'                      を超えない場合：基本、logMes のまんまですが、改行コードは半角スペースに変換します。
'---------------------------------------------------------------------------------------------------
'* 詳細説明：下記の整形を行います
'            ・改行コードを半角スペースに変換
'            ・`lengthMes`を超える文字数が来たら、合計文字数情報を付与して、返却
'
'* 注意事項：`lengthMes`が長すぎると、一部の箇所で使用する際、エラーになることがあります。
'            ・`Err.Raise`の`description`に長文を渡すと、「スタック領域不足」エラーになります
'***************************************************************************************************
Private Function LogFormat(ByVal logMes As String, lengthMes As Long) As String
    '1. 改行コードを半角スペースに置換
    logMes = Replace(logMes, vbNewLine, " ")

    '2. 指定文字数オーバーの場合はカットし、カット前の文字数情報を付与して返却
    Dim originalLength As Long: originalLength = Len(logMes)
    If originalLength > lengthMes Then LogFormat = Left(logMes, lengthMes) & "... (Total: " & originalLength & " chars)" Else LogFormat = logMes
End Function



'***************************************************************************************************
'                           ■■■ 各種BiDiヘルパーコマンド ■■■
'***************************************************************************************************
'* 機能　　：URL遷移を行います
'---------------------------------------------------------------------------------------------------
'* 機能説明：`till:=Nowait`で行うとBiDi非同期実行で、"browsingContext.navigate"が行われます
'***************************************************************************************************
Public Sub navigate(strURL As String, Optional till As ReadyState = isComplete)
    '1. 遷移前の待機状況リセット
    ResetWaitState

    '2. 待機モードの設定
    '※`document.readyState`と違う値のため独自のSelect CaseとしてBiDiと辻褄を合わす
    Dim targetState As String
    Select Case till
        Case ReadyState.isLoading:      targetState = "none"
        Case ReadyState.isInteractive:  targetState = "interactive"
        Case ReadyState.isComplete:     targetState = "complete"
    End Select

    '3. パラメーター組み立て
    Dim BiDiparams As New Dictionary
    BiDiparams.Add "url", strURL
    If till > ReadyState.Nowait Then BiDiparams.Add "wait", targetState

    '4. 実行
    If till = ReadyState.Nowait Then ExecuteBiDiAsync "browsingContext.navigate", BiDiparams Else ExecuteBiDi "browsingContext.navigate", BiDiparams
End Sub



'***************************************************************************************************
'                               ■■■ 簡易待機系メソッド ■■■
'***************************************************************************************************
'* 機能　　：一般的な待機、`document.readyState`を利用した待機です
'---------------------------------------------------------------------------------------------------
'* 引数　　：till   候補は、`document.readyState`で得れる3種類と同じです。これで、どの辺まで待機するか指定します
'---------------------------------------------------------------------------------------------------
'* 機能説明：Wait until browser reaches a specific state. Default is until it fully loads ("complete")
'            Possible states:  loading / interactive / complete
'            Complete state is preferable when certain information is only showed when fully loaded.
'            Otherwise, an interactive state is good enough and can potentially save a lot of wait time.
'            However, do note that some web apps only fully displays elements at complete readystate.
'            To read ReadyState on the go, set the dbgState to True to print the state to the Immediate Window
'            Original Name: waitCompletion
'
'* 注意事項：・「InfoList.ReadState」とは独立します
'            ・`NoWait`も使えますが意味を成しません
'---------------------------------------------------------------------------------------------------
'* 更新履歴： 26/04/23 - Enhanced 'till' to Enum type for ease of use
'             - Added exit for targetState = interactive in case CDP misses the state change
'
'             26/09/15 - 数値変換させて大小で比較するようにする
'***************************************************************************************************
Public Sub Wait(Optional till As ReadyState = isComplete)
    Const FromProcedureName As String = ThisClassName & ".WaitReadyState"


    '1. ループで毎回、訊きに行く
    Dim readyStateStr       As String
    Dim CurrentReadyState   As ReadyState
    Do Until CurrentReadyState >= till
        '1-1. 今の読み込み状況をチェック
        readyStateStr = jsEval("document.readyState")
        printMsg Debug_, "Current ReadyState: " & readyStateStr, FromProcedureName  'option to print ReadyState info during iteration

        '1-2. 値に変換
        CurrentReadyState = CDPHelpers.StringToEnumReadyState(readyStateStr)

        '1-3. クールタイム
        If CurrentReadyState < till Then CDPHelpers.Sleep 0.1                       'reduce sleep will speed up but will cost cpu power
    Loop

    '2. 待機成功を伝える
    printMsg info_, "Wait '" & readyStateStr & "' satisfied", FromProcedureName

End Sub

'***************************************************************************************************
'* 機能　　：`browsingContext`イベントを活用したシンプルな読み込み待機を行います
'---------------------------------------------------------------------------------------------------
'* 引数　　：WaitMode   候補は、`document.readyState`で得れる3種類と同じです。これで、どの辺まで待機するか指定します
'            WaitCount  どの頻度まで待機させるか？サイトによっては、1以外がいい場合があります
'            waitError  タイムアウトになったら、エラーで止めるか？
'* 返値    ：引数で渡した所まで待機できたか？
'---------------------------------------------------------------------------------------------------
'* 詳細説明：JavaScriptの`document.readyState`を`browsingContext`イベントとして再現した物です
'            こちらからわざわざ訊きに行くのではなく、ブラウザ側から来る非同期イベントから状態を監視します
'* 注意事項：・これを使用する前に後述の「ResetWaitState」を使用して、読み込み状況をリセットする必要があります
'            ・タイムアウトは、「Let TimeOutSecond」に依存します
'            ・SPA待機には対応しません
'            ・`Nowait`でも一応機能しますが、意味を成しません
'***************************************************************************************************
Public Function WaitEvents(Optional WaitMode As ReadyState = isComplete, Optional WaitError As Boolean = True) As Boolean
    Const FromProcedureName As String = ThisClassName & ".WaitEvents"


    '1. 今の経過時間を記録
    Dim timerStart As Double: timerStart = CDPHelpers.TimerCounter

    '2. イベントを取り出して、指定の読み込み状況になるまでループ
    '※既に条件を満たしてる場合は、下記のループは通りません
    Do Until InfoList.ReadState >= WaitMode Or CDPHelpers.TimerCounter - timerStart > m_BiDiMode.TimeOutSecond * 1000
        '2-1. イベントを取り出す
        m_BiDiMode.TakeEvents  '※内部にて`DoEvents`が走ります
        printMsg Trace_, "Waiting... Current waiting value: " & CDPHelpers.EnumToStringReadyState(InfoList.ReadState), FromProcedureName
    Loop

    '3. 最終結果を返す
    WaitEvents = (InfoList.ReadState >= WaitMode)

    '4. 指定の待機値まで待機出来ず、エラーStopなら止める
    If WaitEvents Then
        printMsg info_, "Standby successfully completed > " & CDPHelpers.EnumToStringReadyState(InfoList.ReadState), FromProcedureName
    Else
        printMsg ERROR_, "We were unable to confirm the designated waiting period. Waiting time requested by the user: " & CDPHelpers.EnumToStringReadyState(WaitMode) & ". Current waiting value: " & CDPHelpers.EnumToStringReadyState(InfoList.ReadState), FromProcedureName, doRaiseError:=WaitError
    End If

End Function

'***************************************************************************************************
'* 機能　　：`browsingContext`イベント or `document.readyState`を活用したシンプルな読み込み待機を行う前の待機状況のリセットを行います
'***************************************************************************************************
Public Sub ResetWaitState()
    Const FromProcedureName As String = ThisClassName & ".ResetWaitState"


    'リセットして、ログ表示
    InfoList.ReadState = 0
    printMsg Debug_, "The loading status has been reset.", FromProcedureName
End Sub

'***************************************************************************************************
'* 機能　　：ページ読み込み状況を返します
'---------------------------------------------------------------------------------------------------
'* 引数　　：refresh    `True`で、JavaScriptで情報を更新の上、返却します
'***************************************************************************************************
Property Get PageReadyState(Optional refresh As Boolean) As ReadyState
    If refresh Then
        '1. 今の読み込み状況をチェック
        Dim readyStateStr As String
        readyStateStr = jsEval("document.readyState")

        '2. 値に変換
        InfoList.ReadState = CDPHelpers.StringToEnumReadyState(readyStateStr)
    End If
    PageReadyState = InfoList.ReadState
End Property



'***************************************************************************************************
'                           ■■■ `WebDriverBiDiElement.cls`継承準備 ■■■
'***************************************************************************************************
'* 機能　　：ID属性値で要素を検索し、`WebDriverBiDiElement`として返却します
'---------------------------------------------------------------------------------------------------
'* 詳細説明：`CDPContext.getElementByID`のBiDi版です。返される`WebDriverBiDiElement`は、`Init`で初期化されます
'* 注意事項：`WebDriverBiDiElement`には、`getIFrame`(`WebDriverBiDiMode.getTab`を使用)と`GetShadowRoots`(`GetShadowRoot`を使用)がありません
'***************************************************************************************************
Public Function getElementByID(strID As String) As WebDriverBiDiElement
    Set getElementByID = SearchElement("document.getElementById(""" & strID & """)")
End Function

'***************************************************************************************************
'* 機能　　：XPathで要素を検索し、`WebDriverBiDiElement`として返却します
'---------------------------------------------------------------------------------------------------
'* 詳細説明：`CDPContext.getElementByXPath`のBiDi版です。XPathの書き方は、そちらの例を参照してください
'***************************************************************************************************
Public Function getElementByXPath(strXPath As String) As WebDriverBiDiElement
    'People normally get this wrong when using XPath
    If InStr(1, strXPath, "\") Then strXPath = Replace(strXPath, "\", "/")

    Set getElementByXPath = SearchElement("document.evaluate(""" & strXPath & """, document, null, XPathResult.FIRST_ORDERED_NODE_TYPE, null).singleNodeValue")
End Function

'***************************************************************************************************
'* 機能　　：XPathで要素を複数検索し、`WebDriverBiDiElement`のコレクションとして返却します
'---------------------------------------------------------------------------------------------------
'* 返り値  ：`WebDriverBiDiElement`が詰まったCollection。検索自体が失敗した場合は、`Nothing`
'* 注意事項：・コレクションのIndexは、1始まりです
'            ・複数検索の場合、返される`WebDriverBiDiElement.cls`でのポーリング関連のメソッドはご利用できません
'***************************************************************************************************
Public Function getElementsByXPath(strXPath As String) As Collection
    'People normally get this wrong when using XPath
    strXPath = Replace(strXPath, "\", "/")

    Set getElementsByXPath = SearchElements("document.evaluate(""" & strXPath & """, document, null, XPathResult.ORDERED_NODE_SNAPSHOT_TYPE, null)", _
                                            "function(c){ return c.snapshotLength }", _
                                            "function(c, n){ return c.snapshotItem(n) }")
End Function

'***************************************************************************************************
'* 機能　　：QuerySelectorで要素を検索し、`WebDriverBiDiElement`として返却します
'---------------------------------------------------------------------------------------------------
'* 詳細説明：`CDPContext.getElementByQuery`のBiDi版です。セレクターの書き方は、そちらの例を参照してください
'***************************************************************************************************
Public Function getElementByQuery(strQuery As String) As WebDriverBiDiElement
    Set getElementByQuery = SearchElement("document.querySelector(""" & strQuery & """)")
End Function

'***************************************************************************************************
'* 機能　　：QuerySelectorAllで要素を複数検索し、`WebDriverBiDiElement`のコレクションとして返却します
'---------------------------------------------------------------------------------------------------
'* 返り値  ：`WebDriverBiDiElement`が詰まったCollection。検索自体が失敗した場合は、`Nothing`
'* 注意事項：・コレクションのIndexは、1始まりです
'            ・複数検索の場合、返される`WebDriverBiDiElement.cls`でのポーリング関連のメソッドはご利用できません
'***************************************************************************************************
Public Function getElementsByQuery(strQuery As String) As Collection
    Set getElementsByQuery = SearchElements("document.querySelectorAll(""" & (strQuery) & """)", _
                                            "function(c){ return c.length }", _
                                            "function(c, n){ return c.item(n) }")
End Function

'***************************************************************************************************
'* 機能　　：単数検索の共通処理です。検索JavaScriptを実行し、結果を`WebDriverBiDiElement`に格納します
'---------------------------------------------------------------------------------------------------
'* 引数　　：SearchJS   検索JavaScript。`WebDriverBiDiElement.onExist`での再検索にも使われるため、引数なしで完結する式にしてください
'* 詳細説明：nodeは`Ownership`の指定なしでも`script.SharedId`が返るため、そのまま実行します。要素がない場合は`Null`が返るため、`vbNull`として格納されます
'***************************************************************************************************
Private Function SearchElement(SearchJS As String) As WebDriverBiDiElement
    '1. 検索実行
    Dim resultSearch As Variant
    resultSearch = jsEval(SearchJS)

    '2. 結果を判定。文字型なら、`script.SharedId`を確保
    Dim elementSharedId As String, JsResultVarType As VbVarType
    JsResultVarType = VarType(resultSearch)
    If JsResultVarType = vbString Then elementSharedId = resultSearch

    '3. 結果を`WebDriverBiDiElement.cls`に格納
    Set SearchElement = New WebDriverBiDiElement
    SearchElement.Init Me, m_BiDiCore, JsResultVarType, elementSharedId, SearchJS
End Function

'***************************************************************************************************
'* 機能　　：複数検索の共通処理です。検索JavaScriptで得たコレクションを1個ずつ`WebDriverBiDiElement`に格納します
'---------------------------------------------------------------------------------------------------
'* 引数　　：SearchJS   コレクション(NodeList/XPathResult等)を返す検索JavaScript
'            LengthJS   コレクションの要素数を返す`function(c){ return c... }`         ※`c`はコレクション
'            ItemJS     n番目の要素を返す`function(c, n){ return c...(n) }`           ※`c`はコレクション
'---------------------------------------------------------------------------------------------------
'* 詳細説明：コレクションはnodeではないため`script.SharedId`を持たず、`script.Handle`で受け取ります
'            `scriptSharedId`は要素専用のため、コレクションは`objectArguments`の第1引数として渡します
'***************************************************************************************************
Private Function SearchElements(SearchJS As String, LengthJS As String, ItemJS As String) As Collection
    '1. 検索実行
    Dim resultsSearch As Variant
    resultsSearch = jsEval(SearchJS, Ownership:=True)

    '2. 結果を判定。文字型なら、コレクションの`script.Handle`を確保。ない場合は、即抜け
    Dim collHandle As String
    If VarType(resultsSearch) = vbString Then collHandle = resultsSearch Else Exit Function

    '3. コレクションを引数として渡すための参照(`script.RemoteReference`)を用意
    Dim collRef As New Dictionary
    collRef.Add "handle", collHandle

    '4. 要素数を取得
    Set SearchElements = New Collection
    Dim length_ As Long, N As Long
    Dim lengthArgs(0) As Dictionary
    Set lengthArgs(0) = collRef
    length_ = jsEval(LengthJS, objectArguments:=lengthArgs)

    '5. 要素数分、ループで順次取得していく
    Dim tElement As WebDriverBiDiElement
    Dim itemArgs(1) As Dictionary, itemArg As Dictionary
    Dim itemResult As Variant, itemResultVarType As VbVarType
    Set itemArgs(0) = collRef
    For N = 0 To length_ - 1
        '5-1. `script.callFunction`に渡す引数(`script.LocalValue`形式)をセット
        Set itemArg = New Dictionary
        itemArg.Add "value", N: itemArg.Add "type", "number"
        Set itemArgs(1) = itemArg

        '5-2. 引数付きで実行　※nodeは`script.SharedId`で返る
        itemResult = jsEval(ItemJS, objectArguments:=itemArgs)

        '5-3. 念のため、有効な`script.SharedId`かチェックし、`WebDriverBiDiElement.cls`に格納
        itemResultVarType = VarType(itemResult)
        If itemResultVarType = vbString Then
            Set tElement = New WebDriverBiDiElement
            tElement.Init Me, m_BiDiCore, itemResultVarType, CStr(itemResult)
            SearchElements.Add tElement
        End If
    Next

    '6. 用済みとなったコレクションの`script.Handle`を非同期解放
    Dim paramsDisown As New Dictionary, scriptTarget As New Dictionary
    scriptTarget.Add "context", InfoList.context
    paramsDisown.Add "handles", Array(collHandle)
    paramsDisown.Add "target", scriptTarget
    m_BiDiMode.ExecuteBiDiAsync "script.disown", paramsDisown, False
End Function



'***************************************************************************************************
'                                   ■■■ BiDi+ ■■■
'***************************************************************************************************
'* 機能　　：現在のContext(タブ等)に対して、`CDPContext`オブジェクトに変換します
'---------------------------------------------------------------------------------------------------
'* 返値    ：このClassで設定中の`context`に紐づく、`CDPContext`オブジェクト　※変換失敗時は`Nothing`で返ります
'---------------------------------------------------------------------------------------------------
'* 詳細情報：・`browsingContext.getTree`等で得れる`context`は、CDPの`targetId`と一緒である仕様を活かした変換術です
'            ・この変換術により以下の主要な`BiDi+`が賄えるようになるのでこの命名にしました
'            　・Command`goog:cdp.sendCommand`  = `CDPContext.ExecuteCDP/Async`
'            　・Command`goog:cdp.getSession`   = `Target.attachToTarget`
'            　・Command`goog:cdp.resolveRealm` = `Runtime.executionContextCreated/Destroyed/Cleared`
'            　・Events `goog:cdp`              = `CDPCore.cls`の`RaiseEvent`
'* 注意事項：・`goog:cdp.getSession`による`sessionId`共有は不可能みたいなので、`Target.attachToTarget`で新しいSessionIdとして制御します
'            ・Field `goog:channel`は対応しません。`printMsg Debug_,String(10,"-") & "任意のテキスト" & String(10,"-")`等で工夫してください
'***************************************************************************************************
Public Function UpgradeBiDiPlus() As CDPContext
    Const FromProcedureName As String = ThisClassName & ".UpgradeBiDiPlus"


    '1. context に紐づく、新規`SessionId`の発行を試みる
    Dim newSessionID As String: newSessionID = m_BiDiCore.BiDiPlusBrowser.attachToTab(InfoList.context)

    '2. 発行失敗時はエラーで即抜け
    If LenB(newSessionID) = 0 Then printMsg WARN_, "Failed to issue a SessionID for CDP from the WebDriver BiDi context. > " & m_BiDiCore.BiDiPlusBrowser.LastCDPJsonError("message"), FromProcedureName: Exit Function

    '3. 無事発行出来たら、変換手続き
    '------ CDPContext.clsとして返却する準備 ------
    m_BiDiCore.BiDiPlusBrowser.EnableDiscoverTargets = True    '`CDPContext.cls`としての制御なので、カウントしておく
    Set UpgradeBiDiPlus = New CDPContext
    With UpgradeBiDiPlus
        '4. アクティブなプロトコルオブジェクトを渡す
        .Init m_BiDiCore.BiDiPlusBrowser, m_BiDiCore.BiDiPlusCore

        '5. 先ほど発行したSessionIDを渡す
        .CurrentSessionID = newSessionID
    End With

    '6. 成功ログ
    printMsg info_, "The upgrade to BiDi+ was successful. This enables operation via CDP commands.", FromProcedureName
End Function



'***************************************************************************************************
'                              ■■■ PUBLIC PROPERTIES ■■■
'***************************************************************************************************
'* 機能　　：`context`(タブ等)が閉鎖されたか確認します
'---------------------------------------------------------------------------------------------------
'* 返値    ：論理値
'---------------------------------------------------------------------------------------------------
'* 機能説明：このClassの`targetId`に対する`browsingContext.contextDestroyed`を受け取ると、`True`になります
'***************************************************************************************************
Property Get isContextClosed() As Boolean
    isContextClosed = InfoList.contextDestroyed
End Property

'***************************************************************************************************
'* 機能　　：同期モードでの JavaScript結果のうち、最後の例外情報を取得します
'---------------------------------------------------------------------------------------------------
'* GET返値 ：最後の「例外（Exception）」情報
'---------------------------------------------------------------------------------------------------
'* 注意事項：・あくまでも、「最後」の例外情報なので、成功しても消滅しません。`Err.LastDllError`に準拠してます。
'            ・これはあくまでも、`例外`のみ扱います。「try { ... } catch(e) { return e }」系統の取得は対象外です。
'            ・非同期によるあとで取り出したパターンとは、連動しません。
'***************************************************************************************************
Property Get LastJavaScriptException() As BiDiCDPJConv
    Set LastJavaScriptException = lastExceptionDetailsJS
End Property



'***************************************************************************************************
'                           ■■■ CDPHelpers ラッパーメソッド ■■■
'***************************************************************************************************
Private Sub printMsg(LogLevel_ As LogLevelName, strMsg As String, From As String, Optional isHeader As Boolean = False, Optional doRaiseError As Boolean)
    Const LogFileExtension         As String = ".bidi.log"  'ログファイル拡張子


    CDPHelpers.printMsg LogLevel_, strMsg, From, LogFileExtension, m_LogID, isHeader, doRaiseError, CDPHelpers.currentLog.logPath
End Sub



'***************************************************************************************************
'                              ■■■ 継承用プロパティ ■■■
'***************************************************************************************************
'* 機能　　：このClass内で定義してる`WebDriverBiDiMode.cls`を受け取ります
'***************************************************************************************************
Property Get ThisWebDriverBiDiMode() As WebDriverBiDiMode
    Set ThisWebDriverBiDiMode = m_BiDiMode
End Property

'***************************************************************************************************
'* 機能　　：新しいタブ、既存タブを制御する際に受け継ぐ内部メソッドです
'***************************************************************************************************
Friend Sub Init(br As WebDriverBiDiMode, Core As WebDriverBiDiCore)
    Set m_BiDiMode = br
    Set m_BiDiCore = Core
End Sub

'***************************************************************************************************
'* 機能　　：`browsingContext.getTree`等で得た`context`を適用させます
'***************************************************************************************************
Friend Property Let CurrentContext(param As String)
    InfoList.context = param
End Property
Property Get CurrentContext() As String
    CurrentContext = InfoList.context
End Property



'***************************************************************************************************
'                       ■■■ このClassオブジェクト生成/破棄時のアクション ■■■
'***************************************************************************************************
Private Sub Class_Initialize()
    'Assign an objID for easy debug identification
    m_LogID = "BTID" & Format(Rnd * 1000, "000")
End Sub

Private Sub Class_Terminate()
    m_BiDiMode.EnableDiscoverContexts = False
End Sub
