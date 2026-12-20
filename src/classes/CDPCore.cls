VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CDPCore"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'==============================================================================================================
' Core APIs to generate Pipes and read CDP message
' This class is used by Browser class (CDPBrowser)
'--------------------------------------------------------------------------------------------------------------
' Author(s)   :
'       ChrisK23 (Code Project)
' Contributors:
'       Long Vh (long.hoang.vu@hsbc.com.sg)
' Last Update :
'       24/10/25 Daniel Polak: added Option Explicit
'       29/11/22 Long Vh: removed the serializability check + class_terminate to keep handles constantly
'                         open for subsequent deserializations if needed.
'       03/06/22 Long Vh: added extensive commentations + refactored codes for HSBC usages
' Notes       :
'       This class should only be initiated internally by the CDPBrowser class and should not need to be
'       initiated directly at any times.
' References  :
'       Nil
' Sources     :
'       Creating Pipe: https://stackoverflow.com/questions/62172551/error-with-createpipe-in-vba-office-64bit
'==============================================================================================================
Option Explicit



'***************************************************************************************************
'                                   ■■■ WindowsAPI宣言 ■■■
'***************************************************************************************************
'----- 全ての始まり -----
Private Declare PtrSafe Function CreateProcess Lib "kernel32" Alias "CreateProcessW" ( _
    ByVal lpApplicationName As LongPtr, _
    ByVal lpCommandLine As LongPtr, _
    lpProcessAttributes As Any, _
    lpThreadAttributes As Any, _
    ByVal bInheritHandles As Long, _
    ByVal dwCreationFlags As Long, _
    ByVal lpEnvironment As Any, _
    ByVal lpCurrentDirectory As LongPtr, _
    lpStartupInfo As Any, _
    lpProcessInformation As Any) As Long

'----- 子プロセスに渡す環境変数ブロック関連 -----
Private Declare PtrSafe Function CreateEnvironmentBlock Lib "userenv" ( _
    lpEnvironment As LongPtr, _
    ByVal hToken As LongPtr, _
    ByVal bInherit As Long) As Long

Private Declare PtrSafe Function DestroyEnvironmentBlock Lib "userenv" ( _
    ByVal lpEnvironment As LongPtr) As Long

'----- パイプ通信関連 -----
Private Declare PtrSafe Function CreatePipe Lib "kernel32" ( _
    phReadPipe As LongPtr, _
    phWritePipe As LongPtr, _
    lpPipeAttributes As SECURITY_ATTRIBUTES, _
    ByVal nSize As Long) As Long

Private Declare PtrSafe Function ReadFile Lib "kernel32" ( _
    ByVal hFile As LongPtr, _
    ByRef lpBuffer As Any, _
    ByVal nNumberOfBytesToRead As Long, _
    lpNumberOfBytesRead As Long, _
    ByVal lpOverlapped As Any) As Long

Private Declare PtrSafe Function CloseHandle Lib "kernel32" ( _
    ByVal hObject As LongPtr) As Long

Private Declare PtrSafe Function PeekNamedPipe Lib "kernel32" ( _
    ByVal hNamedPipe As LongPtr, _
    lpBuffer As Any, _
    ByVal nBufferSize As Long, _
    lpBytesRead As Long, _
    lpTotalBytesAvail As Long, _
    lpBytesLeftThisMessage As Long) As Long

Private Declare PtrSafe Function WriteFile Lib "kernel32" ( _
    ByVal hFile As LongPtr, _
    ByRef lpBuffer As Any, _
    ByVal nNumberOfBytesToWrite As Long, _
    ByRef lpNumberOfBytesWritten As Long, _
    lpOverlapped As Long) As Long



'***************************************************************************************************
'                                   ■■■ 各種構造体 ■■■
'***************************************************************************************************
Private Type SECURITY_ATTRIBUTES
    nLength As Long
    lpSecurityDescriptor As LongPtr
    bInheritHandle As Long
End Type

Private Type STARTUPINFO
    cb As Long
    lpReserved As LongPtr
    lpDesktop As LongPtr
    lpTitle As LongPtr
    dwX As Long
    dwY As Long
    dwXSize As Long
    dwYSize As Long
    dwXCountChars As Long
    dwYCountChars As Long
    dwFillAttribute As Long
    dwFlags As Long
    wShowWindow As Integer
    cbReserved2 As Integer
    lpReserved2 As LongPtr
    hStdInput As LongPtr
    hStdOutput As LongPtr
    hStdError As LongPtr
End Type

Private Type PROCESS_INFORMATION
    hProcess As LongPtr
    hThread As LongPtr
    dwProcessId As Long
    dwThreadId As Long
End Type

' This is the structure to pass more than 3 fds to a child process (https://github.com/libuv/libuv/blob/v1.x/src/win/process-stdio.c)
' The fields crt_flags and os_handle must lie contigously in memory i.e. should not be aligned to byte boundaries
' You cannot define a packed struct in VBA, that's why we need to have multiple structs

Private Type STDIO_BUFFER
    number_of_fds As Long
    crt_flags(0 To 4) As Byte
    os_handle(0 To 4) As LongPtr
End Type

#If Win64 Then

    Private Type STDIO_BUFFER2
        number_of_fds As Long
        raw_bytes(0 To 44) As Byte
    End Type

#Else

    Private Type STDIO_BUFFER2
        number_of_fds As Long
        raw_bytes(0 To 24) As Byte
    End Type

#End If



'***************************************************************************************************
'                                   ■■■ 各種定数 ■■■
'***************************************************************************************************
'このツール独自のエラーコード
Public Enum CDPCustomErrorCodes
    TIMEOUT = 900   '時間内に、CDPから応答がありませんでした
    PIPE = 901      'Pipe通信周り(`PeekNamedPipe`など)でエラー
    Protocol = 902  'CDPコマンド自体のエラー
End Enum

'プロセス起動関連設定
Private Const STARTF_USESTDHANDLES  As Long = &H100&
Private Const NORMAL_PRIORITY_CLASS As Long = &H20&
Private Const STARTF_USESHOWWINDOW  As Long = &H1&
Private Const CREATE_UNICODE_ENVIRONMENT As Long = &H400&   '`lpEnvironment`がUTF-16の環境変数ブロックであることを示す

'ループ回数に関する設定
Private Const RunDoEventsCount          As Integer = 2 ^ 10     '長い`Take○○`ループ中に`DoEvents`を挟む間隔値 ※WebView2系は除く

'その他
Private Const ThisClassName             As String = "CDPCore"   'ログのトレース用
Private Const MAX_STR_LEN               As Long = 2 ^ 30 - 1    'VBA文字列の限界
Private Const dwAllocationGranularity   As Long = 2 ^ 16        'メモリアロケーション粒度。本来ならば、「GetSystemInfo - dwAllocationGranularity」で正確に取るべきだが、これのために何十行の宣言等を書くのが面倒なので、定数で妥協。過去30年変わってないので。バッファー拡張判定用に使います。なお、この補正はあくまでも、Pipe経路に限ります。



'***************************************************************************************************
'                                   ■■■ イベント定義 ■■■
'***************************************************************************************************
'CDPレスポンスの種類に応じた発信機
Public Event CDPBrowserEvent(methodName As String, RawJson As String)                   'ブラウザに対する非同期イベント
Public Event CDPBrowserID(id As Long, RawJson As String)                                'ブラウザに対するCDPコマンド結果
Public Event CDPContextEvent(methodName As String, RawJson As String, sessionID As String)  'タブに対する非同期イベント
Public Event CDPContextID(id As Long, RawJson As String, sessionID As String)               'タブに対するCDPコマンド結果

'WebDriverBiDiの直やり取り用
Public Event DirectWebDriverBiDiRes(RawJson As String)

'コマンドIDリセットサイン
Public Event ResetCommandID()



'***************************************************************************************************
'                                   ■■■ 各種クラス変数 ■■■
'***************************************************************************************************
'各種制御経路オブジェクト ※PipeはこのClass自身(Me - FastPath)で所有します
Private WithEvents viaWebSocket As CDPCoreViaWebSocket      'WebSocket経由でCDP制御したい場合のオブジェクト用
Attribute viaWebSocket.VB_VarHelpID = -1
Private WithEvents viaWebView2  As CDPCoreViaWebView2       'WebView2経由でCDP制御したい場合のオブジェクト用
Attribute viaWebView2.VB_VarHelpID = -1
Private DirectWebDriverBiDiMode As Boolean                  'WebDriverBiDiプロトコルとして扱うかのスイッチング

'バッファー管理
Private Type ResponseBufferCDP
    strBuffer       As String   'ブラウザから送られたCDP情報をどんどん蓄積する変数
    length          As Long     '現在のバッファ全体の長さ
    StartCursor     As Long     '取り出しの開始位置
    AddCursor       As Long     '次に蓄積し始める位置
    EndCursor       As Long     '有効予定なデータ末尾位置(※バッファー拡張判定用)
    ExistsNewRes    As Boolean  '新規メッセージ有無
End Type
Private responseCDP     As ResponseBufferCDP
Private CDPPipeStream   As Object   'Pipeバイトストリームオブジェクト

'パイプ関連のエラー番号
Private Type ErrorCode
    PeekNamedPipe   As Long
    ReadFile        As Long
    WriteFile       As Long
End Type
Private LastPipeError   As ErrorCode

'各種ハンドル情報
Private hStdOutWr       As LongPtr
Private hStdOutRd       As LongPtr
Private hStderrOutWr    As LongPtr
Private hStderrOutRd    As LongPtr
Private hStdInWr        As LongPtr
Private hStdInRd        As LongPtr
Private hCDPOutWr       As LongPtr
Private hCDPOutRd       As LongPtr
Private hCDPInWr        As LongPtr
Private hCDPInRd        As LongPtr
Private hProcess        As LongPtr

'起動ウィンドウ情報
Private dwProcessId     As LongPtr

'コマンドIDとSessionIDの紐づけ管理
Private DictionarySessionID As Dictionary

'その他
Private m_NullTerminator(0) As Byte                     'バイト配列で送るヌル文字用
Private Utf8Converter       As CharacterCodeConversion  'UTF-8を使用した日本語通信を有効化するやつ
Private m_UserName          As String                   'セッション情報を記録する際の識別名称
Private m_LogID             As String                   'ログ識別ID
Private m_Shutdown          As Boolean                  '`CloseHandleBrowser`を呼んだことによるもう使えないフラグみたいなもの。恒久的とする



'***************************************************************************************************
'                        ■■■ ローカルブラウザ起動関連処理 ■■■
'***************************************************************************************************
'* 機能　　：パイプとして起動するためのcommandライン準備を行い、起動します
'---------------------------------------------------------------------------------------------------
'* 返り値　：起動時の初期URL
'* 引数　　：caps              ブラウザ起動時のオプション設定オブジェクト
'---------------------------------------------------------------------------------------------------
'* 注意事項：`caps`は、必要な設定を取り出した直後に、`Nothing`にします(ワンショット)
'***************************************************************************************************
Friend Function OpenBrowserAndConnectCDP(caps As BrowserCapabilities) As String
    Const FromProcedureName As String = ThisClassName & ".OpenBrowserAndConnectCDP"


    '0. 前回のPipe情報が取れちゃった場合は事前にCloseしておく
    m_UserName = caps.Set_UserDataDirName
    If deserialize Then CloseHandleBrowser: m_Shutdown = False  '内部でシャットダウンフラグが走ってしまうため、元に戻す

    '1. ブラウザ起動前に、いくつかチェックを行います
    Dim ReadyCDP As CDPHost: Set ReadyCDP = New CDPHost
    With ReadyCDP
        '1-1. 起動情報を伝達し、委託準備
        .Init caps, True

        '1-2. ポリシーチェック
        .CheckRemoteDebuggingBlockedByPolicy

        '1-3. デバッグブラウザを閉じる(開いてたら)
        .cleanUpSessions

        '1-4. 「ページを復元しました」といったお節介機能等を無効化
        .cleanUpPreferences

        '1-5. コマンドラインを生成
        ' ブラウザexeフルパス
        ' デバッグ方法(ここでは`Pipe`方式)
        ' データ保存先
        ' 初期URL
        ' 追加引数
        Dim RunCommandLine As String
        RunCommandLine = Join(Array(.getBrowserPath, _
                                    .GenerateArgRemoteDebugging, _
                                    .GenerateArgUseUserData, _
                                    .GenerateArgApp(caps.Set_StartURL, caps.ClsSet_SplashScreenMode), _
                                    caps.Set_AdditionalBrowserArguments))
    End With

    '2. 実際に起動を行います
    Dim intRes As Long
    printMsg Debug_, "Starting pipe communication... → " & RunCommandLine, FromProcedureName
    intRes = InitCDP(RunCommandLine, caps.Set_StartWindowMode)

    '3. エラー時は、Stop
    If intRes <> 0 Then printMsg ERROR_, "Unable to initialize CDPCore. ErrorCode:" & intRes & " - " & WinApiError.GetMessage(intRes, "kernel32"), FromProcedureName, doRaiseError:=True Else printMsg info_, "CDPCore initialized successfully", FromProcedureName

    '4. ブラウザセッションパイプ情報をExcelのテーブルに、記録します
    serialize

    '5. 初期URLとして返却します
    If LenB(caps.Set_StartURL) Then
        If caps.ClsSet_SplashScreenMode Then
            'スプラッシュ画面ありなので、スプラッシュ起動画面のhtml-dataスキーマとして返却
            OpenBrowserAndConnectCDP = ReadyCDP.GetSplashHtmlText(caps.Set_StartURL)
        Else
            'スプラッシュ画面なしなので、`appUrl`そのまま
            OpenBrowserAndConnectCDP = caps.Set_StartURL
        End If
    Else
        '未指定:--homepage "about:blank" なので、"about:blank"で返却
        OpenBrowserAndConnectCDP = CDPHelpers.EmptyPageName
    End If

    '6. 設定が済んだので、破棄
    '※デフォルトインスタンスも破棄しないと、正常な参照カウントダウンができないので、合わせて行う
    Set caps = Nothing
    Set BrowserCapabilities = Nothing
End Function

'***************************************************************************************************
'* 機能　　：Chromiumを`remote-debugging-pipe`として起動し、パイプ接続を開始します
'---------------------------------------------------------------------------------------------------
'* 返り値　：実行結果　※0で成功です
'* 引数　　：strExec   exe名を含むコマンドライン
'***************************************************************************************************
Private Function InitCDP(strExec As String, showWindowMode As WinState) As Long
    Dim proc As PROCESS_INFORMATION
    Dim start As STARTUPINFO
    Dim sa As SECURITY_ATTRIBUTES
    Dim result As Long
    Dim pipes As STDIO_BUFFER
    Dim pipes2 As STDIO_BUFFER2

   'First we create all 5 pipes
   'We start with stdout of the edge process
    sa.nLength = LenB(sa)
    sa.bInheritHandle = 1&
    sa.lpSecurityDescriptor = 0&
    result = CreatePipe(hStdOutRd, hStdOutWr, sa, 0)
    If result = 0 Then
        InitCDP = Err.LastDllError     'エラーコードで返す
        Exit Function
    End If

    'stderr
    result = CreatePipe(hStderrOutRd, hStderrOutWr, sa, 0)
    If result = 0 Then
        InitCDP = Err.LastDllError     'エラーコードで返す
        Exit Function
    End If

   'Then stdin
    result = CreatePipe(hStdInRd, hStdInWr, sa, 0)
    If result = 0 Then
        InitCDP = Err.LastDllError     'エラーコードで返す
        Exit Function
    End If

   'Then the out pipe for the CDP Protocol
    result = CreatePipe(hCDPOutRd, hCDPOutWr, sa, InitialBuffer)    '※下限は、2 ^ 16
    If result = 0 Then
        InitCDP = Err.LastDllError     'エラーコードで返す
        Exit Function
    End If

   'And finally the in pipe
    result = CreatePipe(hCDPInRd, hCDPInWr, sa, InitialBuffer)      '※下限は、2 ^ 16
    If result = 0 Then
        InitCDP = Err.LastDllError     'エラーコードで返す
        Exit Function
    End If

   'Then we fill the special structure for passing arbitrary pipes (i.e. fds) to a process
    pipes.number_of_fds = 5
    pipes.os_handle(0) = hStdInRd
    pipes.os_handle(1) = hStdOutWr
    pipes.os_handle(2) = hStderrOutWr
    pipes.os_handle(3) = hCDPInRd
    pipes.os_handle(4) = hCDPOutWr
    pipes.crt_flags(0) = 9
    pipes.crt_flags(1) = 9
    pipes.crt_flags(2) = 9
    pipes.crt_flags(3) = 9
    pipes.crt_flags(4) = 9

   'pipes2 is filled by copying memory from pipes
    pipes2.number_of_fds = pipes.number_of_fds

    '※MoveMemory 排除: バイトループで crt_flags + os_handle を raw_bytes に詰め、STDIO_BUFFER の パッキング問題を解消させる
    '　→https://web.archive.org/web/20250524152550/https://www.codeproject.com/Tips/5307593/Automate-Chrome-Edge-using-VBA
    Dim iMem As Long
    ' crt_flags: 5 bytes
    For iMem = 0 To 4
        pipes2.raw_bytes(iMem) = pipes.crt_flags(iMem)
    Next iMem
    ' os_handle: 5 × LenB(LongPtr) bytes
    Dim handleBytes() As Byte
    ReDim handleBytes(0 To LenB(pipes.os_handle(0)) - 1)
    Dim hIdx As Long, bIdx As Long
    Dim destOffset As Long: destOffset = 5
    For hIdx = 0 To 4
        Dim hVal As LongPtr: hVal = pipes.os_handle(hIdx)
#If Win64 Then
        ' 8 bytes per handle (LongLong)
        Dim rawHandle As LongLong: rawHandle = hVal
        pipes2.raw_bytes(destOffset) = CByte(rawHandle And &HFF^)
        pipes2.raw_bytes(destOffset + 1) = CByte((rawHandle \ &H100^) And &HFF^)
        pipes2.raw_bytes(destOffset + 2) = CByte((rawHandle \ &H10000^) And &HFF^)
        pipes2.raw_bytes(destOffset + 3) = CByte((rawHandle \ &H1000000^) And &HFF^)
        pipes2.raw_bytes(destOffset + 4) = CByte((rawHandle \ &H100000000^) And &HFF^)
        pipes2.raw_bytes(destOffset + 5) = CByte((rawHandle \ &H10000000000^) And &HFF^)
        pipes2.raw_bytes(destOffset + 6) = CByte((rawHandle \ &H1000000000000^) And &HFF^)
        pipes2.raw_bytes(destOffset + 7) = CByte((rawHandle \ &H100000000000000^) And &HFF^)
        destOffset = destOffset + 8
#Else
        ' 4 bytes per handle (Long)
        Dim rawHandleL As Long: rawHandleL = CLng(hVal)
        pipes2.raw_bytes(destOffset) = CByte(rawHandleL And &HFF&)
        pipes2.raw_bytes(destOffset + 1) = CByte((rawHandleL \ &H100&) And &HFF&)
        pipes2.raw_bytes(destOffset + 2) = CByte((rawHandleL \ &H10000) And &HFF&)
        pipes2.raw_bytes(destOffset + 3) = CByte((rawHandleL \ &H1000000) And &HFF&)
        destOffset = destOffset + 4
#End If
    Next hIdx

   'Define new instance parameters and start it
    With start
        .cb = LenB(start)
        .dwFlags = STARTF_USESHOWWINDOW
        .hStdOutput = hStdOutWr
        .hStdInput = hStdInRd
        .hStdError = hStderrOutWr
        .wShowWindow = showWindowMode
        .cbReserved2 = LenB(pipes2)
        .lpReserved2 = VarPtr(pipes2)
    End With

    '-------------------------------------------------------------------------------------------------------------------------------------
    '起動元(Git Bash等)が付与した環境変数を引き継がないよう、システム環境変数のみの環境変数ブロックで起動する
    '※例：`__COMPAT_LAYER`を引き継ぐと、ブラウザが自身を再起動し、`remote-debugging-pipe`のハンドルが失われる
    '※`hToken:=0`でシステム環境変数のみ、`bInherit:=False`でExcelの環境変数を引き継がない。作成失敗時は、従来通りExcelの環境変数を引き継ぐ
    '[Playwright](https://github.com/microsoft/playwright/issues/36292)もこの問題を認知済み
    '> https://github.com/microsoft/playwright/blob/main/packages/playwright-core/src/server/chromium/chromiumSwitches.ts#L92
    '  > Edge は Windows 上で再起動する可能性があり (msRelaunchNoCompatLayer)、その際にファイルディスクリプタ (stdout/stderr) と CDP (3/4) が失われます。上流で修正されるまで無効にします。
    'このツールの場合は、根本原因である環境変数側で、対処します。`Playwright`の方針に従い、上流で修正されるまで、この戦法を適用します。
    Dim envBlock As LongPtr, creationFlags As Long
    creationFlags = NORMAL_PRIORITY_CLASS
    If CreateEnvironmentBlock(envBlock, 0, 0&) Then
        creationFlags = creationFlags Or CREATE_UNICODE_ENVIRONMENT
    Else
        envBlock = 0
        printMsg WARN_, "CreateEnvironmentBlock failed, so the browser will inherit Excel's environment variables. ErrorCode:" & Err.LastDllError, ThisClassName & ".InitCDP"
    End If
    '-------------------------------------------------------------------------------------------------------------------------------------

    result = CreateProcess(0&, StrPtr(strExec), sa, sa, 1&, creationFlags, envBlock, 0&, start, proc)

    '実行結果チェック
    If result = 0 Then
        'エラーコードを返す
        InitCDP = Err.LastDllError

        '失敗なので、自身で使用するはずだったハンドルも削除
        CloseHandleBrowser
    Else
        '成功は、0として返却
        InitCDP = 0

        '成功したので、起動アプリハンドルを取得
        hProcess = proc.hProcess
        dwProcessId = proc.dwProcessId
    End If

    '環境変数ブロックは、起動後は不要なので破棄
    If envBlock <> 0 Then DestroyEnvironmentBlock envBlock

   'We close the sides of the handles that we dont need anymore
    CloseHandle hStdOutWr
    CloseHandle hStdInRd
    CloseHandle hCDPOutWr
    CloseHandle hCDPInRd
    CloseHandle hStderrOutWr

End Function

'***************************************************************************************************
'* 機能　　：パイプハンドル情報をExcelのテーブルに記録します
'---------------------------------------------------------------------------------------------------
'* 注意事項：ここでの、Dictionary.Add の Item 引数は `(hoge)` と括弧必須。64bit Dictionary が LongPtr を
'            参照渡しと誤解して 稀にクラッシュする不具合を回避するための強制値渡しです。
'***************************************************************************************************
Private Sub serialize()
    '1. 必要なデータを`Dictionary`に詰める
    Dim tmp As New Dictionary
    tmp.Add "hStdOutRd", (hStdOutRd)
    tmp.Add "hStderrOutRd", (hStderrOutRd)
    tmp.Add "hStdInWr", (hStdInWr)
    tmp.Add "hCDPOutRd", (hCDPOutRd)
    tmp.Add "hCDPInWr", (hCDPInWr)
    tmp.Add "hProcess", (hProcess)
    tmp.Add "dwProcessId", (dwProcessId)

    '2. Excelのテーブルへ記録する
    Set ShSetting01_StartBrowser.TableBrowserHandle(m_UserName, "CDPCore.serialize") = tmp

End Sub



'***************************************************************************************************
'                               ■■■ 通信経路設定系 ■■■
'***************************************************************************************************
'* 機能　　：Pipeモードでのメッセージ取得/解析としてリアタッチします
'---------------------------------------------------------------------------------------------------
'* 引数　　：UserName   テーブルから読み取る識別名称
'---------------------------------------------------------------------------------------------------
'* 注意事項：・Pipe版の場合は、Fast Path設計により、このClass自身がリアタッチとして機能します
'            ・あくまでも、ハンドル情報が記録されてるかまで、担います
'***************************************************************************************************
Friend Sub RemoteDebuggingPipeMode(UserName As String)
    Const FromProcedureName As String = ThisClassName & ".RemoteDebuggingPipeMode"


    '1. 識別名称を記録
    m_UserName = UserName

    '2. 他のオブジェクトを念のため、解放
    Set viaWebSocket = Nothing
    Set viaWebView2 = Nothing

    '3. ハンドル情報を取得し、失敗したら、止める
    If Not deserialize Then printMsg ERROR_, "Failed to read Pipe information for '" & UserName & "'.", FromProcedureName, doRaiseError:=True
End Sub

'***************************************************************************************************
'* 機能　　：WebSocketモードでのメッセージ取得/解析に切り替えます
'***************************************************************************************************
Friend Property Set RemoteDebuggingPortMode(UserName As String, Optional BiDiMode As Boolean, ws As CDPCoreViaWebSocket)
    Const FromProcedureName As String = ThisClassName & ".RemoteDebuggingPortMode"


    '1. 識別名称を記録
    m_UserName = UserName

    '2. 接続情報を適用
    Set viaWebSocket = ws
    Set viaWebView2 = Nothing

    '3. WebDriverBiDiプロトコルとして扱うか？
    DirectWebDriverBiDiMode = BiDiMode

    '4. 便宜上情報を取得し、失敗したら、止める
    '※`CDPCoreViaWebSocket`側でテーブルが作成される想定なので、正しいフローで接続すれば、PASSされます
    If Not deserialize Then printMsg ERROR_, "Failed to read WebSocket information for '" & UserName & "'.", FromProcedureName, doRaiseError:=True
End Property

'***************************************************************************************************
'* 機能　　：WebView2モードでのメッセージ取得/解析に切り替えます
'***************************************************************************************************
Friend Property Set CallDevToolsProtocolMethodForSessionMode(UserName As String, wv As CDPCoreViaWebView2)
    Const FromProcedureName As String = ThisClassName & ".CallDevToolsProtocolMethodForSessionMode"


    '1. 識別名称を記録
    m_UserName = UserName

    '2. 接続情報を適用
    Set viaWebSocket = Nothing
    Set viaWebView2 = wv

    '3. 便宜上情報を取得し、失敗したら、止める
    '※`CDPCoreViaWebView2`側でテーブルが作成される想定なので、正しいフローで接続すれば、PASSされます
    If Not deserialize Then printMsg ERROR_, "Failed to read WebView2 information for '" & UserName & "'.", FromProcedureName, doRaiseError:=True
End Property

'***************************************************************************************************
'* 機能　　：Excelのテーブルに記録されてるハンドル情報を読み込みます
'---------------------------------------------------------------------------------------------------
'* 返り値  ：設定の読み取りができたかの論理値
'---------------------------------------------------------------------------------------------------
'* 注意事項：使用する通信経路によっては、この値を直接使用しない場合がありますが、行の存在確認として一律読むようにします
'***************************************************************************************************
Private Function deserialize() As Boolean
    Const FromProcedureName As String = ThisClassName & ".deserialize"


    '1. Excelテーブルから、`UserName`に紐づく接続ハンドル情報を読み込む
    Dim PipeInfo As Dictionary
    Set PipeInfo = ShSetting01_StartBrowser.TableBrowserHandle(m_UserName, FromProcedureName)

    '2. 取得に失敗した場合は、Excelのテーブルに記録されてないので抜ける
    If PipeInfo Is Nothing Then printMsg WARN_, "Browser handle information for '" & m_UserName & "' is not recorded in the table.", FromProcedureName: Exit Function

    '3. クラス内変数に適用
    hStdOutRd = PipeInfo("hStdOutRd")
    hStderrOutRd = PipeInfo("hStderrOutRd")
    hStdInWr = PipeInfo("hStdInWr")
    hCDPOutRd = PipeInfo("hCDPOutRd")
    hCDPInWr = PipeInfo("hCDPInWr")
    hProcess = PipeInfo("hProcess")
    dwProcessId = PipeInfo("dwProcessId")

    '4. 成功サインを返す
    deserialize = True
End Function



'***************************************************************************************************
'                               ■■■ ハンドル管理系 ■■■
'***************************************************************************************************
'* 機能　　：デバッグ経路が生きてるか確認します
'---------------------------------------------------------------------------------------------------
'* 返り値  ：ハンドル生存可否
'***************************************************************************************************
Friend Function isAvailability() As Boolean
    Const FromProcedureName As String = ThisClassName & ".isAvailability"


    '各種判定
    Select Case False
        Case viaWebSocket Is Nothing
            'WebSocket生存判定
            isAvailability = viaWebSocket.isAvailability

            'ステータスを最新にしておく
            '※内部でログも表示させます
            LastPipeError.PeekNamedPipe = viaWebSocket.IsErrorStylePeekNamedPipe

        Case viaWebView2 Is Nothing
            'WebView2生存判定
            isAvailability = viaWebView2.isAvailability

            '※WebView2はコールバック構造の都合上、エラーコード反映はしません

        Case Else
            'Pipe生存判定
            Dim tmp As Long
            If PeekNamedPipe(hCDPOutRd, ByVal 0&, 0&, ByVal 0&, tmp, ByVal 0&) <> 0 Then isAvailability = True

            'ステータスを最新にしておく
            LastPipeError.PeekNamedPipe = Err.LastDllError
            printMsg Debug_, WinApiError.GetMessage(LastPipeError.PeekNamedPipe, "kernel32"), FromProcedureName

    End Select
End Function

'***************************************************************************************************
'* 機能　　：各種ハンドル情報をクリーニングします
'---------------------------------------------------------------------------------------------------
'* 注意事項：・事前に、`deserialize`をした状態にすること
'            ・`CDPBrowser`経由での呼び出しを前提とします
'***************************************************************************************************
Friend Sub CloseHandleBrowser()
    Const FromProcedureName As String = ThisClassName & ".CloseHandleBrowser"


    '1. 通信経路に応じて、ハンドル情報を閉じる処理をする
    Select Case False
        Case viaWebSocket Is Nothing
            viaWebSocket.DisconnectCDP
            CloseHandle viaWebSocket.Connection_hProcess

        Case viaWebView2 Is Nothing
            viaWebView2.DisconnectCDP

        Case Else
            CloseHandle hStdOutRd
            CloseHandle hStdInWr
            CloseHandle hCDPOutRd
            CloseHandle hCDPInWr
            CloseHandle hStderrOutRd
            CloseHandle hProcess
    End Select

    '2. 記録したハンドル情報をテーブルから削除
    ShSetting01_StartBrowser.DeleteBrowserHandle(FromProcedureName) = m_UserName

    '3. もう使えないサインとしてフラグ付け
    m_Shutdown = True
    printMsg info_, "The handles and pointers required for CDP control have been released. To prevent unexpected problems, do not reuse this class.", FromProcedureName
End Sub



'***************************************************************************************************
'                              ■■■ Pipeの読み書き ■■■
'***************************************************************************************************
'---------------------------------------------------------------------------------------------------
' [ SECTION ] 一般的な匿名パイプ。標準エラー出力と標準出力
'---------------------------------------------------------------------------------------------------
'***************************************************************************************************
'* 機能　　：標準エラー出力と標準出力を読み取ります
'---------------------------------------------------------------------------------------------------
'* 返り値　：基本は、読み取ったバイト数を返しますが、
'               -1：データなし or `PeekNamedPipe`でエラー
'               -2：`ReadFile`でエラー
'
'* 引数　　：strData            標準エラー出力あるいは、標準出力内容を格納したい変数。実質返り値です
'            ErrorMode          `True`  標準エラー出力で読み取り
'                               `False` 標準出力で読み取り
'---------------------------------------------------------------------------------------------------
'* 機能説明：読み取りは非ブロッキングです。データがなくても、次に進めれます。
'* 注意事項：・ロジック自体は、前述の`readPipeCDP`と一緒ですが、そこまで重要視しないため、簡略化してます
'            ・実際のエラーコードも特に確認しません
'***************************************************************************************************
Private Function readPipeSTD(ByRef strData As String, ErrorMode As Boolean) As Long
    '使用するパイプ通信判定
    Dim UsehStdRd As LongPtr: UsehStdRd = IIf(ErrorMode, hStderrOutRd, hStdOutRd)

    '有効なパイプハンドルでない場合は、即抜け
    If UsehStdRd = 0 Then Exit Function

    '処理が成功すると、戻り値は 0 以外になります。
    Dim lPeekData As Long
    PeekNamedPipe UsehStdRd, ByVal 0&, 0&, ByVal 0&, lPeekData, ByVal 0&

    'データがあったら実際に、データを入手する処理へ
    If lPeekData > 0 Then
        Dim Buffer() As Byte
        Dim bSuccess As Long
        ReDim Buffer(lPeekData - 1)
        bSuccess = ReadFile(UsehStdRd, ByVal VarPtr(Buffer(0)), lPeekData, 0&, 0&)

        If bSuccess = 1 Then
            'バイト配列をUTF-8に変換するか？
            If Utf8Converter Is Nothing Then
                'そのまんま返却
                strData = StrConv(Buffer, vbUnicode)
            Else
                '変換した上で、返却
                strData = Utf8Converter.BytesToString(Buffer)
            End If

            '取得サイズを返却
            readPipeSTD = lPeekData
        Else
            readPipeSTD = -2
        End If

    Else
        readPipeSTD = -1
    End If

End Function

'***************************************************************************************************
'* 機能　　：標準出力、標準エラー出力を確認します
'***************************************************************************************************
Private Sub viewStdoutAndStderr()
    Const FromProcedureName As String = ThisClassName & ".viewStdoutAndStderr"
    Const DividerMark       As String = vbLf  '標準出力、標準エラー出力は、改行コード区切りであることを確認


    Dim strRes As String, intRes As Long

    'Sometimes edge writes to stdout so we clear stdout too.
    intRes = readPipeSTD(strRes, False)
    If intRes > 0 Then
        If InStr(1, strRes, vbCrLf) Then strRes = Replace(strRes, vbCrLf, DividerMark)  'Windows用の改行コードがあったら一旦、Linux用改行コードに置換
        printMsg Debug_, "stdout    = " & Replace(strRes, DividerMark, Chr(30)), FromProcedureName  '改行区切りだと、ログが見ずらくなるので専用の区切り制御文字として置換
    End If

    'Sometimes edge writes to stderrout so we clear stderrout too.
    intRes = readPipeSTD(strRes, True)
    If intRes > 0 Then
        If InStr(1, strRes, vbCrLf) Then strRes = Replace(strRes, vbCrLf, DividerMark)  'Windows用の改行コードがあったら一旦、Linux用改行コードに置換
        printMsg ERROR_, "stderrout = " & Replace(strRes, DividerMark, Chr(30)), FromProcedureName  '改行区切りだと、ログが見ずらくなるので専用の区切り制御文字として置換
    End If
End Sub

'---------------------------------------------------------------------------------------------------
' [ SECTION ] CDPやり取り専用匿名パイプ。CDPメッセージの読み込みに3番目のファイルディスクリプタ(fd)、メッセージの書き込みに4番目のfdを使用します。
'---------------------------------------------------------------------------------------------------
'***************************************************************************************************
'* 機能　　：CDP-Jsonコマンド結果や、ブラウザからのイベント情報をストリート受信して蓄積させます
'---------------------------------------------------------------------------------------------------
'* 返り値　：読み取ったバイト数を返します
'* 引数　　：EndOfData      終端null文字か？`True`なら、「欠けなし」という意味になります
'            destruction    ストリーム蓄積させるか？`True`で、蓄積させません
'---------------------------------------------------------------------------------------------------
'* 機能説明：読み取りは非ブロッキングです。データがなくても、次に進めれます。各種エラーコードは、`Get property`で確認してください。
'* 注意事項：このメソッドでは直接のメッセージ受け取りは行いません
'            `EndOfData`を初期化せずに、使いまわす場合、次のような仕様になります
'            ・`PeekNamedPipe`にて、受信データ量が0あるいは、エラー：引数に渡した`EndOfData`の内容を保持します
'            ・`PeekNamedPipe`にて、受信データ量が1以上　　　　　　：終端null文字判定結果を`EndOfData`に更新します
'***************************************************************************************************
Private Function readPipeCDP(ByRef EndOfData As Boolean, destruction As Boolean) As Long
    Dim lPeekData As Long
    Dim lngRes As Long

    '処理が成功すると、戻り値は 0 以外になります。
    lngRes = PeekNamedPipe(hCDPOutRd, ByVal 0&, 0&, ByVal 0&, lPeekData, ByVal 0&)

    'API関数:PeekNamedPipe が失敗した場合は、0 を返すため、エラーコードを記録
    If lngRes = 0 Then LastPipeError.PeekNamedPipe = Err.LastDllError: Exit Function

    'データがあったら実際に、データを入手する処理へ
    If lPeekData > 0 Then
        Dim bSuccess As Long
        ReDim Buffer(lPeekData - 1) As Byte
        bSuccess = ReadFile(hCDPOutRd, ByVal VarPtr(Buffer(0)), lPeekData, 0&, 0&)

        '0以外なら成功です
        If bSuccess Then
            '破棄しない場合は、ストリームに流し込む ※バッファー拡張は、`ADODB.Stream`が担います
            If Not destruction Then
                CDPPipeStream.Write Buffer  '`ADODB.Stream`に追加
                StrBufferCheck lPeekData    'バッファー拡張判定を行う
            End If

            '終端null文字があるかチェック
            EndOfData = (Buffer(lPeekData - 1) = 0)

            '取得サイズを返却
            readPipeCDP = lPeekData
        Else
            'API関数:ReadFile が失敗した場合は、0 を返すため、エラーコードを記録
            LastPipeError.ReadFile = Err.LastDllError
        End If
    End If
End Function

'***************************************************************************************************
'* 機能　　：Pipe経由で、ブラウザへ命令を行います
'---------------------------------------------------------------------------------------------------
'* 引数　　：strData    完成したCDP-Json文字列コマンド
'***************************************************************************************************
Private Sub writePipeCDP(strData As String)
    Dim lngWritten As Long
    Dim ResultCode As Long

    'UTF-8バイト配列を使用するか？
    If Utf8Converter Is Nothing Then
        'VBAの「Unicode」文字列そのまんまで、コマンドを送ります
        ResultCode = WriteFile(hCDPInWr, ByVal strData, Len(strData), lngWritten, ByVal 0&)
    Else
        'VBAの「Unicode」文字列をUTF-8でエンコードしたバイト配列を取得します
        Dim BinData() As Byte: BinData = Utf8Converter.BytesFromString(strData)

        'そのバイト配列として、コマンドを送ります
        ResultCode = WriteFile(hCDPInWr, ByVal VarPtr(BinData(0)), UBound(BinData) + 1, lngWritten, ByVal 0&)
    End If

    '終端目印`vbnullchar`相当も送る ※前回の`WriteFile`が成功してる場合
    If ResultCode Then ResultCode = WriteFile(hCDPInWr, ByVal VarPtr(m_NullTerminator(0)), 1, lngWritten, ByVal 0&)

    '失敗時は、実際のエラーコードを記録
    If ResultCode = 0 Then LastPipeError.WriteFile = Err.LastDllError
End Sub



'***************************************************************************************************
'                              ■■■ WebSocketの読み書き ■■■
'***************************************************************************************************
'* 機能　　：`GetAsyncMessage`から得たデータを`--remote-debugging-pipe`処理ロジックで扱えるように蓄積します
'---------------------------------------------------------------------------------------------------
'* 機能説明：CDPCoreViaWebSocket-GetAsyncMessage を行うことで内部で`RaiseEvent`が起こり、ここのプロシージャが呼ばれます
'* 注意事項：受信サイズ0あるいは、`TakeWebSocket`にて破棄モードで指定した場合は、呼ばれません
'***************************************************************************************************
Private Sub viaWebSocket_readWebSocketCDP(res() As Byte, resSize As Long, EOS As Boolean)
    Const FromProcedureName As String = ThisClassName & ".viaWebSocket_readWebSocketCDP"


    'ストリームに流し込む ※バッファー拡張は、`ADODB.Stream`が担います
    CDPPipeStream.Write res
    printMsg Trace_, "Storing received messages...", FromProcedureName

    'メッセージの終わりであれば、その目印も追記
    If EOS Then CDPPipeStream.Write m_NullTerminator

    '取得サイズをcursor管理へ反映し、バッファー拡張判定を行う
    StrBufferCheck resSize + EOS * -1
    printMsg Trace_, "ResSize = " & resSize & " , EOS: " & EOS, FromProcedureName
End Sub

'***************************************************************************************************
'* 機能　　：WebSocket経由で、ブラウザへ命令を行います
'---------------------------------------------------------------------------------------------------
'* 引数　　：strData    完成したCDP-Json文字列コマンド
'***************************************************************************************************
Private Sub writeWebSocketCDP(strData As String)
    'WebSocketオブジェクト経由で送信処理を委ねる
    LastPipeError.WriteFile = viaWebSocket.SendCommandCDP(strData)
End Sub

'***************************************************************************************************
'* 機能　　：Firefox等の、WebDriverBiDiネイティブ対応用の送信メソッド
'---------------------------------------------------------------------------------------------------
'* 引数　　：SendJson    完成したBiDi-Json文字列コマンド
'---------------------------------------------------------------------------------------------------
'* 注意事項：国際標準ルール上、この場合は、WebSocketルートのみサポートします
'***************************************************************************************************
Public Sub writeWebSocketBiDi(SendJson As String)
    writeWebSocketCDP SendJson
End Sub



'***************************************************************************************************
'                              ■■■ WebView2の読み書き ■■■
'***************************************************************************************************
'* 機能　　：CDP系の完了コールバックから得たデータを、Pipe/WebSocketと同じ蓄積先へ
'            直接書き込みます
'---------------------------------------------------------------------------------------------------
'* 機能説明：WebView2はCOMコールバック経由で完成JSON文字列(欠けなし・フラグメントなし)を届けるため、
'            `viaWebSocket_readWebSocketCDP`のようなバイト列蓄積とストリーム変換は不要で、
'            直接`responseCDP.strBuffer`へ書き込みます
'* 注意事項：・メッセージの取り出し自体(`TakeCDPMessage`/`searchNull`)はPipe/WebSocket共通のロジックを
'            　そのまま流用しており、`vbNullChar`をメッセージ区切りとして検索する前提になっているため、
'            　必ず末尾に終端目印の`vbNullChar`を1文字付け足してから書き込むこと
'***************************************************************************************************
Private Sub viaWebView2_readWebView2CDP(RawJson As String, PassThroughMode As Boolean)
    Const FromProcedureName As String = ThisClassName & ".viaWebView2_readWebView2CDP"


    '0. パススルーモードの場合は直接、`RaiseEvent`へ
    If PassThroughMode Then printMsg Trace_, "I will call RaiseEvent directly from the COM(WebView2) callback thread...", FromProcedureName: BrowserReceivedDataCheck RawJson: Exit Sub

    '1. バッファー拡張判定を行う
    StrBufferCheck Len(RawJson) + 1 '`+1`は、`vbnullchar`補正

    '2. まずは、本体CDPJsonメッセージを追加
    AddCDPMessage RawJson

    '3. `vbnullchar`で〆
    AddCDPMessage vbNullChar
    printMsg Trace_, "Storing received messages (WebView2)...", FromProcedureName
End Sub

'***************************************************************************************************
'* 機能　　：WebView2経由で、ブラウザへ命令を行います
'---------------------------------------------------------------------------------------------------
'* 引数　　：commandID          コマンドID
'            methodName         フォーマットにおけるメソッドのフルネーム。{domain}.{method} 例：Runtime.Evaluate
'            parametersAsJson   対応するメソッドのパラメータを含むJSONフォーマットDictionary
'            SessionID          タブへの命令の場合は指定します
'---------------------------------------------------------------------------------------------------
'* 機能説明：`CallDevToolsProtocolMethod(ForSession)`は、「完成したCDP-Json文字列コマンド」ではなくて、
'            引数のような個々のパラメーターとして受け付ける仕様であることからこのプロシージャも、
'            それに合わせた引数を設けてます。
'***************************************************************************************************
Private Sub writeWebView2CDP(commandID As Long, methodName As String, parametersAsJson As Dictionary, sessionID As String)
    'WebView2オブジェクト経由で送信処理を委ねる
    LastPipeError.WriteFile = viaWebView2.SendCommandCDP(commandID, methodName, parametersAsJson, sessionID)
End Sub



'***************************************************************************************************
'                               ■■■ CDPコマンド実行前の下準備 ■■■
'***************************************************************************************************
'* 機能　　：ブラウザへ命令する前の組み立てを行います
'---------------------------------------------------------------------------------------------------
'* 返り値　：実行コマンドID ※`CloseHandleBrowser`を一度でも呼ぶと0として返ります。
'* 引数　　：methodName         フォーマットにおけるメソッドのフルネーム。{domain}.{method} 例：Runtime.Evaluate
'            parametersAsJson   対応するメソッドのパラメータを含むJSONフォーマットDictionary
'            SessionID          タブへの命令の場合は指定します。省略すると、起動ブラウザ自身をターゲットとして扱います。
'            StopHandleError    `CloseHandleBrowser`によるハンドル解放済みなのに、実行しようとするエラーメッセージウィンドウを出すかを指定します
'---------------------------------------------------------------------------------------------------
'* 機能説明：`id`と`sessionId`の紐づけ処理を行います
'***************************************************************************************************
Friend Function ReadyRunCDP(methodName As String, parametersAsJson As Dictionary, Optional sessionID As String, Optional StopHandleError As Boolean) As Long
    Const FromProcedureName As String = ThisClassName & ".ReadyRunCDP"


    '1. もうすでに、`CloseHandleBrowser`を呼んだことによる使えないClassか？
    If m_Shutdown Then printMsg ERROR_, "This class can't be executed because it has already called `CloseHandleBrowser`.", FromProcedureName, doRaiseError:=StopHandleError: Exit Function

    '2. 現在のコマンドIDを発行  ※内部でカウントアップを行います
    ReadyRunCDP = IssuanceCommandID

    '3. commandIDと`sessionId`の紐づけを行う
    If StrPtr(sessionID) Then
        '・`sessionId`付きコマンド実行時にて、エラーが起こると、`sessionId`なしエラーとして返る理不尽仕様に対応するため
        '・WebView2系統は、実行結果のレスポンスに、ID項目そのものが含まれない理不尽仕様に対応するため
        DictionarySessionID.Add ReadyRunCDP, sessionID
        printMsg Trace_, "commandID:" & ReadyRunCDP & " corresponds to SessionID:" & sessionID, FromProcedureName
    Else
        printMsg Trace_, "commandID:" & ReadyRunCDP & " does not have a SessionID.", FromProcedureName
    End If

    '4. 実行経路(Pipe/WebSocket/WebView2)に応じた組み立て、実行を行います
    Select Case False
        Case viaWebSocket Is Nothing: writeWebSocketCDP CommandCDPJsonGeneration(ReadyRunCDP, methodName, parametersAsJson, sessionID)
        Case viaWebView2 Is Nothing:   writeWebView2CDP ReadyRunCDP, methodName, parametersAsJson, sessionID
        Case Else:                         writePipeCDP CommandCDPJsonGeneration(ReadyRunCDP, methodName, parametersAsJson, sessionID)
    End Select
End Function

'***************************************************************************************************
'* 機能　　：CDP実行の際のコマンドIDを発行します
'---------------------------------------------------------------------------------------------------
'* 返り値　：発行されたcommandID
'---------------------------------------------------------------------------------------------------
'* 注意事項：20億を超えると、1にリセットされます
'***************************************************************************************************
Private Function IssuanceCommandID() As Long
    Const FromProcedureName As String = ThisClassName & ".IssuanceCommandID"


    '1. 上限チェック
    Static LastCommandID As Long
    If LastCommandID + 1 > LimitCommandID Then
        '1-1. リクエスト数の上限に達したら、0にリセットしておく
        LastCommandID = 0
        printMsg info_, "Reset to `1` to prevent internal counter overflow.", FromProcedureName

        '1-2. リセットした旨を伝える
        RaiseEvent ResetCommandID
    End If

    '2. カウントアップ
    LastCommandID = LastCommandID + 1   'We increase the global ID counter

    '3. 返却
    IssuanceCommandID = LastCommandID
End Function

'***************************************************************************************************
'* 機能　　：CDP-Json文字列コマンド生成を行います
'---------------------------------------------------------------------------------------------------
'* 引数　　：id                 コマンドID
'            methodName         フォーマットにおけるメソッドのフルネーム。{domain}.{method} 例：Runtime.Evaluate
'            parametersAsJson   対応するメソッドのパラメータを含むJSONフォーマットDictionary
'            SessionID          タブへの命令の場合は指定します
'* 返り値　：id,methodName,params,sessionid を含んだフルセットCDP-Json文字列コマンド
'***************************************************************************************************
Private Function CommandCDPJsonGeneration(id As Long, methodName As String, parametersAsJson As Dictionary, sessionID As String) As String
    Const FromProcedureName As String = ThisClassName & ".CommandCDPJsonGeneration"


    '1. TOP層の組み立て
    Dim TopParams As New Dictionary
    TopParams.Add "id", id                                                              '結果紐づけ用の整理券番号を付与
    TopParams.Add "method", methodName                                                  'コマンド名
    If Not parametersAsJson Is Nothing Then TopParams.Add "params", parametersAsJson    '`nothing`の場合は、`params`項目を省略
    If StrPtr(sessionID) Then TopParams.Add "sessionId", sessionID                      'コンテキスト(タブ)宛て命令があれば付与

    '2. Json文字列生成
    CommandCDPJsonGeneration = WebJsonConverter.serialize(TopParams)
    printMsg Debug_, "sendCDP - JsonCommand = " & CommandCDPJsonGeneration, FromProcedureName
End Function



'***************************************************************************************************
'                         ■■■ CDPレスポンス、蓄積/取得管理処理 ■■■
'***************************************************************************************************
'* 機能　　：適切な文字列変数バッファーが確保されてるかチェックし、確保されてない場合は、拡張を行います
'---------------------------------------------------------------------------------------------------
'* 引数    ：ResSize    `ReadFile/recv etc`から得たデータサイズそのまんま
'***************************************************************************************************
Private Sub StrBufferCheck(resSize As Long)
    Const FromProcedureName As String = ThisClassName & ".StrBufferCheck"


    '1. 新規メッセージがない場合は即抜け
    If resSize <= 0 Then printMsg WARN_, "No message was found, so the buffer check will be skipped.", FromProcedureName: Exit Sub

    '2. バッファーcheckへ
    With responseCDP
        'そもそもVBAで扱える文字列の上限を超える
        If .EndCursor + resSize > MAX_STR_LEN Then
            printMsg ERROR_, "The VBA string limit (1,073,741,823 characters) has been exceeded.", FromProcedureName, doRaiseError:=True

        '今のバッファーサイズを越しそうになったら、拡張する(高負荷ポイント)
        ElseIf .EndCursor + resSize > .length Then
            '2-1. 拡張サイズを決める
            Dim AddLength  As Long
            If .length > (MAX_STR_LEN \ 2) Then
                '次に2倍すると上限を超えるので、最後のバインバインは上限ピッタリに着地！
                AddLength = MAX_STR_LEN - .length
                printMsg WARN_, "This is the final expansion. Further expansions are not possible. Add buffer size: " & AddLength, FromProcedureName
            Else
                'まずは、「バインバイン（2倍）」で設定
                AddLength = .length

                'バインバインでも足りないかcheck
                If .EndCursor + resSize > .length + AddLength Then
                    '加算
                    AddLength = (.EndCursor + resSize) - .length
                    printMsg info_, "Expand the buffer. Add buffer size: " & AddLength, FromProcedureName
                Else
                    'バインバインのままで
                    printMsg info_, "Expand the buffer(x2). Add buffer size: " & AddLength, FromProcedureName
                End If
            End If

            '2-2. 実際に拡張
            .strBuffer = .strBuffer & String$(AddLength, vbNullChar)

            '2-3. バッファーサイズを同期
            .length = .length + AddLength

            '2-4. ログ化
            printMsg Debug_, "The buffer has been expanded: " & .length, FromProcedureName
        End If

        '3. 有効予定なCDPメッセージカーソル末尾位置を更新
        .EndCursor = .EndCursor + resSize
    End With
End Sub

'***************************************************************************************************
'* 機能　　：ストリームからテキスト変換したのを`responseCDP.strBuffer`に反映して、メッセージ取り出しの準備を行います
'---------------------------------------------------------------------------------------------------
'* 注意事項：これを呼び出す際は`ADODB.Stream`の有効な`Stream`範囲の末尾が`vbnullchar`になってることを前提とします
'***************************************************************************************************
Private Sub ReadyCDPMessage()
    Const FromProcedureName As String = ThisClassName & ".ReadyCDPMessage"


    With CDPPipeStream
        '1. CDPからのメッセージがまだない場合は即抜け
        If .Position = 0 Then printMsg Trace_, "The stored messages are empty.", FromProcedureName: Exit Sub

        '2. 取り出すバイト数を確定
        .SetEOS
        .Position = 0   'CDPメッセージを取り出すため、先頭に巻き戻す

        '3. UTF-16変数に格納する準備
        Dim tmp As String
        If Utf8Converter Is Nothing Then
            'そのまんまUTF-16変数に格納
            AddCDPMessage StrConv((.Read), vbUnicode)
        Else
            'UTF-8に変換した上で、UTF-16変数に格納
            AddCDPMessage Utf8Converter.BytesToString((.Read))
        End If

        '4 .追加出来たので、カーソル位置をリセットし、次の新着メッセージバイト蓄積に備える
        .Position = 0
    End With
End Sub

'***************************************************************************************************
'* 機能　　：バッファーにCDPメッセージを追加します
'---------------------------------------------------------------------------------------------------
'* 引数    ：TextJsonCDP    CDPからのテキストJsonメッセージ
'---------------------------------------------------------------------------------------------------
'* 詳細説明：内部でcursor管理を行い、`Mid$`による高速な追記を行います
'* 注意事項：元がバイト配列の場合は事前に、テキスト変換が必要です
'***************************************************************************************************
Private Sub AddCDPMessage(TextJsonCDP As String)
    With responseCDP
        '1. UTF-16変数に格納
        Mid$(.strBuffer, .AddCursor + 1) = TextJsonCDP

        '2. 次の蓄積位置を記録
        .AddCursor = .AddCursor + Len(TextJsonCDP)    '追加した文字数分をシフト
        .EndCursor = .AddCursor                       'テキスト変換による差分補正

        '3. 文字列メッセージとして取り出せるので、`True`に更新
        .ExistsNewRes = True
    End With
End Sub

'***************************************************************************************************
'* 機能　　：呼び出す度に1件1件、CDPメッセージを取り出します
'***************************************************************************************************
Private Function TakeCDPMessage() As String
    Const FromProcedureName As String = ThisClassName & ".TakeCDPMessage"


    With responseCDP
        '1. 次に蓄積し始める位置が先頭の場合は即抜け
        If .AddCursor = 0 Then printMsg WARN_, "There are no new responses.", FromProcedureName: Exit Function

        '2. 今の位置から`vbnullchar`の位置を探索
        Dim EndPos As Long
        EndPos = searchNull(.strBuffer, .StartCursor + 1)

        '3. 見つからないあるいは、`.AddCursor`を超える場合は、メッセージ取り出しできないので、抜ける
        If EndPos = 0 Or EndPos > .AddCursor Then printMsg WARN_, "There are new messages, but some are still missing.", FromProcedureName: Exit Function

        '4. その目印を元に、1件分返却
        TakeCDPMessage = Mid$(.strBuffer, .StartCursor + 1, EndPos - .StartCursor - 1)

        '5. 次の検索開始位置を更新
        If .AddCursor = EndPos Then
            '次に蓄積し始める位置にたどり着いちゃったら、カーソル情報をリセットしておく
            .EndCursor = .EndCursor - .AddCursor
            .AddCursor = 0
            .StartCursor = 0
            .ExistsNewRes = False   '有効な文字列メッセージは全部取り出せたので`False`に更新

            printMsg Debug_, "All accumulated CDPmessages have been processed. Resetting cursor information.", FromProcedureName
        Else
            '次の取り出しに備えて更新
            .StartCursor = EndPos
        End If
    End With
End Function

Private Function searchNull(checkString As String, StartPos As Long) As Long
'------------------------------------------------------------
' CDP messages received from chrome are null-terminated
' Updated: 25/10/25: Daniel Polak - new faster version
'------------------------------------------------------------

    Dim lngPos As Long

    If LenB(checkString) = 0 Then Exit Function
    lngPos = InStr(StartPos, checkString, vbNullChar, vbBinaryCompare)
    If lngPos > 0 Then
        searchNull = lngPos
    Else
        searchNull = 0
    End If

End Function



'***************************************************************************************************
'                             ■■■ 各種CDPメッセージ取り出し ■■■
'***************************************************************************************************
'* 機能　　：パイプから、データ欠損がなくなるまで、ループして取り出していきます
'---------------------------------------------------------------------------------------------------
'* 返り値　：受信APIを呼び出した回数
'* 引数　　：LimitCallAPI   `ReadFile`を呼び出す回数に上限を設けます。0で上限なしです
'            StopPipeError  `True` ：`PeekNamedPipe` OR `ReadFile`いずれかに、エラーがあったら停止します
'                           `False`：`PeekNamedPipe` OR `ReadFile`いずれかに、エラーがあっても停止しません
'                                    別途、`LastError○○`で後で確認可能です
'
'            destruction    `True` :ストリームに蓄積しません。破棄用にどうぞ。この場合、メッセージの終端null文字を検出し次回の受信サイズが0になるまでループします
'                           `False`:ストリームに蓄積し、ID、イベント解析に備えます
'***************************************************************************************************
Private Function TakePipe(LimitCallAPI As Long, StopPipeError As Boolean, destruction As Boolean) As Long
    Const FromProcedureName As String = ThisClassName & ".TakePipe"


    Dim intRes As Long
    printMsg Trace_, "Starts retrieving data from the pipe...", FromProcedureName

    '「終端null文字があって尚且つ、受信データ0」か「API呼び出し回数上限数」が来るまで、ループ受信を行います
    Dim EOvbNullChar As Boolean: EOvbNullChar = True  '初期化
    Do
        '一定の回数ごとに`DoEvents`を呼ぶ。※初回ループは、必ず呼ぶ
        '※こうしないと数秒後に、「応答なし」がでるためその措置
        If TakePipe Mod RunDoEventsCount = 0 Then DoEvents
        TakePipe = TakePipe + 1


        'std系の中身を出力
        viewStdoutAndStderr

        '受信処理
        intRes = readPipeCDP(EOvbNullChar, destruction) '※内部で、`ADODB.Stream`へバイト配列が蓄積されます
        printMsg Trace_, "ResSize = " & intRes, FromProcedureName

        '返り値チェック
        If intRes > 0 Then
            '破棄モードかの判定 ※ログメッセージ分岐のみ
            If destruction Then
                '解析などせず、そのまんま出して破棄します
                printMsg Trace_, "Discarding data in pipe...", FromProcedureName
            Else
                '中身の解析に備えて、蓄積準備
                printMsg Trace_, "Storing received messages...", FromProcedureName
            End If
        Else
            'データなしの場合は、エラーコードチェックを行う
            If LastPipeError.PeekNamedPipe Then
                'PeekNamedPipe にてエラーがあった場合
                printMsg ERROR_, "Error PeekNamedPipe in readProcCDP. ErrorCode:" & LastPipeError.PeekNamedPipe & " - " & WinApiError.GetMessage(LastPipeError.PeekNamedPipe, "kernel32"), FromProcedureName, doRaiseError:=StopPipeError
                Exit Function

            ElseIf LastPipeError.ReadFile Then
                'ReadFile にてエラーがあった場合
                printMsg ERROR_, "Error ReadFile in readProcCDP. ErrorCode:" & LastPipeError.ReadFile & " - " & WinApiError.GetMessage(LastPipeError.ReadFile, "kernel32"), FromProcedureName, doRaiseError:=StopPipeError
                Exit Function

            Else
                'パイプ内は空
                printMsg Trace_, "The ReadFile is currently empty.", FromProcedureName

            End If
        End If

        '`EOvbNullChar`状態にかかわらず、上限に達したら抜ける
        If LimitCallAPI > 0 Then
            If TakePipe >= LimitCallAPI Then printMsg Debug_, "Exiting now because the maximum number of `ReadFile` calls has been reached. Limit: " & LimitCallAPI, FromProcedureName: Exit Function
        End If

    Loop Until EOvbNullChar And intRes < 1
    printMsg Trace_, "Finished getting data from the pipe.", FromProcedureName

End Function

'***************************************************************************************************
'* 機能　　：WebSocketから、データ欠損がなくなるまで、ループして取り出していきます
'---------------------------------------------------------------------------------------------------
'* 返り値　：受信APIを呼び出した回数
'* 引数　　：LimitCallAPI       `recv`を呼び出す回数に上限を設けます。0で上限なしです
'            StopWebSocketError `True` ：WebSocketに、エラーがあったら停止します
'                               `False`：WebSocketに、エラーがあっても停止しません
'                                        別途、`LastError○○`で後で確認可能です。統合の都合上、エラー変数名はPipe準拠です
'
'            destruction        `True` :ストリームに蓄積しません。破棄用にどうぞ
'                               `False`:ストリームに蓄積し、ID、イベント解析に備えます
'---------------------------------------------------------------------------------------------------
'* 注意事項：WebSocketの仕様上、このメソッド内で途中中断すると、同じWinSockハンドルでの復帰ができなくなる可能性があります
'***************************************************************************************************
Private Function TakeWebSocket(LimitCallAPI As Long, StopWebSocketError As Boolean, destruction As Boolean) As Long
    Const FromProcedureName As String = ThisClassName & ".TakeWebSocket"


    Dim intRes As Long
    printMsg Trace_, "Starts retrieving data from the WebSocket...", FromProcedureName

    '「終了サインかつ、受信データなし」か「API呼び出し回数上限数」になるまで、ループ受信を行います
    Dim isFIN As Boolean: isFIN = True  '初期化
    Do
        '一定の回数ごとに`DoEvents`を呼ぶ。※初回ループは、必ず呼ぶ
        '※こうしないと数秒後に、「応答なし」がでるためその措置
        If TakeWebSocket Mod RunDoEventsCount = 0 Then DoEvents
        TakeWebSocket = TakeWebSocket + 1


        '受信処理
        intRes = viaWebSocket.GetAsyncMessage(isFIN, destruction)   '※内部で`WithEvents`が走り、そこで`ADODB.Stream`へバイト配列が蓄積されます

        '返り値チェック
        If intRes > 0 Then
            '破棄モードかの判定
            If destruction Then
                '解析などせず、そのまんま出して破棄します
                printMsg Trace_, "Discarding data in WebSocket...", FromProcedureName
            Else
                '中身の解析に備えて、蓄積準備
                '※実際は、`GetAsyncMessage`内のRaiseEventでやってるが便宜上。
                printMsg Trace_, "Storing received messages...", FromProcedureName

                '受信データの種類が切断要求の場合は、切断処理を行う
                If viaWebSocket.LastBufferType = ConnectionCloseFrame Then
                    'ハンドル情報テーブルも削除
                    CloseHandleBrowser

                    'エラー表示
                    printMsg ERROR_, "Disconnected because a disconnection request was received from the Chromium browser.", FromProcedureName, doRaiseError:=StopWebSocketError

                    'もう有効なハンドルではないため、抜ける
                    Exit Function
                End If
            End If
        Else
            'データなしの場合は、エラーコードチェックを行う
            If viaWebSocket.IsErrorStylePeekNamedPipe Then
                'ioctlsocket にてエラーがあった場合
                LastPipeError.PeekNamedPipe = viaWebSocket.IsErrorStylePeekNamedPipe    'エラーコードを同期させておく
                printMsg ERROR_, "Error ioctlsocket in GetAsyncMessage. ErrorCode:" & viaWebSocket.IsErrorStylePeekNamedPipe & " - " & WinApiError.GetMessage(viaWebSocket.IsErrorStylePeekNamedPipe, "ws2_32"), FromProcedureName, doRaiseError:=StopWebSocketError
                Exit Function

            ElseIf viaWebSocket.IsErrorStyleReadFile Then
                'recv にてエラーがあった場合
                LastPipeError.ReadFile = viaWebSocket.IsErrorStyleReadFile              'エラーコードを同期させておく
                printMsg ERROR_, "Error recv in GetAsyncMessage. ErrorCode:" & viaWebSocket.IsErrorStyleReadFile & " - " & WinApiError.GetMessage(viaWebSocket.IsErrorStyleReadFile, "ws2_32"), FromProcedureName, doRaiseError:=StopWebSocketError
                Exit Function

            Else
                'パイプ内は空あるいは、WebSocketフレーム単位としてまだ届いていない
                printMsg Trace_, "The WebSocket is currently empty.", FromProcedureName

            End If
        End If

        '`isFIN`状態にかかわらず、上限に達したら抜ける
        If LimitCallAPI > 0 Then
            If TakeWebSocket >= LimitCallAPI Then printMsg Debug_, "Exiting now because the maximum number of `recv` calls has been reached. Limit: " & LimitCallAPI, FromProcedureName: Exit Function
        End If

    Loop Until isFIN And intRes < 1

End Function

'***************************************************************************************************
'* 機能　　：WebView2からの、保留中のコールバックを処理させます
'---------------------------------------------------------------------------------------------------
'* 返り値　：受信APIを呼び出した回数
'* 引数　　：LimitCallDoEvents  `DoEvents`を呼び出す回数に上限を設けます。0で上限なしです
'            StopApiError       (このモードでは未使用。Pipe/WebSocket版とのシグネチャ統一のためだけに存在)
'
'            destruction        `True` :今回`DoEvents`中に届いたメッセージも蓄積せず、破棄します
'                               `False`:蓄積し、ID、イベント解析に備えます
'---------------------------------------------------------------------------------------------------
'* 詳細説明：WebView2のコールバックは`DoEvents`実行中に(同期的に)発火する。`PeekNamedPipe`の
'            ような「残量チェック」の手段がないため、カーソルの変化がなかったら即抜けするロジックにする
'* 注意事項：WebView2のコールバックの仕様上、このメソッド以外でも次の状況で、メッセージ受信が入ることがあります
'            ・任意のところで`DoEvents`
'            ・マクロ自体は終わってるが、`Userform`は開きっぱなし
'***************************************************************************************************
Private Function TakeWebView2(LimitCallDoEvents As Long, StopApiError As Boolean, destruction As Boolean) As Long
    Const FromProcedureName As String = ThisClassName & ".TakeWebView2"


    printMsg Trace_, "Starts retrieving data from the WebView2...", FromProcedureName

    '1. WebView2のCDP受信設定を施す
    With viaWebView2
        '1-1. 破棄設定をセット
        .destructionCDP = destruction

        '1-2. 件数をリセット
        .ResetResCountCDP
    End With

    '2. 受信処理
    Dim BeforeEndCursor As Long
    Do
        '2-1. 内部でWebView2のコールバックを呼ぶ試行を行う。溜まってる場合、そこに仕込んだ`RaiseEvent`で、CDPメッセージを蓄積させる処理にワープします
        '・`DoEvents`自体がイベント発火のきっかけになることから、「一定回数ごとに`DoEvents`」といったことはしません
        '・1`DoEvents`≠1CDPメッセージです。1回の`DoEvents`であっても、複数CDP受信することがあります。概念的には`Pipe`と一緒です
        DoEvents
        TakeWebView2 = TakeWebView2 + 1

        '2-2. 受信回数の変化がない場合は、ループから抜ける
        If BeforeEndCursor = viaWebView2.ResCountCDP Then Exit Do

        '2-3. 上限に達したら、ループから抜ける
        If LimitCallDoEvents > 0 Then
            If TakeWebView2 >= LimitCallDoEvents Then printMsg Debug_, "The maximum limit of " & LimitCallDoEvents & " items has been reached, so the procedure will now be exited.", FromProcedureName: Exit Do
        End If

        '2-4. 前回値を記録
        BeforeEndCursor = viaWebView2.ResCountCDP
    Loop

    '3. WebView2のCDP受信設定をリセット
    With viaWebView2
        '3-1. 破棄しないようにする
        '※マクロが休んでいる間や`UserForm`が開きっぱの間に届いた分は、処理出来るようにバッファーに残すため
        .destructionCDP = False

        '3-2. 件数をリセット
        .ResetResCountCDP
    End With
End Function

'***************************************************************************************************
'* 機能　　：CDPからバイト配列を一括で受け取り、テキストに変換します
'---------------------------------------------------------------------------------------------------
'* 引数　　：LimitCallReceiveCount  各受信APIに対する受信回数上限を設定します。0で上限なしです。
'            StopApiError           `True` ：`PeekNamedPipe` OR `ReadFile`いずれかに、エラーがあったら停止します
'                                   `False`：`PeekNamedPipe` OR `ReadFile`いずれかに、エラーがあっても停止しません
'                                            別途、`LastError○○`で後で確認可能です。統合の都合上、エラー変数名はPipe準拠です
'
'            destruction            `True` :ストリームに蓄積しません。破棄用にどうぞ。`responseCDP.ExistsNewRes`は`False`になり貯まってたCDPメッセージも消滅させます
'                                   `False`:ストリームに蓄積し、ID、イベント解析に備えます。新規データがあれば、`responseCDP.ExistsNewRes`が`True`になります。
'***************************************************************************************************
Private Sub AnalyzeCDP(LimitCallReceiveCount As Long, StopApiError As Boolean, destruction As Boolean)
    Const FromProcedureName As String = ThisClassName & ".AnalyzeCDP"


    '1. 通信モードに応じてPipe/WebSocket/WebView2分岐し、受信メッセージバイト配列の取り出し
    '※破棄モード時は、今来てる受信分も捨てるため受信上限なしにする
    Dim ReceiveCount As Long
    Select Case False
        '※`LimitCallReceiveCount`と`destruction`の辻褄合わせは、`AnalyzeCDP`を呼び出す側責務
        Case viaWebSocket Is Nothing:   ReceiveCount = TakeWebSocket(LimitCallReceiveCount, StopApiError, destruction)
        Case viaWebView2 Is Nothing:    ReceiveCount = TakeWebView2(LimitCallReceiveCount, StopApiError, destruction)
        Case Else:                      ReceiveCount = TakePipe(LimitCallReceiveCount, StopApiError, destruction)
    End Select

    '2. 破棄モード時の追加処理
    If destruction Then
        '2-1. 独自のバッファー管理情報をリセット
        With responseCDP
            .AddCursor = 0
            .StartCursor = 0
            .EndCursor = 0
            .ExistsNewRes = False
        End With

        '2-2. `ADODB.Stream`のリセット
        CDPPipeStream.Position = 0
        printMsg Trace_, "I have discarded the new data as well as the accumulated data.", FromProcedureName
    Else
        '2-1. `ReadFile` or `recv` で得たバイト配列をテキストに変換させ、メッセージ処理を準備させる
        'WebView2モードは、`viaWebView2_CDPMessageReceived`が`responseCDP.strBuffer`へ直接書き込む
        'ため、`CDPPipeStream`経由のテキスト変換(`ReadyCDPMessage`)は不要かつ不整合の元になるので
        '呼ばない
        If viaWebView2 Is Nothing Then Call ReadyCDPMessage
    End If

    '3. ログ化
    If destruction Then
        printMsg Trace_, "The disposal of the accumulated CDP data has been completed. Count: " & ReceiveCount, FromProcedureName
    Else
        printMsg Trace_, "Preparation for CDPmessage analysis is complete.", FromProcedureName
    End If
End Sub



'***************************************************************************************************
'                               ■■■ レスポンス捌き ■■■
'***************************************************************************************************
'* 機能　　：`responseCDP.strBuffer`内から、1件分のメッセージ解析を行い、イベント発火まで行います
'---------------------------------------------------------------------------------------------------
'* 返り値  ：1件のメッセージを`RaiseEvent`した時に`True`となります
'---------------------------------------------------------------------------------------------------
'* 詳細説明：イベントデータ or CDP-Jsonコマンド結果 or 構文エラー の確認をし、`RaiseEvent`で1件分、発信します
'* 注意事項：このメソッドを使う際は、新着受信の`AnalyzeCDP`、新着確認の`NewResCDP`を駆使した制御が必要です
'***************************************************************************************************
Private Function TakeEvent() As Boolean
    Const FromProcedureName As String = ThisClassName & ".TakeEvent"


    '1. ログによるレスの確認
    Dim tmp As String: tmp = TakeCDPMessage
    If StrPtr(tmp) = 0 Then printMsg WARN_, "The message is incomplete, so `RaiseEvent` will not be called.", FromProcedureName: Exit Function
    If currentLog.seeRawSendMsgDbg Then printMsg Debug_, "Result - CDP          : " & tmp, FromProcedureName  'Only enable if needs to see every raw JS message for debugging/development

    '2. 受信データを`RaiseEvent`するプロシージャへ委託
    If DirectWebDriverBiDiMode Then
        RaiseEvent DirectWebDriverBiDiRes(tmp)
    Else
        Call BrowserReceivedDataCheck(tmp)
    End If

    printMsg Trace_, "I triggered one `RaiseEvent`.", FromProcedureName
    TakeEvent = True
End Function

'***************************************************************************************************
'* 機能　　：`responseCDP.strBuffer`内にある全メッセージ解析を行い、イベント発火まで行います
'---------------------------------------------------------------------------------------------------
'* 返り値  ：`RaiseEvent`した回数
'* 引数　　：CallCountLimitRaiseEvent   0     ：貯まってる完成済みCDPメッセージを全て、`RaiseEvent`します
'                                       +1以上：何個の完成CDPメッセージごとに`TakesEvents`から抜けるかの数。少しずつ`RaiseEvent`して、特定のイベントが来たらそこで割り込みしやすくなる調整となります。
'
'            CallCountLimitReceive      -1以下：CDPメッセージの終端が来て、次の受信でサイズ0になるまで繰り返し、受信を継続します
'                                       0     ：受信APIを呼びません
'                                       +1以上：メッセージ欠け状態に関わらず、その回数まで受信呼び出しを制限します。ネットワーク監視等で連続的にデータが流れた際、`TakeEvents`内部に居続ける問題に対処できます。ただし、「CDPメッセージの終端が来て、次の受信でサイズ0」を先に満たした場合はこっちを優先して抜けます。
'
'            StopApiError               `True` ：`PeekNamedPipe` OR `ReadFile`いずれかに、エラーがあったら停止します
'                                       `False`：`PeekNamedPipe` OR `ReadFile`いずれかに、エラーがあっても停止しません
'                                               別途、`LastError○○`で後で確認可能です
'
'            destruction                `True` :メッセージ解析をせずに、受信APIに溜まったデータの取り出しのみ行います。いわゆる破棄モードです。
'                                       `False`:ID、イベント解析を行いつつ、`CallCountLimitReceive`に応じて、溜まったデータの取り出しも並行して行います
'---------------------------------------------------------------------------------------------------
'* 詳細説明：・イベントデータ or CDP-Jsonコマンド結果 or 構文エラー の確認をし、各種`RaiseEvent`発信します
'            ・新規メッセージ取り出し&チェックから全件イベント発火まで一通り、行えます
'* 注意事項：`destruction:=True`にした場合、この時に来たCDPメッセージはもちろん、整合性を保つためバッファーにたまったCDPメッセージも破棄します。
'            `destruction:=True`を行う前に、貯まってるメッセージに必要な処理がある場合は`CallCountLimitReceive:=0`とすることで、受信APIによる追加CDPめっせを受け取らずに残ってるCDPメッセージ処理といったことも可能です
'***************************************************************************************************
Friend Function TakeEvents(CallCountLimitRaiseEvent As Long, CallCountLimitReceive As Long, StopApiError As Boolean, destruction As Boolean) As Long
    Const FromProcedureName As String = ThisClassName & ".TakeEvents"


    '1. CDPからバイト配列を受け取り、テキストへ変換
    If destruction Then
        '破棄の場合は内部で、受信サイズ0になるまでループ処理する
        AnalyzeCDP 0, StopApiError, True
        Exit Function
    Else
        '必要に応じてたCDP受信処理をする
        If CallCountLimitReceive <> 0 Then AnalyzeCDP CallCountLimitReceive, StopApiError, False
    End If

    '2. 新規メッセージがあれば、ループで全てを取り出し終わるまで、`RaiseEvent`します
    Dim ResCounter  As Long, LoopCounter As Long
    Do While responseCDP.ExistsNewRes
        '2-1. 一定の回数ごとに`DoEvents`を呼ぶ。※初回ループは、必ず呼ぶ
        '※こうしないと数秒後に、「応答なし」がでるためその措置
        If LoopCounter Mod RunDoEventsCount = 0 Then DoEvents
        LoopCounter = LoopCounter + 1

        '2-2. 1個ずつ取り出して`RaiseEvent`するプロシージャへ
        printMsg Debug_, "Executing the " & LoopCounter & " `RaiseEvent`...", FromProcedureName
        If TakeEvent Then
            ResCounter = ResCounter + 1
        Else
            '`responseCDP.ExistsNewRes:=True`なのに失敗してたら追加の受信APICallが必要なので、次の呼び出し側に委託する方針とし、抜ける
            printMsg WARN_, "There are new messages, but they are not yet complete. Additional `TakeEvents` are required.", FromProcedureName: Exit Do
        End If

        '2-3. 上限に達したら抜ける
        If CallCountLimitRaiseEvent > 0 Then
            If ResCounter >= CallCountLimitRaiseEvent Then printMsg Debug_, "Exiting now because the maximum number of `RaiseEvent` calls has been reached.", FromProcedureName: Exit Do
        End If
    Loop

    '3. CDPメッセージ処理件数をログ化し、実際に`RaiseEvent`した回数も返す
    If ResCounter Then
        printMsg Debug_, "Executed " & ResCounter & " `RaiseEvent` calls.", FromProcedureName
    Else
        printMsg Trace_, "There were no messages received this time.", FromProcedureName
    End If
    TakeEvents = ResCounter
End Function

'***************************************************************************************************
'* 機能　　：ブラウザからの受信データの構造をチェックし、各クラスへイベント発信をします
'---------------------------------------------------------------------------------------------------
'* 引数　　：CDPJsonString          1件分のJson形式文字列のブラウザからのイベントやCDP-Jsonコマンド結果
'---------------------------------------------------------------------------------------------------
'* 詳細説明：イベントデータ or CDP-Jsonコマンド結果 or 構文エラー の確認をし、各種`RaiseEvent`で発信します
'* 注意事項：構文エラーの場合、不整合により不安定につながるため、エラーで停止します
'***************************************************************************************************
Private Sub BrowserReceivedDataCheck(CDPJsonString As String)
    Const FromProcedureName As String = ThisClassName & ".BrowserReceivedDataCheck"


    Dim ResultCommandID As Long, AsynchronousEventName As String, sessionID As String
    Dim CDPNode As BiDiCDPJConv: Set CDPNode = BiDiCDPJConv.Parse(CDPJsonString)

    '--------- 1. ブラウザからのイベントか？ ---------
    If CDPNode.ExistsKey("method") Then
        '非同期イベント名を取得
        AsynchronousEventName = CDPNode.StringKey("method")

        '--------- 2. タブに対する非同期イベントか？ ---------
        If CDPNode.ExistsKey("sessionId") Then
            'タブに対する非同期イベントとして発信
            sessionID = CDPNode.StringKey("sessionId")
            RaiseEvent CDPContextEvent(AsynchronousEventName, CDPJsonString, sessionID)
        Else
            'ブラウザに対する非同期イベントとして発信
            RaiseEvent CDPBrowserEvent(AsynchronousEventName, CDPJsonString)
        End If
    Else
        '--------- 2. `id`項目があるか？ ---------
        If CDPNode.ExistsKey("id") Then
            'id値を取得
            ResultCommandID = CDPNode.NumberKey("id")

            '--------- 3. タブに対するCDP-Jsonコマンド結果か？ ---------
            If DictionarySessionID.Exists(ResultCommandID) Then    '`id`項目での`sessionId`checkは、送信時に登録した`Dictionary`checkに委ねる
                'タブに対するコマンド結果として発信
                sessionID = DictionarySessionID(ResultCommandID)
                RaiseEvent CDPContextID(ResultCommandID, CDPJsonString, sessionID)

                '発信したので削除しておく
                DictionarySessionID.Remove (ResultCommandID)
            Else
                'ブラウザに対するコマンド結果として発信
                RaiseEvent CDPBrowserID(ResultCommandID, CDPJsonString)
            End If
        Else
            '`method`も`id`項目もない場合、CDP-Jsonコマンドの構文エラーとして返った可能性があるとし、不整合を防ぐため、エラーで止める
            printMsg ERROR_, "A syntax error was detected when executing with ExecuteCDP/ExecuteCDPAsync. Processing was interrupted to prevent inconsistencies." & vbCrLf & "> " & CDPJsonString, FromProcedureName, doRaiseError:=True
        End If
    End If
End Sub



'***************************************************************************************************
'                             ■■■ 各種設定情報読み取り ■■■
'***************************************************************************************************
'---------------------------------------------------------------------------------------------------
' [ SECTION ] ローカル起動時のいくつかのハンドル情報
'---------------------------------------------------------------------------------------------------
'***************************************************************************************************
'* 機能　　：：ローカル環境で、ブラウザ起動した際の、`hProcess`を取得します
'***************************************************************************************************
Friend Property Get Connection_hProcess() As LongPtr           '
    Connection_hProcess = hProcess
End Property

'***************************************************************************************************
'* 機能　　：ローカル環境で、ブラウザ起動した際の、`ProcessID`を取得します
'***************************************************************************************************
Friend Property Get Connection_dwProcessId() As LongPtr
    Connection_dwProcessId = dwProcessId
End Property

'---------------------------------------------------------------------------------------------------
' [ SECTION ] 最後のエラー情報
'---------------------------------------------------------------------------------------------------
'***************************************************************************************************
'* 機能　　：`PeekNamedPipe`系、使用時のエラーコード
'***************************************************************************************************
Friend Property Get LastErrorPeekNamedPipe() As Long
    LastErrorPeekNamedPipe = LastPipeError.PeekNamedPipe
End Property

'***************************************************************************************************
'* 機能　　：`ReadFile`系、使用時のエラーコード
'***************************************************************************************************
Friend Property Get LastErrorReadFile() As Long
    LastErrorReadFile = LastPipeError.ReadFile
End Property

'***************************************************************************************************
'* 機能　　：`WriteFile`系、使用時のエラーコード
'***************************************************************************************************
Friend Property Get LastErrorWriteFile() As Long
    LastErrorWriteFile = LastPipeError.WriteFile
End Property

'---------------------------------------------------------------------------------------------------
' [ SECTION ] その他
'---------------------------------------------------------------------------------------------------
'***************************************************************************************************
'* 機能　　：前回の`TakeEvents`が、VBA側に処理しきれずに残したものがあるか？
'---------------------------------------------------------------------------------------------------
'* 詳細説明：・`True`なら、間を空けずにもう一度`TakeEvents`を呼ぶサインです
'            ・`False`でも「ブラウザから何も来ていない」とは限りません。VBAは`TakeEvents`を呼んだ時しか
'              受信しないため、まだ受け取っていないメッセージは、次の`TakeEvents`内の`AnalyzeCDP`で届きます
'* 注意事項：「各種上限設定」によって、残るものが変わります
'            Receive=0, RaiseEvent=0  : 何も残らない(常に`False`)
'            Receive=0, RaiseEvent>=1 : `RaiseEvent`しきれなかった、完成したメッセージ
'            Receive>=1               : 上記に加えて、受信途中のメッセージの断片
'                                       ※断片だけが残っている場合、次の`TakeEvents`で`RaiseEvent`が0回のこともあります
'***************************************************************************************************
Friend Property Get UnprocessedCDP() As Boolean
    UnprocessedCDP = responseCDP.ExistsNewRes
End Property

'***************************************************************************************************
'* 機能　　：アクティブな接続情報の識別名称を取得
'***************************************************************************************************
Friend Property Get CurrentUserName() As String
    CurrentUserName = m_UserName
End Property



'***************************************************************************************************
'                               ■■■ その他ヘルパーメソッド ■■■
'***************************************************************************************************
Private Sub printMsg(LogLevel_ As LogLevelName, strMsg As String, From As String, Optional isHeader As Boolean = False, Optional doRaiseError As Boolean = False)
    Const LogFileExtension         As String = ".cdp.log"  'ログファイル拡張子


    CDPHelpers.printMsg LogLevel_, strMsg, From, LogFileExtension, m_LogID, isHeader, doRaiseError, currentLog.logPath
End Sub

'***************************************************************************************************
'* 機能　　：呼び出し時点での`CDPPipeStream`の中身をファイルに保存します
'---------------------------------------------------------------------------------------------------
'* 引数    ：FolderPath 保存フォルダ名
'            LogName    保存ログ名
'---------------------------------------------------------------------------------------------------
'* 詳細説明：デバック用としてお使い下さい
'* 注意事項：`ReadyCDPMessage`を行うたびに上書きする点に注意。Public的には、`TakeEvents`で上書きします
'***************************************************************************************************
Friend Sub SaveCDPPipeStream(FolderPath As String, FileName As String)
    With CDPPipeStream
        '1, 今の位置を記録
        Dim tmpPos As Long: tmpPos = .Position
        .SetEOS

        '2. 保存
        .Position = 0
        .SaveToFile FolderPath & "\" & FileName, 2

        '3. 元に戻す
        .Position = tmpPos
    End With
End Sub



'***************************************************************************************************
'                               ■■■ 初期化/後始末処理 ■■■
'***************************************************************************************************
'* 機能　　：各種設定を適用します
'***************************************************************************************************
Private Sub Class_Initialize()
    '--------------------- 1. 初期バッファー設定 ---------------------
    '  文字列バッファーの初期化
    With responseCDP
        .length = InitialBuffer + dwAllocationGranularity   'メモリアロケーション粒度を考慮
        .strBuffer = String$(.length, vbNullChar)
    End With

    '  バイト配列バッファーの初期化
    ReDim binBuffer(InitialBuffer - 1) As Byte
    Set CDPPipeStream = CreateObject("ADODB.Stream")
    With CDPPipeStream
        .Type = 1           ' adTypeBinary
        .Open
        .Write binBuffer    ' 疑似的に大きめのバッファーを確保
        .Position = 0       ' カーソルだけ先頭に戻す
        .SetEOS             ' 終端（EOS）としてマークする
    End With
    '-----------------------------------------------------------------

    '2. ログID設定
    m_LogID = "COID" & Format(Rnd * 1000, "000")

    '3. UTF8変換モードを設定
    Set Utf8Converter = New CharacterCodeConversion

    '4. コマンドIDに紐づくSessionIDの管理を初期化
    Set DictionarySessionID = New Dictionary
End Sub

Private Sub Class_Terminate()
    'ストリームをClose
    CDPPipeStream.Close
    Set CDPPipeStream = Nothing '役目を終えたので、Windowsにメモリを返してあげる

    'グローバル変数をクリア
    CDPHelpers.ClearGlobalVariables
End Sub



'***************************************************************************************************
'                              ■■■ HISTORICAL ARCHIVE ■■■
'***************************************************************************************************
' かつて、VBAのJSONパース制限と戦うため、極限の位置計算によって
' 巨大データから必要項目を1ミリ秒で撃ち抜いていた伝説のロマンコード。
' ゼロコピーパーサー(vbacollective/json)の導入に伴い、ここに栄誉を称え封印する。
' 2026/06/28 退役
'
' 消すのがなんかもったいないので、残しておきます。※`Github`に残るだろ、というクレームは受け付けません
'***************************************************************************************************
'* 機能　　：ブラウザからの受信データの構造をチェックする際の1つ、`id`チェックを行います
'---------------------------------------------------------------------------------------------------
'* 返り値  ：存在有無論理値
'* 引数　　：JsonString         CDPのレスポンス(Json文字列そのまんま)
'            idValueContents    コマンド結果のID値を格納する変数(参照渡しによって返します)
'---------------------------------------------------------------------------------------------------
'* 詳細説明：`{"id":27,"result":{"result":...`という感じで返るので、`InStr`による探索で抜き出します
'***************************************************************************************************
'Private Function GetContentsID(jsonString As String, ByRef idValueContents As Long) As Boolean
'    Const FromProcedureName As String = ThisClassName & ".GetContentsID"
'
'
'    '検索設定
'    Const SearchKeyName     As String = "id"    '検索文字列
'    Const StartSearchPos    As Long = 3         'あるべき位置
'
'
'    '1. 文字列を探索
'    Dim StartPos As Long
'    StartPos = InStr(StartSearchPos, jsonString, SearchKeyName)
'
'    '2. 所定の位置にない場合は、存在しないとし、抜ける
'    '下記の例に基づき、3文字目にない場合は、コマンド結果ではないとして、扱います。
'    '・{"id":27,"result":{"result":...
'    '・{"id":57,"error":{"code":...
'    If StartPos = StartSearchPos Then
'        GetContentsID = True
'
'        '3. 開始位置をうまい具合にずらす
'        StartPos = StartSearchPos + Len(SearchKeyName) + Len(""":") '「id":」分、ずらすイメージ
'
'        '4. ID値の終点を求める
'        Dim EndPos As Long
'        EndPos = InStr(StartPos, jsonString, ",")
'
'        '5. ID値を取り出す
'        idValueContents = Mid(jsonString, StartPos, EndPos - StartPos)
'        printMsg Trace_, "This response is the command result. ID:" & idValueContents, FromProcedureName
'    Else
'        GetContentsID = False
'        printMsg Trace_, "This response does not have an `id`.", FromProcedureName
'    End If
'End Function
'
''***************************************************************************************************
''* 機能　　：ブラウザからの受信データの構造をチェックする際の1つ、`method`チェックを行います
''---------------------------------------------------------------------------------------------------
''* 返り値  ：存在有無論理値
''* 引数　　：JsonString             CDPのレスポンス(Json文字列そのまんま)
''            methodValueContents    非同期イベントのメソッド名(参照渡しによって返します)
''---------------------------------------------------------------------------------------------------
''* 詳細説明：`{"method":"Network.dataReceived","params":{"...`という感じで返るので、`InStr`による探索で抜き出します
''***************************************************************************************************
'Private Function GetContentsMethod(jsonString As String, ByRef methodValueContents As String) As Boolean
'    Const FromProcedureName As String = ThisClassName & ".GetContentsMethod"
'
'
'    '検索設定
'    Const SearchKeyName     As String = "method"    '検索文字列
'    Const StartSearchPos    As Long = 3             'あるべき位置
'
'
'    '1. 文字列を探索
'    Dim StartPos As Long
'    StartPos = InStr(StartSearchPos, jsonString, SearchKeyName)
'
'    '2. 所定の位置にない場合は、存在しないとし、抜ける
'    '下記の例に基づき、3文字目にない場合は、非同期イベントではないとして、扱います。
'    '・{"method":"Network.dataReceived","params":{"...
'    If StartPos = StartSearchPos Then
'        GetContentsMethod = True
'
'        '3. 開始位置をうまい具合にずらす
'        StartPos = StartSearchPos + Len(SearchKeyName) + Len(""":""") '「method":"」分、ずらすイメージ
'
'        '4. method名の終点を求める
'        Dim EndPos As Long
'        EndPos = InStr(StartPos, jsonString, """,")
'
'        '5. method名を取り出す
'        methodValueContents = Mid(jsonString, StartPos, EndPos - StartPos)
'        printMsg Trace_, "This response is an asynchronous event: " & methodValueContents, FromProcedureName
'    Else
'        GetContentsMethod = False
'        printMsg Trace_, "This response does not have an `method`.", FromProcedureName
'    End If
'End Function
'
''***************************************************************************************************
''* 機能　　：ブラウザからの受信データの構造をチェックする際の1つ、`sessionId`チェックを行います
''---------------------------------------------------------------------------------------------------
''* 返り値  ：存在有無論理値
''* 引数　　：JsonString         CDPのレスポンス(Json文字列そのまんま)
''            idValueContents    sessionId値を格納する変数(参照渡しによって返します)
''---------------------------------------------------------------------------------------------------
''* 詳細説明：`...},"sessionId":"0DB67B7FD7C79501E6FBA9752A68F35A"}`という感じで返るので、後方から抜き出します
''***************************************************************************************************
'Private Function GetContentsSessionId(jsonString As String, ByRef sessionIdValueContents As String) As Boolean
'    Const FromProcedureName As String = ThisClassName & ".GetContentsSessionId"
'
'
'    '検索設定
'    Const SearchKeyName     As String = "sessionId" '検索文字列
'    Const LenSessionID      As Long = 32            '現時点での、`sessionId`文字数
'
'    '検索開始位置を特定
'    Dim StartSearchPos As Long
'    StartSearchPos = Len(jsonString) - Len(SearchKeyName) - Len(""":""") - LenSessionID - Len("""}")   '「"sessionId":"0DB67B7FD7C79501E6FBA9752A68F35A"}」分、後ろに設定するイメージ
'
'    '負になってたら即抜け
'    If StartSearchPos < 0 Then
'        GetContentsSessionId = False
'        printMsg Trace_, "This response is the short command result for the browser.", FromProcedureName
'        Exit Function
'    End If
'
'    '1. 文字列検索
'    Dim StartPos As Long
'    StartPos = InStr(StartSearchPos, jsonString, Chr(34) & SearchKeyName & """:""")   '「"sessionId":"」で検索をかけるようにする
'
'    '2. 所定の位置にない場合は、存在しないとし、抜ける
'    If StartPos = StartSearchPos Then
'        GetContentsSessionId = True
'
'        '3. sessionId値を取り出す
'        sessionIdValueContents = Mid(jsonString, Len(jsonString) - LenSessionID - Len("""}") + 1, LenSessionID)  '「0DB67B7FD7C79501E6FBA9752A68F35A"}」分、後ろに設定するイメージ
'        printMsg Trace_, "This response is the command result for the tab. sessionId:" & sessionIdValueContents, FromProcedureName
'    Else
'        GetContentsSessionId = False
'        printMsg Trace_, "This response is the command result for the browser.", FromProcedureName
'    End If
'End Function
