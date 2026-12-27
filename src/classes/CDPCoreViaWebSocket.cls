VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CDPCoreViaWebSocket"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'***************************************************************************************************
'   `WebSocket`経由での、`Chrome DevTools Protocol`のやり取りに特化した専用Classモジュールです。
'                                  基本的には、ローカル専用です。
'   もし、LANを超えたネットを介した制御もしたい場合は、「edge://inspect/#devices」や、SSH、VPN(Tailscale等)側で設定して下さい。
'
'                    `CDPCore.cls`とやり取りしやすいように、工夫して組んでます。
'　基本的には、このClassオブジェクトの使いまわしはしない想定で組んでます。`deserialize`で疑似的な使い回しが可能なので、そちらをご利用ください
'
'   Chromiumとのやり取り前提として組んでる都合上、以下のロジック周りは意図的に省略してます
'   ・`FIN`判定：FINを常に1にして送っているから(web_socket_encoder.cc:170,38)
'   ・一部のOpcode処理
'
'====================== なんで、「WinHttpWebSocket○○」系のAPIを使わないの？ ======================
'   「WinHttpWebSocket○○」の場合、`ioctlsocket`や`PeekNamedPipe`と言った「覗き見機能」はなく、下記の2択しか選択肢がありません
'   ・OSの推奨する「非同期コールバック」
'     VBE（開発画面）で一時停止したり、デバッグでマクロを途中で止めたりした瞬間に、Excelごと警告なしでクラッシュしてしまいます。
'     現時点では､手動リセット用プロシージャをわざわざ実行するしかなく､忘れた途端､クラッシュして作業を失う可能性があります｡
'     AIの力を持ってしてもまだ完全には解消出来てません｡
'
'   ・同期モード
'     Peekがないから、データがまだ届いていないときに「頂戴！」と1行呼んだ瞬間、
'     Excelが「応答なし（白い画面）」になって完全にフリーズ（ブロッキング）して、泣く泣くタスクマネージャーで落とします。
'
'
'   悩みに悩んだ結果、「WinSock」でほぼ1から作り上げました。
'   これにより､Pipe版と同じロジックとして運用することが可能になりました｡
'***************************************************************************************************
Option Explicit



'***************************************************************************************************
'                                   ■■■ WindowsAPI宣言 ■■■
'***************************************************************************************************
' --- WinSock 2 API 宣言 ---
#If VBA7 Then
    Private Declare PtrSafe Function WSAStartup Lib "ws2_32.dll" (ByVal wVersionRequired As Integer, ByRef lpWSAData As WSAData) As Long
    Private Declare PtrSafe Function WSACleanup Lib "ws2_32.dll" () As Long
    Private Declare PtrSafe Function socket Lib "ws2_32.dll" (ByVal af As Long, ByVal socktype As Long, ByVal Protocol As Long) As LongPtr
    Private Declare PtrSafe Function closesocket Lib "ws2_32.dll" (ByVal s As LongPtr) As Long
    Private Declare PtrSafe Function Connect Lib "ws2_32.dll" Alias "connect" (ByVal s As LongPtr, ByRef Name As sockaddr_in, ByVal namelen As Long) As Long
    Private Declare PtrSafe Function Connect6 Lib "ws2_32.dll" Alias "connect" (ByVal s As LongPtr, ByRef Name As sockaddr_in6, ByVal namelen As Long) As Long
    Private Declare PtrSafe Function Send Lib "ws2_32.dll" Alias "send" (ByVal s As LongPtr, ByRef buf As Any, ByVal buflen As Long, ByVal Flags As Long) As Long
    Private Declare PtrSafe Function recv Lib "ws2_32.dll" (ByVal s As LongPtr, ByRef buf As Any, ByVal buflen As Long, ByVal Flags As Long) As Long
    Private Declare PtrSafe Function WSAStringToAddressW Lib "ws2_32.dll" (ByVal AddressString As LongPtr, ByVal AddressFamily As Long, ByVal lpProtocolInfo As LongPtr, ByRef lpAddress As Any, ByRef lpAddressLength As Long) As Long
    Private Declare PtrSafe Function ioctlsocket Lib "ws2_32.dll" (ByVal s As LongPtr, ByVal cmd As Long, ByRef argp As Long) As Long
    Private Declare PtrSafe Function setsockopt Lib "ws2_32.dll" (ByVal s As LongPtr, ByVal Level As Long, ByVal optname As Long, ByRef optval As Long, ByVal optlen As Long) As Long
#Else
    Private Declare Function WSAStartup Lib "ws2_32.dll" (ByVal wVersionRequired As Integer, ByRef lpWSAData As WSAData) As Long
    Private Declare Function WSACleanup Lib "ws2_32.dll" () As Long
    Private Declare Function socket Lib "ws2_32.dll" (ByVal af As Long, ByVal socktype As Long, ByVal protocol As Long) As Long
    Private Declare Function closesocket Lib "ws2_32.dll" (ByVal s As Long) As Long
    Private Declare Function connect Lib "ws2_32.dll" (ByVal sID As Long, ByRef Name As sockaddr_in, ByVal namelen As Long) As Long
    Private Declare Function Connect6 Lib "ws2_32.dll" Alias "connect" (ByVal s As Long, ByRef Name As sockaddr_in6, ByVal namelen As Long) As Long
    Private Declare Function send Lib "ws2_32.dll" (ByVal s As Long, ByRef buf As Any, ByVal buflen As Long, ByVal flags As Long) As Long
    Private Declare Function recv Lib "ws2_32.dll" (ByVal s As Long, ByRef buf As Any, ByVal buflen As Long, ByVal flags As Long) As Long
    Private Declare Function WSAStringToAddressW Lib "ws2_32.dll" (ByVal AddressString As Long, ByVal AddressFamily As Long, ByVal lpProtocolInfo As Long, ByRef lpAddress As Any, ByRef lpAddressLength As Long) As Long
    Private Declare Function ioctlsocket Lib "ws2_32.dll" (ByVal s As Long, ByVal cmd As Long, ByRef argp As Long) As Long
    Private Declare Function setsockopt Lib "ws2_32.dll" (ByVal s As Long, ByVal level As Long, ByVal optname As Long, ByRef optval As Long, ByVal optlen As Long) As Long
#End If

' --- WebView2をWebSocket経由制御するための宣言 ---
Private Declare PtrSafe Function SetEnvironmentVariableW Lib "kernel32" (ByVal lpName As LongPtr, ByVal lpValue As LongPtr) As Long



'***************************************************************************************************
'                                   ■■■ 各種構造体 ■■■
'***************************************************************************************************
' --- WinSock 2 構造体定義 ---
#If VBA7 And Win64 Then
    Private Type WSAData
        wVersion As Integer
        wHighVersion As Integer
        szDescription(0 To 256) As Byte
        szSystemStatus(0 To 128) As Byte
        iMaxSockets As Integer
        iMaxUdpDg As Integer
        lpVendorInfo As LongPtr
    End Type
#Else
    Private Type WSAData
        wVersion As Integer
        wHighVersion As Integer
        szDescription(0 To 256) As Byte
        szSystemStatus(0 To 128) As Byte
        iMaxSockets As Integer
        iMaxUdpDg As Integer
        lpVendorInfo As Long
    End Type
#End If

'IPv4 を扱うための構造体
Private Type sockaddr_in
    sin_family As Integer
    sin_port As Integer
    sin_addr As Long
    sin_zero(0 To 7) As Byte
End Type

'IPv6 を扱うための構造体
Private Type sockaddr_in6
    sin6_family   As Integer
    sin6_port     As Integer
    sin6_flowinfo As Long
    sin6_addr(0 To 15) As Byte
    sin6_scope_id As Long
End Type

'WebSocketのFrame単位を管理する独自構造体
Private Type WebSocketReceiveFrameManage
    PayloadLength   As Long             '今回来る1Frameのサイズ
    CurrentCursor   As Long             '`PayloadLength`のうち、どこまで書き込んだ？
    ValidTags       As Boolean          '有効なタグ中か？ペイロードデータ自体の欠け対策です
    isFIN           As Boolean          'FINフラグ
    opcode          As OpcodeRegistry   '「これはテキストだよ（1）」「バイナリだよ（2）」「切断要求だよ（8）」などのデータ種類
    FrameHeaderSize As Long             '今回のフレームヘッダーサイズ
End Type
Private m_WebSocketFrame As WebSocketReceiveFrameManage



'***************************************************************************************************
'                                   ■■■ 各種定数 ■■■
'***************************************************************************************************
'Opcode 一覧
Public Enum OpcodeRegistry
    ContinuationFrame           '`TextFrame`か、`BinaryFrame`の続きサイン。CDPでは届くことはない
    TextFrame                   '主役。Jsonテキストで届くので
    BinaryFrame                 '未使用。CDPは、Jsonテキストしか、届かないので
    ConnectionCloseFrame = 8    'こっちから、WebSocket切断合図を送るときには、使う。その場合は、向こうからも同じ`Close`応答も来る
    PingFrame                   'WinSockハンドル生存判定として使用
    PongFrame                   'こっちから、`Ping`を送らない限りは来ない
End Enum

'主要な、winsock定数
Private Const AF_INET       As Long = 2             ' 【住所の形式】IPv4アドレス形式（「127.0.0.1」などのお馴染みのIPアドレス形式）を使用する宣言
Private Const AF_INET6      As Long = 23            ' 【住所の形式】IPv6アドレス形式（「[::1]」等の見慣れないやつのIPアドレス形式）を使用する宣言
Private Const SOCK_STREAM   As Long = 1             ' 【データの送り方】データの順序と到着が確実に保証される「コネクション型（ストリーム）」を使用する宣言
Private Const IPPROTO_TCP   As Long = 6             ' 【通信プロトコル】世界標準の信頼性の高い「TCP/IPプロトコル」を使用する宣言
Private Const FIONREAD      As Long = &H4004667F    ' 受信可能バイト数
Private Const SOL_SOCKET    As Long = 65535         ' ソケットレベルのオプション
Private Const SO_RCVBUF     As Long = &H1002&       ' 受信バッファサイズ設定フラグ
Private Const MSG_WAITALL   As Long = &H8           ' 要求したバイト数のデータがすべて揃うか、エラーや接続終了が発生するまで関数の処理をブロック（待機）する上級者向け。いわゆる、Pipe版と同等の挙動
Private Const SOCKET_ERROR  As Long = -1            ' ioctlsocket や recv、send などの関数が失敗したことを示します

'各種トークン関係
Private Const DevToolsTokenName As String = "X-DevTools-Auth-Token"

'デフォルト値
Private Const D_port                As Long = 9222          'CDPでWebSocket制御する際のデフォルトポート
Private Const D_hostName            As String = "localhost" 'ローカルホスト名
Private Const D_IPv4                As String = "127.0.0.1" 'ローカルIPv4アドレス
Private Const D_IPv6                As String = "[::1]"     'ローカルIPv6アドレス
Private Const SwitchingProtocols    As Long = 101           'WebSocketへ切り替え成功コード

'その他
Private Const ThisClassName As String = "CDPCoreViaWebSocket"
Private Const RunPingSecond As Long = 5 '受信0による長いループ中に`SendPing`を挟む間隔秒数



'***************************************************************************************************
'                                   ■■■ イベント定義 ■■■
'***************************************************************************************************
'WebSocket受信発信機
Public Event readWebSocketCDP(res() As Byte, resSize As Long, EOS As Boolean)



'***************************************************************************************************
'                                   ■■■ 各種クラス変数 ■■■
'***************************************************************************************************
'--- 状態管理 ---
#If VBA7 Then
    Private m_hSocket As LongPtr    'WinSockハンドル
#Else
    Private m_hSocket As Long       'WinSockハンドル
#End If
Private m_WSAInitialized    As Boolean          'WinSockの初期化成功可否
Private m_IsConnected       As Boolean          '既にWebSocketに接続済みか？
Private m_LastReceiveContentBINARY() As Byte    '最後のWebSocketから得た完成受信データ(バイト配列)
Private m_resPong           As Boolean          '最後のPongを受信したか？

'ローカルブラウザ起動情報　※`ConnectCDPWithLocalBrowser`から起動した場合のみ特別に使用
Private dwProcessId         As LongPtr          'ローカルブラウザ起動時のプロセスID（`Shell` の戻り値）
Private hProcess            As LongPtr          '上記 PID から `OpenProcess` したハンドル

'ログ識別ID
Private m_LogID As String

'--- Pipe版に合わせたエラー有無判定 ---
Private Type ErrorCode
    StyleErrWriteFile       As Long  'データ送信時(Send)にてエラーになったか？
    StyleErrPeekNamedPipe   As Long  'データ存在有無(ioctlsocket)の確認でエラーになったか？
    StyleErrReadFile        As Long  'データを取り出してる最中(recv)にエラーになったか？
End Type
Private LastWinSockError   As ErrorCode

'--- 各種クラスオブジェクト ---
Private WebSocketReceiveStream  As Object                   'WebSocketバイトストリームを蓄積するオブジェクト
Private Utf8Converter           As CharacterCodeConversion  'UTF-8バイト配列に変換するオブジェクト



'***************************************************************************************************
'                                ■■■ check用プロパティ ■■■
'***************************************************************************************************
'* 機能    ：最後に受信したパケットのバッファタイプを確認します（Opcode仕様に準拠）
'***************************************************************************************************
Property Get LastBufferType() As OpcodeRegistry
    LastBufferType = m_WebSocketFrame.opcode
End Property

'***************************************************************************************************
'* 機能    ：このClassオブジェクトが既に、WebSocketによる接続中かを確認します
'***************************************************************************************************
Property Get Connected() As Boolean
    Connected = m_IsConnected
End Property

'***************************************************************************************************
'* 機能    ：`GetAsyncMessage`プロシージャ使用時、`ioctlsocket`でエラーが起こった際のエラーコード
'***************************************************************************************************
Property Get IsErrorStylePeekNamedPipe() As Long
    IsErrorStylePeekNamedPipe = LastWinSockError.StyleErrPeekNamedPipe
End Property

'***************************************************************************************************
'* 機能    ：`GetAsyncMessage`プロシージャ使用時、`recv`でエラーが起こった際のエラーコード
'***************************************************************************************************
Property Get IsErrorStyleReadFile() As Long
    IsErrorStyleReadFile = LastWinSockError.StyleErrReadFile
End Property

'***************************************************************************************************
'* 機能    ：ソケットが生きてるかを確認します
'***************************************************************************************************
Property Get isAvailability() As Boolean
    Const FromProcedureName As String = ThisClassName & ".isAvailability"


    'WinSock生存判定
    Dim tmp As Long
    If ioctlsocket(m_hSocket, FIONREAD, tmp) = 0 Then isAvailability = True

    'ステータスを最新にしておく
    LastWinSockError.StyleErrPeekNamedPipe = Err.LastDllError
    printMsg Debug_, WinApiError.GetMessage(LastWinSockError.StyleErrPeekNamedPipe, "ws2_32"), FromProcedureName
End Property

'***************************************************************************************************
'* 機能    ：`RunWebSocketModeBrowserCDP` で起動したブラウザのプロセスハンドル情報
'***************************************************************************************************
Property Get Connection_hProcess() As LongPtr
    Connection_hProcess = hProcess
End Property

'***************************************************************************************************
'* 機能    ：最後のPingで送ったのが、Pongとしてきたか？
'***************************************************************************************************
Property Get IsComePong() As Boolean
    IsComePong = m_resPong
End Property



'***************************************************************************************************
'                          ■■■ 受信データ取得用プロパティ ■■■
'***************************************************************************************************
'* 機能    ：最後の受信データをバイト配列として、取得します
'---------------------------------------------------------------------------------------------------
'* 注意事項：最後の1件分しか保持しません
'***************************************************************************************************
Property Get LastReceiveContentBINARY() As Byte()
    LastReceiveContentBINARY = m_LastReceiveContentBINARY
End Property

'***************************************************************************************************
'* 機能    ：最後の受信データをUTF-8文字列として、取得します
'---------------------------------------------------------------------------------------------------
'* 注意事項：・最後の1件分しか保持しません
'            ・命名規則の都合上、`UTF8`とありますが実際は、VBAで扱える`String`型となります
'            ・ロジックの仕組み上、デバッグ用になると思います
'***************************************************************************************************
Property Get LastReceiveContentUTF8() As String
    LastReceiveContentUTF8 = Utf8Converter.BytesToString(m_LastReceiveContentBINARY)
End Property



'***************************************************************************************************
'                               ■■■ 新規接続関連 ■■■
'***************************************************************************************************
'* 機能　　：`WebSocket`方式としてCDP制御できる準備を行います
'---------------------------------------------------------------------------------------------------
'* 返り値  ：接続成功可否
'* 引数    ：UserName       利用者識別名称
'            Path           接続先パス      例：/devtools/page/8B4125AE4E31D852C475E291A9DE6D8C　※必ず「/」始まり！
'            port           接続先ポート    例：9222
'            Host           接続先IP        例：127.0.0.1 or [::1] or localhost
'---------------------------------------------------------------------------------------------------
'* 機能説明：CDP準拠の引数構造です。基本は、`Path`のみで十分です
'* 注意事項：・既存の接続がある場合は、切断されます
'            ・`localhost`で指定した場合は、「IPv4→IPv6」の順で確認します。参照理由：https://source.chromium.org/chromium/chromium/src/+/main:chrome/browser/devtools/remote_debugging_server.cc
'***************************************************************************************************
Public Function ConnectCDP(UserName As String, Path As String, Optional port As Long = D_port, Optional Host As String = D_hostName) As Boolean
    Const FromProcedureName As String = ThisClassName & ".ConnectCDP"


    '1. winsock自体が生きてない場合は即抜け
    If Not m_WSAInitialized Then Exit Function

    '2. 既に接続済みの場合は切断後、再開
    If m_IsConnected Then printMsg WARN_, "This Class object already has a connection assigned to it. Disconnect the existing connection.", FromProcedureName: DisconnectCDP

    '3. 接続を試すアドレスを決める
    ' `localhost` の場合は、Chromium の DevTools サーバーと同じ「IPv4→IPv6」の順で試す
    ' Chromium(remote_debugging_server.cc)は「127.0.0.1」で listen し、失敗した時だけ「::1」に切り替える(両方同時には待ち受けない)
    ' `DevToolsActivePort` にはポート番号しか書かれず、どちらで待ち受けているかは判別できない
    ' そのため IPv6 から試すと、ほとんどの場合で無駄な接続失敗(ロスタイム)が発生する
    ' それ以外(`127.0.0.1` 等の IPv4 / `[::1]` 等の IPv6)は、指定されたアドレスのみ
    Dim Candidates As Variant
    If LCase$(Host) = D_hostName Then
        Candidates = Array(D_IPv4, D_IPv6)
    Else
        Candidates = Array(Host)
    End If

    '4. テーブルから、`X-DevTools-Auth-Token`の取り出しを試みる
    Dim DevToolsTokenValue As String, tmp As Dictionary
    Set tmp = ShSetting01_StartBrowser.TableBrowserToken(UserName, FromProcedureName)
    If tmp Is Nothing Then
        printMsg Debug_, UserName & "'s `" & DevToolsTokenName & "` has not been recorded.", FromProcedureName
    Else
        DevToolsTokenValue = tmp(DevToolsTokenName)
        printMsg info_, "Successfully retrieved " & UserName & "'s `" & DevToolsTokenName & "`.", FromProcedureName
    End If

    '5. 候補順に接続を試す
    ' 接続可否は別 API による推測ではなく、WinSock connect() と WebSocket Handshake の実際の成否で判定する。
    ' タブ・ブラウザの ID はブラウザごとに一意なので、IPv4 と IPv6 で別々のブラウザが待ち受けていても、
    ' Handshake が通る(101)のは`/json`で ID を取得したブラウザのみとなる
    Dim Candidate As Variant, ErrorMes As String, isSuccess As Boolean
    For Each Candidate In Candidates
        isSuccess = TryConnectWebSocket(CStr(Candidate), Host, port, Path, ErrorMes, DevToolsTokenValue)
        If isSuccess Then Exit For
        printMsg WARN_, "Connection attempt failed [" & Candidate & ":" & port & "] reason: " & ErrorMes, FromProcedureName
    Next

    '6. 全ての候補で失敗した場合は、ここで初めてエラー停止
    If Not isSuccess Then printMsg ERROR_, "Failed to connect to `Chrome DevTools Protocol`. Host: " & Host & ", Port: " & port & ", reason: " & ErrorMes, FromProcedureName, doRaiseError:=True

    '7. 接続したWinSock情報を記録
    serialize UserName, DevToolsTokenValue

    '8. 各種ステータスを更新
    m_IsConnected = True
    ConnectCDP = True
    printMsg info_, "The `Chrome DevTools Protocol` control is ready. [" & Candidate & ":" & port & "] - " & Path, FromProcedureName
End Function

'***************************************************************************************************
'* 機能　　：指定した1つのアドレスに対して、TCP接続～WebSocketハンドシェイクまでを試します
'---------------------------------------------------------------------------------------------------
'* 返り値  ：接続成功可否
'* 引数    ：Address        接続先IP        例：127.0.0.1 or [::1]　※「[」始まりは IPv6 として扱う
'            Host           Handshake の Host ヘッダーに使う値(利用者が指定した`Host`そのまま)
'            port           接続先ポート
'            Path           接続先パス
'            ErrorMes       (出力)失敗時の理由
'            DevToolsToken  (出力)WebSocketを切断後、確認ダイアログを出さないための専用トークン。出現時のみ上書きします
'---------------------------------------------------------------------------------------------------
'* 注意事項：・失敗してもエラーは上げません。判断は呼び出し元で行います
'            ・失敗時はソケットを閉じ、`m_hSocket`を -1 に戻します
'            ・`Err.LastDllError`は、他の処理で上書きされる前に API 直後で退避します
'            ・`DevToolsToken`は、Chromiumバージョン(162以降)のみ出現します
'***************************************************************************************************
Private Function TryConnectWebSocket(Address As String, Host As String, port As Long, Path As String, ByRef ErrorMes As String, ByRef DevToolsToken As String) As Boolean
    Const FromProcedureName As String = ThisClassName & ".TryConnectWebSocket"


    Dim isIPv6 As Boolean:      isIPv6 = (Left$(Address, 1) = "[")
    Dim AddressFamily As Long:  AddressFamily = IIf(isIPv6, AF_INET6, AF_INET)
    Dim addr4 As sockaddr_in, addr6 As sockaddr_in6
    Dim addrLen As Long, ret As Long, LastError As Long

    '1. 文字列→アドレス構造体に変換
    ' `WSAStringToAddressW`は、「127.0.0.1:9222」「[::1]:9222」の形式を解釈し、
    ' ファミリー・ポート(ネットワークバイト順)・アドレスをまとめて構造体に書き込む
    Dim AddressWithPort As String: AddressWithPort = Address & ":" & port
    If isIPv6 Then
        addrLen = LenB(addr6)
        ret = WSAStringToAddressW(StrPtr(AddressWithPort), AddressFamily, 0, addr6, addrLen)
    Else
        addrLen = LenB(addr4)
        ret = WSAStringToAddressW(StrPtr(AddressWithPort), AddressFamily, 0, addr4, addrLen)
    End If
    If ret = SOCKET_ERROR Then
        LastError = Err.LastDllError
        ErrorMes = "Invalid host format. Use IPv4 (e.g. 127.0.0.1), [IPv6] (e.g. [::1]) or localhost. ErrorCode:" & LastError & ", Details: " & WinApiError.GetMessage(LastError, "ws2_32")
        Exit Function
    End If

    '2. ソケット生成
    ' ソケットは生成時にアドレスファミリーが決まるため、候補ごとに作り直す
    m_hSocket = socket(AddressFamily, SOCK_STREAM, IPPROTO_TCP)
    If m_hSocket = SOCKET_ERROR Then
        LastError = Err.LastDllError
        m_hSocket = -1
        ErrorMes = "Failed to create WinSock handle. ErrorCode:" & LastError & ", Details: " & WinApiError.GetMessage(LastError, "ws2_32")
        Exit Function
    End If

    '3. 適度なバッファーを設定
    Call setsockopt(m_hSocket, SOL_SOCKET, SO_RCVBUF, InitialBuffer, 4)

    '4. 接続実行 (TCPコネクションの確立)
    If isIPv6 Then
        ret = Connect6(m_hSocket, addr6, addrLen)
    Else
        ret = Connect(m_hSocket, addr4, addrLen)
    End If
    If ret = SOCKET_ERROR Then
        LastError = Err.LastDllError
        ErrorMes = "TCP connection failed. ErrorCode:" & LastError & ", Details: " & WinApiError.GetMessage(LastError, "ws2_32")
        GoTo Failed
    End If

    '5. WebSocketハンドシェイクの実行
    If Not SendHandshake(Host, port, Path, DevToolsToken) Then
        LastError = Err.LastDllError
        ErrorMes = "The WebSocket handshake could not be sent. ErrorCode:" & LastError & ", Details: " & WinApiError.GetMessage(LastError, "ws2_32")
        GoTo Failed
    End If

    '6. WebSocketハンドシェイクの実行結果確認
    ' 別ブラウザに繋がった場合は、ID が存在しないため 101 以外(404 等)が返る
    Dim ResultWebSocketHandshake As Dictionary
    ErrorMes = vbNullString
    If Not ReadHandshakeResponse(ResultWebSocketHandshake) Then
        If ResultWebSocketHandshake Is Nothing Then
            '応答を1byteも受け取れずに切断された(ダイアログ待ちの間に、リモートデバッグをオフにした等)
            ErrorMes = "The connection was closed before a handshake response was received."

        ElseIf ResultWebSocketHandshake.Exists("BodyContent") Then
            ErrorMes = ResultWebSocketHandshake("BodyContent")

        Else
            ErrorMes = "The WebSocket handshake was not accepted."

        End If

        GoTo Failed
    Else
        'X-DevTools-Auth-Tokenの取り出しを試みる
        If ResultWebSocketHandshake.Exists(DevToolsTokenName) Then
            DevToolsToken = ResultWebSocketHandshake(DevToolsTokenName)
            printMsg info_, "The `" & DevToolsTokenName & "` has been detected. Saving it to the table...", FromProcedureName
        Else
            printMsg Debug_, "`" & DevToolsTokenName & "` is missing.", FromProcedureName
        End If
    End If

    ErrorMes = vbNullString
    TryConnectWebSocket = True
    Exit Function

Failed:
    '失敗したソケットは閉じて、次の候補に備える
    Call closesocket(m_hSocket)
    m_hSocket = -1
End Function

'***************************************************************************************************
'* 機能　　：ローカルブラウザを新規で、WebSocketモードで起動し、接続まで準備します
'---------------------------------------------------------------------------------------------------
'* 返り値　：起動時の初期URL
'* 引数　　：caps              ブラウザ起動時のオプション設定オブジェクト
'---------------------------------------------------------------------------------------------------
'* 詳細説明：VBAからWebSocketモードでブラウザを起動する時にどうぞ
'* 注意事項：・このプロシージャでは、ブラウザ制御(`CDPBrowser`返却等)までは行いません。別途`reattach○○`プロシージャで、CDPかBiDiで制御を開始します
'            ・Portが開かない等で接続がうまくいかない場合は、VBEエラーとなります
'            ・`caps`は、必要な設定を取り出した直後に、`Nothing`にします(ワンショット)
'***************************************************************************************************
Friend Function OpenBrowserAndConnectCDP(caps As BrowserCapabilities) As String
    Const FromProcedureName As String = ThisClassName & ".OpenBrowserAndConnectCDP"


    '0. 前回のWinSock情報が取れちゃった場合は事前にCloseしておく
    If deserialize(caps.Set_UserDataDirName) Then DisconnectCDP

    '1. ブラウザ起動前に、いくつかチェックを行います
    Dim ReadyCDP As CDPHost: Set ReadyCDP = New CDPHost
    With ReadyCDP
        '1-1. 起動情報を伝達し、委託準備
        .Init caps, False

        '1-2. ポリシーチェック
        .CheckRemoteDebuggingBlockedByPolicy

        '1-3. デバッグブラウザを閉じる(開いてたら)
        .cleanUpSessions

        '1-4. 「ページを復元しました」といったお節介機能等を無効化
        .cleanUpPreferences

        '1-5. WebSocket接続に備えて、古い情報を削除
        .DeleteFileDevToolsActivePort

        '1-6. コマンドラインを生成
        ' ブラウザexeフルパス
        ' デバッグ方法(ここでは`Port`方式)
        ' データ保存先
        ' 初期URL
        ' 追加引数
        Dim RunCommandLine As String
        RunCommandLine = Join(Array(.getBrowserPath, _
                                    .GenerateArgRemoteDebugging, _
                                    .GenerateArgUseUserData, _
                                    .GenerateArgApp(caps.Set_StartURL, caps.ClsSet_SplashScreenMode), _
                                    caps.Set_AdditionalBrowserArguments))

        '2. 実際に起動を行います
        printMsg Debug_, "Starting websocket browser run... → " & RunCommandLine, FromProcedureName
        dwProcessId = Shell(RunCommandLine, caps.Set_StartWindowMode)

        '3. エラー時は、Stop
        If dwProcessId = 0 Then printMsg ERROR_, "Unable to initialize WebSocket-Browser", FromProcedureName, doRaiseError:=True Else printMsg info_, "WebSocket-Browser initialized successfully", FromProcedureName

        '4. プロセスハンドルを取る
        hProcess = .OpenProcessHandle(dwProcessId)

        '5. DevToolsActivePort ファイルが出現するまで待機
        If Not .AutoWaitExistsFileDevToolsActivePort Then printMsg ERROR_, "The DevToolsActivePort file did not appear within the allotted time.", FromProcedureName, doRaiseError:=True

        '6. DevToolsActivePort ファイルから、空いてるポート情報を取得
        '前述でファイルが出なかったらエラーで止まるのでここでの`vbEmpty`判定は省略
        Dim DevToolsActivePortInfo: DevToolsActivePortInfo = .AnalysisDevToolsActivePort
    End With

    '7. 接続
    '※内部で、ブラウザセッションWinSock情報をExcelのテーブルに、記録します
    If Not ConnectCDP(caps.Set_UserDataDirName, CStr(DevToolsActivePortInfo(1)), CLng(DevToolsActivePortInfo(0))) Then printMsg ERROR_, "Failed to establish a WebSocket connection to CDP.", FromProcedureName, doRaiseError:=True

    '8. 初期URLとして返却します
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

    '9. 設定が済んだので、破棄
    '※デフォルトインスタンスも破棄しないと、正常な参照カウントダウンができないので、合わせて行う
    Set caps = Nothing
    Set BrowserCapabilities = Nothing
End Function



'***************************************************************************************************
'                              ■■■ WebSocket Upgrade関連 ■■■
'***************************************************************************************************
'* 機能　　：`WebSocket`方式として扱うフォーマットとして組み立てて、送信します
'---------------------------------------------------------------------------------------------------
'* 機能説明：引数は`ConnectWebSocket`と一緒なので省略します
'* 注意事項：ローカルIP運用を想定してるため、Keyは固定とします
'***************************************************************************************************
Private Function SendHandshake(Host As String, port As Long, Path As String, DevToolsTokenValue As String) As Boolean
    Const FromProcedureName As String = ThisClassName & ".SendHandshake"


    Dim req As String
    req = "GET " & Path & " HTTP/1.1" & vbCrLf & _
          "Host: " & Host & ":" & port & vbCrLf & _
          "Upgrade: websocket" & vbCrLf & _
          "Connection: Upgrade" & vbCrLf & _
          DevToolsTokenName & ": " & DevToolsTokenValue & vbCrLf & _
          "Sec-WebSocket-Key: dGhlIHNhbXBsZSBub25jZQ==" & vbCrLf & _
          "Sec-WebSocket-Version: 13" & vbCrLf & vbCrLf

    'ASCIIバイト列に変換して送信
    Dim reqBytes() As Byte
    reqBytes = StrConv(req, vbFromUnicode)

    Dim sentBytes As Long
    sentBytes = Send(m_hSocket, reqBytes(0), UBound(reqBytes) + 1, 0)
    printMsg Debug_, "SendHandshake: " & Replace(req, vbCrLf, Chr(30)), FromProcedureName

    SendHandshake = (sentBytes > 0)
End Function

'***************************************************************************************************
'* 機能　　：前述の`SendHandshake`の応答結果を待ちます
'---------------------------------------------------------------------------------------------------
'* 引数    ：ResultHttpRequest  WebSocket接続依頼結果の情報を格納します。実質返り値です
'* 返り値  ：WebSocket接続成功(101)か？
'---------------------------------------------------------------------------------------------------
'* 注意事項：「edge://inspect/#remote-debugging」への接続の場合は、ダイアログに応答しないと一生フリーズします
'***************************************************************************************************
Private Function ReadHandshakeResponse(ByRef ResultHttpRequest As Dictionary) As Boolean
    Const FromProcedureName As String = ThisClassName & ".ReadHandshakeResponse"


    Dim response As String
    Dim buf(0 To 511) As Byte
    Dim bytesRead As Long
    Dim i As Long

    'ヘッダー情報を全て、読み取り終えるまでループ
    Do
        bytesRead = recv(m_hSocket, buf(0), 512, 0)
        If bytesRead <= 0 Then Exit Do

        ' バイト配列を文字列に安全に復元
        Dim chunk As String
        chunk = Space$(bytesRead)
        For i = 1 To bytesRead
            Mid$(chunk, i, 1) = Chr$(buf(i - 1))
        Next i
        response = response & chunk     '文字列結合のアンチパターンではあるが、精々最初の接続1回しか使わないし、そこまで大きいサイズではないのでここは、妥協

        ' HTTPヘッダーの終端を検知
        If InStr(response, vbCrLf & vbCrLf) > 0 Then
            Exit Do
        End If
    Loop

    '応答を1byteも受信できずに切断された場合は、解析せずに失敗として抜ける
    '※空文字を`ParserHttpResponse`に渡すと、配列外参照で実行時エラーになるため
    If LenB(response) = 0 Then printMsg WARN_, "No handshake response was received.", FromProcedureName: Exit Function

    'httpレスポンス解析を行う
    Set ResultHttpRequest = ParserHttpResponse(response)

    '切り替え成功したかを返す
    ReadHandshakeResponse = (ResultHttpRequest("StatusCode") = SwitchingProtocols)
End Function

'***************************************************************************************************
'* 機能　　：前述の`SendHandshake`の応答結果を`Dictionary`型として良い感じに整形します
'---------------------------------------------------------------------------------------------------
'* 機能説明：KeyにHeader名を置き、Valueでそのひもづけをします
'***************************************************************************************************
Private Function ParserHttpResponse(httpRes As String) As Dictionary
    Const FromProcedureName As String = ThisClassName & ".ParserHttpResponse"


    '1. 改行コードごとに区切り、分割数をカウントし、どこまでがヘッダー情報かを計算
    Dim ResponseSplit:              ResponseSplit = Split(httpRes, vbCrLf)  '改行コードで大雑把に分割
    Dim SplitNum As Long:           SplitNum = UBound(ResponseSplit)        '改行コードによる分割数をカウント(※0スタート)
    Dim HeaderLimitIndex As Long:   HeaderLimitIndex = SplitNum - 2         '本文(Body)は、改行コード2回分以降の部分がそれなのでその分、減算

    '2. ヘッダー情報を記録する準備
    printMsg Debug_, String(100, "="), FromProcedureName
    printMsg Debug_, "Http Header information", FromProcedureName
    printMsg Debug_, String(100, "-"), FromProcedureName
    Set ParserHttpResponse = New Dictionary
    Dim tmp
    '2-1. ステータスコードを解析
    '[httpversion] [Status code] [StatusMessage]というスペース区切りなので、ここだけ特別な処理を施す
    tmp = Split(ResponseSplit(0), " ", 3)
    ParserHttpResponse.Add "Http-Version", tmp(0):      printMsg Debug_, "Http-Version      : " & tmp(0), FromProcedureName
    ParserHttpResponse.Add "StatusCode", CLng(tmp(1)):  printMsg Debug_, "StatusCode        : " & tmp(1), FromProcedureName
    ParserHttpResponse.Add "StatusDescription", tmp(2): printMsg Debug_, "StatusDescription : " & tmp(2), FromProcedureName

    '2-2. 残りのヘッダー情報格納
    Dim i As Long
    For i = 1 To HeaderLimitIndex
        '2-3. 「:」で一旦区切って格納
        tmp = Split(ResponseSplit(i), ":", 2): printMsg Debug_, CStr(ResponseSplit(i)), FromProcedureName

        '2-4. Dictionaryに格納
        ParserHttpResponse.Add tmp(0), Trim$(tmp(1))    '前後のスペースを除去
    Next
    printMsg Debug_, String(100, "="), FromProcedureName

    '3. httpステータスコードがWebSocket切り替え成功の場合は、ここで抜ける
    '※101の場合は、Bodyなしなので
    If ParserHttpResponse.Item("StatusCode") = SwitchingProtocols Then printMsg info_, "Chromium has sent a signal that the WebSocket switch was successful.", FromProcedureName: Exit Function

    '4. Bodyを取り出す
    '※本来はメッセージ欠けも考慮するべきだが、面倒なのと、「StatusCode」でおおよそ意味は分かるので簡略化する
    ParserHttpResponse.Add "BodyContent", ResponseSplit(SplitNum)
End Function



'***************************************************************************************************
'                               ■■■ 送信関連 ■■■
'***************************************************************************************************
'* 機能    ：テキストデータで、WebSocketへ送信を行います
'---------------------------------------------------------------------------------------------------
'* 引数    ：SendData           String 型
'* 返り値  ：実行結果コード     ※成功時は、0です
'---------------------------------------------------------------------------------------------------
'* 機能説明：テキストもWideCharToMultiByte を介したバイト配列変換を使用し、送信を行います
'* 注意事項：・テキストも所詮、バイナリデータなので、UTF-8バイト配列に変換した上で、`SendAsyncMessageAsBINARY`を経由して、送信します
'            ・分割送信といった高度なことはしません。常に一括送信です。ﾒﾝﾄﾞｲﾉﾃﾞ
'***************************************************************************************************
Friend Function SendCommandCDP(SendData As String) As Long
    '1. 送信
    SendMessageAsBINARY Utf8Converter.BytesFromString(SendData), True

    '2. 結果を返却
    SendCommandCDP = LastWinSockError.StyleErrWriteFile
End Function

'***************************************************************************************************
'* 機能    ：バイト配列データで、WebSocketへ送信を行います
'---------------------------------------------------------------------------------------------------
'* 引数    ：SendData           Byte 型の配列
'            TextType           True  : UTF-8テキスト送信 (Opcode: 0x01)
'                               False : バイナリ送信 (Opcode: 0x02)
'---------------------------------------------------------------------------------------------------
'* 注意事項：CDPでは、直バイナリとして送ることはないので、`Private`化してます
'***************************************************************************************************
Private Sub SendMessageAsBINARY(SendData() As Byte, Optional TextType As Boolean)
    '1. 送信Opcodeの決定 (テキスト=0x01, バイナリ=0x02)
    Dim opcode As Byte
    opcode = IIf(TextType, TextFrame, BinaryFrame)

    '2. WebSocketの仕様(RFC 6455)に準拠したマスク付きフレームを構築
    Dim wsFrame() As Byte
    wsFrame = BuildFrame(SendData, opcode)

    '3. WinSock経由でデータを全て送信
    RawSend wsFrame
End Sub

'***************************************************************************************************
'* 機能    ：Pingとして、WebSocketへ送信を行います
'---------------------------------------------------------------------------------------------------
'* 機能説明：接続の生存確認に使います
'* 注意事項：結果のPongは、ここでは回収しません
'***************************************************************************************************
Private Sub SendPing()
    Const FromProcedureName As String = ThisClassName & ".SendPing"


    '1. フラグリセット
    m_resPong = False

    '2. Pingのペイロードデータを作成
    Dim PingData() As Byte
    PingData = StrConv("VulpesVulpesSchrencki", vbFromUnicode)  '※ASCIIのみ想定。中身はPongでそのまま返ってくる

    '3. WinSock経由でデータを全て送信
    RawSend BuildFrame(PingData, PingFrame)

    '4. 送信自体ができない場合は、相手のWebSocketが切断処理されてるので、止める
    If LastWinSockError.StyleErrWriteFile Then printMsg ERROR_, "Ping failed to send. ErrorCode: " & LastWinSockError.StyleErrWriteFile & " - Detail: " & WinApiError.GetMessage(LastWinSockError.StyleErrWriteFile, "ws2_32"), FromProcedureName, doRaiseError:=True
End Sub

'***************************************************************************************************
'* 機能　　：WebSocketフレームの構築（マスク処理含む）を行います
'***************************************************************************************************
Private Function BuildFrame(Payload() As Byte, opcode As Byte) As Byte()
    Dim payloadLen As Long
    payloadLen = UBound(Payload) - LBound(Payload) + 1

    ' ヘッダーサイズの計算
    ' 基本ヘッダー(2バイト) + 拡張サイズ領域(0/2/8バイト) + マスクキー(4バイト)
    Dim headerSize As Long
    Dim lenIndicator As Byte

    If payloadLen < 126 Then
        headerSize = 2 + 4
        lenIndicator = CByte(payloadLen)
    ElseIf payloadLen <= 65535 Then
        headerSize = 2 + 2 + 4
        lenIndicator = 126
    Else
        headerSize = 2 + 8 + 4
        lenIndicator = 127
    End If

    Dim frame() As Byte
    ReDim frame(0 To headerSize + payloadLen - 1)

    ' Byte 0: FIN (1) + RSV (000) + Opcode
    frame(0) = &H80 Or opcode

    ' Byte 1: MASK (1) + Length Indicator
    ' ※クライアントからサーバーへのフレームはMASKビット（&H80）が必須です
    frame(1) = &H80 Or lenIndicator

    Dim Offset As Long
    Offset = 2

    ' 拡張サイズ領域の書き込み（ビッグエンディアン）
    If lenIndicator = 126 Then
        frame(2) = CByte((payloadLen And &HFF00&) \ &H100&)
        frame(3) = CByte(payloadLen And &HFF&)
        Offset = 4
    ElseIf lenIndicator = 127 Then
        ' 32bitを超える長大なペイロード対応用（VBAのDouble/Long計算を安全に行う）
        Dim tempLen As Double
        tempLen = payloadLen
        frame(2) = 0: frame(3) = 0: frame(4) = 0: frame(5) = 0 ' 上位4バイトは0
        frame(6) = CByte(Int(tempLen / 2 ^ 24) And &HFF)
        frame(7) = CByte(Int(tempLen / 2 ^ 16) And &HFF)
        frame(8) = CByte(Int(tempLen / 2 ^ 8) And &HFF)
        frame(9) = CByte(tempLen And &HFF)
        Offset = 10
    End If

    ' 4バイトのランダムなマスクキーの生成
    Dim maskKey(0 To 3) As Byte
    Dim i As Long
    Static seeded As Boolean
    If Not seeded Then
        Randomize
        seeded = True
    End If

    For i = 0 To 3
        maskKey(i) = CByte(Int(Rnd * 256))
        frame(Offset + i) = maskKey(i)
    Next i
    Offset = Offset + 4

    ' ペイロードデータのマスク処理（XOR演算）をしながらコピー
    If payloadLen > 0 Then
        For i = 0 To payloadLen - 1
            frame(Offset + i) = Payload(i) Xor maskKey(i Mod 4)
        Next i
    End If

    BuildFrame = frame
End Function

'***************************************************************************************************
'* 機能　　：実際に、WinSockによる確実な分割/一括送信を行います
'***************************************************************************************************
Private Sub RawSend(ByRef Data() As Byte)
    Const FromProcedureName As String = ThisClassName & ".RawSend"


    Dim totalSent As Long
    Dim toSend As Long
    Dim ret As Long

    '送信サイズを求める
    toSend = UBound(Data) - LBound(Data) + 1

    ' 大容量データを送信する際、TCPの送信ウィンドウ制限による「分割送信」に対処するため
    ' 全バイトが完全にソケットに乗り切るまでループで送信を継続します
    Do While totalSent < toSend
        ret = Send(m_hSocket, Data(totalSent), toSend - totalSent, 0)
        If ret = SOCKET_ERROR Then
            ' SOCKET_ERRORが発生した場合、エラーコードを返却
            LastWinSockError.StyleErrWriteFile = Err.LastDllError
            printMsg WARN_, "An error occurred while processing `send`. ErrorCode: " & LastWinSockError.StyleErrWriteFile & " - Detail: " & WinApiError.GetMessage(LastWinSockError.StyleErrWriteFile, "ws2_32"), FromProcedureName
            Exit Sub
        End If
        totalSent = totalSent + ret
    Loop
End Sub



'***************************************************************************************************
'                               ■■■ 受信関連 ■■■
'***************************************************************************************************
'* 機能    ：WebSocketからの非同期受信を行います
'---------------------------------------------------------------------------------------------------
'* 返り値　：読み取ったペイロードバイト数を返します。
'* 引数　　：EndOfData      `True` ：メッセージ全体またはその最後の部分
'                           `False`：メッセージの一部のみが含まれます
'
'            destruction    `True`で、フレームヘッダー情報を解析せずに、データを即破棄します。通常は、省略して下さい
'---------------------------------------------------------------------------------------------------
'* 詳細説明：必要に応じて、`WithEvents`による受け取りもご利用できます
'* 注意事項：・エラーコードは別途プロパティメソッドで取得してください
'            ・このプロシージャは、内部でループ処理は行いません。呼び出し側にて、引数やGETプロパティから状況を判断して、ループ処理を継続する前提の、ワンショットロジックで組んでます
'            ・Pipe版と違って、「[タグ情報][ペイロード][タグ情報][ペイロード]...」というフレーム連鎖になってる都合上、
'            　`CDPCore.TakeWebSocket`処理の途中でVBE停止させると、ハンドルの使いまわし時に、上手く機能しなくなります。
'              その場合は、新規WebSocket接続からやり直してください。
'            ・コードをシンプルに保つため、chromiumのソースに最適化した書き方になってます。
'            　→FIN`判定なし。常に`1`で来るため
'***************************************************************************************************
Friend Function GetAsyncMessage(ByRef EndOfData As Boolean, Optional destruction As Boolean) As Long
    Const FromProcedureName As String = ThisClassName & ".GetAsyncMessage"


    '1. 今届いてるデータサイズを確認
    Dim bytesAvailable As Long
    Dim retIoctl As Long
    retIoctl = ioctlsocket(m_hSocket, FIONREAD, bytesAvailable)
    If retIoctl = SOCKET_ERROR Then
        ' ソケットがすでに死んでいる場合、エラー情報を記録して抜ける
        LastWinSockError.StyleErrPeekNamedPipe = Err.LastDllError
        printMsg WARN_, "An error occurred while processing `ioctlsocket`. ErrorCode: " & LastWinSockError.StyleErrPeekNamedPipe & " - Detail: " & WinApiError.GetMessage(LastWinSockError.StyleErrPeekNamedPipe, "ws2_32"), FromProcedureName
        Exit Function
    End If
    printMsg Trace_, "WinSockResSize: " & bytesAvailable, FromProcedureName

    '2. 状況に応じた追加処理
    If bytesAvailable <= 0 Then
        '受信サイズ0以下なら、いくつか処理をし、抜ける
        printMsg Trace_, "The received data is empty.", FromProcedureName

        '2-1. ペイロード処理状況に応じた更新
        EndOfData = Not m_WebSocketFrame.ValidTags

        '2-2. 受信0の時のみ、一定の回数ごとに`Ping`を送る準備
        '※初回ループは、送らない
        '※連続で受信0の時のみ、カウント
        Static EmptyStartSecond As Double
        If EmptyStartSecond = 0 Then EmptyStartSecond = CDPHelpers.TimerCounter '前回が受信データありであれば、タイマー更新
        If CDPHelpers.TimerCounter - EmptyStartSecond > RunPingSecond * 1000 Then
            'ログを出して
            printMsg info_, "A ping was sent because data was not received a certain number of times.", FromProcedureName

            'Ping発信
            SendPing

            '基準をリセット
            EmptyStartSecond = CDPHelpers.TimerCounter

            '次のループでPong回収出来るように、フラグを上書き
            EndOfData = False
        End If

        '2-3. ここで抜けて次のループに回す
        Exit Function

    ElseIf Not m_WebSocketFrame.ValidTags Then
        '2-1. フレームヘッダーが無効(古い)状態なら更新させる
        printMsg Debug_, "This is not a valid frame header, so we will update it.", FromProcedureName

        '2-2. 最低限必要なフレームヘッダー情報が不足してる場合は、ここで抜ける
        '※この場合、サイズ0、エラーなしとなります。
        If Not UpdateFrameHeader(bytesAvailable) Then Exit Function
    End If

    '受信データは来たのでタイマーリセット
    EmptyStartSecond = 0

    '3. 必要な取り出しペイロードデータサイズを計算
    Dim TakePayloadSize As Long
    With m_WebSocketFrame
        If bytesAvailable <= 0 Then
            '`UpdateFrameHeader`プロシージャの減算処理過程で0以下になった場合。つまり、フレームヘッダー情報しか届かなかった場合
            TakePayloadSize = 0
            printMsg info_, "Only the frame header information was received. A request for further reception is required. TakeSize: " & TakePayloadSize, FromProcedureName

        ElseIf bytesAvailable >= .PayloadLength - .CurrentCursor Then
            'ペイロードサイズを超える受信データサイズを確認した場合は、不整合を防ぐため、ペイロードサイズのうち、未受信分のみに制限
            TakePayloadSize = .PayloadLength - .CurrentCursor
            printMsg Debug_, "I confirmed that the received data fit within the payload in a single reception. TakeSize: " & TakePayloadSize, FromProcedureName

        Else
            'ペイロードサイズに満たない場合は、そのまま適用
            TakePayloadSize = bytesAvailable
            printMsg info_, "The received data could not be confirmed to fit into the Payload in a single reception. A request for further reception is required. TakeSize: " & TakePayloadSize, FromProcedureName
        End If
    End With

    '4. 取り出せる状態であれば、実際に取り出し作業を行い、`opcode`ごとに応じた各分岐追加処理を行います
    If TakePayloadSize > 0 Then
        '4-1. ペイロードデータを取り出す
        Dim bSuccess As Long
        ReDim payloadBuffer(TakePayloadSize - 1) As Byte
        bSuccess = recv(m_hSocket, payloadBuffer(0), TakePayloadSize, MSG_WAITALL)

        '4-2. `SOCKET_ERROR`になったら、即抜け
        If bSuccess = SOCKET_ERROR Then
            '取り出しに失敗したら、エラー情報を記録して抜ける
            LastWinSockError.StyleErrReadFile = Err.LastDllError
            printMsg WARN_, "An error occurred while retrieving payload using `recv`. ErrorCode: " & LastWinSockError.StyleErrReadFile & " - Detail: " & WinApiError.GetMessage(LastWinSockError.StyleErrReadFile, "ws2_32"), FromProcedureName
            Exit Function
        End If

        '4-3. 受信サイズを加算
        m_WebSocketFrame.CurrentCursor = m_WebSocketFrame.CurrentCursor + TakePayloadSize

        '4-4. ストリームにペイロードデータを書き込み
        WebSocketReceiveStream.Write payloadBuffer

        '4-5. 全てのペイロードを受信出来たかを確認
        EndOfData = (m_WebSocketFrame.CurrentCursor = m_WebSocketFrame.PayloadLength)

        '4-6. 全てのペイロードを受信出来た場合、完成データを格納します
        If EndOfData Then
            'ペイロード自体は全て取り出せたので、タグを無効化させて次回の取り出し時は、タグ情報を更新するようにする
            m_WebSocketFrame.ValidTags = False
            printMsg Debug_, "All payloads were received.", FromProcedureName

            '完成メッセージを取り出し、反映
            With WebSocketReceiveStream
                'メッセージが完全に揃ったので、取り出す末尾位置を設定する
                .SetEOS

                '先頭に戻して、`SetEOS`分まで読み込む
                .Position = 0
                m_LastReceiveContentBINARY = .Read

                'ストリーム位置のリセット
                .Position = 0
            End With
        End If

        'デバッグ調査用
    '    Debug.Assert bSuccess = TakePayloadSize
    '    Debug.Assert m_WebSocketFrame.CurrentCursor <= m_WebSocketFrame.PayloadLength

        '4-7. `opcode`ごとに応じた各分岐追加処理
        Select Case m_WebSocketFrame.opcode
            Case TextFrame
                '`CDPCore.cls`へ、イベント発信し、CDP解析を委ねる
                '※破棄モード時は、`RaiseEvent`しません
                If Not destruction Then RaiseEvent readWebSocketCDP(payloadBuffer, TakePayloadSize, EndOfData)

            Case ConnectionCloseFrame
                '切断要求が来たので、Closeコードを読み取る(全てのペイロードを受信出来た場合)
                '※理由(テキスト)までは見ません、ﾒﾝﾄﾞｲﾉﾃﾞ
                If EndOfData Then
                    Dim CloseCode As Long
                    CloseCode = CLng(m_LastReceiveContentBINARY(0)) * 2 ^ 8 + CLng(m_LastReceiveContentBINARY(1))
                    printMsg WARN_, "A disconnection request has been received from `Chrome DevTools Protocol`. Code: " & CloseCode, FromProcedureName
                Else
                    printMsg WARN_, "A disconnection request has been received from `Chrome DevTools Protocol`.", FromProcedureName
                End If

            Case PongFrame
                'Pongを受け取ったので、そのフラグ更新
                m_resPong = True
                If EndOfData Then printMsg info_, "Pong received: " & LastReceiveContentUTF8, FromProcedureName

            Case Else
                '来たら来たで、状況に応じて対応します...ｼｮﾎﾞｰﾝ
                printMsg ERROR_, "This tool detected an unsupported `opcode:=" & m_WebSocketFrame.opcode & "`. You will need to contact the developer.", FromProcedureName, doRaiseError:=True

        End Select

    Else
        'ペイロードサイズ自体が0であるか？
        If m_WebSocketFrame.PayloadLength = 0 Then
            'フレーム情報だけなので、タグを無効化させて次回の取り出し時は、タグ情報を更新するようにする
            m_WebSocketFrame.ValidTags = False
            printMsg info_, "This frame does not contain any payload data.", FromProcedureName

            'フレーム情報だけなので、データは終わりとみなす印にする
            EndOfData = True
        Else
            'ペイロードデータが届いてない
            printMsg Debug_, "Payload data has not been received.", FromProcedureName

            'ペイロードデータはあるので、まだ終わってないとみなす印にする
            EndOfData = False
        End If
    End If

    '5. 取り出したペイロードサイズとして、返却
    GetAsyncMessage = TakePayloadSize
End Function

'***************************************************************************************************
'* 機能　　：フレームヘッダー情報を更新します
'---------------------------------------------------------------------------------------------------
'* 引数    ：ResSize    `ioctlsocket`でチェックした受信サイズ。タグチェックに使い、追加受信分の減算処理もして、ペイロードサイズ分だけにするように調整します。参照渡しの恩恵です
'* 返り値  ：フレームヘッダーの読み取りに成功すれば`True`です。
'---------------------------------------------------------------------------------------------------
'* 詳細説明：https://triple-underscore.github.io/RFC6455-ja.html#section-5.2
'* 注意事項：・ペイロードを全て読み終わった後にこれを呼び出すこと。ペイロードの欠け状態でこれを呼び出すと、バグります
'            ・コードをシンプルに保つため、「Extended payload」(中,大箱)部分の読み取りのみは、コンマ秒のブロッキングが起こることがありますが、ローカル環境なら無視できるレベルです
'***************************************************************************************************
Private Function UpdateFrameHeader(ByRef resSize As Long) As Boolean
    Const FromProcedureName As String = ThisClassName & ".UpdateFrameHeader"


    '1. 最低限必要なフレームヘッダー情報が不足してる場合は、ここで抜ける。
    If resSize < 2 Then printMsg Trace_, "Frame header information has not been received.", FromProcedureName: Exit Function

    '2. フレームヘッダーを解析
    With m_WebSocketFrame
        '2-1. 各種リセット
        .ValidTags = True   '有効なフラグとして適用
        .CurrentCursor = 0  'カーソル位置をリセット

        '2-2. 先頭の基本ヘッダー2バイトを受信
        '[!NOTE] 最初の2バイトに書かれている「タグ情報」の中身
        'WebSocketから送られてくるデータの先頭2バイトには、以下のような「このパケットが何者なのか」を示す超重要データがぎっしり詰まっています。
        '
        '---【1バイト目（8ビット）】── データの「状態」と「種類」---
        '・FINフラグ（先頭1ビット目）：「これが最後のパケットだよ！（1）」か「まだ続きがあるよ！（0）」か。
        '・RSV1フラグ(先頭2ビット目) ：「圧縮」してるかのフラグ。※CDPでは使用しないため、無視
        '・Opcode（後半4ビット分）   ：「これはテキストだよ（1）」「バイナリだよ（2）」「切断要求だよ（8）」などのデータ種類。
        '
        '---【2バイト目（8ビット）】── データの「長さのヒント」---
        '・MASKフラグ（先頭1ビット目）：マスク処理されているか。※CDPでは使用しないため、無視
        '・長さ指示子（後半7ビット分）：「本体のサイズ」または「中箱・大箱の指示フラグ」
        Dim header(0 To 1) As Byte
        Dim ret As Long
        ret = recv(m_hSocket, header(0), 2, MSG_WAITALL): .FrameHeaderSize = 2: resSize = resSize - 2
        If ret = SOCKET_ERROR Then
            '取り出しに失敗したら、エラー情報を記録して抜ける
            LastWinSockError.StyleErrReadFile = Err.LastDllError
            printMsg WARN_, "An error occurred while retrieving header using `recv`. ErrorCode: " & LastWinSockError.StyleErrReadFile & " - Detail: " & WinApiError.GetMessage(LastWinSockError.StyleErrReadFile, "ws2_32"), FromProcedureName
            Exit Function
        End If

        '2-3. 各種フラグ情報を取り出す
        .isFIN = ((header(0) And &H80) <> 0)        'メッセージ終端フラグ
        .opcode = (header(0) And &HF)               'ペイロードデータの種類

        '2-4. 今回の「完全なWebSocketフレームサイズ」を計算
        '[!NOTE] WebSocketの仕様を決めた偉い人たちは、「送るデータのサイズに合わせて、ヘッダーの大きさを自動的に変化させて、通信量を1バイトでも節約しよう」と考えました。
        'これが < 126、= 126、= 127 という3分岐の儀式の正体です。
        '
        '小箱（125バイト以下）：
        '短いテキストチャットなどを送る際、ヘッダーが無駄に大きいと邪魔です。そのため、最初の1バイト（指示子）だけでサイズを表現します。ヘッダーはわずか 2バイト で済みます。
        '
        '中箱（126バイト ~ 65535バイト）：
        '指示子に 126 と書かれていたら、それは「中箱」の合図です。
        '「サイズは、この直後に続く 2バイト（16bit） を見てね」という意味になり、ヘッダーは 4バイト に伸びます。
        '
        '大箱（65536バイト以上）：
        '指示子に 127 と書かれていたら、それは「大箱」の合図です。
        '「サイズは、この直後に続く 8バイト（64bit） を見てね」という意味になり、ヘッダーは最大で 10バイト まで巨大化します。
        'VBA側としては、相手がどの箱で送ってきたかに合わせて、ソケットから「追加で2バイト読み取るか、8バイト読み取るか」を変えなければならないため、この儀式が必要になります。
        Dim lenIndicator As Byte
        lenIndicator = (header(1) And &H7F)
        If lenIndicator <= 125 Then
            printMsg Trace_, "Indicator is " & lenIndicator & ". Sets the header size to 2 bytes.", FromProcedureName


            '最初の1バイト（指示子）だけで、これからの受信サイズを表現してるので、そのまんま適用
            .PayloadLength = lenIndicator

        ElseIf lenIndicator = 126 Then
            printMsg Trace_, "Indicator is " & lenIndicator & ". Sets the header size to 4 bytes.", FromProcedureName


            '次の2バイト（16bit）に、これからの受信サイズを表現してるので、その分を追加で、取り出す
            Dim extLen16(0 To 1) As Byte
            ret = recv(m_hSocket, extLen16(0), 2, MSG_WAITALL): .FrameHeaderSize = .FrameHeaderSize + 2: resSize = resSize - 2
            If ret = SOCKET_ERROR Then
                '取り出しに失敗したら、エラー情報を記録して抜ける
                LastWinSockError.StyleErrReadFile = Err.LastDllError
                printMsg WARN_, "An error occurred while retrieving the payload size from the following 2 bytes using `recv`. ErrorCode: " & LastWinSockError.StyleErrReadFile & " - Detail: " & WinApiError.GetMessage(LastWinSockError.StyleErrReadFile, "ws2_32"), FromProcedureName
                Exit Function
            End If

            'うまいぐあいに、これからの受信サイズを取得
            .PayloadLength = (CLng(extLen16(0)) * &H100&) Or extLen16(1)

        ElseIf lenIndicator = 127 Then
            printMsg Trace_, "Indicator is " & lenIndicator & ". Sets the header size to 10 bytes.", FromProcedureName


            '次の8バイト（64bit） に、これからの受信サイズを表現してるので、その分を追加で、取り出す
            Dim extLen64(0 To 7) As Byte
            ret = recv(m_hSocket, extLen64(0), 8, MSG_WAITALL): .FrameHeaderSize = .FrameHeaderSize + 8: resSize = resSize - 8
            If ret = SOCKET_ERROR Then
                '取り出しに失敗したら、エラー情報を記録して抜ける
                LastWinSockError.StyleErrReadFile = Err.LastDllError
                printMsg WARN_, "An error occurred while retrieving the payload size from the following 8 bytes using `recv`. ErrorCode: " & LastWinSockError.StyleErrReadFile & " - Detail: " & WinApiError.GetMessage(LastWinSockError.StyleErrReadFile, "ws2_32"), FromProcedureName
                Exit Function
            End If

            'エンディアン変換儀式
            Dim tempLen As Double
            tempLen = (CDbl(extLen64(4)) * 2 ^ 24) + _
                      (CDbl(extLen64(5)) * 2 ^ 16) + _
                      (CDbl(extLen64(6)) * 2 ^ 8) + _
                       CDbl(extLen64(7))

            ' 上位4バイト（extLen64の0~3）が0以外、または計算結果がVBAのLongの上限(約21億)を超えている場合は、VBAの制限仕様なので停止
            If extLen64(0) <> 0 Or extLen64(1) <> 0 Or extLen64(2) <> 0 Or extLen64(3) <> 0 Or tempLen > 2147483647# Then
                Call DisconnectCDP
                printMsg ERROR_, "Payload size is too large to handle in VBA (exceeds 2GB). Disconnected", FromProcedureName, doRaiseError:=True
            End If

            'これからの受信サイズを取得
            .PayloadLength = CLng(tempLen)

        Else
            'ルール違反なので切断処理してエラーとして処理
            Call DisconnectCDP
            printMsg ERROR_, "An invalid `Payload len` has been detected: " & lenIndicator, FromProcedureName, doRaiseError:=True

        End If
    End With

    '3. フレーム情報を表示する
    '※このClassでは、`RSV`系は扱いません。主要な情報のみ扱います。
    printMsg Debug_, String(100, "="), FromProcedureName
    printMsg Debug_, "Base Framing Protocol information", FromProcedureName
    printMsg Debug_, String(100, "-"), FromProcedureName
    printMsg Debug_, "FIN                : " & m_WebSocketFrame.isFIN, FromProcedureName
    printMsg Debug_, "opcode             : " & m_WebSocketFrame.opcode, FromProcedureName
    printMsg Debug_, "Payload len        : " & lenIndicator, FromProcedureName
    printMsg Debug_, "Total payload size : " & m_WebSocketFrame.PayloadLength, FromProcedureName
    printMsg Debug_, String(100, "="), FromProcedureName

    '4. 全て更新し終えたので、成功フラグを返す
    UpdateFrameHeader = True
End Function



'***************************************************************************************************
'                                    ■■■ 切断関連 ■■■
'***************************************************************************************************
Friend Sub DisconnectCDP()
    Const FromProcedureName As String = ThisClassName & ".DisconnectCDP"


    '1. 有効なハンドル値か確認
    If m_hSocket <> -1 And m_hSocket <> 0 Then
        '1-1. 切断処理
        Call closesocket(m_hSocket)

        '1-2. ハンドル値を無力化
        m_hSocket = -1
    End If

    '2. 接続フラグもリセット
    m_IsConnected = False
    printMsg info_, "It was cut off.", FromProcedureName
End Sub



'***************************************************************************************************
'                                  ■■■ ログヘルパー ■■■
'***************************************************************************************************
Private Sub printMsg(LogLevel_ As LogLevelName, strMsg As String, From As String, Optional isHeader As Boolean = False, Optional doRaiseError As Boolean = False)
    Const LogFileExtension As String = ".WebSokect.log"


    CDPHelpers.printMsg LogLevel_, strMsg, From, LogFileExtension, m_LogID, isHeader, doRaiseError, currentLog.logPath, vbObjectError + 1
End Sub



'***************************************************************************************************
'                           ■■■ 既存ブラウザへの接続アシスト ■■■
'***************************************************************************************************
'* 機能　　：「/json/list」へアクセスして、利用可能なすべてのウェブソケットターゲットのリストのうち、引数に基づいた`Page`接続のWebSocket接続まで行います
'---------------------------------------------------------------------------------------------------
'* 返り値  ：接続成功可否
'* 引数    ：UserName   利用者識別名称
'            url        URL
'            title      ページ名
'            port       接続先ポート    例：9222
'            Host       接続先IP        例：127.0.0.1 or [::1] or localhost
'---------------------------------------------------------------------------------------------------
'* 注意事項：・必須引数以外、全て省略すると、type=page の先頭タブに繋ぎに行きます
'            ・内部で「見つかるまでループ」と言ったことはしません。呼び出し側にて別途実装してください
'            ・このメソッドで接続する場合は、`CDPContext.cls`の`reattach`メソッドに適用して使用して下さい
'            ・このメソッドでの接続は`type:="page"`のみに限ります。
'***************************************************************************************************
Public Function AutoConnectPageCDP(UserName As String, Optional Url As String, Optional Title As String, Optional port As Long = D_port, Optional Host As String = D_hostName) As Boolean
    Const FromProcedureName As String = ThisClassName & ".AutoConnectPageCDP"


    '0. 前回のWinSock情報が取れちゃった場合は事前にCloseしておく
    If deserialize(UserName) Then DisconnectCDP

    '1. タブ単位でリクエストして、結果を取得
    Dim ResultRequest As WebResponse
    Set ResultRequest = checkDebugWs(True, Host, port)

    '2. ステータスチェック
    Dim websocketTargets As Collection
    With ResultRequest
        If .StatusCode = vbWebStatusOk Then
            '成功したら、タブ情報を取得
            Set websocketTargets = .Data
            printMsg info_, "Successfully retrieved tab information.", FromProcedureName
        Else
            '正常以外はエラーで停止
            printMsg ERROR_, .StatusDescription & " - HttpStatus: " & .StatusCode, FromProcedureName, doRaiseError:=True
        End If
    End With

    '3. スコア方式で目的のタブを見つける
    '「https://github.com/longvh211/Chromium-Automation-with-CDP-for-VBA/blob/main/Class%20Modules/CDPBrowser.cls#L667」のロジックを流用します
    Dim Obj
    Dim bestScore As Long, score As Long
    Dim candidateTabId  As String, tabId  As String, tabfound As Boolean
    For Each Obj In websocketTargets
        '3-1. タブの種類があってるか？
        If Obj("type") = "page" Then
            '3-2. 現スコアをリセット
            score = -1

            '3-3. 入力した引数に応じた確認
            Select Case True
                '第一優先：タブ名
                Case StrPtr(Title)
                    If Obj("title") = Title Then
                        score = 100
                    ElseIf InStr(1, Obj("title"), Title) Then
                        score = 50
                    Else
                        printMsg WARN_, "with name containing """ & Title & """", FromProcedureName
                    End If

                '第二優先：URL
                Case StrPtr(Url)
                    '一致位置検査
                    Dim StartPos As Long: StartPos = InStr(1, Obj("url"), Url)

                    '先頭一致
                    If StartPos = 1 Then
                        score = 90
                    '部分一致
                    ElseIf StartPos Then
                        score = 40
                    '一致せず
                    Else
                        printMsg WARN_, "with url containing """ & Url & """", FromProcedureName
                    End If

                '第三優先：直近の未接続タブ
                Case Else
                    score = 80
            End Select

            '3-4. 記録中のベストスコアを上回ったら更新
            If score > bestScore Then
                bestScore = score
                candidateTabId = Obj("id")
            End If
        End If
    Next

    '4. 目的の物っぽいのがあったら見つけたとします
    If bestScore > 0 Then
        tabfound = True
        tabId = candidateTabId
    End If

    '5. Returns nothing if not found
    'Nothing is preferred over throwing error
    Dim info As String
    If Not tabfound Then
        info = IIf(LenB(Title), Title, IIf(LenB(Url), Url, "(no new tab found)"))
        printMsg WARN_, "Unable to find the tab: " & info, FromProcedureName
        Exit Function
    Else
        printMsg info_, "Found the tab with ID: " & tabId, FromProcedureName
    End If

    '------------------ 6. 見つけたタブ情報をExcelテーブルに記録 ------------------
    '`CDPContext.reattach`を正しく機能させるために記録します
    Dim PageInfo As New Dictionary
    PageInfo.Add "targetID", tabId
    PageInfo.Add "BiDi-context", vbNullString    'データ枠だけ確保
    PageInfo.Add "sessionID", vbNullString       'データ枠だけ確保

    'Excelテーブルに、タブ情報欄を確保する
    Set ShSetting01_StartBrowser.TableBrowserContext(UserName, FromProcedureName) = PageInfo
    '------------------------------------------------------------------------------

    '7. 見つけたWebSocket情報で接続
    AutoConnectPageCDP = ConnectCDP(UserName, "/devtools/page/" & tabId, port, Host)
End Function

'***************************************************************************************************
'* 機能　　：「/json/version」へアクセスして、ブラウザ接続のWebSocket接続まで行います
'---------------------------------------------------------------------------------------------------
'* 返り値  ：接続成功可否
'* 引数    ：UserName       利用者識別名称
'            port           接続先ポート    例：9222
'            Host           接続先IP        例：127.0.0.1 or [::1] or localhost
'---------------------------------------------------------------------------------------------------
'* 注意事項：このメソッドで接続する場合は、`CDPBrowser.cls`の`reattach`メソッドに適用して使用して下さい
'***************************************************************************************************
Public Function AutoConnectBrowserCDP(UserName As String, Optional port As Long = D_port, Optional Host As String = D_hostName) As Boolean
    Const FromProcedureName As String = ThisClassName & ".AutoConnectBrowserCDP"


    '0. 前回のWinSock情報が取れちゃった場合は事前にCloseしておく
    If deserialize(UserName) Then DisconnectCDP

    '1. ブラウザ単位でリクエストして、結果を取得
    Dim ResultRequest As WebResponse
    Set ResultRequest = checkDebugWs(False, Host, port)

    '2. ステータスチェック
    With ResultRequest
        If .StatusCode = vbWebStatusOk Then
            '成功したら、`webSocketDebuggerUrl`を取得
            Dim webSocketDebuggerUrl As String
            webSocketDebuggerUrl = .Data("webSocketDebuggerUrl")
            printMsg info_, "Successfully retrieved Browser information.", FromProcedureName
        Else
            '正常以外はエラーで停止
            printMsg ERROR_, .StatusDescription & " - HttpStatus: " & .StatusCode, FromProcedureName, doRaiseError:=True
        End If
    End With

    '3. 末尾の"/"の位置を探索
    Dim StartPos As Long
    StartPos = InStrRev(webSocketDebuggerUrl, "/")

    '4. うまいぐあいに、接続パラメーターを取り出す
    Dim browserID As String
    browserID = Right$(webSocketDebuggerUrl, Len(webSocketDebuggerUrl) - StartPos)

    '5. そのパラメーターで接続
    AutoConnectBrowserCDP = ConnectCDP(UserName, "/devtools/browser/" & browserID, port, Host)
End Function

'***************************************************************************************************
'* 機能　　：事前に設定したパラメーターを元に、共通設定を施して、ws情報を取得するAPIアクセスを行います
'***************************************************************************************************
Private Function RequestHost(RequestParams As WebRequest, EndPointURL As String) As WebResponse
    '通信の設定
    Dim EndPointAPI As New WebClient
    With EndPointAPI
        'ホスト名URL
        .BaseUrl = EndPointURL

        'タイムアウト設定(5s程度)
        .TimeoutMS = 5000
    End With

    '事前設定と共通設定を使ってリクエストし、結果を返します
    Set RequestHost = EndPointAPI.Execute(RequestParams)
End Function

'***************************************************************************************************
'* 機能　　：タブ or ブラウザ単位でのws情報を取得する際のリクエストパラメータを生成し、リクエストします
'***************************************************************************************************
Private Function checkDebugWs(TabMode As Boolean, Host As String, port As Long) As WebResponse
    '1. リクエストパラメーターを設定する
    Dim RequestParams As New WebRequest
    With RequestParams
        'GET
        .Method = vbWebHttpGet

        'レスポンスのデータ形式を指定
        .ResponseFormat = vbWebFormatJson

        'パスパラメーターを指定
        .Resource = "/json/" & IIf(TabMode, "list", "version")
    End With

    '2. リクエストして、結果を返却
    Set checkDebugWs = RequestHost(RequestParams, "http://" & Host & ":" & port)
End Function

'***************************************************************************************************
'* 機能　　：「DevToolsActivePort」というファイルにアクセスして、今目の前のブラウザに接続処理します
'---------------------------------------------------------------------------------------------------
'* 返り値  ：接続成功可否
'* 引数　　：caps           `DevToolsActivePort`ファイルを探すための情報一式
'---------------------------------------------------------------------------------------------------
'* 詳細説明：https://developer.chrome.com/blog/chrome-devtools-mcp-debug-your-browser-session?hl=ja
'* 注意事項：・あくまでも、既にデバッグブラウザ起動済みとして動くフローにつき、ファイル存在チェックはしません
'            ・`caps`は、必要な設定を取り出した直後に、`Nothing`にします(ワンショット)
'***************************************************************************************************
Public Function AutoConnectDevToolsActivePort(caps As BrowserCapabilities) As Boolean
    '0. 前回のWinSock情報が取れちゃった場合は事前にCloseしておく
    If deserialize(caps.Set_UserDataDirName) Then DisconnectCDP

    '1. `DevToolsActivePort`のファイルパスを特定するための初期設定
    Dim checkDevToolsActivePort As CDPHost: Set checkDevToolsActivePort = New CDPHost
    checkDevToolsActivePort.Init caps, False

    '2. 情報を取得
    Dim DevToolsActivePortInfo: DevToolsActivePortInfo = checkDevToolsActivePort.AnalysisDevToolsActivePort

    '3. 接続
    AutoConnectDevToolsActivePort = ConnectCDP(caps.Set_UserDataDirName, CStr(DevToolsActivePortInfo(1)), CLng(DevToolsActivePortInfo(0)))

    '4. 設定が済んだので、破棄
    '※デフォルトインスタンスも破棄しないと、正常な参照カウントダウンができないので、合わせて行う
    Set caps = Nothing
    Set BrowserCapabilities = Nothing
End Function

'***************************************************************************************************
'* 機能　　：記録済みのWinSockハンドルを適用させて、WebSocket再接続儀式を飛ばします
'---------------------------------------------------------------------------------------------------
'* 引数    ：UserName   どのユーザーのWinSockハンドルを使用するか
'---------------------------------------------------------------------------------------------------
'* 注意事項：このメソッドで接続する場合は、`ReattachOptionsSet_Destruction:=False`を推奨します
'***************************************************************************************************
Public Sub ReConnectCDP(UserName As String)
    Const FromProcedureName As String = ThisClassName & ".ReConnectCDP"


    '1 .Excelテーブルから、取れてない場合はエラー停止
    If Not deserialize(UserName) Then printMsg ERROR_, "[" & UserName & "] cannot reattach because there is no WinSock handle information in the Excel table.", FromProcedureName, doRaiseError:=True

    '2. ハンドル情報自体は取れたので、正常終了ログを出す
    printMsg info_, "I found the WinSock handle for [" & UserName & "] in the Excel table. I will try to control CDP with this.", FromProcedureName
End Sub

'***************************************************************************************************
'* 機能　　：実行プロセス内のWebView2デバッグポートを開いて、WebSocket制御準備します。
'---------------------------------------------------------------------------------------------------
'* 注意事項：閉じる場合は、0未満にしてください
'***************************************************************************************************
Property Let EnsureWebView2DebugPort(port As Long)
    Const FromProcedureName As String = ThisClassName & ".EnsureWebView2DebugPort"
    Const EnvironmentName As String = "WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS"


    If port >= 0 Then
        SetEnvironmentVariableW StrPtr(EnvironmentName), StrPtr("--remote-debugging-port=" & port)
        printMsg info_, "I opened the debug port for WebView2: " & port, FromProcedureName

    Else
        SetEnvironmentVariableW StrPtr(EnvironmentName), 0
        printMsg info_, "I closed the debug port for WebView2.", FromProcedureName

    End If
End Property



'***************************************************************************************************
'                            ■■■ 設定情報読み書き処理 ■■■
'***************************************************************************************************
'* 機能　　：WinSock関連の接続情報をExcelテーブルに残します
'---------------------------------------------------------------------------------------------------
'* 引数　　：UserName           利用者識別名称
'            DevToolsTokenValue WebSocket再接続時に確認ダイアログを出さずに続行する専用キーのやつ
'---------------------------------------------------------------------------------------------------
'* 注意事項：・パイプハンドルはソケット値で代用します。`hProcess` / `dwProcessId` は `Shell` 起動時のみ実値です
'            ・ここでの、Dictionary.Add の Item 引数は `(hoge)` と括弧必須。64bit Dictionary が LongPtr を
'            　参照渡しと誤解して 稀にクラッシュする不具合を回避するための強制値渡しです。
'***************************************************************************************************
Private Sub serialize(UserName As String, DevToolsTokenValue As String)
    Const FromProcedureName As String = ThisClassName & ".serialize"


    '------------------ ソケット情報の記録 ------------------
    '※Pipe専用ハンドルは 0。ソケットとプロセス情報だけ実値を載せる
    Dim tmp As New Dictionary
    tmp.Add "hStdOutRd", 0
    tmp.Add "hStderrOutRd", 0
    tmp.Add "hStdInWr", 0
    tmp.Add "hCDPOutRd", (m_hSocket)
    tmp.Add "hCDPInWr", (m_hSocket)
    tmp.Add "hProcess", (hProcess)
    tmp.Add "dwProcessId", (dwProcessId)

    'Excelテーブルに、ハンドル情報を記録する
    Set ShSetting01_StartBrowser.TableBrowserHandle(UserName, FromProcedureName) = tmp


    '------------------ トークン情報の記録 ------------------
    '空文字の場合は記録しない
    If LenB(DevToolsTokenValue) = 0 Then Exit Sub

    '前の情報を消しておく
    tmp.RemoveAll
    tmp.Add DevToolsTokenName, DevToolsTokenValue

    'Excelテーブルに、トークン情報を記録する
    Set ShSetting01_StartBrowser.TableBrowserToken(UserName, FromProcedureName) = tmp
End Sub

'***************************************************************************************************
'* 機能　　：接続情報をExcelテーブルから取得し、クラス内変数に適用します
'---------------------------------------------------------------------------------------------------
'* 引数　　：UserName   利用者識別名称
'* 返り値  ：設定の読み取りができたかの論理値
'---------------------------------------------------------------------------------------------------
'* 詳細説明：WebSocketへの再接続の手間を減らす時にご利用ください。この場合、`SessionID`はKeepされます
'* 注意事項：ソケットの生存チェックは、`isAvailability`で確認してください
'***************************************************************************************************
Private Function deserialize(UserName As String) As Boolean
    Const FromProcedureName As String = ThisClassName & ".deserialize"


    'Excelテーブルから、`UserName`に紐づくパイプハンドル情報を読み込む
    Dim PipeInfo As Dictionary
    Set PipeInfo = ShSetting01_StartBrowser.TableBrowserHandle(UserName, FromProcedureName)

    '取得に失敗した場合は、Excelのテーブルに記録されてないので抜ける
    If PipeInfo Is Nothing Then printMsg WARN_, "WinSock information for '" & UserName & "' is not recorded in the table.", FromProcedureName: Exit Function

    'ハンドルに適用
    m_hSocket = PipeInfo("hCDPOutRd")   '`hCDPInWr`も同一番号
    hProcess = PipeInfo("hProcess")
    dwProcessId = PipeInfo("dwProcessId")

    '成功サインを返す
    m_IsConnected = True
    deserialize = True
End Function



'***************************************************************************************************
'                               ■■■ 初期化/後始末処理 ■■■
'***************************************************************************************************
'* 機能　　：クラス内変数の一部を初期化します
'***************************************************************************************************
Private Sub Class_Initialize()
    Const FromProcedureName As String = ThisClassName & ".Class_Initialize"


    'WinSock 2.2 の初期化
    Dim wsaDat As WSAData
    If WSAStartup(&H202, wsaDat) = 0 Then
        m_WSAInitialized = True
    Else
        Err.Raise vbObjectError + 1001, FromProcedureName, "WSAStartup の初期化に失敗しました。"
    End If

    '蓄積用バイト配列バッファーの初期化
    ReDim binBuffer(InitialBuffer - 1) As Byte
    Set WebSocketReceiveStream = CreateObject("ADODB.Stream")
    With WebSocketReceiveStream
        .Type = 1           ' adTypeBinary
        .Open
        .Write binBuffer    ' 疑似的に大きめのバッファーを確保
        .Position = 0       ' カーソルだけ先頭に戻す
        .SetEOS             ' 終端（EOS）としてマークする
    End With

    'ログID設定
    m_LogID = "WSID" & Format(Rnd * 1000, "000")

    'UTF8変換モードを設定
    Set Utf8Converter = New CharacterCodeConversion

    '各種ステータスを初期化
    m_hSocket = -1
    m_resPong = True
End Sub

Private Sub Class_Terminate()
    'クリーンして...
    If m_WSAInitialized Then
        Call WSACleanup
        m_WSAInitialized = False
    End If

    'ストリームをClose
    WebSocketReceiveStream.Close
    Set WebSocketReceiveStream = Nothing    ' 役目を終えたので、Windowsにメモリを返してあげる
End Sub
