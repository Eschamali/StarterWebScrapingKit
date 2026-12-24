Attribute VB_Name = "WebView2Thunks"
'***************************************************************************************************
'   WebView2用の機械語サンク・vtable呼び出し・SAFEARRAYメモリプリミティブを担う基盤モジュールです。
'
'   出典・移植元：WebView2-For-Excel-VBA プロジェクトの `Wv2Thunks.bas`(第9.16段階)。
'   このモジュールの心臓部(PointerAccessor/SAFEARRAYメモリプリミティブ、機械語サンク生成、
'   スロット管理、Handler_QueryInterface/AddRef/Release、センチネル機構)は、実機検証済みの
'   ロジックをそのまま移植したものであり、バイト列やオフセット値は一切変更していません。
'
'   このプロジェクト向けに追加/変更した点：
'     ・`HandlerKind`を、CDP用の4種類(HK_EnvironmentCompleted/HK_ControllerCompleted/
'       HK_CdpMethodCompleted/HK_CdpEventReceived)に絞った
'     ・`InitIIDTable`に、CallDevToolsProtocolMethodCompletedHandler と
'       DevToolsProtocolEventReceivedEventHandler の実IIDを追加した
'     ・ブレーク/リセット耐性のため、領域ヘッダー(`HEADER_SIZE`)を64→1024バイトに拡張し、
'       門番ルーチン・IUnknown門番スタブ・状態消失検知用のダミーIUnknownを配置した。
'       サンク先頭の生存フラグ判定(18バイト)は、門番ルーチン呼び出し(19バイト)に置き換えた
'       (サンク本体56バイトは移植元のまま)
'
'   ★ブレーク/リセット耐性(門番ルーチン)★
'     ・COMコールバック(Invoke/get_/put_に加え、QueryInterface、EnvOptのAddRef/Releaseも)は、
'       領域ヘッダーに置いた機械語の門番ルーチン(`WriteGuardRoutine`)を経由してからVBAへ入る。
'       ハンドラのAddRef/Releaseは門番も通らず、機械語だけでカウントする(`WriteHandlerRelease`)。
'       リセットの後片付け中にも届くが、その間はEbModeが0(待機中と同じ)で、門番では見分けられないため。
'       門番は次の場合、VBAを一切呼ばずにネイティブ側で即座に戻る
'         (1)領域の生存フラグが倒れている(`Thunks_Shutdown`済み、またはVBAのリセット/End/
'            ブックを閉じた等による状態消失)
'         (2)VBA本体の判定関数(EbMode相当)が2(ブレーク中)を返す。実行時エラーのダイアログ表示中など、
'            VBEのタイトルにブレーク表示が出ない場合も含め、VBA本体と同じ基準で止める。
'            (`EbMode`はVBE7.DLLからエクスポートされていないが、VBAのAddressOfスタブ自身が
'             +37に関数アドレスを埋め込んで呼んでいるので、そこから取り出す(`ResolveEbModeFromStub`)。
'             スタブもブレーク中は中継先を呼ばずにS_OKを返すが、QueryInterfaceで*ppvを書かないまま
'             成功を返す等でWebView2側が落ちるため、門番がその手前で止めてCOMの約束どおりに返す)
'            取り出せない場合の予備として、VBEのメインウィンドウのタイトルに"[中断]"/"[break]"が
'            含まれるかで判定する(`InternalGetWindowText`で読む。ウィンドウメッセージを送らないので再入しない)
'     ・状態消失の検知は「VBAがリセット時にモジュール変数の参照を自動解放する」性質を利用する。
'       ネイティブ製のダミーIUnknown(`m_stateLossGuard`)を保持しておき、そのReleaseが呼ばれた
'       瞬間に機械語側で生存フラグを倒す(VBAのコードは1行も走らない)
'     ・ブレーク中に届いたコールバックは破棄される(再開後、その応答待ちはタイムアウトし得る)。
'     ・リセット後のWebView2は、貼り付け先のウィンドウと運命を共にする。UserFormなら、フォームが破棄される
'       のと一緒に終了する。Excel本体のウィンドウに貼り付けた場合は、VBAから操作できないまま残る
'       (次に同じユーザー名で起動した時に`WebView2Host.cleanUpSessions`が終了させる)
'     ・(予備のタイトル判定時)VBEのメインウィンドウが未作成(一度もVBEを開いていない)、または必要なAPIが解決できない
'       環境では、(2)の判定は無効化し、(1)のみで動作する。ウィンドウはハンドラ確保のたびに
'       再探索する(`RefreshVbeWindow`)。英語/日本語以外のVBEは、`BREAK_TAG_*`の追加が必要
'     ・`WritePtrNatively`の引数は`LONG_PTR`(`LongPtr`ではない)。実行時エラーの原因になる
'
'   ★知見メモ：VBAのAddressOfスタブと、ブレーク中にコールバックが来ると落ちる理由★
'     ・`AddressOf`が返すアドレスは、VBA関数の本体ではなく、VBAが生成する中継用スタブ(x64で96バイト)。
'       x64(VBA7)で実機ダンプした中身は次のとおり(+の数値は10進のバイト位置)
'         [+0]  引数レジスタ(rcx/rdx/r8/r9)をスタックへ退避
'         [+20] mov rax, <手続き情報> / or rax,rax / jz SKIP   ← 手続きが無効なら呼ばない(リセット後と推測)
'         [+35] mov rax, <EbMode> / call rax                   ← imm64は+37。VBE7.DLL内の非公開関数
'         [+47] cmp rax, 2 / je SKIP                           ← 2=ブレーク中なら呼ばない
'         [+53] mov rax, <中継先>                              ← imm64は+55(`LATE_BIND_OFFSET`)
'         [+63] 引数を復元 / jmp rax                           ← VBA関数の本体へ
'         [+85] SKIP: xor rax,rax / ret                        ← 何もせず0を返す
'       VBA6時代の`EbMode`(0=デザイン、1=実行中、2=ブレーク中)は、VBA7のVBE7.DLLからはエクスポートされて
'       いない(GetProcAddressでは取れない)。ただし上記のとおりスタブ自身が直に呼んでいるので、+37から取り出せる
'     ・つまりブレーク中(実行時エラーのダイアログ表示中も含む)は、VBAのコードを動かせない代わりに、
'       どのコールバックにも一律で「何もせず0を返す」。この0は、VBA側からは止めようがない
'     ・0が害になるかどうかは、呼び出し側がその戻り値をどう扱うか次第
'         無害  ：戻り値を見ない/出力引数が無いもの(TimerProc、多くのWndProc等)。1回分が飛ぶだけ
'                 (VBA-SafeTimerがブレーク中も安全なのは、この「飛ばされるだけ」に乗っているため)
'         致命的：戻り値が成否(HRESULT)で、出力引数があるもの。0=S_OK(成功)なのに出力が空になる。
'                 代表がQueryInterface(*ppvを書かないまま成功)と`get_〇〇`系プロパティ。
'                 WebView2は返ったポインタを信用して使うため、fail-fast(0xc0000409)で落ちる
'     ・したがってCOMのコールバックでは、VBAより手前に「VBAの状態に左右されないネイティブの層」を置き、
'       ブレーク中/状態消失時にCOMの約束どおりの値を自前で返す必要がある(門番ルーチンの役目)。
'     ・リセット時の注意：実行途中のSub(モーダルの`.show`待ちも含む)を残したままリセットすると、VBAが
'       スタックを巻き戻す最中にUserFormごとWebView2も壊され、イベントハンドラのReleaseがまとめて届く。
'       このときEbModeは0で、ここでVBAへ入るとntdll.dllの0xc0000027(巻き戻しの失敗)で落ちる。
'       最上位のSubが完了済みなら巻き戻し自体が無いので、同じリセットでも落ちない。
'       また、コールバック内のVBAが動いている途中のリセットでは、巻き戻しがサンク自体を越える必要がある。
'       フレームを持つ自作の機械語は、巻き戻し情報を登録しておくこと(`RegisterThunkUnwindInfo`)
'     ・.NET経由でWebView2を使うと落ちないのも、CLRが用意するCCW(COM Callable Wrapper)がこの層を担い、
'       QueryInterface/AddRef/Releaseをネイティブで処理しているため
'***************************************************************************************************
Option Explicit
Option Private Module

#If Win64 Then
    Private Const NullPtr As LongLong = 0^
    Private Const PtrSize = 8
#Else
    #Error "このモジュールは64ビットVBA(x64)が必要です"
#End If



'***************************************************************************************************
'                                   ■■■ SafeArray / PointerAccessor ■■■
'***************************************************************************************************
' PointerAccessor / SafeArray logic
' Copyright (c) 2025 Cristian Buse
' Licensed under the MIT License
' https://github.com/WNKLER/refTypes/discussions/3
Private Enum SAFEARRAY_FEATURES
    FADF_AUTO = &H1
    FADF_FIXEDSIZE = &H10
End Enum

Private Type SAFEARRAYBOUND
    cElements As Long
    lLbound As Long
End Type

Private Type SAFEARRAY_1D
    cDims As Integer
    fFeatures As Integer
    cbElements As Long
    cLocks As Long
    pvData As LongPtr
    rgsabound0 As SAFEARRAYBOUND
End Type

Private Type PointerAccessor
    arr() As LongPtr
    sa As SAFEARRAY_1D
End Type



'***************************************************************************************************
'                                   ■■■ WindowsAPI宣言 ■■■
'***************************************************************************************************
' --- kernel32: メモリ / モジュール ---
Private Declare PtrSafe Function VirtualAlloc Lib "kernel32" ( _
    ByVal lpAddress As LongPtr, _
    ByVal dwSize As LongPtr, _
    ByVal flAllocationType As Long, _
    ByVal flProtect As Long) As LongPtr

Private Declare PtrSafe Function VirtualFree Lib "kernel32" ( _
    ByVal lpAddress As LongPtr, _
    ByVal dwSize As LongPtr, _
    ByVal dwFreeType As Long) As Long

' --- kernel32: 動的に作った機械語へ、例外の巻き戻し情報(x64)を登録/解除する ---
Private Declare PtrSafe Function RtlAddFunctionTable Lib "kernel32" ( _
    ByVal FunctionTable As LongPtr, _
    ByVal EntryCount As Long, _
    ByVal BaseAddress As LongPtr) As Byte

Private Declare PtrSafe Function RtlDeleteFunctionTable Lib "kernel32" ( _
    ByVal FunctionTable As LongPtr) As Byte

Private Declare PtrSafe Function VirtualQuery Lib "kernel32" ( _
    ByVal lpAddress As LongPtr, _
    ByRef lpBuffer As MEMORY_BASIC_INFORMATION, _
    ByVal dwLength As LongPtr) As LongPtr

' --- oleaut32: DispCallFunc ---
Private Declare PtrSafe Function DispCallFunc Lib "oleaut32" ( _
    ByVal pvInstance As LongPtr, _
    ByVal oVft As LongPtr, _
    ByVal cc As Long, _
    ByVal vtReturn As Integer, _
    ByVal cActuals As Long, _
    ByRef prgvt As Any, _
    ByRef prgpvarg As Any, _
    ByRef pvargResult As Any) As Long

' --- 文字列ヘルパー用API ---
Private Declare PtrSafe Function SysReAllocString Lib "oleaut32" ( _
    ByVal pbstr As LongPtr, _
    ByVal psz As LongPtr _
) As Long

Private Declare PtrSafe Sub CoTaskMemFree Lib "ole32" ( _
    ByVal pv As LongPtr)

Private Declare PtrSafe Function CoTaskMemAlloc Lib "ole32" ( _
    ByVal cb As LongPtr) As LongPtr

Private Declare PtrSafe Function lstrcpyW Lib "kernel32" ( _
    ByVal lpString1 As LongPtr, _
    ByVal lpString2 As LongPtr) As LongPtr

' --- モジュール/エクスポート解決(門番ルーチンが呼ぶ`InternalGetWindowText`/`wcsstr`の解決用) ---
Private Declare PtrSafe Function GetModuleHandleW Lib "kernel32" ( _
    ByVal lpModuleName As LongPtr) As LongPtr

Private Declare PtrSafe Function GetProcAddress Lib "kernel32" ( _
    ByVal hModule As LongPtr, _
    ByVal lpProcName As String) As LongPtr

' --- VBEメインウィンドウの探索(ブレーク判定用) ---
Private Declare PtrSafe Function FindWindowExW Lib "user32" ( _
    ByVal hwndParent As LongPtr, _
    ByVal hWndChildAfter As LongPtr, _
    ByVal lpszClass As LongPtr, _
    ByVal lpszWindow As LongPtr) As LongPtr

Private Declare PtrSafe Function GetWindowThreadProcessId Lib "user32" ( _
    ByVal hWnd As LongPtr, _
    ByRef lpdwProcessId As Long) As Long

Private Declare PtrSafe Function GetCurrentProcessId Lib "kernel32" () As Long

Private Declare PtrSafe Function IsWindow Lib "user32" ( _
    ByVal hWnd As LongPtr) As Long

Private Declare PtrSafe Function InternalGetWindowText Lib "user32" ( _
    ByVal hWnd As LongPtr, _
    ByVal pString As LongPtr, _
    ByVal cchMaxCount As Long) As Long

' --- 環境変数API(センチネル機構用) ---
Private Declare PtrSafe Function GetEnvironmentVariableW Lib "kernel32" ( _
    ByVal lpName As LongPtr, _
    ByVal lpBuffer As LongPtr, _
    ByVal nSize As Long) As Long

Private Declare PtrSafe Function SetEnvironmentVariableW Lib "kernel32" ( _
    ByVal lpName As LongPtr, _
    ByVal lpValue As LongPtr) As Long

' --- RECT構造体(ICoreWebView2Controller::put_Boundsに渡す) ---
Public Type RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

' --- POINT構造体(ICoreWebView2_9::put_DefaultDownloadDialogMarginに渡す) ---
Public Type POINT
    x As Long
    y As Long
End Type

' --- VirtualQuery用構造体(センチネルの健在判定用) ---
Private Type MEMORY_BASIC_INFORMATION
    BaseAddress As LongPtr
    AllocationBase As LongPtr
    AllocationProtect As Long
    pad1 As Long
    RegionSize As LongPtr
    state As Long
    Protect As Long
    Type_ As Long
    pad2 As Long
End Type



'***************************************************************************************************
'                                   ■■■ 各種定数 ■■■
'***************************************************************************************************
Private Const MEM_COMMIT             As Long = &H1000&
Private Const MEM_RESERVE            As Long = &H2000&
Private Const MEM_RELEASE            As Long = &H8000&    ' サフィックス必須(Integer誤判定の罠回避)
Private Const MEM_FREE               As Long = &H10000
Private Const PAGE_EXECUTE_READWRITE As Long = &H40&
Private Const PAGE_READWRITE         As Long = &H4&
Private Const S_OK                   As Long = 0
Private Const E_NOINTERFACE          As Long = &H80004002
Private Const CC_STDCALL             As Long = 4

' --- センチネル機構用定数 ---
Private Const SENTINEL_ENV_NAME    As String = "CDPWV2_VBA_LastRegion"
Private Const SENTINEL_BUFFER_SIZE As Long = 32

' --- スロット / 領域レイアウト定数(移植元のオフセット値をそのまま使用) ---
Private Const LATE_BIND_OFFSET As Long = 55
Private Const STUB_LEN         As Long = 91
Private Const THUNK_LEN        As Long = 75    ' 門番呼び出し19 + サンク本体56
Private Const THUNK_OFFSET     As Long = 96
Public Const VTABLE_OBJ_OFFSET As Long = 176
Private Const SLOT_SIZE        As Long = 224
Private Const SLOT_COUNT       As Long = 512
Private Const HEADER_SIZE      As Long = 1024  ' 下記`HDR_*`のレイアウトを収める(64の倍数を維持)
Private Const UNWIND_TABLE_OFFSET As Long = HEADER_SIZE + SLOT_SIZE * SLOT_COUNT   ' 全スロットの後ろに置く巻き戻し表
Private Const UNWIND_ENTRY_SIZE   As Long = 12     ' RUNTIME_FUNCTION(開始/終了/UNWIND_INFOの各RVA)
Private Const REGION_SIZE      As Long = UNWIND_TABLE_OFFSET + UNWIND_ENTRY_SIZE * SLOT_COUNT
Private Const THUNK_BUF_SIZE   As Long = 80
Private Const THUNK_BODY_OFFSET As Long = 19   ' サンク内で、サンク本体(`sub rsp, 0x38`)が始まる位置

' --- 領域ヘッダーのレイアウト(先頭からのオフセット) ---
'   機械語を置く区画は、すべて8の倍数のサイズで確保する(`WriteCodeBlock`が8バイト単位で書くため)
'   ★門番ルーチンの機械語が、+8/+16/+24/+32 を直接参照している(`WriteGuardRoutine`)。変更時は要同期★
Private Const HDR_ALIVE_FLAG_OFFSET      As Long = 0     ' 生存フラグ(1=生存)。門番が下位1バイトを見る
Private Const HDR_VBE_HWND_OFFSET        As Long = 8     ' VBEメインウィンドウのHWND(0ならブレーク判定しない)
Private Const HDR_GETTEXT_PTR_OFFSET     As Long = 16    ' user32!InternalGetWindowTextのアドレス
Private Const HDR_WCSSTR_PTR_OFFSET      As Long = 24    ' ntdll!wcsstrのアドレス
Private Const HDR_TAGLIST_OFFSET         As Long = 32    ' ブレーク判定タグへのポインタ配列(NULL終端。最大3+1)
Private Const HDR_TAG_TEXT_OFFSET        As Long = 64    ' タグ文字列(UTF-16、NULL終端)の格納域
Private Const HDR_TAG_TEXT_SIZE          As Long = 32    ' タグ1個あたり(15文字+NULLまで) × 最大3個
Private Const HDR_GUARD_OFFSET           As Long = 160   ' 門番ルーチン(192。有効長135)
Private Const HDR_GUARD_SIZE             As Long = 192
Private Const HDR_HANDLER_QI_OFFSET      As Long = 352   ' ハンドラ用QI門番スタブ(64)
Private Const HDR_HANDLER_ADDREF_OFFSET  As Long = 416   ' ハンドラ用AddRef(機械語のみで完結。16。+432～543は空き)
Private Const HDR_ENVOPT_QI_OFFSET       As Long = 544   ' EnvOpt用QI門番スタブ(64)
Private Const HDR_ENVOPT_ADDREF_OFFSET   As Long = 608   ' EnvOpt用AddRef門番スタブ(64)
Private Const HDR_ENVOPT_RELEASE_OFFSET  As Long = 672   ' EnvOpt用Release門番スタブ(64)
Private Const HDR_STATELOSS_OBJ_OFFSET   As Long = 736   ' 状態消失検知用ダミーIUnknown(this 8 + vtable 24)
Private Const HDR_STATELOSS_QI_OFFSET    As Long = 768   ' 同QueryInterface(32)
Private Const HDR_STATELOSS_ADDREF_OFFSET  As Long = 800 ' 同AddRef(16)
Private Const HDR_STATELOSS_RELEASE_OFFSET As Long = 816 ' 同Release(16) ※ここまで832バイト
Private Const HDR_TRACE_PTR_OFFSET       As Long = 832   ' 【診断用】記録用メモリのアドレス(8)
Private Const HDR_RELEASED_PENDING_OFFSET As Long = 840  ' 未回収ハンドラあり(1=あり)。`WriteHandlerRelease`の機械語が直接参照
Private Const HDR_HANDLER_RELEASE_OFFSET As Long = 848   ' ハンドラ用Release(機械語のみで完結。48。有効長41)
Private Const HDR_HANDLER_RELEASE_SIZE   As Long = 48
Private Const HDR_THUNK_UNWIND_OFFSET    As Long = 896   ' サンク本体のUNWIND_INFO(8。全スロット共用) ※ここまで904バイト
Private Const HDR_GUARD_STUB_SIZE        As Long = 64

' --- ハンドラの参照カウント(vtableオブジェクト先頭=thisからのオフセット。スロット末尾の空き8バイト) ---
'   下位4バイト=参照カウント、上位4バイト(+44)=「0になったが、まだVBA側で回収していない」印
Private Const REFCOUNT_FROM_THIS   As Long = 40
Private Const REFCOUNT_RELEASED    As LongLong = &H100000000^   ' カウント0 + 未回収の印

' --- 【診断用】門番の記録(`Thunks_DebugStartTrace`)。値は`WriteGuardRoutineTrace`の機械語と同期させること ---
Private Const TRACE_BLOCK_SIZE     As Long = 12288
Private Const TRACE_KINDS_OFFSET   As Long = 16     ' スロットごとのHandlerKind(512)
Private Const TRACE_ENTRIES_OFFSET As Long = 1024   ' 記録本体(1件16：戻り先8 + EbMode 8)
Private Const TRACE_ENTRY_COUNT    As Long = 512

' --- ブレーク判定 ---
Private Const VBE_MAIN_WINDOW_CLASS As String = "wndclass_desked_gsk"   ' VBEメインウィンドウのクラス名
Private Const BREAK_TAG_EN          As String = "[break]"               ' 英語版VBEのブレーク中表示
' 日本語版の"[中断]"は、ソースの文字コードに依存しないよう`ChrW`で組み立てる(`BreakTagJa`)
Private Const EBMODE_RUN           As Long = 1                         ' EbMode相当の戻り値：実行中
Private Const EBMODE_BREAK         As Long = 2                         ' 同：ブレーク中(門番の`cmp rax, 2`と対応)
Private Const MEM_IMAGE            As Long = &H1000000
Private Const PAGE_EXECUTE_ANY     As Long = &HF0&                     ' PAGE_EXECUTE/_READ/_READWRITE/_WRITECOPY

' --- EnvOpt(ICoreWebView2EnvironmentOptions)用の複合fakeオブジェクト、メモリレイアウト定数 ---
' `EnvOpt_CreateNative`が確保するブロックは、7つのCOMインターフェース識別(this)を1つの
' ブロックに同居させる(base+Options2/3/5/6/7/8。Options4[CustomSchemeRegistrations]は
' 配列を扱う特殊な形のため対象外)。各`ENVOPT_THISxxx_OFFSET`がそれぞれの識別(this)セルで、
' その中身(vtable配列の先頭アドレス)が対応する`ENVOPT_VTABLE_xxx_OFFSET`を指す。
' `EnvOpt_ResolveBlockBase`はこの関係の逆算で「どのthisで呼ばれたか」からブロック先頭を復元する
Private Const ENVOPT_THISBASE_OFFSET   As Long = 0     ' ICoreWebView2EnvironmentOptions識別(this)
Private Const ENVOPT_THISOPTS6_OFFSET  As Long = 8     ' ICoreWebView2EnvironmentOptions6識別(this)
Private Const ENVOPT_THISOPTS2_OFFSET  As Long = 152   ' ICoreWebView2EnvironmentOptions2識別(this)
Private Const ENVOPT_THISOPTS3_OFFSET  As Long = 160   ' ICoreWebView2EnvironmentOptions3識別(this)
Private Const ENVOPT_THISOPTS5_OFFSET  As Long = 168   ' ICoreWebView2EnvironmentOptions5識別(this)
Private Const ENVOPT_THISOPTS7_OFFSET  As Long = 176   ' ICoreWebView2EnvironmentOptions7識別(this)
Private Const ENVOPT_THISOPTS8_OFFSET  As Long = 184   ' ICoreWebView2EnvironmentOptions8識別(this)
Private Const ENVOPT_REFCOUNT_OFFSET   As Long = 16
Private Const ENVOPT_VTABLE_BASE_OFFSET  As Long = 24   ' 11スロット(IUnknown3+基底8) * 8bytes = 88
Private Const ENVOPT_VTABLE_OPTS6_OFFSET As Long = 112  ' 5スロット(IUnknown3+Options6用2) * 8bytes = 40
Private Const ENVOPT_VTABLE_OPTS2_OFFSET As Long = 192  ' 5スロット(IUnknown3+Options2用2) * 8bytes = 40
Private Const ENVOPT_VTABLE_OPTS3_OFFSET As Long = 232  ' 5スロット(IUnknown3+Options3用2) * 8bytes = 40
Private Const ENVOPT_VTABLE_OPTS5_OFFSET As Long = 272  ' 5スロット(IUnknown3+Options5用2) * 8bytes = 40
Private Const ENVOPT_VTABLE_OPTS7_OFFSET As Long = 312  ' 7スロット(IUnknown3+Options7用4) * 8bytes = 56
Private Const ENVOPT_VTABLE_OPTS8_OFFSET As Long = 368  ' 5スロット(IUnknown3+Options8用2) * 8bytes = 40
Private Const ENVOPT_BLOCK_SIZE        As Long = 512    ' 408byte使用。余裕を持たせて512確保



'***************************************************************************************************
'                                   ■■■ GUID型 / HandlerKind ■■■
'***************************************************************************************************
Public Type GUID
    data1 As Long
    Data2 As Integer
    Data3 As Integer
    Data4(0 To 7) As Byte
End Type

Public Enum HandlerKind
    HK_None = 0
    HK_EnvironmentCompleted = 1
    HK_ControllerCompleted = 2
    HK_CdpMethodCompleted = 3    ' ICoreWebView2CallDevToolsProtocolMethodCompletedHandler(通常版/ForSession版で共用)
    HK_CdpEventReceived = 4      ' ICoreWebView2DevToolsProtocolEventReceivedEventHandler(永続)

    ' --- EnvOpt(ICoreWebView2EnvironmentOptions/Options6)の各get_/put_専用 ---
    ' 1個のkind = 1個のvtableスロット(=1個のプロパティのget_またはput_)。
    ' `EnvOpt_CreateNative`が、これら1個ずつに専用のスロットを`AcquireHandlerFor`で
    ' 確保し、その`.Slot`(生の呼び出しエントリ)を自前組み立てのvtable配列へ直接埋め込む
    HK_EnvOpt_GetAdditionalBrowserArguments = 5
    HK_EnvOpt_PutAdditionalBrowserArguments = 6
    HK_EnvOpt_GetLanguage = 7
    HK_EnvOpt_PutLanguage = 8
    HK_EnvOpt_GetTargetCompatibleBrowserVersion = 9
    HK_EnvOpt_PutTargetCompatibleBrowserVersion = 10
    HK_EnvOpt_GetAllowSingleSignOnUsingOSPrimaryAccount = 11
    HK_EnvOpt_PutAllowSingleSignOnUsingOSPrimaryAccount = 12
    HK_EnvOpt_GetAreBrowserExtensionsEnabled = 13
    HK_EnvOpt_PutAreBrowserExtensionsEnabled = 14

    HK_AddBrowserExtensionCompleted = 15    ' ICoreWebView2ProfileAddBrowserExtensionCompletedHandler
    HK_GetBrowserExtensionsCompleted = 16   ' ICoreWebView2ProfileGetBrowserExtensionsCompletedHandler
    HK_RemoveBrowserExtensionCompleted = 17 ' ICoreWebView2BrowserExtensionRemoveCompletedHandler

    ' --- EnvOpt(ICoreWebView2EnvironmentOptions2/3/5/7/8)の各get_/put_専用 ---
    HK_EnvOpt_GetExclusiveUserDataFolderAccess = 18
    HK_EnvOpt_PutExclusiveUserDataFolderAccess = 19
    HK_EnvOpt_GetIsCustomCrashReportingEnabled = 20
    HK_EnvOpt_PutIsCustomCrashReportingEnabled = 21
    HK_EnvOpt_GetEnableTrackingPrevention = 22
    HK_EnvOpt_PutEnableTrackingPrevention = 23
    HK_EnvOpt_GetChannelSearchKind = 24
    HK_EnvOpt_PutChannelSearchKind = 25
    HK_EnvOpt_GetReleaseChannels = 26
    HK_EnvOpt_PutReleaseChannels = 27
    HK_EnvOpt_GetScrollBarStyle = 28
    HK_EnvOpt_PutScrollBarStyle = 29
End Enum



'***************************************************************************************************
'                                   ■■■ 各種モジュール変数 ■■■
'***************************************************************************************************
Private m_pHandler_QI       As LongPtr

' --- EnvOpt(複合fakeオブジェクト)専用のQI/AddRef/Release実アドレス ---
Private m_pEnvOptQI      As LongPtr
Private m_pEnvOptAddRef  As LongPtr
Private m_pEnvOptRelease As LongPtr

Private m_pRegionBase As LongPtr
Private m_freeHead    As Long
Private m_freeNext()  As Long
Private m_inUse       As Long

Private m_handlers(0 To SLOT_COUNT - 1) As WebView2CallbackHandler
Private m_iidTable(HK_None To HK_RemoveBrowserExtensionCompleted) As GUID
Private m_iidIUnknown As GUID

' --- EnvOptが実装するインターフェースのIID ---
Private m_iidEnvOptBase  As GUID   ' ICoreWebView2EnvironmentOptions
Private m_iidEnvOptOpts6 As GUID   ' ICoreWebView2EnvironmentOptions6
Private m_iidEnvOptOpts2 As GUID   ' ICoreWebView2EnvironmentOptions2
Private m_iidEnvOptOpts3 As GUID   ' ICoreWebView2EnvironmentOptions3
Private m_iidEnvOptOpts5 As GUID   ' ICoreWebView2EnvironmentOptions5
Private m_iidEnvOptOpts7 As GUID   ' ICoreWebView2EnvironmentOptions7
Private m_iidEnvOptOpts8 As GUID   ' ICoreWebView2EnvironmentOptions8

Private m_loaderModule As LongPtr   ' EnsureWebView2LoaderResolvedが解決したHMODULE。0なら未解決

' 状態消失(リセット/End/ブックを閉じる等)の検知用。中身は領域ヘッダーのダミーIUnknownで、
' AddRefせずに直接書き込む。VBAがこの変数を自動解放した瞬間、ダミーのRelease(機械語)が
' 生存フラグを倒す。★VBAコードから`Set`/比較等で触らないこと★
Private m_stateLossGuard As IUnknown

' EntryPointスタブのソース(空Sub。AddressOfでVBAランタイム生成のトランポリンを取得するために存在)
Private Sub EntryPoint(): End Sub



'***************************************************************************************************
'                              ■■■ AcquireHandlerFor ■■■
'***************************************************************************************************
'* 機能　　：新規のCOMコールバックハンドラを1個確保します
'---------------------------------------------------------------------------------------------------
'* 返り値  ：初期化済みの`WebView2CallbackHandler`(失敗時`Nothing`)
'* 引数　　：kind    このハンドラの種別
'            owner   コールバック受信先オブジェクト(`Public`メソッドが動的束縛で呼ばれる)
'***************************************************************************************************
Public Function AcquireHandlerFor( _
    ByVal kind As HandlerKind, _
    ByVal owner As Object) As WebView2CallbackHandler

    If m_pRegionBase = 0 Then
        If Not Thunks_Init() Then Exit Function
    End If

    ' VBEを後から開いた/閉じて開き直した場合に備え、ブレーク判定用のウィンドウを確認し直す
    RefreshVbeWindow

    ' 参照カウントが0になったハンドラがあれば、ここで回収する(Releaseの機械語は印を付けるだけのため)
    Thunks_SweepReleased

    Dim h As WebView2CallbackHandler
    Set h = New WebView2CallbackHandler

    Dim pHandlerInvoke As LongPtr
    pHandlerInvoke = GetClassMethodAddrAtFixedSlot(h, 7)
    If pHandlerInvoke = 0 Then Exit Function

    Dim pSlot As LongPtr
    pSlot = Thunks_AcquireSlot(h, ObjPtr(h), pHandlerInvoke)
    If pSlot = 0 Then Exit Function

    h.Init kind, owner, pSlot

    Set AcquireHandlerFor = h
End Function



'***************************************************************************************************
'                              ■■■ EnvOpt(ICoreWebView2EnvironmentOptions) ■■■
'***************************************************************************************************
'   `ICoreWebView2CreateCoreWebView2EnvironmentCompletedHandler`等の「1メソッドだけのfake
'   オブジェクト」とは異なり、`ICoreWebView2EnvironmentOptions`は8個(get/put4組)、
'   `ICoreWebView2EnvironmentOptions6`はさらに2個(get/put1組)のメソッドを持つ**複合**インター
'   フェースで、しかも両者は継承チェーンではなく独立している(`Settings`/`Controller`/`Profile`の
'   ようにQueryInterfaceで1本のポインタに寄せられない)。そのため、1個のfakeオブジェクトに
'   2本のvtable配列(2種類のthis識別)を持たせる自前実装が必要になる。
'
'   ★方式★
'     ・プロパティ1個(get_またはput_1個)につき、`AcquireHandlerFor`で専用スロットを1個確保し、
'       その`.Slot`(生の呼び出しエントリ。`.Slot + VTABLE_OBJ_OFFSET`ではない点に注意)を
'       自前のvtable配列へ直接埋め込む
'     ・QueryInterface/AddRef/Releaseは複合オブジェクト専用の実装(`EnvOpt_QueryInterface`等、
'       本モジュールの標準Function)を新設し、共有する。vtableには領域ヘッダーの門番スタブ
'       (`HDR_ENVOPT_*`)を入れ、門番を通過した場合のみAddressOf先のVBA関数へ中継する
'     ・ブロックレイアウトは固定オフセット(`ENVOPT_*`定数)。thisポインタ(オフセット0/8)から
'       ブロック先頭を逆算できるよう設計してあり、複数インスタンスが同時に存在してもよい
'     ・参照カウントは実装するが、`Release`が0になっても実メモリ解放は行わない(WebView2Loaderが
'       いつまで参照を保持するか保証がないため)。実解放は`EnvOpt_DestroyNative`をVBA側から
'       明示的に呼んだときのみ行う(`WebView2Host.RunWebView2`が、Environment作成の完了
'       待ち後に呼ぶ)
'***************************************************************************************************
'* 機能　　：`ICoreWebView2EnvironmentOptions`(+`Options6`)を実装するfakeオブジェクトを構築します
'---------------------------------------------------------------------------------------------------
'* 引数　　：owner  `EnvOpt_OnGetXxx`/`EnvOpt_OnPutXxx`(全てPublic Sub必須)を持つ
'            `WebView2EnvOptions`インスタンス
'* 返り値  ：`CreateCoreWebView2EnvironmentWithOptions`へそのまま渡せるポインタ(失敗時0)
'***************************************************************************************************
Public Function EnvOpt_CreateNative(ByVal owner As Object) As LongPtr
    Const FromProcedureName As String = "WebView2Thunks.EnvOpt_CreateNative"

    If m_pRegionBase = 0 Then
        If Not Thunks_Init() Then Exit Function
    End If

    Dim blockBase As LongPtr
    blockBase = VirtualAlloc(0, ENVOPT_BLOCK_SIZE, MEM_COMMIT Or MEM_RESERVE, PAGE_READWRITE)
    If blockBase = 0 Then Exit Function

    Dim k As Long
    For k = 0 To ENVOPT_BLOCK_SIZE - 1 Step 8
        MemLongPtr(blockBase + k) = 0^
    Next k

    ' --- プロパティ10個分(get/put4組+get/put1組)の専用スロットを確保 ---
    Dim hGetArgs As WebView2CallbackHandler, hPutArgs As WebView2CallbackHandler
    Dim hGetLang As WebView2CallbackHandler, hPutLang As WebView2CallbackHandler
    Dim hGetVer  As WebView2CallbackHandler, hPutVer  As WebView2CallbackHandler
    Dim hGetSSO  As WebView2CallbackHandler, hPutSSO  As WebView2CallbackHandler
    Dim hGetExt  As WebView2CallbackHandler, hPutExt  As WebView2CallbackHandler

    Set hGetArgs = AcquireHandlerFor(HK_EnvOpt_GetAdditionalBrowserArguments, owner)
    Set hPutArgs = AcquireHandlerFor(HK_EnvOpt_PutAdditionalBrowserArguments, owner)
    Set hGetLang = AcquireHandlerFor(HK_EnvOpt_GetLanguage, owner)
    Set hPutLang = AcquireHandlerFor(HK_EnvOpt_PutLanguage, owner)
    Set hGetVer = AcquireHandlerFor(HK_EnvOpt_GetTargetCompatibleBrowserVersion, owner)
    Set hPutVer = AcquireHandlerFor(HK_EnvOpt_PutTargetCompatibleBrowserVersion, owner)
    Set hGetSSO = AcquireHandlerFor(HK_EnvOpt_GetAllowSingleSignOnUsingOSPrimaryAccount, owner)
    Set hPutSSO = AcquireHandlerFor(HK_EnvOpt_PutAllowSingleSignOnUsingOSPrimaryAccount, owner)
    Set hGetExt = AcquireHandlerFor(HK_EnvOpt_GetAreBrowserExtensionsEnabled, owner)
    Set hPutExt = AcquireHandlerFor(HK_EnvOpt_PutAreBrowserExtensionsEnabled, owner)

    ' --- プロパティ6個分(Options2/3/5/7[2組]/8)の専用スロットを新規確保 ---
    Dim hGetExcl As WebView2CallbackHandler, hPutExcl As WebView2CallbackHandler
    Dim hGetCrash As WebView2CallbackHandler, hPutCrash As WebView2CallbackHandler
    Dim hGetTrack As WebView2CallbackHandler, hPutTrack As WebView2CallbackHandler
    Dim hGetChKind As WebView2CallbackHandler, hPutChKind As WebView2CallbackHandler
    Dim hGetRelCh As WebView2CallbackHandler, hPutRelCh As WebView2CallbackHandler
    Dim hGetScroll As WebView2CallbackHandler, hPutScroll As WebView2CallbackHandler

    Set hGetExcl = AcquireHandlerFor(HK_EnvOpt_GetExclusiveUserDataFolderAccess, owner)
    Set hPutExcl = AcquireHandlerFor(HK_EnvOpt_PutExclusiveUserDataFolderAccess, owner)
    Set hGetCrash = AcquireHandlerFor(HK_EnvOpt_GetIsCustomCrashReportingEnabled, owner)
    Set hPutCrash = AcquireHandlerFor(HK_EnvOpt_PutIsCustomCrashReportingEnabled, owner)
    Set hGetTrack = AcquireHandlerFor(HK_EnvOpt_GetEnableTrackingPrevention, owner)
    Set hPutTrack = AcquireHandlerFor(HK_EnvOpt_PutEnableTrackingPrevention, owner)
    Set hGetChKind = AcquireHandlerFor(HK_EnvOpt_GetChannelSearchKind, owner)
    Set hPutChKind = AcquireHandlerFor(HK_EnvOpt_PutChannelSearchKind, owner)
    Set hGetRelCh = AcquireHandlerFor(HK_EnvOpt_GetReleaseChannels, owner)
    Set hPutRelCh = AcquireHandlerFor(HK_EnvOpt_PutReleaseChannels, owner)
    Set hGetScroll = AcquireHandlerFor(HK_EnvOpt_GetScrollBarStyle, owner)
    Set hPutScroll = AcquireHandlerFor(HK_EnvOpt_PutScrollBarStyle, owner)

    If hGetArgs Is Nothing Or hPutArgs Is Nothing Or hGetLang Is Nothing Or hPutLang Is Nothing _
        Or hGetVer Is Nothing Or hPutVer Is Nothing Or hGetSSO Is Nothing Or hPutSSO Is Nothing _
        Or hGetExt Is Nothing Or hPutExt Is Nothing _
        Or hGetExcl Is Nothing Or hPutExcl Is Nothing Or hGetCrash Is Nothing Or hPutCrash Is Nothing _
        Or hGetTrack Is Nothing Or hPutTrack Is Nothing Or hGetChKind Is Nothing Or hPutChKind Is Nothing _
        Or hGetRelCh Is Nothing Or hPutRelCh Is Nothing Or hGetScroll Is Nothing Or hPutScroll Is Nothing Then

        Debug.Print FromProcedureName & ": ハンドラスロットの確保に失敗しました"
        If Not (hGetArgs Is Nothing) Then Thunks_ReleaseSlot hGetArgs.Slot
        If Not (hPutArgs Is Nothing) Then Thunks_ReleaseSlot hPutArgs.Slot
        If Not (hGetLang Is Nothing) Then Thunks_ReleaseSlot hGetLang.Slot
        If Not (hPutLang Is Nothing) Then Thunks_ReleaseSlot hPutLang.Slot
        If Not (hGetVer Is Nothing) Then Thunks_ReleaseSlot hGetVer.Slot
        If Not (hPutVer Is Nothing) Then Thunks_ReleaseSlot hPutVer.Slot
        If Not (hGetSSO Is Nothing) Then Thunks_ReleaseSlot hGetSSO.Slot
        If Not (hPutSSO Is Nothing) Then Thunks_ReleaseSlot hPutSSO.Slot
        If Not (hGetExt Is Nothing) Then Thunks_ReleaseSlot hGetExt.Slot
        If Not (hPutExt Is Nothing) Then Thunks_ReleaseSlot hPutExt.Slot
        If Not (hGetExcl Is Nothing) Then Thunks_ReleaseSlot hGetExcl.Slot
        If Not (hPutExcl Is Nothing) Then Thunks_ReleaseSlot hPutExcl.Slot
        If Not (hGetCrash Is Nothing) Then Thunks_ReleaseSlot hGetCrash.Slot
        If Not (hPutCrash Is Nothing) Then Thunks_ReleaseSlot hPutCrash.Slot
        If Not (hGetTrack Is Nothing) Then Thunks_ReleaseSlot hGetTrack.Slot
        If Not (hPutTrack Is Nothing) Then Thunks_ReleaseSlot hPutTrack.Slot
        If Not (hGetChKind Is Nothing) Then Thunks_ReleaseSlot hGetChKind.Slot
        If Not (hPutChKind Is Nothing) Then Thunks_ReleaseSlot hPutChKind.Slot
        If Not (hGetRelCh Is Nothing) Then Thunks_ReleaseSlot hGetRelCh.Slot
        If Not (hPutRelCh Is Nothing) Then Thunks_ReleaseSlot hPutRelCh.Slot
        If Not (hGetScroll Is Nothing) Then Thunks_ReleaseSlot hGetScroll.Slot
        If Not (hPutScroll Is Nothing) Then Thunks_ReleaseSlot hPutScroll.Slot
        VirtualFree blockBase, 0, MEM_RELEASE
        Exit Function
    End If

    ' --- IUnknown3メソッドは、VBA関数を直接ではなく門番スタブ経由で呼ばせる ---
    '     (門番スタブは`Thunks_Init`が領域ヘッダーに書き込み済み。中継先は`EnvOpt_QueryInterface`等)
    Dim pGuardQI As LongPtr, pGuardAddRef As LongPtr, pGuardRelease As LongPtr
    pGuardQI = m_pRegionBase + HDR_ENVOPT_QI_OFFSET
    pGuardAddRef = m_pRegionBase + HDR_ENVOPT_ADDREF_OFFSET
    pGuardRelease = m_pRegionBase + HDR_ENVOPT_RELEASE_OFFSET

    ' --- thisセル(それぞれのオフセットに、対応するvtable配列の先頭アドレスを書く) ---
    MemLongPtr(blockBase + ENVOPT_THISBASE_OFFSET) = blockBase + ENVOPT_VTABLE_BASE_OFFSET
    MemLongPtr(blockBase + ENVOPT_THISOPTS6_OFFSET) = blockBase + ENVOPT_VTABLE_OPTS6_OFFSET
    MemLongPtr(blockBase + ENVOPT_THISOPTS2_OFFSET) = blockBase + ENVOPT_VTABLE_OPTS2_OFFSET
    MemLongPtr(blockBase + ENVOPT_THISOPTS3_OFFSET) = blockBase + ENVOPT_VTABLE_OPTS3_OFFSET
    MemLongPtr(blockBase + ENVOPT_THISOPTS5_OFFSET) = blockBase + ENVOPT_VTABLE_OPTS5_OFFSET
    MemLongPtr(blockBase + ENVOPT_THISOPTS7_OFFSET) = blockBase + ENVOPT_VTABLE_OPTS7_OFFSET
    MemLongPtr(blockBase + ENVOPT_THISOPTS8_OFFSET) = blockBase + ENVOPT_VTABLE_OPTS8_OFFSET

    ' --- vtable配列(base、11スロット:IUnknown3+get/put4組) ---
    Dim vb As LongPtr: vb = blockBase + ENVOPT_VTABLE_BASE_OFFSET
    MemLongPtr(vb + 0 * PtrSize) = pGuardQI
    MemLongPtr(vb + 1 * PtrSize) = pGuardAddRef
    MemLongPtr(vb + 2 * PtrSize) = pGuardRelease
    MemLongPtr(vb + 3 * PtrSize) = hGetArgs.Slot
    MemLongPtr(vb + 4 * PtrSize) = hPutArgs.Slot
    MemLongPtr(vb + 5 * PtrSize) = hGetLang.Slot
    MemLongPtr(vb + 6 * PtrSize) = hPutLang.Slot
    MemLongPtr(vb + 7 * PtrSize) = hGetVer.Slot
    MemLongPtr(vb + 8 * PtrSize) = hPutVer.Slot
    MemLongPtr(vb + 9 * PtrSize) = hGetSSO.Slot
    MemLongPtr(vb + 10 * PtrSize) = hPutSSO.Slot

    ' --- vtable配列(Options6、5スロット:IUnknown3+get/put1組) ---
    Dim v6 As LongPtr: v6 = blockBase + ENVOPT_VTABLE_OPTS6_OFFSET
    MemLongPtr(v6 + 0 * PtrSize) = pGuardQI
    MemLongPtr(v6 + 1 * PtrSize) = pGuardAddRef
    MemLongPtr(v6 + 2 * PtrSize) = pGuardRelease
    MemLongPtr(v6 + 3 * PtrSize) = hGetExt.Slot
    MemLongPtr(v6 + 4 * PtrSize) = hPutExt.Slot

    ' --- vtable配列(Options2、5スロット:IUnknown3+get/put1組) ---
    Dim v2 As LongPtr: v2 = blockBase + ENVOPT_VTABLE_OPTS2_OFFSET
    MemLongPtr(v2 + 0 * PtrSize) = pGuardQI
    MemLongPtr(v2 + 1 * PtrSize) = pGuardAddRef
    MemLongPtr(v2 + 2 * PtrSize) = pGuardRelease
    MemLongPtr(v2 + 3 * PtrSize) = hGetExcl.Slot
    MemLongPtr(v2 + 4 * PtrSize) = hPutExcl.Slot

    ' --- vtable配列(Options3、5スロット:IUnknown3+get/put1組) ---
    Dim v3 As LongPtr: v3 = blockBase + ENVOPT_VTABLE_OPTS3_OFFSET
    MemLongPtr(v3 + 0 * PtrSize) = pGuardQI
    MemLongPtr(v3 + 1 * PtrSize) = pGuardAddRef
    MemLongPtr(v3 + 2 * PtrSize) = pGuardRelease
    MemLongPtr(v3 + 3 * PtrSize) = hGetCrash.Slot
    MemLongPtr(v3 + 4 * PtrSize) = hPutCrash.Slot

    ' --- vtable配列(Options5、5スロット:IUnknown3+get/put1組) ---
    Dim v5 As LongPtr: v5 = blockBase + ENVOPT_VTABLE_OPTS5_OFFSET
    MemLongPtr(v5 + 0 * PtrSize) = pGuardQI
    MemLongPtr(v5 + 1 * PtrSize) = pGuardAddRef
    MemLongPtr(v5 + 2 * PtrSize) = pGuardRelease
    MemLongPtr(v5 + 3 * PtrSize) = hGetTrack.Slot
    MemLongPtr(v5 + 4 * PtrSize) = hPutTrack.Slot

    ' --- vtable配列(Options7、7スロット:IUnknown3+ChannelSearchKind/ReleaseChannels各get/put) ---
    Dim v7 As LongPtr: v7 = blockBase + ENVOPT_VTABLE_OPTS7_OFFSET
    MemLongPtr(v7 + 0 * PtrSize) = pGuardQI
    MemLongPtr(v7 + 1 * PtrSize) = pGuardAddRef
    MemLongPtr(v7 + 2 * PtrSize) = pGuardRelease
    MemLongPtr(v7 + 3 * PtrSize) = hGetChKind.Slot
    MemLongPtr(v7 + 4 * PtrSize) = hPutChKind.Slot
    MemLongPtr(v7 + 5 * PtrSize) = hGetRelCh.Slot
    MemLongPtr(v7 + 6 * PtrSize) = hPutRelCh.Slot

    ' --- vtable配列(Options8、5スロット:IUnknown3+get/put1組) ---
    Dim v8 As LongPtr: v8 = blockBase + ENVOPT_VTABLE_OPTS8_OFFSET
    MemLongPtr(v8 + 0 * PtrSize) = pGuardQI
    MemLongPtr(v8 + 1 * PtrSize) = pGuardAddRef
    MemLongPtr(v8 + 2 * PtrSize) = pGuardRelease
    MemLongPtr(v8 + 3 * PtrSize) = hGetScroll.Slot
    MemLongPtr(v8 + 4 * PtrSize) = hPutScroll.Slot

    MemLongPtr(blockBase + ENVOPT_REFCOUNT_OFFSET) = 1^

    EnvOpt_CreateNative = blockBase + ENVOPT_THISBASE_OFFSET
End Function

'***************************************************************************************************
'* 機能　　：VBA(所有者)側が持っている分の参照を1つ手放します
'---------------------------------------------------------------------------------------------------
'* 引数　　：pThisBase  `EnvOpt_CreateNative`の返り値(=ブロック先頭アドレス)
'---------------------------------------------------------------------------------------------------
'* 注意事項：★重要★ 実メモリの解放(`EnvOpt_FreeBlock`)は、ここで無条件には行わない。
'            参照カウントが実際に0になった時(=WebView2Loader側も含め、誰も参照していない
'            ことが確定した時)にのみ`EnvOpt_ReleaseInternal`経由で行われる。
'            (以前は「Environment作成の完了待ち後だから、もう誰も見てないはず」という
'            タイミングの推測だけで無条件`VirtualFree`していたが、WebView2Loader内部の
'            Release呼び出しがそれより後にずれ込むケースがあり、解放済みメモリの読み取り
'            [use-after-free]を引き起こすことが実機で確認された。参照カウントの実値だけを
'            根拠にすることで、どちらが最後に手放しても確実に・二重に壊れず解放される)
'***************************************************************************************************
Public Sub EnvOpt_DestroyNative(ByVal pThisBase As LongPtr)
    If pThisBase = 0 Then Exit Sub
    EnvOpt_ReleaseInternal pThisBase   ' レイアウト上、pThisBase = blockBase
End Sub

'***************************************************************************************************
'* 機能　　：`EnvOpt_CreateNative`が確保した全リソース(10個のスロット+ブロック本体)を実際に解放します
'---------------------------------------------------------------------------------------------------
'* 注意事項：`EnvOpt_ReleaseInternal`が参照カウント0を検知した時にのみ呼ぶこと
'***************************************************************************************************
Private Sub EnvOpt_FreeBlock(ByVal blockBase As LongPtr)
    Dim vb As LongPtr: vb = blockBase + ENVOPT_VTABLE_BASE_OFFSET
    Dim v6 As LongPtr: v6 = blockBase + ENVOPT_VTABLE_OPTS6_OFFSET
    Dim v2 As LongPtr: v2 = blockBase + ENVOPT_VTABLE_OPTS2_OFFSET
    Dim v3 As LongPtr: v3 = blockBase + ENVOPT_VTABLE_OPTS3_OFFSET
    Dim v5 As LongPtr: v5 = blockBase + ENVOPT_VTABLE_OPTS5_OFFSET
    Dim v7 As LongPtr: v7 = blockBase + ENVOPT_VTABLE_OPTS7_OFFSET
    Dim v8 As LongPtr: v8 = blockBase + ENVOPT_VTABLE_OPTS8_OFFSET

    Dim i As Long
    For i = 3 To 10
        Thunks_ReleaseSlot ReadLongPtr(vb + i * PtrSize)
    Next i
    For i = 3 To 4
        Thunks_ReleaseSlot ReadLongPtr(v6 + i * PtrSize)
        Thunks_ReleaseSlot ReadLongPtr(v2 + i * PtrSize)
        Thunks_ReleaseSlot ReadLongPtr(v3 + i * PtrSize)
        Thunks_ReleaseSlot ReadLongPtr(v5 + i * PtrSize)
        Thunks_ReleaseSlot ReadLongPtr(v8 + i * PtrSize)
    Next i
    For i = 3 To 6
        Thunks_ReleaseSlot ReadLongPtr(v7 + i * PtrSize)
    Next i

    VirtualFree blockBase, 0, MEM_RELEASE
End Sub

'***************************************************************************************************
'* 機能　　：get_Xxx(LPWSTR* value)へ、文字列値を書き出します
'---------------------------------------------------------------------------------------------------
'* 引数　　：pOut  [out]ポインタ(呼び出し元がCoTaskMemFreeする前提)
'            s     書き出す文字列。空文字なら`nullptr`(未設定扱い)を書く
'***************************************************************************************************
Public Sub EnvOpt_WriteStringOut(ByVal pOut As LongPtr, ByVal s As String)
    If pOut = 0 Then Exit Sub
    If LenB(s) = 0 Then
        MemLongPtr(pOut) = 0^
    Else
        MemLongPtr(pOut) = StringToCoTaskMem(s)
    End If
End Sub

'***************************************************************************************************
'* 機能　　：get_Xxx(BOOL* value)へ、真偽値を書き出します
'---------------------------------------------------------------------------------------------------
'* 注意事項：`BOOL`は4byteだが、この基盤の書き込みプリミティブは8byte単位(`MemLongPtr`)しか
'            持たない。8byte書き込みで隣接メモリを破壊しないよう、まず既存の8byteを読み、
'            上位4byteは元の値を保持したまま、下位4byteだけを差し替えて書き戻す
'***************************************************************************************************
Public Sub EnvOpt_WriteBoolOut(ByVal pOut As LongPtr, ByVal v As Boolean)
    If pOut = 0 Then Exit Sub

    Dim existing As LongLong
    existing = CLngLng(ReadLongPtr(pOut))

    Dim merged As LongLong
    merged = (existing And &HFFFFFFFF00000000^) Or CLngLng(IIf(v, 1, 0))

    MemLongPtr(pOut) = merged
End Sub

'***************************************************************************************************
'* 機能　　：get_Xxx(enumへのポインタ、またはビットマスクのLong* value)へ、Long値を書き出します
'---------------------------------------------------------------------------------------------------
'* 注意事項：`EnvOpt_WriteBoolOut`と同じ「上位4byte保持」ロジックをLong値向けに汎用化したもの
'            (`ChannelSearchKind`/`ReleaseChannels`/`ScrollBarStyle`用)
'***************************************************************************************************
Public Sub EnvOpt_WriteLongOut(ByVal pOut As LongPtr, ByVal v As Long)
    If pOut = 0 Then Exit Sub

    Dim existing As LongLong
    existing = CLngLng(ReadLongPtr(pOut))

    Dim merged As LongLong
    merged = (existing And &HFFFFFFFF00000000^) Or (CLngLng(v) And &HFFFFFFFF^)

    MemLongPtr(pOut) = merged
End Sub

'* 機能　　：VBAの文字列をCoTaskMemAllocされたLPWSTRへ複製します(呼び出し元がCoTaskMemFreeする)
Private Function StringToCoTaskMem(ByVal s As String) As LongPtr
    Dim cb As LongPtr
    cb = CLngLng(Len(s) + 1) * 2

    Dim p As LongPtr
    p = CoTaskMemAlloc(cb)
    If p <> 0 Then lstrcpyW p, StrPtr(s)

    StringToCoTaskMem = p
End Function

'***************************************************************************************************
'* 機能　　：EnvOptの`this`ポインタ(7つのCOMインターフェース識別のいずれか)から、ブロック先頭
'            アドレスを逆算します
'---------------------------------------------------------------------------------------------------
'* 詳細説明：レイアウトが固定なので、「(thisセルのオフセット, 対応vtable配列のオフセット)」の
'            全組み合わせ(7通り)を検算するだけで求まる…はずだったが、実機で誤検知が発生した。
'            `ReadLongPtr(This) = cand + vtblOffset(i)`という1本の等式だけでは、
'            `thisOffset(i) - vtblOffset(i)`の値が別のiと偶然一致してしまうと、本来とは違う
'            iで先にマッチしてしまう(実際に`i=1`[Opts6: 8-112=-104]と`i=4`[Opts5: 168-272=-104]が
'            衝突し、`This`=本物のOpts5識別セルなのに`i=1`の式で誤ってマッチしてしまうバグが
'            実機で確認された)。そのため、候補が見つかった時点で「その候補自身のbase識別セルが、
'            自分自身のvtable配列(base)を指しているか」という独立した等式でも裏付けを取り、
'            本物のブロック先頭であることを二重に保証する
'***************************************************************************************************
Private Function EnvOpt_ResolveBlockBase(ByVal This As LongPtr) As LongPtr
    If This = 0 Then Exit Function

    ' 「(thisセルのオフセット, 対応vtable配列のオフセット)」の全組み合わせ(7通り)を検算する。
    ' 正しい組み合わせだけが「候補ブロック先頭 + vtable配列オフセット」= 「thisの中身」になる
    Dim thisOffsets(0 To 6) As Long, vtblOffsets(0 To 6) As Long
    thisOffsets(0) = ENVOPT_THISBASE_OFFSET:  vtblOffsets(0) = ENVOPT_VTABLE_BASE_OFFSET
    thisOffsets(1) = ENVOPT_THISOPTS6_OFFSET: vtblOffsets(1) = ENVOPT_VTABLE_OPTS6_OFFSET
    thisOffsets(2) = ENVOPT_THISOPTS2_OFFSET: vtblOffsets(2) = ENVOPT_VTABLE_OPTS2_OFFSET
    thisOffsets(3) = ENVOPT_THISOPTS3_OFFSET: vtblOffsets(3) = ENVOPT_VTABLE_OPTS3_OFFSET
    thisOffsets(4) = ENVOPT_THISOPTS5_OFFSET: vtblOffsets(4) = ENVOPT_VTABLE_OPTS5_OFFSET
    thisOffsets(5) = ENVOPT_THISOPTS7_OFFSET: vtblOffsets(5) = ENVOPT_VTABLE_OPTS7_OFFSET
    thisOffsets(6) = ENVOPT_THISOPTS8_OFFSET: vtblOffsets(6) = ENVOPT_VTABLE_OPTS8_OFFSET

    Dim i As Long, cand As LongPtr
    For i = 0 To 6
        cand = This - thisOffsets(i)
        If ReadLongPtr(This) = cand + vtblOffsets(i) Then
            ' ★裏付けチェック★ 候補自身のbase識別セル(cand+0)が、候補自身のbase vtable配列
            ' (cand+24)を指しているか。他のiとの偶然の一致(上記詳細説明参照)を弾くための独立検算
            If ReadLongPtr(cand + ENVOPT_THISBASE_OFFSET) = cand + ENVOPT_VTABLE_BASE_OFFSET Then
                EnvOpt_ResolveBlockBase = cand
                Exit Function
            End If
        End If
    Next i
End Function

Private Function EnvOpt_QueryInterface( _
    ByVal This As LongPtr, _
    ByVal riid As LongPtr, _
    ByRef ppvObject As LongPtr) As Long

    If riid = 0 Then
        ppvObject = 0
        EnvOpt_QueryInterface = &H80004003   ' E_POINTER
        Exit Function
    End If

    Dim blockBase As LongPtr
    blockBase = EnvOpt_ResolveBlockBase(This)
    If blockBase = 0 Then
        ppvObject = 0
        EnvOpt_QueryInterface = E_NOINTERFACE
        Exit Function
    End If

    If IsEqualGUIDInPlace(riid, m_iidIUnknown) Or IsEqualGUIDInPlace(riid, m_iidEnvOptBase) Then
        ppvObject = blockBase + ENVOPT_THISBASE_OFFSET
        EnvOpt_AddRefInternal blockBase
        EnvOpt_QueryInterface = S_OK
        Exit Function
    End If

    If IsEqualGUIDInPlace(riid, m_iidEnvOptOpts6) Then
        ppvObject = blockBase + ENVOPT_THISOPTS6_OFFSET
        EnvOpt_AddRefInternal blockBase
        EnvOpt_QueryInterface = S_OK
        Exit Function
    End If

    If IsEqualGUIDInPlace(riid, m_iidEnvOptOpts2) Then
        ppvObject = blockBase + ENVOPT_THISOPTS2_OFFSET
        EnvOpt_AddRefInternal blockBase
        EnvOpt_QueryInterface = S_OK
        Exit Function
    End If

    If IsEqualGUIDInPlace(riid, m_iidEnvOptOpts3) Then
        ppvObject = blockBase + ENVOPT_THISOPTS3_OFFSET
        EnvOpt_AddRefInternal blockBase
        EnvOpt_QueryInterface = S_OK
        Exit Function
    End If

    If IsEqualGUIDInPlace(riid, m_iidEnvOptOpts5) Then
        ppvObject = blockBase + ENVOPT_THISOPTS5_OFFSET
        EnvOpt_AddRefInternal blockBase
        EnvOpt_QueryInterface = S_OK
        Exit Function
    End If

    If IsEqualGUIDInPlace(riid, m_iidEnvOptOpts7) Then
        ppvObject = blockBase + ENVOPT_THISOPTS7_OFFSET
        EnvOpt_AddRefInternal blockBase
        EnvOpt_QueryInterface = S_OK
        Exit Function
    End If

    If IsEqualGUIDInPlace(riid, m_iidEnvOptOpts8) Then
        ppvObject = blockBase + ENVOPT_THISOPTS8_OFFSET
        EnvOpt_AddRefInternal blockBase
        EnvOpt_QueryInterface = S_OK
        Exit Function
    End If

    ppvObject = 0
    EnvOpt_QueryInterface = E_NOINTERFACE
End Function

Private Function EnvOpt_AddRef(ByVal This As LongPtr) As Long
    EnvOpt_AddRef = EnvOpt_AddRefInternal(EnvOpt_ResolveBlockBase(This))
End Function

'* 機能　　：参照カウントを減らし、実際に0になった時だけ`EnvOpt_FreeBlock`で実メモリ解放する
Private Function EnvOpt_Release(ByVal This As LongPtr) As Long
    EnvOpt_Release = EnvOpt_ReleaseInternal(EnvOpt_ResolveBlockBase(This))
End Function

'* 機能　　：参照カウントを1増やす(`IUnknown::AddRef`はULONG[32bit]契約のため、内部でも
'            `Long`で完結させる。8バイト単位でしか読み書きできない`ReadLongPtr`/`MemLongPtr`
'            との境界だけ、読み取った直後に一度だけ`Long`へ narrow する)
Private Function EnvOpt_AddRefInternal(ByVal blockBase As LongPtr) As Long
    If blockBase = 0 Then Exit Function

    Dim N As LongLong
    N = ReadLongPtr(blockBase + ENVOPT_REFCOUNT_OFFSET) + 1
    MemLongPtr(blockBase + ENVOPT_REFCOUNT_OFFSET) = N

    EnvOpt_AddRefInternal = CLng(N)
End Function

'* 機能　　：参照カウントを1減らす。0になった場合のみ、実メモリ(スロット+ブロック本体)を解放する
'---------------------------------------------------------------------------------------------------
'* 注意事項：`EnvOpt_AddRef`(WebView2Loader経由)と`EnvOpt_DestroyNative`(VBA所有者側)の
'            両方から、同じ1つのカウンタに対して呼ばれる。どちら経由で最後の1つを手放しても、
'            ここで初めて`EnvOpt_FreeBlock`が呼ばれるため、解放タイミングの推測が不要になる
'***************************************************************************************************
Private Function EnvOpt_ReleaseInternal(ByVal blockBase As LongPtr) As Long
    If blockBase = 0 Then Exit Function

    Dim N As LongLong
    N = ReadLongPtr(blockBase + ENVOPT_REFCOUNT_OFFSET) - 1
    If N < 0 Then N = 0
    MemLongPtr(blockBase + ENVOPT_REFCOUNT_OFFSET) = N

    If N = 0 Then EnvOpt_FreeBlock blockBase

    EnvOpt_ReleaseInternal = CLng(N)
End Function



'***************************************************************************************************
'                              ■■■ dcf(汎用vtable呼び出し) ■■■
'***************************************************************************************************
'* 機能　　：DispCallFunc経由で、任意のvtableスロットのCOMメソッドを呼びます
'---------------------------------------------------------------------------------------------------
'* 引数　　：pInterface  COMインターフェースポインタ(this)
'            vtblIndex   vtableのスロット番号(IUnknown 0=QI/1=AddRef/2=Release、以降は宣言順)
'            funcName    デバッグ用(空文字なら出力しない)
'            args        メソッドに渡す可変長引数
'* 返り値  ：呼び出し結果(HRESULTやAddRef/Releaseの戻り値をそのまま返す)
'***************************************************************************************************
Public Function dcf( _
    ByVal pInterface As LongPtr, _
    ByVal vtblIndex As Long, _
    ByVal funcName As String, _
    ParamArray args() As Variant) As Long

    If pInterface = 0 Then
        Debug.Print "dcf: null interface - " & funcName
        dcf = &H80004003   ' E_POINTER
        Exit Function
    End If

    Dim argc As Long
    argc = UBound(args) - LBound(args) + 1
    If argc < 0 Then argc = 0

    Dim res As Variant
    Dim hr As Long

    If argc = 0 Then
        hr = DispCallFunc(pInterface, vtblIndex * PtrSize, _
                          CC_STDCALL, vbLong, _
                          0, ByVal 0&, ByVal 0&, res)
    Else
        Dim vt() As Integer
        Dim vp() As LongPtr
        Dim vals() As Variant
        ReDim vt(0 To argc - 1)
        ReDim vp(0 To argc - 1)
        ReDim vals(0 To argc - 1)

        Dim i As Long
        For i = 0 To argc - 1
            vals(i) = args(LBound(args) + i)
            Select Case VarType(vals(i))
                Case vbLong:     vt(i) = vbLong
                Case vbLongLong: vt(i) = vbLongLong
                Case vbDouble:   vt(i) = vbDouble
                Case Else:       vt(i) = vbLongLong
            End Select
            vp(i) = VarPtr(vals(i))
        Next i

        hr = DispCallFunc(pInterface, vtblIndex * PtrSize, _
                          CC_STDCALL, vbLong, _
                          argc, vt(0), vp(0), res)
    End If

    If hr <> 0 Then
        If LenB(funcName) > 0 Then _
            Debug.Print "dcf CALL failed: " & funcName & " hr=&H" & Hex(hr)
        dcf = hr
    Else
        dcf = CLng(res)
    End If
End Function

'***************************************************************************************************
'* 機能　　：`POINT`等、8バイトぴったりの構造体を`dcf`へ「値渡し」するための変換ヘルパー
'---------------------------------------------------------------------------------------------------
'* 注意事項：x64呼び出し規約上、8バイト以下の構造体はポインタ経由ではなく、生のビット列がその
'            まま1個の64bit整数としてレジスタに乗る(`SetDefaultBackgroundColor`が4バイト構造体を
'            `Long`へパックして渡しているのと同じ理由)。`VarPtr(構造体)`をそのまま`dcf`へ渡すと
'            「アドレス値」が構造体の値と誤認されてしまうため、必ず本関数経由で変換すること
'***************************************************************************************************
Public Function PackStruct8(ByVal addr As LongPtr) As LongLong
    PackStruct8 = ReadLongPtr(addr)
End Function

Public Function ComRelease(ByVal pInterface As LongPtr) As Long
    If pInterface <> 0 Then ComRelease = dcf(pInterface, 2, "Release")
End Function

Public Function ComAddRef(ByVal pInterface As LongPtr) As Long
    If pInterface <> 0 Then ComAddRef = dcf(pInterface, 1, "AddRef")
End Function



'***************************************************************************************************
'                        ■■■ VBAで扱える型変換プロパティヘルパー ■■■
'***************************************************************************************************
'---------------------------------------------------------------------------------------------------
' [ SECTION ] VtableIndexを指定した簡易呼び出し。 入力なし・出力1つの時のみ有効
'---------------------------------------------------------------------------------------------------
'***************************************************************************************************
'* 機能　　：`HRESULT get_Xxx([out,retval] LPWSTR *value)`形のCOMメソッドを呼び、Stringで返します
'***************************************************************************************************
Public Function GetStringProperty( _
    ByVal pInterface As LongPtr, _
    ByVal vtblIndex As Long, _
    Optional ByVal funcName As String = "") As String

    If pInterface = 0 Then Exit Function

    Dim pStr As LongPtr
    Dim hr As Long
    hr = dcf(pInterface, vtblIndex, funcName, VarPtr(pStr))
    If hr = 0 And pStr <> 0 Then
        GetStringProperty = PtrToString(pStr)
        CoTaskMemFree pStr
    End If
End Function

'***************************************************************************************************
'* 機能　　：`HRESULT get_Xxx([out,retval] BOOL *value)`形のCOMメソッドを呼び、Booleanで返します
'***************************************************************************************************
Public Function GetBoolProperty( _
    ByVal pInterface As LongPtr, _
    ByVal vtblIndex As Long, _
    Optional ByVal funcName As String = "") As Boolean

    If pInterface = 0 Then Exit Function

    Dim v As Long
    dcf pInterface, vtblIndex, funcName, VarPtr(v)
    GetBoolProperty = (v <> 0)
End Function

'***************************************************************************************************
'* 機能　　：`HRESULT get_Xxx([out,retval] LONG/INT32/enum *value)`形のCOMメソッドを呼び、Longで返します
'***************************************************************************************************
Public Function GetLongProperty( _
    ByVal pInterface As LongPtr, _
    ByVal vtblIndex As Long, _
    Optional ByVal funcName As String = "") As Long

    If pInterface = 0 Then Exit Function

    Dim v As Long
    dcf pInterface, vtblIndex, funcName, VarPtr(v)
    GetLongProperty = v
End Function

'***************************************************************************************************
'* 機能　　：`HRESULT get_Xxx([out,retval] UINT64/INT64 *value)`形のCOMメソッドを呼び、LongLongで返します
'---------------------------------------------------------------------------------------------------
'* 注意事項：受け皿が8バイト必要な型(例: `ICoreWebView2SharedBuffer::get_Size`)は、`GetLongProperty`
'            (4バイト)で受けるとはみ出した分がスタックを上書きするため、必ずこちらを使うこと
'***************************************************************************************************
Public Function GetLongLongProperty( _
    ByVal pInterface As LongPtr, _
    ByVal vtblIndex As Long, _
    Optional ByVal funcName As String = "") As LongLong

    If pInterface = 0 Then Exit Function

    Dim v As LongLong
    dcf pInterface, vtblIndex, funcName, VarPtr(v)
    GetLongLongProperty = v
End Function

'***************************************************************************************************
'* 機能　　：`HRESULT get_Xxx([out,retval] BYTE**/HANDLE/void* *value)`形のCOMメソッドを呼び、LongPtrで返します
'---------------------------------------------------------------------------------------------------
'* 注意事項：ポインター/ハンドル(例: `ICoreWebView2SharedBuffer::get_Buffer`/`get_FileMappingHandle`)用。
'            COMインターフェースを返すget_Xxxにも使えるが、その場合は参照が1つ増えているため、
'            使い終わったら呼び出し側で`ComRelease`すること
'***************************************************************************************************
Public Function GetPtrProperty( _
    ByVal pInterface As LongPtr, _
    ByVal vtblIndex As Long, _
    Optional ByVal funcName As String = "") As LongPtr

    If pInterface = 0 Then Exit Function

    Dim p As LongPtr
    dcf pInterface, vtblIndex, funcName, VarPtr(p)
    GetPtrProperty = p
End Function

'---------------------------------------------------------------------------------------------------
' [ SECTION ] 文字列ポインターをVBAのStringへ
'---------------------------------------------------------------------------------------------------
'***************************************************************************************************
'* 機能　　：LPWSTR(UTF-16終端文字列ポインタ)をVBAのStringに変換します
'---------------------------------------------------------------------------------------------------
'* 注意事項：入力ポインタはCoTaskMemAllocで確保されている前提。呼び出し側が
'            変換後に`CoTaskMemFree`で解放する責任を持つ(`GetStringProperty`は一括で行う)
'***************************************************************************************************
Public Function PtrToString(ByVal p As LongPtr) As String
    If p <> 0 Then SysReAllocString VarPtr(PtrToString), p
End Function



'***************************************************************************************************
'                  ■■■ Thunks_Init / AcquireSlot / ReleaseSlot / Shutdown ■■■
'***************************************************************************************************
'* 機能　　：サンク領域をVirtualAllocで確保し、全スロットへスタブをコピーし、
'            フリーリストを初期化します(初回のみ実行)
'***************************************************************************************************
Public Function Thunks_Init() As Boolean

    If m_pRegionBase <> 0 Then
        Thunks_Init = True
        Exit Function
    End If

    ' 前回リセット等で取り残された領域があれば、生存フラグを倒して退役させる(解放はしない)
    Sentinel_RecoverIfNeeded

    ' EntryPointスタブのソースを実体化
    EntryPoint

    Dim pStubSrc As LongPtr
    pStubSrc = VBA.Int(AddressOf EntryPoint)
    If pStubSrc = 0 Then Exit Function

    m_pHandler_QI = GetAddr(AddressOf Handler_QueryInterface)
    If m_pHandler_QI = 0 Then
        Exit Function
    End If

    m_pEnvOptQI = GetAddr(AddressOf EnvOpt_QueryInterface)
    m_pEnvOptAddRef = GetAddr(AddressOf EnvOpt_AddRef)
    m_pEnvOptRelease = GetAddr(AddressOf EnvOpt_Release)
    If m_pEnvOptQI = 0 Or m_pEnvOptAddRef = 0 Or m_pEnvOptRelease = 0 Then
        Exit Function
    End If

    m_pRegionBase = VirtualAlloc(0, REGION_SIZE, MEM_COMMIT Or MEM_RESERVE, PAGE_EXECUTE_READWRITE)
    If m_pRegionBase = 0 Then Exit Function

    Sentinel_StorePrevRegion m_pRegionBase

    Dim k As Long
    For k = 0 To HEADER_SIZE - 1 Step 8
        MemLongPtr(m_pRegionBase + k) = 0^
    Next k

    ' --- 領域ヘッダー：ブレーク判定の準備 → 門番ルーチン → IUnknown門番スタブ → ダミーIUnknown ---
    SetupBreakDetector m_pRegionBase
    Dim pEbMode As LongPtr
    pEbMode = ResolveEbModeFromStub()
    If pEbMode <> 0 Then
        WriteGuardRoutineEbMode m_pRegionBase, pEbMode
    Else
        Debug.Print "WebView2Thunks.Thunks_Init: EbMode相当が使えないため、VBEタイトルによるブレーク判定で動作します"
        WriteGuardRoutine m_pRegionBase
    End If
    WriteIUnknownGuardStub m_pRegionBase + HDR_HANDLER_QI_OFFSET, m_pRegionBase, m_pHandler_QI, True
    WriteHandlerAddRef m_pRegionBase
    WriteHandlerRelease m_pRegionBase
    WriteIUnknownGuardStub m_pRegionBase + HDR_ENVOPT_QI_OFFSET, m_pRegionBase, m_pEnvOptQI, True
    WriteIUnknownGuardStub m_pRegionBase + HDR_ENVOPT_ADDREF_OFFSET, m_pRegionBase, m_pEnvOptAddRef, False
    WriteIUnknownGuardStub m_pRegionBase + HDR_ENVOPT_RELEASE_OFFSET, m_pRegionBase, m_pEnvOptRelease, False
    WriteStateLossObject m_pRegionBase

    MemLongPtr(m_pRegionBase + HDR_ALIVE_FLAG_OFFSET) = 1^  ' 生存フラグを立てる

    Dim i As Long, pSlot As LongPtr, pVTableObj As LongPtr, pFunctions As LongPtr
    For i = 0 To SLOT_COUNT - 1
        pSlot = SlotAddrAt(i)

        For k = 0 To 95 Step 8
            MemLongPtr(pSlot + k) = ReadLongPtr(pStubSrc + k)
        Next k

        pVTableObj = pSlot + VTABLE_OBJ_OFFSET
        pFunctions = pVTableObj + PtrSize

        ' QueryInterfaceは門番スタブ経由でHandler_QueryInterfaceへ。AddRef/Releaseは機械語で完結
        MemLongPtr(pVTableObj) = pFunctions
        MemLongPtr(pFunctions + 0 * PtrSize) = m_pRegionBase + HDR_HANDLER_QI_OFFSET
        MemLongPtr(pFunctions + 1 * PtrSize) = m_pRegionBase + HDR_HANDLER_ADDREF_OFFSET
        MemLongPtr(pFunctions + 2 * PtrSize) = m_pRegionBase + HDR_HANDLER_RELEASE_OFFSET
        MemLongPtr(pFunctions + 3 * PtrSize) = pSlot
    Next i

    ReDim m_freeNext(0 To SLOT_COUNT - 1)
    For i = 0 To SLOT_COUNT - 2
        m_freeNext(i) = i + 1
    Next i
    m_freeNext(SLOT_COUNT - 1) = -1
    m_freeHead = 0
    m_inUse = 0

    For i = 0 To SLOT_COUNT - 1
        Set m_handlers(i) = Nothing
    Next i

    InitIIDTable
    RegisterThunkUnwindInfo m_pRegionBase

    ' 状態消失の検知を開始(全ての準備が終わってから最後に行う)
    ArmStateLossGuard

    Thunks_Init = True
End Function

'* 機能　　：フリーリストから空きスロットを1個取得し、サンクを書き込みます
Public Function Thunks_AcquireSlot( _
    ByVal handler As WebView2CallbackHandler, _
    ByVal pSelfObj As LongPtr, _
    ByVal pTargetFunc As LongPtr) As LongPtr

    If m_pRegionBase = 0 Then Exit Function
    If m_freeHead < 0 Then Exit Function
    If handler Is Nothing Then Exit Function

    Dim idx As Long
    idx = m_freeHead
    m_freeHead = m_freeNext(idx)
    m_freeNext(idx) = -1

    Dim pSlot As LongPtr
    pSlot = SlotAddrAt(idx)

    WriteThunkMachineCode pSlot + THUNK_OFFSET, pSelfObj, pTargetFunc, m_pRegionBase + HDR_GUARD_OFFSET
    MemLongPtr(pSlot + LATE_BIND_OFFSET) = pSlot + THUNK_OFFSET

    MemLongPtr(pSlot + VTABLE_OBJ_OFFSET + REFCOUNT_FROM_THIS) = 0^   ' 参照カウントは0から始める

    Set m_handlers(idx) = handler

    m_inUse = m_inUse + 1
    Thunks_AcquireSlot = pSlot
End Function

'***************************************************************************************************
'* 機能　　：【診断用】門番の生存フラグを手動で上げ下げします
'---------------------------------------------------------------------------------------------------
'* 引数　　：alive  False:以降のコールバックを全てVBAに届けず門番で返す / True:通常に戻す
'* 注意事項：ブレーク中クラッシュの切り分け専用。Falseの間に届いた応答・イベントは破棄される。
'            Falseの間にWebView2を新規に起動/操作しないこと(参照カウントの整合が崩れ得る)
'***************************************************************************************************
Public Sub Thunks_DebugSetAlive(ByVal alive As Boolean)
    If m_pRegionBase = 0 Then Exit Sub
    If alive Then
        MemLongPtr(m_pRegionBase + HDR_ALIVE_FLAG_OFFSET) = 1^
    Else
        MemLongPtr(m_pRegionBase + HDR_ALIVE_FLAG_OFFSET) = 0^
    End If
    Debug.Print "WebView2Thunks.Thunks_DebugSetAlive: alive=" & alive
End Sub

'***************************************************************************************************
'* 機能　　：【診断用】AddressOfスタブ(EntryPoint)の機械語をイミディエイトへ16進ダンプします(読み取りのみ)
'---------------------------------------------------------------------------------------------------
'* 詳細説明：VBAのAddressOfスタブは、内部で「EbMode」相当(ブレーク中なら中継先を呼ばない判定)を
'            参照している(x64ではEntryPoint+37付近、とされる)。その参照先を特定するための材料を出す。
'            +37/+55付近の8バイト値と、その値が指すメモリの属性(VirtualQuery)も併せて出力する
'***************************************************************************************************
Public Sub Thunks_DebugDumpStub()
    EntryPoint
    Dim pStub As LongPtr
    pStub = VBA.Int(AddressOf EntryPoint)

    Debug.Print "EntryPoint stub @ &H" & Hex$(pStub)

    ' 96バイトをバイト配列へ写してから、16バイトずつ出力する
    Dim Bytes(0 To 95) As Byte, k As Long
    For k = 0 To 95 Step 8
        MemLongPtr(VarPtr(Bytes(k))) = ReadLongPtr(pStub + k)
    Next k

    Dim row As Long, col As Long, dumpLine As String
    For row = 0 To 95 Step 16
        dumpLine = Right$("0" & Hex$(row), 2) & ":"
        For col = 0 To 15
            dumpLine = dumpLine & " " & Right$("0" & Hex$(Bytes(row + col)), 2)
        Next col
        Debug.Print dumpLine
    Next row

    Dim offs As Variant, o As Variant, v As LongPtr
    offs = Array(35, 36, 37, 38, 39, 53, 54, 55)
    For Each o In offs
        v = ReadLongPtr(pStub + o)
        Debug.Print "qword@+" & o & " = &H" & Hex$(v) & "  " & DescribeAddress(v)
    Next o
End Sub

'* 機能　　：【診断用】アドレスが指すメモリの属性を文字列で返します(不正なアドレスでも安全)
Private Function DescribeAddress(ByVal addr As LongPtr) As String
    Dim mbi As MEMORY_BASIC_INFORMATION
    If VirtualQuery(addr, mbi, LenB(mbi)) = 0 Then DescribeAddress = "(query failed)": Exit Function
    DescribeAddress = "state=&H" & Hex$(mbi.state) & " protect=&H" & Hex$(mbi.Protect) & _
                      " type=&H" & Hex$(mbi.Type_) & " allocBase=&H" & Hex$(mbi.AllocationBase)
End Function

'***************************************************************************************************
'* 機能　　：【診断用】門番を「記録付き」に差し替え、以降に門番へ届いた呼び出しを記録します
'---------------------------------------------------------------------------------------------------
'* 引数　　：closeGate  True(既定):門番も閉じる(リセットしても落とさずに記録するため) / False:通常どおり通す
'* 詳細説明：記録するのは「どこから呼ばれたか(門番の戻り先)」と「その瞬間のEbMode」のみ。機械語だけで
'            専用メモリへ書くので、リセットでVBAの状態が消えても残る。結果は`Thunks_DebugDumpTrace`で読む
'* 注意事項：調査専用。戻すにはExcelを再起動すること。記録用メモリ(12KB)は解放しない。
'            ハンドラのAddRef/Releaseは門番を通らない(機械語で完結する)ため、記録されない
'***************************************************************************************************
Public Sub Thunks_DebugStartTrace(Optional ByVal closeGate As Boolean = True)
    Const FromProcedureName As String = "WebView2Thunks.Thunks_DebugStartTrace"
    If m_pRegionBase = 0 Then Debug.Print FromProcedureName & ": 領域が未初期化です": Exit Sub

    Dim pEbMode As LongPtr, pTrace As LongPtr
    pEbMode = ResolveEbModeFromStub()
    If pEbMode = 0 Then Exit Sub
    pTrace = VirtualAlloc(0, TRACE_BLOCK_SIZE, MEM_COMMIT Or MEM_RESERVE, PAGE_READWRITE)
    If pTrace = 0 Then Debug.Print FromProcedureName & ": 記録用メモリを確保できません": Exit Sub

    ' リセット後は`m_handlers`が消えるので、今の時点の種類(HandlerKind)をスロットごとに控えておく
    Dim kinds(0 To SLOT_COUNT - 1) As Byte, k As Long
    For k = 0 To SLOT_COUNT - 1
        If Not (m_handlers(k) Is Nothing) Then kinds(k) = CByte(m_handlers(k).kind)
    Next k
    WriteCodeBlock pTrace + TRACE_KINDS_OFFSET, kinds, SLOT_COUNT

    MemLongPtr(m_pRegionBase + HDR_TRACE_PTR_OFFSET) = pTrace
    WriteGuardRoutineTrace m_pRegionBase, pEbMode, pTrace
    Debug.Print FromProcedureName & ": 記録を開始しました"
    If closeGate Then Thunks_DebugSetAlive False
End Sub

'***************************************************************************************************
'* 機能　　：【診断用】`Thunks_DebugStartTrace`の記録を、古い順にイミディエイトへ出力します
'---------------------------------------------------------------------------------------------------
'* 詳細説明：リセット後は、環境変数(センチネル)に残る領域アドレスから記録を読む。
'            次に`Thunks_Init`が走る(=WebView2を起動し直す)と読めなくなるので、その前に実行すること
'***************************************************************************************************
Public Sub Thunks_DebugDumpTrace()
    Const MAX_LINES As Long = 120

    Dim regionBase As LongPtr
    regionBase = m_pRegionBase
    If regionBase = 0 Then regionBase = Sentinel_LoadPrevRegion()

    Dim mbi As MEMORY_BASIC_INFORMATION, pTrace As LongPtr
    If regionBase <> 0 Then
        If VirtualQuery(regionBase, mbi, LenB(mbi)) <> 0 Then
            If mbi.state = MEM_COMMIT And mbi.AllocationBase = regionBase Then
                pTrace = ReadLongPtr(regionBase + HDR_TRACE_PTR_OFFSET)
            End If
        End If
    End If
    If pTrace = 0 Then Debug.Print "WebView2Thunks.Thunks_DebugDumpTrace: 記録がありません": Exit Sub

    ' 新しい方から最大512件を対象に、同じ内容の連続は1行にまとめる
    Dim total As LongLong, N As LongLong, firstN As LongLong
    total = ReadLongPtr(pTrace)
    If total > TRACE_ENTRY_COUNT Then firstN = total - TRACE_ENTRY_COUNT
    Debug.Print "WebView2Thunks.Thunks_DebugDumpTrace: 全" & total & "件(" & (firstN + 1) & "件目から)"

    Dim lines As Collection: Set lines = New Collection
    Dim pEntry As LongPtr, Label As String, prevLabel As String, repeatCount As Long
    For N = firstN To total - 1
        pEntry = pTrace + TRACE_ENTRIES_OFFSET + (N Mod TRACE_ENTRY_COUNT) * 16
        Label = "EbMode=" & ReadLongPtr(pEntry + 8) & "  " & _
                DescribeGuardCaller(regionBase, pTrace, ReadLongPtr(pEntry))
        If Label = prevLabel Then
            repeatCount = repeatCount + 1
        Else
            If repeatCount > 0 Then lines.Add prevLabel & "  x" & repeatCount
            prevLabel = Label
            repeatCount = 1
        End If
    Next N
    If repeatCount > 0 Then lines.Add prevLabel & "  x" & repeatCount

    Dim k As Long, startLine As Long
    startLine = 1
    If lines.Count > MAX_LINES Then startLine = lines.Count - MAX_LINES + 1
    For k = startLine To lines.Count
        Debug.Print lines(k)
    Next k
End Sub

'* 機能　　：【診断用】門番の戻り先アドレスから、どのコールバックだったかを文字列で返します
Private Function DescribeGuardCaller( _
    ByVal regionBase As LongPtr, ByVal pTrace As LongPtr, ByVal retAddr As LongPtr) As String

    Dim ofs As LongLong
    ofs = retAddr - regionBase
    If ofs < 0 Or ofs >= REGION_SIZE Then DescribeGuardCaller = "(領域外)": Exit Function

    If ofs >= HEADER_SIZE Then
        Dim idx As Long, kinds As LongLong
        idx = CLng((ofs - HEADER_SIZE) \ SLOT_SIZE)
        kinds = ReadLongPtr(pTrace + TRACE_KINDS_OFFSET + (idx \ 8) * 8)
        Dim b(0 To 7) As Byte
        MemLongPtr(VarPtr(b(0))) = kinds
        DescribeGuardCaller = "Invoke slot=" & idx & " kind=" & b(idx Mod 8) & "(記録開始時点)"
        Exit Function
    End If

    Select Case ofs
        Case Is >= HDR_ENVOPT_RELEASE_OFFSET:  DescribeGuardCaller = "EnvOpt.Release"
        Case Is >= HDR_ENVOPT_ADDREF_OFFSET:   DescribeGuardCaller = "EnvOpt.AddRef"
        Case Is >= HDR_ENVOPT_QI_OFFSET:       DescribeGuardCaller = "EnvOpt.QueryInterface"
        Case Else:                             DescribeGuardCaller = "Handler.QueryInterface"
    End Select
End Function

'***************************************************************************************************
'* 機能　　：【診断用】記録付きの門番ルーチン(有効長122バイト)を書き込みます
'---------------------------------------------------------------------------------------------------
'* 詳細説明：判定は`WriteGuardRoutineEbMode`と同じ。その前に、門番の戻り先とEbModeを
'            pTraceの環状バッファ(先頭8バイト=通算件数)へ書く。スタックの前提も同じ
'***************************************************************************************************
Private Sub WriteGuardRoutineTrace( _
    ByVal regionBase As LongPtr, ByVal pEbMode As LongPtr, ByVal pTrace As LongPtr)

    Dim b(0 To HDR_GUARD_SIZE - 1) As Byte, i As Long
    FillBytes b, &HCC

    EmitHex b, i, "51"                       ' [00] push rcx
    EmitHex b, i, "52"                       ' [01] push rdx
    EmitHex b, i, "41 50"                    ' [02] push r8
    EmitHex b, i, "41 51"                    ' [04] push r9
    EmitHex b, i, "41 52"                    ' [06] push r10
    EmitHex b, i, "41 53"                    ' [08] push r11
    EmitHex b, i, "48 83 EC 20"              ' [10] sub rsp, 0x20
    EmitHex b, i, "48 B8": EmitPtr b, i, pEbMode     ' [14] mov rax, imm64 (EbMode相当)
    EmitHex b, i, "FF D0"                    ' [24] call rax
    EmitHex b, i, "48 83 C4 20"              ' [26] add rsp, 0x20
    EmitHex b, i, "49 BA": EmitPtr b, i, pTrace      ' [30] mov r10, imm64 (記録用メモリ)
    EmitHex b, i, "4D 8B 1A"                 ' [40] mov r11, [r10] (通算件数)
    EmitHex b, i, "4C 89 DA"                 ' [43] mov rdx, r11
    EmitHex b, i, "81 E2 FF 01 00 00"        ' [46] and edx, 511 (TRACE_ENTRY_COUNT - 1)
    EmitHex b, i, "C1 E2 04"                 ' [52] shl edx, 4 (1件16バイト)
    EmitHex b, i, "4C 8B 44 24 30"           ' [55] mov r8, [rsp+0x30] (門番の戻り先)
    EmitHex b, i, "4D 89 84 12 00 04 00 00"  ' [60] mov [r10+rdx+0x400], r8 (TRACE_ENTRIES_OFFSET)
    EmitHex b, i, "49 89 84 12 08 04 00 00"  ' [68] mov [r10+rdx+0x408], rax
    EmitHex b, i, "49 FF C3"                 ' [76] inc r11
    EmitHex b, i, "4D 89 1A"                 ' [79] mov [r10], r11
    EmitHex b, i, "41 5B"                    ' [82] pop r11
    EmitHex b, i, "41 5A"                    ' [84] pop r10
    EmitHex b, i, "41 59"                    ' [86] pop r9
    EmitHex b, i, "41 58"                    ' [88] pop r8
    EmitHex b, i, "5A"                       ' [90] pop rdx
    EmitHex b, i, "59"                       ' [91] pop rcx
    EmitHex b, i, "48 83 F8 02"              ' [92] cmp rax, 2
    EmitHex b, i, "74 15"                    ' [96] je DEAD(+21 → [119])
    EmitHex b, i, "48 B8": EmitPtr b, i, regionBase  ' [98] mov rax, imm64 (領域先頭=生存フラグ)
    EmitHex b, i, "80 38 01"                 ' [108] cmp byte ptr [rax], 1
    EmitHex b, i, "75 06"                    ' [111] jne DEAD(+6 → [119])
    EmitHex b, i, "B8 01 00 00 00"           ' [113] mov eax, 1
    EmitHex b, i, "C3"                       ' [118] ret
    EmitHex b, i, "31 C0"                    ' [119] DEAD: xor eax, eax
    EmitHex b, i, "C3"                       ' [121] ret

    WriteCodeBlock regionBase + HDR_GUARD_OFFSET, b, HDR_GUARD_SIZE
End Sub

'* 機能　　：スロットをフリーリストに返却します
Public Sub Thunks_ReleaseSlot(ByVal pSlot As LongPtr)
    If m_pRegionBase = 0 Then Exit Sub
    If pSlot = 0 Then Exit Sub

    Dim idx As Long
    idx = SlotIndexFromAddr(pSlot)
    If idx < 0 Then Exit Sub
    If m_freeNext(idx) <> -1 Then Exit Sub  ' 既に空き = 二重解放

    Set m_handlers(idx) = Nothing
    m_freeNext(idx) = m_freeHead
    m_freeHead = idx
    m_inUse = m_inUse - 1
End Sub

'* 機能　　：全スロットを解放します(全てのWebView2利用が終わった後、明示的に呼ぶこと)
'* 注意事項：スロットプールはこのモジュール内で全インスタンス共通(グローバル)なので、
'            他の`CDPCoreViaWebView2`インスタンスがまだ使用中の可能性がある間は呼ばないこと
Public Sub Thunks_Shutdown()
    If m_pRegionBase = 0 Then Exit Sub

    MemLongPtr(m_pRegionBase + HDR_ALIVE_FLAG_OFFSET) = 0^

    ' ★VirtualFreeより前に★ ダミーIUnknownへの参照を、Releaseを呼ばずに外す
    '  (外さないと、解放済みの領域にあるReleaseを後でVBAが呼びに行ってしまう)
    DisarmStateLossGuard

    Dim i As Long
    For i = 0 To SLOT_COUNT - 1
        If Not (m_handlers(i) Is Nothing) Then
            m_handlers(i).ClearOwner
            Set m_handlers(i) = Nothing
        End If
    Next i

    ' ★VirtualFreeより前に★ 巻き戻し情報の登録を外す
    RtlDeleteFunctionTable m_pRegionBase + UNWIND_TABLE_OFFSET

    Dim shutFreeResult As Long
    shutFreeResult = VirtualFree(m_pRegionBase, 0, MEM_RELEASE)
    Debug.Print "WebView2Thunks.Thunks_Shutdown: VirtualFree(" & m_pRegionBase & ") returned " & shutFreeResult

    m_pRegionBase = 0
    m_freeHead = -1
    m_inUse = 0
    Erase m_freeNext

    Sentinel_ClearPrevRegion
End Sub

Private Function SlotAddrAt(ByVal idx As Long) As LongPtr
    SlotAddrAt = m_pRegionBase + HEADER_SIZE + CLngLng(idx) * SLOT_SIZE
End Function

Private Function SlotIndexFromAddr(ByVal pSlot As LongPtr) As Long
    SlotIndexFromAddr = -1
    If m_pRegionBase = 0 Then Exit Function

    Dim Offset As LongPtr
    Offset = pSlot - (m_pRegionBase + HEADER_SIZE)
    If Offset < 0 Then Exit Function
    If (Offset Mod SLOT_SIZE) <> 0 Then Exit Function

    Dim idx As Long
    idx = CLng(Offset \ SLOT_SIZE)
    If idx < 0 Or idx >= SLOT_COUNT Then Exit Function

    SlotIndexFromAddr = idx
End Function

Private Function SlotIndexFromVTableObjAddr(ByVal pVTableObj As LongPtr) As Long
    SlotIndexFromVTableObjAddr = -1
    If m_pRegionBase = 0 Then Exit Function

    Dim Offset As LongPtr
    Offset = pVTableObj - (m_pRegionBase + HEADER_SIZE + VTABLE_OBJ_OFFSET)
    If Offset < 0 Then Exit Function
    If (Offset Mod SLOT_SIZE) <> 0 Then Exit Function

    Dim idx As Long
    idx = CLng(Offset \ SLOT_SIZE)
    If idx < 0 Or idx >= SLOT_COUNT Then Exit Function

    SlotIndexFromVTableObjAddr = idx
End Function



'***************************************************************************************************
'                              ■■■ サンクの機械語生成 ■■■
'***************************************************************************************************
'* 機能　　：サンクの機械語(有効長75バイト)を指定アドレスに書き込みます
'---------------------------------------------------------------------------------------------------
'* 詳細説明：先頭19バイトで門番ルーチン(`WriteGuardRoutine`)を呼び、通行不可(生存フラグが倒れて
'            いる/ブレーク中)なら、VBAを呼ばずに即0(S_OK)を返す。
'            以降56バイトで「引数を1個右にシフトしてpSelfObjを注入しpTargetFuncを呼ぶ」処理を行う
'            (門番ルーチンはrcx/rdx/r8/r9を保存して戻るため、サンク本体はそのまま引数を扱える)
'***************************************************************************************************
Private Sub WriteThunkMachineCode( _
    ByVal addr As LongPtr, _
    ByVal pSelfObj As LongPtr, _
    ByVal pTargetFunc As LongPtr, _
    ByVal pGuard As LongPtr)

    Dim b(0 To THUNK_BUF_SIZE - 1) As Byte, i As Long
    i = 0

    ' --- 門番チェック(19 bytes) ---
    b(i) = &H48: b(i + 1) = &HB8: i = i + 2               ' mov rax, imm64 (pGuard)
    MemLongPtr(VarPtr(b(i))) = pGuard: i = i + 8
    b(i) = &HFF: b(i + 1) = &HD0: i = i + 2                ' call rax
    b(i) = &H85: b(i + 1) = &HC0: i = i + 2                ' test eax, eax
    b(i) = &H75: b(i + 1) = &H3: i = i + 2                 ' jnz +3 (通行可→サンク本体へ)
    b(i) = &H33: b(i + 1) = &HC0: i = i + 2                ' xor eax, eax
    b(i) = &HC3: i = i + 1                                 ' ret

    ' --- サンク本体(56 bytes) ---
    b(i) = &H48: b(i + 1) = &H83: b(i + 2) = &HEC: b(i + 3) = &H38: i = i + 4    ' sub rsp, 0x38
    b(i) = &H4D: b(i + 1) = &H89: b(i + 2) = &HC1: i = i + 3                     ' mov r9, r8
    b(i) = &H49: b(i + 1) = &H89: b(i + 2) = &HD0: i = i + 3                     ' mov r8, rdx
    b(i) = &H48: b(i + 1) = &H89: b(i + 2) = &HCA: i = i + 3                     ' mov rdx, rcx
    b(i) = &H48: b(i + 1) = &HB9: i = i + 2                                      ' mov rcx, imm64 (pSelfObj)
    MemLongPtr(VarPtr(b(i))) = pSelfObj: i = i + 8
    b(i) = &H48: b(i + 1) = &H8D: b(i + 2) = &H44: b(i + 3) = &H24: b(i + 4) = &H28: i = i + 5  ' lea rax, [rsp+0x28]
    b(i) = &H48: b(i + 1) = &H89: b(i + 2) = &H44: b(i + 3) = &H24: b(i + 4) = &H20: i = i + 5  ' mov [rsp+0x20], rax
    b(i) = &H48: b(i + 1) = &HB8: i = i + 2                                      ' mov rax, imm64 (pTargetFunc)
    MemLongPtr(VarPtr(b(i))) = pTargetFunc: i = i + 8
    b(i) = &HFF: b(i + 1) = &HD0: i = i + 2                                      ' call rax
    b(i) = &H8B: b(i + 1) = &H44: b(i + 2) = &H24: b(i + 3) = &H28: i = i + 4     ' mov eax, [rsp+0x28]
    b(i) = &H48: b(i + 1) = &H83: b(i + 2) = &HC4: b(i + 3) = &H38: i = i + 4     ' add rsp, 0x38
    b(i) = &HC3: i = i + 1                                                       ' ret
    b(i) = &HCC: i = i + 1                                                       ' int3 (padding)
    b(i) = &HCC: i = i + 1                                                       ' int3 (padding)

    Dim k As Long
    For k = 0 To THUNK_BUF_SIZE - 1 Step 8
        MemLongPtr(addr + k) = ReadLongPtrFromBytes(b, k)
    Next k
End Sub

Private Function ReadLongPtrFromBytes(ByRef b() As Byte, ByVal Offset As Long) As LongPtr
    ReadLongPtrFromBytes = ReadLongPtr(VarPtr(b(Offset)))
End Function



'***************************************************************************************************
'                    ■■■ 門番ルーチン(ブレーク/リセット耐性)の機械語生成 ■■■
'***************************************************************************************************
'* 機能　　：門番ルーチンが使うブレーク判定(VBEタイトルの検査)の材料を、領域ヘッダーへ準備します
'---------------------------------------------------------------------------------------------------
'* 詳細説明：VBA7の`VBE7.DLL`には`EbMode`が無いため、VBEのメインウィンドウのタイトルに付く
'            ブレーク中の表示("[中断]"/"[break]")で判定する。ここでは次を書き込む
'              ・`user32!InternalGetWindowText`/`ntdll!wcsstr`のアドレス
'              ・タグ文字列(UTF-16)と、それを指すNULL終端のポインタ配列
'              ・VBEメインウィンドウのHWND(`RefreshVbeWindow`)
'            APIが解決できない場合はHWNDを0のままにし、ブレーク判定を無効化する(生存フラグのみ)
'***************************************************************************************************
Private Sub SetupBreakDetector(ByVal regionBase As LongPtr)
    Const FromProcedureName As String = "WebView2Thunks.SetupBreakDetector"

    MemLongPtr(regionBase + HDR_VBE_HWND_OFFSET) = 0^

    Dim pGetText As LongPtr, pWcsstr As LongPtr
    pGetText = GetProcAddress(GetModuleHandleW(StrPtr("user32.dll")), "InternalGetWindowText")
    pWcsstr = GetProcAddress(GetModuleHandleW(StrPtr("ntdll.dll")), "wcsstr")
    If pGetText = 0 Or pWcsstr = 0 Then
        Debug.Print FromProcedureName & ": InternalGetWindowText/wcsstrが解決できないため、ブレーク判定を無効化します"
        Exit Sub
    End If
    MemLongPtr(regionBase + HDR_GETTEXT_PTR_OFFSET) = pGetText
    MemLongPtr(regionBase + HDR_WCSSTR_PTR_OFFSET) = pWcsstr

    ' タグ文字列とポインタ配列(NULL終端)
    Dim tags As Variant, k As Long, pTag As LongPtr
    tags = Array(BreakTagJa(), BREAK_TAG_EN)
    For k = 0 To UBound(tags)
        pTag = regionBase + HDR_TAG_TEXT_OFFSET + k * HDR_TAG_TEXT_SIZE
        WriteWideString pTag, CStr(tags(k)), HDR_TAG_TEXT_SIZE
        MemLongPtr(regionBase + HDR_TAGLIST_OFFSET + k * PtrSize) = pTag
    Next k
    MemLongPtr(regionBase + HDR_TAGLIST_OFFSET + (UBound(tags) + 1) * PtrSize) = 0^

    RefreshVbeWindow regionBase
End Sub

'* 機能　　：日本語版VBEのブレーク中表示"[中断]"を返します(ソースの文字コードに依存しないようChrWで組み立てる)
Private Function BreakTagJa() As String
    BreakTagJa = "[" & ChrW$(&H4E2D) & ChrW$(&H65AD) & "]"
End Function

'***************************************************************************************************
'* 機能　　：自プロセスのVBEメインウィンドウを探し、門番ルーチンが参照するHWNDを更新します
'---------------------------------------------------------------------------------------------------
'* 引数　　：regionBase  省略時は現在の領域(`m_pRegionBase`)
'* 詳細説明：記録済みのHWNDがまだ有効なら何もしない。VBEを一度も開いていない場合は見つからず、
'            その間はブレーク判定が無効(0)のままになる。自己検査として、VBAコードの実行中に
'            呼ばれるこの時点でタイトルにブレーク表示が含まれていたら、誤判定を避けるため無効化する
'***************************************************************************************************
Private Sub RefreshVbeWindow(Optional ByVal regionBase As LongPtr = 0)
    Const FromProcedureName As String = "WebView2Thunks.RefreshVbeWindow"

    If regionBase = 0 Then regionBase = m_pRegionBase
    If regionBase = 0 Then Exit Sub
    If ReadLongPtr(regionBase + HDR_GETTEXT_PTR_OFFSET) = 0 Then Exit Sub   ' 判定無効の環境

    Dim current As LongPtr
    current = ReadLongPtr(regionBase + HDR_VBE_HWND_OFFSET)
    If current <> 0 Then
        If IsWindow(current) <> 0 Then Exit Sub
    End If

    Dim found As LongPtr, hWnd As LongPtr, pid As Long, myPid As Long
    myPid = GetCurrentProcessId()
    Do
        hWnd = FindWindowExW(0, hWnd, StrPtr(VBE_MAIN_WINDOW_CLASS), 0)
        If hWnd = 0 Then Exit Do
        GetWindowThreadProcessId hWnd, pid
        If pid = myPid Then found = hWnd: Exit Do
    Loop

    If found <> 0 Then
        Dim Caption As String
        Caption = ReadWindowCaption(found)
        If InStr(1, Caption, BreakTagJa(), vbBinaryCompare) > 0 _
            Or InStr(1, Caption, BREAK_TAG_EN, vbBinaryCompare) > 0 Then
            Debug.Print FromProcedureName & ": 実行中なのにブレーク表示を検出したため、ブレーク判定を無効化します(" & Caption & ")"
            found = 0
        End If
    End If

    MemLongPtr(regionBase + HDR_VBE_HWND_OFFSET) = found
End Sub

'* 機能　　：門番ルーチンと同じ`InternalGetWindowText`で、ウィンドウタイトルを読みます(自己検査用)
Private Function ReadWindowCaption(ByVal hWnd As LongPtr) As String
    Dim buf As String, N As Long
    buf = String$(256, vbNullChar)
    N = InternalGetWindowText(hWnd, StrPtr(buf), 255)
    If N > 0 Then ReadWindowCaption = Left$(buf, N)
End Function

'* 機能　　：文字列をUTF-16+NULL終端で書き込みます(sizeは8の倍数、NULL込みで収まること)
Private Sub WriteWideString(ByVal addr As LongPtr, ByVal s As String, ByVal size As Long)
    Dim b() As Byte
    ReDim b(0 To size - 1)
    Dim raw() As Byte
    raw = s   ' VBAの文字列はUTF-16LE
    Dim k As Long
    For k = 0 To UBound(raw)
        If k > size - 3 Then Exit For   ' 末尾2バイトはNULL終端用に残す
        b(k) = raw(k)
    Next k
    WriteCodeBlock addr, b, size
End Sub

'***************************************************************************************************
'* 機能　　：門番ルーチン(VBEタイトル判定版、有効長135バイト。EbMode相当が使えない場合の予備)を、領域ヘッダーの`HDR_GUARD_OFFSET`へ書き込みます
'---------------------------------------------------------------------------------------------------
'* 返り値  ：(機械語として)eax=1 なら通行可、eax=0 なら通行不可
'* 詳細説明：呼び出し元(サンク/IUnknown門番スタブ)は`call`で入ってくる。rcx/rdx/r8/r9(=COM呼び出しの
'            引数)と、r10/r11(VBAのAddressOfスタブが中継先へ何か渡している場合に備えて)、
'            および使用するrbx/rsiは保存・復元して戻るため、呼び出し元はそのまま処理を続けられる。
'              1. 生存フラグ(下位1バイト)が1でなければ通行不可
'              2. VBEのHWNDが0なら(=判定無効)通行可
'              3. `InternalGetWindowText`でVBEのタイトルを読み(メッセージを送らないので再入しない)、
'                 タグ配列のどれかを`wcsstr`で含んでいたら(=ブレーク中)通行不可、それ以外は通行可
'            ※ヘッダー参照：[base+8]=HWND、[base+0x10]=InternalGetWindowText、
'              [base+0x18]=wcsstr、[base+0x20]=タグ配列(`HDR_*`定数と同期させること)
'            ※スタック：呼び出し元の入口でrsp≡8(mod16)の前提(サンク本体と同じ前提)。
'              ここに`call`で入るとrsp≡0、push8回(64)+sub 0x220でもrsp≡0のまま外部APIを呼べる。
'              [rsp+0x20]から512バイト(256文字)をタイトルの受け取りバッファに使う
'***************************************************************************************************
Private Sub WriteGuardRoutine(ByVal regionBase As LongPtr)
    Dim b(0 To HDR_GUARD_SIZE - 1) As Byte, i As Long
    FillBytes b, &HCC

    EmitHex b, i, "48 B8": EmitPtr b, i, regionBase  ' [00] mov rax, imm64 (領域先頭=生存フラグ)
    EmitHex b, i, "80 38 01"                 ' [10] cmp byte ptr [rax], 1
    EmitHex b, i, "75 75"                    ' [13] jne DEAD(+117 → [132])
    EmitHex b, i, "48 83 78 08 00"           ' [15] cmp qword ptr [rax+8], 0   (VBEのHWND)
    EmitHex b, i, "74 68"                    ' [20] je ALIVE(+104 → [126])
    EmitHex b, i, "51"                       ' [22] push rcx
    EmitHex b, i, "52"                       ' [23] push rdx
    EmitHex b, i, "41 50"                    ' [24] push r8
    EmitHex b, i, "41 51"                    ' [26] push r9
    EmitHex b, i, "41 52"                    ' [28] push r10
    EmitHex b, i, "41 53"                    ' [30] push r11
    EmitHex b, i, "53"                       ' [32] push rbx
    EmitHex b, i, "56"                       ' [33] push rsi
    EmitHex b, i, "48 81 EC 20 02 00 00"     ' [34] sub rsp, 0x220 (シャドウ0x20+バッファ0x200)
    EmitHex b, i, "48 89 C6"                 ' [41] mov rsi, rax (領域先頭)
    EmitHex b, i, "48 8B 4E 08"              ' [44] mov rcx, [rsi+8]      (HWND)
    EmitHex b, i, "48 8D 54 24 20"           ' [48] lea rdx, [rsp+0x20]   (バッファ)
    EmitHex b, i, "41 B8 FF 00 00 00"        ' [53] mov r8d, 255
    EmitHex b, i, "FF 56 10"                 ' [59] call qword ptr [rsi+0x10] (InternalGetWindowText)
    EmitHex b, i, "85 C0"                    ' [62] test eax, eax
    EmitHex b, i, "74 1F"                    ' [64] jz PASS(+31 → [97]) (タイトルが読めない→通行可)
    EmitHex b, i, "48 8D 5E 20"              ' [66] lea rbx, [rsi+0x20]  (タグ配列)
    EmitHex b, i, "48 8B 13"                 ' [70] LOOP: mov rdx, [rbx]
    EmitHex b, i, "48 85 D2"                 ' [73] test rdx, rdx
    EmitHex b, i, "74 13"                    ' [76] jz PASS(+19 → [97])
    EmitHex b, i, "48 8D 4C 24 20"           ' [78] lea rcx, [rsp+0x20]
    EmitHex b, i, "FF 56 18"                 ' [83] call qword ptr [rsi+0x18] (wcsstr)
    EmitHex b, i, "48 85 C0"                 ' [86] test rax, rax
    EmitHex b, i, "75 0D"                    ' [89] jnz BLOCK(+13 → [104])
    EmitHex b, i, "48 83 C3 08"              ' [91] add rbx, 8
    EmitHex b, i, "EB E5"                    ' [95] jmp LOOP(-27 → [70])
    EmitHex b, i, "B8 01 00 00 00"           ' [97] PASS: mov eax, 1
    EmitHex b, i, "EB 02"                    ' [102] jmp RESTORE(+2 → [106])
    EmitHex b, i, "31 C0"                    ' [104] BLOCK: xor eax, eax
    EmitHex b, i, "48 81 C4 20 02 00 00"     ' [106] RESTORE: add rsp, 0x220
    EmitHex b, i, "5E"                       ' [113] pop rsi
    EmitHex b, i, "5B"                       ' [114] pop rbx
    EmitHex b, i, "41 5B"                    ' [115] pop r11
    EmitHex b, i, "41 5A"                    ' [117] pop r10
    EmitHex b, i, "41 59"                    ' [119] pop r9
    EmitHex b, i, "41 58"                    ' [121] pop r8
    EmitHex b, i, "5A"                       ' [123] pop rdx
    EmitHex b, i, "59"                       ' [124] pop rcx
    EmitHex b, i, "C3"                       ' [125] ret
    EmitHex b, i, "B8 01 00 00 00"           ' [126] ALIVE: mov eax, 1
    EmitHex b, i, "C3"                       ' [131] ret
    EmitHex b, i, "31 C0"                    ' [132] DEAD: xor eax, eax
    EmitHex b, i, "C3"                       ' [134] ret

    WriteCodeBlock regionBase + HDR_GUARD_OFFSET, b, HDR_GUARD_SIZE
End Sub

'***************************************************************************************************
'* 機能　　：VBAのAddressOfスタブに埋め込まれた、VBA本体のブレーク判定関数(EbMode相当)のアドレスを取り出します
'---------------------------------------------------------------------------------------------------
'* 返り値  ：関数のアドレス(命令列が想定と違う/検査に失敗した場合は0。呼び出し側はタイトル判定に切り替える)
'* 詳細説明：`EbMode`はエクスポートされていないが、x64のAddressOfスタブは中継先を呼ぶ前に次の判定を行っている
'              [+35] 48 B8 <imm64>   mov rax, <EbMode相当>   ← imm64は+37
'              [+45] FF D0           call rax
'              [+47] 48 83 F8 02     cmp rax, 2              (2=ブレーク中)
'              [+51] 74 xx           je  (中継先を呼ばずに xor rax,rax / ret)
'            この並びを確認できた場合だけimm64を採用し、さらに次を検査する
'              ・VBE7.DLLのイメージ内の実行可能領域を指していること
'              ・VBAの実行中(=今)に呼ぶと1(実行中)が返ること
'***************************************************************************************************
Private Function ResolveEbModeFromStub() As LongPtr
    Const FromProcedureName As String = "WebView2Thunks.ResolveEbModeFromStub"
    Const OFS_MOV  As Long = 35
    Const OFS_CALL As Long = 45
    Const OFS_CMP  As Long = 47

    EntryPoint
    Dim pStub As LongPtr
    pStub = VBA.Int(AddressOf EntryPoint)
    If pStub = 0 Then Exit Function

    ' スタブ先頭64バイトをバイト配列へ写して、命令列を確認する
    Dim b(0 To 63) As Byte, k As Long
    For k = 0 To 63 Step 8
        MemLongPtr(VarPtr(b(k))) = ReadLongPtr(pStub + k)
    Next k

    If b(OFS_MOV) <> &H48 Or b(OFS_MOV + 1) <> &HB8 _
        Or b(OFS_CALL) <> &HFF Or b(OFS_CALL + 1) <> &HD0 _
        Or b(OFS_CMP) <> &H48 Or b(OFS_CMP + 1) <> &H83 Or b(OFS_CMP + 2) <> &HF8 _
        Or b(OFS_CMP + 3) <> EBMODE_BREAK Or b(OFS_CMP + 4) <> &H74 Then
        Debug.Print FromProcedureName & ": AddressOfスタブの命令列が想定と異なります"
        Exit Function
    End If

    Dim pEb As LongPtr
    pEb = ReadLongPtr(pStub + OFS_MOV + 2)

    ' VBE7.DLLのイメージ内の実行可能領域か
    Dim mbi As MEMORY_BASIC_INFORMATION, hVbe As LongPtr
    hVbe = GetModuleHandleW(StrPtr("VBE7.DLL"))
    If hVbe = 0 Or pEb = 0 Then
        Debug.Print FromProcedureName & ": VBE7.DLLまたは判定関数のアドレスが取得できません"
        Exit Function
    End If
    If VirtualQuery(pEb, mbi, LenB(mbi)) = 0 Then
        Debug.Print FromProcedureName & ": 判定関数のアドレスを照会できません(&H" & Hex$(pEb) & ")"
        Exit Function
    End If
    If mbi.AllocationBase <> hVbe Or mbi.Type_ <> MEM_IMAGE Or (mbi.Protect And PAGE_EXECUTE_ANY) = 0 Then
        Debug.Print FromProcedureName & ": 判定関数がVBE7.DLLの実行可能領域を指していません(&H" & Hex$(pEb) & ")"
        Exit Function
    End If

    ' 自己検査：VBAの実行中なので「実行中」が返るはず
    Dim res As Variant, hr As Long
    hr = DispCallFunc(0, pEb, CC_STDCALL, vbLong, 0, ByVal 0&, ByVal 0&, res)
    If hr <> 0 Then
        Debug.Print FromProcedureName & ": 判定関数の試し呼び出しに失敗しました(hr=&H" & Hex$(hr) & ")"
        Exit Function
    End If
    If CLng(res) <> EBMODE_RUN Then
        Debug.Print FromProcedureName & ": 判定関数の戻り値が想定外です(" & CLng(res) & ")"
        Exit Function
    End If

    ResolveEbModeFromStub = pEb
End Function

'***************************************************************************************************
'* 機能　　：門番ルーチン(EbMode版、有効長70バイト)を、領域ヘッダーの`HDR_GUARD_OFFSET`へ書き込みます
'---------------------------------------------------------------------------------------------------
'* 返り値  ：(機械語として)eax=1 なら通行可、eax=0 なら通行不可
'* 詳細説明：生存フラグが倒れていれば通行不可。生きていれば、VBAのAddressOfスタブと同じ判定関数を呼び、
'            2(ブレーク中)なら通行不可とする。実行時エラーのダイアログ表示中のように、VBEのタイトルに
'            ブレーク表示が出ない場合も、VBA本体と同じ基準で止められる。
'            (スタブ自身もブレーク中は中継先を呼ばずに0(S_OK)を返すが、QueryInterfaceなら*ppvを
'             書かないまま成功を返すことになり、WebView2側が不正なポインタを使って落ちる。
'             門番がその手前で止めることで、IUnknown門番スタブがCOMの約束どおりの値を返せる)
'            rcx/rdx/r8/r9/r10/r11は保存・復元する。スタックの前提は`WriteGuardRoutine`と同じ
'            (入口でrsp≡0(mod16)、push6回(48)+sub 0x20でもrsp≡0のまま呼ぶ)
'***************************************************************************************************
Private Sub WriteGuardRoutineEbMode(ByVal regionBase As LongPtr, ByVal pEbMode As LongPtr)
    Dim b(0 To HDR_GUARD_SIZE - 1) As Byte, i As Long
    FillBytes b, &HCC

    EmitHex b, i, "48 B8": EmitPtr b, i, regionBase  ' [00] mov rax, imm64 (領域先頭=生存フラグ)
    EmitHex b, i, "80 38 01"                 ' [10] cmp byte ptr [rax], 1
    EmitHex b, i, "75 34"                    ' [13] jne DEAD(+52 → [67])
    EmitHex b, i, "51"                       ' [15] push rcx
    EmitHex b, i, "52"                       ' [16] push rdx
    EmitHex b, i, "41 50"                    ' [17] push r8
    EmitHex b, i, "41 51"                    ' [19] push r9
    EmitHex b, i, "41 52"                    ' [21] push r10
    EmitHex b, i, "41 53"                    ' [23] push r11
    EmitHex b, i, "48 83 EC 20"              ' [25] sub rsp, 0x20 (シャドウ領域)
    EmitHex b, i, "48 B8": EmitPtr b, i, pEbMode     ' [29] mov rax, imm64 (EbMode相当)
    EmitHex b, i, "FF D0"                    ' [39] call rax
    EmitHex b, i, "48 83 C4 20"              ' [41] add rsp, 0x20
    EmitHex b, i, "41 5B"                    ' [45] pop r11
    EmitHex b, i, "41 5A"                    ' [47] pop r10
    EmitHex b, i, "41 59"                    ' [49] pop r9
    EmitHex b, i, "41 58"                    ' [51] pop r8
    EmitHex b, i, "5A"                       ' [53] pop rdx
    EmitHex b, i, "59"                       ' [54] pop rcx
    EmitHex b, i, "48 83 F8 02"              ' [55] cmp rax, 2 (EBMODE_BREAK。スタブと同じ比較)
    EmitHex b, i, "74 06"                    ' [59] je DEAD(+6 → [67])
    EmitHex b, i, "B8 01 00 00 00"           ' [61] mov eax, 1
    EmitHex b, i, "C3"                       ' [66] ret
    EmitHex b, i, "31 C0"                    ' [67] DEAD: xor eax, eax
    EmitHex b, i, "C3"                       ' [69] ret

    WriteCodeBlock regionBase + HDR_GUARD_OFFSET, b, HDR_GUARD_SIZE
End Sub

'***************************************************************************************************
'* 機能　　：IUnknownの3メソッド用の門番スタブを書き込みます
'---------------------------------------------------------------------------------------------------
'* 引数　　：addr        書き込み先(`HDR_*_QI/ADDREF/RELEASE_OFFSET`)
'            regionBase  領域先頭
'            pTarget     通行可のときの中継先(AddressOfで得たVBA関数)
'            isQI        True:QueryInterface用 / False:AddRef・Release用
'* 詳細説明：門番を呼び、通行可なら引数をそのままに`jmp`でVBA関数へ中継する(戻り先は元の呼び出し元)。
'            通行不可の場合はVBAを呼ばずに、COMの契約上安全な値を返す
'              QueryInterface : *ppvObject = NULL、E_NOINTERFACE
'              AddRef/Release : 1(参照カウントは触らない。ブレーク中のペア呼び出しは両方素通りする)
'            ※AddRef/Release用に使うのはEnvOptのみ。ハンドラ側は`WriteHandlerAddRef`/`WriteHandlerRelease`
'***************************************************************************************************
Private Sub WriteIUnknownGuardStub( _
    ByVal addr As LongPtr, _
    ByVal regionBase As LongPtr, _
    ByVal pTarget As LongPtr, _
    ByVal isQI As Boolean)

    Dim b(0 To HDR_GUARD_STUB_SIZE - 1) As Byte, i As Long
    FillBytes b, &HCC

    EmitHex b, i, "48 B8": EmitPtr b, i, regionBase + HDR_GUARD_OFFSET  ' [00] mov rax, imm64 (門番)
    EmitHex b, i, "FF D0"                    ' [10] call rax
    EmitHex b, i, "85 C0"                    ' [12] test eax, eax
    EmitHex b, i, "74 0C"                    ' [14] jz dead(+12 → [28])
    EmitHex b, i, "48 B8": EmitPtr b, i, pTarget  ' [16] mov rax, imm64 (VBA関数)
    EmitHex b, i, "FF E0"                    ' [26] jmp rax
    If isQI Then
        EmitHex b, i, "4D 85 C0"             ' [28] dead: test r8, r8 (ppvObject)
        EmitHex b, i, "74 07"                ' [31] jz +7 (→ [40])
        EmitHex b, i, "49 C7 00 00 00 00 00" ' [33] mov qword ptr [r8], 0
        EmitHex b, i, "B8 02 40 00 80"       ' [40] mov eax, 0x80004002 (E_NOINTERFACE)
        EmitHex b, i, "C3"                   ' [45] ret
    Else
        EmitHex b, i, "B8 01 00 00 00"       ' [28] dead: mov eax, 1
        EmitHex b, i, "C3"                   ' [33] ret
    End If

    WriteCodeBlock addr, b, HDR_GUARD_STUB_SIZE
End Sub

'***************************************************************************************************
'* 機能　　：ハンドラ用AddRef(機械語のみで完結。有効長13バイト)を書き込みます
'---------------------------------------------------------------------------------------------------
'* 詳細説明：rcx(this)から+40(`REFCOUNT_FROM_THIS`)のカウントを1増やし、増やした後の値を返す
'***************************************************************************************************
Private Sub WriteHandlerAddRef(ByVal regionBase As LongPtr)
    Dim b(0 To 15) As Byte, i As Long
    FillBytes b, &HCC

    EmitHex b, i, "B8 01 00 00 00"           ' [00] mov eax, 1
    EmitHex b, i, "F0 0F C1 41 28"           ' [05] lock xadd [rcx+0x28], eax
    EmitHex b, i, "FF C0"                    ' [10] inc eax
    EmitHex b, i, "C3"                       ' [12] ret

    WriteCodeBlock regionBase + HDR_HANDLER_ADDREF_OFFSET, b, 16
End Sub

'***************************************************************************************************
'* 機能　　：ハンドラ用Release(機械語のみで完結。有効長41バイト)を書き込みます
'---------------------------------------------------------------------------------------------------
'* 詳細説明：カウントを1減らし、減らした後の値を返す。0になっても、ここからVBAは決して呼ばない。
'            VBAが必要な後片付け(スロット返却、owner参照の解放)は、スロットと領域ヘッダーに
'            「未回収」の印だけを付けて後回しにし、`Thunks_SweepReleased`がVBA側から回収する
'            ★VBAを呼ばない理由★ リセットの後片付け中にも、イベントハンドラのReleaseがまとめて届く
'            (実測11件、EbMode=0)。EbModeでは待機中と見分けられず、VBAへ入ると0xc0000027で落ちる
'***************************************************************************************************
Private Sub WriteHandlerRelease(ByVal regionBase As LongPtr)
    Dim b(0 To HDR_HANDLER_RELEASE_SIZE - 1) As Byte, i As Long
    FillBytes b, &HCC

    EmitHex b, i, "B8 FF FF FF FF"           ' [00] mov eax, -1
    EmitHex b, i, "F0 0F C1 41 28"           ' [05] lock xadd [rcx+0x28], eax
    EmitHex b, i, "FF C8"                    ' [10] dec eax (減らした後の値)
    EmitHex b, i, "75 1A"                    ' [12] jne RET(+26 → [40])
    EmitHex b, i, "C7 41 2C 01 00 00 00"     ' [14] mov dword ptr [rcx+0x2C], 1 (未回収の印)
    EmitHex b, i, "48 B8": EmitPtr b, i, regionBase  ' [21] mov rax, imm64
    EmitHex b, i, "C6 80 48 03 00 00 01"     ' [31] mov byte ptr [rax+840], 1 (HDR_RELEASED_PENDING_OFFSET)
    EmitHex b, i, "31 C0"                    ' [38] xor eax, eax
    EmitHex b, i, "C3"                       ' [40] RET: ret

    WriteCodeBlock regionBase + HDR_HANDLER_RELEASE_OFFSET, b, HDR_HANDLER_RELEASE_SIZE
End Sub

'***************************************************************************************************
'* 機能　　：サンク本体の「巻き戻し情報」を、全スロット分まとめてWindowsへ登録します
'---------------------------------------------------------------------------------------------------
'* 詳細説明：イベント処理などコールバック内のVBAが動いている途中でリセットされると、VBAは例外を使って
'            スタックを巻き戻す。その経路にはサンク本体(`sub rsp, 0x38`でフレームを持つ)が乗っている。
'            x64のWindowsは、登録の無い機械語を「フレーム無し」とみなすため、戻り先を0x38バイト
'            読み違えて巻き戻しに失敗し、ntdll.dllの0xc0000027で落ちる。登録すれば正しく越えられる
'              ・登録範囲は、各サンクの+19(`THUNK_BODY_OFFSET`)から末尾まで。
'                手前の門番チェック部はフレームを持たないので、登録不要
'              ・UNWIND_INFO：version=1、プロローグ長4、コード1個
'                (+4の時点でUWOP_ALLOC_SMALL、確保量0x38 → 0x62)
'              ・表は領域内に置く。退役した領域は解放しないので、登録もそのまま残してよい
'***************************************************************************************************
Private Sub RegisterThunkUnwindInfo(ByVal regionBase As LongPtr)
    Dim b(0 To 7) As Byte, i As Long
    EmitHex b, i, "01 04 01 00 04 62 00 00"
    WriteCodeBlock regionBase + HDR_THUNK_UNWIND_OFFSET, b, 8

    ' RUNTIME_FUNCTIONの配列。各値はregionBaseからの相対位置で、開始位置の昇順に並べる
    Dim table(0 To SLOT_COUNT * 3 - 1) As Long, k As Long, thunkOffset As Long
    For k = 0 To SLOT_COUNT - 1
        thunkOffset = HEADER_SIZE + k * SLOT_SIZE + THUNK_OFFSET
        table(k * 3) = thunkOffset + THUNK_BODY_OFFSET
        table(k * 3 + 1) = thunkOffset + THUNK_LEN
        table(k * 3 + 2) = HDR_THUNK_UNWIND_OFFSET
    Next k
    For k = 0 To SLOT_COUNT * 3 - 1 Step 2
        MemLongPtr(regionBase + UNWIND_TABLE_OFFSET + k * 4) = ReadLongPtr(VarPtr(table(k)))
    Next k

    If RtlAddFunctionTable(regionBase + UNWIND_TABLE_OFFSET, SLOT_COUNT, regionBase) = 0 Then
        Debug.Print "WebView2Thunks.RegisterThunkUnwindInfo: 登録に失敗しました(コールバック処理中のリセットで落ちる可能性があります)"
    End If
End Sub

'***************************************************************************************************
'* 機能　　：状態消失検知用のダミーIUnknown(機械語のみで完結)を、領域ヘッダーへ書き込みます
'---------------------------------------------------------------------------------------------------
'* 詳細説明：QueryInterfaceはE_NOINTERFACE、AddRefは何もせず1を返す。Releaseが呼ばれたら
'            生存フラグを倒して0を返す。VBAのコードは一切呼ばない(リセット中でも安全に動く)
'***************************************************************************************************
Private Sub WriteStateLossObject(ByVal regionBase As LongPtr)
    Dim pObj As LongPtr, pVtbl As LongPtr
    pObj = regionBase + HDR_STATELOSS_OBJ_OFFSET
    pVtbl = pObj + PtrSize

    MemLongPtr(pObj) = pVtbl
    MemLongPtr(pVtbl + 0 * PtrSize) = regionBase + HDR_STATELOSS_QI_OFFSET
    MemLongPtr(pVtbl + 1 * PtrSize) = regionBase + HDR_STATELOSS_ADDREF_OFFSET
    MemLongPtr(pVtbl + 2 * PtrSize) = regionBase + HDR_STATELOSS_RELEASE_OFFSET

    Dim i As Long

    ' QueryInterface(32)
    Dim bQI(0 To 31) As Byte
    FillBytes bQI, &HCC
    i = 0
    EmitHex bQI, i, "4D 85 C0"                ' test r8, r8
    EmitHex bQI, i, "74 07"                   ' jz +7 (→ [12])
    EmitHex bQI, i, "49 C7 00 00 00 00 00"    ' mov qword ptr [r8], 0
    EmitHex bQI, i, "B8 02 40 00 80"          ' mov eax, 0x80004002 (E_NOINTERFACE)
    EmitHex bQI, i, "C3"                      ' ret
    WriteCodeBlock regionBase + HDR_STATELOSS_QI_OFFSET, bQI, 32

    ' AddRef(16)
    Dim bAddRef(0 To 15) As Byte
    FillBytes bAddRef, &HCC
    i = 0
    EmitHex bAddRef, i, "B8 01 00 00 00"      ' mov eax, 1
    EmitHex bAddRef, i, "C3"                  ' ret
    WriteCodeBlock regionBase + HDR_STATELOSS_ADDREF_OFFSET, bAddRef, 16

    ' Release(16)：生存フラグを倒す
    Dim bRelease(0 To 15) As Byte
    FillBytes bRelease, &HCC
    i = 0
    EmitHex bRelease, i, "48 B8": EmitPtr bRelease, i, regionBase + HDR_ALIVE_FLAG_OFFSET  ' mov rax, imm64
    EmitHex bRelease, i, "C6 00 00"           ' mov byte ptr [rax], 0
    EmitHex bRelease, i, "33 C0"              ' xor eax, eax
    EmitHex bRelease, i, "C3"                 ' ret
    WriteCodeBlock regionBase + HDR_STATELOSS_RELEASE_OFFSET, bRelease, 16
End Sub

'* 機能　　：ダミーIUnknownを`m_stateLossGuard`へ、AddRefせずに直接書き込みます(状態消失の検知開始)
Private Sub ArmStateLossGuard()
    MemLongPtr(VarPtr(m_stateLossGuard)) = m_pRegionBase + HDR_STATELOSS_OBJ_OFFSET
End Sub

'* 機能　　：`m_stateLossGuard`を、Releaseを呼ばずに空へ戻します(状態消失の検知終了)
Private Sub DisarmStateLossGuard()
    MemLongPtr(VarPtr(m_stateLossGuard)) = 0^
End Sub

'* 機能　　：機械語バッファの全バイトを指定値で埋めます(未使用部分をint3で埋める用)
Private Sub FillBytes(ByRef b() As Byte, ByVal v As Byte)
    Dim k As Long
    For k = LBound(b) To UBound(b)
        b(k) = v
    Next k
End Sub

'* 機能　　："48 B8"のような空白区切りの16進文字列を、バッファへ順に書き込みます
Private Sub EmitHex(ByRef b() As Byte, ByRef i As Long, ByVal hexBytes As String)
    Dim t As Variant
    For Each t In Split(hexBytes, " ")
        b(i) = CByte("&H" & t)
        i = i + 1
    Next t
End Sub

'* 機能　　：8バイト即値(アドレス)をバッファへ書き込みます
Private Sub EmitPtr(ByRef b() As Byte, ByRef i As Long, ByVal v As LongPtr)
    MemLongPtr(VarPtr(b(i))) = v
    i = i + PtrSize
End Sub

'* 機能　　：機械語バッファを、8バイト単位で領域へ書き込みます(sizeは8の倍数であること)
Private Sub WriteCodeBlock(ByVal addr As LongPtr, ByRef b() As Byte, ByVal size As Long)
    Dim k As Long
    For k = 0 To size - 1 Step 8
        MemLongPtr(addr + k) = ReadLongPtrFromBytes(b, k)
    Next k
End Sub

Private Function GetClassMethodAddrAtFixedSlot( _
    ByVal cls As Object, ByVal slotIndex As Long) As LongPtr

    If cls Is Nothing Then Exit Function
    Dim pObj As LongPtr: pObj = ObjPtr(cls)
    If pObj = 0 Then Exit Function

    Dim pVTable As LongPtr
    pVTable = ReadLongPtr(pObj)
    If pVTable = 0 Then Exit Function

    GetClassMethodAddrAtFixedSlot = ReadLongPtr(pVTable + slotIndex * PtrSize)
End Function

Private Function GetAddr(ByVal addr As LongPtr) As LongPtr
    GetAddr = addr
End Function



'***************************************************************************************************
'                              ■■■ IUnknownスタブ群(標準モジュール) ■■■
'***************************************************************************************************
Private Function Handler_QueryInterface( _
    ByVal This As LongPtr, _
    ByVal riid As LongPtr, _
    ByRef ppvObject As LongPtr) As Long

    If riid = 0 Then
        ppvObject = 0
        Handler_QueryInterface = &H80004003   ' E_POINTER
        Exit Function
    End If

    Dim idx As Long
    idx = SlotIndexFromVTableObjAddr(This)
    If idx < 0 Then
        ppvObject = 0
        Handler_QueryInterface = E_NOINTERFACE
        Exit Function
    End If
    If m_handlers(idx) Is Nothing Then
        ppvObject = 0
        Handler_QueryInterface = E_NOINTERFACE
        Exit Function
    End If

    If IsEqualGUIDInPlace(riid, m_iidIUnknown) Then
        ppvObject = This
        HandlerAddRefInternal This
        Handler_QueryInterface = S_OK
        Exit Function
    End If

    Dim kind As HandlerKind
    kind = m_handlers(idx).kind
    If IsEqualGUIDInPlace(riid, m_iidTable(kind)) Then
        ppvObject = This
        HandlerAddRefInternal This
        Handler_QueryInterface = S_OK
        Exit Function
    End If

    Dim data1 As Long
    data1 = LongPtrLowDword(ReadLongPtr(riid))
    Debug.Print "  QI rejected [idx=" & idx & " kind=" & kind & _
                "] riid.Data1=&H" & Hex(data1) & " -> E_NOINTERFACE"
    ppvObject = 0
    Handler_QueryInterface = E_NOINTERFACE
End Function

'* 機能　　：riid(WebView2から渡されるポインタ)と、VBA側GUID変数を比較します
Private Function IsEqualGUIDInPlace(ByVal pRiid As LongPtr, ByRef refGuid As GUID) As Boolean
    Dim pRef As LongPtr
    pRef = VarPtr(refGuid)

    If ReadLongPtr(pRiid) <> ReadLongPtr(pRef) Then Exit Function
    If ReadLongPtr(pRiid + 8) <> ReadLongPtr(pRef + 8) Then Exit Function

    IsEqualGUIDInPlace = True
End Function

Private Function LongPtrLowDword(ByVal v As LongPtr) As Long
    Dim u As LongLong
    u = CLngLng(v) And &HFFFFFFFF^
    If u > &H7FFFFFFF^ Then
        LongPtrLowDword = CLng(u - &H100000000^)
    Else
        LongPtrLowDword = CLng(u)
    End If
End Function



'***************************************************************************************************
'                              ■■■ IIDテーブル ■■■
'***************************************************************************************************
'* 出典：WebView2.h(公式SDKヘッダ、`WebView2_Vtable etc\build\native\include\WebView2.h`で実測確認済み)
Private Sub InitIIDTable()
    FillGUID m_iidIUnknown, "00000000-0000-0000-C000-000000000046"

    ' ICoreWebView2CreateCoreWebView2EnvironmentCompletedHandler
    FillGUID m_iidTable(HK_EnvironmentCompleted), _
             "4e8a3389-c9d8-4bd2-b6b5-124fee6cc14d"

    ' ICoreWebView2CreateCoreWebView2ControllerCompletedHandler
    FillGUID m_iidTable(HK_ControllerCompleted), _
             "6c4819f3-c9b7-4260-8127-c9f5bde7f68c"

    ' ICoreWebView2CallDevToolsProtocolMethodCompletedHandler(通常版/ForSession版で共用)
    FillGUID m_iidTable(HK_CdpMethodCompleted), _
             "5c4889f0-5ef6-4c5a-952c-d8f1b92d0574"

    ' ICoreWebView2DevToolsProtocolEventReceivedEventHandler
    FillGUID m_iidTable(HK_CdpEventReceived), _
             "e2fda4be-5456-406c-a261-3d452138362c"

    ' ICoreWebView2EnvironmentOptions
    FillGUID m_iidEnvOptBase, "2fde08a8-1e9a-4766-8c05-95a9ceb9d1c5"

    ' ICoreWebView2EnvironmentOptions6
    FillGUID m_iidEnvOptOpts6, "57d29cc3-c84f-42a0-b0e2-effbd5e179de"

    ' ICoreWebView2EnvironmentOptions2
    FillGUID m_iidEnvOptOpts2, "ff85c98a-1ba7-4a6b-90c8-2b752c89e9e2"

    ' ICoreWebView2EnvironmentOptions3
    FillGUID m_iidEnvOptOpts3, "4a5c436e-a9e3-4a2e-89c3-910d3513f5cc"

    ' ICoreWebView2EnvironmentOptions5
    FillGUID m_iidEnvOptOpts5, "0ae35d64-c47f-4464-814e-259c345d1501"

    ' ICoreWebView2EnvironmentOptions7
    FillGUID m_iidEnvOptOpts7, "c48d539f-e39f-441c-ae68-1f66e570bdc5"

    ' ICoreWebView2EnvironmentOptions8
    FillGUID m_iidEnvOptOpts8, "7c7ecf51-e918-5caf-853c-e9a2bcc27775"

    ' ICoreWebView2ProfileAddBrowserExtensionCompletedHandler
    FillGUID m_iidTable(HK_AddBrowserExtensionCompleted), _
             "df1aab27-82b9-4ab6-aae8-017a49398c14"

    ' ICoreWebView2ProfileGetBrowserExtensionsCompletedHandler
    FillGUID m_iidTable(HK_GetBrowserExtensionsCompleted), _
             "fce16a1c-f107-4601-8b75-fc4940ae25d0"

    ' ICoreWebView2BrowserExtensionRemoveCompletedHandler
    FillGUID m_iidTable(HK_RemoveBrowserExtensionCompleted), _
             "8e41909a-9b18-4bb1-8cdf-930f467a50be"
End Sub

'* 機能　　："xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx"形式の文字列からGUID構造体を埋めます
Public Sub FillGUID(ByRef g As GUID, ByVal s As String)
    g.data1 = HexStrToLong(Mid$(s, 1, 8))
    g.Data2 = HexStrToInt(Mid$(s, 10, 4))
    g.Data3 = HexStrToInt(Mid$(s, 15, 4))

    g.Data4(0) = CByte("&H" & Mid$(s, 20, 2))
    g.Data4(1) = CByte("&H" & Mid$(s, 22, 2))
    g.Data4(2) = CByte("&H" & Mid$(s, 25, 2))
    g.Data4(3) = CByte("&H" & Mid$(s, 27, 2))
    g.Data4(4) = CByte("&H" & Mid$(s, 29, 2))
    g.Data4(5) = CByte("&H" & Mid$(s, 31, 2))
    g.Data4(6) = CByte("&H" & Mid$(s, 33, 2))
    g.Data4(7) = CByte("&H" & Mid$(s, 35, 2))
End Sub

Private Function HexStrToLong(ByVal s As String) As Long
    Dim v As LongLong
    v = CLngLng("&H" & s)
    If v >= &H80000000^ Then
        HexStrToLong = CLng(v - &H100000000^)
    Else
        HexStrToLong = CLng(v)
    End If
End Function

Private Function HexStrToInt(ByVal s As String) As Integer
    Dim v As Long
    v = CLng("&H" & s)
    If v >= &H8000& Then
        HexStrToInt = CInt(v - &H10000)
    Else
        HexStrToInt = CInt(v)
    End If
End Function



'***************************************************************************************************
'                              ■■■ 参照カウント管理 ■■■
'***************************************************************************************************
'   増減の本体は機械語(`WriteHandlerAddRef`/`WriteHandlerRelease`)。ここはVBA側から触る分だけを担う
'* 機能　　：QueryInterface成功時に、参照カウントを1増やします
Private Sub HandlerAddRefInternal(ByVal This As LongPtr)
    MemLongPtr(This + REFCOUNT_FROM_THIS) = ReadLongPtr(This + REFCOUNT_FROM_THIS) + 1^
End Sub

'* 機能　　：参照カウントが0になったハンドラの、owner参照を切ってスロットを返却します
Private Sub FinalizeReleasedHandler(ByVal idx As Long)
    If idx < 0 Then Exit Sub
    If m_handlers(idx) Is Nothing Then Exit Sub

    Dim pSlot As LongPtr
    pSlot = SlotAddrAt(idx)
    If ReadLongPtr(pSlot + VTABLE_OBJ_OFFSET + REFCOUNT_FROM_THIS) <> REFCOUNT_RELEASED Then Exit Sub

    ' ClearOwner中にこのハンドラ自身が消えないよう、参照を1本持っておく
    Dim h As WebView2CallbackHandler
    Set h = m_handlers(idx)
    Thunks_ReleaseSlot pSlot
    h.ClearOwner
End Sub

'***************************************************************************************************
'* 機能　　：参照カウントが0になったハンドラを、まとめて回収します
'---------------------------------------------------------------------------------------------------
'* 詳細説明：未回収の印が無ければ何もしない。ハンドラの確保時(`AcquireHandlerFor`)と、
'            `WebView2Host.CLOSE_`から呼ばれる
'***************************************************************************************************
Public Sub Thunks_SweepReleased()
    If m_pRegionBase = 0 Then Exit Sub
    If ReadLongPtr(m_pRegionBase + HDR_RELEASED_PENDING_OFFSET) = 0 Then Exit Sub
    MemLongPtr(m_pRegionBase + HDR_RELEASED_PENDING_OFFSET) = 0^

    Dim i As Long
    For i = 0 To SLOT_COUNT - 1
        FinalizeReleasedHandler i
        If m_pRegionBase = 0 Then Exit Sub
    Next i
End Sub


'***************************************************************************************************
'                              ■■■ メモリプリミティブ(PointerAccessor経由) ■■■
'***************************************************************************************************
Private Property Let MemLongPtr(ByVal addr As LongPtr, ByVal newValue As LongPtr)
    Dim pa(0 To 0) As PointerAccessor
    With pa(0)
        .sa.cDims = 1
        .sa.cLocks = 1
        .sa.fFeatures = FADF_AUTO Or FADF_FIXEDSIZE
        .sa.cbElements = PtrSize
        .sa.pvData = addr
        .sa.rgsabound0.cElements = 1
        WritePtrNatively pa, VarPtr(.sa)
        .arr(0) = newValue
        .sa.rgsabound0.cElements = 0
        .sa.pvData = NullPtr
    End With
End Property

Private Function ReadLongPtr(ByVal addr As LongPtr) As LongPtr
    Dim pa(0 To 0) As PointerAccessor
    With pa(0)
        .sa.cDims = 1
        .sa.cLocks = 1
        .sa.fFeatures = FADF_AUTO Or FADF_FIXEDSIZE
        .sa.cbElements = PtrSize
        .sa.pvData = addr
        .sa.rgsabound0.cElements = 1
        WritePtrNatively pa, VarPtr(.sa)
        ReadLongPtr = .arr(0)
        .sa.rgsabound0.cElements = 0
        .sa.pvData = NullPtr
    End With
End Function

Private Sub WritePtrNatively(ByRef ptrs() As LONG_PTR, ByVal ptr As LongPtr)
    ptrs(0) = ptr
End Sub



'***************************************************************************************************
'                              ■■■ センチネル機構(VBAリセット耐性) ■■■
'***************************************************************************************************
'* 機能　　：前回`Thunks_Init`で確保した領域のベースアドレスを、プロセス環境変数から読み出します
Private Function Sentinel_LoadPrevRegion() As LongPtr
    Sentinel_LoadPrevRegion = 0^

    Dim buff As String
    buff = String$(SENTINEL_BUFFER_SIZE, vbNullChar)

    Dim N As Long
    N = GetEnvironmentVariableW(StrPtr(SENTINEL_ENV_NAME), StrPtr(buff), SENTINEL_BUFFER_SIZE)

    If N = 0 Then Exit Function
    If N >= SENTINEL_BUFFER_SIZE Then Exit Function

    Dim s As String
    s = Left$(buff, N)

    On Error Resume Next
    Sentinel_LoadPrevRegion = CLngLng(s)
    On Error GoTo 0
End Function

Private Sub Sentinel_StorePrevRegion(ByVal addr As LongPtr)
    Dim s As String
    s = CStr(addr)
    SetEnvironmentVariableW StrPtr(SENTINEL_ENV_NAME), StrPtr(s)
End Sub

Private Sub Sentinel_ClearPrevRegion()
    SetEnvironmentVariableW StrPtr(SENTINEL_ENV_NAME), 0
End Sub

'* 機能　　：`Thunks_Init`の冒頭で呼ばれ、前回の痕跡があれば旧領域を退役(生存フラグを倒す)させます
'* 詳細説明：VirtualQueryで「領域が健在(MEM_COMMIT・AllocationBase一致・読み書き可能)」と
'            確認できた場合に限り、実際にメモリへアクセスする(健在でない領域への
'            アクセスはアクセス違反=Excel即落ちにつながるため、健在判定を必ず先に行う)
Private Sub Sentinel_RecoverIfNeeded()
    Dim prevBase As LongPtr
    prevBase = Sentinel_LoadPrevRegion()
    If prevBase = 0 Then Exit Sub

    Dim mbi As MEMORY_BASIC_INFORMATION
    Dim qSize As LongPtr
    Dim regionAlive As Boolean
    regionAlive = False

    qSize = VirtualQuery(prevBase, mbi, LenB(mbi))
    If qSize <> 0 Then
        regionAlive = (mbi.state = MEM_COMMIT) _
                      And (mbi.AllocationBase = prevBase) _
                      And IsProtectReadWritable(mbi.Protect)
    End If

    If Not regionAlive Then
        Sentinel_ClearPrevRegion
        Exit Sub
    End If

    ' 生存フラグを倒す(二重防御。通常はリセット時にダミーIUnknownのReleaseが倒し済み)
    MemLongPtr(prevBase + HDR_ALIVE_FLAG_OFFSET) = 0^

    ' ★旧領域はVirtualFreeしない(意図的なリーク、約112KB/回)★
    '   リセット等で状態が消えても、旧WebView2(ブラウザプロセス)は生き残り、旧領域のvtable/
    '   門番スタブを今後も呼び得る。解放すると、その呼び出しが解放済みメモリの実行となり
    '   Excelごと落ちる。残しておけば、生存フラグが倒れた門番がVBAを呼ばずに安全に戻す
    Debug.Print "WebView2Thunks.Sentinel: retired previous region " & prevBase & _
                " (生存フラグを倒し、解放せずに保持します)"

    Sentinel_ClearPrevRegion
End Sub

Private Function IsProtectReadWritable(ByVal prot As Long) As Boolean
    If (prot And &H100&) <> 0 Then Exit Function   ' PAGE_GUARD
    Dim base As Long
    base = prot And Not &H100& And Not &H200& And Not &H400&
    Select Case base
        Case PAGE_READWRITE, PAGE_EXECUTE_READWRITE
            IsProtectReadWritable = True
    End Select
End Function
