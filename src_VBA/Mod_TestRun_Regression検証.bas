Attribute VB_Name = "Mod_TestRun_Regression検証"
Option Explicit

' ==============================================================================
' ●【高精度タイマー用 API宣言】
' .. Win32 APIを使用してミリ秒未満（マイクロ秒単位）の処理時間を正確に測定する
' ==============================================================================
Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (lpPerformanceCount As Currency) As Long
Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (lpFrequency As Currency) As Long

' --- モジュールレベル変数 ---
Private freq As Currency             ' CPUの動作周波数 (タイマー精度)
    ' タイマー用変数 /※ Dim -> Private が基本/
    Dim startTime As Currency
    Dim endTime As Currency
    Dim elapsedTimeMs As Double

Private rpaEngine As Ps_Engine       ' RPA操作エンジン本体クラス

' --- API宣言 ---
Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)

' --- エンジンパス等の定数定義 ---
Private Const PS_ENGINE_LIB As String = "\Ps_Engine_Core_v304.ps1"
    Const cTimeout20    As Integer = 20 ' Psモジュール：デフォルト(15秒) /※ Private Const が基本/
    ' ※ 公開サイト（特に the-internet）が繋がりにくい場合があるため Wait-WebPageLoad のタイムアウトを指定する（通常は省略可）

' ==============================================================================
' ●【Debug.Print ログ出力プレフィックス規約】
' ・" !! " : 注意メッセージ・ブラウザ制限事項・スキップ通知
' ・" >> " : 処理の始まり・ステップ進行・処置の補足説明（サブ項目は " -> "）
' ・" ◆ " : 実行結果・取得データ・計測タイム・完了通知
' ==============================================================================

' ==============================================================================
'   RPAエンジン エッジケース／回帰テストスイート（Regression Test Suite）
' ==============================================================================
Sub Test_Run_Regression検証()

    Dim enginePath As String
    Dim sessionId As String
    Dim useCdpPort As Integer   ' 通信モードの設定 (0: 標準Nativeモード, 9222等: CDP高速通信モード)

    ' CPUのタイマー周波数を取得 (高精度計測の準備)
    QueryPerformanceFrequency freq
    
    ' --- 実行環境・セッションの初期化 ---
    enginePath = ThisWorkbook.Path & PS_ENGINE_LIB
    sessionId = "SESSION_" & Format(Now, "yyyyMMdd_HHmmss")

    ' ==========================================================================
    ' ●【通信モード (useCdpPort) の選択基準】
    ' ・標準モード (useCdpPort = 0)   : WebView2標準APIのみで稼働。ポート競合リスクがなく実務運用の基本とする。
    ' ・CDPモード  (useCdpPort = 9222): WebSocket通信を併用。DOMSnapshot取得やOS非依存のCDP直接入力が可能。
    ' ※ CDPモード起動時でも、万が一CDP通信が失敗した際は自動的に標準(Native)APIへフォールバックする。
    ' ==========================================================================
    Debug.Print " >> 通常の運用では標準モード(0)を推奨、テストではCDPポート番号(9222)を指定します。"
'''    useCdpPort = 0
    useCdpPort = 9222
    
    Set rpaEngine = New Ps_Engine
    
    ' --- PowerShellエンジンを起動 (Ps_Engine.StartEngine) ---
    ' 第1引数(sessionId)  : Logsフォルダ配下に作成されるセッション別サブフォルダ名
    ' 第2引数(enginePath) : Ps_Engine_Core のフルパス
    ' 第3引数(cdpPort)    : 0(標準) または 9222等の空きポート番号
    ' 第4引数(isDebugMode): True=実行コマンドとパラメータ詳細をイミディエイト(STDOUT)へ出力 / False=最小限のログのみ
    If Not rpaEngine.StartEngine(sessionId, enginePath, useCdpPort, True) Then
        MsgBox "RPAエンジンの起動に失敗しました。", vbCritical, "起動エラー"
        Exit Sub
    End If

    ' ==========================================================================
    ' --- テストシナリオの呼び出し ---
    ' ==========================================================================
    ' ブラウザ起動時に背面へ隠れたExcelを最前面に引き上げてダイアログを表示する (Ps_Bridge.bas)
    Call ForceFocusExcel

    Dim prompt As String
    Dim ans As String

    prompt = "パートを選んでください：" & vbCrLf & _
            " 起動する CDPモードに注意（B03-B05, D06-1, D07 はCDP専用）" & vbCrLf & _
            " 0. ** 全パート( エッジケース回帰 )一括テスト **" & vbCrLf & _
            " ---" & vbCrLf & _
            "91. [A01-A14] 通信基盤・例外パース・引数ガード・Cache・I/O・2MB超JSON" & vbCrLf & _
            "92. [B01-B12] 非同期耐性・CDP/Native制御・タブ同期・物理/UIA操作" & vbCrLf & _
            "93. [C01-C10] フォーム・テーブル・DOM属性・複合UI（完全ローカル）" & vbCrLf & _
            "94. [D01-D07] セレクタ安定性・XPath生成・SafeAction・DPR座標/Snapshot"
  
    ans = InputBox(prompt, "テストパート選択")
    
    If ans = "" Then
        MsgBox "キャンセルされました。", vbInformation
        GoTo CleanUp
    Else
        MsgBox "選択したテストパート: ( " & ans & " )", vbInformation
    End If

    ' 裏に隠れてしまったブラウザ（RPA Browser）を一番手前に呼び戻す
    On Error Resume Next
    AppActivate "RPA Browser"
    On Error GoTo ErrorHandler
    ' 画面の切り替えが完全に落ち着くまで1秒待つ
    Application.Wait Now + TimeValue("00:00:01")
    
    ' ==========================================================================
    ' ●【Set-EngineConfig (エンジン動作設定の動的変更)】
    ' ・EnableHighlight : True=XPath待機時(Wait-WebXPathElement)に対象要素を赤枠で800msハイライト表示する。
    '                     False=ハイライト処理をスキップし、本番運用時の処理速度を優先する。
    ' ※ Wait-WebXPathElement を内包する Invoke-WebXPathClick / Set-WebXPathTextInput / Get-WebXPathText でも有効。
    ' ==========================================================================
    rpaEngine.RunAction "Set-EngineConfig", CreateParams("EnableHighlight", True)

    ' ==========================================================================
    ' ●【Loop_TimeoutSec (VBA⇔PS間パイプ通信の最大待機秒数)】
    ' ・Ps_Engineクラスの初期値は30秒。PowerShell側コマンドの TimeoutSec よりも大きい値を設定し、
    '   PowerShell側が構造化エラー([ERROR])を返す前にVBA側が通信切断(Err 997)しないように保護する。
    ' ==========================================================================
    Debug.Print " ◆ SendAndReceive-タイムアウト(初期値) : " & rpaEngine.Loop_TimeoutSec & " 秒 -> 59 秒へ設定"
    rpaEngine.Loop_TimeoutSec = 59

    ' --- テスト実行 ---
    Select Case ans
        Case "0"
            If Not TEST_Part91() Then GoTo CleanUp
            Sleep 2000 ' テスト画面を目視する（以下、Sleepも同様、適時調整する）
            If Not TEST_Part92() Then GoTo CleanUp
            Sleep 2000
            If Not TEST_Part93() Then GoTo CleanUp
            Sleep 2000
            If Not TEST_Part94() Then GoTo CleanUp
        Case "91"
            If TEST_Part91() Then MsgBox "テストが終了しました。", vbInformation
            GoTo CleanUp
        Case "92"
            If TEST_Part92() Then MsgBox "テストが終了しました。", vbInformation
            GoTo CleanUp
        Case "93"
            If TEST_Part93() Then MsgBox "テストが終了しました。", vbInformation
            GoTo CleanUp
        Case "94"
            If TEST_Part94() Then MsgBox "テストが終了しました。", vbInformation
            GoTo CleanUp

        Case Else
            MsgBox "無効な入力です。", vbExclamation
            GoTo CleanUp
    End Select

    ' ==========================================================================
    Debug.Print "=== テスト完了 ==="
    MsgBox "テストが完了しました！" & vbCrLf & _
           "Logsフォルダに出力された証跡を確認してください。", vbInformation

CleanUp:
    ' 終了時は必ず CloseEngine を呼び出し、PowerShellプロセスとブラウザリソースを完全解放する
    If Not rpaEngine Is Nothing Then
        rpaEngine.CloseEngine
    End If
    Set rpaEngine = Nothing
    Application.StatusBar = False ' ステータスバーのリセット
    Exit Sub
    
ErrorHandler:
    If Err.Source = "PS_Engine" Then
        Dim rpaErr As RpaExceptionInfo
        rpaErr = ParseRpaError(Err.Description)
        
        Debug.Print "【実行中エラー】 関数: " & rpaErr.FunctionName & " / 種別: " & rpaErr.ErrorType
        Debug.Print " メッセージ: " & rpaErr.Message
        Debug.Print " 詳細(Details): " & rpaErr.Details
        
        MsgBox "RPAエンジン実行中にエラーが発生しました。" & vbCrLf & _
               "関数: " & rpaErr.FunctionName & vbCrLf & _
               "内容: " & rpaErr.Message, vbCritical, "RPAシステムエラー"
    Else
        Debug.Print "【VBAエラー】 (" & Err.Number & "): " & Err.Description
        MsgBox "VBAマクロエラー (" & Err.Number & "): " & Err.Description, vbCritical
    End If
    
    On Error Resume Next
    rpaEngine.RunAction "Export-WebScreenshot", CreateParams("Prefix", "Test_ErrorDump")
    Resume CleanUp
End Sub

' ==========================================================================
' ●【共通エラーハンドラ (サブプロシージャ用)】
' .. PowerShell側の New-EngineException が生成した1行エラー文字列を ParseRpaError で
' .. 「関数名(FunctionName)」「エラー種別(ErrorType: 全10種)」「メッセージ」「詳細(Details)」に
' .. 分解し、エラー発生時の画面スクリーンショットを自動保存する。
' ==========================================================================
Private Sub HandleError_Type1(ByVal procedureName As String)
    If Err.Source = "PS_Engine" Then
        Dim rpaErr As RpaExceptionInfo
        rpaErr = ParseRpaError(Err.Description)

        Debug.Print "【発生プロシージャ】: " & procedureName
        Debug.Print "【実行中エラー】 関数: " & rpaErr.FunctionName & " / 種別: " & rpaErr.ErrorType
        Debug.Print " メッセージ: " & rpaErr.Message
        Debug.Print " 詳細(Details): " & rpaErr.Details

        MsgBox "RPAエンジン実行中にエラーが発生しました。" & vbCrLf & _
               "箇所: " & procedureName & vbCrLf & _
               "関数: " & rpaErr.FunctionName & vbCrLf & _
               "内容: " & rpaErr.Message, vbCritical, "RPAシステムエラー"
    Else
        Debug.Print "【発生プロシージャ】: " & procedureName & " / VBAエラー(" & Err.Number & "): " & Err.Description
        MsgBox "VBAマクロエラー (" & Err.Number & "): " & Err.Description, vbCritical
    End If

    On Error Resume Next
    rpaEngine.RunAction "Export-WebScreenshot", CreateParams("Prefix", "Test_ErrorDump_" & procedureName)
End Sub

' ==============================================================================
' ● エッジケース・異常系検証1 (A01-A14)
' .. 通信基盤・例外パース・引数ガード・キャッシュ・ファイルI/O耐性（完全ローカル完結）
' ==============================================================================
Private Function TEST_Part91() As Boolean
    Debug.Print "=========================================================="
    Debug.Print "Part 91: エッジケース検証1 [A01-A14] 基盤・例外・引数・I/O・2MB超"
    Debug.Print "=========================================================="
    On Error GoTo ErrorHandler

    Dim result As String
    Dim targetUrl As String
    Dim sandboxPath As String
    Dim rpaErr As RpaExceptionInfo
    Dim rawErr As String
    Dim jsCode As String
    Dim missingFileUrl As String
    Dim fso As Object
    Dim dlDir As String, litSrcPath As String, litDstPath As String, litSrcUrl As String
    Dim litRes As String, litOutPath As String, litLogDir As String
    Dim fNo As Integer
    Dim memoRes As String, lockFilePath As String, lockFNo As Integer
    Dim lockErrNum As Long, lockErrSrc As String, lockErrDesc As String
    Dim htmlRes As String, htmlPath As String, htmlSize As Long

    sandboxPath = Replace(ThisWorkbook.Path & "\sandbox\", "\", "/")
    Set fso = CreateObject("Scripting.FileSystemObject")

    ' ==========================================================================
    ' 【検証 A01】List-Tabs のタブ1件時におけるJSON配列([{...}])アンラップ防止 (Core)
    ' ==========================================================================
    Debug.Print " >> [検証A01] List-Tabs (タブ1件時) のJSON配列形式を検証..."
    result = rpaEngine.RunAction("List-Tabs")
    If Left(Trim(result), 1) = "[" And Right(Trim(result), 1) = "]" Then
        Debug.Print " ◆ [OK] 検証A01: List-Tabs (タブ1件時) がJSON配列形式で返却されました: " & result
    Else
        Err.Raise 999, "TEST", "検証A01失敗: List-Tabs が配列形式ではありません: " & result
    End If

    ' ==========================================================================
    ' 【検証 A02】ParseRpaError の丸括弧ネスト Details 分離検証 (Ps_Bridge.bas)
    ' ==========================================================================
    Debug.Print " >> [検証A02] ParseRpaError の括弧ネスト分離を検証..."
    rawErr = "[Invoke-WebXPathClick] [未発見]: XPath要素のクリック実行に失敗しました (//a[contains(normalize-space(.),'079186.csv')])"
    rpaErr = ParseRpaError(rawErr)
    If rpaErr.Details = "//a[contains(normalize-space(.),'079186.csv')]" Then
        Debug.Print " ◆ [OK] 検証A02-1: 丸括弧を含むDetailsが正常に分離されました -> Details: " & rpaErr.Details
    Else
        Err.Raise 999, "TEST", "検証A02-1失敗: ParseRpaErrorのDetails分離失敗: " & rpaErr.Details
    End If

    ' メッセージ本文内にも括弧が含まれる複合ケースの分離検証
    rawErr = "[Wait-WebNetworkIdle] [Timeout]: 非同期通信(Ajax/Fetch)が静止しませんでした (Timeout: 10s)"
    rpaErr = ParseRpaError(rawErr)
    If rpaErr.Message = "非同期通信(Ajax/Fetch)が静止しませんでした" And rpaErr.Details = "Timeout: 10s" Then
        Debug.Print " ◆ [OK] 検証A02-2: 本文内括弧＋Details括弧が正確に分離されました -> Msg: " & rpaErr.Message & " / Details: " & rpaErr.Details
    Else
        Err.Raise 999, "TEST", "検証A02-2失敗: ParseRpaErrorの複合括弧分離失敗: Msg=" & rpaErr.Message & " / Details=" & rpaErr.Details
    End If

    ' ==========================================================================
    ' 【検証 A03】Clear-WebCache (CacheOnly / All) の実動作確認 (Lib-WebView2_Init)
    ' .. Enum修正 (CacheStorage / DiskCache) 後に型エラーなく完了することを確認
    ' ==========================================================================
    Debug.Print " >> [検証A03] Clear-WebCache (CacheOnly / All) を検証..."
    result = rpaEngine.RunAction("Clear-WebCache", CreateParams("Mode", "CacheOnly"))
    If result <> "SUCCESS" Then Err.Raise 999, "TEST", "検証A03-1失敗: Clear-WebCache(CacheOnly)失敗: " & result
    Debug.Print " ◆ [OK] 検証A03-1: Clear-WebCache (CacheOnly) -> " & result

    result = rpaEngine.RunAction("Clear-WebCache", CreateParams("Mode", "All"))
    If result <> "SUCCESS" Then Err.Raise 999, "TEST", "検証A03-2失敗: Clear-WebCache(All)失敗: " & result
    Debug.Print " ◆ [OK] 検証A03-2: Clear-WebCache (All) -> " & result

    ' ==========================================================================
    ' 【検証 A04】Clear-WebCache の ValidateSet 引数検証 (Lib-WebView2_Init)
    ' .. 不正な Mode 指定時に CacheOnly へ素通りせず [引数エラー] で弾かれることを確認
    ' ==========================================================================
    Debug.Print " >> [検証A04] Clear-WebCache の不正 Mode ガードを検証..."
    On Error Resume Next
    Err.Clear
    rpaEngine.RunAction "Clear-WebCache", CreateParams("Mode", "InvalidModeTest")
    If Err.Number <> 0 And Err.Source = "PS_Engine" Then
        rpaErr = ParseRpaError(Err.Description)
        Err.Clear
        On Error GoTo ErrorHandler
        If rpaErr.FunctionName = "Clear-WebCache" And rpaErr.ErrorType = "引数エラー" Then
            Debug.Print " ◆ [OK] 検証A04: 不正Mode指定が [引数エラー] として正常に拒否されました (" & rpaErr.FunctionName & ")"
        Else
            Err.Raise 999, "TEST", "検証A04失敗 (想定外のエラー形式): Func=" & rpaErr.FunctionName & " / Type=" & rpaErr.ErrorType
        End If
    Else
        On Error GoTo ErrorHandler
        Err.Raise 999, "TEST", "検証A04失敗: 不正Modeが拒否されませんでした"
    End If

    ' ==========================================================================
    ' 【検証 A05】Invoke-UiaAction の Name/AutomationId 未指定時 引数エラー検知 (Lib-DesktopUIA)
    ' ==========================================================================
    Debug.Print " >> [検証A05] Invoke-UiaAction の未指定引数ガードを検証..."
    On Error Resume Next
    Err.Clear
    rpaEngine.RunAction "Invoke-UiaAction", CreateParams("Action", "Click", "Name", "")
    If Err.Number <> 0 And Err.Source = "PS_Engine" Then
        rpaErr = ParseRpaError(Err.Description)
        Err.Clear
        On Error GoTo ErrorHandler
        If rpaErr.ErrorType = "引数エラー" Then
            Debug.Print " ◆ [OK] 検証A05: 未指定時に [引数エラー] を正常送出 (" & rpaErr.Message & ")"
        Else
            Err.Raise 999, "TEST", "検証A05失敗 (想定外のエラー種別): " & rpaErr.ErrorType
        End If
    Else
        On Error GoTo ErrorHandler
        Err.Raise 999, "TEST", "検証A05失敗: 引数エラーが発生しませんでした"
    End If

    ' ==========================================================================
    ' 【検証 A06】Switch-AppWindow の空文字・空白引数ガード (Lib-DesktopUIA)
    ' .. Name="" / "   " 指定時に無関係ウィンドウを前面化せず [引数エラー] が返ることを確認
    ' ==========================================================================
    Debug.Print " >> [検証A06] Switch-AppWindow の空文字・空白ガードを検証..."
    On Error Resume Next
    Err.Clear
    rpaEngine.RunAction "Switch-AppWindow", CreateParams("Name", "")
    If Err.Number <> 0 And Err.Source = "PS_Engine" Then
        rpaErr = ParseRpaError(Err.Description)
        Err.Clear
        On Error GoTo ErrorHandler
        If rpaErr.FunctionName <> "Switch-AppWindow" Or rpaErr.ErrorType <> "引数エラー" Then
            Err.Raise 999, "TEST", "検証A06-1失敗 (想定外エラー): Func=" & rpaErr.FunctionName & " / Type=" & rpaErr.ErrorType
        End If
    Else
        On Error GoTo ErrorHandler
        Err.Raise 999, "TEST", "検証A06-1失敗: 空文字指定が拒否されませんでした"
    End If

    On Error Resume Next
    Err.Clear
    rpaEngine.RunAction "Switch-AppWindow", CreateParams("Name", "   ")
    If Err.Number <> 0 And Err.Source = "PS_Engine" Then
        rpaErr = ParseRpaError(Err.Description)
        Err.Clear
        On Error GoTo ErrorHandler
        If rpaErr.FunctionName <> "Switch-AppWindow" Or rpaErr.ErrorType <> "引数エラー" Then
            Err.Raise 999, "TEST", "検証A06-2失敗 (想定外エラー): Func=" & rpaErr.FunctionName & " / Type=" & rpaErr.ErrorType
        End If
    Else
        On Error GoTo ErrorHandler
        Err.Raise 999, "TEST", "検証A06-2失敗: 空白のみ指定が拒否されませんでした"
    End If
    Debug.Print " ◆ [OK] 検証A06: Switch-AppWindow の空文字・空白指定が [引数エラー] として正常拒否されました"

    ' ==========================================================================
    ' 【検証 A07】Test-SelectorStability の必須引数ガード (Lib-WebDebug)
    ' .. Selector 未指定時に [引数エラー] が返ることを確認
    ' ==========================================================================
    Debug.Print " >> [検証A07] Test-SelectorStability の必須引数ガードを検証..."
    On Error Resume Next
    Err.Clear
    rpaEngine.RunAction "Test-SelectorStability", CreateParams("Repeat", 1)
    If Err.Number <> 0 And Err.Source = "PS_Engine" Then
        rpaErr = ParseRpaError(Err.Description)
        Err.Clear
        On Error GoTo ErrorHandler
        If rpaErr.FunctionName = "Test-SelectorStability" And rpaErr.ErrorType = "引数エラー" Then
            Debug.Print " ◆ [OK] 検証A07: Selector 未指定が [引数エラー] として正常拒否されました"
        Else
            Err.Raise 999, "TEST", "検証A07失敗 (想定外エラー): Func=" & rpaErr.FunctionName & " / Type=" & rpaErr.ErrorType
        End If
    Else
        On Error GoTo ErrorHandler
        Err.Raise 999, "TEST", "検証A07失敗: Selector 未指定が拒否されませんでした"
    End If

    ' ==========================================================================
    ' 【検証 A08】Invoke-WebFetchDownload の file:// 不在ファイル即時エラー (Lib-WebAction2)
    ' .. 存在しないローカルファイル指定時に即座に [ファイルエラー] が返ることを確認
    ' ==========================================================================
    Debug.Print " >> [検証A08] Invoke-WebFetchDownload の file:// 不在エラーを検証..."
    missingFileUrl = "file:///" & sandboxPath & "not_exist_regression_99999.pdf"
    On Error Resume Next
    Err.Clear
    rpaEngine.RunAction "Invoke-WebFetchDownload", CreateParams("TargetUrl", missingFileUrl)
    If Err.Number <> 0 And Err.Source = "PS_Engine" Then
        rpaErr = ParseRpaError(Err.Description)
        Err.Clear
        On Error GoTo ErrorHandler
        If rpaErr.FunctionName = "Invoke-WebFetchDownload" And rpaErr.ErrorType = "ファイルエラー" Then
            Debug.Print " ◆ [OK] 検証A08: file:// 不在ファイルが即座に [ファイルエラー] で遮断されました"
        Else
            Err.Raise 999, "TEST", "検証A08失敗 (想定外エラー): Func=" & rpaErr.FunctionName & " / Type=" & rpaErr.ErrorType
        End If
    Else
        On Error GoTo ErrorHandler
        Err.Raise 999, "TEST", "検証A08失敗: file:// 不在ファイルで例外が発生しませんでした"
    End If

    ' ==========================================================================
    ' 【検証 A09】Write-DebugTextFile のファイルロック時エラー検知 (-ErrorAction Stop) (Lib-WebDebug)
    ' .. 出力先ファイルが排他ロック中の場合に [OK] を誤返却せず [ファイルエラー] を送出することを確認
    ' ==========================================================================
    Debug.Print " >> [検証A09] Write-DebugTextFile の排他ロック時 [ファイルエラー] 検知を検証..."
    memoRes = rpaEngine.RunAction("Write-DebugTextFile", CreateParams("Text", "LOCK_TEST_INIT", "FileName", "LockTest_Regression.txt"))
    lockFilePath = ""
    If InStr(memoRes, ": ") > 0 Then lockFilePath = Trim$(Mid$(memoRes, InStr(memoRes, ": ") + 2))
    If lockFilePath = "" Or Not fso.FileExists(lockFilePath) Then
        Err.Raise 999, "TEST", "検証A09失敗: ロック対象ファイルのパス取得に失敗しました (" & memoRes & ")"
    End If

    lockFNo = FreeFile
    Open lockFilePath For Binary Access Read Write Lock Read Write As #lockFNo
    On Error Resume Next
    Err.Clear
    rpaEngine.RunAction "Write-DebugTextFile", CreateParams("Text", "LOCK_TEST_BLOCKED", "FileName", "LockTest_Regression.txt")
    lockErrNum = Err.Number
    lockErrSrc = Err.Source
    lockErrDesc = Err.Description
    Err.Clear
    Close #lockFNo
    On Error GoTo ErrorHandler

    If lockErrNum <> 0 And lockErrSrc = "PS_Engine" Then
        rpaErr = ParseRpaError(lockErrDesc)
        If rpaErr.FunctionName = "Write-DebugTextFile" And rpaErr.ErrorType = "ファイルエラー" Then
            Debug.Print " ◆ [OK] 検証A09: ロック中ファイルへの書き込み失敗を [ファイルエラー] として正確に検知しました"
        Else
            Err.Raise 999, "TEST", "検証A09失敗 (想定外エラー): Func=" & rpaErr.FunctionName & " / Type=" & rpaErr.ErrorType
        End If
    Else
        Err.Raise 999, "TEST", "検証A09失敗: ロック中ファイル書き込みがエラーにならず素通りしました"
    End If

    ' --- A10-A12 用のローカルページへ1回のみ遷移 ---
    targetUrl = "file:///" & sandboxPath & "15_batch_form_and_paged_table.html"
    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
    rpaEngine.RunAction "Wait-WebPageLoad"

    ' ==========================================================================
    ' 【検証 A10】角括弧 [ ] 含有パスに対する -LiteralPath 耐性 (Action2 / Debug / CustomUI)
    ' .. Invoke-WebFetchDownload (file://) と Wait-FileDownload が角括弧付きファイル名を
    ' .. ワイルドカード誤解釈せず正常処理できることを確認
    ' .. 併せて Debug / CustomUI の出力系コマンドレット (Out-File / Export-Csv / Set-Content) も検証
    ' ==========================================================================
    Debug.Print " >> [検証A10] 角括弧含有パスに対する -LiteralPath 耐性を検証..."
    dlDir = ThisWorkbook.Path & "\RPA_Downloads"
    If Not fso.FolderExists(dlDir) Then fso.CreateFolder dlDir
    litSrcPath = dlDir & "\[2026]literal_src.txt"
    litDstPath = dlDir & "\[2026]literal_dst.txt"
    If fso.FileExists(litSrcPath) Then fso.DeleteFile litSrcPath, True
    If fso.FileExists(litDstPath) Then fso.DeleteFile litDstPath, True

    fNo = FreeFile
    Open litSrcPath For Output As #fNo
    Print #fNo, "LITERAL_PATH_REGRESSION_OK"
    Close #fNo

    litSrcUrl = "file:///" & Replace(litSrcPath, "\", "/")
    rpaEngine.RunAction "Enable-SilentDownload", CreateParams("DownloadDirectory", dlDir, "FileName", "[2026]literal_dst.txt")
    rpaEngine.RunAction "Invoke-WebFetchDownload", CreateParams("TargetUrl", litSrcUrl)
    result = rpaEngine.RunAction("Wait-FileDownload", CreateParams("FilePath", litDstPath, "TimeoutSec", 10))

    If Not fso.FileExists(litDstPath) Then
        Err.Raise 999, "TEST", "検証A10失敗: 角括弧付きダウンロードファイルが見つかりません (" & litDstPath & ")"
    End If
    On Error Resume Next
    fso.DeleteFile litSrcPath, True
    fso.DeleteFile litDstPath, True
    Err.Clear
    On Error GoTo ErrorHandler
    Debug.Print " ◆ [OK] 検証A10-1: 角括弧 [ ] を含むローカル取得およびDL完了待機に成功しました"

    ' (A10-2a) Out-File -LiteralPath 検証 (Lib-WebDebug: Write-DebugTextFile)
    litRes = rpaEngine.RunAction("Write-DebugTextFile", CreateParams("Text", "LITERAL_MEMO_OK", "FileName", "[2026]literal_memo.txt"))
    litOutPath = ""
    If InStr(litRes, ": ") > 0 Then litOutPath = Trim$(Mid$(litRes, InStr(litRes, ": ") + 2))
    If litOutPath = "" Or Not fso.FileExists(litOutPath) Then
        Err.Raise 999, "TEST", "検証A10-2a失敗: 角括弧付きデバッグメモの出力が確認できません (" & litRes & ")"
    End If
    litLogDir = fso.GetParentFolderName(litOutPath)

    ' (A10-2b) Export-Csv -LiteralPath 検証 (Lib-WebDebug: Export-WebElementsToCsv)
    litRes = rpaEngine.RunAction("Export-WebElementsToCsv", CreateParams("FileName", "[2026]literal_el.csv", "Limit", 20))
    litOutPath = ""
    If InStr(litRes, ": ") > 0 Then litOutPath = Trim$(Mid$(litRes, InStr(litRes, ": ") + 2))
    If litOutPath = "" Or Not fso.FileExists(litOutPath) Then
        Err.Raise 999, "TEST", "検証A10-2b失敗: 角括弧付き要素CSVの出力が確認できません (" & litRes & ")"
    End If

    ' (A10-2c) Out-File -LiteralPath 検証 (Lib-WebCustomUI: Export-WebPagedTableToCsv)
    rpaEngine.RunAction "Export-WebPagedTableToCsv", CreateParams( _
        "Selector", "#tblPagedExpense", _
        "NextButtonSelector", "#btnNextPage", _
        "FileName", "[2026]literal_paged.csv", _
        "MaxPages", 1)
    litOutPath = litLogDir & "\[2026]literal_paged.csv"
    If Not fso.FileExists(litOutPath) Then
        Err.Raise 999, "TEST", "検証A10-2c失敗: 角括弧付き複数ページCSVの出力が確認できません (" & litOutPath & ")"
    End If

    ' (A10-2d) Set-Content -LiteralPath 検証 (Lib-WebDebug: Export-WebLayoutDump ※CDP有効時のみ)
    On Error Resume Next
    Err.Clear
    litRes = rpaEngine.RunAction("Export-WebLayoutDump", CreateParams("Prefix", "[2026]literal_layout"))
    If Err.Number <> 0 Then
        If InStr(Err.Description, "CDP無効モード") > 0 Then
            Debug.Print " !! [スキップ] 検証A10-2d: CDP無効モードのため LayoutDump 検証をスキップ"
            Err.Clear
        Else
            Dim litErrDesc As String: litErrDesc = Err.Description
            Err.Clear
            On Error GoTo ErrorHandler
            Err.Raise 999, "TEST", "検証A10-2d失敗: 角括弧付きLayoutDump出力エラー (" & litErrDesc & ")"
        End If
    Else
        On Error GoTo ErrorHandler
        litOutPath = ""
        If InStr(litRes, ": ") > 0 Then litOutPath = Trim$(Mid$(litRes, InStr(litRes, ": ") + 2))
        If litOutPath = "" Or Not fso.FileExists(litOutPath) Then
            Err.Raise 999, "TEST", "検証A10-2d失敗: 角括弧付きLayoutDumpの出力が確認できません (" & litRes & ")"
        End If
    End If
    On Error GoTo ErrorHandler
    Set fso = Nothing
    Debug.Print " ◆ [OK] 検証A10-2: 角括弧 [ ] を含む出力系4種 (Out-File / Export-Csv / Set-Content) の保存を確認しました"

    ' ==========================================================================
    ' 【検証 A11】Wait-Condition の -CallerFunc 伝播検証 (Core)
    ' .. タイムアウト例外の FunctionName に呼び出し元関数名(Wait-WebElement)が伝播されることを確認
    ' ==========================================================================
    Debug.Print " >> [検証A11] Wait-Condition の -CallerFunc 伝播を検証..."
    On Error Resume Next
    Err.Clear
    rpaEngine.RunAction "Wait-WebElement", CreateParams("Selector", "#not_exist_test", "TimeoutSec", 1)
    If Err.Number <> 0 And Err.Source = "PS_Engine" Then
        rpaErr = ParseRpaError(Err.Description)
        Err.Clear
        On Error GoTo ErrorHandler
        If rpaErr.FunctionName = "Wait-WebElement" And rpaErr.ErrorType = "Timeout" Then
            Debug.Print " ◆ [OK] 検証A11: CallerFuncが正常に伝播されました -> 関数: " & rpaErr.FunctionName & " / 種別: " & rpaErr.ErrorType
        Else
            Err.Raise 999, "TEST", "検証A11失敗 (CallerFunc不一致): " & rpaErr.FunctionName
        End If
    Else
        On Error GoTo ErrorHandler
        Err.Raise 999, "TEST", "検証A11失敗: タイムアウト例外が発生しませんでした"
    End If

    ' ==========================================================================
    ' 【検証 A12】Invoke-WebScript の JSエラー即時送出 (Native無駄フォールバック抑止) (Core)
    ' .. 意図的なJS例外が [JSエラー] として即返却され、後続の通常コマンドも壊れず動くことを確認
    ' ==========================================================================
    Debug.Print " >> [検証A12] Invoke-WebScript の JSエラー即時送出とセッション継続性を検証..."
    On Error Resume Next
    Err.Clear
    QueryPerformanceCounter startTime
    ' ブラウザ側で意図的に Error をスローし、Nativeへ無駄フォールバックせず [JSエラー] で即復帰することを確認するJS
    jsCode = "throw new Error('INTENTIONAL_JS_ERR');"
    rpaEngine.RunAction "Invoke-WebScript", CreateParams("Js", jsCode)
    QueryPerformanceCounter endTime
    elapsedTimeMs = (endTime - startTime) / freq * 1000

    If Err.Number <> 0 And Err.Source = "PS_Engine" Then
        rpaErr = ParseRpaError(Err.Description)
        Err.Clear
        On Error GoTo ErrorHandler
        If rpaErr.ErrorType = "JSエラー" And InStr(rpaErr.Message, "INTENTIONAL_JS_ERR") > 0 Then
            Debug.Print " ◆ [OK] 検証A12-1: JSエラーを即時捕捉 (" & Format(elapsedTimeMs, "0.00") & " ms / Func=" & rpaErr.FunctionName & ")"
        Else
            Err.Raise 999, "TEST", "検証A12-1失敗 (想定外のエラー種別): " & rpaErr.ErrorType & " / " & rpaErr.Message
        End If
    Else
        On Error GoTo ErrorHandler
        Err.Raise 999, "TEST", "検証A12-1失敗: 意図したJSエラーが発生しませんでした"
    End If

    ' 直後に通常コマンドが問題なく通ることを確認する
    result = rpaEngine.RunAction("Get-WebTitle")
    Debug.Print " ◆ [OK] 検証A12-2: JSエラー後のセッション継続確認 (Title: " & result & ")"
    
    ' ==========================================================================
    ' 【検証 A13】Invoke-UiaAction の不正 Mode 指定ガード (ValidateSet) (Lib-DesktopUIA)
    ' ==========================================================================
    Debug.Print " >> [検証A13] Invoke-UiaAction の不正 Mode 指定ガードを検証..."
    On Error Resume Next
    Err.Clear
    rpaEngine.RunAction "Invoke-UiaAction", CreateParams("Action", "Click", "Name", "キャンセル", "Mode", "InvalidModeTest", "TimeoutSec", 1)
    If Err.Number <> 0 And Err.Source = "PS_Engine" Then
        rpaErr = ParseRpaError(Err.Description)
        Err.Clear
        On Error GoTo ErrorHandler
        If rpaErr.FunctionName = "Invoke-UiaAction" And rpaErr.ErrorType = "引数エラー" Then
            Debug.Print " ◆ [OK] 検証A13: 不正Mode指定が [引数エラー] として正常に拒否されました"
        Else
            Err.Raise 999, "TEST", "検証A13失敗 (想定外エラー): Func=" & rpaErr.FunctionName & " / Type=" & rpaErr.ErrorType
        End If
    Else
        On Error GoTo ErrorHandler
        Err.Raise 999, "TEST", "検証A13失敗: 不正Mode指定が拒否されませんでした"
    End If

    ' ==========================================================================
    ' 【検証 A14】ConvertFrom-JsonSafe の 2MB上限超過デコード検証 (Core / CDP / Native)
    ' .. 約2.1MBのDOM要素を生成して Export-WebHtml を実行し、PS 5.1 の ConvertFrom-Json 2MB上限を
    ' .. 超過しても JavaScriptSerializer 経由で正常デコード・保存できることを確認
    ' ==========================================================================
    Debug.Print " >> [検証A14] ConvertFrom-JsonSafe の 2MB超JSON応答デコードを検証..."
    ' 非表示のdivに約2.1MB(2,100,000文字)の文字列を配置し、Export-WebHtmlの応答JSONを2MB超にするJS
    jsCode = ""
    jsCode = jsCode & "const d = document.createElement('div');" & vbLf                                 ' 1. 一時的なdiv要素を作成
    jsCode = jsCode & "d.id = 'tmp_2mb_payload';" & vbLf                                                ' 2. 後始末用のIDを付与
    jsCode = jsCode & "d.style.display = 'none';" & vbLf                                                ' 3. 画面レイアウトに影響しないよう非表示に設定
    jsCode = jsCode & "d.textContent = 'A'.repeat(2100000);" & vbLf                                     ' 4. PS 5.1の2MB上限を超える約2.1MBの文字列を格納
    jsCode = jsCode & "document.body.appendChild(d);" & vbLf                                            ' 5. DOM末尾へ追加してHTML出力対象に含める
    jsCode = jsCode & "return String(d.textContent.length);"                                            ' 6. 格納した文字数を返却して準備完了を確認
    result = rpaEngine.RunAction("Invoke-WebScript", CreateParams("Js", jsCode))

    QueryPerformanceCounter startTime
    htmlRes = rpaEngine.RunAction("Export-WebHtml", CreateParams("Prefix", "Test_2MB_Html"))
    QueryPerformanceCounter endTime
    elapsedTimeMs = (endTime - startTime) / freq * 1000

    ' 後続処理へ影響しないよう2.1MBの一時DOM要素を即削除する
    rpaEngine.RunAction "Invoke-WebScript", CreateParams("Js", "const d = document.getElementById('tmp_2mb_payload'); if (d) d.remove(); return true;")

    htmlPath = ""
    If InStr(htmlRes, ": ") > 0 Then htmlPath = Trim$(Mid$(htmlRes, InStr(htmlRes, ": ") + 2))
    If htmlPath = "" Or Dir(htmlPath) = "" Then
        Err.Raise 999, "TEST", "検証A14失敗: 2MB超HTML出力ファイルが見つかりません (" & htmlRes & ")"
    End If
    htmlSize = FileLen(htmlPath)
    If htmlSize < 2100000 Then
        Err.Raise 999, "TEST", "検証A14失敗: 出力HTMLサイズが不足しています (" & htmlSize & " bytes)"
    End If
    Debug.Print " ◆ [OK] 検証A14: 2MB超JSONデコード＆HTML保存成功 (" & Format(htmlSize, "#,##0") & " bytes / " & Format(elapsedTimeMs, "0.00") & " ms)"

    TEST_Part91 = True
    Exit Function
ErrorHandler:
    Set fso = Nothing
    ' --- 共通エラー処理(現在のプロシージャ名) ---
    Call HandleError_Type1("TEST_Part91")
    TEST_Part91 = False
End Function

' ==============================================================================
' ● エッジケース・異常系検証2 (B01-B12)
' .. 非同期耐性・CDP/Native制御・タブ同期・物理フォールバック・デスクトップUIA操作
' ==============================================================================
Private Function TEST_Part92() As Boolean
    Debug.Print "=========================================================="
    Debug.Print "Part 92: エッジケース検証2 [B01-B12] 非同期・CDP・タブ・UIA"
    Debug.Print "=========================================================="
    On Error GoTo ErrorHandler

    Dim result As String
    Dim targetUrl As String
    Dim sandboxPath As String
    Dim rpaErr As RpaExceptionInfo
    Dim jsCode As String
    Dim isCdpEnabled As Boolean
    Dim evtJson As String
    Dim cdpQueryUrl As String
    Dim jsGetAddBtnBox As String
    Dim bboxJson As String
    Dim btnCount As String
    Dim sizeBefore As String, sizeAfter As String
    Dim q As String
    Dim ovDir As String, ovPath As String, ovFNo As Integer
    Dim notepadPid As Double
    Dim ovErrNum As Long, ovErrSrc As String, ovErrDesc As String

    ' CDP有効/無効モードの事前判定（標準モード起動時は検証B03-B05をスキップする）
    On Error Resume Next
    result = rpaEngine.RunAction("Invoke-CdpCommand", CreateParams("Method", "Browser.getVersion"))
    isCdpEnabled = (Err.Number = 0)
    Err.Clear
    On Error GoTo ErrorHandler

    sandboxPath = Replace(ThisWorkbook.Path & "\sandbox\", "\", "/")
    targetUrl = "file:///" & sandboxPath & "14_dialog_key_netidle.html"
    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
    rpaEngine.RunAction "Wait-WebPageLoad"

    ' ==========================================================================
    ' 【検証 B01】_rpaNetTracker 同期例外発生時のカウンタ滞留防止 (Lib-WebJS / Lib-WebAction1)
    ' .. open()未実施の XHR.send() で同期例外を起こしても active/netActive が 0 に戻り
    ' .. Wait-WebNetworkIdle が詰まらないことを確認
    ' ==========================================================================
    Debug.Print " >> [検証B01] _rpaNetTracker 同期例外耐性を検証..."
    ' open()未実行のまま XHR.send() を呼んで同期例外を発生させ、トラッカーのカウンタが 0 に戻るか検証するJS
    jsCode = ""
    jsCode = jsCode & "let threw = false;" & vbLf                                                       ' 1. 同期例外の発生有無フラグを初期化
    jsCode = jsCode & "try {" & vbLf
    jsCode = jsCode & "  const x = new XMLHttpRequest();" & vbLf                                        ' 2. open()を呼ばずにXHRインスタンスを生成
    jsCode = jsCode & "  x.send();" & vbLf                                                              ' 3. 意図的に同期例外(InvalidStateError)を発生させる
    jsCode = jsCode & "} catch (e) {" & vbLf
    jsCode = jsCode & "  threw = true;" & vbLf                                                          ' 4. 例外捕捉を記録
    jsCode = jsCode & "}" & vbLf
    jsCode = jsCode & "const t = window._rpaNetTracker;" & vbLf                                         ' 5. 現在の非同期通信カウンタを参照
    jsCode = jsCode & "return JSON.stringify({ threw: threw, active: t.active, netActive: t.netActive });"
    result = rpaEngine.RunAction("Invoke-WebScript", CreateParams("Js", jsCode))
    Debug.Print " -> XHR同期例外後のトラッカー状態: " & result

    If InStr(result, """threw"":true") = 0 Or InStr(result, """active"":0") = 0 Or InStr(result, """netActive"":0") = 0 Then
        Err.Raise 999, "TEST", "検証B01失敗: _rpaNetTrackerカウンタが0に戻っていません: " & result
    End If

    QueryPerformanceCounter startTime
    result = rpaEngine.RunAction("Wait-WebNetworkIdle", CreateParams("IdleTimeMs", 300, "TimeoutSec", 5))
    QueryPerformanceCounter endTime
    elapsedTimeMs = (endTime - startTime) / freq * 1000
    Debug.Print " ◆ [OK] 検証B01: 同期例外後も NetworkIdle が正常復帰 (" & Format(elapsedTimeMs, "0.00") & " ms / " & result & ")"

    ' ==========================================================================
    ' 【検証 B02】Invoke-WebView2NativeScript の TimeoutSec タイムアウト保護 (Lib-WebView2_Native)
    ' .. 1.6秒の同期ビジーループに TimeoutSec=1, Retries=1 を指定し [Timeout] 検知と復帰を確認
    ' ==========================================================================
    Debug.Print " >> [検証B02] Invoke-WebView2NativeScript のタイムアウト保護を検証..."
    On Error Resume Next
    Err.Clear
    QueryPerformanceCounter startTime
    ' TimeoutSec(1秒)を超える約1.6秒の同期ビジーループを走らせ、ExecuteScriptAsync のタイムアウト保護を発動させるJS
    jsCode = ""
    jsCode = jsCode & "const start = performance.now();" & vbLf                                         ' 1. 開始時刻(ms)を記録
    jsCode = jsCode & "while (performance.now() - start < 1600) {}" & vbLf                              ' 2. 1.6秒間メインスレッドを占有して応答を遅延させる
    jsCode = jsCode & "return true;"
    rpaEngine.RunAction "Invoke-WebView2NativeScript", CreateParams( _
        "Js", jsCode, _
        "Retries", 1, _
        "TimeoutSec", 1)
    QueryPerformanceCounter endTime
    elapsedTimeMs = (endTime - startTime) / freq * 1000

    If Err.Number <> 0 And Err.Source = "PS_Engine" Then
        rpaErr = ParseRpaError(Err.Description)
        Err.Clear
        On Error GoTo ErrorHandler
        If rpaErr.ErrorType = "Timeout" And rpaErr.FunctionName = "Invoke-WebView2NativeScript" Then
            Debug.Print " ◆ [OK] 検証B02-1: Native実行タイムアウトを正常検知 (" & Format(elapsedTimeMs, "0.00") & " ms)"
        Else
            Err.Raise 999, "TEST", "検証B02-1失敗 (想定外のエラー種別): " & rpaErr.ErrorType & " / " & rpaErr.Message
        End If
    Else
        On Error GoTo ErrorHandler
        Debug.Print " -> [診断] 検証B02 実測時間(ms): " & Format(elapsedTimeMs, "0.00")
        Err.Raise 999, "TEST", "検証B02-1失敗: Nativeタイムアウト例外が発生しませんでした"
    End If

    ' ブラウザ側の1.6秒ループ終了を待って、後続操作が正常復帰することを確認する
    Sleep 1000
    result = rpaEngine.RunAction("Get-WebTitle")
    Debug.Print " ◆ [OK] 検証B02-2: タイムアウト後の正常復帰確認 (Title: " & result & ")"

    ' ==========================================================================
    ' 【検証 B03】MemoryStream 一括デコードによる16KB超マルチバイトUTF-8長文通信 (Lib-WebCDP)
    ' .. 30KB超の日本語文字列をCDP経由で返却し、チャンク境界の文字化けが無いことを確認
    ' ==========================================================================
    Debug.Print " >> [検証B03] CDP 16KB超マルチバイトUTF-8長文受信を検証..."
    If isCdpEnabled Then
        ' 10文字(UTF-8で30バイト)×1000回 = 30KB超の日本語文字列を生成して返却するJS
        jsCode = "return 'あいうえお漢字テスト'.repeat(1000);"
        result = rpaEngine.RunAction("Invoke-CdpScript", CreateParams("Js", jsCode))
        If Len(result) = 10000 And InStr(result, "あいうえお漢字テスト") > 0 Then
            Debug.Print " ◆ [OK] 検証B03: 16KB超のUTF-8マルチバイト文字列が文字化けせず受信できました (文字数: " & Len(result) & ")"
        Else
            Err.Raise 999, "TEST", "検証B03失敗: マルチバイト長文受信に不整合があります (文字数: " & Len(result) & ")"
        End If
    Else
        Debug.Print " !! [スキップ] 検証B03: CDP無効モードのためスキップ"
    End If

    ' ==========================================================================
    ' 【検証 B04】Set-CdpNativeTextInput 空文字クリア時のイベント補完発火 (Lib-WebCDP)
    ' .. Value="" 指定時に値クリアとともに input / change イベントが発火することを確認
    ' ==========================================================================
    Debug.Print " >> [検証B04] Set-CdpNativeTextInput 空文字クリア時のイベント発火を検証..."
    If isCdpEnabled Then
        targetUrl = "file:///" & sandboxPath & "15_batch_form_and_paged_table.html"
        rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
        rpaEngine.RunAction "Wait-WebPageLoad"

        ' 対象入力欄へ初期値をセットし、空文字クリア時の input / change 発火回数を計測するリスナーを仕込むJS
        jsCode = ""
        jsCode = jsCode & "const el = document.getElementById('txtBatchNote');" & vbLf                  ' 1. 対象のテキスト入力欄を取得
        jsCode = jsCode & "el.value = 'CDP_CLEAR_BEFORE';" & vbLf                                       ' 2. クリア前のテスト初期値を設定
        jsCode = jsCode & "window._cdpClrEvt = { inp: 0, chg: 0 };" & vbLf                              ' 3. input / change 発火回数カウンタを初期化
        jsCode = jsCode & "el.addEventListener('input',  () => { window._cdpClrEvt.inp++; });" & vbLf   ' 4. input 発火のたびにカウントアップ
        jsCode = jsCode & "el.addEventListener('change', () => { window._cdpClrEvt.chg++; });" & vbLf   ' 5. change 発火のたびにカウントアップ
        jsCode = jsCode & "return true;"
        rpaEngine.RunAction "Invoke-WebScript", CreateParams("Js", jsCode)

        rpaEngine.RunAction "Set-CdpNativeTextInput", CreateParams("Selector", "#txtBatchNote", "Value", "")
        result = rpaEngine.RunAction("Get-WebText", CreateParams("Selector", "#txtBatchNote"))
        ' 記録された input / change 発火回数オブジェクトをJSON文字列で読み取る
        evtJson = rpaEngine.RunAction("Invoke-WebScript", CreateParams("Js", "return JSON.stringify(window._cdpClrEvt);"))
        If result <> "" Or InStr(evtJson, """inp"":1") = 0 Or InStr(evtJson, """chg"":1") = 0 Then
            Err.Raise 999, "TEST", "検証B04失敗: 値='" & result & "' / Events=" & evtJson
        End If
        Debug.Print " ◆ [OK] 検証B04: 空文字クリア時に値クリアおよび input/change 各1回発火を確認 (" & evtJson & ")"
    Else
        Debug.Print " !! [スキップ] 検証B04: CDP無効モードのためスキップ"
    End If

    ' ==========================================================================
    ' 【検証 B05】Connect-CdpSession のクエリ(?)含有URLにおける前方一致再接続 (Lib-WebCDP)
    ' .. クエリ(?)付きURL＋ハッシュ変化で2-B前方一致分岐を通過させ、ワイルドカード誤解釈なく再接続を確認
    ' ==========================================================================
    Debug.Print " >> [検証B05] Connect-CdpSession のクエリ(?)含有URL前方一致再接続を検証..."
    If isCdpEnabled Then
        cdpQueryUrl = "file:///" & sandboxPath & "15_batch_form_and_paged_table.html?mode=test&id=01"
        rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", cdpQueryUrl)
        rpaEngine.RunAction "Wait-WebPageLoad"
        ' ハッシュを付与して Tabs["P01"].Url との差分を作り、Connect-CdpSession の 2-B(前方一致)分岐を確実に通過させるJS
        rpaEngine.RunAction "Invoke-WebScript", CreateParams("Js", "window.location.hash = '#sec_b05'; return true;")
        Sleep 200
        rpaEngine.RunAction "Switch-Tab", CreateParams("TabId", "P01")
        ' 再接続したCDPセッションからクエリ文字列＋ハッシュ値を直接読み取り接続先の整合を確認するJS
        result = rpaEngine.RunAction("Invoke-CdpScript", CreateParams("Js", "return window.location.search + window.location.hash;"))
        If result <> "?mode=test&id=01#sec_b05" Then
            Err.Raise 999, "TEST", "検証B05失敗: CDP再接続後のURL取得値が不一致です (" & result & ")"
        End If
        Debug.Print " ◆ [OK] 検証B05: クエリ(?)含有URLの前方一致ルートでCDP再接続に成功しました (" & result & ")"
    Else
        Debug.Print " !! [スキップ] 検証B05: CDP無効モードのためスキップ"
    End If

    ' ==========================================================================
    ' 【検証 B06】Switch-TabByTitle 時の CDP 再接続と Set-ActiveTab 同期検証 (Core / Lib-WebCDP)
    ' ==========================================================================
    Debug.Print " >> [検証B06] Switch-TabByTitle 後のCDP再接続と親タブ復帰を検証..."
    targetUrl = "https://the-internet.herokuapp.com/windows"
    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
    rpaEngine.RunAction "Wait-WebPageLoad", CreateParams("TimeoutSec", cTimeout20)

    rpaEngine.RunAction "Invoke-WebClick", CreateParams("Selector", ".example a")
    Sleep 1500

    rpaEngine.RunAction "Switch-TabByTitle", CreateParams("TitleSubstring", "New Window")
    If isCdpEnabled Then
        ' CDP接続先が切り替わった新タブから document.title を直接取得して確認するJS
        result = rpaEngine.RunAction("Invoke-CdpScript", CreateParams("Js", "return document.title;"))
        If InStr(result, "New Window") > 0 Then
            Debug.Print " ◆ [OK] 検証B06: Switch-TabByTitle 後にCDPが新タブへ正常に再接続されました (Title: " & result & ")"
        Else
            Err.Raise 999, "TEST", "検証B06失敗: CDPの接続先が旧タブのままです (Title: " & result & ")"
        End If
    Else
        Debug.Print " ◆ [OK] 検証B06 (Nativeモード): Switch-TabByTitle 成功 (Title: " & rpaEngine.RunAction("Get-WebTitle") & ")"
    End If

    ' 新タブ側から window.close() を発火し、仮想タブの自動破棄と親タブ(P01)復帰を促すJS
    rpaEngine.RunAction "Invoke-WebScript", CreateParams("Js", "window.close();")
    Sleep 800
    rpaEngine.RunAction "Set-ActiveTab", CreateParams("TabId", "P01")

    ' ==========================================================================
    ' 【検証 B07】Invoke-WebXPathClick の二重クリック防止 ＆ 物理フォールバック (Lib-WebXPath)
    ' ==========================================================================
    Debug.Print " >> [検証B07] Invoke-WebXPathClick の二重クリック防止と物理フォールバックを検証..."
    targetUrl = "https://the-internet.herokuapp.com/add_remove_elements/"
    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
    rpaEngine.RunAction "Wait-WebPageLoad", CreateParams("TimeoutSec", cTimeout20)

    ' Add Element ボタンの絶対論理座標(BoundingBox)を取得するJSを組み立てる
    jsGetAddBtnBox = ""
    jsGetAddBtnBox = jsGetAddBtnBox & "const el = document.querySelector('.example button');" & vbLf    ' 1. Add Elementボタンを取得
    jsGetAddBtnBox = jsGetAddBtnBox & "const r  = el.getBoundingClientRect();" & vbLf                   ' 2. 表示領域基準のCSS論理矩形を取得
    jsGetAddBtnBox = jsGetAddBtnBox & "return JSON.stringify({" & vbLf                                  ' 3. スクロール量を加算してページ絶対論理座標を返却
    jsGetAddBtnBox = jsGetAddBtnBox & "  x:      Math.round(r.left + window.scrollX)," & vbLf
    jsGetAddBtnBox = jsGetAddBtnBox & "  y:      Math.round(r.top  + window.scrollY)," & vbLf
    jsGetAddBtnBox = jsGetAddBtnBox & "  width:  Math.round(r.width)," & vbLf
    jsGetAddBtnBox = jsGetAddBtnBox & "  height: Math.round(r.height)" & vbLf
    jsGetAddBtnBox = jsGetAddBtnBox & "});"
    bboxJson = rpaEngine.RunAction("Invoke-WebScript", CreateParams("Js", jsGetAddBtnBox))

    ' (B07-1) 実在するXPathに BoundingBox を添えてクリックした際、二重クリック(要素が2個生成)されないことを確認
    result = rpaEngine.RunAction("Invoke-WebXPathClick", CreateParams( _
        "XPath", "//button[text()='Add Element']", _
        "BoundingBox", bboxJson))

    ' クリックで動的追加された Delete ボタン(.added-manually)の総数を文字列で取得するJS
    jsCode = "return String(document.querySelectorAll('.added-manually').length);"
    btnCount = rpaEngine.RunAction("Invoke-WebScript", CreateParams("Js", jsCode))
    If btnCount = "1" Then
        Debug.Print " ◆ [OK] 検証B07-1: Invoke-WebXPathClick (BoundingBox付) で二重クリックが発生せず1回のみ実行されました (" & result & ")"
    Else
        Err.Raise 999, "TEST", "検証B07-1失敗: 要素が " & btnCount & " 個生成されました（二重クリック発生の疑い）"
    End If

    ' (B07-2) 存在しないXPathに BoundingBox を添えて実行した際、物理クリックへフォールバックすることを確認
    bboxJson = rpaEngine.RunAction("Invoke-WebScript", CreateParams("Js", jsGetAddBtnBox))
    result = rpaEngine.RunAction("Invoke-WebXPathClick", CreateParams( _
        "XPath", "//button[@id='not_exist_xpath_btn']", _
        "BoundingBox", bboxJson, _
        "TimeoutSec", 2))
    btnCount = rpaEngine.RunAction("Invoke-WebScript", CreateParams("Js", jsCode))
    If InStr(result, "[FALLBACK_PHYSICAL]") > 0 And btnCount = "2" Then
        Debug.Print " ◆ [OK] 検証B07-2: XPath未発見時に物理クリックへ正常にフォールバックしました (" & Replace(result, vbLf, " ") & ")"
    Else
        Err.Raise 999, "TEST", "検証B07-2失敗: XPath物理クリックフォールバックが動作しませんでした (" & result & ")"
    End If

    ' ==========================================================================
    ' 【検証 B08】Switch-AppWindow 後のブラウザ最大化サイズ維持 (Lib-DesktopUIA)
    ' ==========================================================================
    Debug.Print " >> [検証B08] Switch-AppWindow 実行後のウィンドウサイズ維持を検証..."
    ' ブラウザ外枠サイズ("幅x高さ")を取得し、Switch-AppWindow 前後で最大化が解除されていないか比較するJS
    jsCode = "return window.outerWidth + 'x' + window.outerHeight;"
    sizeBefore = rpaEngine.RunAction("Invoke-WebScript", CreateParams("Js", jsCode))
    rpaEngine.RunAction "Switch-AppWindow", CreateParams("Name", "RPA Browser")
    Sleep 300
    sizeAfter = rpaEngine.RunAction("Invoke-WebScript", CreateParams("Js", jsCode))
    If sizeBefore <> sizeAfter Then Err.Raise 999, "TEST", "検証B08失敗: Switch-AppWindowでウィンドウサイズが変化しました: " & sizeBefore & " -> " & sizeAfter
    Debug.Print " ◆ [OK] 検証B08: Switch-AppWindow 後も最大化維持 (" & sizeBefore & " -> " & sizeAfter & ")"

    ' ==========================================================================
    ' 【検証 B09】Invoke-UiaAction の AutomationId 単独指定 (Lib-DesktopUIA)
    ' .. Name 未指定でもパラメータバインドエラーにならず、関数内部へ到達して [未発見] が返ることを確認
    ' ==========================================================================
    Debug.Print " >> [検証B09] Invoke-UiaAction の AutomationId 単独指定を検証..."
    On Error Resume Next
    Err.Clear
    rpaEngine.RunAction "Invoke-UiaAction", CreateParams( _
        "Action", "Click", _
        "AutomationId", "NOT_EXIST_AUTO_ID_9999", _
        "TimeoutSec", 1)
    If Err.Number <> 0 And Err.Source = "PS_Engine" Then
        rpaErr = ParseRpaError(Err.Description)
        Err.Clear
        On Error GoTo ErrorHandler
        If rpaErr.FunctionName = "Invoke-UiaAction" And rpaErr.ErrorType = "未発見" Then
            Debug.Print " ◆ [OK] 検証B09: Name省略＋AutomationId単独指定が正常に受理されました (" & rpaErr.ErrorType & ")"
        Else
            Err.Raise 999, "TEST", "検証B09失敗 (想定外のエラー): Func=" & rpaErr.FunctionName & " / Type=" & rpaErr.ErrorType & " / Msg=" & rpaErr.Message
        End If
    Else
        On Error GoTo ErrorHandler
        Err.Raise 999, "TEST", "検証B09失敗: 例外が発生しませんでした"
    End If

    ' ==========================================================================
    ' 【検証 B10】デスクトップUIAフォールバック(ルートC)のコマンド生成検証 (Lib-DevTools)
    ' ==========================================================================
    Debug.Print " >> [検証B10] Build-RpaStepCode のコマンド生成を検証..."
    result = rpaEngine.RunAction("Build-RpaStepCode", CreateParams( _
        "Action", "Input", _
        "WindowName", "名前を付けて保存", _
        "TargetName", "ファイル名:", _
        "TargetId", "1001", _
        "ActionValue", "test.txt"))
    If InStr(result, "Invoke-UiaAction") = 0 Or InStr(result, "-AutomationId ""1001""") = 0 Then
        Err.Raise 999, "TEST", "検証B10失敗: Build-RpaStepCode 出力不整合 (" & result & ")"
    End If
    Debug.Print " ◆ [OK] 検証B10: Build-RpaStepCode 生成結果 -> " & result
    
    ' ==========================================================================
    ' 【検証 B11】ConvertTo-RpaCommandCode の特殊文字(` / $ / ")エスケープ検証 (Lib-DevTools)
    ' .. セレクタや入力値に $ やバッククォートが含まれてもPS変数誤展開されないエスケープを確認
    ' ==========================================================================
    Debug.Print " >> [検証B11] ConvertTo-RpaCommandCode の特殊文字エスケープを検証..."
    q = Chr$(34)
    result = rpaEngine.RunAction("ConvertTo-RpaCommandCode", CreateParams( _
        "Selector", "#item$1", _
        "ControlType", "Edit", _
        "CurrentValue", "price=$100 `ok " & q & "q" & q, _
        "OuterHtml", "<input id=" & q & "item$1" & q & ">"))
    If InStr(result, "-Selector " & q & "#item`$1" & q) = 0 Or _
       InStr(result, "-Value " & q & "price=`$100 ``ok `" & q & "q`" & q & q) = 0 Then
        Err.Raise 999, "TEST", "検証B11失敗: 特殊文字エスケープが不整合です (" & Replace(result, vbLf, " ") & ")"
    End If
    Debug.Print " ◆ [OK] 検証B11: ConvertTo-RpaCommandCode の ` / $ / "" エスケープを確認しました"

    ' ==========================================================================
    ' 【検証 B12】Invoke-UiaSafeSaveAs の既存同名ファイル残存時サイレント誤判定防止 (Lib-DesktopUIA)
    ' .. 同名ファイルが存在する状態で上書き確認ダイアログ停止時に、古いファイルで誤成功せず
    ' .. [Timeout] が送出されることを確認（無題メモ帳の未編集状態で実行し安全に終了する）
    ' ==========================================================================
    Debug.Print " >> [検証B12] Invoke-UiaSafeSaveAs の既存ファイル誤判定防止を検証..."
    ovDir = ThisWorkbook.Path & "\RPA_Downloads"
    If Dir(ovDir, vbDirectory) = "" Then MkDir ovDir
    ovPath = ovDir & "\UIA_OverwriteGuard_Test.txt"
    ovFNo = FreeFile
    Open ovPath For Output As #ovFNo
    Print #ovFNo, "OLD_EXISTING_CONTENT"
    Close #ovFNo

    notepadPid = Shell("notepad.exe", vbNormalFocus)
    Sleep 1000
    On Error Resume Next
    rpaEngine.RunAction "Switch-AppWindow", CreateParams("Name", "メモ")
    If Err.Number <> 0 Then
        Err.Clear
        rpaEngine.RunAction "Switch-AppWindow", CreateParams("Name", "Notepad")
    End If
    Err.Clear
    Sleep 400

    ' 未編集のまま Ctrl+S で「名前を付けて保存」ダイアログを開き、既存パスを指定して上書き確認で止める
    rpaEngine.RunAction "Invoke-DesktopSendKeys", CreateParams("Keys", "^s", "WaitMs", 600)
    Err.Clear
    rpaEngine.RunAction "Invoke-UiaSafeSaveAs", CreateParams("FilePath", ovPath, "TimeoutSec", 3)
    ovErrNum = Err.Number
    ovErrSrc = Err.Source
    ovErrDesc = Err.Description
    Err.Clear

    ' 後始末：上書き確認・保存ダイアログを ESC×2 で閉じ、メモ帳プロセスと一時ファイルを確実に破棄する
    rpaEngine.RunAction "Invoke-DesktopSendKeys", CreateParams("Keys", "{ESC}", "WaitMs", 300)
    rpaEngine.RunAction "Invoke-DesktopSendKeys", CreateParams("Keys", "{ESC}", "WaitMs", 300)
    rpaEngine.RunAction "Invoke-DesktopSendKeys", CreateParams("Keys", "%{F4}", "WaitMs", 300)
    Shell "cmd.exe /c taskkill /F /PID " & CLng(notepadPid) & " /T", vbHide
    If Dir(ovPath) <> "" Then Kill ovPath
    rpaEngine.RunAction "Switch-AppWindow", CreateParams("Name", "RPA Browser")
    Err.Clear
    On Error GoTo ErrorHandler

    If ovErrNum <> 0 And ovErrSrc = "PS_Engine" Then
        rpaErr = ParseRpaError(ovErrDesc)
        If rpaErr.FunctionName = "Invoke-UiaSafeSaveAs" And rpaErr.ErrorType = "Timeout" Then
            Debug.Print " ◆ [OK] 検証B12: 既存同名ファイル残存時の誤成功を防ぎ [Timeout] を正確に検知しました"
        Else
            Err.Raise 999, "TEST", "検証B12失敗 (想定外エラー): Func=" & rpaErr.FunctionName & " / Type=" & rpaErr.ErrorType & " / Msg=" & rpaErr.Message
        End If
    Else
        Err.Raise 999, "TEST", "検証B12失敗: 既存ファイル残存時にタイムアウトせず誤成功しました"
    End If

    TEST_Part92 = True
    Exit Function
ErrorHandler:
    ' --- 共通エラー処理(現在のプロシージャ名) ---
    Call HandleError_Type1("TEST_Part92")
    TEST_Part92 = False
End Function

' ==============================================================================
' ● エッジケース・異常系検証3 (C01-C10)
' .. フォーム・テーブル・DOM属性・複合UI回帰（完全ローカル完結）
' ==============================================================================
Private Function TEST_Part93() As Boolean
    Debug.Print "=========================================================="
    Debug.Print "Part 93: エッジケース検証3 [C01-C10] フォーム・テーブル・複合UI"
    Debug.Print "=========================================================="
    On Error GoTo ErrorHandler

    Dim result As String
    Dim targetUrl As String
    Dim sandboxPath As String
    Dim rows() As String
    Dim jsCode As String
    Dim arrJson As String
    Dim rpaErr As RpaExceptionInfo
    Dim prevHidVal As String, afterHidVal As String

    sandboxPath = Replace(ThisWorkbook.Path & "\sandbox\", "\", "/")

    ' --- C01-C09 用の 15_batch_form_and_paged_table.html へ遷移 ---
    targetUrl = "file:///" & sandboxPath & "15_batch_form_and_paged_table.html"
    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
    rpaEngine.RunAction "Wait-WebPageLoad"

    ' ==========================================================================
    ' 【検証 C01】Set-WebCheckbox の change イベント二重発火防止 (Lib-WebAction2)
    ' ==========================================================================
    Debug.Print " >> [検証C01] Set-WebCheckbox の change 発火回数を検証..."
    ' チェックボックスをOFFへ初期化した上で、change イベント発火回数を計測するリスナーを仕込むJS
    jsCode = ""
    jsCode = jsCode & "window._chkChangeCnt = 0;" & vbLf                                                ' 1. 発火回数カウンタを初期化
    jsCode = jsCode & "const cb = document.getElementById('chkBatchApproved');" & vbLf                  ' 2. 対象チェックボックスを取得
    jsCode = jsCode & "cb.checked = false;" & vbLf                                                      ' 3. 事前状態を未チェック(OFF)へリセット
    jsCode = jsCode & "cb.addEventListener('change', () => { window._chkChangeCnt++; });" & vbLf        ' 4. change発火のたびにカウントアップ
    jsCode = jsCode & "return true;"
    rpaEngine.RunAction "Invoke-WebScript", CreateParams("Js", jsCode)
    rpaEngine.RunAction "Set-WebCheckbox", CreateParams("Selector", "#chkBatchApproved", "State", "true")
    ' 記録された change 発火回数を文字列で読み取る
    result = rpaEngine.RunAction("Invoke-WebScript", CreateParams("Js", "return String(window._chkChangeCnt);"))
    If result <> "1" Then Err.Raise 999, "TEST", "検証C01失敗: Set-WebCheckboxのchange発火回数が不正です: " & result
    Debug.Print " ◆ [OK] 検証C01: Set-WebCheckbox の change 発火回数 = " & result & " 回 (二重発火なし)"

    ' ==========================================================================
    ' 【検証 C02】Set-WebFormBatch の配列形式 JSON ([{Selector, Value}, ...]) 入力検証 (Lib-WebCustomUI)
    ' ==========================================================================
    Debug.Print " >> [検証C02] Set-WebFormBatch の配列形式JSON入力を検証..."
    arrJson = "[{""Selector"":""#txtBatchDept"",""Value"":""15005""},{""Selector"":""#txtBatchNote"",""Value"":""配列JSON形式テストOK""}]"
    result = rpaEngine.RunAction("Set-WebFormBatch", CreateParams("FieldsJson", arrJson))
    If InStr(result, """status"":""OK""") > 0 And InStr(result, """updated"":2") > 0 Then
        Debug.Print " ◆ [OK] 検証C02: Set-WebFormBatch 配列形式JSON入力完了 -> " & result
    Else
        Err.Raise 999, "TEST", "検証C02失敗: Set-WebFormBatchの配列形式入力失敗: " & result
    End If

    ' ==========================================================================
    ' 【検証 C03】Set-WebFormBatch 配列形式 JSON の null 値処理 (Lib-WebCustomUI)
    ' .. Value:null が "null" 文字列化せず空文字 "" として設定されることを確認
    ' ==========================================================================
    Debug.Print " >> [検証C03] Set-WebFormBatch 配列JSONの null 値処理を検証..."
    rpaEngine.RunAction "Set-WebTextInput", CreateParams("Selector", "#txtBatchNote", "Value", "PRE_VALUE")
    arrJson = "[{""Selector"":""#txtBatchNote"",""Value"":null}]"
    result = rpaEngine.RunAction("Set-WebFormBatch", CreateParams("FieldsJson", arrJson))
    If InStr(result, """status"":""OK""") = 0 Or InStr(result, """updated"":1") = 0 Then
        Err.Raise 999, "TEST", "検証C03失敗: Set-WebFormBatch 実行異常 (" & result & ")"
    End If
    result = rpaEngine.RunAction("Get-WebText", CreateParams("Selector", "#txtBatchNote"))
    If result <> "" Then
        Err.Raise 999, "TEST", "検証C03失敗: null値が空文字にならず '" & result & "' が入力されました"
    End If
    Debug.Print " ◆ [OK] 検証C03: 配列JSONの null 値が空文字 """" として正常処理されました"

    ' ==========================================================================
    ' 【検証 C04】Set-WebFormBatch チェックボックスの change 二重発火防止 (Lib-WebCustomUI)
    ' ==========================================================================
    Debug.Print " >> [検証C04] Set-WebFormBatch のチェックボックス change 発火回数を検証..."
    ' 対象チェックボックスをOFFへ初期化した上で、change イベント発火回数を計測するリスナーを仕込むJS
    jsCode = ""
    jsCode = jsCode & "const cb = document.getElementById('chkBatchApproved');" & vbLf                  ' 1. 対象チェックボックスを取得
    jsCode = jsCode & "cb.checked = false;" & vbLf                                                      ' 2. 事前状態を未チェック(OFF)へリセット
    jsCode = jsCode & "window._batchChkCnt = 0;" & vbLf                                                 ' 3. 発火回数カウンタを初期化
    jsCode = jsCode & "cb.addEventListener('change', () => { window._batchChkCnt++; });" & vbLf         ' 4. change発火のたびにカウントアップ
    jsCode = jsCode & "return true;"
    rpaEngine.RunAction "Invoke-WebScript", CreateParams("Js", jsCode)
    rpaEngine.RunAction "Set-WebFormBatch", CreateParams("FieldsJson", "{""#chkBatchApproved"":""true""}")
    ' 記録された change 発火回数を文字列で読み取る
    result = rpaEngine.RunAction("Invoke-WebScript", CreateParams("Js", "return String(window._batchChkCnt);"))
    If result <> "1" Then Err.Raise 999, "TEST", "検証C04失敗: Set-WebFormBatchのchange発火回数が不正です: " & result
    Debug.Print " ◆ [OK] 検証C04: Set-WebFormBatch のチェックボックス change 発火回数 = " & result & " 回 (二重発火なし)"

    ' ==========================================================================
    ' 【検証 C05】Select-WebDropdown / Set-WebFormBatch の option 待機・不在検知 (Action2 / CustomUI)
    ' .. C05-1: 不在 option 値指定時にサイレント終了せず [Timeout] 送出
    ' .. C05-2: Ajax 遅延生成 (700ms後) の option を待機して正常選択
    ' .. C05-3: Set-WebFormBatch で不在 option 指定時にパス1で遮断し他項目へ途中入力しないこと
    ' .. C05-4: Select-WebDropdown に空文字("")を指定し、未選択(<option value="">)へ戻せること
    ' ==========================================================================
    Debug.Print " >> [検証C05] Select-WebDropdown / Set-WebFormBatch の option 検証を開始..."

    ' (C05-1) Select-WebDropdown 不在 option 値のタイムアウト検知
    On Error Resume Next
    Err.Clear
    rpaEngine.RunAction "Select-WebDropdown", CreateParams("Selector", "#selBatchAccount", "Value", "99", "TimeoutSec", 2)
    If Err.Number <> 0 And Err.Source = "PS_Engine" Then
        rpaErr = ParseRpaError(Err.Description)
        Err.Clear
        On Error GoTo ErrorHandler
        If rpaErr.FunctionName = "Select-WebDropdown" And rpaErr.ErrorType = "Timeout" And InStr(rpaErr.Details, "Value='99'") > 0 Then
            Debug.Print " ◆ [OK] 検証C05-1: 不在 option 値(99)が [Timeout] として正常検知されました"
        Else
            Err.Raise 999, "TEST", "検証C05-1失敗 (想定外エラー): Func=" & rpaErr.FunctionName & " / Type=" & rpaErr.ErrorType & " / Details=" & rpaErr.Details
        End If
    Else
        On Error GoTo ErrorHandler
        Err.Raise 999, "TEST", "検証C05-1失敗: 不在 option 値がサイレント終了しました"
    End If

    ' (C05-2) Select-WebDropdown 遅延生成 option(700ms後) の自動待機選択
    ' 700ms後にselect(#selBatchAccount)へ新しい選択肢(value='03')を遅延追加し、Ajax連動プルダウンを再現するJS
    jsCode = ""
    jsCode = jsCode & "setTimeout(() => {" & vbLf                                                       ' 1. 700ms遅延の非同期タイマーを開始
    jsCode = jsCode & "  const s = document.getElementById('selBatchAccount');" & vbLf                  ' 2. 対象のselect要素を取得
    jsCode = jsCode & "  const o = document.createElement('option');" & vbLf                            ' 3. 追加するoption要素を作成
    jsCode = jsCode & "  o.value = '03';" & vbLf                                                        ' 4. optionのvalue属性を設定
    jsCode = jsCode & "  o.textContent = '03: 企業会計';" & vbLf                                        ' 5. optionの表示テキストを設定
    jsCode = jsCode & "  s.appendChild(o);" & vbLf                                                      ' 6. select末尾へoptionを動的追加
    jsCode = jsCode & "}, 700);" & vbLf                                                                 ' 7. 遅延時間700msを指定してタイマー登録を完了
    jsCode = jsCode & "return true;"                                                                    ' 8. 呼び出し元へ即時復帰し、直後のSelect-WebDropdown待機へ移行
    rpaEngine.RunAction "Invoke-WebScript", CreateParams("Js", jsCode)
    rpaEngine.RunAction "Select-WebDropdown", CreateParams("Selector", "#selBatchAccount", "Value", "03", "TimeoutSec", 5)
    result = rpaEngine.RunAction("Get-WebText", CreateParams("Selector", "#selBatchAccount"))
    ' テスト用に遅延追加した一時option(value='03')を削除して画面を復元するJS
    rpaEngine.RunAction "Invoke-WebScript", CreateParams("Js", "const o = document.querySelector('#selBatchAccount option[value=""03""]'); if (o) o.remove(); return true;")
    If result <> "03" Then
        Err.Raise 999, "TEST", "検証C05-2失敗: 遅延生成 option の選択結果が不一致です (" & result & ")"
    End If
    Debug.Print " ◆ [OK] 検証C05-2: 700ms後に遅延生成された option(03) を自動待機して正常選択しました"

    ' (C05-3) Set-WebFormBatch 不在 option 指定時のパス1遮断（他項目へ途中書き込みしないこと）
    rpaEngine.RunAction "Set-WebTextInput", CreateParams("Selector", "#txtBatchNote", "Value", "BEFORE_BATCH_CHECK")
    On Error Resume Next
    Err.Clear
    rpaEngine.RunAction "Set-WebFormBatch", CreateParams( _
        "FieldsJson", "{""#txtBatchNote"":""SHOULD_NOT_WRITE"",""#selBatchAccount"":""99""}", _
        "TimeoutSec", 2)
    If Err.Number <> 0 And Err.Source = "PS_Engine" Then
        rpaErr = ParseRpaError(Err.Description)
        Err.Clear
        On Error GoTo ErrorHandler
        If rpaErr.FunctionName <> "Set-WebFormBatch" Or rpaErr.ErrorType <> "Timeout" Then
            Err.Raise 999, "TEST", "検証C05-3失敗 (想定外エラー): Func=" & rpaErr.FunctionName & " / Type=" & rpaErr.ErrorType
        End If
    Else
        On Error GoTo ErrorHandler
        Err.Raise 999, "TEST", "検証C05-3失敗: Set-WebFormBatch の不在 option がサイレント終了しました"
    End If
    result = rpaEngine.RunAction("Get-WebText", CreateParams("Selector", "#txtBatchNote"))
    If result <> "BEFORE_BATCH_CHECK" Then
        Err.Raise 999, "TEST", "検証C05-3失敗: パス1遮断前に他項目へ途中書き込みが発生しました (" & result & ")"
    End If
    Debug.Print " ◆ [OK] 検証C05-3: Set-WebFormBatch の不在 option をパス1で遮断し途中入力ゼロを確認しました"

    ' (C05-4) Select-WebDropdown 空文字("")指定による未選択(<option value="">)リセット
    rpaEngine.RunAction "Select-WebDropdown", CreateParams("Selector", "#selBatchAccount", "Value", "01", "TimeoutSec", 5)
    rpaEngine.RunAction "Invoke-WebScript", CreateParams("Js", _
        "window._selEmptyChg = 0; document.getElementById('selBatchAccount').addEventListener('change', () => { window._selEmptyChg++; }, { once: true }); return true;")
    rpaEngine.RunAction "Select-WebDropdown", CreateParams("Selector", "#selBatchAccount", "Value", "", "TimeoutSec", 5)
    result = rpaEngine.RunAction("Get-WebText", CreateParams("Selector", "#selBatchAccount"))
    If result <> "" Then
        Err.Raise 999, "TEST", "検証C05-4失敗: 空文字選択後に未選択へ戻っていません (取得値: '" & result & "')"
    End If
    result = rpaEngine.RunAction("Invoke-WebScript", CreateParams("Js", "return String(window._selEmptyChg);"))
    If result <> "1" Then
        Err.Raise 999, "TEST", "検証C05-4失敗: 空文字選択時の change イベントが発火していません (" & result & ")"
    End If
    Debug.Print " ◆ [OK] 検証C05-4: Select-WebDropdown の空文字("""")指定で未選択リセット＆change発火を確認しました"

    ' ==========================================================================
    ' 【検証 C06】Export-WebPagedTableToCsv の XPATH: 表記揺れ正規化 (Lib-WebCustomUI)
    ' .. NextButtonSelector に text()='次ページへ' を渡し、Normalize-XPath 適用で全3ページ(9行)結合を確認
    ' ==========================================================================
    Debug.Print " >> [検証C06] Export-WebPagedTableToCsv の XPATH: 正規化を検証..."
    result = rpaEngine.RunAction("Export-WebPagedTableToCsv", CreateParams( _
        "Selector", "#tblPagedExpense", _
        "NextButtonSelector", "XPATH://button[text()='次ページへ']", _
        "FileName", "", _
        "MaxPages", 10))
    rows = Split(result, "<R>")
    If (UBound(rows) + 1) <> 9 Then
        Err.Raise 999, "TEST", "検証C06失敗: 全9行が取得できませんでした (取得行数: " & (UBound(rows) + 1) & ")"
    End If
    Debug.Print " ◆ [OK] 検証C06: XPATH: 正規化により全3ページ(" & (UBound(rows) + 1) & "行)を正常結合しました"

    ' ==========================================================================
    ' 【検証 C07】Export-WebPagedTableToCsv の <thead> 不在テーブル行欠損防止 (Lib-WebCustomUI)
    ' .. <thead>/<th>を持たないテーブルで2ページ目先頭データ行(P2-A)がスキップされず全4行結合されることを確認
    ' ==========================================================================
    Debug.Print " >> [検証C07] Export-WebPagedTableToCsv の <thead> 不在テーブルを検証..."
    ' <thead>/<th>を持たない2ページ構成のテーブルと次ページボタンを一時生成するJS
    jsCode = ""
    jsCode = jsCode & "const w = document.createElement('div');" & vbLf                                 ' 1. テスト要素をまとめる一時ラッパーdivを作成
    jsCode = jsCode & "w.id = 'tmp_no_thead_wrap';" & vbLf                                              ' 2. 後始末用のIDを付与
    jsCode = jsCode & "w.innerHTML = '<table id=""tmp_no_thead_tbl""><tbody>'" & vbLf                   ' 3. <thead>無しの1ページ目テーブル(2行)を構築
    jsCode = jsCode & "  + '<tr><td>P1-A</td><td>100</td></tr>'" & vbLf
    jsCode = jsCode & "  + '<tr><td>P1-B</td><td>200</td></tr>'" & vbLf
    jsCode = jsCode & "  + '</tbody></table>'" & vbLf
    jsCode = jsCode & "  + '<button id=""tmp_no_thead_next"" type=""button"">次へ</button>';" & vbLf    ' 4. ページ送り用の次ページボタンを配置
    jsCode = jsCode & "document.body.appendChild(w);" & vbLf                                            ' 5. 一時ラッパーをページ末尾へ挿入
    jsCode = jsCode & "document.getElementById('tmp_no_thead_next').addEventListener('click', function() {" & vbLf  ' 6. 次ページボタン押下時のページ切替処理を登録
    jsCode = jsCode & "  document.querySelector('#tmp_no_thead_tbl tbody').innerHTML = " & vbLf         ' 7. 2ページ目のデータ(P2-A, P2-B)へ差し替え
    jsCode = jsCode & "    '<tr><td>P2-A</td><td>300</td></tr>' + '<tr><td>P2-B</td><td>400</td></tr>';" & vbLf
    jsCode = jsCode & "  this.disabled = true;" & vbLf                                                  ' 8. 最終ページ到達を示すためボタンを無効化(disabled)
    jsCode = jsCode & "});" & vbLf
    jsCode = jsCode & "return true;"
    rpaEngine.RunAction "Invoke-WebScript", CreateParams("Js", jsCode)

    result = rpaEngine.RunAction("Export-WebPagedTableToCsv", CreateParams( _
        "Selector", "#tmp_no_thead_tbl", _
        "NextButtonSelector", "#tmp_no_thead_next", _
        "FileName", "", _
        "MaxPages", 5))
    ' 後続処理へ影響しないよう、テスト用に挿入した一時ラッパーdivを削除するJS
    rpaEngine.RunAction "Invoke-WebScript", CreateParams("Js", "const w = document.getElementById('tmp_no_thead_wrap'); if (w) w.remove(); return true;")

    rows = Split(result, "<R>")
    If (UBound(rows) + 1) <> 4 Or InStr(result, "P2-A") = 0 Then
        Err.Raise 999, "TEST", "検証C07失敗: <thead>不在テーブルの行結合に欠損があります (行数=" & (UBound(rows) + 1) & " / " & result & ")"
    End If
    Debug.Print " ◆ [OK] 検証C07: <thead>不在テーブルで2ページ目先頭行(P2-A)欠損なく全4行を結合しました"

    ' ==========================================================================
    ' 【検証 C08】Get-WebAttribute の親要素属性未設定時における子iframe誤取得防止 (Lib-WebAction1)
    ' .. 親に要素があるが対象属性なし / 子iframeに同名ID要素＋対象属性あり の状態で、
    ' .. 親の空文字 "" が正しく返り、子iframeの値を誤取得しないことを確認
    ' ==========================================================================
    Debug.Print " >> [検証C08] Get-WebAttribute のフレーム越境誤取得防止を検証..."
    ' 親画面と子iframeに同名ID(#attr_leak_test)の要素を配置し、親に無い属性(data-secret)が子から誤取得されないか検証する準備JS
    jsCode = ""
    jsCode = jsCode & "const p = document.createElement('input');" & vbLf                               ' 1. 親画面用のテストinputを作成
    jsCode = jsCode & "p.id = 'attr_leak_test';" & vbLf                                                 ' 2. 子iframeと意図的に重複するIDを付与
    jsCode = jsCode & "p.setAttribute('data-parent', 'PARENT_OK');" & vbLf                              ' 3. 親のみに存在する属性を設定（data-secretは未設定）
    jsCode = jsCode & "p.style.cssText = 'width:40px;height:20px;';" & vbLf                             ' 4. 可視判定(isVisible)を通過するサイズを指定
    jsCode = jsCode & "document.body.prepend(p);" & vbLf                                                ' 5. 親画面の先頭へ挿入
    jsCode = jsCode & "const f = document.createElement('iframe');" & vbLf                              ' 6. 同一オリジン子iframeを作成
    jsCode = jsCode & "f.id = 'attr_leak_iframe';" & vbLf                                               ' 7. FrameSelector指定用のIDを付与
    jsCode = jsCode & "f.style.cssText = 'width:100px;height:40px;';" & vbLf                            ' 8. iframeの可視サイズを指定
    jsCode = jsCode & "f.srcdoc = '<!DOCTYPE html><body>'" & vbLf                                       ' 9. 子iframe内に同名ID＋data-secret属性を持つinputを配置
    jsCode = jsCode & "  + '<input id=""attr_leak_test"" data-secret=""LEAKED_FROM_IFRAME"" style=""width:40px;height:20px;"">'" & vbLf
    jsCode = jsCode & "  + '</body>';" & vbLf
    jsCode = jsCode & "document.body.appendChild(f);" & vbLf                                            ' 10. 子iframeをページへ追加
    jsCode = jsCode & "return true;"
    rpaEngine.RunAction "Invoke-WebScript", CreateParams("Js", jsCode)
    Sleep 400

    ' 1. 親フレームの要素に設定済みの属性(data-parent)を Selector のみで正常取得できることを確認
    result = rpaEngine.RunAction("Get-WebAttribute", CreateParams("Selector", "#attr_leak_test", "Attribute", "data-parent"))
    If result <> "PARENT_OK" Then
        Err.Raise 999, "TEST", "検証C08-1失敗: 親要素の設定済み属性取得に失敗しました (取得値: '" & result & "')"
    End If

    ' 2. 親フレームの要素(data-secretなし)を参照 → 空文字 "" が返るべき
    result = rpaEngine.RunAction("Get-WebAttribute", CreateParams("Selector", "#attr_leak_test", "Attribute", "data-secret"))
    If result <> "" Then
        Err.Raise 999, "TEST", "検証C08-2失敗: 親要素に無い属性を子iframeから誤取得しました (取得値: " & result & ")"
    End If

    ' 3. 明示的に FrameSelector を指定すれば子iframe側の属性が取れることを確認
    result = rpaEngine.RunAction("Get-WebAttribute", CreateParams("FrameSelector", "#attr_leak_iframe", "Selector", "#attr_leak_test", "Attribute", "data-secret"))
    ' 後続処理へ影響しないよう、テスト用に挿入した親inputと子iframeを削除するJS
    rpaEngine.RunAction "Invoke-WebScript", CreateParams("Js", "const p = document.getElementById('attr_leak_test'); if (p) p.remove(); const f = document.getElementById('attr_leak_iframe'); if (f) f.remove(); return true;")
    If result <> "LEAKED_FROM_IFRAME" Then
        Err.Raise 999, "TEST", "検証C08-3失敗: FrameSelector指定時の子iframe属性取得に失敗しました (取得値: " & result & ")"
    End If
    Debug.Print " ◆ [OK] 検証C08: 親要素の設定済み属性取得・未設定属性の空文字確定・子iframe明示取得をすべて確認しました"

    ' ==========================================================================
    ' 【検証 C09】Set-WebPairedInput の明示 HiddenSelector 未発見時における誤上書き防止 (Lib-WebCustomUI)
    ' .. 明示指定した HiddenSelector が見つからない場合、隣接 hidden へ誤フォールバックせず [Timeout] になることを確認
    ' ==========================================================================
    Debug.Print " >> [検証C09] Set-WebPairedInput の明示 HiddenSelector 厳密一致を検証..."
    ' Set-WebPairedInput 実行前の送信用hidden要素の現在値を取得するJS
    prevHidVal = rpaEngine.RunAction("Invoke-WebScript", CreateParams("Js", "return document.getElementById('IP999SC~tfdSyuryoBi').value;"))
    On Error Resume Next
    Err.Clear
    rpaEngine.RunAction "Set-WebPairedInput", CreateParams( _
        "Selector", "#dsp_IP999SC\~tfdSyuryoBi", _
        "Value", "5091231", _
        "HiddenSelector", "#not_exist_hidden_999", _
        "TimeoutSec", 2)
    If Err.Number <> 0 And Err.Source = "PS_Engine" Then
        rpaErr = ParseRpaError(Err.Description)
        Err.Clear
        On Error GoTo ErrorHandler
        If rpaErr.FunctionName <> "Set-WebPairedInput" Or rpaErr.ErrorType <> "Timeout" Then
            Err.Raise 999, "TEST", "検証C09失敗 (想定外エラー): Func=" & rpaErr.FunctionName & " / Type=" & rpaErr.ErrorType
        End If
    Else
        On Error GoTo ErrorHandler
        Err.Raise 999, "TEST", "検証C09失敗: 明示指定 HiddenSelector 不在時にエラーになりませんでした"
    End If
    ' 例外発生後に送信用hidden要素の値が誤って上書きされていないか再取得するJS
    afterHidVal = rpaEngine.RunAction("Invoke-WebScript", CreateParams("Js", "return document.getElementById('IP999SC~tfdSyuryoBi').value;"))
    If afterHidVal <> prevHidVal Then
        Err.Raise 999, "TEST", "検証C09失敗: 無関係な隣接 hidden が誤上書きされました (" & prevHidVal & " -> " & afterHidVal & ")"
    End If
    Debug.Print " ◆ [OK] 検証C09: 明示指定 HiddenSelector 不在を [Timeout] で遮断し隣接 hidden 保護を確認しました"

    ' ==========================================================================
    ' 【検証 C10】Set-WebIpkDateInput / Set-WebPairedInput の $state 化回帰確認 (Lib-WebCustomUI)
    ' ==========================================================================
    Debug.Print " >> [検証C10] Set-WebIpkDateInput / Set-WebPairedInput の $state 化回帰を検証..."
    targetUrl = "file:///" & sandboxPath & "13_popup_dl_and_custom_ui.html"
    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
    rpaEngine.RunAction "Wait-WebPageLoad"

    result = rpaEngine.RunAction("Set-WebIpkDateInput", CreateParams("Selector", "#dsp_IP999SC\~tfdKaisiBi", "Value", "5080401"))
    If InStr(result, """status"":""OK""") = 0 Or InStr(result, """hidValue"":""5080401""") = 0 Then
        Err.Raise 999, "TEST", "検証C10-1失敗 (Set-WebIpkDateInput): " & result
    End If

    result = rpaEngine.RunAction("Set-WebPairedInput", CreateParams("Selector", "#dsp_IP999SC\~tfdSyuryoBi", "Value", "5090331", "DisplayValue", "令和09年03月31日"))
    If InStr(result, """status"":""OK""") = 0 Or InStr(result, """hidValue"":""5090331""") = 0 Then
        Err.Raise 999, "TEST", "検証C10-2失敗 (Set-WebPairedInput): " & result
    End If
    Debug.Print " ◆ [OK] 検証C10: 複合UI 2関数の結果返却・状態整合性確認、正常にJSONを返却しました"

    TEST_Part93 = True
    Exit Function
ErrorHandler:
    ' --- 共通エラー処理(現在のプロシージャ名) ---
    Call HandleError_Type1("TEST_Part93")
    TEST_Part93 = False
End Function

' ==============================================================================
' ● エッジケース・異常系検証4 (D01-D07)
' .. セレクタ安定性・XPath生成・SafeAction・DPR座標・DOMSnapshot回帰
' ==============================================================================
Private Function TEST_Part94() As Boolean
    Debug.Print "=========================================================="
    Debug.Print "Part 94: エッジケース検証4 [D01-D07] XPath・DevTools・座標"
    Debug.Print "=========================================================="
    On Error GoTo ErrorHandler

    Dim result As String
    Dim targetUrl As String
    Dim sandboxPath As String
    Dim isCdpEnabled As Boolean
    Dim jsCode As String
    Dim ptJson As String, ptDict As Object
    Dim revRes As String, revDict As Object, revBox As Object
    Dim stabRes As String, genXPath As String
    Dim jsRectJson As String, jsRect As Object
    Dim snapRes As String, snapPath As String, snapJson As String, snapNodes As Object
    Dim node As Object, snapBox As Object, foundNode As Boolean
    Dim frmRectJson As String, frmRect As Object
    Dim dx As Double, dy As Double, dw As Double, dh As Double

    ' CDP有効/無効モードの事前判定（標準モード起動時は検証D06-1・D07をスキップする）
    On Error Resume Next
    result = rpaEngine.RunAction("Invoke-CdpCommand", CreateParams("Method", "Browser.getVersion"))
    isCdpEnabled = (Err.Number = 0)
    Err.Clear
    On Error GoTo ErrorHandler

    sandboxPath = Replace(ThisWorkbook.Path & "\sandbox\", "\", "/")

    ' --- D01-D04 用の 15_batch_form_and_paged_table.html へ遷移 ---
    targetUrl = "file:///" & sandboxPath & "15_batch_form_and_paged_table.html"
    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
    rpaEngine.RunAction "Wait-WebPageLoad"

    ' ==========================================================================
    ' 【検証 D01】Test-SelectorStability の不安定(Flaky)要素検知検証 (Lib-WebDebug)
    ' .. 500ms後に消滅する一時要素を生成し、5回検証の途中で消えた場合に「不安定」判定されることを確認
    ' ==========================================================================
    Debug.Print " >> [検証D01] Test-SelectorStability のFlaky検知を検証..."
    ' 500ms後にDOMから自動削除される一時div(#tmp_flaky_el)を生成し、不安定要素(Flaky)を再現するJS
    jsCode = ""
    jsCode = jsCode & "const d = document.createElement('div');" & vbLf                                 ' 1. 一時的なdiv要素を作成
    jsCode = jsCode & "d.id = 'tmp_flaky_el';" & vbLf                                                   ' 2. テスト用IDを付与
    jsCode = jsCode & "d.innerText = 'flaky';" & vbLf                                                   ' 3. 表示テキストを設定
    jsCode = jsCode & "document.body.appendChild(d);" & vbLf                                            ' 4. ページ末尾へ追加
    jsCode = jsCode & "setTimeout(() => { if (d.parentNode) d.remove(); }, 500);" & vbLf                ' 5. 500ms後にDOMから削除（途中消滅を再現）
    jsCode = jsCode & "return true;"
    rpaEngine.RunAction "Invoke-WebScript", CreateParams("Js", jsCode)
    result = rpaEngine.RunAction("Test-SelectorStability", CreateParams("Selector", "#tmp_flaky_el", "Repeat", 5))
    Debug.Print " -> Flaky要素のテスト結果: " & result
    If InStr(result, "不安定") = 0 Then
        Err.Raise 999, "TEST", "検証D01失敗: 不安定要素がOKと誤判定されました: " & result
    End If
    Debug.Print " ◆ [OK] 検証D01: 途中消滅する不安定要素を正常に不合格判定しました"

    ' ==========================================================================
    ' 【検証 D02】Lib-DevTools buildRobustXPath の先頭兄弟インデックス([1])付与検証 (Lib-DevTools)
    ' .. 複数ある兄弟の先頭要素(<th>伝票No</th>)にも [1] が付いて他要素と重複しないXPathが生成されることを確認
    ' ==========================================================================
    Debug.Print " >> [検証D02] buildRobustXPath の先頭兄弟インデックス付与を検証..."
    ' ID・Classを持たない複数兄弟の先頭要素(1行目1列目の <th>伝票No</th>)の物理Client座標を取得して Test-WebPointReverse へ渡すJS
    jsCode = ""
    jsCode = jsCode & "const th = document.querySelector('#tblPagedExpense thead tr th');" & vbLf       ' 1. 複数兄弟の先頭<th>要素を取得
    jsCode = jsCode & "th.scrollIntoView({ block: 'center' });" & vbLf                                  ' 2. 画面中央へスクロールして可視位置へ配置
    jsCode = jsCode & "const r   = th.getBoundingClientRect();" & vbLf                                  ' 3. 表示領域基準の論理矩形を取得
    jsCode = jsCode & "const dpr = window.devicePixelRatio || 1;" & vbLf                                ' 4. 物理Client座標へ変換するためのDPRを取得
    jsCode = jsCode & "return JSON.stringify({" & vbLf                                                  ' 5. 要素中心の物理Client座標(x, y)を返却
    jsCode = jsCode & "  x: Math.round((r.left + r.width  / 2) * dpr)," & vbLf
    jsCode = jsCode & "  y: Math.round((r.top  + r.height / 2) * dpr)" & vbLf
    jsCode = jsCode & "});"
    ptJson = rpaEngine.RunAction("Invoke-WebScript", CreateParams("Js", jsCode))
    Set ptDict = JsonConverter.ParseJson(ptJson)
    revRes = rpaEngine.RunAction("Test-WebPointReverse", CreateParams("ClientX", CLng(ptDict("x")), "ClientY", CLng(ptDict("y"))))
    Set revDict = JsonConverter.ParseJson(revRes)
    Debug.Print " -> [D02] 逆引き生成セレクタ: " & revDict("selector")
    If InStr(revDict("selector"), "/th[1]") = 0 Then
        Err.Raise 999, "TEST", "検証D02失敗: 複数兄弟の先頭<th>に [1] が付与されていません: " & revDict("selector")
    End If
    Debug.Print " ◆ [OK] 検証D02: 複数兄弟の先頭要素に [1] が正常付与されました (" & revDict("selector") & ")"

    ' ==========================================================================
    ' 【検証 D03】Lib-DevTools buildRobustXPath の親 id 耐性 (Lib-DevTools)
    ' .. D03-1: 親要素の id に " が含まれる場合でも構文破壊せず評価可能な XPath を生成することを確認
    ' .. D03-2: 親要素の id が重複している場合に先頭コンテナへ誤爆せず一意な XPath を生成することを確認
    ' ==========================================================================
    Debug.Print " >> [検証D03-1] buildRobustXPath のダブルクォート含有 id 保護を検証..."
    ' id属性にダブルクォート(")を含む親div配下にテスト用spanを配置し、逆引き用の物理Client座標を算出するJS
    jsCode = ""
    jsCode = jsCode & "const wrap = document.createElement('div');" & vbLf                              ' 1. 親となる一時divを作成
    jsCode = jsCode & "wrap.setAttribute('id', 'parent""quote_test');" & vbLf                           ' 2. 意図的にダブルクォート(")を含むidを設定
    jsCode = jsCode & "wrap.style.cssText = 'position:fixed;top:12px;left:12px;z-index:99999;background:#fff;';" & vbLf     ' 3. 画面左上の最前面へ固定配置
    jsCode = jsCode & "const sp = document.createElement('span');" & vbLf                               ' 4. 座標逆引きの対象となる子spanを作成
    jsCode = jsCode & "sp.style.cssText = 'display:inline-block;width:60px;height:24px;';" & vbLf       ' 5. クリック可能な可視サイズを指定
    jsCode = jsCode & "sp.innerText = 'QUOTE_TEST';" & vbLf                                             ' 6. 識別用テキストを設定
    jsCode = jsCode & "wrap.appendChild(sp);" & vbLf                                                    ' 7. 親div配下へ子spanを追加
    jsCode = jsCode & "document.body.appendChild(wrap);" & vbLf                                         ' 8. ページへ挿入
    jsCode = jsCode & "const r = sp.getBoundingClientRect();" & vbLf                                    ' 9. 子spanの論理矩形とDPRから物理Client中心座標を返却
    jsCode = jsCode & "const dpr = window.devicePixelRatio || 1;" & vbLf
    jsCode = jsCode & "return JSON.stringify({" & vbLf
    jsCode = jsCode & "  x: Math.round((r.left + r.width / 2) * dpr)," & vbLf
    jsCode = jsCode & "  y: Math.round((r.top  + r.height / 2) * dpr)" & vbLf
    jsCode = jsCode & "});"
    ptJson = rpaEngine.RunAction("Invoke-WebScript", CreateParams("Js", jsCode))
    Set ptDict = JsonConverter.ParseJson(ptJson)

    revRes = rpaEngine.RunAction("Test-WebPointReverse", CreateParams("ClientX", CLng(ptDict("x")), "ClientY", CLng(ptDict("y"))))
    Set revDict = JsonConverter.ParseJson(revRes)
    Debug.Print " -> [D03] 生成セレクタ: " & revDict("selector")
    If Left$(CStr(revDict("selector")), 6) <> "XPATH:" Or InStr(CStr(revDict("selector")), "parent""quote_test") > 0 Then
        ' エラー離脱前にテスト用一時親divを削除して画面を復元するJS
        rpaEngine.RunAction "Invoke-WebScript", CreateParams("Js", "const w = document.getElementById('parent""quote_test'); if (w) w.remove(); return true;")
        Err.Raise 999, "TEST", "検証D03失敗: 不正なクォート含有XPathが生成されました (" & revDict("selector") & ")"
    End If

    stabRes = rpaEngine.RunAction("Test-SelectorStability", CreateParams("Selector", CStr(revDict("selector")), "Repeat", 1))
    ' テスト用一時親divを削除して後始末するJS
    rpaEngine.RunAction "Invoke-WebScript", CreateParams("Js", "const w = document.getElementById('parent""quote_test'); if (w) w.remove(); return true;")
    If InStr(stabRes, "[OK]") = 0 Then
        Err.Raise 999, "TEST", "検証D03失敗: 生成XPathの評価に失敗しました (" & stabRes & ")"
    End If
    Debug.Print " ◆ [OK] 検証D03-1: クォート含有親idを安全に回避し、評価可能なXPathを生成しました (" & revDict("selector") & ")"

    ' (D03-2) 重複する親id配下の2番目要素に対する一意XPath生成検証
    Debug.Print " >> [検証D03-2] buildRobustXPath の重複親 id 回避を検証..."
    ' 一意なラッパー(#dup_test_root)配下に同一id(dup_parent_box)の親divを2つ配置し、2番目の子span中心座標を算出するJS
    jsCode = ""
    jsCode = jsCode & "const root = document.createElement('div');" & vbLf                              ' 1. 後始末および一意起点となる親ラッパーを作成
    jsCode = jsCode & "root.id = 'dup_test_root';" & vbLf                                               ' 2. 一意なIDを付与
    jsCode = jsCode & "root.style.cssText = 'position:fixed;top:12px;left:12px;z-index:99999;background:#fff;';" & vbLf     ' 3. 画面左上の最前面へ固定配置
    jsCode = jsCode & "root.innerHTML = " & vbLf                                                        ' 4. 重複ID(dup_parent_box)を持つ2つの親divと子spanを構築
    jsCode = jsCode & "  '<div id=""dup_parent_box""><span style=""display:inline-block;width:80px;height:24px;"">FIRST_DUP</span></div>'" & vbLf
    jsCode = jsCode & "  + '<div id=""dup_parent_box""><span style=""display:inline-block;width:80px;height:24px;"">SECOND_DUP</span></div>';" & vbLf
    jsCode = jsCode & "document.body.appendChild(root);" & vbLf                                         ' 5. ページへ挿入
    jsCode = jsCode & "const sp2 = root.children[1].firstElementChild;" & vbLf                          ' 6. 2番目の重複親配下にある子spanを取得
    jsCode = jsCode & "const r   = sp2.getBoundingClientRect();" & vbLf                                 ' 7. 論理矩形とDPRから物理Client中心座標を返却
    jsCode = jsCode & "const dpr = window.devicePixelRatio || 1;" & vbLf
    jsCode = jsCode & "return JSON.stringify({" & vbLf
    jsCode = jsCode & "  x: Math.round((r.left + r.width / 2) * dpr)," & vbLf
    jsCode = jsCode & "  y: Math.round((r.top  + r.height / 2) * dpr)" & vbLf
    jsCode = jsCode & "});"
    ptJson = rpaEngine.RunAction("Invoke-WebScript", CreateParams("Js", jsCode))
    Set ptDict = JsonConverter.ParseJson(ptJson)

    revRes = rpaEngine.RunAction("Test-WebPointReverse", CreateParams("ClientX", CLng(ptDict("x")), "ClientY", CLng(ptDict("y"))))
    Set revDict = JsonConverter.ParseJson(revRes)
    Debug.Print " -> [D03-2] 生成セレクタ: " & revDict("selector")

    If Left$(CStr(revDict("selector")), 6) <> "XPATH:" Or InStr(CStr(revDict("selector")), "dup_parent_box") > 0 Then
        ' エラー離脱前に一時ラッパーを削除して画面を復元するJS
        rpaEngine.RunAction "Invoke-WebScript", CreateParams("Js", "const w = document.getElementById('dup_test_root'); if (w) w.remove(); return true;")
        Err.Raise 999, "TEST", "検証D03-2失敗: 重複親idで打ち切られた非一意XPathが生成されました (" & revDict("selector") & ")"
    End If

    ' 生成XPathが1番目(FIRST_DUP)へ誤爆せず、2番目(SECOND_DUP)を正確に取得できることを実評価する
    genXPath = Mid$(CStr(revDict("selector")), 7)
    result = rpaEngine.RunAction("Get-WebXPathText", CreateParams("XPath", genXPath, "TimeoutSec", 3))
    ' テスト用一時ラッパーを削除して後始末するJS
    rpaEngine.RunAction "Invoke-WebScript", CreateParams("Js", "const w = document.getElementById('dup_test_root'); if (w) w.remove(); return true;")

    If result <> "SECOND_DUP" Then
        Err.Raise 999, "TEST", "検証D03-2失敗: 生成XPathが対象要素と異なる要素を取得しました (取得値: '" & result & "' / XPath: " & genXPath & ")"
    End If
    Debug.Print " ◆ [OK] 検証D03-2: 重複親idを回避して2番目要素を一意に特定しました (" & revDict("selector") & " -> " & result & ")"

    ' ==========================================================================
    ' 【検証 D04】Lib-DevTools buildRobustXPath の改行・連続空白ボタンテキスト正規化 (Lib-DevTools)
    ' .. 改行を含むボタン要素の座標逆引き時に、空白正規化済みの1行XPathが生成され評価可能であることを確認
    ' ==========================================================================
    Debug.Print " >> [検証D04] buildRobustXPath の改行入りボタンテキスト正規化を検証..."
    ' 改行(<br>)と連続空白を含む2行表示ボタンを一時生成し、逆引き用の物理Client座標を算出するJS
    jsCode = ""
    jsCode = jsCode & "const btn = document.createElement('button');" & vbLf                                ' 1. ID/Classを持たない一時button要素を作成
    jsCode = jsCode & "btn.type = 'button';" & vbLf                                                         ' 2. フォーム送信を防ぐためtype='button'を指定
    jsCode = jsCode & "btn.innerHTML = '二行表示<br>   ボタン';" & vbLf                                     ' 3. 改行と連続空白を含む2行テキストを設定
    jsCode = jsCode & "btn.style.cssText = 'position:fixed;top:60px;left:12px;z-index:99999;padding:6px 12px;';" & vbLf     ' 4. 画面左上の最前面へ固定配置
    jsCode = jsCode & "document.body.appendChild(btn);" & vbLf                                              ' 5. ページへ挿入
    jsCode = jsCode & "const r = btn.getBoundingClientRect();" & vbLf                                       ' 6. 表示領域基準の論理矩形を取得
    jsCode = jsCode & "const dpr = window.devicePixelRatio || 1;" & vbLf                                    ' 7. 物理Client座標変換用のDPRを取得
    jsCode = jsCode & "return JSON.stringify({" & vbLf                                                      ' 8. ボタン中心の物理Client座標(x, y)を返却
    jsCode = jsCode & "  x: Math.round((r.left + r.width / 2) * dpr)," & vbLf
    jsCode = jsCode & "  y: Math.round((r.top  + r.height / 2) * dpr)" & vbLf
    jsCode = jsCode & "});"
    ptJson = rpaEngine.RunAction("Invoke-WebScript", CreateParams("Js", jsCode))
    Set ptDict = JsonConverter.ParseJson(ptJson)

    revRes = rpaEngine.RunAction("Test-WebPointReverse", CreateParams("ClientX", CLng(ptDict("x")), "ClientY", CLng(ptDict("y"))))
    Set revDict = JsonConverter.ParseJson(revRes)
    Debug.Print " -> [D04] 生成セレクタ: " & revDict("selector")

    If InStr(CStr(revDict("selector")), vbLf) > 0 Or InStr(CStr(revDict("selector")), vbCr) > 0 Or _
       InStr(CStr(revDict("selector")), "contains(normalize-space(.), '二行表示 ボタン')") = 0 Then
        ' エラー離脱前に末尾へ追加した一時ボタンを削除して画面を復元するJS
        rpaEngine.RunAction "Invoke-WebScript", CreateParams("Js", "const bs = document.querySelectorAll('button'); bs[bs.length - 1].remove(); return true;")
        Err.Raise 999, "TEST", "検証D04失敗: 改行入りボタンのXPath正規化が不整合です (" & revDict("selector") & ")"
    End If

    stabRes = rpaEngine.RunAction("Test-SelectorStability", CreateParams("Selector", CStr(revDict("selector")), "Repeat", 1))
    ' 末尾へ追加したテスト用一時ボタンを削除して後始末するJS
    rpaEngine.RunAction "Invoke-WebScript", CreateParams("Js", "const bs = document.querySelectorAll('button'); bs[bs.length - 1].remove(); return true;")
    If InStr(stabRes, "[OK]") = 0 Then
        Err.Raise 999, "TEST", "検証D04失敗: 生成XPathの評価に失敗しました (" & stabRes & ")"
    End If
    Debug.Print " ◆ [OK] 検証D04: 改行・空白入りボタンから正規化済みXPathを生成し評価成功しました (" & revDict("selector") & ")"

    ' ==========================================================================
    ' 【検証 D05】Get-WebCssSelectorHint の XPath 正規化対応 (Lib-WebSafeAction)
    ' ==========================================================================
    Debug.Print " >> [検証D05] Get-WebCssSelectorHint の text()= 表記揺れ正規化を検証..."
    targetUrl = "file:///" & sandboxPath & "08_robust_dom.html"
    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
    rpaEngine.RunAction "Wait-WebDocumentReady"
    result = rpaEngine.RunAction("Get-WebCssSelectorHint", CreateParams("XPath", "//a[text()='ニュース']"))
    If result <> "#news-main-btn" Then Err.Raise 999, "TEST", "検証D05失敗: Get-WebCssSelectorHint正規化不一致: " & result
    Debug.Print " ◆ [OK] 検証D05: text()='ニュース' から最適セレクタ生成 -> " & result

    ' ==========================================================================
    ' 【検証 D06】DOMSnapshot の DPR 論理座標正規化 ＆ iframe 絶対座標整合性回帰 (Lib-WebDebug / Lib-DevTools)
    ' .. D06-1: Export-WebDomSnapshot の boundingBox が DPR 除算済みの CSS 論理座標と一致することを確認
    ' .. D06-2: iframe 内要素の Test-WebPointReverse が isInsideFrame=true かつ親枠オフセット加算済みの論理座標を返すことを確認
    ' ==========================================================================
    Debug.Print " >> [検証D06] DOMSnapshotのDPR正規化およびiframe座標整合性を検証..."
    targetUrl = "file:///" & sandboxPath & "13_popup_dl_and_custom_ui.html"
    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
    rpaEngine.RunAction "Wait-WebPageLoad"
    ' 比較基準を揃えるためページ先頭(スクロール量 0,0)へ戻すJS
    rpaEngine.RunAction "Invoke-WebScript", CreateParams("Js", "window.scrollTo(0, 0); return true;")

    ' (D06-1) トップ画面ボタン(#btnPopupDl) の DOMSnapshot 座標 vs JS論理座標
    If isCdpEnabled Then
        ' ブラウザ標準API(getBoundingClientRect)から、比較基準となる「真のCSS論理座標」とDPRを取得するJSを組み立てる
        jsCode = ""
        jsCode = jsCode & "const el = document.getElementById('btnPopupDl');" & vbLf                    ' 1. トップ画面の対象ボタン要素を取得
        jsCode = jsCode & "const r  = el.getBoundingClientRect();" & vbLf                               ' 2. 表示領域基準のCSS論理矩形(left/top/width/height)を取得
        jsCode = jsCode & "return JSON.stringify({" & vbLf                                              ' 3. スクロール量を加算してページ絶対論理座標とDPRをJSON返却
        jsCode = jsCode & "  x: r.left + (window.scrollX || 0)," & vbLf
        jsCode = jsCode & "  y: r.top  + (window.scrollY || 0)," & vbLf
        jsCode = jsCode & "  width:  r.width," & vbLf
        jsCode = jsCode & "  height: r.height," & vbLf
        jsCode = jsCode & "  dpr:    window.devicePixelRatio || 1" & vbLf
        jsCode = jsCode & "});"
        jsRectJson = rpaEngine.RunAction("Invoke-WebScript", CreateParams("Js", jsCode))
        Set jsRect = JsonConverter.ParseJson(jsRectJson)

        snapRes = rpaEngine.RunAction("Export-WebDomSnapshot", CreateParams("Prefix", "Test_DprSnapshot"))
        snapPath = ""
        If InStr(snapRes, ": ") > 0 Then
            snapPath = Trim$(Mid$(snapRes, InStr(snapRes, ": ") + 2))
        End If
        If snapPath = "" Or Dir(snapPath) = "" Then
            Err.Raise 999, "TEST", "検証D06-1失敗: DOMSnapshotファイルが見つかりません (" & snapRes & ")"
        End If

        snapJson = ReadUtf8TextFile(snapPath)
        Set snapNodes = JsonConverter.ParseJson(snapJson)

        foundNode = False
        For Each node In snapNodes
            If TypeName(node) = "Dictionary" Then
                If node.Exists("id") Then
                    If CStr(node("id")) = "btnPopupDl" And TypeName(node("boundingBox")) = "Dictionary" Then
                        Set snapBox = node("boundingBox")
                        foundNode = True
                        Exit For
                    End If
                End If
            End If
        Next node

        If Not foundNode Then
            Err.Raise 999, "TEST", "検証D06-1失敗: DOMSnapshot内に #btnPopupDl の boundingBox が見つかりません"
        End If

        dx = Abs(CDbl(snapBox("x")) - CDbl(jsRect("x")))
        dy = Abs(CDbl(snapBox("y")) - CDbl(jsRect("y")))
        dw = Abs(CDbl(snapBox("width")) - CDbl(jsRect("width")))
        dh = Abs(CDbl(snapBox("height")) - CDbl(jsRect("height")))
        Debug.Print " -> [D06-1] DPR=" & jsRect("dpr") & _
            " | JS=(" & Round(jsRect("x"), 1) & "," & Round(jsRect("y"), 1) & "," & Round(jsRect("width"), 1) & "x" & Round(jsRect("height"), 1) & ")" & _
            " | Snapshot=(" & snapBox("x") & "," & snapBox("y") & "," & snapBox("width") & "x" & snapBox("height") & ")"
        If dx > 3# Or dy > 3# Or dw > 3# Or dh > 3# Then
            Err.Raise 999, "TEST", "検証D06-1失敗: DOMSnapshot座標がCSS論理座標と乖離しています (DPR=" & jsRect("dpr") & _
                ", 誤差 dx=" & Round(dx, 2) & ", dy=" & Round(dy, 2) & ", dw=" & Round(dw, 2) & ", dh=" & Round(dh, 2) & ")"
        End If
        Debug.Print " ◆ [OK] 検証D06-1: DOMSnapshotのboundingBoxがCSS論理座標へ正常正規化されています (最大誤差 <= 3px)"
    Else
        Debug.Print " !! [スキップ] 検証D06-1: CDP無効モードのためスキップ"
    End If

    ' (D06-2) iframe内要素(#dsp_IP999SC~tfdKaisiBi) の Test-WebPointReverse 絶対論理座標検証
    ' iframe枠の位置＋枠線幅(clientLeft/Top)＋子要素位置から、トップ画面基準の論理座標とピッカー投入用の物理Client座標を算出するJS
    jsCode = ""
    jsCode = jsCode & "const frm = document.getElementById('ipk_mock_frame');" & vbLf                   ' 1. 親iframe要素を取得
    jsCode = jsCode & "const fr  = frm.getBoundingClientRect();" & vbLf                                 ' 2. 親iframeの表示位置(論理座標)を取得
    jsCode = jsCode & "const el  = frm.contentDocument.getElementById('dsp_IP999SC~tfdKaisiBi');" & vbLf        ' 3. iframe内部の対象入力欄を取得
    jsCode = jsCode & "const r   = el.getBoundingClientRect();" & vbLf                                  ' 4. iframe原点からの子要素矩形(論理座標)を取得
    jsCode = jsCode & "const dpr = window.devicePixelRatio || 1;" & vbLf                                ' 5. 物理Client座標変換用のDPRを取得
    jsCode = jsCode & "const vLeft = fr.left + (frm.clientLeft || 0) + r.left;" & vbLf                  ' 6. トップ画面基準の表示X(論理) = iframe左端 + 枠線幅 + 子左端
    jsCode = jsCode & "const vTop  = fr.top  + (frm.clientTop  || 0) + r.top;" & vbLf                   ' 7. トップ画面基準の表示Y(論理) = iframe上端 + 枠線幅 + 子上端
    jsCode = jsCode & "return JSON.stringify({" & vbLf                                                  ' 8. 期待する絶対論理座標(x,y,w,h)と逆引きテスト用物理中心座標(clientX,Y)を返却
    jsCode = jsCode & "  x: vLeft + (window.scrollX || 0)," & vbLf
    jsCode = jsCode & "  y: vTop  + (window.scrollY || 0)," & vbLf
    jsCode = jsCode & "  width:   r.width," & vbLf
    jsCode = jsCode & "  height:  r.height," & vbLf
    jsCode = jsCode & "  clientX: Math.round((vLeft + r.width  / 2) * dpr)," & vbLf
    jsCode = jsCode & "  clientY: Math.round((vTop  + r.height / 2) * dpr)" & vbLf
    jsCode = jsCode & "});"
    frmRectJson = rpaEngine.RunAction("Invoke-WebScript", CreateParams("Js", jsCode))
    Set frmRect = JsonConverter.ParseJson(frmRectJson)

    revRes = rpaEngine.RunAction("Test-WebPointReverse", CreateParams("ClientX", CLng(frmRect("clientX")), "ClientY", CLng(frmRect("clientY"))))
    Set revDict = JsonConverter.ParseJson(revRes)
    If Not CBool(revDict("isInsideFrame")) Then
        Err.Raise 999, "TEST", "検証D06-2失敗: iframe内要素で isInsideFrame が True になっていません (" & revRes & ")"
    End If
    Set revBox = revDict("boundingBox")
    dx = Abs(CDbl(revBox("x")) - CDbl(frmRect("x")))
    dy = Abs(CDbl(revBox("y")) - CDbl(frmRect("y")))
    dw = Abs(CDbl(revBox("width")) - CDbl(frmRect("width")))
    dh = Abs(CDbl(revBox("height")) - CDbl(frmRect("height")))
    Debug.Print " -> [D06-2] iframe内要素 Selector=" & revDict("selector") & _
                " | 期待=(" & Round(frmRect("x"), 1) & "," & Round(frmRect("y"), 1) & "," & Round(frmRect("width"), 1) & "x" & Round(frmRect("height"), 1) & ")" & _
                " | 実測=(" & revBox("x") & "," & revBox("y") & "," & revBox("width") & "x" & revBox("height") & ")"
    If dx > 3# Or dy > 3# Or dw > 3# Or dh > 3# Then
        Err.Raise 999, "TEST", "検証D06-2失敗: iframe内要素の絶対論理座標が乖離しています (誤差 dx=" & Round(dx, 2) & ", dy=" & Round(dy, 2) & ")"
    End If
    Debug.Print " ◆ [OK] 検証D06-2: iframe内要素のisInsideFrame判定と絶対論理座標が正常一致しました"

    ' ==========================================================================
    ' 【検証 D07】Convert-DomSnapshotFlat の iframe 内テキスト結合オフセット検証 (Lib-WebDebug)
    ' ==========================================================================
    Debug.Print " >> [検証D07] iframeページの DOMSnapshot 出力を検証..."
    If isCdpEnabled Then
        targetUrl = "https://the-internet.herokuapp.com/iframe"
        rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
        rpaEngine.RunAction "Wait-WebPageLoad", CreateParams("TimeoutSec", cTimeout20)
        rpaEngine.RunAction "Wait-WebElementInFrame", CreateParams("FrameSelector", "#mce_0_ifr", "ElementSelector", "body#tinymce")

        result = rpaEngine.RunAction("Export-WebDomSnapshot", CreateParams("Prefix", "Test_IframeSnapshot"))
        snapPath = ""
        If InStr(result, ": ") > 0 Then snapPath = Trim$(Mid$(result, InStr(result, ": ") + 2))
        If snapPath = "" Or Dir(snapPath) = "" Then
            Err.Raise 999, "TEST", "検証D07失敗: iframe DOMSnapshotファイルが見つかりません (" & result & ")"
        End If
        snapJson = ReadUtf8TextFile(snapPath)
        If InStr(snapJson, "Your content goes here.") = 0 Then
            Err.Raise 999, "TEST", "検証D07失敗: iframe内テキストがDOMSnapshotへ結合されていません (" & snapPath & ")"
        End If
        Debug.Print " ◆ [OK] 検証D07: iframe内テキスト結合を含む DOMSnapshot 出力を確認 (" & result & ")"
    Else
        Debug.Print " !! [スキップ] 検証D07: CDP無効モードのためスキップ"
    End If

    TEST_Part94 = True
    Exit Function
ErrorHandler:
    ' --- 共通エラー処理(現在のプロシージャ名) ---
    Call HandleError_Type1("TEST_Part94")
    TEST_Part94 = False
End Function

' --- UTF-8テキストファイルの読み込みヘルパー (BOM自動除去対応) ---
Private Function ReadUtf8TextFile(ByVal filePath As String) As String
    Dim stm As Object
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 2 ' adTypeText
    stm.Charset = "UTF-8"
    stm.Open
    stm.LoadFromFile filePath
    ReadUtf8TextFile = stm.ReadText(-1)
    stm.Close
    Set stm = Nothing
    If Left$(ReadUtf8TextFile, 1) = ChrW(&HFEFF) Then
        ReadUtf8TextFile = Mid$(ReadUtf8TextFile, 2)
    End If
End Function

' ==============================================================================
' 【単発確認】B-3: プロセス予期せぬ終了(Err 998)後の psProcess 解放 -> 後続 Err 996 検証
' ==============================================================================
Sub Test_B3_ProcessExitGuard()
    Dim eng As New Ps_Engine
    Dim sessionId As String
    Dim enginePath As String
    Dim err1 As Long, err2 As Long

    enginePath = ThisWorkbook.Path & PS_ENGINE_LIB
    sessionId = "SESSION_B3_" & Format(Now, "yyyyMMdd_HHmmss")

    If Not eng.StartEngine(sessionId, enginePath, 0, False) Then
        MsgBox "エンジン起動失敗", vbCritical
        Exit Sub
    End If

    On Error Resume Next
    ' 1. CloseEngineを経由せず直接 Quit を送り、応答なし終了で Err 998 を発生させる
    Err.Clear
    eng.RunAction "Quit"
    err1 = Err.Number
    Debug.Print " -> [B-3 Step1] Quit直接送信時のErr: " & err1 & " (" & Err.Description & ")"

    ' 2. 終了後の追撃呼出がパイプ生エラーにならず Err 996 で統一遮断されることを確認
    Err.Clear
    eng.RunAction "Get-WebTitle"
    err2 = Err.Number
    Debug.Print " -> [B-3 Step2] 終了後追撃呼出時のErr: " & err2 & " (" & Err.Description & ")"
    On Error GoTo 0

    eng.CloseEngine
    Set eng = Nothing

    If err1 = 998 And err2 = 996 Then
        Debug.Print " ◆ [OK] 検証B-3: プロセス終了検知(998)後の psProcess 解放と後続ガード(996)を確認しました"
    Else
        Debug.Print " !! [NG] 検証B-3: 期待値(998 -> 996)と不一致 (" & err1 & " -> " & err2 & ")"
    End If
End Sub

