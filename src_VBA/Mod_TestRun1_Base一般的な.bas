Attribute VB_Name = "Mod_TestRun1_Base一般的な"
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
'   RPAエンジン テスト1 (公開サイト：基礎・汎用コンポーネント検証)
' ==============================================================================
Sub Test_Run1_Base()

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
    ' 第2引数(enginePath) : Ps_Engine_Core_v304.ps1 のフルパス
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
            " 0. ** 全パート( 10:UIA除く )一括テスト **" & vbCrLf & _
            " ---" & vbCrLf & _
            " 1. エンジン設定とキャッシュ操作" & vbCrLf & _
            " 2. ナビゲーションと取得系" & vbCrLf & _
            "     ＋ CSSセレクタによる標準DOM操作" & vbCrLf & _
            " 4. XPathによる要素操作" & vbCrLf & _
            " 5. ドロップダウン・チェックボックス" & vbCrLf & _
            " 6. JSネイティブ実行およびCDPネイティブ操作" & vbCrLf & _
            " 7. iframeとタブ(Window)管理" & vbCrLf & _
            " 8. エクスポート・証跡保存・テーブル解析" & vbCrLf & _
            " 9. サイレントダウンロードの正常系テスト" & vbCrLf & _
            " ---" & vbCrLf & _
            "10. UIA(デスクトップ操作)の正常系テスト(メモ帳を使用)" & vbCrLf & _
            " ---" & vbCrLf & _
            " a. ** TESTログ用 一括パート（1,2,3,4,5,6）**" & vbCrLf & _
            " b. ** TESTログ用 一括パート（7,8,9,10）**"
            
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
    '                     False=ハイライト処理をスキップし、本番運用時の処理速度を最優先する。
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

    ' --- (公開サイト)テスト実行 ---
    Select Case ans
        Case "0"
            If Not TEST_Part01() Then GoTo CleanUp
            Sleep 2000 ' テスト画面を目視する（以下、Sleepも同様、適時調整する）
            If Not TEST_Part02() Then GoTo CleanUp
            Sleep 2000
            If Not TEST_Part03() Then GoTo CleanUp
            Sleep 2000
            If Not TEST_Part04() Then GoTo CleanUp
            Sleep 2000
            If Not TEST_Part05() Then GoTo CleanUp
            Sleep 2000
            If Not TEST_Part06() Then GoTo CleanUp
            Sleep 2000
            If Not TEST_Part07() Then GoTo CleanUp
            Sleep 2000
            If Not TEST_Part08() Then GoTo CleanUp
            Sleep 2000
            If Not TEST_Part09() Then GoTo CleanUp
            ' ※ Part 10 は UIA(デスクトップ物理操作) のため、個別テスト("10" または "b")で対応する
'xx         Sleep 2000
'xx         If Not TEST_Part10() Then GoTo CleanUp
        Case "1"
            If TEST_Part01() Then MsgBox "テストが終了しました。", vbInformation
            GoTo CleanUp
        Case "2"
            If TEST_Part02() Then
                If TEST_Part03() Then
                    MsgBox "テストが終了しました。", vbInformation
                End If
            End If
            GoTo CleanUp
        Case "4"
            If TEST_Part04() Then MsgBox "テストが終了しました。", vbInformation
            GoTo CleanUp
        Case "5"
            If TEST_Part05() Then MsgBox "テストが終了しました。", vbInformation
            GoTo CleanUp
        Case "6"
            If TEST_Part06() Then MsgBox "テストが終了しました。", vbInformation
            GoTo CleanUp
        Case "7"
            If TEST_Part07() Then MsgBox "テストが終了しました。", vbInformation
            GoTo CleanUp
        Case "8"
            If TEST_Part08() Then MsgBox "テストが終了しました。", vbInformation
            GoTo CleanUp
        Case "9"
            If TEST_Part09() Then MsgBox "テストが終了しました。", vbInformation
            GoTo CleanUp
        Case "10"
            If TEST_Part10() Then MsgBox "テストが終了しました。", vbInformation
            GoTo CleanUp
' テストログ用一括(イミディエイト制限MAX=200行対策の分割実行)
        Case "a", "A"
            If Not TEST_Part01() Then GoTo CleanUp
            Sleep 2000
            If Not TEST_Part02() Then GoTo CleanUp
            Sleep 2000
            If Not TEST_Part03() Then GoTo CleanUp
            Sleep 2000
            If Not TEST_Part04() Then GoTo CleanUp
            Sleep 2000
            If Not TEST_Part05() Then GoTo CleanUp
            Sleep 2000
            If Not TEST_Part06() Then GoTo CleanUp
        Case "b", "B"
            If Not TEST_Part07() Then GoTo CleanUp
            Sleep 2000
            If Not TEST_Part08() Then GoTo CleanUp
            Sleep 2000
            If Not TEST_Part09() Then GoTo CleanUp
            Sleep 2000
            If Not TEST_Part10() Then GoTo CleanUp
            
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
' Part 1: エンジン設定とキャッシュ操作
' .. ハイライト設定の動的変更、デバッグメモ出力、キャッシュ全消去の検証
' ==============================================================================
Private Function TEST_Part01() As Boolean
    Debug.Print "=========================================================="
    Debug.Print "Part 1: エンジン設定とキャッシュ操作"
    Debug.Print "=========================================================="
    On Error GoTo ErrorHandler

    ' ==========================================================================
    ' ●【Clear-WebCache (キャッシュ・履歴クリアの2つのモード)】
    ' ・Mode:="CacheOnly" (省略時デフォルト): 画像や一時ディスクキャッシュのみを削除（ログインCookie等は維持）。
    ' ・Mode:="All"                         : CookieやLocalStorageを含めた全セッション履歴を初期化。
    ' ==========================================================================

    ' 1. 実行時のエンジン動作設定 (要素ハイライト機能の制御: True=有効)
    rpaEngine.RunAction "Set-EngineConfig", CreateParams("EnableHighlight", True)
    ' 2. 任意のデバッグメモをテキストファイルへ追記出力 (Logs\<SessionId>\TestMemo.txt)
    rpaEngine.RunAction "Write-DebugTextFile", CreateParams("Text", "総合テスト開始", "FileName", "TestMemo.txt")
    ' 3. まっさらな状態でテストするため、ブラウザのキャッシュ/Cookieを全消去
    rpaEngine.RunAction "Clear-WebCache", CreateParams("Mode", "All")

    TEST_Part01 = True
    Exit Function
ErrorHandler:
    ' --- 共通エラー処理(現在のプロシージャ名) ---
    Call HandleError_Type1("TEST_Part01")
    TEST_Part01 = False
End Function

' ==============================================================================
' Part 2: ナビゲーションと取得系
' .. PageLoad と DocumentReady の速度比較、URL/タイトル取得、条件待機とタイムアウト検知の検証
' ==============================================================================
Private Function TEST_Part02() As Boolean
    Debug.Print "=========================================================="
    Debug.Print "Part 2: ナビゲーションと取得系"
    Debug.Print "=========================================================="
    On Error GoTo ErrorHandler

    Dim result As String
    Dim targetUrl As String

    targetUrl = "https://the-internet.herokuapp.com/login"

    ' ==========================================================================
    ' ●【ページロード待機命令（Wait-WebPageLoad vs Wait-WebDocumentReady）の選択基準】
    ' ・Wait-WebPageLoad (原則デフォルト):
    '     親画面および同一オリジン子iframeのすべてが readyState='complete' になり、安定化待機(300ms)を終えるまで待機する。
    ' ・Wait-WebDocumentReady (高速・軽量待機):
    '     子iframeの再帰待機や追加安定化待機を省略し、親ドキュメントの readyState='complete' を確認した瞬間に即時復帰する。file://＋iframe環境や背景通信が続く画面に有効。
    ' ==========================================================================

    ' 1. TEST1: Wait-WebPageLoad (全リソース・フレーム完了待機) の計測
    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
    
    QueryPerformanceCounter startTime
    rpaEngine.RunAction "Wait-WebPageLoad", CreateParams("TimeoutSec", cTimeout20)
    QueryPerformanceCounter endTime
    elapsedTimeMs = (endTime - startTime) / freq * 1000
    Debug.Print " ◆ 計測/Wait-WebPageLoad (TimeMs) : " & Format(elapsedTimeMs, "0.00")

    ' 2. TEST2: Wait-WebDocumentReady (DOM構築完了のみの軽量待機) の計測
    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)

    QueryPerformanceCounter startTime
    rpaEngine.RunAction "Wait-WebDocumentReady", CreateParams("TimeoutSec", 30)
    QueryPerformanceCounter endTime
    elapsedTimeMs = (endTime - startTime) / freq * 1000
    Debug.Print " ◆ 計測/Wait-WebDocumentReady (TimeMs) : " & Format(elapsedTimeMs, "0.00")

    ' 3. 現在のURL (Get-WebUrl) およびページタイトル (Get-WebTitle) の取得
    result = rpaEngine.RunAction("Get-WebUrl")
    Debug.Print " ◆ URL取得: " & result
    result = rpaEngine.RunAction("Get-WebTitle")
    Debug.Print " ◆ タイトル取得: " & result

    ' ==========================================================================
    ' ●【Wait-WebUrlContains / Wait-WebTitleContains (画面遷移の文字列監視待機)】
    ' ・用途: SPA(Single Page Application)や非同期の画面更新など、画面描画後にURLやタイトルが
    '         遅れて書き換わるシステムにおいて、期待する部分文字列が含まれるまでポーリング待機する。
    ' ※ 認証エラー等で別URLへリダイレクトされた場合はタイムアウトになるため、適切な TimeoutSec を指定する。
    ' ==========================================================================
    Debug.Print "=========================================================="
    Debug.Print " >> (Part 2): 画面遷移のURL・タイトル監視テストを開始..."

    ' 4. URL包含待機の計測 ("login" が含まれるまで待機)
    targetUrl = "https://the-internet.herokuapp.com/login"
    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)

    QueryPerformanceCounter startTime
    rpaEngine.RunAction "Wait-WebUrlContains", CreateParams("Substring", "login", "TimeoutSec", 10)
    QueryPerformanceCounter endTime
    elapsedTimeMs = (endTime - startTime) / freq * 1000
    Debug.Print " ◆ 計測/Wait-WebUrlContains (TimeMs) : " & Format(elapsedTimeMs, "0.00")
    
    ' 5. タイトル包含待機の計測 ("The Internet" が含まれるまで待機)
    targetUrl = "https://the-internet.herokuapp.com/login"
    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
    
    QueryPerformanceCounter startTime
    rpaEngine.RunAction "Wait-WebTitleContains", CreateParams("Substring", "The Internet", "TimeoutSec", 10)
    QueryPerformanceCounter endTime
    elapsedTimeMs = (endTime - startTime) / freq * 1000
    Debug.Print " ◆ 計測/Wait-WebTitleContains (TimeMs) : " & Format(elapsedTimeMs, "0.00")
    
    ' ==========================================================================
    ' 6. 意図的にタイムアウトさせる異常系テスト (構造化例外 [Timeout] の捕捉確認)
    ' ※ 非同期パイプ通信の仕様上、VBA側のDebug.PrintとPowerShellからの標準出力(STDOUT)が
    '    イミディエイトウィンドウ上で前後して表示される場合がある。
    ' ==========================================================================
    Debug.Print "=========================================================="
    Debug.Print " >> (Part 2): 意図的にタイムアウトさせる異常系テスト..."
    On Error Resume Next
    ' 出現しない文字列("dummy_not_found")を3秒間待機させてタイムアウト例外を発生させる
    rpaEngine.RunAction "Wait-WebUrlContains", CreateParams("Substring", "dummy_not_found", "TimeoutSec", 3)
    If Err.Number <> 0 Then
        Debug.Print " ◆ 想定通り、タイムアウト例外を検知しました (" & Err.Description & ")"
        Err.Clear
    Else
        On Error GoTo ErrorHandler
        Err.Raise 999, "TEST", "[失敗] タイムアウト例外が発生しませんでした。"
    End If
    On Error GoTo ErrorHandler

    TEST_Part02 = True
    Exit Function
ErrorHandler:
    ' --- 共通エラー処理(現在のプロシージャ名) ---
    Call HandleError_Type1("TEST_Part02")
    TEST_Part02 = False
End Function

' ==============================================================================
' Part 3: CSSセレクタによる標準DOM操作
' .. 要素出現待機、テキスト入力、テキスト・属性取得、クリック後の要素消滅待機の検証
' ==============================================================================
Private Function TEST_Part03() As Boolean
    Debug.Print "=========================================================="
    Debug.Print "Part 3: CSSセレクタによる標準DOM操作"
    Debug.Print "=========================================================="
    On Error GoTo ErrorHandler

    Dim result As String
    
    ' ==========================================================================
    ' ●【パフォーマンス最適化のポイント（二重待機の回避）】
    ' ・Invoke-WebClick / Set-WebTextInput / Select-WebDropdown / Set-WebCheckbox / Get-WebText 等の
    '   主要なCSSアクション関数は、関数内部で自動的に Wait-WebElement (要素出現待機) を実行する。
    ' ・そのため、VBA側で直前に明示的な Wait-WebElement を呼ぶと「二重待機」の通信ロスが発生する。
    '   操作対象が明確な場合は、事前の待機を省略して直接アクション関数を呼び出すことを推奨する。
    ' ==========================================================================

    ' 1. 要素出現待機の単体計測 (※直後に Set-WebTextInput を呼ぶ場合は本来省略可能)
    QueryPerformanceCounter startTime
    rpaEngine.RunAction "Wait-WebElement", CreateParams("Selector", "#username")
    QueryPerformanceCounter endTime
    elapsedTimeMs = (endTime - startTime) / freq * 1000
    Debug.Print " ◆ 計測/Wait-WebElement (TimeMs) : " & Format(elapsedTimeMs, "0.00") & " (※アクション関数内包のため通常は省略可)"
    
    ' 2. テキストボックスへの文字入力
    rpaEngine.RunAction "Set-WebTextInput", CreateParams("Selector", "#username", "Value", "tomsmith")
    rpaEngine.RunAction "Set-WebTextInput", CreateParams("Selector", "#password", "Value", "SuperSecretPassword!")
    ' 3. 画面上のテキストを取得 (innerText)
    result = rpaEngine.RunAction("Get-WebText", CreateParams("Selector", "h2"))
    Debug.Print " ◆ H2テキスト: " & result
    ' 4. 要素の属性値(Attribute)を取得 (CSSセレクタ指定)
    result = rpaEngine.RunAction("Get-WebAttribute", CreateParams("Selector", "#username", "Attribute", "name"))
    Debug.Print " ◆ 属性取得(#usernameのname): " & result

    ' 5. クリック実行 -> クリック後に要素が非表示になる(画面遷移する)まで待機
    rpaEngine.RunAction "Invoke-WebClick", CreateParams("Selector", "button[type='submit']")
    rpaEngine.RunAction "Wait-WebElementInvisible", CreateParams("Selector", "#username")

    TEST_Part03 = True
    Exit Function
ErrorHandler:
    ' --- 共通エラー処理(現在のプロシージャ名) ---
    Call HandleError_Type1("TEST_Part03")
    TEST_Part03 = False
End Function

' ==============================================================================
' Part 4: XPathによる要素操作
' .. XPath指定での要素待機・入力・値取得・クリック・画面遷移(要素消滅)監視の検証
' ==============================================================================
Private Function TEST_Part04() As Boolean
    Debug.Print "=========================================================="
    Debug.Print "Part 4: XPathによる要素操作"
    Debug.Print "=========================================================="
    On Error GoTo ErrorHandler
    
    Dim result As String
    Dim targetUrl As String

    targetUrl = "https://the-internet.herokuapp.com/login"
    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
    rpaEngine.RunAction "Wait-WebPageLoad", CreateParams("TimeoutSec", cTimeout20)
    
    ' ==========================================================================
    ' ●【XPath系アクション関数の内包待機と Normalize-XPath (表記揺れ自動補正)】
    ' ・内包待機: Invoke-WebXPathClick / Set-WebXPathTextInput / Get-WebXPathText は、関数内部に
    '             Wait-WebXPathElement を内包しているため、事前の待機コマンド記述は省略可能。
    ' ・自動補正: 画面上のボタンテキスト前後に空白や改行が含まれる場合でも、//button[text()='Login'] のように
    '             記述すれば、エンジン内部で自動的に [contains(normalize-space(.), 'Login')] へ補正される。
    ' ==========================================================================

    ' 1. XPath指定での要素出現待機の単体計測
    QueryPerformanceCounter startTime
    rpaEngine.RunAction "Wait-WebXPathElement", CreateParams("XPath", "//input[@id='password']")
    QueryPerformanceCounter endTime
    elapsedTimeMs = (endTime - startTime) / freq * 1000
    Debug.Print " ◆ 計測/Wait-WebXPathElement (TimeMs) : " & Format(elapsedTimeMs, "0.00") & " (※アクション関数内包のため通常は省略可)"
    
    ' 2. XPath指定でのパスワード入力と現在値(value)の読み取り検証
    rpaEngine.RunAction "Set-WebXPathTextInput", CreateParams("XPath", "//input[@id='username']", "Value", "tomsmith")
    rpaEngine.RunAction "Set-WebXPathTextInput", CreateParams("XPath", "//input[@id='password']", "Value", "SuperSecretPassword!")
    result = rpaEngine.RunAction("Get-WebXPathText", CreateParams("XPath", "//input[@id='password']"))
    Debug.Print " ◆ XPathテキスト: " & result
    
    ' 3. Submitボタンをクリックしてログイン処理（画面遷移）を発火させる
    rpaEngine.RunAction "Invoke-WebXPathClick", CreateParams("XPath", "//button[@type='submit']")

    ' 4. 画面遷移の待機（消失監視）
    ' ※ 画面遷移を伴うクリック直後は、「次画面の要素が出現する」か「現画面の要素が消滅する」のを待機する。
    '    ここではパスワード入力欄が消滅することを最大5秒間監視し、次操作へのフライングを防止する。
    rpaEngine.RunAction "Wait-WebXPathElementDisappear", CreateParams("XPath", "//input[@id='password']", "TimeoutSec", 5)

    TEST_Part04 = True
    Exit Function
ErrorHandler:
    ' --- 共通エラー処理(現在のプロシージャ名) ---
    Call HandleError_Type1("TEST_Part04")
    TEST_Part04 = False
End Function

' ==============================================================================
' Part 5: ドロップダウン・チェックボックス
' .. Set-WebCheckbox によるON/OFF状態制御と Select-WebDropdown による項目選択の検証
' ==============================================================================
Private Function TEST_Part05() As Boolean
    Debug.Print "=========================================================="
    Debug.Print "Part 5: ドロップダウン・チェックボックス"
    Debug.Print "=========================================================="
    On Error GoTo ErrorHandler
    
    Dim result As String
    Dim targetUrl As String
    
    ' ==========================================================================
    ' ●【Set-WebCheckbox と Get-WebAttribute による状態確認】
    ' ・Set-WebCheckbox  : 現在のチェック状態を判定し、指定した State (True/False) と異なる場合のみ
    '                      クリックと change イベント発火を行うため、初期状態に左右されず確実に制御できる。
    ' ・Get-WebAttribute : Attribute に checked / disabled / readonly / selected を指定した場合、
    '                      HTMLの初期属性ではなく現在の動的DOMプロパティ状態("true" または "")を取得する。
    ' ==========================================================================

    ' 1. チェックボックスのON/OFF制御と状態確認
    targetUrl = "https://the-internet.herokuapp.com/checkboxes"
    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
    rpaEngine.RunAction "Wait-WebPageLoad", CreateParams("TimeoutSec", cTimeout20)

    ' 1番目のチェックボックス(初期OFF)をON(True)に設定
    rpaEngine.RunAction "Set-WebCheckbox", CreateParams("Selector", "form#checkboxes input[type='checkbox']:nth-child(1)", "State", True)
    ' 2番目のチェックボックス(初期ON)をOFF(False)に設定
    rpaEngine.RunAction "Set-WebCheckbox", CreateParams("Selector", "form#checkboxes input[type='checkbox']:nth-of-type(2)", "State", False)
    result = rpaEngine.RunAction("Get-WebAttribute", CreateParams("Selector", "form#checkboxes input[type='checkbox']:nth-child(1)", "Attribute", "checked"))
    Debug.Print " ◆ チェックボックス1の状態(checked): " & result
    
    ' 2. ドロップダウン（Select要素）のValue値指定選択と確認
    targetUrl = "https://the-internet.herokuapp.com/dropdown"
    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
    rpaEngine.RunAction "Wait-WebPageLoad", CreateParams("TimeoutSec", cTimeout20)

    rpaEngine.RunAction "Select-WebDropdown", CreateParams("Selector", "#dropdown", "Value", "2")
    result = rpaEngine.RunAction("Invoke-WebScript", CreateParams("Js", "return document.querySelector('#dropdown').value;"))
    Debug.Print " ◆ ドロップダウン選択後のValue値: " & result

    TEST_Part05 = True
    Exit Function
ErrorHandler:
    ' --- 共通エラー処理(現在のプロシージャ名) ---
    Call HandleError_Type1("TEST_Part05")
    TEST_Part05 = False
End Function

' ==============================================================================
' Part 6: JSネイティブ実行およびCDPネイティブ操作
' .. Invoke-WebScript ルーティング、Native JS実行、およびCDP(WebSocket)深層制御の検証
' ==============================================================================
Private Function TEST_Part06() As Boolean
    Debug.Print "=========================================================="
    Debug.Print "Part 6: JSネイティブ実行およびCDPネイティブ操作"
    Debug.Print "=========================================================="
    On Error GoTo ErrorHandler

    Dim result As String
    Dim targetUrl As String

    targetUrl = "https://ja.wikipedia.org/"

    ' ==========================================================================
    ' ●【JavaScript実行関数とCDP直接操作の使い分け】
    ' ・Invoke-WebScript            : JS実行の共通窓口（CDP接続時はCDP、未接続・失敗時はNativeへ自動ルーティング）。
    ' ・Invoke-WebView2NativeScript : WebView2標準API (ExecuteScriptAsync) でJSを実行する。
    ' ・Invoke-CdpScript            : WebSocket通信 (Runtime.evaluate) でJSを直接評価する。
    ' ・Invoke-CdpCommand           : CDPのJSON-RPCメソッド (Browser.getVersion等) を直接発行する。
    ' ・Set-CdpNativeTextInput / Invoke-CdpNativeClick :
    '     DOMの .click() 等ではなく、ブラウザ内部へ物理マウス・キー入力イベントを直接注入する。
    ' ==========================================================================

    ' 1. Invoke-WebScript (共通窓口によるJS評価)
    result = rpaEngine.RunAction("Invoke-WebScript", CreateParams("Js", "return document.readyState;"))
    Debug.Print " ◆ Invoke-WebScript(readyState): " & result

    ' 2. Invoke-WebView2NativeScript (WebView2標準APIによるJS評価)
    result = rpaEngine.RunAction("Invoke-WebView2NativeScript", CreateParams("Js", "return navigator.userAgent;"))
    Debug.Print " ◆ UserAgent: " & Left(result, 100) & "..."

    ' 3. CDP (Chrome DevTools Protocol) 経由での直接制御テスト
    ' ※ 標準モード(useCdpPort = 0)起動時でもエラー停止しないよう On Error Resume Next で保護する
    On Error Resume Next
    
    result = rpaEngine.RunAction("Invoke-CdpCommand", CreateParams("Method", "Browser.getVersion"))
    If Err.Number <> 0 Then
        Debug.Print " !! Invoke-CdpCommand エラー(CDP無効モードのためスキップ): " & Err.Description
        Err.Clear
    Else
        On Error GoTo ErrorHandler
        Debug.Print " ◆ CDPコマンド(Browser.getVersion): " & Left(Application.Trim(Replace(Replace(result, vbCrLf, " "), vbLf, " ")), 90) & "..."

        ' WebSocket通信によるJavaScriptの直接評価
        result = rpaEngine.RunAction("Invoke-CdpScript", CreateParams("Js", "return document.title;"))
        Debug.Print " ◆ CDP直接評価(Title): " & result
        
        rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
        rpaEngine.RunAction "Wait-WebPageLoad", CreateParams("TimeoutSec", cTimeout20)
        
        ' DOMイベント（UI操作）に依存せず、裏側から直接値を注入・クリックする
        rpaEngine.RunAction "Set-CdpNativeTextInput", CreateParams("Selector", "#searchInput", "Value", "RPA")
        rpaEngine.RunAction "Invoke-CdpNativeClick", CreateParams("Selector", "#searchform button")
        rpaEngine.RunAction "Wait-WebPageLoad", CreateParams("TimeoutSec", cTimeout20)
    End If
    
    ' エラーハンドリングを標準に戻す
    On Error GoTo ErrorHandler

    TEST_Part06 = True
    Exit Function
ErrorHandler:
    ' --- 共通エラー処理(現在のプロシージャ名) ---
    Call HandleError_Type1("TEST_Part06")
    TEST_Part06 = False
End Function

' ==============================================================================
' Part 7: iframeとタブ(Window)管理
' .. iframe内要素の明示的操作、仮想タブ(ポップアップ)の捕獲・切り替え・自動破棄の検証
' ==============================================================================
Private Function TEST_Part07() As Boolean
    Debug.Print "=========================================================="
    Debug.Print "Part 7: iframeとタブ(Window)管理"
    Debug.Print "=========================================================="
    On Error GoTo ErrorHandler
    
    Dim result As String
    Dim targetUrl As String

    targetUrl = "https://the-internet.herokuapp.com/iframe"
    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
    rpaEngine.RunAction "Wait-WebPageLoad", CreateParams("TimeoutSec", cTimeout20)
    
    ' 1. 特定のiframeを指定した要素出現待機とクリック操作
    rpaEngine.RunAction "Wait-WebElementInFrame", CreateParams("FrameSelector", "#mce_0_ifr", "ElementSelector", "body#tinymce")
    rpaEngine.RunAction "Invoke-WebClickInFrame", CreateParams("FrameSelector", "#mce_0_ifr", "ElementSelector", "body#tinymce")

    ' 2. 現在認識している全てのタブ・ウィンドウ情報をJSON配列で取得する
    result = rpaEngine.RunAction("List-Tabs")
    Debug.Print " ◆ タブ一覧: " & Left(result, 100) & "..."
    
    ' 3. タブのフォーカス制御テスト (TabId指定およびタイトル部分一致指定)
    rpaEngine.RunAction "Set-ActiveTab", CreateParams("TabId", "P01")
    rpaEngine.RunAction "Switch-Tab", CreateParams("TabId", "P01")
    rpaEngine.RunAction "Switch-TabByTitle", CreateParams("TitleSubstring", "The Internet")

    ' ==========================================================================
    ' ●【仮想タブ（ポップアップ捕獲）と自動クリーンアップの仕組み】
    ' ・window.open や target="_blank" による別ウィンドウ要求をエンジン内部で仮想タブとして捕獲し、
    '   Switch-TabByTitle で操作対象を切り替えた後、window.close() で親画面(P01)へ自動復帰する。
    ' ==========================================================================
    targetUrl = "https://the-internet.herokuapp.com/windows"
    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
    rpaEngine.RunAction "Wait-WebPageLoad", CreateParams("TimeoutSec", cTimeout20)

    ' 4. リンクをクリックして新規ウィンドウ(仮想タブ)を開く
    rpaEngine.RunAction "Invoke-WebClick", CreateParams("Selector", ".example a")
    Sleep 1500
    result = rpaEngine.RunAction("List-Tabs")
    Debug.Print " ◆ 新規タブ捕獲後のタブ一覧: " & result

    ' 5. 新規タブへ切り替えて文字を取得し、window.close() で閉じて親タブへ戻る
    rpaEngine.RunAction "Switch-TabByTitle", CreateParams("TitleSubstring", "New Window")
    result = rpaEngine.RunAction("Get-WebText", CreateParams("Selector", "h3"))
    Debug.Print " ◆ 新規仮想タブ内のH3テキスト: " & result
    rpaEngine.RunAction "Invoke-WebScript", CreateParams("Js", "window.close();")
    Sleep 800

    TEST_Part07 = True
    Exit Function
ErrorHandler:
    ' --- 共通エラー処理(現在のプロシージャ名) ---
    Call HandleError_Type1("TEST_Part07")
    TEST_Part07 = False
End Function

' ==============================================================================
' Part 8: エクスポート・証跡保存・テーブル解析
' .. Webテーブルのメモリ高速展開および全8種のデバッグ証跡出力の検証
' ==============================================================================
Private Function TEST_Part08() As Boolean
    Debug.Print "=========================================================="
    Debug.Print "Part 8: エクスポート・証跡保存・テーブル解析"
    Debug.Print "=========================================================="
    On Error GoTo ErrorHandler

    Dim result As String
    Dim targetUrl As String

    Dim rawData As String
    Dim rows() As String
    Dim cols() As String
    Dim i As Integer

    targetUrl = "https://the-internet.herokuapp.com/tables"
    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
    rpaEngine.RunAction "Wait-WebPageLoad", CreateParams("TimeoutSec", cTimeout20)
    rpaEngine.RunAction "Wait-WebElement", CreateParams("Selector", "table#table1")

    ' ==========================================================================
    ' ●【Export-WebTableToCsv によるテーブル高速取得】
    ' ・FileName に "" (空文字) を指定することで、ディスクへのファイル出力を行わず、
    '   行区切り "<R>"・列区切り "<T>" の文字列としてメモリ上に高速展開する。
    ' ※ rowspan/colspan の結合セルを展開して取得する場合は、パラメータに "ExpandMergedCells", True を追加する。
    ' ==========================================================================
    QueryPerformanceCounter startTime
    rawData = rpaEngine.RunAction("Export-WebTableToCsv", CreateParams("Selector", "table#table1", "FileName", ""))
    QueryPerformanceCounter endTime
    elapsedTimeMs = (endTime - startTime) / freq * 1000
    Debug.Print " ◆ 計測/Export-WebTableToCsv (TimeMs) : " & Format(elapsedTimeMs, "0.00")
    
    ' 受け取ったテーブル文字列（<R>と<T>区切り）をVBAの配列にパースする
    If rawData <> "" Then
        rows = Split(rawData, "<R>")
        Debug.Print " -> 配列サイズ(行数): " & UBound(rows) + 1
        For i = 0 To UBound(rows)
            cols = Split(rows(i), "<T>")
            If UBound(cols) >= 0 Then
                Debug.Print "    行" & (i + 1) & " の A列: [" & cols(0) & "]"
            End If
        Next i
    End If

    ' ==========================================================================
    ' ●【デバッグ・証跡ファイルの生成（Logs\<SessionId>\ フォルダへ出力）】
    ' ・引数名が Prefix の関数はタイムスタンプと拡張子が自動付与されるため拡張子なしで指定する。
    ' ・引数名が FileName の関数は指定したファイル名（.csv 等）で保存される。
    ' ==========================================================================
    rpaEngine.RunAction "Export-WebHtml", CreateParams("Prefix", "Test_WebHtml")
    rpaEngine.RunAction "Export-WebScreenshot", CreateParams("Prefix", "Test_WebScreenshot")
    rpaEngine.RunAction "Export-WebElementsToCsv", CreateParams("FileName", "Test_WebElements.csv")
    rpaEngine.RunAction "Export-WebFrameTreeToCsv", CreateParams("FileName", "Test_WebFrameTree.csv")
    rpaEngine.RunAction "Export-WindowScreenshot", CreateParams("Prefix", "Test_WindowScreenshot")
    rpaEngine.RunAction "Export-WindowHierarchyToCsv", CreateParams("FileName", "Test_WindowHierarchy.csv")

    ' CDPを利用したDOMツリー構造・座標スナップショットとレイアウト情報のJSON保存（CDP無効時はスキップ）
    On Error Resume Next
    result = rpaEngine.RunAction("Invoke-CdpCommand", CreateParams("Method", "Browser.getVersion"))
    If Err.Number <> 0 Then
        Debug.Print " !! Invoke-CdpCommand エラー(CDP無効モードのためSnapshot/Layout出力をスキップ)"
        Err.Clear
    Else
        On Error GoTo ErrorHandler
        rpaEngine.RunAction "Export-WebDomSnapshot", CreateParams("Prefix", "Test_DomSnapshot")
        rpaEngine.RunAction "Export-WebLayoutDump", CreateParams("Prefix", "Test_LayoutDump")
    End If
    On Error GoTo ErrorHandler

    TEST_Part08 = True
    Exit Function
ErrorHandler:
    ' --- 共通エラー処理(現在のプロシージャ名) ---
    Call HandleError_Type1("TEST_Part08")
    TEST_Part08 = False
End Function

' ==============================================================================
' Part 9: サイレントダウンロードの正常系テスト
' .. Enable-SilentDownload による保存ダイアログ抑止と Wait-FileDownload による完了監視の検証
' ==============================================================================
Private Function TEST_Part09() As Boolean
    Debug.Print "=========================================================="
    Debug.Print "Part 9: サイレントダウンロードの正常系テスト"
    Debug.Print "=========================================================="
    On Error GoTo ErrorHandler

    Dim result As String
    Dim targetUrl As String
    Dim saveDir As String
    Dim saveFileName As String
    Dim fullSavePath As String
    
    Dim targetHref As String
    Dim ext As String

    targetUrl = "https://the-internet.herokuapp.com/download"
    saveDir = ThisWorkbook.Path & "\RPA_Downloads"
    If Dir(saveDir, vbDirectory) = "" Then MkDir saveDir
    
    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
    rpaEngine.RunAction "Wait-WebPageLoad", CreateParams("TimeoutSec", cTimeout20)

    ' 1. クリック前にリンクの href 属性を取得し、拡張子を切り出す
    targetHref = rpaEngine.RunAction("Get-WebAttribute", CreateParams("XPath", "//div[@class='example']/a[1]", "Attribute", "href"))
    If InStrRev(targetHref, ".") > 0 Then
        ext = Mid(targetHref, InStrRev(targetHref, ".")) ' 例: ".jpg", ".png", ".pdf" など
    Else
        ext = ".bin" ' 拡張子不明時のフォールバック
    End If
    
    ' 2. 動的に取得した拡張子を使って保存パスを組み立てる（同名ファイルがあれば事前削除）
    saveFileName = "SilentTest_" & Format(Now, "HHmmss") & ext
    fullSavePath = saveDir & "\" & saveFileName
    If Dir(fullSavePath) <> "" Then Kill fullSavePath

    QueryPerformanceCounter startTime
    ' 3. DLダイアログを強制バイパスするサイレント設定の有効化
    rpaEngine.RunAction "Enable-SilentDownload", CreateParams("DownloadDirectory", saveDir, "FileName", saveFileName)
    ' 4. ダウンロードリンクをクリックして発火
    rpaEngine.RunAction "Invoke-WebXPathClick", CreateParams("XPath", "//div[@class='example']/a[1]")
    ' 5. 一時ファイル (.crdownload) の消滅とファイルロック解除を監視
    result = rpaEngine.RunAction("Wait-FileDownload", CreateParams("FilePath", fullSavePath, "TimeoutSec", 30))
    QueryPerformanceCounter endTime
    elapsedTimeMs = (endTime - startTime) / freq * 1000
    Debug.Print " ◆ 計測/Wait-FileDownload (TimeMs) : " & Format(elapsedTimeMs, "0.00")

    If Dir(fullSavePath) <> "" Then
        Debug.Print " ◆ 保存/SilentDownload (" & fullSavePath & ")"
    Else
        Err.Raise 999, "TEST", "ダウンロードされたファイルが見つかりません"
    End If
    
    TEST_Part09 = True
    Exit Function
ErrorHandler:
    ' --- 共通エラー処理(現在のプロシージャ名) ---
    Call HandleError_Type1("TEST_Part09")
    TEST_Part09 = False
End Function

' ==============================================================================
' Part 10: UIA(デスクトップ操作) の正常系テスト (メモ帳を使用)
' .. 外部アプリの前面化、Invoke-UiaAction (Pattern/Safe自動フォールバック)、保存ダイアログ制御の検証
' ==============================================================================
Private Function TEST_Part10() As Boolean
    Debug.Print "=========================================================="
    Debug.Print "Part 10: UIA(デスクトップ操作) の正常系テスト (メモ帳を使用)"
    Debug.Print "=========================================================="
    On Error GoTo ErrorHandler
    
    Dim result As String
    Dim saveDir As String
    Dim saveFileName As String
    Dim fullSavePath As String
    Dim ws As Object
    Dim notepadPid As Double

    saveDir = ThisWorkbook.Path & "\RPA_Downloads"
    If Dir(saveDir, vbDirectory) = "" Then MkDir saveDir
    saveFileName = "UIA_SaveTest.txt"
    fullSavePath = saveDir & "\" & saveFileName

    If Dir(fullSavePath) <> "" Then Kill fullSavePath

    Set ws = CreateObject("WScript.Shell")

    ' 1. メモ帳の起動とフォーカス確保 (Switch-AppWindow)
    notepadPid = Shell("notepad.exe", vbNormalFocus)
    Sleep 1000 ' 起動待機
    
    On Error Resume Next
    rpaEngine.RunAction "Switch-AppWindow", CreateParams("Name", "メモ")
    If Err.Number <> 0 Then
        Err.Clear
        rpaEngine.RunAction "Switch-AppWindow", CreateParams("Name", "Notepad")
    End If
    On Error GoTo ErrorHandler
    Sleep 500
    
    ' 2. テキスト入力して「名前を付けて保存(Ctrl+S)」ショートカットを発行
    ws.SendKeys "RPA UIA Full Action Test", True
    Sleep 500
    ws.SendKeys "^s", True
    Sleep 1000
    
    ' ==========================================================================
    ' ●【Invoke-UiaAction の重要パラメータ解説】
    ' ・Action      : 実行する操作 ("Click", "Input", "GetText", "GetValue")
    ' ・Name        : UI要素の表示名 (例: "キャンセル")。AutomationId指定時は省略可（互換用に "*" 指定も可）。
    ' ・AutomationId: アプリ内部で定義された不変のID (例: メモ帳のファイル名入力欄は "1001")。
    '                 表示名(Name)が変わってもOS言語等の影響を受けないため、確実な指定方法となる。
    ' ・Mode        : 操作の実行方式 ("Pattern" または "Safe")
    '   - "Pattern" (推奨): UIA内部APIを呼び出し、裏側で処理を実行する。
    '                       ※ Windows 11等の仕様変更でPattern操作が拒否された場合でも、エンジンが自動検知して
    '                          「Safe」モード(物理操作)へフォールバック(救済)する仕組みが組み込まれている。
    '   - "Safe"          : 最初から物理的なマウスクリックやキーボード入力をシミュレートする。
    ' ==========================================================================
    
    ' 3. Name指定による取得 (キャンセルボタンのテキストを取得)
    result = rpaEngine.RunAction("Invoke-UiaAction", CreateParams("Action", "GetText", "Name", "キャンセル", "TimeoutSec", 5))
    Debug.Print " ◆ UIAボタン取得: " & result
    Sleep 500
    ' 4. AutomationId指定 ＋ Mode="Pattern" (裏側からファイル名をセット、非対応時はSafeへ自動フォールバック)
    rpaEngine.RunAction "Invoke-UiaAction", CreateParams("Action", "Input", "Name", "*", "AutomationId", "1001", "Value", "PatternInput.txt", "Mode", "Pattern", "TimeoutSec", 5)
    Sleep 500
    ' 5. 値の取得検証 (GetValue)
    result = rpaEngine.RunAction("Invoke-UiaAction", CreateParams("Action", "GetValue", "Name", "*", "AutomationId", "1001", "TimeoutSec", 5))
    Debug.Print " ◆ UIA入力値取得: " & result
    Sleep 500
    ' 6. AutomationId指定 ＋ Mode="Safe" (物理キーボード入力のエミュレートで値を上書き)
    rpaEngine.RunAction "Invoke-UiaAction", CreateParams("Action", "Input", "Name", "*", "AutomationId", "1001", "Value", "SafeInput.txt", "Mode", "Safe", "TimeoutSec", 5)
    Sleep 500
    ' 7. Name指定 ＋ Mode="Pattern" によるクリック (キャンセルボタンを押して一旦ダイアログを閉じる)
    rpaEngine.RunAction "Invoke-UiaAction", CreateParams("Action", "Click", "Name", "キャンセル", "Mode", "Pattern", "TimeoutSec", 5)
    Sleep 1000
    ' 8. 再度保存ダイアログを開き、Invoke-UiaSafeSaveAs でフルパス指定保存を実行
    rpaEngine.RunAction "Invoke-DesktopSendKeys", CreateParams("Keys", "^s", "WaitMs", 1000)
    rpaEngine.RunAction "Invoke-UiaSafeSaveAs", CreateParams("FilePath", fullSavePath, "TimeoutSec", 10)
    If Dir(fullSavePath) <> "" Then
        Debug.Print " ◆ 保存/UiaSafeSaveAs (" & fullSavePath & ")"
    Else
        Err.Raise 999, "TEST", "UIA保存されたファイルが見つかりません"
    End If

    Debug.Print " !! テスト用に起動したメモ帳プロセス(PID:" & CLng(notepadPid) & ")を終了します..."
    ' 他に開いているメモ帳を巻き込まないようPID指定で終了する（Win11等で単一タブ分離された場合はAlt+F4で閉じる）
    On Error Resume Next
    rpaEngine.RunAction "Invoke-DesktopSendKeys", CreateParams("Keys", "%{F4}", "WaitMs", 300)
    Shell "cmd.exe /c taskkill /F /PID " & CLng(notepadPid) & " /T", vbHide
    On Error GoTo ErrorHandler
    Set ws = Nothing

    TEST_Part10 = True
    Exit Function
ErrorHandler:
    ' --- 共通エラー処理(現在のプロシージャ名) ---
    Call HandleError_Type1("TEST_Part10")
    On Error Resume Next
    If notepadPid > 0 Then
        rpaEngine.RunAction "Invoke-DesktopSendKeys", CreateParams("Keys", "{ESC}", "WaitMs", 200)
        rpaEngine.RunAction "Invoke-DesktopSendKeys", CreateParams("Keys", "%{F4}", "WaitMs", 200)
        Shell "cmd.exe /c taskkill /F /PID " & CLng(notepadPid) & " /T", vbHide
    End If
    Set ws = Nothing

    TEST_Part10 = False
End Function
