Attribute VB_Name = "Mod_TestRun3_Base拡張機能"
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
'   RPAエンジン テスト3 (拡張機能：仮想タブDL・業務複合UI・v304検証)
' ==============================================================================
Sub Test_Run3_Base()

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
            " 0. ** 全パート( --:除く )一括テスト **" & vbCrLf & _
            " ---" & vbCrLf & _
            "22. 仮想タブ（ポップアップ）でのサイレントDL自動継承" & vbCrLf & _
            "23. 業務システム複合UI拡張＆オーバーライト・帳票DL" & vbCrLf & _
            "24. 標準ダイアログ制御/ キー送信/ NetworkIdle待機" & vbCrLf & _
            "25. 拡張機能 (一括高速入力/ 複数ページ自動めくり)" & vbCrLf & _
            " ---" & vbCrLf & _
            " a. ** TESTログ用 一括パート（22,23）**" & vbCrLf & _
            " b. ** TESTログ用 一括パート（24,25）**"
  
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
            If Not TEST_Part22() Then GoTo CleanUp
            Sleep 2000 ' テスト画面を目視する（以下、Sleepも同様、適時調整する）
            If Not TEST_Part23() Then GoTo CleanUp
            Sleep 2000
            If Not TEST_Part24() Then GoTo CleanUp
            Sleep 2000
            If Not TEST_Part25() Then GoTo CleanUp
        Case "22"
            If TEST_Part22() Then MsgBox "テストが終了しました。", vbInformation
            GoTo CleanUp
        Case "23"
            If TEST_Part23() Then MsgBox "テストが終了しました。", vbInformation
            GoTo CleanUp
        Case "24"
            If TEST_Part24() Then MsgBox "テストが終了しました。", vbInformation
            GoTo CleanUp
        Case "25"
            If TEST_Part25() Then MsgBox "テストが終了しました。", vbInformation
            GoTo CleanUp
' テストログ用一括(イミディエイト制限MAX=200行対策の分割実行)
        Case "a", "A"
            If Not TEST_Part22() Then GoTo CleanUp
            Sleep 2000
            If Not TEST_Part23() Then GoTo CleanUp
        Case "b", "B"
            If Not TEST_Part24() Then GoTo CleanUp
            Sleep 2000
            If Not TEST_Part25() Then GoTo CleanUp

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
' Part 22: 仮想タブ（ポップアップ）でのサイレントDL自動継承テスト
' .. 別ウィンドウ要求(target="_blank" / window.open)時のDL設定自動継承と自動復帰の検証
' ==============================================================================
Private Function TEST_Part22() As Boolean
    Debug.Print "=========================================================="
    Debug.Print "Part 22: 仮想タブ（ポップアップ）でのサイレントDL自動継承テスト"
    Debug.Print "=========================================================="
    On Error GoTo ErrorHandler

    Dim result As String
    Dim targetUrl As String
    Dim sandboxPath As String
    Dim saveDir As String
    Dim saveFileName As String
    Dim fullSavePath As String
    Dim targetHref As String
    Dim ext As String

    saveDir = ThisWorkbook.Path & "\RPA_Downloads"
    If Dir(saveDir, vbDirectory) = "" Then MkDir saveDir

    ' ==========================================================================
    ' ●【TEST 1：公開サイト (herokuapp) における target="_blank" 仮想タブDL検証】
    ' ・ダウンロードリンクに動的に target="_blank" 属性を付与してからクリックし、
    '   新規仮想タブ（別ウィンドウ要求）経由でも親画面の Enable-SilentDownload 設定が
    '   自動継承されて指定ファイル名でサイレント保存されるかを検証する。
    ' ==========================================================================
    Debug.Print " >> TEST1: 公開サイト (herokuapp/download) で target='_blank' 経由のDL検証..."
    targetUrl = "https://the-internet.herokuapp.com/download"
    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
    rpaEngine.RunAction "Wait-WebPageLoad", CreateParams("TimeoutSec", cTimeout20)

    ' 1番目のリンクから拡張子を取得し、保存ファイル名を決定
    targetHref = rpaEngine.RunAction("Get-WebAttribute", CreateParams("XPath", "//div[@class='example']/a[1]", "Attribute", "href"))
    If InStrRev(targetHref, ".") > 0 Then
        ext = Mid(targetHref, InStrRev(targetHref, "."))
    Else
        ext = ".bin"
    End If

    saveFileName = "PopupPublic_" & Format(Now, "HHmmss") & ext
    fullSavePath = saveDir & "\" & saveFileName
    If Dir(fullSavePath) <> "" Then Kill fullSavePath

    ' 1. 親画面(P01)でサイレントダウンロードを事前予約
    rpaEngine.RunAction "Enable-SilentDownload", CreateParams("DownloadDirectory", saveDir, "FileName", saveFileName)

    ' 2. 1番目のダウンロードリンクに target="_blank" を付与（別ウィンドウ要求を強制発生させる）
    rpaEngine.RunAction "Invoke-WebScript", CreateParams("Js", _
        "const a = document.querySelector('.example a'); if(a) { a.setAttribute('target', '_blank'); } return true;")

    QueryPerformanceCounter startTime
    ' 3. リンクをクリックし、ファイル保存完了を待機
    rpaEngine.RunAction "Invoke-WebXPathClick", CreateParams("XPath", "//div[@class='example']/a[1]")
    result = rpaEngine.RunAction("Wait-FileDownload", CreateParams("FilePath", fullSavePath, "TimeoutSec", 30))
    QueryPerformanceCounter endTime
    elapsedTimeMs = (endTime - startTime) / freq * 1000
    Debug.Print " ◆ 計測/公開サイト仮想タブDL (TimeMs) : " & Format(elapsedTimeMs, "0.00")

    If Dir(fullSavePath) <> "" Then
        Debug.Print " ◆ [OK] 保存/公開サイト仮想タブDL: " & fullSavePath
    Else
        Err.Raise 999, "TEST", "公開サイトでの仮想タブDLファイルが見つかりません"
    End If

    ' 念のため親タブ(P01)をアクティブに戻しておく
    rpaEngine.RunAction "Switch-Tab", CreateParams("TabId", "P01")
    Sleep 1000

    ' ==========================================================================
    ' ●【TEST 2：ローカル sandbox (13_popup_dl_and_custom_ui.html) による業務システム再現検証】
    ' ・業務システムで頻出する「ボタンを押すと window.open で子画面（仮想タブ）が開き、
    '   子画面側で帳票（CSV等）の自動ダウンロードが発火した後、window.close で自動的に閉じて
    '   親画面へ復帰する」一連のライフサイクルを検証する。
    ' ==========================================================================
    Debug.Print "=========================================================="
    Debug.Print " >> TEST2: ローカル (13_popup_dl_and_custom_ui.html) で子画面自動DL＆自動クローズ検証..."
    sandboxPath = Replace(ThisWorkbook.Path & "\sandbox\", "\", "/")

    targetUrl = "file:///" & sandboxPath & "13_popup_dl_and_custom_ui.html"
    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
    rpaEngine.RunAction "Wait-WebPageLoad"

    saveFileName = "PopupLocal_Report_" & Format(Now, "HHmmss") & ".csv"
    fullSavePath = saveDir & "\" & saveFileName
    If Dir(fullSavePath) <> "" Then Kill fullSavePath

    ' 1. 親画面(P01)で保存ファイル名を更新予約
    rpaEngine.RunAction "Enable-SilentDownload", CreateParams("DownloadDirectory", saveDir, "FileName", saveFileName)

    QueryPerformanceCounter startTime
    ' 2. 「帳票出力」ボタンをクリック（→ 仮想タブ生成 → 自動DL発火 → 自動window.close）
    rpaEngine.RunAction "Invoke-WebClick", CreateParams("Selector", "#btnPopupDl")

    ' 3. 仮想タブ側で発火したダウンロードの完了を待機
    result = rpaEngine.RunAction("Wait-FileDownload", CreateParams("FilePath", fullSavePath, "TimeoutSec", 30))
    QueryPerformanceCounter endTime
    elapsedTimeMs = (endTime - startTime) / freq * 1000
    Debug.Print " ◆ 計測/ローカル仮想タブ自動DL (TimeMs) : " & Format(elapsedTimeMs, "0.00")

    If Dir(fullSavePath) <> "" Then
        Debug.Print " ◆ [OK] 保存/ローカル仮想タブDL: " & fullSavePath
    Else
        Err.Raise 999, "TEST", "ローカル仮想タブDLファイルが見つかりません"
    End If

    ' 4. 子ウィンドウの自動クローズと親タブ(P01)への自動復帰を確認
    Sleep 1200
    result = rpaEngine.RunAction("List-Tabs")
    Debug.Print " ◆ 自動クローズ後のタブ一覧: " & result
    result = rpaEngine.RunAction("Get-WebText", CreateParams("Selector", "#statusMsg"))
    Debug.Print " ◆ 親画面(P01)のステータステキスト: " & result

    TEST_Part22 = True
    Exit Function
ErrorHandler:
    ' --- 共通エラー処理(現在のプロシージャ名) ---
    Call HandleError_Type1("TEST_Part22")
    TEST_Part22 = False
End Function

' ==============================================================================
' Part 23: 業務システム複合UI拡張 ＆ オーバーライト・帳票DL統合テスト
' .. 2層構造和暦日付・readonlyペア要素・ダミーボタン制御・同名関数上書き委譲の検証
' ==============================================================================
Private Function TEST_Part23() As Boolean
    Debug.Print "=========================================================="
    Debug.Print "Part 23: 業務システム複合UI拡張 ＆ オーバーライト・帳票DL統合テスト"
    Debug.Print "=========================================================="
    On Error GoTo ErrorHandler

    Dim result As String
    Dim targetUrl As String
    Dim sandboxPath As String
    Dim saveDir As String
    Dim saveFileName As String
    Dim fullSavePath As String

    saveDir = ThisWorkbook.Path & "\RPA_Downloads"
    If Dir(saveDir, vbDirectory) = "" Then MkDir saveDir

    ' サンドボックス（ローカルHTML）の絶対パスを取得 (Windowsの \ を / に変換)
    sandboxPath = Replace(ThisWorkbook.Path & "\sandbox\", "\", "/")
    targetUrl = "file:///" & sandboxPath & "13_popup_dl_and_custom_ui.html"
    ' ページ遷移 ＆ DOM構築完了の待機
    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
    rpaEngine.RunAction "Wait-WebPageLoad"

    ' ==========================================================================
    ' ●【TEST 1：標準関数（オーバーライト前）での「未反映・エラー」の再現検証】
    ' ・標準の Set-WebTextInput では DateTag の onfocus を通らないため、後の処理で初期値へリセットされる。
    ' ・ピッカーが拾うダミーボタン(#HJ-SET-FOCUSFUNCTION11)を直接クリックするとイベント伝播が止まり不発となる。
    ' ※ 手動で Lib-WebCustomUI の「_Custom」を消してオーバーライトした際は、TEST 1 も成功へと変化する。
    ' ==========================================================================
    Debug.Print " >> TEST1: 標準関数 (Set-WebTextInput / Invoke-WebClick) でのエラー再現検証..."

    ' 1. 標準の Set-WebTextInput で開始日を入力（DateTagのonfocusを通らないため後でリセットされる）
    rpaEngine.RunAction "Set-WebTextInput", CreateParams( _
        "Selector", "#dsp_IP999SC\~tfdKaisiBi", _
        "Value", "5080401")

    ' 2. ピッカーが取得した #HJ-SET-FOCUSFUNCTION11 を標準の Invoke-WebClick でクリック
    rpaEngine.RunAction "Invoke-WebClick", CreateParams("Selector", "#HJ-SET-FOCUSFUNCTION11")
    result = rpaEngine.RunAction("Get-WebText", CreateParams("Selector", "#f11_result"))
    Debug.Print " ◆ [比較前] #HJ-SET-FOCUSFUNCTION11 標準クリック結果: " & result

    ' 3. 親の #FUNC11 を標準クリックしても、開始日が初期値(5081101)にリセットされてしまうことを確認
    rpaEngine.RunAction "Invoke-WebClick", CreateParams("Selector", "#FUNC11")
    result = rpaEngine.RunAction("Get-WebText", CreateParams("Selector", "#f11_result"))
    Debug.Print " ◆ [比較前] 標準入力後の #FUNC11 送信結果: " & result
    Debug.Print " ◆ [比較前] 開始日の表示値（初期値へリセット）: " & _
        rpaEngine.RunAction("Get-WebText", CreateParams("Selector", "#dsp_IP999SC\~tfdKaisiBi"))

    ' ==========================================================================
    ' ●【TEST 2：専用拡張関数 (Set-WebIpkDateInput / Set-WebPairedInput) の検証】
    ' ・Set-WebIpkDateInput : focus -> 7桁和暦入力 -> blur -> orgvalue/hidden同期を1コマンドで実行する。
    ' ・Set-WebPairedInput  : readonly属性の一時解除と表示用要素・送信用hidden要素のペア更新を実行する。
    ' ==========================================================================
    Debug.Print "=========================================================="
    Debug.Print " >> TEST2: 専用拡張関数による2層構造日付・readonlyペア要素の更新検証..."

    result = rpaEngine.RunAction("Set-WebIpkDateInput", CreateParams( _
        "Selector", "#dsp_IP999SC\~tfdKaisiBi", _
        "Value", "5080401"))
    Debug.Print " ◆ [拡張関数] 開始日更新JSON: " & result

    result = rpaEngine.RunAction("Set-WebPairedInput", CreateParams( _
        "Selector", "#dsp_IP999SC\~tfdSyuryoBi", _
        "Value", "5090331", _
        "DisplayValue", "令和09年03月31日"))
    Debug.Print " ◆ [拡張関数] 終了日更新JSON: " & result

    ' ==========================================================================
    ' ●【TEST 3：オーバーライト検証関数 (_Custom) ＆ 仮想タブ帳票CSVダウンロード融合検証】
    ' ・ピッカーで取得したままのセレクタ (#dsp_..., #HJ-SET-FOCUSFUNCTION11) を渡し、
    '   内部ルーティングによる日付確定 -> F11発火 -> 仮想タブCSV保存 -> 自動クローズを検証する。
    ' ==========================================================================
    Debug.Print "=========================================================="
    Debug.Print " >> TEST3: オーバーライト関数 (_Custom) ＋ 仮想タブCSVサイレントDL統合検証..."

    saveFileName = "IpkBatch_Report_" & Format(Now, "HHmmss") & ".csv"
    fullSavePath = saveDir & "\" & saveFileName
    If Dir(fullSavePath) <> "" Then Kill fullSavePath

    ' 1. 親画面(P01)でバッチ帳票のサイレントダウンロードを事前予約
    rpaEngine.RunAction "Enable-SilentDownload", CreateParams("DownloadDirectory", saveDir, "FileName", saveFileName)

    ' 2. オーバーライト検証用関数 Set-WebTextInput_Custom で開始日を更新（#dsp_ を検知して自動委譲）
    rpaEngine.RunAction "Set-WebTextInput_Custom", CreateParams( _
        "Selector", "#dsp_IP999SC\~tfdKaisiBi", _
        "Value", "5080401")

    QueryPerformanceCounter startTime
    ' 3. ピッカーが取得した #HJ-SET-FOCUSFUNCTION11 をそのまま Invoke-WebClick_Custom に渡してクリック
    '    （内部で #HJ-SET-FOCUSFUNCTION11 にフォーカス移動後、親の #FUNC11 をクリックしてバッチDL発火）
    rpaEngine.RunAction "Invoke-WebClick_Custom", CreateParams("Selector", "#HJ-SET-FOCUSFUNCTION11")

    ' 4. 仮想タブ側で発火したバッチ帳票CSVダウンロードの完了を待機
    result = rpaEngine.RunAction("Wait-FileDownload", CreateParams("FilePath", fullSavePath, "TimeoutSec", 30))
    QueryPerformanceCounter endTime
    elapsedTimeMs = (endTime - startTime) / freq * 1000
    Debug.Print " ◆ 計測/F11バッチ仮想タブDL (TimeMs) : " & Format(elapsedTimeMs, "0.00")

    If Dir(fullSavePath) <> "" Then
        Debug.Print " ◆ [OK] 保存/F11バッチ帳票CSV: " & fullSavePath
    Else
        Err.Raise 999, "TEST", "F11バッチ帳票CSVファイルが見つかりません"
    End If

    ' 5. 子ウィンドウの自動クローズと抽出期間反映ステータスの確認
    Sleep 1200
    Debug.Print " ◆ [比較後] F11バッチ送信結果: " & rpaEngine.RunAction("Get-WebText", CreateParams("Selector", "#f11_result"))
    Debug.Print " ◆ [比較後] 親画面(P01)ステータス: " & rpaEngine.RunAction("Get-WebText", CreateParams("Selector", "#statusMsg"))
    Debug.Print " ◆ [比較後] 自動クローズ後のタブ一覧: " & rpaEngine.RunAction("List-Tabs")
    
    TEST_Part23 = True
    Exit Function
ErrorHandler:
    ' --- 共通エラー処理(現在のプロシージャ名) ---
    Call HandleError_Type1("TEST_Part23")
    TEST_Part23 = False
End Function

' ==============================================================================
' Part 24: (標準ダイアログ制御 / キー送信 / NetworkIdle待機)
' .. Enable-WebDialogHandler、Send-WebKey、Wait-WebNetworkIdle の連動検証
' ==============================================================================
Private Function TEST_Part24() As Boolean
    Debug.Print "=========================================================="
    Debug.Print "Part 24: (標準ダイアログ制御 / キー送信 / NetworkIdle待機)"
    Debug.Print "=========================================================="
    On Error GoTo ErrorHandler

    Dim result As String
    Dim dialogMsg As String
    Dim targetUrl As String
    Dim sandboxPath As String

    ' サンドボックスHTMLのパスを構築して遷移
    sandboxPath = Replace(ThisWorkbook.Path & "\sandbox\", "\", "/")
    targetUrl = "file:///" & sandboxPath & "14_dialog_key_netidle.html"

    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
    rpaEngine.RunAction "Wait-WebPageLoad"

    ' ==========================================================================
    ' ●【TEST 1：ブラウザ標準ダイアログ (alert / confirm / prompt) の自動応答検証】
    ' ・Enable-WebDialogHandler : 標準ダイアログによる画面ブロックを抑止し、Accept/Dismiss/PromptInputを自動応答する。
    ' ・Get-WebDialogText       : 直前に捕捉したダイアログのメッセージ本文を取得する（取得後に内部変数はクリア）。
    ' ※ ダイアログ自動応答は、JSフック(_rpaDialogConfig)を現在画面へ即時反映させるため画面遷移後に実行する。
    ' ==========================================================================
    Debug.Print " >> TEST1: 標準ダイアログ (alert / confirm / prompt) の自動応答とメッセージ取得..."

    ' 1-A. Alert の自動応答 (Accept)
    rpaEngine.RunAction "Enable-WebDialogHandler", CreateParams("Action", "Accept")
    rpaEngine.RunAction "Invoke-WebClick", CreateParams("Selector", "#btnAlert")
    dialogMsg = rpaEngine.RunAction("Get-WebDialogText")
    result = rpaEngine.RunAction("Get-WebText", CreateParams("Selector", "#dialogResult"))
    Debug.Print " ◆ [1-A Alert] 捕捉メッセージ: " & dialogMsg
    Debug.Print " ◆ [1-A Alert] 画面ステータス: " & result

    ' 1-B. Confirm の自動応答 (Accept = OK分岐)
    rpaEngine.RunAction "Invoke-WebClick", CreateParams("Selector", "#btnConfirm")
    dialogMsg = rpaEngine.RunAction("Get-WebDialogText")
    result = rpaEngine.RunAction("Get-WebText", CreateParams("Selector", "#dialogResult"))
    Debug.Print " ◆ [1-B Confirm:OK] 捕捉メッセージ: " & dialogMsg
    Debug.Print " ◆ [1-B Confirm:OK] 画面ステータス: " & result

    ' 1-C. Confirm の自動応答を Dismiss (キャンセル分岐) に動的変更して検証
    rpaEngine.RunAction "Enable-WebDialogHandler", CreateParams("Action", "Dismiss")
    rpaEngine.RunAction "Invoke-WebClick", CreateParams("Selector", "#btnConfirm")
    dialogMsg = rpaEngine.RunAction("Get-WebDialogText")
    result = rpaEngine.RunAction("Get-WebText", CreateParams("Selector", "#dialogResult"))
    Debug.Print " ◆ [1-C Confirm:Cancel] 捕捉メッセージ: " & dialogMsg
    Debug.Print " ◆ [1-C Confirm:Cancel] 画面ステータス: " & result

    ' 1-D. Prompt への自動テキスト入力 ("20010_財政課") と Accept 応答
    rpaEngine.RunAction "Enable-WebDialogHandler", CreateParams("Action", "Accept", "PromptInput", "20010_財政課")
    rpaEngine.RunAction "Invoke-WebClick", CreateParams("Selector", "#btnPrompt")
    dialogMsg = rpaEngine.RunAction("Get-WebDialogText")
    result = rpaEngine.RunAction("Get-WebText", CreateParams("Selector", "#dialogResult"))
    Debug.Print " ◆ [1-D Prompt] 捕捉メッセージ: " & dialogMsg
    Debug.Print " ◆ [1-D Prompt] 画面ステータス: " & result

    ' ==========================================================================
    ' ●【TEST 2：Send-WebKey (Enter/F8送信) ＆ Wait-WebNetworkIdle (非同期通信待機) 検証】
    ' ・Send-WebKey         : OSのウィンドウフォーカスに依存せず、指定要素へキーボードイベントを発火する。
    ' ・Wait-WebNetworkIdle : 裏側で実行中の fetch / XHR カウンタが 0 になり指定ミリ秒静止するまで待機する。
    ' ==========================================================================
    Debug.Print "=========================================================="
    Debug.Print " >> TEST2: Send-WebKey (Enter/F8) と Wait-WebNetworkIdle の連動検証..."

    ' 2-A. 所属コード「20010」を入力し、Send-WebKey で Enter キーを送信して Ajax 通信を発火
    rpaEngine.RunAction "Set-WebTextInput", CreateParams("Selector", "#txtDeptCode", "Value", "20010")

    QueryPerformanceCounter startTime
    rpaEngine.RunAction "Send-WebKey", CreateParams("Selector", "#txtDeptCode", "Key", "Enter")

    ' 固定 Sleep を使わず、裏側の非同期通信(約1.2秒)＋静止時間(500ms)が完了するまで待機
    rpaEngine.RunAction "Wait-WebNetworkIdle", CreateParams("IdleTimeMs", 500, "TimeoutSec", 10)
    QueryPerformanceCounter endTime
    elapsedTimeMs = (endTime - startTime) / freq * 1000

    result = rpaEngine.RunAction("Get-WebText", CreateParams("Selector", "#txtDeptName"))
    Debug.Print " ◆ 計測/Enter送信->NetworkIdle完了 (TimeMs) : " & Format(elapsedTimeMs, "0.00")
    Debug.Print " ◆ [2-A Ajax取得結果] 所属名称: " & result
    Debug.Print " ◆ [2-A 通信ステータス]: " & rpaEngine.RunAction("Get-WebText", CreateParams("Selector", "#netStatus"))

    ' 2-B. ファンクションキー (F8) のブラウザ内送信検証
    rpaEngine.RunAction "Send-WebKey", CreateParams("Selector", "#txtDeptCode", "Key", "F8")
    result = rpaEngine.RunAction("Get-WebText", CreateParams("Selector", "#keyTestResult"))
    Debug.Print " ◆ [2-B F8キー送信結果]: " & result

    TEST_Part24 = True
    Exit Function

ErrorHandler:
    ' --- 共通エラー処理(現在のプロシージャ名) ---
    Call HandleError_Type1("TEST_Part24")
    TEST_Part24 = False
End Function

' ==============================================================================
' Part 25: 拡張機能 (一括高速入力 Set-WebFormBatch / 自動ページめくり Export-WebPagedTableToCsv)
' .. 複数フォーム項目の1コマンド一括更新と、複数ページ表の自動ページ送り結合抽出の検証
' ==============================================================================
Private Function TEST_Part25() As Boolean
    Debug.Print "=========================================================="
    Debug.Print "Part 25: 拡張機能 (一括高速入力 Set-WebFormBatch / 自動ページめくり Export-WebPagedTableToCsv)"
    Debug.Print "=========================================================="
    On Error GoTo ErrorHandler

    Dim result As String
    Dim targetUrl As String
    Dim sandboxPath As String
    Dim batchDict As Scripting.Dictionary
    Dim fieldsJson As String
    Dim rows() As String
    Dim i As Long

    sandboxPath = Replace(ThisWorkbook.Path & "\sandbox\", "\", "/")
    targetUrl = "file:///" & sandboxPath & "15_batch_form_and_paged_table.html"

    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
    rpaEngine.RunAction "Wait-WebPageLoad"

    ' ==========================================================================
    ' ●【TEST 1：複数フォーム項目の一括高速入力 (Set-WebFormBatch)】
    ' ・2層構造和暦日付(#dsp_)・readonlyペア要素・テキスト・Select・Checkbox の計6項目を
    '   CreateParams でまとめてJSON化し、1回のパイプ通信で一括入力する。
    ' ==========================================================================
    Debug.Print " >> TEST1: Set-WebFormBatch による複合UI 6項目の一括高速入力検証..."

    Set batchDict = CreateParams( _
        "#dsp_IP999SC\~tfdKaisiBi", "5080401", _
        "#dsp_IP999SC\~tfdSyuryoBi", "5090331", _
        "#txtBatchDept", "20010", _
        "#selBatchAccount", "01", _
        "#chkBatchApproved", "true", _
        "#txtBatchNote", "歳出整理簿一括抽出テスト")

    fieldsJson = JsonConverter.ConvertToJson(batchDict)

    QueryPerformanceCounter startTime
    result = rpaEngine.RunAction("Set-WebFormBatch", CreateParams("FieldsJson", fieldsJson))
    QueryPerformanceCounter endTime
    elapsedTimeMs = (endTime - startTime) / freq * 1000

    Debug.Print " ◆ 計測/6項目一括入力 (TimeMs) : " & Format(elapsedTimeMs, "0.00")
    Debug.Print " ◆ [1-A 実行結果JSON]: " & result
    Debug.Print " ◆ [1-B 画面サマリー確認]: " & rpaEngine.RunAction("Get-WebText", CreateParams("Selector", "#batchFormSummary"))

    ' ==========================================================================
    ' ●【TEST 2：複数ページWebテーブルの自動ページめくり＆一括結合抽出 (Export-WebPagedTableToCsv)】
    ' ・全3ページ（計8件）のテーブルを自動ページ送り（非同期更新待機・終端disabled検知）しながら結合抽出し、
    '   見出し1行＋データ8行（計9行）が重複なく取得・CSV保存できるかを検証する。
    ' ==========================================================================
    Debug.Print "=========================================================="
    Debug.Print " >> TEST2: Export-WebPagedTableToCsv による全3ページ自動めくり＆結合抽出検証..."

    QueryPerformanceCounter startTime
    result = rpaEngine.RunAction("Export-WebPagedTableToCsv", CreateParams( _
        "Selector", "#tblPagedExpense", _
        "NextButtonSelector", "#btnNextPage", _
        "FileName", "PagedExpense_AllPages.csv", _
        "MaxPages", 10))
    QueryPerformanceCounter endTime
    elapsedTimeMs = (endTime - startTime) / freq * 1000

    rows = Split(result, "<R>")
    Debug.Print " ◆ 計測/全3ページ自動めくり抽出 (TimeMs) : " & Format(elapsedTimeMs, "0.00")
    Debug.Print " ◆ [2-A 結合後の総行数]: " & (UBound(rows) + 1) & " 行 (見出し1行 + データ8行)"

    For i = 0 To UBound(rows)
        Debug.Print "    Row(" & i & "): " & Replace(rows(i), "<T>", " | ")
    Next i

    Debug.Print " ◆ [2-B 最終ページ表示状態]: " & rpaEngine.RunAction("Get-WebText", CreateParams("Selector", "#pageIndicator"))

    TEST_Part25 = True
    Exit Function

ErrorHandler:
    ' --- 共通エラー処理(現在のプロシージャ名) ---
    Call HandleError_Type1("TEST_Part25")
    TEST_Part25 = False
End Function
