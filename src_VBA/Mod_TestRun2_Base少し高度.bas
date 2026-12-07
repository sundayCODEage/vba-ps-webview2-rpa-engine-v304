Attribute VB_Name = "Mod_TestRun2_Base少し高度"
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
'   RPAエンジン テスト2 (公開サイト＆ローカル：高度なDOM制御・DL・待機検証)
' ==============================================================================
Sub Test_Run2_Base()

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
            "11. Web上の Shadow DOM ページ (テキスト取得)" & vbCrLf & _
            "12. Virtual Shadow DOM での操作テスト" & vbCrLf & _
            "13.（マスク）、スピナー・ローディング待機" & vbCrLf & _
            "14.（PDF） UIA保存テスト（アプローチ検証）" & vbCrLf & _
            "15. Fetch API によるバイナリのサイレントDL" & vbCrLf & _
            "16. Robust DOM(SafeAction)＆物理フォールバック検証" & vbCrLf & _
            "21. PDFをﾌﾞﾗｳｻﾞ内蔵ビューアで（Adobe Acrobat等）" & vbCrLf & _
            " ---" & vbCrLf & _
            " a. ** TESTログ用 一括パート（11,12,13）**" & vbCrLf & _
            " b. ** TESTログ用 一括パート（14,15,16,21）**"
             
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
            If Not TEST_Part11() Then GoTo CleanUp
            Sleep 2000 ' テスト画面を目視する（以下、Sleepも同様、適時調整する）
            If Not TEST_Part12() Then GoTo CleanUp
            Sleep 2000
            If Not TEST_Part13() Then GoTo CleanUp
            Sleep 2000
            If Not TEST_Part14() Then GoTo CleanUp
            Sleep 2000
            If Not TEST_Part15() Then GoTo CleanUp
            Sleep 2000
            If Not TEST_Part16() Then GoTo CleanUp
            Sleep 2000
            If Not TEST_Part21() Then GoTo CleanUp
        Case "11"
            If TEST_Part11() Then MsgBox "テストが終了しました。", vbInformation
            GoTo CleanUp
        Case "12"
            If TEST_Part12() Then MsgBox "テストが終了しました。", vbInformation
            GoTo CleanUp
        Case "13"
            If TEST_Part13() Then MsgBox "テストが終了しました。", vbInformation
            GoTo CleanUp
        Case "14"
            If TEST_Part14() Then MsgBox "テストが終了しました。", vbInformation
            GoTo CleanUp
        Case "15"
            If TEST_Part15() Then MsgBox "テストが終了しました。", vbInformation
            GoTo CleanUp
        Case "16"
            If TEST_Part16() Then MsgBox "テストが終了しました。", vbInformation
            GoTo CleanUp
        Case "21"
            If TEST_Part21() Then MsgBox "テストが終了しました。", vbInformation
            GoTo CleanUp
' テストログ用一括(イミディエイト制限MAX=200行対策の分割実行)
        Case "a", "A"
            If Not TEST_Part11() Then GoTo CleanUp
            Sleep 2000
            If Not TEST_Part12() Then GoTo CleanUp
            Sleep 2000
            If Not TEST_Part13() Then GoTo CleanUp
        Case "b", "B"
            If Not TEST_Part14() Then GoTo CleanUp
            Sleep 2000
            If Not TEST_Part15() Then GoTo CleanUp
            Sleep 2000
            If Not TEST_Part16() Then GoTo CleanUp
            Sleep 2000
            If Not TEST_Part21() Then GoTo CleanUp
            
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
' 共通エラーハンドラ (サブプロシージャ用)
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
' Part 11: Web上の Shadow DOM ページ (テキスト取得)
' .. スロット型 Shadow DOM における XPath の限界検証と CSSセレクタによる取得の検証
' ==============================================================================
Private Function TEST_Part11() As Boolean
    Debug.Print "=========================================================="
    Debug.Print "Part 11: Web上の Shadow DOM ページ (テキスト取得)"
    Debug.Print "=========================================================="
    On Error GoTo ErrorHandler

    Dim result As String
    Dim targetUrl As String
    
    targetUrl = "https://the-internet.herokuapp.com/shadowdom"
    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
    rpaEngine.RunAction "Wait-WebPageLoad", CreateParams("TimeoutSec", cTimeout20)

    Debug.Print " >> 証跡ファイルを作成します..."
    rpaEngine.RunAction "Export-WebScreenshot", CreateParams("Prefix", "Test_WebScreenshot-P11")
    rpaEngine.RunAction "Export-WebHtml", CreateParams("Prefix", "Test_WebHtml-P11")
    rpaEngine.RunAction "Export-WebElementsToCsv", CreateParams("FileName", "Test_WebElements-P11.csv")
    Debug.Print " !! Shadow DOM（ページ）のため、静的HTMLでは内部詳細を取得できません。"
    
    ' ==========================================================================
    ' ●【HTMLソースからのスロット型 Shadow DOM 要素】
    ' ・出力された Test_WebHtml-P11 のHTMLソース構造:
    '     <my-paragraph>
    '       <span slot="my-text">Let's have some different text!</span>
    '     </my-paragraph>
    '
    ' ・生のHTMLソースには、開発者ツール(F12)で見える「#shadow-root」という文字は存在しない
    '   （ブラウザがJavaScriptを使って、後から動的にShadow境界を生成しているため）。
    ' ・しかし、Shadow領域へ文字を流し込むための差し込み要素 <span slot="my-text"> は存在する。
    ' ・したがって、この属性をそのまま使い "span[slot='my-text']" とCSSセレクタで指定することで、
    '   スロット型 Shadow DOM に紐づく要素を正確に取得できる。
    ' ==========================================================================
    
    Debug.Print "=========================================================="
    Debug.Print " !! Export-WebHtml（静的なHTML出力）ではShadow DOMの中身は映らない。"
    Debug.Print " ◆ 要素を見つける時は、必ず「F12キー（開発者ツール）」を開く。!!"

    ' ==========================================================================
    ' ●【検証1：XPathの限界（Shadow DOMの壁）テスト】
    ' ・XPathはブラウザの仕様上、Shadow DOM(#shadow-root)の境界を越えられないため、
    '   要素が存在していても必ずエラー(Timeout)となる。
    ' ・Shadow DOM内部の要素を操作する場合は、後述の CSSセレクタ(deepQuerySelector) を使用する。
    ' ==========================================================================
    Debug.Print "=========================================================="
    Debug.Print " >> 【検証1】XPathでShadow DOM内部を検索します (※意図的にエラー)..."
    Debug.Print " !! Test-WebElement を検討する: 画面の状態によって処理を分岐させる (Wait-WebElement / Wait-WebXPathElement)"

    On Error Resume Next
    ' TimeoutSec を短め(3秒)にして、タイムアウトエラーを発生させる（異常系テスト）
    rpaEngine.RunAction "Wait-WebXPathElement", CreateParams("XPath", "//my-paragraph//p", "TimeoutSec", 3)
    If Err.Number <> 0 Then
        Debug.Print " ◆ 想定通り、XPathではShadow DOMの壁に阻まれエラーになりました。"
        Debug.Print "    エラー内容: " & Err.Description
        Err.Clear
    Else
        On Error GoTo ErrorHandler
        Err.Raise 999, "TEST", "(想定外) XPathで取得できてしまいました。"
    End If
    On Error GoTo ErrorHandler
    
    ' ==========================================================================
    ' ●【検証2：CSSセレクタによる要素取得】
    ' ・<span slot="my-text"> は外側からShadow DOMへ向けて差し込まれた要素のため、
    '   CSSセレクタで属性を指定すれば正確に捕捉できる。
    ' ==========================================================================
    Debug.Print "=========================================================="
    Debug.Print " >> 【検証2】CSSセレクタ(Get-WebText)でテキストを取得します..."
    
    targetUrl = "https://the-internet.herokuapp.com/shadowdom"
    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
    rpaEngine.RunAction "Wait-WebPageLoad", CreateParams("TimeoutSec", cTimeout20)

    rpaEngine.RunAction "Wait-WebElement", CreateParams("Selector", "span[slot='my-text']")
    result = rpaEngine.RunAction("Get-WebText", CreateParams("Selector", "span[slot='my-text']"))
    Debug.Print " -> 期待するTEXT : Let's have some different text!"
    Debug.Print " ◆ GET/テキスト: " & result

    TEST_Part11 = True
    Exit Function
ErrorHandler:
    ' --- 共通エラー処理(現在のプロシージャ名) ---
    Call HandleError_Type1("TEST_Part11")
    TEST_Part11 = False
End Function

' ==============================================================================
' Part 12: Virtual Shadow DOM での操作テスト
' .. カプセル化（隠蔽型）Shadow DOM に対する deepQuerySelector 貫通操作の検証
' ==============================================================================
Private Function TEST_Part12() As Boolean
    Debug.Print "=========================================================="
    Debug.Print "Part 12: Virtual Shadow DOM での操作テスト"
    Debug.Print "=========================================================="
    On Error GoTo ErrorHandler

    Dim result As String
    Dim targetUrl As String
    Dim sandboxPath As String

    ' サンドボックスHTMLのパスを構築して遷移
    sandboxPath = Replace(ThisWorkbook.Path & "\sandbox\", "\", "/")
    targetUrl = "file:///" & sandboxPath & "10_shadow_dom.html"

    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
    rpaEngine.RunAction "Wait-WebPageLoad"
    
    Debug.Print " >> 証跡ファイルを作成します..."
    rpaEngine.RunAction "Export-WebScreenshot", CreateParams("Prefix", "Test_WebScreenshot-P12")
    rpaEngine.RunAction "Export-WebHtml", CreateParams("Prefix", "Test_WebHtml-P12")

    ' ==========================================================================
    ' ●【Part 11 と Part 12 の Shadow DOM の構造差】
    ' ・Part 11 (公開サイト): パターンA [スロット(差し込み)型]
    '     Shadow DOMの中に <slot> があり、外側のLight DOMから <span slot="my-text"> を差し込む構造。
    '
    ' ・Part 12 (本テスト)  : パターンB [完全カプセル(隠蔽)型]
    '     入力欄(<input>)やボタンを最初から Shadow DOM(#shadow-root) の内側に直接構築する設計。
    '     差し込み口(slot)が無いため、標準の document.querySelector では発見できない。
    '
    ' ・deepQuerySelector 関数は再帰的にすべての shadowRoot を貫通し、
    '   隠蔽された要素(#shadow-input 等)を通常のCSSセレクタだけで捕捉・操作する。
    ' ==========================================================================

    ' 1. Shadow DOM内部のテキストボックスに入力 (Wait-WebElement のテストを兼ねる)
    rpaEngine.RunAction "Wait-WebElement", CreateParams("Selector", "#shadow-input")
    rpaEngine.RunAction "Set-WebTextInput", CreateParams("Selector", "#shadow-input", "Value", "ShadowDOM テストOK")
    ' 2. Shadow DOM内部のボタンをクリック
    rpaEngine.RunAction "Invoke-WebClick", CreateParams("Selector", "#shadow-btn")
    ' 3. Shadow DOM内部の結果テキストを取得
    result = rpaEngine.RunAction("Get-WebText", CreateParams("Selector", "#result"))
    Debug.Print " ◆ GET/テキスト: " & result

    Sleep 1000 ' テスト画面を目視する（適時調整する）
    ' ==========================================================================
    ' ●【12_scroll_shadow_dom.html (スクロール＋Shadow DOM内複合UI＋動的要素)】
    ' ・Shadow DOM内部のプルダウン(Select)、複数行テキスト(Textarea)、属性取得の検証。
    ' ・本来の <input> が透明化・サイズ0で隠蔽されたモダンUIラジオボタン(span.modern-radio-label)の操作。
    ' ・ボタン押下から2秒後に表示される動的要素(#dynamic-result)の出現待機。
    ' ==========================================================================
    Debug.Print "=========================================================="
    Debug.Print " >> 12_scroll_shadow_dom.html のShadow DOM複合操作を開始..."
    targetUrl = "file:///" & sandboxPath & "12_scroll_shadow_dom.html"
    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
    rpaEngine.RunAction "Wait-WebPageLoad"

    ' 1. Shadow DOM内のプルダウン選択と複数行テキスト入力
    rpaEngine.RunAction "Select-WebDropdown", CreateParams("Selector", "#shadow-select", "Value", "opt2")
    rpaEngine.RunAction "Set-WebTextInput", CreateParams("Selector", "#shadow-textarea", "Value", "Shadow複数行1" & vbLf & "Shadow複数行2")

    ' 2. 透過・隠蔽ラジオボタンの装飾用要素(span)をクリック
    rpaEngine.RunAction "Invoke-WebClick", CreateParams("Selector", "span.modern-radio-label")

    ' 3. Shadow DOM内の読取専用(readonly)入力欄のvalue属性を取得
    result = rpaEngine.RunAction("Get-WebAttribute", CreateParams("Selector", "#readonly-input", "Attribute", "value"))
    Debug.Print " ◆ Shadow内readonly属性値: " & result
    If result <> "読取専用データ" Then Err.Raise 999, "TEST", "Shadow内value属性取得不一致: '" & result & "'"
    result = rpaEngine.RunAction("Get-WebAttribute", CreateParams("Selector", "#readonly-input", "Attribute", "readonly"))
    Debug.Print " ◆ Shadow内readonly状態(readOnly): " & result
    If result <> "true" Then Err.Raise 999, "TEST", "Shadow内readonly状態取得不一致: '" & result & "'"

    ' 4. 動的要素表示ボタンをクリックし、2秒後に出現する要素を Wait-WebElement で待機して取得
    rpaEngine.RunAction "Invoke-WebClick", CreateParams("Selector", "#trigger-btn")
    QueryPerformanceCounter startTime
    rpaEngine.RunAction "Wait-WebElement", CreateParams("Selector", "#dynamic-result", "TimeoutSec", 10)
    QueryPerformanceCounter endTime
    elapsedTimeMs = (endTime - startTime) / freq * 1000
    Debug.Print " ◆ 計測/Shadow動的要素出現待機 (TimeMs) : " & Format(elapsedTimeMs, "0.00")
    result = rpaEngine.RunAction("Get-WebText", CreateParams("Selector", "#dynamic-result"))
    Debug.Print " ◆ Shadow動的出現テキスト: " & result

    TEST_Part12 = True
    Exit Function
ErrorHandler:
    ' --- 共通エラー処理(現在のプロシージャ名) ---
    Call HandleError_Type1("TEST_Part12")
    TEST_Part12 = False
End Function

' ==============================================================================
' Part 13: （マスク）、スピナー・ローディング待機
' .. Wait-WebScreenUnlock、Wait-WebElementInvisible、Wait-WebXPathElementDisappear の比較検証
' ==============================================================================
Private Function TEST_Part13() As Boolean
    Debug.Print "=========================================================="
    Debug.Print "Part 13: （マスク）、スピナー・ローディング待機"
    Debug.Print "=========================================================="
    On Error GoTo ErrorHandler

    Dim result As String
    Dim targetUrl As String
    Dim sandboxPath As String

    ' ==========================================================================
    ' ●【TEST1：Wait-WebScreenUnlock (セレクタ指定不要の画面ロック解除待機)】
    ' ・画面の80%以上を覆い、z-index>=100 かつ position:fixed/absolute の非透明なオーバーレイ要素を
    '   同一オリジンiframe内も含めて自動検知し、マスクが非表示になるまで待機して復帰する。
    ' ==========================================================================
    Debug.Print " >> TEST1: Wait-WebScreenUnlock / 画面ロック解除待機..."
    sandboxPath = Replace(ThisWorkbook.Path & "\sandbox\", "\", "/")
    targetUrl = "file:///" & sandboxPath & "11_overlay_mask.html"

    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
    rpaEngine.RunAction "Wait-WebPageLoad"
    
    ' 1. 「Start」ボタンをクリック (5秒間の画面オーバーレイマスクが出現)
    Debug.Print " >> Startボタンを押下..."
    rpaEngine.RunAction "Invoke-WebClick", CreateParams("Selector", "#btnRun")
    
    QueryPerformanceCounter startTime
    ' 2. セレクタを指定せず、画面全体のマスク解除を自動検知して待機する
    Debug.Print " >> Wait-WebScreenUnlock による検知＆待機中..."
    result = rpaEngine.RunAction("Wait-WebScreenUnlock", CreateParams("TimeoutSec", 30))
    QueryPerformanceCounter endTime
    elapsedTimeMs = (endTime - startTime) / freq * 1000
    Debug.Print " ◆ 計測/マスク消失待機 (TimeMs) : " & Format(elapsedTimeMs, "0.00")
    Debug.Print " -> Psからの応答: " & result
    
    ' 3. マスク解除後の動作確認
    result = rpaEngine.RunAction("Get-WebText", CreateParams("Selector", "#resultMsg"))
    Debug.Print " -> 期待するTEXT : 処理が完了しました！"
    Debug.Print " ◆ GET/テキスト : " & result
    
    Sleep 1000 ' テスト画面を目視する（適時調整する）
    ' ==========================================================================
    ' ●【TEST2：Wait-WebElementInvisible (CSSセレクタ指定によるスピナー消滅待機)】
    ' ==========================================================================
    Debug.Print "=========================================================="
    Debug.Print " >> TEST2: Wait-WebElementInvisible / スピナー待機..."
    targetUrl = "https://practice-automation.com/spinners/"
    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
    ' 遷移前の旧ページの readyState='complete' を誤検知しないようURL変化を先に確認する
    rpaEngine.RunAction "Wait-WebUrlContains", CreateParams("Substring", "spinners", "TimeoutSec", 20)
    ' ページ全体ではなく、DOM構築完了で高速復帰させて直後のスピナーを捕捉する
    rpaEngine.RunAction "Wait-WebDocumentReady", CreateParams("TimeoutSec", 30)
    
    QueryPerformanceCounter startTime
    ' 1. CSSセレクタ指定でスピナー (#spinner) の非表示化を待機
    Debug.Print " >> スピナー(#spinner)の消滅を待機中..."
    rpaEngine.RunAction "Wait-WebElementInvisible", CreateParams("Selector", "#spinner", "TimeoutSec", 30)
    QueryPerformanceCounter endTime
    elapsedTimeMs = (endTime - startTime) / freq * 1000
    Debug.Print " ◆ 計測/スピナー (TimeMs) : " & Format(elapsedTimeMs, "0.00")
    
    ' 2. 待機後、見出しテキストを取得する
    result = rpaEngine.RunAction("Get-WebText", CreateParams("Selector", "h1"))
    Debug.Print " -> 期待するTEXT : Spinners"
    Debug.Print " ◆ GET/テキスト : " & result

    Sleep 1000 ' テスト画面を目視する（適時調整する）
    ' ==========================================================================
    ' ●【TEST3：Wait-WebElementInvisible (CSSセレクタ指定による動的ローディング待機)】
    ' ==========================================================================
    Debug.Print "=========================================================="
    Debug.Print " >> TEST3: Wait-WebElementInvisible / ローディング待機..."
    targetUrl = "https://the-internet.herokuapp.com/dynamic_loading/1"
    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
    rpaEngine.RunAction "Wait-WebPageLoad", CreateParams("TimeoutSec", cTimeout20)
    
    ' 1. 「Start」ボタンをクリック
    Debug.Print " >> Startボタンを押下..."
    rpaEngine.RunAction "Invoke-WebClick", CreateParams("Selector", "#start button")
    
    QueryPerformanceCounter startTime
    ' 2. CSSセレクタ指定でローディング要素 (#loading) の非表示化を待機
    Debug.Print " >> Wait-WebElementInvisible によるマスク消滅待機中..."
    rpaEngine.RunAction "Wait-WebElementInvisible", CreateParams("Selector", "#loading", "TimeoutSec", 30)
    QueryPerformanceCounter endTime
    elapsedTimeMs = (endTime - startTime) / freq * 1000
    Debug.Print " ◆ 計測/ローディング (TimeMs) : " & Format(elapsedTimeMs, "0.00")
    
    ' 3. 待機後、出現したテキストを取得する
    result = rpaEngine.RunAction("Get-WebText", CreateParams("Selector", "#finish h4"))
    Debug.Print " -> 期待するTEXT : Hello World!"
    Debug.Print " ◆ GET/テキスト : " & result
       
    Sleep 1000 ' テスト画面を目視する（適時調整する）
    ' ==========================================================================
    ' ●【TEST4：Wait-WebXPathElementDisappear (XPath指定による動的ローディング待機)】
    ' ==========================================================================
    Debug.Print "=========================================================="
    Debug.Print " >> TEST4: Wait-WebXPathElementDisappear / ローディング待機..."
    targetUrl = "https://the-internet.herokuapp.com/dynamic_loading/1"
    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
    rpaEngine.RunAction "Wait-WebPageLoad", CreateParams("TimeoutSec", cTimeout20)
    
    ' 1. 「Start」ボタンをXPathでクリック
    Debug.Print " >> Startボタンを押下します..."
    rpaEngine.RunAction "Invoke-WebXPathClick", CreateParams("XPath", "//div[@id='start']/button")
    
    QueryPerformanceCounter startTime
    ' 2. ローディング要素 (//div[@id='loading']) が消滅するまで待機（最大30秒）
    Debug.Print " >> ローディング画面の消滅を待機中..."
    rpaEngine.RunAction "Wait-WebXPathElementDisappear", CreateParams("XPath", "//div[@id='loading']", "TimeoutSec", 30)
    QueryPerformanceCounter endTime
    elapsedTimeMs = (endTime - startTime) / freq * 1000
    Debug.Print " ◆ 計測/ローディング (TimeMs) : " & Format(elapsedTimeMs, "0.00")
    
    ' 3. 待機後、出現したテキストをXPathで取得する
    result = rpaEngine.RunAction("Get-WebXPathText", CreateParams("XPath", "//div[@id='finish']/h4"))
    Debug.Print " -> 期待するTEXT : Hello World!"
    Debug.Print " ◆ GET/テキスト : " & result

    TEST_Part13 = True
    Exit Function
ErrorHandler:
    ' --- 共通エラー処理(現在のプロシージャ名) ---
    Call HandleError_Type1("TEST_Part13")
    TEST_Part13 = False
End Function

' ==============================================================================
' Part 14: 一般サイト(PDF) UIA保存テスト（アプローチ検証）
' .. ブラウザ内蔵PDFビューアに対するUIA/物理キーアプローチの挙動と Invoke-UiaSafeSaveAs の検証
' ==============================================================================
Private Function TEST_Part14() As Boolean
    Debug.Print "=========================================================="
    Debug.Print "Part 14: 一般サイト(PDF) UIA保存テスト（アプローチ検証）"
    Debug.Print "=========================================================="
    On Error GoTo ErrorHandler
    
    Dim targetUrl As String
    Dim saveDir As String
    Dim saveFileName As String
    Dim fullSavePath As String
    Dim success As Boolean
    
    saveDir = ThisWorkbook.Path & "\RPA_Downloads"
    If Dir(saveDir, vbDirectory) = "" Then MkDir saveDir
    saveFileName = "DummyPDF_UIA_" & Format(Now, "yyyyMMdd_HHmmss") & ".pdf"
    fullSavePath = saveDir & "\" & saveFileName
    If Dir(fullSavePath) <> "" Then Kill fullSavePath

    targetUrl = "https://www.w3.org/WAI/ER/tests/xhtml/testfiles/resources/pdf/dummy.pdf"
    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
    
    ' 1. PDFビューア(プラグイン)がHTML上に立ち上がるのを待機
    rpaEngine.RunAction "Wait-WebElement", CreateParams("Selector", "embed[type='application/pdf']", "TimeoutSec", 15)
    Sleep 2000 ' レンダリングとプロセス分離の完了を待つ非同期ラグ考慮
    
    success = False
    ' ==========================================================================
    Debug.Print "=========================================================="
    Debug.Print " >> [検証0] UIAでPDFツールバーのボタンを直接クリック試行..."
    On Error Resume Next
    Err.Clear
    
    ' パターンA：「保存」ボタンを探してクリック
    rpaEngine.RunAction "Invoke-UiaAction", CreateParams("Action", "Click", "Name", "保存", "TimeoutSec", 3)
    ' パターンB：「名前を付けて保存」を探してクリック
    If Err.Number <> 0 Then
        Err.Clear
        rpaEngine.RunAction "Invoke-UiaAction", CreateParams("Action", "Click", "Name", "名前を付けて保存", "TimeoutSec", 3)
    End If
    
    ' ブラウザ内部で独自描画されたPDFプラグインUIのため認識されないことを確認する
    Debug.Print " !! [検証0 想定通り] ボタン認識不可によるタイムアウト (エラー: " & Err.Description & ")"
    Err.Clear
    On Error GoTo ErrorHandler
    
    ' ==========================================================================
    Debug.Print "=========================================================="
    Debug.Print " >> [アプローチ1] 中央クリック ＋ (Ctrl+S) での保存を試行中..."
    On Error Resume Next
    Err.Clear
    
    ' ウィンドウタイトルの前方一致等でフォーカスを確保する
    rpaEngine.RunAction "Switch-AppWindow", CreateParams("Name", "RPA Browser")
    Sleep 500
    rpaEngine.RunAction "Invoke-DesktopCenterClick"
    Sleep 500
    
    ' PDFビューアに対して物理キー「Ctrl+S (保存)」を送信する
    rpaEngine.RunAction "Invoke-DesktopSendKeys", CreateParams("Keys", "^s", "WaitMs", 1500)
    rpaEngine.RunAction "Invoke-UiaSafeSaveAs", CreateParams("FilePath", fullSavePath, "TimeoutSec", 5)
    
    If Err.Number = 0 And Dir(fullSavePath) <> "" Then
        Debug.Print " ◆ [アプローチ1 成功] ファイルが保存されました: " & fullSavePath
        success = True
    Else
        Debug.Print " !! [アプローチ1 想定通り] ダイアログを捕捉できませんでした (エラー: " & Err.Description & ")"
        Err.Clear
    End If
    On Error GoTo ErrorHandler

    ' ==========================================================================
    If Not success Then
        Debug.Print "=========================================================="
        Debug.Print " >> [アプローチ2] 代替ショートカット・キー操作による保存を試行中..."
        On Error Resume Next
        Err.Clear
        
        rpaEngine.RunAction "Switch-AppWindow", CreateParams("Name", "RPA Browser")
        Sleep 500
        
        ' PDFビューア上でキーを受け付けさせるため、Tabキーで内部フォーカスを活性化する
        rpaEngine.RunAction "Invoke-DesktopSendKeys", CreateParams("Keys", "{TAB}", "WaitMs", 300)
        ' コンテキストメニュー(Shift + F10)を起動する
        rpaEngine.RunAction "Invoke-DesktopSendKeys", CreateParams("Keys", "+{F10}", "WaitMs", 1000)
        ' 名前を付けて保存 ('s' キー) を送信してOS標準ダイアログを呼び出す
        rpaEngine.RunAction "Invoke-DesktopSendKeys", CreateParams("Keys", "s", "WaitMs", 1500)
        rpaEngine.RunAction "Invoke-UiaSafeSaveAs", CreateParams("FilePath", fullSavePath, "TimeoutSec", 10)
        
        ' ======================================================================
        ' ●【PDFビューアにおけるUIAタイムアウト(0x80131505)と安定化】
        ' ・Chromium系ブラウザの内蔵PDFビューア上でメニューが開いている最中に、UIAで全階層探索
        '   (FindFirst)を行うと、アクセシビリティツリーがブロックされ約60秒間フリーズした末に
        '   UIA_E_TIMEOUT (0x80131505) が発生する問題があった。
        ' ・本エンジン(Invoke-UiaSafeSaveAs)では以下の改修により解消している：
        '     1. UIAツリー探索を廃止し、Win32API (FindWindow "#32770") でOSダイアログを直接捕捉
        '     2. ダイアログの初期フォーカス（ファイル名欄）をそのまま活用し、クリップボード経由で貼り付け
        '     3. キー送信前後の待機中に DoEvents を挟み、WebView2(STAスレッド)のデッドロックを防止
        ' ======================================================================

        If Err.Number = 0 And Dir(fullSavePath) <> "" Then
            Debug.Print " ◆ [アプローチ2 成功] OS保存ダイアログを捕捉し、ファイルが保存されました: " & fullSavePath
            success = True
        Else
            Debug.Print " !! [アプローチ2 失敗/タイムアウト] 環境・フォーカス競合により物理保存を完了できませんでした (エラー: " & Err.Description & ")"
            Err.Clear
        End If
        On Error GoTo ErrorHandler
    End If
    
    ' ==========================================================================
    Debug.Print "=========================================================="
    If success Then
        Debug.Print " ◆ [結果] 物理ショートカット＋Win32APIダイアログ制御(アプローチ2)でPDF保存に成功しました。"
    Else
        Debug.Print " !! [結果] UIA/物理キーボード操作による保存は完了しませんでした（フォーカス・タイミング依存のため環境により不安定になる場合があります）。"
    End If

    Debug.Print "=========================================================="
    Debug.Print " 【実務におけるアプローチ（Part 15 / Part 21 への展開）】"
    Debug.Print " アプローチ2によるOSダイアログ経由の物理保存は、ウィンドウの最前面維持やフォーカス確定の"
    Debug.Print " タイミングに依存するため、PC負荷や他ウィンドウ干渉によってまれにタイムアウトすることがあります。"
    Debug.Print " 実務運用ではダイアログを開かず背面・高速・安定で完結する以下の Fetch API サイレントDL方式を"
    Debug.Print " 第一選択（ベストプラクティス）とします。"
    
    Debug.Print "  => Part 15: Invoke-WebFetchDownload によるバイナリのサイレント直接DL"
    Debug.Print "  => Part 21: Get-WebEmbedPdfUrl による内部URL抽出と Fetch API 連携"

    ' ==========================================================================
    ' 最終クリーンアップ（万が一残留しているメニューやダイアログを閉じ、画面をリセット）
    Debug.Print "=========================================================="
    Debug.Print " >> 後処理: 残留ダイアログの破棄と画面リセットを実行します..."
    On Error Resume Next
    
    rpaEngine.RunAction "Switch-AppWindow", CreateParams("Name", "RPA Browser")
    Sleep 500
    ' ESCキーを2回送信して、OSレベルのメニューやダイアログが残っていればキャンセルする
    rpaEngine.RunAction "Invoke-DesktopSendKeys", CreateParams("Keys", "{ESC}", "WaitMs", 300)
    rpaEngine.RunAction "Invoke-DesktopSendKeys", CreateParams("Keys", "{ESC}", "WaitMs", 300)
    Err.Clear
    On Error GoTo ErrorHandler
    
    ' PDFの表示を終了し、画面をリセット（空白ページへ遷移）する
    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", "about:blank")
    Sleep 1000 ' 画面遷移が落ち着くまで待機
    
    TEST_Part14 = True
    Exit Function
ErrorHandler:
    ' --- 共通エラー処理(現在のプロシージャ名) ---
    Call HandleError_Type1("TEST_Part14")
    TEST_Part14 = False
End Function

' ==============================================================================
' Part 15: Fetch API によるバイナリのサイレント直接DL
' .. Test-WebElement による安全な存在確認と Invoke-WebFetchDownload による高速保存の検証
' ==============================================================================
Private Function TEST_Part15() As Boolean
    Debug.Print "=========================================================="
    Debug.Print "Part 15: Fetch API によるバイナリのサイレント直接DL"
    Debug.Print "=========================================================="
    On Error GoTo ErrorHandler

    Dim targetUrl As String
    Dim saveDir As String
    Dim saveFileName As String
    Dim fullSavePath As String
    
    Dim pdfHref As String
    Dim targetXPath As String
    Dim isExist As String
    
    saveDir = ThisWorkbook.Path & "\RPA_Downloads"
    If Dir(saveDir, vbDirectory) = "" Then MkDir saveDir
    saveFileName = "名前を変更_Herokuapp_Downloaded.pdf"
    fullSavePath = saveDir & "\" & saveFileName
    If Dir(fullSavePath) <> "" Then Kill fullSavePath
    
    targetUrl = "https://the-internet.herokuapp.com/download"
    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
    rpaEngine.RunAction "Wait-WebPageLoad", CreateParams("TimeoutSec", cTimeout20)
    
    ' 1. ダウンロードの事前予約 (ダイアログ抑止 ＆ 保存先固定)
    rpaEngine.RunAction "Enable-SilentDownload", CreateParams("DownloadDirectory", saveDir, "FileName", saveFileName)

    ' ==========================================================================
    ' ●【なぜ Test-WebElement で事前確認するのか？】
    ' ・Get-WebAttribute の内部には要素出現待機が含まれているが、いきなり実行して万が一対象リンクが
    '   画面に存在しなかった場合、「未発見」の例外がスローされて ErrorHandler へ飛んでしまう。
    ' ・そのため、例外を投げずに "True" / "False" を返す Test-WebElement を事前確認として使い、
    '   「要素が無いならスキップする」という安全な分岐(If/Else)を構築する。
    ' ※ 要素が存在する場合、直後の Get-WebAttribute 内の待機はほぼ0秒で通過するためロスはない。
    ' ==========================================================================

    ' 2. ページ内にある「最初のPDFリンク」の存在を確認 ("a[href$='.pdf']" = hrefが.pdfで終わる最初のaタグ)
    Debug.Print " >> ページ内の1番目のPDFリンクを検索中..."
    isExist = rpaEngine.RunAction("Test-WebElement", CreateParams("Selector", "a[href$='.pdf']", "TimeoutSec", 3))
    Debug.Print " !! Test-WebElement: 画面の状態によって処理を分岐させる (Wait-WebElement / Wait-WebXPathElement)"
    
    If isExist = "True" Then
        ' 3. そのPDFリンクの URL (href属性) を取得する (※ Get-WebAttribute の内部で自動待機するため、ここでは直接取得してOK)
        pdfHref = rpaEngine.RunAction("Get-WebAttribute", CreateParams("Selector", "a[href$='.pdf']", "Attribute", "href"))
        Debug.Print " ◆ 取得/1番目のPDF-URL: " & pdfHref
        If pdfHref = "" Or LCase(Right(pdfHref, 4)) <> ".pdf" Then
            Err.Raise 999, "TEST", "1番目のPDFリンクhref属性取得失敗: '" & pdfHref & "'"
        End If
        
        QueryPerformanceCounter startTime
        ' 4. Fetch APIで裏側からのサイレントダウンロードを発火
        '    （画面のリンクをクリックせず、セッション・Cookieを保持したままバイナリを裏で直接取得する）
        rpaEngine.RunAction "Invoke-WebFetchDownload", CreateParams("TargetUrl", pdfHref)
        ' 5. 一時ファイル(.crdownload)の消失とロック解除を監視待機
        rpaEngine.RunAction "Wait-FileDownload", CreateParams("FilePath", fullSavePath, "TimeoutSec", 30)
        QueryPerformanceCounter endTime
        elapsedTimeMs = (endTime - startTime) / freq * 1000
        Debug.Print " ◆ 計測/ダウンロード (TimeMs) : " & Format(elapsedTimeMs, "0.00")
        
        If Dir(fullSavePath) <> "" Then
            Debug.Print " ◆ 保存/FetchDL: " & fullSavePath
        Else
            Err.Raise 999, "TEST", "ダウンロードファイルが見つかりません"
        End If
    Else
        Debug.Print " !! [スキップ] 指定したPDFリンクが存在しませんでした。"
    End If
    
    ' ==========================================================================
    ' ●【ページ内にある「最後(またはN番目)のPDFリンク」を取得するXPath指定例】
    ' ・XPathのインデックス指定を用いて、複数ある同名・同種リンクの特定位置を狙い撃ちする：
    '     1番目: (//a[contains(@href, '.pdf')])[1]
    '     2番目: (//a[contains(@href, '.pdf')])[2]
    '     最後 : (//a[contains(@href, '.pdf')])[last()]
    ' ==========================================================================
    Debug.Print "=========================================================="
    Debug.Print " >> ページ内の 最後 のPDFリンクを検索中..."
    targetXPath = "(//a[contains(@href, '.pdf')])[last()]"
    isExist = rpaEngine.RunAction("Test-WebElement", CreateParams("XPath", targetXPath, "TimeoutSec", 3))

    If isExist = "True" Then
        pdfHref = rpaEngine.RunAction("Get-WebAttribute", CreateParams("XPath", targetXPath, "Attribute", "href"))
        Debug.Print " ◆ 取得/last_のPDF-URL: " & pdfHref
    Else
        Debug.Print " !! [スキップ] 指定したPDFリンクが存在しませんでした。"
    End If

    TEST_Part15 = True
    Exit Function
ErrorHandler:
    ' --- 共通エラー処理(現在のプロシージャ名) ---
    Call HandleError_Type1("TEST_Part15")
    TEST_Part15 = False
End Function

' ==============================================================================
' Part 16: Robust DOM(SafeAction) ＆ 物理フォールバック検証
' .. 非表示ダミー要素を除外するセレクタ逆生成と、画面外要素の自動スクロール＋物理入力救済の検証
' ==============================================================================
Private Function TEST_Part16() As Boolean
    Debug.Print "=========================================================="
    Debug.Print "Part 16: Robust DOM(SafeAction) ＆ 物理フォールバック検証"
    Debug.Print "=========================================================="
    On Error GoTo ErrorHandler

    Dim result As String
    Dim hintSelector As String
    Dim targetUrl As String
    Dim sandboxPath As String
    Dim bboxJson As String

    sandboxPath = Replace(ThisWorkbook.Path & "\sandbox\", "\", "/")

    ' ==========================================================================
    ' ●【検証1：Robust DOM (Get-WebCssSelectorHint ＆ Invoke-WebSafeClick)】
    ' ・Webページ内に同名のリンクやボタンが複数存在し、一部が非表示(モバイル用メニューや
    '   透明ダミー要素)になっている場合、Get-WebCssSelectorHint が isVisible 判定を行って
    '   「現在画面上に表示されている要素」の一意なCSSセレクタを逆生成する。
    ' ・続けて Invoke-WebSafeClick が画面中央へのスクロールと可視性の再確認を行ってからクリックする。
    ' ==========================================================================
    Debug.Print " >> [検証1] Get-WebCssSelectorHint ＆ Invoke-WebSafeClick..."
    If Dir(ThisWorkbook.Path & "\sandbox\08_robust_dom.html") <> "" Then
        targetUrl = "file:///" & sandboxPath & "08_robust_dom.html"
        rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
        rpaEngine.RunAction "Wait-WebDocumentReady", CreateParams("TimeoutSec", 30)

        hintSelector = rpaEngine.RunAction("Get-WebCssSelectorHint", CreateParams("XPath", "//a[contains(., 'ニュース')]"))
        Debug.Print " ◆ 逆生成された可視要素の最適セレクタ: " & hintSelector

        result = rpaEngine.RunAction("Invoke-WebSafeClick", CreateParams("Selector", hintSelector, "TimeoutSec", 10))
        Debug.Print " ◆ Invoke-WebSafeClick 実行結果: " & result
    Else
        Debug.Print " !! [スキップ] sandbox\08_robust_dom.html が見つかりません。"
    End If

    Sleep 1000 ' テスト画面を目視する（適時調整する）
    ' ==========================================================================
    ' ●【検証2：画面外要素の自動スクロール補正 ＋ 物理操作フォールバック】
    ' ・動的IDの変化等でセレクタが見つからない場合でも、ピッカー記録時の BoundingBox(論理座標) が
    '   指定されていれば、Convert-BoundingBoxToScreenPoint が以下を自動実行する：
    '     1. 対象要素のY座標が現在の表示領域外(スクロール先)にある場合は、自動で画面中央へスクロール
    '     2. スクロール後の論理座標 × DPR + ウィンドウ位置(PointToScreen) からOS物理座標を算出
    '     3. Win32 API でマウス移動・物理クリック・キーボード送信(SendKeys)を実行
    ' ==========================================================================
    Debug.Print "=========================================================="
    Debug.Print " >> [検証2] 画面外(スクロール先)要素に対する物理入力フォールバック..."
    targetUrl = "file:///" & sandboxPath & "12_scroll_shadow_dom.html"
    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
    rpaEngine.RunAction "Wait-WebPageLoad"

    ' 1. ページ下部にある #shadow-textarea の絶対論理座標(BoundingBox)を取得しておく
    bboxJson = rpaEngine.RunAction("Invoke-WebScript", CreateParams("Js", _
        "const el = deepQuerySelector('#shadow-textarea', document); " & _
        "const r = el.getBoundingClientRect(); " & _
        "return JSON.stringify({x: Math.round(r.left + window.scrollX), y: Math.round(r.top + window.scrollY), width: Math.round(r.width), height: Math.round(r.height)});"))
    Debug.Print " ◆ 事前取得したBoundingBox(論理座標): " & bboxJson

    ' 2. ページ最上部(0, 0)へ戻し、対象要素を画面の下端外へ隠す
    rpaEngine.RunAction "Invoke-WebScript", CreateParams("Js", "window.scrollTo(0, 0);")
    Sleep 500

    QueryPerformanceCounter startTime
    ' 3. 故意に存在しないセレクタを指定(TimeoutSec=2)し、自動スクロール＋物理入力フォールバックを発動させる
    result = rpaEngine.RunAction("Set-WebTextInput", CreateParams( _
        "Selector", "#not_exist_selector_test", _
        "Value", "Fallback Scroll & Input OK!", _
        "BoundingBox", bboxJson, _
        "TimeoutSec", 2))
    QueryPerformanceCounter endTime
    elapsedTimeMs = (endTime - startTime) / freq * 1000
    Debug.Print " ◆ 計測/物理入力フォールバック完了 (TimeMs) : " & Format(elapsedTimeMs, "0.00")
    Debug.Print " ◆ フォールバック応答: " & Replace(result, vbLf, " ")
    ' 物理キー送信(SendKeys)の描画反映を待ってからテキストエリアの値を読み取り検証する
    Sleep 300
    result = rpaEngine.RunAction("Get-WebText", CreateParams("Selector", "#shadow-textarea"))
    Debug.Print " -> 物理入力後の取得値(#shadow-textarea): '" & result & "'"
    If InStr(result, "Fallback Scroll & Input OK!") > 0 Then
        Debug.Print " ◆ [検証2 OK] 物理入力値の反映を確認: " & result
    Else
        Err.Raise 999, "TEST", "物理入力フォールバック後の値が反映されていません (取得値: " & result & ")"
    End If

    TEST_Part16 = True
    Exit Function
ErrorHandler:
    ' --- 共通エラー処理(現在のプロシージャ名) ---
    Call HandleError_Type1("TEST_Part16")
    TEST_Part16 = False
End Function

' ==============================================================================
' Part 21: ブラウザ標準のPDFビューア (Get-WebEmbedPdfUrl のテスト)
' .. 埋め込みPDF(<embed>)から絶対URLを動的に抽出し、Fetch API でサイレント保存する検証
' ==============================================================================
Private Function TEST_Part21() As Boolean
    Debug.Print "=========================================================="
    Debug.Print "Part 21: ブラウザ標準のPDFビューア(Get-WebEmbedPdfUrlのテスト) "
    Debug.Print "=========================================================="
    On Error GoTo ErrorHandler
    
    Dim targetUrl As String
    Dim actualPdfUrl As String
    
    Dim saveDir As String
    Dim saveFileName As String
    Dim fullSavePath As String
    Dim isExist As String
    
    saveDir = ThisWorkbook.Path & "\RPA_Downloads"
    If Dir(saveDir, vbDirectory) = "" Then MkDir saveDir
    saveFileName = "W3C_Embed_Downloaded.pdf"
    fullSavePath = saveDir & "\" & saveFileName
    If Dir(fullSavePath) <> "" Then Kill fullSavePath
       
    targetUrl = "https://www.w3.org/WAI/ER/tests/xhtml/testfiles/resources/pdf/dummy.pdf"
    Debug.Print " >> PDFをブラウザ内蔵ビューアで開きます..."
    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
    
    ' ==========================================================================
    ' ●【PDF内蔵ビューア起動時の非同期ラグ対策】
    ' ・PDFデータの読み込み完了後、ブラウザ内蔵のPDFビューア(PDFium等の独立プロセス)が起動し、
    '   画面上に <embed> 要素が描画されるまでには非同期のタイムラグが発生する。
    ' ・プロセスの切り替わりと描画猶予として2秒待機してから要素確認を行う。
    ' ==========================================================================
    Sleep 2000
    
    ' 1. ブラウザ標準のPDFビューア(embed要素)の出現を確認する
    isExist = rpaEngine.RunAction("Test-WebElement", CreateParams("Selector", "embed[type='application/pdf']", "TimeoutSec", 3))
    Debug.Print " !! Test-WebElement: 画面の状態によって処理を分岐させる (Wait-WebElement / Wait-WebXPathElement)"
    If isExist <> "True" Then
        Debug.Print " !! [スキップ] 指定したPDF要素が存在しませんでした。"
        Err.Raise 999, "TEST", "指定したPDF要素が存在しませんでした。"
    End If
    
    ' 2. Get-WebEmbedPdfUrl を実行し、embed要素が保持している絶対URLを抽出する（PS側で about:blank 等を自動補正）
    actualPdfUrl = rpaEngine.RunAction("Get-WebEmbedPdfUrl")
    Debug.Print " ◆ 取得/絶対PDF-URL: " & actualPdfUrl
    
    If actualPdfUrl = "" Then
        Debug.Print "=========================================================="
        Debug.Print " !! URLの抽出に失敗しました。"
        Debug.Print "    PDFのDOM構造が特殊であるか、サードパーティ製の拡張機能が"
        Debug.Print "    内蔵ビューアの動作に干渉している可能性があります。"
        Debug.Print "=========================================================="
        Err.Raise 999, "TEST", "URLの抽出に失敗しました (空のURLが返却されました)"
    End If
    
    ' 3. ダウンロードの事前予約 (ダイアログ抑止 ＆ 保存先とファイル名を固定)
    rpaEngine.RunAction "Enable-SilentDownload", CreateParams("DownloadDirectory", saveDir, "FileName", saveFileName)
    ' 4. 抽出したURLを使って、Fetch APIで裏側からバイナリを直接ダウンロード
    rpaEngine.RunAction "Invoke-WebFetchDownload", CreateParams("TargetUrl", actualPdfUrl)
    ' 5. ダウンロード完了待機
    rpaEngine.RunAction "Wait-FileDownload", CreateParams("FilePath", fullSavePath, "TimeoutSec", 30)
    
    If Dir(fullSavePath) <> "" Then
        Debug.Print " ◆ 保存/FetchDL: " & fullSavePath
    Else
        Err.Raise 999, "TEST", "ダウンロードファイルが見つかりません"
    End If
    
    ' ==========================================================================
    ' ●【PDFダウンロード後の後処理（画面クリア・元画面への復帰パターン）】
    ' ・直リンク単一タブ型では about:blank へ遷移してPDFビューアのプロセスを解放する。
    ' ・パターンA (同一タブ内で遷移したPDF画面から元のページへ「戻る」場合):
    '     rpaEngine.RunAction "Invoke-WebScript", CreateParams("Js", "window.history.back();")
    '     rpaEngine.RunAction "Wait-WebPageLoad"
    ' ・パターンB (別ウィンドウ/仮想タブとして開いたPDF画面を「閉じる」場合):
    '     rpaEngine.RunAction "Invoke-WebScript", CreateParams("Js", "window.close();")
    '     Sleep 500 ' タブ破棄と親画面へのフォーカス復帰待ち
    ' ==========================================================================
    Debug.Print " >> 後処理を実行します..."
    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", "about:blank")
    Debug.Print " !! 要件に応じた後処理パターン A、B（今回は実行スキップ）"

    TEST_Part21 = True
    Exit Function
ErrorHandler:
    ' --- 共通エラー処理(現在のプロシージャ名) ---
    Call HandleError_Type1("TEST_Part21")
    TEST_Part21 = False
End Function
