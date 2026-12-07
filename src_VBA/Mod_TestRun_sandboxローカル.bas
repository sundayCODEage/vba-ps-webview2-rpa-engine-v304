Attribute VB_Name = "Mod_TestRun_sandboxローカル"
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
' 【T2-1】（業務システム）：バッチ処理監視 ＆ ポーリング制御用 定数定義
' ==============================================================================
Private Const c_TimeoutSec As Integer = 30      ' 業務マスク解除・DL待機用のタイムアウト秒数
Private Const c_帳票状態 As Integer = 6         ' テーブルの列インデックス (0始まり: 7列目)
Private Const c_処理番号 As Integer = 7         ' テーブルの列インデックス (0始まり: 8列目)
Private Const c_処理番号_Add As Long = 900000   ' 正常終了（帳票○）時に付加する判定用オフセット値
Private loopCount As Integer                    ' ポーリング検索の試行回数カウンタ

' ==============================================================================
' ●【Debug.Print ログ出力プレフィックス規約】
'   " !! " : 注意メッセージ・ブラウザ制限事項・スキップ通知
' ・" >> " : 処理の始まり・ステップ進行・処置の補足説明（サブ項目は " -> "）
'   " ◆ " : 実行結果・取得データ・計測タイム・完了通知
' ==============================================================================

' ==============================================================================
'   RPAエンジン テスト ＆ 実装リファレンス (サンドボックス・一部公開サイト)
' ==============================================================================
Sub Test_Run0_Sandbox()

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
            "1.【T1】  基礎・汎用コンポーネント動作テスト" & vbCrLf & _
            "2.【T2-1】(SYS)：バッチ処理監視＆ポーリング制御" & vbCrLf & _
            "3.【T2-2】親画面⇒ポップアップ子画面 制御" & vbCrLf & _
            "4.【T2-3】Fetch APIによるPDFサイレントダウンロード" & vbCrLf & _
            "5.【T2-4】(Robust)デバッグ証跡出力＆曖昧テキスト解析" & vbCrLf & _
            " ---" & vbCrLf & _
            " a. ** TESTログ用 一括パート（T1）**" & vbCrLf & _
            " b. ** TESTログ用 一括パート（T2: -1,-2,-3）**" & vbCrLf & _
            " c. ** TESTログ用 一括パート（T2-4）**"
  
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
    ' ※ T21 / T24 の引数 isFlag1 について:
    '    True (一括実行時): Enable-WebDialogHandler でJSの alert() を自動応答し、無人で最後まで完走させる。
    '    False(個別実行時): 自動応答を設定せず、画面に出る alert() を人間が目視確認して手動でOKを押す動作を確認する。
    Select Case ans
        Case "0"
            If Not TEST_Part_T10() Then GoTo CleanUp
            Sleep 2000 ' テスト画面を目視する（以下、Sleepも同様、適時調整する）
            If Not TEST_Part_T21(True) Then GoTo CleanUp
            Sleep 2000
            If Not TEST_Part_T22() Then GoTo CleanUp
            Sleep 2000
            If Not TEST_Part_T23() Then GoTo CleanUp
            Sleep 2000
            If Not TEST_Part_T24(True) Then GoTo CleanUp
            Sleep 2000
        Case "1"
            If TEST_Part_T10() Then MsgBox "テストが終了しました。", vbInformation
            GoTo CleanUp
        Case "2"
            If TEST_Part_T21(False) Then MsgBox "テストが終了しました。", vbInformation
            GoTo CleanUp
        Case "3"
            If TEST_Part_T22() Then MsgBox "テストが終了しました。", vbInformation
            GoTo CleanUp
        Case "4"
            If TEST_Part_T23() Then MsgBox "テストが終了しました。", vbInformation
            GoTo CleanUp
        Case "5"
            If TEST_Part_T24(False) Then MsgBox "テストが終了しました。", vbInformation
            GoTo CleanUp
' テストログ用一括(イミディエイト制限MAX=200行対策の分割実行)
        Case "a", "A"
            If Not TEST_Part_T10() Then GoTo CleanUp
        Case "b", "B"
            If Not TEST_Part_T21(True) Then GoTo CleanUp
            Sleep 2000
            If Not TEST_Part_T22() Then GoTo CleanUp
            Sleep 2000
            If Not TEST_Part_T23() Then GoTo CleanUp
        Case "c", "C"
            If Not TEST_Part_T24(True) Then GoTo CleanUp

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
' 【T1】基礎・汎用コンポーネント動作テスト (01-04)
' .. フォーム操作(XPath/CSS/CDP) / 非同期待機 / テーブル抽出 / サイレントDLの検証
' ==============================================================================
Private Function TEST_Part_T10() As Boolean
    Debug.Print "=========================================================="
    Debug.Print "【T1】基礎・汎用コンポーネント動作テスト"
    Debug.Print "=========================================================="
    On Error GoTo ErrorHandler
    
    Dim sandboxPath As String
    Dim targetUrl As String
    Dim resText As String
    
    ' 実行時のエンジン動作設定 (要素ハイライト機能の制御: True=有効)
    rpaEngine.RunAction "Set-EngineConfig", CreateParams("EnableHighlight", True)

    ' ==========================================================================
    ' [テスト 1/4] 01_basic_form.html (同じ画面要素で XPath / CSSセレクタ / CDP 同等操作の比較)
    ' ==========================================================================
    Debug.Print " >> [** 1/4 **] テスト開始..."
    ' サンドボックスHTMLのパスを構築して遷移 (Windowsの \ を / に変換して file:/// URL化)
    sandboxPath = Replace(ThisWorkbook.Path & "\sandbox\", "\", "/")
    targetUrl = "file:///" & sandboxPath & "01_basic_form.html"
    Debug.Print " -> テストUrl: " & targetUrl

    ' ページ遷移 ＆ ページ全体の読み込み完了待機
    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
    rpaEngine.RunAction "Wait-WebPageLoad"
    
    ' 1. URLやタイトルに指定文字列が含まれるまで待機 (SPAやリダイレクト画面での遷移完了確認に有効)
    '    ※ TimeoutSec 省略時はエンジンのデフォルト値(15秒)が適用されます。
    rpaEngine.RunAction "Wait-WebUrlContains", CreateParams("Substring", "basic_form")
    rpaEngine.RunAction "Wait-WebTitleContains", CreateParams("Substring", "標準フォーム操作")
    
    ' 2. 現在のURL、およびページタイトル を取得
    resText = rpaEngine.RunAction("Get-WebUrl")
    Debug.Print " ◆ [URL]: " & resText
    resText = rpaEngine.RunAction("Get-WebTitle")
    Debug.Print " ◆ [Title]: " & resText

    ' ==========================================================================
    ' ●【パターンA】 XPath 指定による一連の操作
    ' ・特徴: 画面上の表示テキスト（//button[text()='承認'] 等）を基準に要素を特定できる。
    ' ・自動補正: Normalize-XPath により、text()='xxx' は contains(normalize-space(.),'xxx') へ
    '             自動変換され、HTMLソース上の改行や前後空白による不一致エラーを回避する。
    ' ・制限事項: ブラウザ仕様上、XPathは Shadow DOM の壁(#shadow-root)を越えられない。
    ' ==========================================================================
    Debug.Print " >> [パターン:A] XPathによる一連の操作を実行..."
    ' 1. テキスト入力 (内部で Wait-WebXPathElement を自動実行してから入力・input/changeイベント発火)
    rpaEngine.RunAction "Set-WebXPathTextInput", CreateParams("XPath", "//input[@id='txtInput']", "Value", "GEMINI 太郎")
    ' 2. ドロップダウン選択 (財政課: D02) ※Select要素の選択はCSSセレクタ指定の Select-WebDropdown を使用
    rpaEngine.RunAction "Select-WebDropdown", CreateParams("Selector", "#selDept", "Value", "D02")
    ' 3. チェックボックスをクリックしてトグル反転 (OFF -> ON)
    rpaEngine.RunAction "Invoke-WebXPathClick", CreateParams("XPath", "//input[@id='chkAgree']")
    ' 4. 反映ボタン クリック (mouseover/mousedown/mouseup/click の一連のイベントを発火)
    rpaEngine.RunAction "Invoke-WebXPathClick", CreateParams("XPath", "//button[@id='btnApply']")
    ' 5. 表示結果の読み取り (要素タグを自動判別し、input/selectなら .value、それ以外は .innerText を取得)
    resText = rpaEngine.RunAction("Get-WebXPathText", CreateParams("XPath", "//span[@id='lblDisplay']"))
    Debug.Print " ◆ [XPath結果] 画面反映テキスト: " & resText

    Sleep 2000 ' 目視確認用のウェイト
    ' ==========================================================================
    ' ●【パターンB】 CSS セレクタ 指定による「全く同じ要素」の操作（上書き実行テスト）
    ' ・特徴: 同一オリジンiframe (utilFindInFrames) と Shadow DOM (deepQuerySelector) の双方を
    '         自動的に再帰貫通して探索するため、モダンWebからレガシー画面まで最も汎用性が高い。
    ' ・最適化: Set-WebTextInput / Invoke-WebClick / Select-WebDropdown / Set-WebCheckbox 等は
    '           関数内部に Wait-WebElement を内包しているため、事前の待機コマンド記述は省略可能。
    ' ==========================================================================
    Debug.Print " >> [パターン:B] CSSセレクタによる一連の操作（上書き実行テスト）..."

    ' 1. 要素の事前存在確認 (Test-WebElement) と属性取得 (Get-WebAttribute)
    '    ※ Test-WebElement は要素が無くてもエラー停止せず "True" / "False" を返すため、条件分岐(If文)に最適。
    '    ※ Get-WebAttribute は通常のHTML属性(href, placeholder等)に加え、checked / disabled / readonly / selected
    '       を指定した場合は現在の動的DOMプロパティ状態("true" または "")を取得できる。
    resText = rpaEngine.RunAction("Test-WebElement", CreateParams("Selector", "#txtInput", "TimeoutSec", 3))
    Debug.Print " ◆ [存在確認] #txtInput IsExist: " & resText
    resText = rpaEngine.RunAction("Get-WebAttribute", CreateParams("Selector", "#txtInput", "Attribute", "placeholder"))
    Debug.Print " ◆ [属性取得] #txtInput placeholder: " & resText

    ' 2. テキスト上書き入力 (内部で自動待機するため事前の Wait-WebElement は省略可能)
    rpaEngine.RunAction "Set-WebTextInput", CreateParams("Selector", "#txtInput", "Value", "GEMINI 花子")
    ' 3. ドロップダウン変更 (総務課: D01)
    rpaEngine.RunAction "Select-WebDropdown", CreateParams("Selector", "#selDept", "Value", "D01")
    ' 4. チェックボックスを専用関数 (Set-WebCheckbox) で明示的に OFF (State:=False) に設定
    '    ※ 現在のチェック状態を確認し、目標状態(True/False)と異なる場合のみクリック＆change発火を行う安全な関数。
    rpaEngine.RunAction "Set-WebCheckbox", CreateParams("Selector", "#chkAgree", "State", False)
    resText = rpaEngine.RunAction("Get-WebAttribute", CreateParams("Selector", "#chkAgree", "Attribute", "checked"))
    Debug.Print " ◆ [状態取得] #chkAgree checked状態: '" & resText & "' (空文字=OFF)"
    ' 5. 反映ボタン クリック
    rpaEngine.RunAction "Invoke-WebClick", CreateParams("Selector", "#btnApply")
    ' 6. 表示結果の読み取り
    resText = rpaEngine.RunAction("Get-WebText", CreateParams("Selector", "#lblDisplay"))
    Debug.Print " ◆ [CSS結果] 画面反映テキスト: " & resText

    Sleep 1000 ' 目視確認用のウェイト
    ' ==========================================================================
    ' ●【パターンC】 JSネイティブ実行およびCDPネイティブ操作
    ' ・Invoke-WebView2NativeScript : WebView2標準の ExecuteScriptAsync でJSを実行。
    ' ・Invoke-CdpScript            : WebSocket(CDP)の Runtime.evaluate でJSを高速評価。
    ' ・Invoke-CdpCommand           : CDPのJSON-RPCメソッドを直接発行し、ブラウザ深層を制御。
    ' ・Set-CdpNativeTextInput / Invoke-CdpNativeClick :
    '     JSの .click() や .value 代入ではなく、Chromium内部へ物理マウス・キー入力イベント
    '     (Input.dispatchMouseEvent / Input.insertText) を直接注入する（SPA対策）。
    ' ==========================================================================
    Debug.Print " >> [パターン:C] JSネイティブ実行およびCDPネイティブ操作..."
    
    ' ※ CDP無効モード(useCdpPort = 0)で起動された場合でもエラー停止しないよう On Error Resume Next で保護
    On Error Resume Next
    
    ' 1. CDPコマンド (ブラウザバージョンの取得)
    resText = rpaEngine.RunAction("Invoke-CdpCommand", CreateParams("Method", "Browser.getVersion"))
    If Err.Number <> 0 Then
        Debug.Print " !! Invoke-CdpCommand エラー(CDP無効モードのためスキップ): " & Err.Description
        Err.Clear
    Else
        On Error GoTo ErrorHandler
        Debug.Print " ◆ Invoke-CdpCommand / ブラウザバージョン: " & Left(Application.Trim(Replace(Replace(resText, vbCrLf, " "), vbLf, " ")), 90) & "..."

        ' 2. JSネイティブ実行 (UserAgentの取得)
        resText = rpaEngine.RunAction("Invoke-WebView2NativeScript", CreateParams("Js", "return navigator.userAgent;"))
        Debug.Print " ◆ NativeScript / UserAgent: " & Left(resText, 60) & "..."
        ' 3. CDP経由のJS実行 (Titleの取得)
        resText = rpaEngine.RunAction("Invoke-CdpScript", CreateParams("Js", "return document.title;"))
        Debug.Print " ◆ Invoke-CdpScript / title: " & resText
        ' 4. CDPネイティブ入力・クリック (OSフォーカスを奪わずにブラウザ内部で物理イベントを発火)
        rpaEngine.RunAction "Set-CdpNativeTextInput", CreateParams("Selector", "#txtInput", "Value", "GEMINI 三郎 (CDP)")
        rpaEngine.RunAction "Invoke-CdpNativeClick", CreateParams("Selector", "#btnApply")
        ' 5. 結果表示の読み取り
        resText = rpaEngine.RunAction("Get-WebText", CreateParams("Selector", "#lblDisplay"))
        Debug.Print " ◆ [CDP結果] 画面反映テキスト: " & resText
    End If
    
    ' エラーハンドリングを標準に戻す
    On Error GoTo ErrorHandler
    
    Sleep 1500 ' 目視確認用のウェイト
    ' ==========================================================================
    ' [テスト 2/4] 02_async_load.html (非同期待機・Invisible消滅待機・Load比較)
    ' ==========================================================================
    Debug.Print " >> [** 2/4 **] テスト開始..."
    targetUrl = "file:///" & sandboxPath & "02_async_load.html"
    Debug.Print " -> テストUrl: " & targetUrl

    ' ==========================================================================
    ' ●【ページロード待機命令（4種）の使い分け】
    '
    ' 1. Wait-WebPageLoad (標準待機・原則デフォルト)
    '    - 判定: 親画面および同一オリジン子iframeすべての document.readyState === 'complete' ＋ 300ms安定待機
    '    - 用途: 通常の画面遷移時。フレームを含む画面全体の構築完了を確実に待つ場合。
    ' 2. Wait-WebDocumentReady (高速・軽量待機)
    '    - 判定: 子iframeの再帰待機や追加安定化待機を省略し、親ドキュメントの readyState === 'complete' を確認した瞬間に即時復帰
    '    - 用途: 背景通信が走り続ける画面や、file:// 環境で iframe を含む画面の高速待機。
    ' 3. Wait-WebElementInvisible / Wait-WebXPathElementDisappear / Wait-WebScreenUnlock (スピナー・マスク消滅待機)
    '    - 判定: 処理中スピナーや画面全体を覆う透過オーバーレイマスクが非表示になるまで待機
    '    - 用途: ボタンを押した後の「処理中...」ロック解除待ち（空振りクリック防止）。
    ' 4. Wait-WebNetworkIdle (非同期通信 Ajax/Fetch の静止待機)
    '    - 判定: ローディングマスクを出さずに裏で走る fetch / XHR の実行中カウンタが 0 になり、
    '            指定ミリ秒(デフォルト500ms)新たな通信が発生しなくなるまで待機。
    ' ==========================================================================
    Debug.Print " !! コード内の ●【ページロード待機命令（4種）の使い分け】を参照"

    ' ページ遷移 1回目：Wait-WebDocumentReady の速度計測
    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
    
    Debug.Print " >> 比較1: Wait-WebDocumentReady (DOMツリー構築完了のみを高速待機)..."
    QueryPerformanceCounter startTime
    rpaEngine.RunAction "Wait-WebDocumentReady"
    QueryPerformanceCounter endTime
    elapsedTimeMs = (endTime - startTime) / freq * 1000
    Debug.Print " ◆ 計測/Wait-WebDocumentReady (TimeMs) : " & Format(elapsedTimeMs, "0.00") & " ms (DOM解析完了)"
    
    ' ページ遷移 2回目：Wait-WebPageLoad の速度計測
    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
    
    Debug.Print " >> 比較2: Wait-WebPageLoad (全フレームcomplete＋安定化待機を含めて完全待機)..."
    QueryPerformanceCounter startTime
    rpaEngine.RunAction "Wait-WebPageLoad"
    QueryPerformanceCounter endTime
    elapsedTimeMs = (endTime - startTime) / freq * 1000
    Debug.Print " ◆ 計測/Wait-WebPageLoad (TimeMs) : " & Format(elapsedTimeMs, "0.00") & " ms (全リソースロード完了)"
    ' ==========================================================================
    ' --- 非同期UI（スピナー消滅 ＆ 結果要素出現）の待機処理 ---
    ' ボタン押下によりスピナー(#loadingSpinner)が出現し、3秒後に消えて結果(#asyncResult)が出現する
    rpaEngine.RunAction "Invoke-WebXPathClick", CreateParams("XPath", "//button[@id='btnStartAsync']")
    
    ' 1. ローディング表示(#loadingSpinner)が非表示(display:none / visibility:hidden / サイズ0)になるまで待機
    Debug.Print " >> ローディング表示の消滅(Wait-WebElementInvisible)を監視中..."
    rpaEngine.RunAction "Wait-WebElementInvisible", CreateParams("Selector", "#loadingSpinner", "TimeoutSec", 10)
    Debug.Print " ◆ [成功] ローカルスピナーの非表示(Invisible)を確認しました"
    
    ' 2. 処理結果(#asyncResult)がDOM上に出現し可視状態(Visible)になるまでポーリング待機
    rpaEngine.RunAction "Wait-WebXPathElement", CreateParams("XPath", "//div[@id='asyncResult']", "TimeoutSec", 10)
    Debug.Print " ◆ [成功] 非同期結果要素の出現(Visible)を確認しました"
    
    Sleep 2000 ' 目視確認用のウェイト
    ' ==========================================================================
    ' [テスト 3/4] 03_table_data.html (テーブル抽出 ＆ iframe内操作検証)
    ' ==========================================================================
    Debug.Print " >> [** 3/4 **] テスト開始..."
    targetUrl = "file:///" & sandboxPath & "03_table_data.html"
    Debug.Print " -> テストUrl: " & targetUrl
    
    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
    
    ' ※ Chromium（Edge/Chrome）では、PCローカル上の file:// プロトコルで別ファイルの <iframe> を読み込んだ際、
    '   同一生起元ポリシー(CORS)制限により子フレームへのアクセスが遮断されるため、Wait-WebDocumentReady で軽量待機する。
    Debug.Print " >> file:// ＋ iframe 環境のため Wait-WebDocumentReady で待機..."
    rpaEngine.RunAction "Wait-WebDocumentReady"
    Sleep 1000
    
    ' ==========================================================================
    ' ●【Export-WebTableToCsv (Webテーブル抽出の2つのモード)】
    ' ・パターンA (メモリ高速展開): FileName に "" (空文字) を指定すると、ディスクへのCSV保存をスキップし、
    '                               行区切り "<R>"・列区切り "<T>" の文字列のみをVBAへ高速返却する（ポーリング監視に最適）。
    ' ・パターンB (CSVファイル保存): FileName に "xxx.csv" を指定すると、Logs\<SessionId>\ 配下にUTF-8でCSV保存しつつ、
    '                               同時に戻り値として "<R>" / "<T>" 区切り文字列も返却する。
    ' ・オプション (ExpandMergedCells): True を指定すると、rowspan / colspan の結合セルを全セルへ展開して出力する。
    ' ・補足 (複数ページ表の自動結合): 次ページボタンがある表は Export-WebPagedTableToCsv (Lib-WebCustomUI) を使用する。
    ' ==========================================================================

    ' --- A. パターンA: メモリへ文字列として一括取得 (職員テーブル) ---
    Dim rawTableData As String
    rawTableData = rpaEngine.RunAction("Export-WebTableToCsv", CreateParams("Selector", "#sampleTable", "FileName", ""))
    
    Dim rows() As String
    Dim cols() As String
    Dim i As Long
    
    ' <R> (行区切り) と <T> (列区切り) による二次元データのパース
    rows = Split(rawTableData, "<R>")
    Debug.Print " ◆ [成功:パターンA] メモリ抽出完了 (総行数: " & UBound(rows) + 1 & " 行)"
    For i = 0 To UBound(rows)
        cols = Split(rows(i), "<T>")
        Debug.Print "    [行 " & i & "] " & Join(cols, " | ")
    Next i
    
    ' --- B. パターンB: 通常のCSVファイルとして直接出力 ---
    Dim csvFileName As String
    csvFileName = "Ch1_ExportedTable.csv"
    
    QueryPerformanceCounter startTime ' 処理開始時刻の記録
    ' PSエンジン内部で -Force 上書き保存されるため、VBA側の事前Killは不要
    rpaEngine.RunAction "Export-WebTableToCsv", CreateParams("Selector", "#sampleTable", "FileName", csvFileName)
    
    QueryPerformanceCounter endTime ' 処理終了時刻の記録
    elapsedTimeMs = (endTime - startTime) / freq * 1000
    Debug.Print " ◆ テーブル出力所要時間: " & Format(elapsedTimeMs, "0.00") & " ミリ秒"
    Debug.Print " ◆ [成功:パターンB] CSVファイル直接出力完了 (Logsフォルダ内: " & csvFileName & ")"

    ' --- C-1. インフレーム(iframe)内要素の出現待機 ＆ クリック検証 (ローカル制限の確認) ---
    ' ==========================================================================
    ' ※ file://（ローカルHTML）環境におけるブラウザ制限:
    '   Chromiumの厳格な Same-Origin Policy により、ローカルファイル(file://)同士の外部 iframe アクセスは
    '   Origin: null (クロスオリジン扱い) としてブラウザ通信層で一律ブロックされます。
    ' （※ 13_popup_dl_and_custom_ui.html のような srcdoc 埋め込みフレームや、本番の http:// / https:// 環境では発生しません）
    ' ==========================================================================
    On Error Resume Next
    
    Debug.Print " !! file://（ローカルHTML）環境における外部iframe制限の確認 (※仕様上タイムアウトになります)"
    ' 1. iframe(#testFrame) 内のボタン(#btnFrameAction)出現待機
    rpaEngine.RunAction "Wait-WebElementInFrame", CreateParams( _
        "FrameSelector", "#testFrame", _
        "ElementSelector", "#btnFrameAction", _
        "TimeoutSec", 5)
    
    ' 2. iframe(#testFrame) 内のボタン(#btnFrameAction)クリック実行
    rpaEngine.RunAction "Invoke-WebClickInFrame", CreateParams( _
        "FrameSelector", "#testFrame", _
        "ElementSelector", "#btnFrameAction", _
        "TimeoutSec", 5)
    Err.Clear
    On Error GoTo ErrorHandler

    ' --- C-2. 公開Webサイト (https://) での iframe 内要素の操作検証 ---
    ' ==========================================================================
    ' ※ 通常の Invoke-WebClick 等も同一オリジンiframeを自動透過しますが、特定のフレームを明示指定して
    '    操作したい場合は Wait-WebElementInFrame / Invoke-WebClickInFrame を使用します。
    ' ==========================================================================
    On Error Resume Next
    
    Debug.Print " >> 公開Webサイト(https://)での iframe 明示操作検証..."
    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", "https://the-internet.herokuapp.com/iframe")
    rpaEngine.RunAction "Wait-WebPageLoad", CreateParams("TimeoutSec", cTimeout20)
    
    Debug.Print " !! 以下テストは公開Webサイトにアクセスできた前提で検証（オフライン環境を考慮し On Error Resume Next）"
    If Err.Number = 0 Then
        rpaEngine.RunAction "Wait-WebElementInFrame", CreateParams( _
            "FrameSelector", "#mce_0_ifr", _
            "ElementSelector", "body#tinymce", _
            "TimeoutSec", 15)
        If Err.Number = 0 Then
            Debug.Print " ◆ [Wait-WebElementInFrame] iframe内のエディタ要素(body#tinymce)出現を確認"
            ' 2. iframe(#mce_0_ifr) 内のエディタ本体(body#tinymce)をクリックしてフォーカス獲得
            rpaEngine.RunAction "Invoke-WebClickInFrame", CreateParams( _
                "FrameSelector", "#mce_0_ifr", _
                "ElementSelector", "body#tinymce")
            If Err.Number = 0 Then
                Debug.Print " ◆ [Invoke-WebClickInFrame] iframe内のエディタ本体クリックを実行しました"
            End If
        End If
    End If
    If Err.Number <> 0 Then
        Debug.Print " !! 公開Webサイト検証をスキップしました: " & Err.Description
        Err.Clear
    End If
    
    On Error GoTo ErrorHandler

    Debug.Print " >> キャッシュクリア(CacheOnly)実行..."
    rpaEngine.RunAction "Clear-WebCache", CreateParams("Mode", "CacheOnly")
    DoEvents
    
    Sleep 2000 ' 目視確認用のウェイト
    ' ==========================================================================
    ' [テスト 4/4] 04_file_download.html (サイレントダウンロード)
    ' ==========================================================================
    
    ' ●【Enable-SilentDownload ＆ Wait-FileDownload の連携】
    ' 1. ダウンロードが発生するボタンを押す「前」に Enable-SilentDownload で保存先フォルダとファイル名を予約する。
    '    （FileNameに空文字 "" を指定した場合は、サーバー側の元ファイル名がそのまま使われる）
    '    ※ 親画面で一度設定すれば、window.open 等で開く子画面(仮想タブ)へも設定が自動継承される。
    ' 2. 既存の同名ファイルが保存先に残っているとブラウザが「ファイル名 (1).csv」と連番付与してしまい、
    '    Wait-FileDownload が指定ファイル名を検知できなくなるため、事前に Dir & Kill で削除しておく。
    ' 3. クリック発火後、Wait-FileDownload で一時ファイル(.crdownload)の消失と排他ロック解除を待機する。
    ' ==========================================================================
    Debug.Print " >> [** 4/4 **] テスト開始..."
    targetUrl = "file:///" & sandboxPath & "04_file_download.html"
    Debug.Print " -> テストUrl: " & targetUrl

    Dim downloadDir As String
    Dim saveFileName As String
    Dim fullSavePath As String
    
    downloadDir = ThisWorkbook.Path & "\RPA_Downloads"
    If Dir(downloadDir, vbDirectory) = "" Then MkDir downloadDir
    saveFileName = "Ch1_DownloadTest.csv"
    fullSavePath = downloadDir & "\" & saveFileName
    
    ' 同名ファイルの事前削除（ブラウザによる "(1)" 連番付与の防止）
    If Dir(fullSavePath) <> "" Then Kill fullSavePath
    
    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
    rpaEngine.RunAction "Wait-WebPageLoad"
    
    QueryPerformanceCounter startTime ' 処理開始時刻の記録
    
    ' 1. 保存先フォルダとファイル名を固定予約 (OSの「名前を付けて保存」ダイアログを抑止)
    rpaEngine.RunAction "Enable-SilentDownload", CreateParams("DownloadDirectory", downloadDir, "FileName", saveFileName)
    ' 2. ダウンロード発火リンクをクリック
    rpaEngine.RunAction "Invoke-WebXPathClick", CreateParams("XPath", "//a[@id='dlLink']")
    ' 3. 一時ファイル (.crdownload) の消滅とファイル書き込みロック解除を監視待機
    rpaEngine.RunAction "Wait-FileDownload", CreateParams("FilePath", fullSavePath, "TimeoutSec", 15)
    
    QueryPerformanceCounter endTime ' 処理終了時刻の記録
    elapsedTimeMs = (endTime - startTime) / freq * 1000
    Debug.Print " ◆ 計測/DL所要時間 (TimeMs) : " & Format(elapsedTimeMs, "0.00") & " ミリ秒"
    Debug.Print " ◆ 保存/SilentDownload (" & fullSavePath & ")"

    ' ==========================================================================
    ' ●【Clear-WebCache (キャッシュ・履歴クリアの2つのモード)】
    ' ・Mode:="CacheOnly" (デフォルト) : 画像や一時ディスクキャッシュのみを削除（ログインCookie等は維持）。
    ' ・Mode:="All"                    : CookieやLocalStorageを含めた全セッション履歴を初期化。
    ' ==========================================================================
    Debug.Print " >> キャッシュクリア(CacheOnly / All)実行..."
    rpaEngine.RunAction "Clear-WebCache", CreateParams("Mode", "CacheOnly")
    DoEvents
    rpaEngine.RunAction "Clear-WebCache", CreateParams("Mode", "All")

    TEST_Part_T10 = True
    Exit Function
ErrorHandler:
    ' --- 共通エラー処理(現在のプロシージャ名) ---
    Call HandleError_Type1("TEST_Part_T10")
    TEST_Part_T10 = False
End Function

' ==============================================================================
' 【T2-1】（業務システム）：バッチ処理監視 ＆ ポーリング制御 (05_business_batch.html)
' .. マスク解除待機・標準ダイアログ自動応答・疑似Ajaxテーブル解析・ポーリングループの実装パターン
' ==============================================================================
Private Function TEST_Part_T21(ByVal isFlag1 As Boolean) As Boolean
    Debug.Print "=========================================================="
    Debug.Print "【T2-1】（業務システム）：バッチ処理監視 ＆ ポーリング制御"
    Debug.Print "=========================================================="
    On Error GoTo ErrorHandler
    
    Dim targetUrl As String
    Dim sandboxPath As String
    
    Dim xpathStr As String
    Dim rawData As String
    Dim getJobId As Long
    ' 1回目(処理中)と2回目(正常終了)の検索結果を保持する配列
    Dim arrJobId() As Long
    ReDim arrJobId(1 To 2)
    
    ' サンドボックスHTMLのパスを構築して遷移
    sandboxPath = Replace(ThisWorkbook.Path & "\sandbox\", "\", "/")
    targetUrl = "file:///" & sandboxPath & "05_business_batch.html"
    Debug.Print " -> テストUrl: " & targetUrl

    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
    rpaEngine.RunAction "Wait-WebPageLoad"
    
    ' ==========================================================================
    ' ●【Enable-WebDialogHandler / Get-WebDialogText (標準ダイアログ制御)】
    ' ・役割: 業務システムで発火する window.alert / confirm / prompt による画面ロックを防ぎ、
    '         バックグラウンドで即座に自動応答（Action:="Accept" または "Dismiss"、PromptInput:="入力値"）を返す。
    ' ・運用上の注意: JSフック(_rpaDialogConfig)はページ遷移時に初期化されるため、
    '                 現在開いているページのダイアログを即時捕捉する場合は「対象画面への遷移後」に実行する。
    ' ==========================================================================
    If isFlag1 = True Then
        Debug.Print " >> [自動応答モード(isFlag1=True)] Enable-WebDialogHandler を設定します..."
        rpaEngine.RunAction "Enable-WebDialogHandler", CreateParams("Action", "Accept")
    Else
        Debug.Print " !! [手動確認モード(isFlag1=False)] バッチ起動時のalertダイアログは画面上で手動OKを押してください"
    End If
    
    ' 初期表示時のマスク（もしあれば）を解除待機
    Call IPK_MaskUnlock
    
    ' 1. 対象年度の入力（テスト画面のID指定入力）
    xpathStr = "//input[@id='selectedLabel_IP325210SC~nenNendo_08']"
    rpaEngine.RunAction "Set-WebXPathTextInput", CreateParams("XPath", xpathStr, "Value", "令和08年度")
    
    If isFlag1 = True Then
        ' 2. F11: バッチ処理の起動（専用拡張関数 Invoke-WebIpkFuncClick で #FUNC11 をクリック）
        '    ※ Invoke-WebIpkFuncClick はフォーカス受けダミーボタン(#HJ-SET-FOCUSFUNCTION11)があれば先にフォーカスを当てて
        '       前項目の onblur を確定させてから親の #FUNC11 をクリックする業務システム特化関数（ダミーが無い画面でもそのまま動作）。
        Debug.Print " >> F11: バッチ処理を起動します（拡張関数 Invoke-WebIpkFuncClick）..."
        rpaEngine.RunAction "Invoke-WebIpkFuncClick", CreateParams("FuncNumber", 11)

        ' 3. 汎用マスク解除待機 (Wait-WebScreenUnlock) で1秒間の #opmask 消滅を自動検知
        '    ※ セレクタやXPathを指定しなくても、z-index>=100 で画面の80%以上を覆うマスク要素を自動認識して消滅を待つ。
        rpaEngine.RunAction "Wait-WebScreenUnlock", CreateParams("TimeoutSec", c_TimeoutSec)
    
        ' 4. 自動応答した alert ダイアログの通知メッセージを取得 (取得後に内部保持変数はクリアされる)
        Debug.Print " ◆ [自動応答Alert取得]: " & rpaEngine.RunAction("Get-WebDialogText")
    Else
        ' 2. F11: バッチ処理の起動（標準の Invoke-WebXPathClick）
        Debug.Print " >> F11: バッチ処理を起動します（手動でブラウザのOKボタンを押してください）..."
        xpathStr = "//li[@id='FUNC11']"
        rpaEngine.RunAction "Invoke-WebXPathClick", CreateParams("XPath", xpathStr)
        
        ' 起動後のマスク解除を待機
        Call IPK_MaskUnlock
    End If
 
    ' ==========================================================================
    ' (ポーリング監視) バッチ完了まで F4検索 を繰り返し実行するループ
    ' ・1回目のF4検索: 最上段の最新ジョブ(100011)が「処理中(帳票:×)」であることを確認し、処理番号を記憶。
    ' ・2回目のF4検索: 最上段の最新ジョブ(100011)が「正常終了(帳票:○)」に変化するとオフセット(+900000)が
    '                  加算されて 1000011 が返るため、完了を検知してループを抜ける。
    ' ==========================================================================
    loopCount = 0
    ' 検索 1回目：処理中の状態を確認する
    Debug.Print " >> 検索1回目（処理中ステータスの確認）..."
    Do Until arrJobId(1) > 0
        Call Wait_F4検索_Loop1(rawData, getJobId)
        arrJobId(1) = getJobId
    Loop
    Debug.Print " ◆ [1回目判定結果] 処理番号: " & arrJobId(1) & " (まだ処理中)"

    ' 検索 2回目：バッチが「正常終了」して900000が加算されるのを待つ
    Debug.Print " >> 検索2回目（バッチ完了まで2秒間隔でポーリング監視）..."
    Do Until arrJobId(2) > 0
        Application.Wait Now + TimeValue("00:00:02") ' 2秒間隔でポーリング
        Call Wait_F4検索_Loop1(rawData, getJobId)
        
        ' 1回目の処理番号(100011) に 900000 を足した値(1000011) に変化したか検証
        If arrJobId(1) < c_処理番号_Add And (arrJobId(1) + c_処理番号_Add) = getJobId Then
            ' OK: 1回目は「処理中」だったが、今回「正常終了」へ変化した
            arrJobId(2) = getJobId
        ElseIf arrJobId(1) >= c_処理番号_Add And arrJobId(1) = getJobId Then
            ' OK: 最初から「正常終了」していたケース
            arrJobId(2) = getJobId
        Else
            ' まだ処理中のためループ継続
            Debug.Print " >> [監視中...] 処理中または完了待ちです (得られた値: " & getJobId & ")"
            getJobId = 0
        End If
    Loop
    
    ' 実際の元の処理番号（100011）を復元算出する
    getJobId = arrJobId(2) - c_処理番号_Add
    Debug.Print " ◆ [バッチ完了] 処理番号: " & getJobId & " のバッチ処理が正常終了しました。"

    TEST_Part_T21 = True
    Exit Function
ErrorHandler:
    ' --- 共通エラー処理(現在のプロシージャ名) ---
    Call HandleError_Type1("TEST_Part_T21")
    TEST_Part_T21 = False
End Function

' --- IPK_MaskUnlock：画面オーバーレイ（#opmask）の消滅待機 ---
' .. 業務システム特有の「画面操作不可マスク」のIDが判明している場合、XPathで明示指定して消滅を待機する
Private Sub IPK_MaskUnlock()
    Dim maskXPath As String
    ' 業務システムでよく見られるマスク要素のID候補をOR指定
    maskXPath = "//*[@id='opmask' or @id='opFreezePane' or @id='mask']"
    ' 指定要素が画面上から消失(非表示)するまで自動待機
    rpaEngine.RunAction "Wait-WebXPathElementDisappear", CreateParams("XPath", maskXPath, "TimeoutSec", c_TimeoutSec)
End Sub

' --- Wait_F4検索_Loop1：F4検索実行 ＆ テーブル状態解析 ---
' .. F4キー（検索ボタン）を押し、テーブルデータをメモリ取得(FileName="")して最新行の状態をパースする
Private Sub Wait_F4検索_Loop1(ByRef rawData As String, ByRef getJobId As Long)
    Dim rows() As String
    Dim cols() As String
    Dim xpathStr As String
    Dim selectorStr As String
    
    ' 1. F4: 検索ボタンのクリック
    xpathStr = "//li[@id='FUNC4']"
    rpaEngine.RunAction "Invoke-WebXPathClick", CreateParams("XPath", xpathStr)
    ' 2. 検索実行時の操作不可マスク(800ms)の消滅を待つ
    Call IPK_MaskUnlock
    ' 3. 動的テーブルデータの取得 (FileName="" でディスク出力をスキップしメモリ返却)
    selectorStr = "#IP100710G-variable-body-table"
    rawData = rpaEngine.RunAction("Export-WebTableToCsv", CreateParams("Selector", selectorStr, "FileName", ""))
    ' 取得失敗またはタイムアウト判定 (最大30回で強制中断)
    loopCount = loopCount + 1
    If rawData = "" Or loopCount > 30 Then
        Err.Raise 999, "Wait_F4検索", "テーブルデータの取得に失敗したか、検索がタイムアウトしました (試行回数: " & loopCount & ")"
    End If
    ' 4. 行・列の分解パース処理
    rows = Split(rawData, "<R>")
    ' rows(0)はヘッダー行のため、最新データである rows(1) を解析対象とする
    cols = Split(rows(1), "<T>")
    getJobId = 0
    ' 5. データの数値判定と「正常終了（帳票○）」フラグの加算
    If IsNumeric(cols(c_処理番号)) Then
        getJobId = CLng(cols(c_処理番号))
        ' 帳票列が「○」になっている（バッチ完成）場合は 900000 を加算して完了マークとする
        If cols(c_帳票状態) = "○" Then
            getJobId = getJobId + c_処理番号_Add
        End If
    End If
    
    ' デバッグログ出力
    Debug.Print " -> [F4検索結果] 行数: " & UBound(rows) & " | 処理番号RAW: " & cols(c_処理番号) & " | 状態: " & cols(c_帳票状態) & " -> 判定値: " & getJobId
End Sub

' --- Click_AndWaitDialog：クリック ＆ Ajax部分更新待機（実務汎用ラッパー例） --- (参考)
' .. ダイアログ表示やAjax部分更新を伴うボタン押下時に、DocumentReady とマスク解除を一括待機する
Private Sub Click_AndWaitDialog(ByVal xpathStr As String, ByVal selectorStr As String, Optional ByVal waitMs As Long = 500)
    ' 1. 要素のクリック (XPathまたはCSSセレクタ)
    If xpathStr <> "" Then rpaEngine.RunAction "Invoke-WebXPathClick", CreateParams("XPath", xpathStr)
    If selectorStr <> "" Then rpaEngine.RunAction "Invoke-WebClick", CreateParams("Selector", selectorStr)
    ' 2. DOMの準備状態確認 (準備完了まで最大10秒待機)
    rpaEngine.RunAction "Wait-WebDocumentReady", CreateParams("TimeoutSec", 10)
    ' 3. オペレーションマスクの解除待機（XPath指定 ＋ 汎用ScreenUnlockの二段構え）
    Call IPK_MaskUnlock
    rpaEngine.RunAction "Wait-WebScreenUnlock", CreateParams("TimeoutSec", c_TimeoutSec)
    If waitMs > 0 Then Sleep waitMs
End Sub

' ==============================================================================
' 【T2-2】親画面 ⇒ ポップアップ子画面 制御 (06_popup_parent.html / 06_popup_child.html)
' .. 仮想タブ捕獲・タブ一覧確認(List-Tabs)・タイトル切替(Switch-TabByTitle)・window.close自動復帰の検証
' ==============================================================================
Private Function TEST_Part_T22() As Boolean
    Debug.Print "=========================================================="
    Debug.Print "【T2-2】親画面 ⇒ ポップアップ子画面 制御"
    Debug.Print "=========================================================="
    On Error GoTo ErrorHandler

    Dim targetUrl As String
    Dim sandboxPath As String

    Dim xpathStr As String
    Dim resCode As String
    Dim resName As String
    
    ' サンドボックスHTMLのパスを構築して遷移
    sandboxPath = Replace(ThisWorkbook.Path & "\sandbox\", "\", "/")
    targetUrl = "file:///" & sandboxPath & "06_popup_parent.html"
    Debug.Print " -> テストUrl: " & targetUrl

    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
    rpaEngine.RunAction "Wait-WebPageLoad"

    ' ==========================================================================
    ' ●【仮想タブ（ポップアップ捕獲）とタブ管理コマンド】
    ' ・自動捕獲: window.open や target="_blank" による新規ウィンドウ要求は、NewWindowRequested イベントで
    '             インターセプトされ、window.opener の親子関係を維持したまま内部の「仮想タブ(GUID)」として生成される。
    ' ・List-Tabs         : 現在開いている全タブの TabId / Url / Title / IsActive をJSON配列文字列で返す。
    ' ・Switch-TabByTitle : タイトルの部分一致で操作対象タブを切り替え、CDPセッションも新タブへ自動再接続する。
    ' ・Switch-Tab / Set-ActiveTab : TabId ("P01" 等) を直接指定してアクティブタブを切り替える。
    ' ・自動破棄・復帰    : 子画面側で window.close() が実行されると、WindowCloseRequested イベントが発火して
    '                       仮想タブのリソースを自動破棄(Dispose)し、親画面(P01)へ自動的にフォーカスを戻す。
    ' ==========================================================================

    ' A. 親画面 ⇒ ポップアップ子画面へ移動
    ' 1. F2ボタンを押して子画面(ポップアップ)を起動する
    Debug.Print " >> [親画面] F2: 部門検索(子画面) を呼び出します..."
    xpathStr = "//li[@id='FUNC2']"
    rpaEngine.RunAction "Invoke-WebXPathClick", CreateParams("XPath", xpathStr)
    ' ポップアップウィンドウが描画されるのを少し待機する
    Application.Wait Now + TimeValue("00:00:01")
    
    ' 2. 子画面捕獲後のタブ一覧（親P01 ＋ 子GUID の計2件）をJSONで確認
    Debug.Print " ◆ [List-Tabs (子画面起動時)]: " & rpaEngine.RunAction("List-Tabs")
    
    ' 3. 子画面へアクティブタブを切り替え（タイトル文字列の一部分を指定）
    Debug.Print " >> [タブ切替] 子画面（部門検索）へフォーカスを移動..."
    rpaEngine.RunAction "Switch-TabByTitle", CreateParams("TitleSubstring", "部門検索")

    ' B. 子画面での操作（絞り込み ＆ データ選択）
    ' 1. 検索キーワード入力（「財政」で絞り込み）
    xpathStr = "//input[@id='searchKeyword']"
    rpaEngine.RunAction "Set-WebXPathTextInput", CreateParams("XPath", xpathStr, "Value", "財政")
    ' 2. 検索ボタンクリック
    xpathStr = "//button[@id='btnSearch']"
    rpaEngine.RunAction "Invoke-WebXPathClick", CreateParams("XPath", xpathStr)
    ' 3. 財政課 (D02) の「選択」ボタンをクリック
    '    (クリックすると親画面に値が渡され、子画面は window.close() で自動的に閉じて破棄される)
    Debug.Print " >> [子画面] 財政課(D02) を選択して確定する..."
    xpathStr = "//button[@id='btnSelect_D02']"
    rpaEngine.RunAction "Invoke-WebXPathClick", CreateParams("XPath", xpathStr)
    ' 子画面クローズと親画面への反映処理を待機する
    Application.Wait Now + TimeValue("00:00:01")

    ' C. 親画面へフォーカスを復帰 ＆ 値引き継ぎの確認
    Debug.Print " >> [タブ切替] 親画面（伝票入力）へフォーカスを復帰する..."
    ' 1. 子画面の自動破棄後、タブ一覧が親タブ(P01)の1件に戻っていることを確認し、明示的に親画面へ切り替え
    Debug.Print " ◆ [List-Tabs (自動クローズ後)]: " & rpaEngine.RunAction("List-Tabs")
    rpaEngine.RunAction "Switch-TabByTitle", CreateParams("TitleSubstring", "伝票入力")

    ' 2. 親画面へ値が引き継がれたか検証（方法①：Invoke-WebScript でJSの .value を直接取得）
    resCode = rpaEngine.RunAction("Invoke-WebScript", CreateParams("Js", "return document.getElementById('deptCode').value;"))
    resName = rpaEngine.RunAction("Invoke-WebScript", CreateParams("Js", "return document.getElementById('deptName').value;"))
    Debug.Print " >> [反映確認①: Invoke-WebScript] 部門コード: " & resCode & " | 部門名称: " & resName
    
    ' 3. 親画面へ値が引き継がれたか検証（方法②：標準関数 Get-WebText / Get-WebXPathText で input の value を取得）
    '    ※ Get-WebText / Get-WebXPathText は対象が <input> 要素の場合でも .value プロパティを自動で読み取ります。
    resCode = rpaEngine.RunAction("Get-WebText", CreateParams("Selector", "#deptCode"))
    resName = rpaEngine.RunAction("Get-WebXPathText", CreateParams("XPath", "//input[@id='deptName']"))
    
    If resCode = "D02" And resName = "財政課" Then
        Debug.Print " ◆ [反映確認②: Get-WebText/XPathText] 部門コード: " & resCode & " | 部門名称: " & resName
    Else
        Err.Raise 999, "TEST", "親画面への値引き継ぎに失敗しました (取得値: " & resCode & " / " & resName & ")"
    End If

    TEST_Part_T22 = True
    Exit Function
ErrorHandler:
    ' --- 共通エラー処理(現在のプロシージャ名) ---
    Call HandleError_Type1("TEST_Part_T22")
    TEST_Part_T22 = False
End Function

' ==============================================================================
' 【T2-3】Fetch APIによるPDFサイレントダウンロード (07_pdf_embed.html)
' .. ブラウザ内蔵PDFビューア(<embed>)からの絶対URL抽出と、UI操作を介さないバックグラウンド保存
' ==============================================================================
Private Function TEST_Part_T23() As Boolean
    Debug.Print "=========================================================="
    Debug.Print "【T2-3】Fetch APIによるPDFサイレントダウンロード"
    Debug.Print "=========================================================="
    On Error GoTo ErrorHandler

    Dim targetUrl As String
    Dim sandboxPath As String

    Dim fullSavePath As String
    Dim saveDir As String
    
    Dim saveFileName As String
    Dim actualPdfUrl As String

    ' サンドボックスHTMLのパスを構築
    sandboxPath = Replace(ThisWorkbook.Path & "\sandbox\", "\", "/")
    targetUrl = "file:///" & sandboxPath & "07_pdf_embed.html"
    Debug.Print " -> テストUrl: " & targetUrl
    
    saveFileName = "Ch2_FetchDownloaded.pdf"
    saveDir = ThisWorkbook.Path & "\RPA_Downloads"
    If Dir(saveDir, vbDirectory) = "" Then MkDir saveDir
    fullSavePath = saveDir & "\" & saveFileName

    ' 画面プレビュー表示用のダミーPDFを Sandbox フォルダ内に動的生成する
    Call CreateDummyPdfFile(ThisWorkbook.Path & "\sandbox\sample_report.pdf")
    ' 過去の保存済みテストファイルがあれば削除
    If Dir(fullSavePath) <> "" Then Kill fullSavePath
    
    ' ==========================================================================
    ' ●【Get-WebEmbedPdfUrl ＆ Invoke-WebFetchDownload によるPDF保存】
    ' ・背景: Edge内蔵のPDFビューアは独立したプラグインで描画されるため、ツールバーの「保存」ボタンを
    '         DOMやUIAから直接クリックすることができない。
    ' ・解決手順:
    '   1. Enable-SilentDownload で保存先フォルダとファイル名を予約する。
    '   2. Get-WebEmbedPdfUrl でページ内の <embed> や <iframe>、または直リンクPDFの絶対URLを抽出する。
    '   3. Invoke-WebFetchDownload に抽出したURLを渡し、ブラウザのログイン状態(Cookie/セッション)を
    '      維持したまま Fetch API でバイナリ(Blob)を取得してサイレントダウンロードを発火させる。
    '   4. Wait-FileDownload で保存完了を確認する。
    ' ==========================================================================

    ' 1. ダウンロードの事前予約 (ダイアログ抑止 ＆ 保存先固定)
    rpaEngine.RunAction "Enable-SilentDownload", CreateParams("DownloadDirectory", saveDir, "FileName", saveFileName)
    ' 2. PDF画面へ遷移 ＆ embed要素の出現待機
    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
    rpaEngine.RunAction "Wait-WebXPathElement", CreateParams("XPath", "//embed", "TimeoutSec", 15)

    ' 3. 埋め込みPDF(embed)の絶対URLを安全に取得する
    actualPdfUrl = rpaEngine.RunAction("Get-WebEmbedPdfUrl")
    Debug.Print " ◆ [解析成功] 抽出した絶対PDF-URL: " & actualPdfUrl

    QueryPerformanceCounter startTime ' 処理開始時刻の記録
    ' 4. Fetch APIで裏側からのサイレントダウンロードを発火 (file:// 環境でも Data URI 変換により動作)
    Debug.Print " >> Fetch API による自己ダウンロードイベントを発火中..."
    rpaEngine.RunAction "Invoke-WebFetchDownload", CreateParams("TargetUrl", actualPdfUrl)
    ' 5. 一時ファイル(.crdownload)の消失とロック解除を監視待機
    rpaEngine.RunAction "Wait-FileDownload", CreateParams("FilePath", fullSavePath, "TimeoutSec", 30)
    QueryPerformanceCounter endTime ' 処理終了時刻の記録
    elapsedTimeMs = (endTime - startTime) / freq * 1000
    Debug.Print " ◆ 計測/DL所要時間 (TimeMs) : " & Format(elapsedTimeMs, "0.00") & " ミリ秒"
    Debug.Print " ◆ [Fetch DL完了] 保存先: " & fullSavePath
    
    ' ==========================================================================
    ' ●【PDFダウンロード後の画面復帰パターン】
    ' ・パターンA (同一タブ内で遷移したPDF画面から元の画面へ「戻る」場合):
    '     rpaEngine.RunAction "Invoke-WebScript", CreateParams("Js", "window.history.back();")
    '     rpaEngine.RunAction "Wait-WebPageLoad"
    ' ・パターンB (別ウィンドウ/仮想タブで開いたPDF画面を「閉じる」場合):
    '     rpaEngine.RunAction "Invoke-WebScript", CreateParams("Js", "window.close();")
    '     Sleep 1000 ' 仮想タブの自動破棄と親画面(P01)への自動復帰を待機
    ' ==========================================================================

    TEST_Part_T23 = True
    Exit Function
ErrorHandler:
    ' --- 共通エラー処理(現在のプロシージャ名) ---
    Call HandleError_Type1("TEST_Part_T23")
    TEST_Part_T23 = False
End Function

' --- CreateDummyPdfFile：テスト用の正当なPDF1.4バイナリ生成ヘルパー ---
' .. テスト画面・ダウンロードファイルで目視確認できる文字(RPA TEST SUCCESS)付きPDFを出力する
Private Sub CreateDummyPdfFile(ByVal pdfPath As String)
    ' 既存の古いファイルがあれば削除して再生成
    If Dir(pdfPath) <> "" Then Kill pdfPath
    
    Dim pdfContent As String
    ' テキスト描画ストリーム(BT ... ET)を含む正当なPDF1.4データ
    pdfContent = "%PDF-1.4" & vbCrLf & _
                 "1 0 obj <</Type /Catalog /Pages 2 0 R>> endobj" & vbCrLf & _
                 "2 0 obj <</Type /Pages /Kids [3 0 R] /Count 1>> endobj" & vbCrLf & _
                 "3 0 obj <</Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources <</Font <</F1 4 0 R>>>> /Contents 5 0 R>> endobj" & vbCrLf & _
                 "4 0 obj <</Type /Font /Subtype /Type1 /BaseFont /Helvetica>> endobj" & vbCrLf & _
                 "5 0 obj <</Length 66>> stream" & vbCrLf & _
                 "BT" & vbCrLf & _
                 "/F1 24 Tf" & vbCrLf & _
                 "100 700 Td" & vbCrLf & _
                 "(RPA TEST SUCCESS - FETCH DL OK) Tj" & vbCrLf & _
                 "ET" & vbCrLf & _
                 "endstream" & vbCrLf & _
                 "endobj" & vbCrLf & _
                 "xref" & vbCrLf & _
                 "0 6" & vbCrLf & _
                 "0000000000 65535 f" & vbCrLf & _
                 "0000000010 00000 n" & vbCrLf & _
                 "0000000058 00000 n" & vbCrLf & _
                 "0000000114 00000 n" & vbCrLf & _
                 "0000000235 00000 n" & vbCrLf & _
                 "0000000304 00000 n" & vbCrLf & _
                 "trailer <</Size 6 /Root 1 0 R>>" & vbCrLf & _
                 "startxref" & vbCrLf & _
                 "422" & vbCrLf & _
                 "%%EOF"
    
    Dim fNo As Integer
    fNo = FreeFile
    Open pdfPath For Output As #fNo
    Print #fNo, pdfContent;
    Close #fNo
End Sub

' ==============================================================================
' 【T2-4】（Robust DOM Utilities）デバッグ証跡出力 ＆ 曖昧テキスト自動解析テスト (08_robust_dom.html)
' .. 非表示の同名ダミー要素を除外するセレクタ逆生成(Get-WebCssSelectorHint)と安全クリック(Invoke-WebSafeClick)
' ==============================================================================
Private Function TEST_Part_T24(ByVal isFlag1 As Boolean) As Boolean
    Debug.Print "=========================================================="
    Debug.Print "【T2-4】（Robust DOM Utilities）デバッグ証跡出力 ＆ 曖昧テキスト自動解析テスト"
    Debug.Print "=========================================================="
    On Error GoTo ErrorHandler

    Dim targetUrl As String
    Dim sandboxPath As String
    
    ' サンドボックスHTMLのパスを構築して遷移
    sandboxPath = Replace(ThisWorkbook.Path & "\sandbox\", "\", "/")
    targetUrl = "file:///" & sandboxPath & "08_robust_dom.html"
    Debug.Print " -> テストUrl: " & targetUrl

    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
    rpaEngine.RunAction "Wait-WebPageLoad"
    
    If isFlag1 = True Then
        ' 1. 「検索」ボタン押下時の alert('検索が実行されました！') を自動応答設定（画面遷移後に実行）
        Debug.Print " >> [自動応答モード(isFlag1=True)] Enable-WebDialogHandler を設定します..."
        rpaEngine.RunAction "Enable-WebDialogHandler", CreateParams("Action", "Accept")
    Else
        Debug.Print " !! [手動確認モード(isFlag1=False)] 『検索』ボタン押下時のalertは画面上で手動OKを押してください"
    End If
    
    ' 2. 画面内に3つ存在する「ニュース」リンク（スマホ用非表示・メイン可視・フッター非表示）から可視要素のみを狙撃
    If Not Test_FindAndSafeClick("ニュース") Then GoTo FailExit

    ' 3. 画面内に3つ存在する「検索」ボタンから可視要素のみを狙撃
    Application.Wait Now + TimeValue("00:00:01")
    If Not Test_FindAndSafeClick("検索") Then GoTo FailExit
    If isFlag1 = True Then
        Debug.Print " ◆ [検索ボタンAlert捕捉]: " & rpaEngine.RunAction("Get-WebDialogText")
    End If
    
    ' 4. 現状の画面証跡（全9種）を一括エクスポート
    If Not Export_DebugInfo_All("Robust DOM 自動テスト完了時の全証跡") Then GoTo FailExit

    TEST_Part_T24 = True
    Exit Function
FailExit:
    TEST_Part_T24 = False
    Exit Function

ErrorHandler:
    ' --- 共通エラー処理(現在のプロシージャ名) ---
    Call HandleError_Type1("TEST_Part_T24")
    TEST_Part_T24 = False
End Function

' ==============================================================================
' ●【デバッグ・証跡エクスポート関数一覧】
' ※ 出力ファイルはすべて Logs\<SessionId>\ フォルダ配下へ保存されます（世代管理：最新5世代保持）。
' ※ 引数名が「Prefix」の関数はタイムスタンプや拡張子が自動付与されるため、拡張子なしで指定します。
'    引数名が「FileName」の関数は指定したファイル名（.csv / .txt）でそのまま保存されます。
'
'  1. Write-DebugTextFile       (引数: Text, FileName) : 任意のメモや変数値・状態をテキストファイルへ追記保存。
'  2. Export-WebHtml            (引数: Prefix)         : 同一オリジンiframeを含む全フレームのHTMLソースを保存。
'  3. Export-WebScreenshot      (引数: Prefix)         : ブラウザ描画領域のPNGスクショを保存（CDP優先・Native自動フォールバック）。
'  4. Export-WindowScreenshot   (引数: Prefix)         : タイトルバーや外枠を含むブラウザウィンドウ全体のPNGスクショを保存。
'  5. Export-WebElementsToCsv   (引数: FileName, Limit): 画面内の操作可能要素(a, button, input等)の属性と可視状態をCSV出力。
'  6. Export-WebFrameTreeToCsv  (引数: FileName)       : 多段iframe/frameのネスト階層ツリー構造をCSV出力。
'  7. Export-WindowHierarchyToCsv (引数: FileName)     : OS上で起動中の全ウィンドウプロセス一覧(HWND/Title)をCSV出力。
'  8. Export-WebDomSnapshot     (引数: Prefix)         : [CDP専用] 全DOMノードのスタイルと絶対座標(boundingBox)をJSON出力。
'  9. Export-WebLayoutDump      (引数: Prefix)         : [CDP専用] 画面のDPRやViewport等のレイアウトメトリクスをJSON出力。
' ==============================================================================
Private Function Export_DebugInfo_All(Optional ByVal userComment As String = "手動操作後の画面解析") As Boolean
    On Error GoTo ErrorHandler
    
    Dim timeStamp As String
    Dim resText As String
    
    timeStamp = Format(Now, "yyyyMMdd_HHmmss")
    Debug.Print " >> デバッグ証跡エクスポート開始 [" & userComment & "] ..."
    
    ' 1. デバッグメモのテキスト保存 (Write-DebugTextFile)
    rpaEngine.RunAction "Write-DebugTextFile", CreateParams("Text", userComment, "FileName", "DebugMemo_" & timeStamp & ".txt")
    ' 2. HTMLスナップショットの保存 (※Prefixには拡張子を付けない)
    rpaEngine.RunAction "Export-WebHtml", CreateParams("Prefix", "WebHtml")
    ' 3. 画面のPNGスクリーンショット保存
    rpaEngine.RunAction "Export-WebScreenshot", CreateParams("Prefix", "WebScreenshot")
    ' 4. ブラウザ枠を含むウィンドウ全体のスクリーンショット保存
    rpaEngine.RunAction "Export-WindowScreenshot", CreateParams("Prefix", "WindowScreenshot")
    ' 5. 画面内操作可能要素の属性CSV化
    rpaEngine.RunAction "Export-WebElementsToCsv", CreateParams("FileName", "WebElements_" & timeStamp & ".csv")
    ' 6. ネスト構造(FrameTree)のCSV化
    rpaEngine.RunAction "Export-WebFrameTreeToCsv", CreateParams("FileName", "WebFrameTree_" & timeStamp & ".csv")
    ' 7. OS上のウィンドウ階層(WindowHierarchy)のCSV化
    rpaEngine.RunAction "Export-WindowHierarchyToCsv", CreateParams("FileName", "WindowHierarchy_" & timeStamp & ".csv")
    
    ' 8. CDP専用ダンプ (Export-WebDomSnapshot / Export-WebLayoutDump)
    ' ※ 標準モード(useCdpPort = 0)起動時でもエラー中断しないよう On Error Resume Next でトライ＆キャッチ実行
    On Error Resume Next
    resText = rpaEngine.RunAction("Invoke-CdpCommand", CreateParams("Method", "Browser.getVersion"))
    If Err.Number <> 0 Then
        Debug.Print " !! Invoke-CdpCommand エラー(CDP無効モードのためSnapshot/Layout出力をスキップ): " & Err.Description
        Err.Clear
    Else
        On Error GoTo ErrorHandler
        Debug.Print " >> Invoke-CdpCommand 疎通OK / DOMSnapshot ＆ LayoutDump を出力します..."
        rpaEngine.RunAction "Export-WebDomSnapshot", CreateParams("Prefix", "DomSnapshot")
        rpaEngine.RunAction "Export-WebLayoutDump", CreateParams("Prefix", "LayoutDump")
    End If
    
    ' エラーハンドリングを標準に戻す
    On Error GoTo ErrorHandler

    Debug.Print " ◆ [完了] デバッグ・証跡ファイルを Logs フォルダへ出力しました。"
    Export_DebugInfo_All = True
    Exit Function
    
ErrorHandler:
    Call HandleError_Type1("Export_DebugInfo_All")
    Export_DebugInfo_All = False
End Function

' ==============================================================================
' ●【Robust DOM (Get-WebCssSelectorHint ＆ Invoke-WebSafeClick) の2段階狙撃】
' ・用途: レスポンシブデザイン等で「スマホ用の非表示メニュー(display:none)」と「PC用の可視メニュー」に
'         全く同じテキストのボタンが複数存在する画面において、非表示要素への誤爆を防ぐ。
' ・フェーズ1 (Get-WebCssSelectorHint):
'     曖昧なXPathに合致した全要素を window.DOMUtils.isVisible で厳密判定（display, visibility, opacity,
'     width/height>0）し、現在画面に見えている要素から一意のCSSセレクタを逆算生成する。
' ・フェーズ2 (Invoke-WebSafeClick):
'     生成されたセレクタの要素を画面中央へスクロール(scrollIntoView)し、再度可視性を確認してからクリックする。
' ==============================================================================
Public Function Test_FindAndSafeClick(ByVal visibleText As String) As Boolean
    On Error GoTo ErrorHandler
    
    Dim fuzzyXPath As String
    Dim cssSelector As String
    
    If Trim(visibleText) = "" Then
        MsgBox "ターゲット文字を入力してください (例: ニュース, 検索)", vbExclamation
        Test_FindAndSafeClick = False
        Exit Function
    End If
    
    Debug.Print " >> [Robust DOM] テキストターゲット探索: 『" & visibleText & "』 ..."
    
    ' 1. VBA側から曖昧XPathを生成 (aタグ、buttonタグ、inputタグ、role='button' 等を包括)
    fuzzyXPath = "//*[self::a or self::button or self::input or @role='button'][contains(., '" & visibleText & "') or @value='" & visibleText & "']"
    ' 2. フェーズ1: 内部の可視性エンジン(isVisible)で隠し要素を弾き、最適CSSセレクタを逆生成
    Debug.Print " >> フェーズ1: Get-WebCssSelectorHint による可視判定 ＆ セレクタ逆生成..."
    cssSelector = rpaEngine.RunAction("Get-WebCssSelectorHint", CreateParams("XPath", fuzzyXPath))
    If cssSelector = "" Then
        Debug.Print " !! [失敗] 画面上で可視状態の『" & visibleText & "』要素が見つかりませんでした。"
        MsgBox "画面上に見えている『" & visibleText & "』要素を発見できませんでした。", vbExclamation, "探索失敗"
        Test_FindAndSafeClick = False
        Exit Function
    End If
    Debug.Print " ◆ [解析成功] 生成された最適CSSセレクタ: " & cssSelector
    ' 3. フェーズ2: 生成された一意のセレクタを使って scrollIntoView ＆ 可視性再確認付き安全クリック
    Debug.Print " >> フェーズ2: Invoke-WebSafeClick によるスクロール ＆ 安全クリック..."
    rpaEngine.RunAction "Invoke-WebSafeClick", CreateParams("Selector", cssSelector, "TimeoutSec", 10)
    
    Debug.Print " ◆ [狙撃成功] 隠し要素を回避し、目的の『" & visibleText & "』を安全にクリックしました！"
    Test_FindAndSafeClick = True
    Exit Function

ErrorHandler:
    Call HandleError_Type1("Test_FindAndSafeClick")
    Test_FindAndSafeClick = False
End Function

