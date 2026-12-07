Attribute VB_Name = "Mod_RPA_Challengeデータ同梱"
Option Explicit

' ==============================================================================
' ●【高精度タイマー用 API宣言】
' .. Win32 APIを使用してミリ秒未満（マイクロ秒単位）の処理時間を正確に測定する
' ==============================================================================
Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (lpPerformanceCount As Currency) As Long
Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (lpFrequency As Currency) As Long

' --- 高精度タイマー計測用変数 ---
Private freq          As Currency    ' CPUの動作周波数 (タイマー精度)
Private startTime     As Currency    ' 計測開始カウント
Private endTime       As Currency    ' 計測終了カウント
Private elapsedTimeMs As Double      ' 計測経過時間 (ms)

' --- API宣言 ---
Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)

' --- エンジン本体・定数定義 ---
Private rpaEngine     As Ps_Engine   ' RPA操作エンジン本体クラス
Private Const PS_ENGINE_LIB As String = "\Ps_Engine_Core_v304.ps1"
Private Const cTimeout20    As Integer = 20 ' 公開サイト向けのページロード待機秒数

' ==============================================================================
' ●【Debug.Print ログ出力プレフィックス規約】
' ・" !! " : 注意メッセージ・ブラウザ制限事項・スキップ通知
' ・" >> " : 処理の始まり・ステップ進行・処置の補足説明（サブ項目は " -> "）
' ・" ◆ " : 実行結果・取得データ・計測タイム・完了通知
' ==============================================================================

' ==============================================================================
'   RPAチャレンジ (動的フォーム入力ベンチマーク：XPath個別 vs Set-WebFormBatch一括)
' ==============================================================================
Sub Test_RPAchallenge()
    Dim ws As Worksheet
    Set ws = ActiveWorkbook.ActiveSheet

    Dim msg As String
    Dim ans As VbMsgBoxResult
    Dim modeAns As String
    Dim useBatchMode As Boolean
    Dim isDebugLog As Boolean

    ' --- 1. データシートの確認および自動展開 ---
    msg = "【データシートの確認】" & vbCrLf & _
          "アクティブシート（このシート）にデータ準備が未済でしたら、" & vbCrLf & _
          "Array保存データをアクティブシートへ展開しますか？" & vbCrLf & _
          "     ( ※ 必要に応じてサイト最新のテストデータもご確認ください )"
    If ws.Cells(1, 1).Value = "First Name" And ws.Cells(1, 2).Value = "Last Name" Then
        ' データ設定済み
    Else
        ans = MsgBox(msg, vbQuestion + vbYesNo, "データ自動展開の確認")
        If ans = vbYes Then
            Call DeployDataWithHeaderToActiveSheet(ws)
        Else
            MsgBox "テストデータが無いため処理を中止します。", vbExclamation
            Exit Sub
        End If
    End If

    ' --- 2. 入力方式の選択（従来XPath個別 vs v304一括Batch比較） ---
    modeAns = InputBox( _
        "入力方式を選んでください：" & vbCrLf & _
        " 1. 標準モード (Set-WebXPathTextInput による相対XPath個別入力 / 計81回通信)" & vbCrLf & _
        " 2. 高速モード (Set-WebFormBatch による1ラウンド一括JSON入力 / 計21回通信)", _
        "RPA Challenge 実行モード選択", "2")
    If modeAns = "" Then Exit Sub
    If modeAns <> "1" And modeAns <> "2" Then
        MsgBox "1 または 2 を入力してください。", vbExclamation
        Exit Sub
    End If
    useBatchMode = (modeAns = "2")

    ' ==========================================================================
    Dim enginePath As String
    Dim sessionId As String
    Dim useCdpPort As Integer   ' 通信モードの設定 (0: 標準Nativeモード, 9222等: CDP高速通信モード)

    QueryPerformanceFrequency freq
    enginePath = ThisWorkbook.Path & PS_ENGINE_LIB
    sessionId = "SESSION_" & Format(Now, "yyyyMMdd_HHmmss")

    ' ==========================================================================
    ' ●【通信モード (useCdpPort) の選択基準】
    ' ・標準モード (useCdpPort = 0)   : WebView2標準APIのみで稼働。ポート競合リスクがなく実務運用の基本とする。
    ' ・CDPモード  (useCdpPort = 9222): WebSocket通信を併用。DOMSnapshot取得やOS非依存のCDP直接入力が可能。
    ' ※ CDPモード起動時でも、万が一CDP通信が失敗した際は自動的に標準(Native)APIへフォールバックする。
    
    ' ・isDebugLog = False にすると毎コマンドのパラメータ詳細(Params)出力を省き、ログ出力負荷を軽減できる。
    ' ==========================================================================
    Debug.Print " >> 通常の運用では標準モード(0)を推奨、テストではCDPポート番号(9222)を指定します。"
    useCdpPort = 9222
    isDebugLog = False ' ベンチマーク速度優先（詳細ログを見たい場合は True に変更）

    Set rpaEngine = New Ps_Engine
    
    ' --- PowerShellエンジンを起動 (Ps_Engine.StartEngine) ---
    ' 第1引数(sessionId)  : Logsフォルダ配下に作成されるセッション別サブフォルダ名
    ' 第2引数(enginePath) : Ps_Engine_Core のフルパス
    ' 第3引数(cdpPort)    : 0(標準) または 9222等の空きポート番号
    ' 第4引数(isDebugMode): True=実行コマンドとパラメータ詳細をイミディエイト(STDOUT)へ出力 / False=最小限のログのみ
    If Not rpaEngine.StartEngine(sessionId, enginePath, useCdpPort, isDebugLog) Then
        MsgBox "RPAエンジンの起動に失敗しました。", vbCritical, "起動エラー"
        Exit Sub
    End If

    ' ==========================================================================
    On Error GoTo ErrorHandler

    ' ==========================================================================
    ' ●【Set-EngineConfig (エンジン動作設定の動的変更)】
    ' ・EnableHighlight : True=XPath待機時(Wait-WebXPathElement)に対象要素を赤枠で800msハイライト表示する。
    '                     False=ハイライト処理をスキップし、本番運用時の処理速度を優先する。
    ' ※ Wait-WebXPathElement を内包する Invoke-WebXPathClick / Set-WebXPathTextInput / Get-WebXPathText でも有効。
    ' ==========================================================================
    ' 処理速度最優先のためハイライトをOFFにする
    rpaEngine.RunAction "Set-EngineConfig", CreateParams("EnableHighlight", False)

    ' ==========================================================================
    ' ●【Loop_TimeoutSec (VBA⇔PS間パイプ通信の最大待機秒数)】
    ' ・Ps_Engineクラスの初期値は30秒。PowerShell側コマンドの TimeoutSec よりも大きい値を設定し、
    '   PowerShell側が構造化エラー([ERROR])を返す前にVBA側が通信切断(Err 997)しないように保護する。
    ' ==========================================================================
    Debug.Print " ◆ SendAndReceive-タイムアウト(初期値) : " & rpaEngine.Loop_TimeoutSec & " 秒 -> 59 秒へ設定"
    rpaEngine.Loop_TimeoutSec = 59

    ' RPA Challenge サイトへ遷移
    rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", "https://rpachallenge.com/")
    rpaEngine.RunAction "Wait-WebPageLoad", CreateParams("TimeoutSec", cTimeout20)

    ' Excelを最前面に引き上げて開始確認ダイアログを表示
    Call ForceFocusExcel
    MsgBox "ページが表示されました。" & vbCrLf & _
           "選択モード: " & IIf(useBatchMode, "2. Set-WebFormBatch (一括高速)", "1. Set-WebXPathTextInput (XPath個別)") & vbCrLf & _
           "準備ができたら「 OK 」を押してください。", _
           vbInformation, "/// 準備待機 ///"

    ' ブラウザを最前面へ戻し、画面切替が落ち着くまで待機
    On Error Resume Next
    AppActivate "RPA Browser"
    On Error GoTo ErrorHandler
    Application.Wait Now + TimeValue("00:00:02")

    Debug.Print "=========================================================="
    Debug.Print " >> RPA Challenge 開始 [" & IIf(useBatchMode, "Set-WebFormBatch 一括モード", "Set-WebXPathTextInput 個別モード") & "]"

    ' [Start] ボタンをクリックして計測開始
    QueryPerformanceCounter startTime
    rpaEngine.RunAction "Invoke-WebClick", CreateParams("Selector", "button.waves-effect.col.s12.m12.l12.btn-large.uiColorButton")

    ' --- Excelのデータ行数分ループ (全10ラウンド: 2行目-11行目) ---
    Dim r As Long
    Dim batchDict As Scripting.Dictionary
    Dim fieldsJson As String

    For r = 2 To 11
        Application.StatusBar = "Round " & (r - 1) & " / 10 を入力中..."

        If useBatchMode Then
            ' ==================================================================
            ' ●【モード2：Set-WebFormBatch による1ラウンド一括高速入力】
            ' ・ランダム変化する id/name ではなく、不変属性 ng-reflect-name をCSS指定し、
            '   7項目を1回のJSONパイプ通信で一括入力・イベント発火する。
            ' ==================================================================
            Set batchDict = CreateParams( _
                "input[ng-reflect-name='labelFirstName']", CStr(ws.Cells(r, 1).Value), _
                "input[ng-reflect-name='labelLastName']", CStr(ws.Cells(r, 2).Value), _
                "input[ng-reflect-name='labelCompanyName']", CStr(ws.Cells(r, 3).Value), _
                "input[ng-reflect-name='labelRole']", CStr(ws.Cells(r, 4).Value), _
                "input[ng-reflect-name='labelAddress']", CStr(ws.Cells(r, 5).Value), _
                "input[ng-reflect-name='labelEmail']", CStr(ws.Cells(r, 6).Value), _
                "input[ng-reflect-name='labelPhone']", CStr(ws.Cells(r, 7).Value))
            fieldsJson = JsonConverter.ConvertToJson(batchDict)
            rpaEngine.RunAction "Set-WebFormBatch", CreateParams("FieldsJson", fieldsJson)
        Else
            ' ==================================================================
            ' ●【モード1：Set-WebXPathTextInput による相対XPath個別入力】
            ' ・ラベル文字から隣接inputを辿る相対XPathで1項目ずつ入力する。
            ' ==================================================================
            rpaEngine.RunAction "Set-WebXPathTextInput", _
                CreateParams("XPath", "//label[normalize-space(text())='First Name']/following-sibling::input", "Value", CStr(ws.Cells(r, 1).Value))
            rpaEngine.RunAction "Set-WebXPathTextInput", _
                CreateParams("XPath", "//label[normalize-space(text())='Last Name']/following-sibling::input", "Value", CStr(ws.Cells(r, 2).Value))
            rpaEngine.RunAction "Set-WebXPathTextInput", _
                CreateParams("XPath", "//label[normalize-space(text())='Company Name']/following-sibling::input", "Value", CStr(ws.Cells(r, 3).Value))
            rpaEngine.RunAction "Set-WebXPathTextInput", _
                CreateParams("XPath", "//label[normalize-space(text())='Role in Company']/following-sibling::input", "Value", CStr(ws.Cells(r, 4).Value))
            rpaEngine.RunAction "Set-WebXPathTextInput", _
                CreateParams("XPath", "//label[normalize-space(text())='Address']/following-sibling::input", "Value", CStr(ws.Cells(r, 5).Value))
            rpaEngine.RunAction "Set-WebXPathTextInput", _
                CreateParams("XPath", "//label[normalize-space(text())='Email']/following-sibling::input", "Value", CStr(ws.Cells(r, 6).Value))
            rpaEngine.RunAction "Set-WebXPathTextInput", _
                CreateParams("XPath", "//label[normalize-space(text())='Phone Number']/following-sibling::input", "Value", CStr(ws.Cells(r, 7).Value))
        End If

        ' [Submit] ボタンをクリックして次のラウンドへ
        rpaEngine.RunAction "Invoke-WebClick", CreateParams("Selector", "input[type='submit']")
    Next r

    QueryPerformanceCounter endTime
    elapsedTimeMs = (endTime - startTime) / freq * 1000
    Debug.Print " ◆ 計測/RPA Challenge (TimeMs) : " & Format(elapsedTimeMs, "0.00") & " ms (※サイト表示スコアとは通信分だけわずかに前後します)"

    Application.StatusBar = False
    MsgBox "RPA Challenge 完了！" & vbCrLf & _
           "VBA実測時間: " & Format(elapsedTimeMs, "0.00") & " ms" & vbCrLf & _
           "ブラウザ上の公式スコアも確認してください。", vbInformation

    Debug.Print " >> キャッシュクリア実行..."
    rpaEngine.RunAction "Clear-WebCache", CreateParams("Mode", "All")

CleanUp:
    ' 終了時は必ず CloseEngine を呼び出し、PowerShellプロセスとブラウザリソースを完全解放する
    If Not rpaEngine Is Nothing Then
        rpaEngine.CloseEngine
    End If
    Set rpaEngine = Nothing
    Application.StatusBar = False
    Exit Sub

' ==========================================================================
' エラーハンドラ
' .. PowerShell側の New-EngineException が生成した1行エラー文字列を ParseRpaError で
' .. 「関数名(FunctionName)」「エラー種別(ErrorType: 全10種)」「メッセージ」「詳細(Details)」に
' .. 分解し、エラー発生時の画面スクリーンショットを自動保存する。
' ==========================================================================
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

' ==============================================================================
' テストデータ： コード内のデータをアクティブシート（現在のシート）へ一括で展開する。
' ==============================================================================
Private Sub DeployDataWithHeaderToActiveSheet(ByVal ws As Worksheet)
    With ws.Cells.Font
        .Name = "BIZ UDゴシック"
        .Size = 11
    End With

    ' A列-G列の幅設定およびG列(電話番号)の文字列書式化（指数表記防止）
    ws.Columns("A:G").ColumnWidth = 18
    ws.Columns("G").NumberFormatLocal = "@"

    Dim headers As Variant
    headers = Array("First Name", "Last Name", "Company Name", "Role in Company", "Address", "Email", "Phone Number")

    Dim employees As Variant
    employees = Array( _
        Array("John", "Smith", "IT Solutions", "Analyst", "98 North Road", "jsmith@itsolutions.co.uk", "40716543298"), _
        Array("Jane", "Dorsey", "MediCare", "Medical Engineer", "11 Crown Street", "jdorsey@mc.com", "40791345621"), _
        Array("Albert", "Kipling", "Waterfront", "Accountant", "22 Guild Street", "kipling@waterfront.com", "40735416854"), _
        Array("Michael", "Robertson", "MediCare", "IT Specialist", "17 Farburn Terrace", "mrobertson@mc.com", "40733652145"), _
        Array("Doug", "Derrick", "Timepath Inc.", "Analyst", "99 Shire Oak Road", "dderrick@timepath.co.uk", "40799885412"), _
        Array("Jessie", "Marlowe", "Aperture Inc.", "Scientist", "27 Cheshire Street", "jmarlowe@aperture.us", "40733154268"), _
        Array("Stan", "Hamm", "Sugarwell", "Advisor", "10 Dam Road", "shamm@sugarwell.org", "40712462257"), _
        Array("Michelle", "Norton", "Aperture Inc.", "Scientist", "13 White Rabbit Street", "mnorton@aperture.us", "40731254562"), _
        Array("Stacy", "Shelby", "TechDev", "HR Manager", "19 Pineapple Boulevard", "sshelby@techdev.com", "40741785214"), _
        Array("Lara", "Palmer", "Timepath Inc.", "Programmer", "87 Orange Street", "lpalmer@timepath.co.uk", "40731653845") _
    )

    Dim startCell As Range
    Set startCell = ws.Range("A1")

    startCell.Resize(1, UBound(headers) + 1).Value = headers

    Dim r As Long, c As Long
    For r = 0 To UBound(employees)
        For c = 0 To UBound(employees(r))
            startCell.Offset(r + 1, c).Value = employees(r)(c)
        Next c
    Next r

    MsgBox "アクティブシート（" & ws.Name & "）へ見出しとデータを展開しました。", vbInformation
End Sub

