VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Ps_Engine"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' --- API宣言 ---
Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Private Declare PtrSafe Function GetTickCount Lib "kernel32" () As Long ' 日跨ぎ防止用API

' --- グローバル定数および変数定義 ---
Private PS_TIMEOUT_SEC  As Long                 ' メイン側から制御するタイムアウト秒数
Private Const PS_READ_RETRY_MS  As Integer = 50 ' CPU負荷と通信レスポンスの最適化を目的とした待機ミリ秒数(50ms)
Private psProcess   As Object
Private m_IsBusy    As Boolean ' 実行中ロックフラグ

' ==============================================================================
Private Sub Class_Initialize()
    PS_TIMEOUT_SEC = 30     ' フェイルセーフ（デフォルト: n秒）
End Sub

' --- メイン側から、タイムアウト値を設定・取得する。
Public Property Let Loop_TimeoutSec(ByVal sec As Long)
    PS_TIMEOUT_SEC = sec
End Property

Public Property Get Loop_TimeoutSec() As Long
    Loop_TimeoutSec = PS_TIMEOUT_SEC
End Property

' --- プロパティ ---
Public Property Get IsBusy() As Boolean
    IsBusy = m_IsBusy
End Property

' ==============================================================================
' --- インスタンス破棄時の安全な終了処理 ---
Private Sub Class_Terminate()
    On Error Resume Next
    Me.CloseEngine
End Sub

' --- PowerShellプロセスの非同期起動および初期化待機 ---
Public Function StartEngine(ByVal sessionId As String, ByVal enginePath As String, _
                    Optional ByVal cdpPort As Long = 0, Optional ByVal isDebugMode As Boolean = False) As Boolean
    Dim shellObj As Object
    Dim cmd As String
    Dim line As String
    Dim psDebugFlag As String
    Dim startTick As Double
    Dim elapsedMs As Double
    
    If isDebugMode Then psDebugFlag = "true" Else psDebugFlag = "false"
    
    If Not psProcess Is Nothing Then Me.CloseEngine
    On Error GoTo Catch
    Set shellObj = CreateObject("WScript.Shell")

    cmd = "powershell.exe -STA -NonInteractive -NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass " & _
          "-File """ & enginePath & """ " & _
          "-AppSessionId """ & sessionId & """ " & _
          "-CdpPort " & cdpPort & " " & _
          "-IsDebugModeFlg " & psDebugFlag
    Set psProcess = shellObj.exec(cmd)
    
    ' 起動待機タイムアウト保護： 無応答ハングはPS側(25秒)で遮断してReadLine()を解放し、
    ' 本監視(30秒)はログ継続中のREADY未到達を打ち切る（延長時はStartEngine前にLoop_TimeoutSecを設定）。
    startTick = GetUnsignedTickCount()
    Do While Not psProcess.StdOut.AtEndOfStream
        If psProcess.Status <> 0 Then Exit Do
        elapsedMs = GetUnsignedTickCount() - startTick
        If elapsedMs < 0 Then elapsedMs = elapsedMs + 4294967296#
        If elapsedMs > (CDbl(PS_TIMEOUT_SEC) * 1000#) Then
            Debug.Print "PS_Init: 起動待機タイムアウト (" & PS_TIMEOUT_SEC & "秒)"
            Exit Do
        End If
        line = psProcess.StdOut.ReadLine()
        Debug.Print "PS_Init: " & line
        If Trim$(line) = "READY" Then
            StartEngine = True
            Exit Function
        End If
        DoEvents
    Loop

Catch:
    Me.CloseEngine
    StartEngine = False
End Function

' --- アクションコマンドのJSONペイロード化および送信 ---
Public Function RunAction(ByVal cmdName As String, Optional dictParams As Scripting.Dictionary = Nothing) As String
    Dim jsonPayload As String
    Dim errNum As Long, errSrc As String, errDesc As String
    
    If psProcess Is Nothing Then
        Err.Raise 996, "PS_Engine", "PowerShellエンジンが起動していません（StartEngine未実行または終了済）"
        Exit Function
    End If
    
    ' ペイロード構築中の例外でロックが残留しないよう構築後にフラグを立てる
    jsonPayload = BuildPayload(cmdName, dictParams)
    m_IsBusy = True ' 実行中ロック開始

    On Error GoTo ErrHandler
    RunAction = SendAndReceive(jsonPayload)
    
    m_IsBusy = False ' 実行中ロック解除
    Exit Function
ErrHandler:
    errNum = Err.Number: errSrc = Err.Source: errDesc = Err.Description
    m_IsBusy = False
    Err.Raise errNum, errSrc, errDesc
End Function

' --- コマンドおよびパラメータのJSONペイロード構築 ---
Private Function BuildPayload(cmdName As String, dictParams As Scripting.Dictionary) As String
    Dim root As New Scripting.Dictionary
    
    root.Add "Command", cmdName
    If dictParams Is Nothing Then
        root.Add "Parameters", New Scripting.Dictionary
    Else
        root.Add "Parameters", dictParams
    End If
    
    ' VBA-JSONによる安全なJSON文字列への自動変換を実行する。
    BuildPayload = JsonConverter.ConvertToJson(root)
End Function

' --- 符号付き32bit Long の GetTickCount 値を符号なし32bit Double へ変換 ---
Private Function GetUnsignedTickCount() As Double
    Dim t As Long
    t = GetTickCount()
    If t < 0 Then GetUnsignedTickCount = CDbl(t) + 4294967296# Else GetUnsignedTickCount = CDbl(t)
End Function

' --- 標準入出力パイプを介したJSONの送受信およびタイムアウト監視 ---
Private Function SendAndReceive(jsonStr As String) As String
    Dim line As String
    Dim capturedResult As String
    Dim isCapturingResult As Boolean
    Dim startTick As Double
    Dim elapsedMs As Double
    
    Debug.Print "VBA -> PS: " & jsonStr
    
    ' PowerShellへのコマンド送信
    psProcess.StdIn.WriteLine jsonStr
    
    ' 監視開始時刻の記録 (GetTickCountを使用)
    startTick = GetUnsignedTickCount()
    isCapturingResult = False
    
    ' 応答待ちループ
    Do While True
        ' 1. 標準出力の読み取りと内容解析（終了直前の[ERROR]行を取りこぼさないよう生存確認より先に処理）
        If Not psProcess.StdOut.AtEndOfStream Then
            line = psProcess.StdOut.ReadLine()

            If Left(line, 8) = "[RESULT]" Then
                capturedResult = Mid(line, 9)
                isCapturingResult = True
            ElseIf Left(line, 9) = "[SUCCESS]" Then
                isCapturingResult = False
                SendAndReceive = capturedResult
                Exit Function
            ElseIf Left(line, 7) = "[ERROR]" Then
                isCapturingResult = False
                m_IsBusy = False
                Debug.Print "PS_STDOUT: " & line
                Err.Raise 999, "PS_Engine", Trim(Mid(line, 8))
                Exit Function
            ElseIf Left(line, 5) = "[LOG]" Then
                ' ログ行は複数行RESULTの途中であってもコンソール出力のみとする。
                Debug.Print "PS_STDOUT: " & line
            Else
                ' [RESULT]受信開始後に改行された2行目以降のデータ行を改行付きで連結する。
                If isCapturingResult Then
                    capturedResult = capturedResult & vbLf & line
                Else
                    Debug.Print "PS_STDOUT: " & line
                End If
            End If
            GoTo NextPoll
        End If

        ' 2. プロセスの生存確認（クラッシュ検知）
        If psProcess.Status <> 0 Then
            Set psProcess = Nothing
            m_IsBusy = False
            Err.Raise 998, "PS_Engine", "PowerShellプロセスが予期せず終了"
            Exit Function
        End If

        ' 3. タイムアウト判定 (ミリ秒単位で比較、24.9日/49.7日ラップアラウンドを回避)
        elapsedMs = GetUnsignedTickCount() - startTick
        If elapsedMs < 0 Then elapsedMs = elapsedMs + 4294967296#
        If elapsedMs > (CDbl(PS_TIMEOUT_SEC) * 1000#) Then
            Me.CloseEngine
            m_IsBusy = False
            Err.Raise 997, "PS_Engine", "PowerShell応答タイムアウト (" & PS_TIMEOUT_SEC & "秒)"
            Exit Function
        End If

NextPoll:
        DoEvents
        Sleep PS_READ_RETRY_MS
    Loop
End Function

' --- PowerShellエンジンの明示的なシャットダウン処理 ---
Public Sub CloseEngine()
    On Error Resume Next
    If Not psProcess Is Nothing Then
        psProcess.StdIn.WriteLine "{""Command"":""Quit""}"
        psProcess.StdIn.Close
        Sleep 500
        psProcess.Terminate
        Set psProcess = Nothing
        m_IsBusy = False
        Debug.Print "[PS_Engine] Engine Closed explicitly."
    End If
End Sub
