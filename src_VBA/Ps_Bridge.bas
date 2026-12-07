Attribute VB_Name = "Ps_Bridge"
Option Explicit

' --- 特定ウィンドウの最前面移動用API宣言 ---
Private Declare PtrSafe Function SetForegroundWindow Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function IsIconic Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function ShowWindow Lib "user32" (ByVal hwnd As LongPtr, ByVal nCmdShow As Long) As Long
Private Const SW_RESTORE As Long = 9
    
' --- 例外情報格納用構造体 ---
Public Type RpaExceptionInfo
    HasError As Boolean
    FunctionName As String
    ErrorType As String
    Message As String
    Details As String
    RawText As String
End Type
    
' --- 可変長引数(ParamArray)からのDictionary生成 ---
Public Function CreateParams(ParamArray args() As Variant) As Scripting.Dictionary
    Dim dict As New Scripting.Dictionary
    Dim i As Integer
    
    ' 引数のペア不一致判定： 奇数個の場合は空の辞書を返却する。
    If (UBound(args) - LBound(args) + 1) Mod 2 <> 0 Then
        Debug.Print " !! [CreateParams] 警告: 引数の数が奇数（キーと値のペア不一致）のため空のDictionaryを返却しました。"
        Set CreateParams = dict
        Exit Function
    End If
    
    ' キーと値のペア登録： 2つずつループして辞書へ追加する。
    For i = LBound(args) To UBound(args) - 1 Step 2
        dict.Add CStr(args(i)), args(i + 1)
    Next i
    
    Set CreateParams = dict
End Function

' --- PowerShellエラー文字列の構造体パース ---
Public Function ParseRpaError(ByVal errString As String) As RpaExceptionInfo
    Dim result As RpaExceptionInfo
    result.HasError = False
    result.RawText = errString
    
    ' 正規表現オブジェクトの生成： 遅延バインディングでVBScript.RegExpを生成する。
    Dim regEx As Object
    Set regEx = CreateObject("VBScript.RegExp")

    ' パターン定義（[関数名] [種別]: 本文）： まずヘッダと本文を確実に分離する。
    regEx.Pattern = "^\[(.*?)\] \[(.*?)\]:\s*(.+)$"
    regEx.IgnoreCase = True
    regEx.Global = False
    
    Dim matches As Object
    Set matches = regEx.Execute(errString)
    
    If matches.Count > 0 Then
        Dim subMatches As Object
        Set subMatches = matches(0).subMatches
        
        result.HasError = True
        result.FunctionName = subMatches(0)
        result.ErrorType = subMatches(1)

        ' 末尾の (Details) を括弧のネスト深度を考慮して分離する（Message内の括弧やXPath内括弧との誤結合を防止）。
        Dim bodyText As String
        bodyText = Trim$(subMatches(2))
        result.Message = bodyText
        result.Details = ""

        If Right$(bodyText, 1) = ")" Then
            Dim depth As Long, idx As Long, ch As String
            depth = 0
            For idx = Len(bodyText) To 1 Step -1
                ch = Mid$(bodyText, idx, 1)
                If ch = ")" Then
                    depth = depth + 1
                ElseIf ch = "(" Then
                    depth = depth - 1
                    If depth = 0 Then
                        If idx > 1 And Mid$(bodyText, idx - 1, 1) = " " Then
                            result.Message = Trim$(Left$(bodyText, idx - 1))
                            result.Details = Mid$(bodyText, idx + 1, Len(bodyText) - idx - 1)
                        End If
                        Exit For
                    End If
                End If
            Next idx
        End If
    Else
        ' フォーマット外の予期せぬエラーの場合（フォールバック）
        result.HasError = True
        result.FunctionName = "Unknown"
        result.ErrorType = "内部エラー"
        result.Message = errString
    End If
    
    ParseRpaError = result
End Function

' --- Excelを強制的に最前面に持ってくる関数 ---
Public Sub ForceFocusExcel()
    On Error Resume Next
    Dim hwnd As LongPtr
    hwnd = Application.hwnd
    
    ' Excelが最小化されている場合は元に戻す
    If IsIconic(hwnd) Then
        ShowWindow hwnd, SW_RESTORE
    End If
    
    ' 最前面に移動
    SetForegroundWindow hwnd
    ' VBAのAppActivateも併用（念のため）
    AppActivate Application.Caption
End Sub

