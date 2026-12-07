# ------------------------------------------------------------------------------
<#
  [デスクトップ操作モジュール]： Ps_Engine_Core を利用したOSネイティブ操作(.NET UIAutomationとWin32 API)を行い、
  ダイアログ操作や物理フォールバックとして機能する。
#>
# ------------------------------------------------------------------------------

# --- 外部アプリケーションウィンドウのアクティブ化 ---
# Win32 APIを用いて指定した外部ウィンドウを最前面へ引き上げる。
function Switch-AppWindow {
    param ([Parameter(Mandatory=$true)][string]$Name)

    $func = $MyInvocation.MyCommand.Name

    if ([string]::IsNullOrWhiteSpace($Name)) {
        throw (New-EngineException -Func $func -Type "引数エラー" -Message "ウィンドウ名(Name)が空です")
    }

    # ウィンドウの検索： 完全一致および部分一致によるウィンドウ検索を行う。
    $hwnd = [Win32Api.Win32Utils]::FindWindow([NullString]::Value, $Name)
    if ($hwnd -eq [IntPtr]::Zero -or $null -eq $hwnd) {
        # FindWindowで完全一致取得できなかった場合、プロセス一覧からタイトルを部分一致検索してハンドルを取得する。
        $proc = Get-Process | Where-Object {
            $_.MainWindowTitle -and $_.MainWindowTitle.IndexOf($Name, [System.StringComparison]::OrdinalIgnoreCase) -ge 0
        } | Select-Object -First 1
        if ($proc) { $hwnd = $proc.MainWindowHandle }
    }

    # ウィンドウの前面化： 取得したハンドルを用いてウィンドウを元のサイズで復元し最前面化する。
    if ($hwnd -and $hwnd -ne [IntPtr]::Zero) {
        # 最小化されている場合のみ復元(9 = SW_RESTORE)し、最大化状態の解除を防ぐ。
        if ([Win32Api.Win32Utils]::IsIconic($hwnd)) {
            [Win32Api.Win32Utils]::ShowWindow($hwnd, 9) | Out-Null
        }
        [Win32Api.Win32Utils]::SetForegroundWindow($hwnd) | Out-Null
        return "Focused: $Name"
    }
    throw (New-EngineException -Func $func -Type "未発見" -Message "指定されたウィンドウが見つかりません" -Details $Name)
}

# --- クリック処理専用ヘルパー ---
# 要素のバックグラウンドクリック、または物理クリックを実行する（内部関数）。
function Invoke-UiaClickInternal {
    param ($Element, $Mode, $Func)

    if ($Mode -ne "Safe") {
        # パターンモード（バックグラウンドクリック）： InvokePatternが利用可能な場合はバックグラウンドでクリックを発火する。
        $invokePattern = $null
        if ($Element.TryGetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern, [ref]$invokePattern)) {
            $invokePattern.Invoke()
            return
        }
        Write-DebugLog -Message "[$Func] 警告: InvokePattern非対応のため、Safeモード(物理クリック)へ自動フォールバックします。" -Level Warning
    }

    # 安全モード（物理クリック）： 要素をフォーカスし、Spaceキーを物理送信してクリックを代替する。
    try { $Element.SetFocus() } catch {}
    Start-Sleep -Milliseconds 100
    $wshell = $null
    try {
        $wshell = New-Object -ComObject WScript.Shell
        $wshell.SendKeys(" ")
    } finally {
        if ($null -ne $wshell) { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wshell) } catch {} }
    }
}

# --- 入力処理専用ヘルパー ---
# 要素への値の直接書き込み、または物理キー送信を実行する（内部関数）。
function Invoke-UiaInputInternal {
    param ($Element, $Value, $Mode, $Func)

    $focusTarget = $Element

    if ($Mode -ne "Safe") {
        # パターンモード（バックグラウンド入力）： ValuePattern(値の直接書き込みAPI)による入力を試行する。
        $valuePattern = $null
        if ($Element.TryGetCurrentPattern([System.Windows.Automation.ValuePattern]::Pattern, [ref]$valuePattern)) {
            $valuePattern.SetValue($Value)
            return
        }

        # ComboBox等の場合、内部にある子要素(Edit)がValuePatternを持っているか確認する。
        $childCondition = New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::ControlTypeProperty, [System.Windows.Automation.ControlType]::Edit)
        $editChild = $Element.FindFirst([System.Windows.Automation.TreeScope]::Children, $childCondition)
        if ($editChild) {
            if ($editChild.TryGetCurrentPattern([System.Windows.Automation.ValuePattern]::Pattern, [ref]$valuePattern)) {
                $valuePattern.SetValue($Value)
                return
            }
            $focusTarget = $editChild
        }
        Write-DebugLog -Message "[$Func] 警告: ValuePattern非対応のため、Safeモード(物理入力)へ自動フォールバックします。" -Level Warning
    }

    # 安全モード（物理入力）： 要素にフォーカスを当て、全選択・削除後に文字列を送信する。
    try { $focusTarget.SetFocus() } catch {}
    Start-Sleep -Milliseconds 100
    $wshell = $null
    try {
        $wshell = New-Object -ComObject WScript.Shell
        $wshell.SendKeys("^a")
        Start-Sleep -Milliseconds 50
        $wshell.SendKeys("{DELETE}")
        Start-Sleep -Milliseconds 50
        if (-not [string]::IsNullOrEmpty($Value)) {
            $escapedValue = $Value -replace '([+^%~()\[\]{}])', '{$1}'
            $wshell.SendKeys($escapedValue)
        }
    } finally {
        if ($null -ne $wshell) { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wshell) } catch {} }
    }
}

# --- 値取得専用ヘルパー ---
# 要素から ValuePattern または Name を用いて値を取得する（内部関数）。
function Get-UiaValueInternal {
    param ($Element)
    
    $valuePattern = $null
    # ValuePatternが存在する場合はそのCurrent.Valueを返す。
    if ($Element.TryGetCurrentPattern([System.Windows.Automation.ValuePattern]::Pattern, [ref]$valuePattern)) {
        return $valuePattern.Current.Value
    }
    
    # GetValueもComboBoxの子要素(Edit)まで探しに行く。
    $childCondition = New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::ControlTypeProperty, [System.Windows.Automation.ControlType]::Edit)
    $editChild = $Element.FindFirst([System.Windows.Automation.TreeScope]::Children, $childCondition)
    
    if ($editChild -and $editChild.TryGetCurrentPattern([System.Windows.Automation.ValuePattern]::Pattern, [ref]$valuePattern)) {
        return $valuePattern.Current.Value
    }
    return $Element.Current.Name
}

# --- UIAを利用したデスクトップアプリの要素操作 ---
# UIAutomationを用い、バックグラウンドパターンまたは物理キー送信でOS要素を操作する。
function Invoke-UiaAction {
    param (
        [Parameter(Mandatory=$true)][ValidateSet("Click", "Input", "GetText", "GetValue")][string]$Action,
        [AllowEmptyString()][string]$Name = "",
        [string]$AutomationId = "",
        [string]$Value = "",
        [ValidateSet("Pattern", "Safe")][string]$Mode = "Pattern",
        [int]$TimeoutSec = $global:CONFIG.DefaultTimeoutSec,
        [int]$PollIntervalMs = $global:CONFIG.PollIntervalMs
    )

    $func = $MyInvocation.MyCommand.Name

    try {
        if ([string]::IsNullOrEmpty($AutomationId) -and [string]::IsNullOrEmpty($Name)) {
            throw (New-EngineException -Func $func -Type "引数エラー" -Message "Name または AutomationId のいずれかを指定してください")
        }
        # 検索条件の構築： AutomationIdを優先して検索条件を構築する。
        $condition = if (-not [string]::IsNullOrEmpty($AutomationId)) {
            New-Object System.Windows.Automation.PropertyCondition(
                [System.Windows.Automation.AutomationElement]::AutomationIdProperty, $AutomationId
            )
        } else {
            New-Object System.Windows.Automation.PropertyCondition(
                [System.Windows.Automation.AutomationElement]::NameProperty, $Name
            )
        }

        # UIA要素の探索： タイムアウト付きで最前面ウィンドウへ動的に追従し、UIA要素を探索する。
        $element = $null
        $sw = [System.Diagnostics.Stopwatch]::StartNew()

        while ($sw.Elapsed.TotalSeconds -lt $TimeoutSec) {
            # 現在最前面にあるウィンドウのハンドルを取得する。
            $hwnd = [Win32Api.Win32Utils]::GetForegroundWindow()
            if ($hwnd -ne [IntPtr]::Zero) {
                try {
                    $root = [System.Windows.Automation.AutomationElement]::FromHandle($hwnd)
                    $element = $root.FindFirst([System.Windows.Automation.TreeScope]::Subtree, $condition)
                    if ($element) { break }
                } catch {}
            }
            [System.Windows.Forms.Application]::DoEvents()
            Start-Sleep -Milliseconds $PollIntervalMs
        }

        if (-not $element) { throw (New-EngineException -Func $func -Type "未発見" -Message "指定されたUIA要素が見つかりません" -Details "Timeout: ${TimeoutSec}s") }

        # アクションの実行： アクション種別に応じてヘルパー関数へルーティングする。
        switch ($Action) {
            "Click"    { Invoke-UiaClickInternal -Element $element -Mode $Mode -Func $func }
            "Input"    { Invoke-UiaInputInternal -Element $element -Value $Value -Mode $Mode -Func $func }
            "GetText"  { return $element.Current.Name }
            "GetValue" { return Get-UiaValueInternal -Element $element }
            default    { throw (New-EngineException -Func $func -Type "引数エラー" -Message "未対応のUIAアクションが指定されました" -Details $Action) }
        }
        return "Action Completed: $Action"

    } catch {
        # 既に New-EngineException で生成されたエラーならそのまま throw する。
        if ($_.Exception.Message -match "^\[.*?\] \[.*?\]:") { throw $_ }
        throw (New-EngineException -Func $func -Type "UIAエラー" -Message "UIA操作中に予期せぬエラーが発生しました" -Details $_.Exception.Message)
    }
}

# --- 「名前を付けて保存」ダイアログの捕捉および保存の実行 ---
# 保存ダイアログをWin32APIで捕捉し、クリップボード経由でパスを入力・保存する。
function Invoke-UiaSafeSaveAs {
    param(
        [Parameter(Mandatory=$true)][string]$FilePath,
        [int]$TimeoutSec = $global:CONFIG.DefaultTimeoutSec
    )

    $func = $MyInvocation.MyCommand.Name

    # 既存同名ファイル残存時の誤判定（古いファイルを完了とみなすサイレント失敗）を防ぐため事前状態を記録する。
    $preExists = Test-Path -LiteralPath $FilePath
    $preWriteTimeUtc = $null
    if ($preExists) {
        try {
            $preWriteTimeUtc = (Get-Item -LiteralPath $FilePath -ErrorAction Stop).LastWriteTimeUtc
        } catch {}
    }

    # 1. ダイアログ操作中のOLE競合を防ぐため、探索前にクリップボードへパスを格納する。
    $clipOk = $false
    for ($c = 1; $c -le 3; $c++) {
        try {
            [System.Windows.Forms.Clipboard]::SetText($FilePath)
            [System.Windows.Forms.Application]::DoEvents()
            $clipOk = $true
            break
        } catch {
            try {
                Set-Clipboard -Value $FilePath -ErrorAction Stop
                $clipOk = $true
                break
            } catch {}
        }
        Start-Sleep -Milliseconds 50
    }
    if (-not $clipOk) {
        throw (New-EngineException -Func $func -Type "UIAエラー" -Message "保存パスのクリップボード設定に失敗しました" -Details $FilePath)
    }

    $dialogNames = @("名前を付けて保存", "Save As", "保存", "Save")
    $hwnd = [IntPtr]::Zero
    $sw = [System.Diagnostics.Stopwatch]::StartNew()

    # 2. Win32APIによるハンドル取得： 標準ダイアログクラス(#32770)を優先探索する。
    while ($sw.Elapsed.TotalSeconds -lt $TimeoutSec) {
        foreach ($name in $dialogNames) {
            $hwnd = [Win32Api.Win32Utils]::FindWindow("#32770", $name)
            if (($hwnd -eq [IntPtr]::Zero -or $null -eq $hwnd) -and ($name -in @("名前を付けて保存", "Save As"))) {
                $hwnd = [Win32Api.Win32Utils]::FindWindow([NullString]::Value, $name)
            }
            if ($hwnd -ne [IntPtr]::Zero -and $null -ne $hwnd) { break }
        }
        if ($hwnd -ne [IntPtr]::Zero -and $null -ne $hwnd) { break }
        [System.Windows.Forms.Application]::DoEvents()
        Start-Sleep -Milliseconds 100
    }

    if ($hwnd -eq [IntPtr]::Zero -or $null -eq $hwnd) {
        throw (New-EngineException -Func $func -Type "未発見" -Message "保存ダイアログのウィンドウが見つかりませんでした")
    }

    # 3. ダイアログの前面化と内部Editコントロールの初期化完了待機（DoEventsでメッセージポンプを維持する）。
    try {
        [Win32Api.Win32Utils]::SetForegroundWindow($hwnd) | Out-Null
        for ($i = 0; $i -lt 12; $i++) {
            [System.Windows.Forms.Application]::DoEvents()
            Start-Sleep -Milliseconds 50
        }
    } catch {}

    Write-DebugLog -Message "[$func] 情報: ダイアログ捕捉完了(HWND=$hwnd)。デフォルトフォーカスを利用してパスを入力します。" -Level Info

    # 4. 物理キー送信： 各キー操作の間もDoEventsを回してUIスレッドのデッドロックを防止する。
    $wshell = $null
    try {
        Write-DebugLog -Message "[$func] 情報: 物理キー(SendKeys)で保存を実行します" -Level Info

        $wshell = New-Object -ComObject WScript.Shell

        $wshell.SendKeys("^a")
        for ($i = 0; $i -lt 2; $i++) { [System.Windows.Forms.Application]::DoEvents(); Start-Sleep -Milliseconds 50 }

        $wshell.SendKeys("{DELETE}")
        for ($i = 0; $i -lt 2; $i++) { [System.Windows.Forms.Application]::DoEvents(); Start-Sleep -Milliseconds 50 }

        $wshell.SendKeys("^v")
        for ($i = 0; $i -lt 6; $i++) { [System.Windows.Forms.Application]::DoEvents(); Start-Sleep -Milliseconds 50 }

        $wshell.SendKeys("{ENTER}")
        for ($i = 0; $i -lt 4; $i++) { [System.Windows.Forms.Application]::DoEvents(); Start-Sleep -Milliseconds 50 }

    } catch {
        throw (New-EngineException -Func $func -Type "UIAエラー" -Message "パスの入力または保存の実行に失敗しました" -Details $_.Exception.Message)
    } finally {
        if ($null -ne $wshell) { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wshell) } catch {} }
    }

    # 5. 保存完了待機： 通算タイムアウト（ただし書き込み確認の最低猶予3秒を確保）内でファイルロック解除を待機する。
    $remainSec = [Math]::Max(3.0, $TimeoutSec - $sw.Elapsed.TotalSeconds)
    $saveSw = [System.Diagnostics.Stopwatch]::StartNew()
    while ($saveSw.Elapsed.TotalSeconds -lt $remainSec) {
        $tempFile = $FilePath + ".crdownload"
        if ((Test-Path -LiteralPath $FilePath) -and -not (Test-Path -LiteralPath $tempFile)) {
            # 実行前から同名ファイルが存在していた場合は、更新日時が変化するまで完了とみなさない。
            if ($preExists -and $null -ne $preWriteTimeUtc) {
                $curWriteTimeUtc = $null
                try {
                    $curWriteTimeUtc = (Get-Item -LiteralPath $FilePath -ErrorAction Stop).LastWriteTimeUtc
                } catch {
                    [System.Windows.Forms.Application]::DoEvents()
                    Start-Sleep -Milliseconds 200
                    continue
                }
                if ($curWriteTimeUtc -eq $preWriteTimeUtc) {
                    [System.Windows.Forms.Application]::DoEvents()
                    Start-Sleep -Milliseconds 200
                    continue
                }
            }
            $stream = $null
            try {
                $stream = [System.IO.File]::Open($FilePath, 'Open', 'Read', 'None')
                $stream.Close()
                return $FilePath
            } catch {}
            finally {
                if ($null -ne $stream) { try { $stream.Dispose() } catch {} }
            }
        }
        [System.Windows.Forms.Application]::DoEvents()
        Start-Sleep -Milliseconds 200
    }
    throw (New-EngineException -Func $func -Type "Timeout" -Message "ファイル保存の完了確認ができませんでした" -Details $FilePath)
}

# --- アクティブウィンドウへの物理キー送信 (DoEvents対応) ---
# UIスレッドの応答性を維持しながら、アクティブウィンドウへ物理キー(SendKeys)を送信する。
function Invoke-DesktopSendKeys {
    param (
        [Parameter(Mandatory=$true)][string]$Keys,
        [int]$WaitMs = 300
    )

    $func = $MyInvocation.MyCommand.Name

    $wshell = $null
    try {
        # 長時間待機中もWebView2のUIスレッドが固まらないよう分割待機する。
        $elapsedMs = 0
        while ($elapsedMs -lt $WaitMs) {
            [System.Windows.Forms.Application]::DoEvents()
            $stepMs = [Math]::Min(50, $WaitMs - $elapsedMs)
            Start-Sleep -Milliseconds $stepMs
            $elapsedMs += $stepMs
        }
        
        $wshell = New-Object -ComObject WScript.Shell
        $wshell.SendKeys($Keys)
        
        for ($i = 0; $i -lt 6; $i++) {
            [System.Windows.Forms.Application]::DoEvents()
            Start-Sleep -Milliseconds 50
        }
        return "SendKeys Completed: $Keys"

    } catch {
        throw (New-EngineException -Func $func -Type "UIAエラー" -Message "キーボード送信に失敗しました" -Details $_.Exception.Message)
    } finally {
        if ($null -ne $wshell) { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wshell) } catch {} }
    }
}

# --- アクティブウィンドウの中央への物理クリック実行 ---
# 最前面ウィンドウの矩形領域から中心座標を算出し、Win32APIで物理マウスクリックを実行する。
function Invoke-DesktopCenterClick {
    param ([int]$WaitMs = 500)

    $func = $MyInvocation.MyCommand.Name

    try {
        # 画面のフォーカスが安定するまで少し待機する。
        Start-Sleep -Milliseconds $WaitMs
        
        # 最前面のウィンドウハンドルの取得：
        $hwnd = [Win32Api.Win32Utils]::GetForegroundWindow()
        if ($hwnd -eq [IntPtr]::Zero) {
            throw "最前面のウィンドウが取得できません"
        }
        
        # ウィンドウの矩形領域の取得： 取得したハンドルから、ウィンドウの物理的な画面上の位置とサイズ(RECT)を取得する。
        $rect = New-Object Win32Api.RECT
        $res = [Win32Api.Win32Utils]::GetWindowRect($hwnd, [ref]$rect)
        if (-not $res) {
            throw "ウィンドウ領域の取得に失敗しました"
        }
        
        # 画面中央の座標の計算： ウィンドウの左上座標に、幅と高さの半分を加算して中心座標を算出する。
        $centerX = [int]($rect.Left + (($rect.Right - $rect.Left) / 2))
        $centerY = [int]($rect.Top + (($rect.Bottom - $rect.Top) / 2))
        
        # マウスカーソルの中央への移動： 算出した中心座標へマウスポインタを瞬間移動させる。
        [Win32Api.Win32Utils]::SetCursorPos($centerX, $centerY) | Out-Null
        
        # 物理クリックの発火： LeftDown(0x0002)およびLeftUp(0x0004)を送信する。
        [Win32Api.Win32Utils]::mouse_event(0x0002, 0, 0, 0, 0)
        [Win32Api.Win32Utils]::mouse_event(0x0004, 0, 0, 0, 0)
        
        return "Clicked Center: X=$centerX, Y=$centerY"

    } catch {
        throw (New-EngineException -Func $func -Type "UIAエラー" -Message "画面中央の物理クリックに失敗しました" -Details $_.Exception.Message)
    }
}

# --- 指定座標への物理マウスクリック実行 ---
# 指定されたX/Y座標（OS絶対スクリーン座標）に対して物理マウスクリックを実行する。
<#
  注意: ここで指定する $X, $Y は、ブラウザの論理座標ではなく、DPR(画面拡大率)を加味した「OSの絶対スクリーン座標(物理ピクセル)」である必要がある。
#>
function Invoke-DesktopCoordinateClick {
    param (
        [Parameter(Mandatory=$true)][int]$X,
        [Parameter(Mandatory=$true)][int]$Y,
        [int]$WaitMs = 100
    )

    $func = $MyInvocation.MyCommand.Name

    try {
        # 物理クリック前にRPAブラウザウィンドウを最前面へ引き上げ、非アクティブによるクリック空振りを防ぐ。
        if ($null -ne $global:BrowserForm -and $global:BrowserForm.Handle -ne [IntPtr]::Zero) {
            try {
                if ([Win32Api.Win32Utils]::IsIconic($global:BrowserForm.Handle)) {
                    [Win32Api.Win32Utils]::ShowWindow($global:BrowserForm.Handle, 9) | Out-Null
                }
                [Win32Api.Win32Utils]::SetForegroundWindow($global:BrowserForm.Handle) | Out-Null
            } catch {}
        }

        # マウスカーソルの移動： 物理ピクセル座標へマウスカーソルを瞬間移動させる。
        [Win32Api.Win32Utils]::SetCursorPos($X, $Y) | Out-Null
        Start-Sleep -Milliseconds $WaitMs
        
        # 物理クリックの発火： LeftDown(0x0002)およびLeftUp(0x0004)を送信する。
        [Win32Api.Win32Utils]::mouse_event(0x0002, 0, 0, 0, 0)
        [Win32Api.Win32Utils]::mouse_event(0x0004, 0, 0, 0, 0)
        
        Write-DebugLog -Message "[$func] 物理クリック実行: X=$X, Y=$Y" -Level Info
        return $true

    } catch {
        throw (New-EngineException -Func $func -Type "UIAエラー" -Message "物理クリックに失敗しました" -Details $_.Exception.Message)
    }
}
