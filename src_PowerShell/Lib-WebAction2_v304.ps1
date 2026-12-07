# ------------------------------------------------------------------------------
<#
  [Web標準操作モジュール]： DOM操作・入力・DL・ダイアログ制御を定義する。
#>
# ------------------------------------------------------------------------------

# ============================================================================== 1. 内部座標変換

# --- BoundingBox(絶対論理座標)をOSの絶対スクリーン座標へ変換 ---
# ブラウザ内の論理座標を、Win32API等で操作可能なOS絶対スクリーン座標(物理ピクセル)に変換する。
function Convert-BoundingBoxToScreenPoint {
    param ([Parameter(Mandatory=$true)][object]$BoundingBox)

    # 1. スクロール量の取得および画面外要素の自動スクロール補正：
    $scrollX = 0; $scrollY = 0
    try {
        $targetCenterY = $BoundingBox.y + ($BoundingBox.height / 2)
        $targetCenterYStr = [System.Convert]::ToString($targetCenterY, [System.Globalization.CultureInfo]::InvariantCulture)
        $scrJs = @"
            const centerY = $targetCenterYStr;
            const vh = window.innerHeight || 800;
            const curY = window.scrollY || window.pageYOffset || 0;
            if (centerY < curY || centerY > (curY + vh)) {
                const nextY = Math.max(0, Math.round(centerY - (vh / 2)));
                window.scrollTo({ top: nextY, left: window.scrollX || 0, behavior: 'instant' });
            }
            return JSON.stringify({ x: window.scrollX || 0, y: window.scrollY || 0 });
"@

        $scrRes = Invoke-WebScript -Js $scrJs -Retries 1
        $scrObj = $scrRes | ConvertFrom-Json
        if ($scrObj) { $scrollX = $scrObj.x; $scrollY = $scrObj.y }
    } catch {}

    # 2. クライアント論理座標の算出： 絶対座標からスクロール量を引き、要素の中心を算出する。
    $clientLogicalX = ($BoundingBox.x - $scrollX) + ($BoundingBox.width / 2)
    $clientLogicalY = ($BoundingBox.y - $scrollY) + ($BoundingBox.height / 2)

    # 3. クライアント物理座標への変換： DPRを掛けて物理ピクセル座標へ変換する。
    $dprStr = Invoke-WebScript -Js "return window.devicePixelRatio || 1;"
    $parsedDpr = 1.0
    $dpr = if ([double]::TryParse([string]$dprStr, [System.Globalization.NumberStyles]::Any, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$parsedDpr)) { $parsedDpr } else { 1.0 }
    $clientX = [int][Math]::Round($clientLogicalX * $dpr)
    $clientY = [int][Math]::Round($clientLogicalY * $dpr)

    # 4. OSの絶対スクリーン座標への変換： PointToScreenを用いてブラウザ相対座標をOS絶対座標へ変換する。
    $clientPt = New-Object System.Drawing.Point($clientX, $clientY)
    $activeWv = Get-ActiveWebView
    if ($null -eq $activeWv) {
        throw (New-EngineException -Func "Convert-BoundingBoxToScreenPoint" -Type "初期化エラー" -Message "アクティブなWebView2インスタンスが取得できません")
    }
    return $activeWv.PointToScreen($clientPt)
}

# ============================================================================== 2. DOM操作・入力

# --- 指定要素のクリック実行（物理クリック・フォールバック対応版） ---
# 多段iframeを透過的に探索し、対象要素をクリックする。失敗時は物理クリックへフォールバックする。
function Invoke-WebClick {
    param (
        [Parameter(Mandatory=$true)][string]$Selector,
        [int]$TimeoutSec = $global:CONFIG.DefaultTimeoutSec,
        [string]$OuterHtml = "",
        [string]$BoundingBox = ""  # ピッカーからの座標データを受け取る。
    )

    $func = $MyInvocation.MyCommand.Name
    # Base64エンコードを利用してサニタイズする。
    $selB64 = ConvertTo-JsSafeBase64 -Text $Selector

    # 要素出現を待機する。（エラーを握り潰してフォールバックへ流すため Try-Catch を適用する）
    try { Wait-WebElement -Selector $Selector -TimeoutSec $TimeoutSec | Out-Null } catch {}

    # 多段iframeの再帰探索およびJSクリック：
    $js = @"
        const selector = decodeURIComponent(escape(atob('$selB64')));
        const found = utilFindInFrames(window, function(win) {
            try {
                const el = deepQuerySelector(selector, win.document);
                if (el) {
                    // 要素を画面の中央へスクロールし、クリックを実行する。
                    el.scrollIntoView({block: 'center', inline: 'center'});
                    el.click();
                    return true;
                }
            } catch(e) {}
            return null;
        });
        return found === true;
"@

    $res = Invoke-WebScript -Js $js

    # JSクリック失敗時の物理クリックフォールバック：
    if (-not $res -and -not [string]::IsNullOrWhiteSpace($BoundingBox)) {
        try {
            $bbox = $BoundingBox | ConvertFrom-Json
            if ($bbox.width -gt 0 -and $bbox.height -gt 0) {
                # 論理座標をOSの絶対スクリーン座標へ変換する。
                $screenPt = Convert-BoundingBoxToScreenPoint -BoundingBox $bbox
                $targetX = $screenPt.X
                $targetY = $screenPt.Y

                Write-DebugLog -Message "[$func] 情報: JSクリック失敗。BoundingBox座標(X:$targetX, Y:$targetY)へ物理クリックを試行します。" -Level Info
                
                # Lib-DesktopUIA の物理クリック関数を呼び出す。
                if (Get-Command -Name "Invoke-DesktopCoordinateClick" -ErrorAction SilentlyContinue) {
                    Invoke-DesktopCoordinateClick -X $targetX -Y $targetY | Out-Null
                    return "[FALLBACK_PHYSICAL] Click Completed: $Selector"
                }
            }
        } catch {
            Write-DebugLog -Message "[$func] エラー: 物理クリックの実行中に例外が発生しました ($($_.Exception.Message))" -Level Error
        }
    }

    if (-not $res) {
        throw (New-EngineException -Func $func -Type "未発見" -Message "クリック実行に失敗しました" -Details $Selector)
    }
    return "JS Click Completed: $Selector"
}

# --- iframe内要素のクリック実行 ---
# 指定したiframe内の要素をスクロールしてクリックする。
function Invoke-WebClickInFrame {
    param (
        [Parameter(Mandatory=$true)][string]$FrameSelector,
        [Parameter(Mandatory=$true)][string]$ElementSelector,
        [int]$TimeoutSec = $global:CONFIG.DefaultTimeoutSec
    )

    $func = $MyInvocation.MyCommand.Name
    # Base64エンコードを利用してサニタイズする。
    $frameB64 = ConvertTo-JsSafeBase64 -Text $FrameSelector
    $elementB64 = ConvertTo-JsSafeBase64 -Text $ElementSelector

    # 対象要素がiframe内に出現し可視状態になるまで待機する。
    Wait-WebElementInFrame -FrameSelector $FrameSelector -ElementSelector $ElementSelector -TimeoutSec $TimeoutSec | Out-Null

    $js = @"
        const frmSel = decodeURIComponent(escape(atob('$frameB64')));
        const elSel = decodeURIComponent(escape(atob('$elementB64')));

        const frm = utilFindInFrames(window, function(win) {
            try { return deepQuerySelector(frmSel, win.document); } catch(e) { return null; }
        });
        if (frm && frm.contentDocument) {
            const el = deepQuerySelector(elSel, frm.contentDocument);
            if (el) {
                // iframe内で要素を中央へスクロールし、クリックする。
                el.scrollIntoView({block: 'center', inline: 'center'});
                el.click();
                return true;
            }
        }
        return false;
"@

    $res = Invoke-WebScript -Js $js
    if (-not $res) { throw (New-EngineException -Func $func -Type "未発見" -Message "iframe内でのクリック実行に失敗しました" -Details $ElementSelector) }
}

# --- テキストボックスへの値入力（物理入力・フォールバック対応版） ---
# テキストボックスに値を入力し、input / change イベントを発火する。失敗時は物理キー送信へフォールバックする。
function Set-WebTextInput {
    param (
        [Parameter(Mandatory=$true)][string]$Selector,
        [Parameter(Mandatory=$true)][AllowEmptyString()][string]$Value,
        [int]$TimeoutSec = $global:CONFIG.DefaultTimeoutSec,
        [string]$OuterHtml = "",
        [string]$BoundingBox = ""  # ピッカーからの座標データを受け取る。
    )

    $func = $MyInvocation.MyCommand.Name
    # Base64エンコードを利用してサニタイズする。
    $selB64 = ConvertTo-JsSafeBase64 -Text $Selector
    $valB64 = ConvertTo-JsSafeBase64 -Text $Value

    try { Wait-WebElement -Selector $Selector -TimeoutSec $TimeoutSec | Out-Null } catch {}

    $js = @"
        const selector = decodeURIComponent(escape(atob('$selB64')));
        const val = decodeURIComponent(escape(atob('$valB64')));
        const found = utilFindInFrames(window, function(win) {
            try {
                const el = deepQuerySelector(selector, win.document);
                if (el) {
                    // 対象要素にフォーカスを当てる。
                    el.focus();
                    // DOMのプロパティとして値を直接書き込む。
                    el.value = val;
                    // ReactやVueなどのモダンフレームワークに変更を認識させるため、イベントを強制発火させる。
                    el.dispatchEvent(new win.Event('input', { bubbles: true }));
                    el.dispatchEvent(new win.Event('change', { bubbles: true }));
                    return true;
                }
            } catch(e) {}
            return null;
        });
        return found === true;
"@

    $res = Invoke-WebScript -Js $js

    # JS入力失敗時の物理フォーカス＆キーボードフォールバック：
    if (-not $res -and -not [string]::IsNullOrWhiteSpace($BoundingBox)) {
        try {
            $bbox = $BoundingBox | ConvertFrom-Json
            if ($bbox.width -gt 0 -and $bbox.height -gt 0) {
                # 論理座標をOSの絶対スクリーン座標へ変換する。
                $screenPt = Convert-BoundingBoxToScreenPoint -BoundingBox $bbox
                $targetX = $screenPt.X
                $targetY = $screenPt.Y
                
                Write-DebugLog -Message "[$func] 情報: JS入力失敗。座標(X:$targetX, Y:$targetY)を物理クリック後、キーボード送信を試行します。" -Level Info
                
                if ((Get-Command -Name "Invoke-DesktopCoordinateClick" -ErrorAction SilentlyContinue) -and
                    (Get-Command -Name "Invoke-DesktopSendKeys" -ErrorAction SilentlyContinue)) {
                    
                    # 1. 物理クリックでカーソルを合わせる。
                    Invoke-DesktopCoordinateClick -X $targetX -Y $targetY | Out-Null
                    
                    # 2. 全選択(Ctrl+A) -> 削除(Delete) -> 値を送信する。
                    Invoke-DesktopSendKeys -Keys "^a" -WaitMs 100 | Out-Null
                    Invoke-DesktopSendKeys -Keys "{DELETE}" -WaitMs 100 | Out-Null

                    # SendKeys特有の特殊文字をブレース {} でエスケープして送信する。
                    # ※ OSキーキューへ1文字ずつ非同期送信されるため、直後にGet-WebText等で読み取る場合は描画反映待機を挟む。
                    if (-not [string]::IsNullOrEmpty($Value)) {
                        $escapedValue = $Value -replace '([+^%~()\[\]{}])', '{$1}'
                        Invoke-DesktopSendKeys -Keys $escapedValue -WaitMs 100 | Out-Null
                    }
                    return "[FALLBACK_PHYSICAL] Input Completed: $Selector"
                }
            }
        } catch {
            Write-DebugLog -Message "[$func] エラー: 物理入力の実行中に例外が発生しました ($($_.Exception.Message))" -Level Error
        }
    }

    if (-not $res) {
        throw (New-EngineException -Func $func -Type "未発見" -Message "入力に失敗しました" -Details $Selector)
    }
    return "JS Input Completed: $Selector"
}

# --- ブラウザ内要素へのキーイベント送信 ---
# OSフォーカスに依存せず、指定要素へキーボードイベント(keydown/keypress/keyup)を発火する。
function Send-WebKey {
    param (
        [Parameter(Mandatory=$true)][string]$Key,
        [string]$Selector = "",
        [Alias("Ctrl")][string]$CtrlFlg = "false",
        [Alias("Shift")][string]$ShiftFlg = "false",
        [Alias("Alt")][string]$AltFlg = "false",
        [int]$TimeoutSec = $global:CONFIG.DefaultTimeoutSec
    )

    $func = $MyInvocation.MyCommand.Name

    # セレクタが指定されている場合は、対象要素が出現するまで待機する。
    if (-not [string]::IsNullOrEmpty($Selector)) {
        Wait-WebElement -Selector $Selector -TimeoutSec $TimeoutSec | Out-Null
    }

    # Base64エンコードを利用してサニタイズする。
    $selB64 = ConvertTo-JsSafeBase64 -Text $Selector
    $keyB64 = ConvertTo-JsSafeBase64 -Text $Key

    # 修飾キーの真偽値引数をJS評価用の小文字文字列へ変換する。
    $ctrlJs  = try { [System.Convert]::ToBoolean($CtrlFlg).ToString().ToLower() } catch { "false" }
    $shiftJs = try { [System.Convert]::ToBoolean($ShiftFlg).ToString().ToLower() } catch { "false" }
    $altJs   = try { [System.Convert]::ToBoolean($AltFlg).ToString().ToLower() } catch { "false" }

    $js = @"
        const selector = decodeURIComponent(escape(atob('$selB64')));
        const rawKey   = decodeURIComponent(escape(atob('$keyB64')));

        // 主要キーの key / code / keyCode マッピング辞書（業務システムのkeyCode判定に対応する）。
        const keyMap = {
            'enter':      { key: 'Enter',      code: 'Enter',      keyCode: 13 },
            'tab':        { key: 'Tab',        code: 'Tab',        keyCode: 9  },
            'escape':     { key: 'Escape',     code: 'Escape',     keyCode: 27 },
            'esc':        { key: 'Escape',     code: 'Escape',     keyCode: 27 },
            'backspace':  { key: 'Backspace',  code: 'Backspace',  keyCode: 8  },
            'delete':     { key: 'Delete',     code: 'Delete',     keyCode: 46 },
            'space':      { key: ' ',          code: 'Space',      keyCode: 32 },
            'arrowup':    { key: 'ArrowUp',    code: 'ArrowUp',    keyCode: 38 },
            'arrowdown':  { key: 'ArrowDown',  code: 'ArrowDown',  keyCode: 40 },
            'arrowleft':  { key: 'ArrowLeft',  code: 'ArrowLeft',  keyCode: 37 },
            'arrowright': { key: 'ArrowRight', code: 'ArrowRight', keyCode: 39 }
        };
        // ファンクションキー(F1〜F12)の定義を辞書へ追加する。
        for (let f = 1; f <= 12; f++) {
            keyMap['f' + f] = { key: 'F' + f, code: 'F' + f, keyCode: 111 + f };
        }

        const kLower = rawKey.toLowerCase();
        const kInfo  = keyMap[kLower] || {
            key:     rawKey,
            code:    'Key' + rawKey.toUpperCase(),
            keyCode: rawKey.toUpperCase().charCodeAt(0) || 0
        };

        const dispatchKeys = function(targetEl, targetWin) {
            targetEl.focus();
            const evtInit = {
                key:        kInfo.key,
                code:       kInfo.code,
                keyCode:    kInfo.keyCode,
                which:      kInfo.keyCode,
                ctrlKey:    $ctrlJs,
                shiftKey:   $shiftJs,
                altKey:     $altJs,
                bubbles:    true,
                cancelable: true
            };
            targetEl.dispatchEvent(new targetWin.KeyboardEvent('keydown',  evtInit));
            targetEl.dispatchEvent(new targetWin.KeyboardEvent('keypress', evtInit));
            targetEl.dispatchEvent(new targetWin.KeyboardEvent('keyup',    evtInit));
            // Tabキー指定時はフォーカスアウト(blur)も明示発火させて入力確定を促す。
            if (kInfo.key === 'Tab') {
                targetEl.blur();
            }
        };

        const found = utilFindInFrames(window, function(win) {
            try {
                // セレクタ指定時は対象要素を探索し、未指定時は現在のフォーカス要素を対象とする。
                let el = null;
                if (selector) {
                    el = deepQuerySelector(selector, win.document);
                } else {
                    const act = win.document.activeElement;
                    if (act && act !== win.document.body && act.tagName !== 'IFRAME' && act.tagName !== 'FRAME') el = act;
                }
                if (!el) return null;
                dispatchKeys(el, win);
                return true;
            } catch(e) {}
            return null;
        });
        if (!found && !selector) {
            const fallbackEl = document.activeElement || document.body;
            if (fallbackEl) {
                dispatchKeys(fallbackEl, window);
                return true;
            }
        }
        return found === true;
"@

    $res = Invoke-WebScript -Js $js
    if (-not $res) {
        throw (New-EngineException -Func $func -Type "未発見" -Message "キー送信対象の要素が見つかりません" -Details "Selector='$Selector', Key='$Key'")
    }
    return "Key Sent: $Key"
}

# --- ドロップダウンリストの指定値選択 ---
# ドロップダウン（select）の指定値を選択し、change イベントを発火する。
function Select-WebDropdown {
    param (
        [Parameter(Mandatory=$true)][string]$Selector,
        [Parameter(Mandatory=$true)][AllowEmptyString()][string]$Value,
        [int]$TimeoutSec = $global:CONFIG.DefaultTimeoutSec
    )

    $func = $MyInvocation.MyCommand.Name
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    # Base64エンコードを利用してサニタイズする。
    $selB64 = ConvertTo-JsSafeBase64 -Text $Selector
    $valB64 = ConvertTo-JsSafeBase64 -Text $Value

    # 要素出現を待機する。
    Wait-WebElement -Selector $Selector -TimeoutSec $TimeoutSec | Out-Null

    # option存在確認・value設定およびchangeイベントの発火： Ajax連動プルダウンの遅延生成に対応しつつ未選択のサイレント失敗を防ぐ。
    $js = @"
        const selector = decodeURIComponent(escape(atob('$selB64')));
        const val = decodeURIComponent(escape(atob('$valB64')));
        const found = utilFindInFrames(window, function(win) {
            try {
                const el = deepQuerySelector(selector, win.document);
                if (el) {
                    // 指定値が <option> に実在するか確認し、未生成時は待機ループへ戻す。
                    if (el.options && !Array.from(el.options).some(o => o.value === val)) {
                        return 'OPTION_NOT_FOUND';
                    }
                    // Select要素に指定された値をセットする。
                    el.value = val;
                    // 選択変更をブラウザ(フレームワーク)に認識させるためchangeイベントを発火させる。
                    el.dispatchEvent(new win.Event('change', { bubbles: true }));
                    return 'SELECTED';
                }
            } catch(e) {}
            return null;
        });
        return found || 'NOT_FOUND';
"@

    $state = @{ LastStatus = "NOT_FOUND" }
    $remainSec = [Math]::Max(1, [int][Math]::Ceiling($TimeoutSec - $sw.Elapsed.TotalSeconds))

    try {
        Wait-Condition -TimeoutSec $remainSec -TimeoutMessage "ドロップダウンリストの選択がタイムアウトしました" -CallerFunc $func -ConditionBlock {
            $res = try { Invoke-WebScript -Js $js -Retries 1 } catch { "NOT_FOUND" }
            $state.LastStatus = [string]$res
            return ($res -eq "SELECTED")
        } | Out-Null
    } catch {
        if ($_.Exception.Message -match "^\[$func\] \[Timeout\]:") {
            if ($state.LastStatus -eq "OPTION_NOT_FOUND") {
                throw (New-EngineException -Func $func -Type "Timeout" -Message "ドロップダウンリストに指定された選択肢(Value)が出現しませんでした" -Details "$Selector / Value='$Value'")
            }
            throw (New-EngineException -Func $func -Type "未発見" -Message "ドロップダウンリストの選択に失敗しました" -Details $Selector)
        }
        throw $_
    }
}

# --- チェックボックスの状態設定 ---
# チェックボックスの状態（True/False）を判定し、差異があれば切り替える。
function Set-WebCheckbox {
    param (
        [Parameter(Mandatory=$true)][string]$Selector,
        [Alias("State")][string]$StateFlg = "true",
        [int]$TimeoutSec = $global:CONFIG.DefaultTimeoutSec
    )

    $func = $MyInvocation.MyCommand.Name
    # Base64エンコードを利用してサニタイズする。
    $selB64 = ConvertTo-JsSafeBase64 -Text $Selector
    $stateBool = try { [System.Convert]::ToBoolean($StateFlg) } catch { $true }
    $stateStr = $stateBool.ToString().ToLower()

    # 要素出現を待機する。
    Wait-WebElement -Selector $Selector -TimeoutSec $TimeoutSec | Out-Null

    # 状態差分が存在する場合のみのclickおよびchangeイベント発火：
    $js = @"
        const selector = decodeURIComponent(escape(atob('$selB64')));
        const targetState = $stateStr; // true または false (JSのBooleanとして直接評価される)
        const found = utilFindInFrames(window, function(win) {
            try {
                const el = deepQuerySelector(selector, win.document);
                if (el) {
                    // 現在のチェック状態が、目標とする状態(targetState)と異なる場合のみ処理を行う。
                    if (el.checked !== targetState) {
                        // 状態を反転させるためクリックを実行する。
                        el.click();
                        // click()で状態が変わらなかった場合のみプロパティ直接更新とchange発火で補完する（二重発火防止）。
                        if (el.checked !== targetState) {
                            el.checked = targetState;
                            el.dispatchEvent(new win.Event('change', { bubbles: true }));
                        }
                    }
                    return true;
                }
            } catch(e) {}
            return null;
        });
        return found === true;
"@

    $res = Invoke-WebScript -Js $js
    if (-not $res) {
        throw (New-EngineException -Func $func -Type "未発見" -Message "チェックボックスの状態変更に失敗しました" -Details $Selector)
    }
}

# ============================================================================== 3. DL・ダイアログ制御

# --- 指定ディレクトリ・指定ファイル名へのサイレントダウンロードを有効化 ---
# DLダイアログを抑制し、指定フォルダ・ファイル名での裏側ダウンロードを有効化する。
function Enable-SilentDownload {
    param (
        [Parameter(Mandatory=$true)][string]$DownloadDirectory,
        [string]$FileName = ""
    )

    $func = $MyInvocation.MyCommand.Name

    try {
        if (-not (Test-Path -LiteralPath $DownloadDirectory)) {
            # 指定された保存先ディレクトリが存在しない場合は作成する。
            [System.IO.Directory]::CreateDirectory($DownloadDirectory) | Out-Null
        }

        # 保存先とファイル名をグローバル変数にセットする。（毎回の書き換えに対応）
        $global:TargetDownloadDirectory = $DownloadDirectory
        $global:TargetDownloadFileName = $FileName
        
        $webview = Get-ActiveWebView
        if ($null -eq $webview -or $null -eq $webview.CoreWebView2) {
            throw "WebView2インスタンスが取得できません"
        }

        if ($null -eq $global:SilentDownloadRegisteredTabs) { $global:SilentDownloadRegisteredTabs = @{} }
        $tabKey = if ($global:ActiveTabId) { $global:ActiveTabId } else { "DEFAULT" }

        if ($global:SilentDownloadRegisteredTabs.ContainsKey($tabKey)) {
            Write-DebugLog -Message "[$func] ダウンロード先を更新: Dir=$DownloadDirectory, File=$FileName" -Level Info
            return
        }

        # イベントハンドラをグローバル変数へ保持し、新規仮想タブ生成時にも再利用可能にする。
        # (ボタンを押すと別ウィンドウ（仮想タブ）が開いて即座に自動DLが始まる業務システムに対応させる)
        if ($null -eq $global:SilentDownloadHandler) {
            $global:SilentDownloadHandler = [System.EventHandler[Microsoft.Web.WebView2.Core.CoreWebView2DownloadStartingEventArgs]] {
                param($sender, $e)

                # バックグラウンドスレッドを守る。
                try {
                    # OS標準の保存ダイアログ(プロンプト)表示をブロックする。
                    $e.Handled = $true

                    # VBAからファイル名が指定されていればそれを使用し、無ければ元ファイル名を使用する。
                    if ([string]::IsNullOrEmpty($global:TargetDownloadFileName)) {
                        # オリジナルのファイル名を抽出する。
                        $nameToSave = [System.IO.Path]::GetFileName($e.ResultFilePath)
                    } else {
                        $nameToSave = $global:TargetDownloadFileName
                    }

                    # 最終的な保存先フルパスを設定する。
                    $e.ResultFilePath = Join-Path $global:TargetDownloadDirectory $nameToSave
                } catch {
                    Write-DebugLog -Message "[Download] 致命的エラー: サイレント保存中に例外発生 ($($_.Exception.Message))" -Level Error
                }
            }
        }

        # 作成した安全なハンドラをセットする。
        $webview.CoreWebView2.add_DownloadStarting($global:SilentDownloadHandler)
        $global:SilentDownloadRegisteredTabs[$tabKey] = $true
        $global:SilentDownloadRegistered = $true

        Write-DebugLog -Message "[$func] サイレントダウンロードを有効化しました。" -Level Info
    } catch {
        throw (New-EngineException -Func $func -Type "初期化エラー" -Message "ダウンロード動作の設定に失敗しました" -Details $_.Exception.Message)
    }
}

# --- ダウンロード（ファイル書き込み）の完了を待機 ---
# .crdownload の消失および排他ロック解除を確認し、DL完了を待機する。
function Wait-FileDownload {
    param (
        [Parameter(Mandatory=$true)][string]$FilePath,
        [int]$TimeoutSec = $global:CONFIG.DefaultTimeoutSec
    )
    
    $func = $MyInvocation.MyCommand.Name

    $sw = [System.Diagnostics.Stopwatch]::StartNew()

    while ($sw.Elapsed.TotalSeconds -lt $TimeoutSec) {
        # WebView2のイベント（ダウンロード開始等）をブロックさせないための息継ぎ処理を行う。
        [System.Windows.Forms.Application]::DoEvents()

        # 1. ファイルが作成されているか確認：
        if (Test-Path -LiteralPath $FilePath) {
            $stream = $null
            try {
                # 2. 一時ファイルの有無確認： Chrome/Edge特有の .crdownload ファイルが存在しないか確認する。
                $tempFile = $FilePath + ".crdownload"
                if (-not (Test-Path -LiteralPath $tempFile)) {
                    # 3. 排他制御の解除確認： ファイルを排他モードで開けるか（書き込みロックが解除されたか）テストする。
                    $stream = [System.IO.File]::Open($FilePath, 'Open', 'Read', 'None')
                    $stream.Close()
                    
                    return $FilePath
                }
            } catch {
                # ロック中のため待機を継続する。
            } finally {
                if ($null -ne $stream) { try { $stream.Dispose() } catch {} }
            }
        }
        Start-Sleep -Milliseconds 200
    }
    throw (New-EngineException -Func $func -Type "Timeout" -Message "ファイルの保存完了確認がタイムアウトしました" -Details $FilePath)
}

# --- 埋め込みPDF(embed)の絶対URLを安全に取得 ---
function Get-WebEmbedPdfUrl {
    $func = $MyInvocation.MyCommand.Name

    $js = @"
        const url = utilFindInFrames(window, function(win) {
            try {
                // embed要素またはPDF用iframe要素を探索する。（Chromium 標準の大小文字無視フラグ i を付与）
                // ※ <querySelector> utilFindInFrames のスコープ内で実行されるため、標準の querySelector でも多段iframe内の embed 要素を正常に捕捉可能。
                const el = win.document.querySelector('embed[type="application/pdf" i], embed[src*=".pdf" i], iframe[src*=".pdf" i]');
                if (!el) {
                    // ブラウザ仕様変更(OOPIF/Shadow化)でembedタグが見えない場合、MIMEタイプまたはURL末尾が.pdfなら現在URLを採用する。
                    if (win.document.contentType === 'application/pdf' || /\.pdf(\?|#|$)/i.test(win.location.href)) {
                        return win.location.href;
                    }
                    return null;
                }
                
                // 要素のsrc属性から元ファイルのURLを取得する。
                const rawSrc = el.getAttribute('src') || el.src;
                
                // Chromiumベースのブラウザで直リンクのPDFを開くと src="about:blank" になる仕様へ対応する。
                if (!rawSrc || rawSrc === 'about:blank') {
                    // 直接PDFを開いている場合は、現在のURLそのものを対象とする。
                    return win.location.href;
                }
                
                try {
                    // 絶対URLに変換して返す。
                    return new URL(rawSrc, win.location.href).href;
                } catch(e) {
                    return rawSrc;
                }
            } catch(e) {
                return null;
            }
        });
        return url || '';
"@

    $res = Invoke-WebScript -Js $js

    if ([string]::IsNullOrWhiteSpace($res)) {
        throw (New-EngineException -Func $func -Type "未発見" -Message "PDFのembed要素、またはURL(src)が見つかりません")
    }
    return $res
}

# --- Fetch API を利用した裏側でのサイレントダウンロード発火 (file:// 互換版) ---
function Invoke-WebFetchDownload {
    param ([string]$TargetUrl = "")

    $func = $MyInvocation.MyCommand.Name

    # 1. 対象URLの特定： TargetUrl が指定されていない場合は現在のページURLを使用する。
    $fetchUrl = $TargetUrl
    if ([string]::IsNullOrWhiteSpace($fetchUrl)) {
        $curUrl = Get-WebUrl
        if (-not [string]::IsNullOrWhiteSpace($curUrl)) { $fetchUrl = $curUrl }
    }

    # 2. file:// プロトコル対応： 画面遷移を防ぐため Data URI (data:application/pdf;base64,...) へ変換する。
    if ($fetchUrl.StartsWith("file://", [System.StringComparison]::OrdinalIgnoreCase)) {
        # .NET標準のUri.LocalPathでローカルパス(file:///C:/...)およびUNCパス(file://server/share/...)の双方を解決する。
        $localPath = ""
        try {
            $localPath = ([System.Uri]($fetchUrl -replace '[?#].*$', '')).LocalPath
        } catch {
            $rawFilePart = ($fetchUrl -replace '[?#].*$', '') -replace '^file:///', ''
            $localPath = ([System.Uri]::UnescapeDataString($rawFilePart)) -replace '/', '\'
        }
        
        if (Test-Path -LiteralPath $localPath) {
            # ファイルをバイナリとして読み込み、Base64エンコードしてData URI形式のURLを再構築する。
            $bytes = [System.IO.File]::ReadAllBytes($localPath)
            $base64 = [System.Convert]::ToBase64String($bytes)
            $mime = if ($localPath -match '\.pdf$') { "application/pdf" } else { "application/octet-stream" }
            $fetchUrl = "data:$mime;base64,$base64"
        } else {
            throw (New-EngineException -Func $func -Type "ファイルエラー" -Message "Fetch対象のローカルファイルが見つかりません" -Details $localPath)
        }
    }

    # Base64エンコードを利用してサニタイズする。
    $targetUrlB64 = ConvertTo-JsSafeBase64 -Text $fetchUrl

    # 3. Fetch API コアロジックの実行：
    <#
      Fetch APIを利用して対象URLのデータをバックグラウンドで取得し、
      メモリ上に生成したBlobから仮想的なアンカータグをクリックさせてダウンロードを強制発火させる。
    #>
    $js = @"
        try {
            let target = decodeURIComponent(escape(atob('$targetUrlB64')));
            if (!target) target = window.location.href;

            fetch(target)
                // HTTP異常応答(401/404/500等)のHTMLを誤保存しないようステータスを検証してからBlobへ変換する。
                .then(r => {
                    if (!r.ok) throw new Error('HTTP ' + r.status);
                    return r.blob();
                })
                .then(b => {
                    // Blobから一時的なオブジェクトURLを生成する。
                    const url = window.URL.createObjectURL(b);
                    // 見えないアンカータグ(a)を動的に生成し、ダウンロード属性を付与する。
                    const a = document.createElement('a');
                    a.href = url;
                    // 実際のファイル名はエンジン側で上書きする。
                    a.download = 'auto_download_temp';
                    // DOMへ追加し、強制的にクリックイベントを発火させてダウンロードを開始する。
                    document.body.appendChild(a);
                    a.click();
                    
                    // メモリ解放とDOMのお掃除を実行する。
                    setTimeout(function() {
                        // 一時URLを破棄し、アンカータグをDOMツリーから削除する。
                        window.URL.revokeObjectURL(url);
                        if (a.parentNode) a.parentNode.removeChild(a);
                    }, 1000);
                })
                .catch(e => {
                    console.error('[Invoke-WebFetchDownload]', e);
                });
            return true;
        } catch(e) {
            return false;
        }
"@

    $res = Invoke-WebScript -Js $js
    
    if (-not $res) {
        throw (New-EngineException -Func $func -Type "JSエラー" -Message "Fetch APIを利用したダウンロードトリガーの発火に失敗しました" -Details $TargetUrl)
    }
    return "Fetch Download Triggered"
}

# --- ブラウザ標準ダイアログ(alert/confirm/prompt)の自動応答設定 ---
# JS標準ダイアログの表示を抑制し、指定した応答(Accept/Dismiss)および入力値を自動で返す。
<#
  運用上の注意： JSフック(_rpaDialogConfig)はページ遷移で初期化されるため、対象画面への遷移後（またはダイアログ発火直前）に本関数を実行する。
#>
function Enable-WebDialogHandler {
    param (
        [ValidateSet("Accept", "Dismiss")][string]$Action = "Accept",
        [string]$PromptInput = ""
    )

    $func = $MyInvocation.MyCommand.Name

    try {
        # 応答モードと入力文字列をグローバル変数へ保持する。
        $global:DialogAutoAction  = $Action
        $global:DialogPromptInput = $PromptInput
        $global:LastDialogMessage = ""
        $global:LastDialogKind    = ""

        $webview = Get-ActiveWebView
        if ($null -eq $webview -or $null -eq $webview.CoreWebView2) {
            throw "WebView2インスタンスが取得できません"
        }

        # 次回ナビゲーション以降に備え、WebView2ネイティブの標準ダイアログ表示を無効化する。
        $webview.CoreWebView2.Settings.AreDefaultScriptDialogsEnabled = $false

        if ($null -eq $global:WebDialogRegisteredTabs) { $global:WebDialogRegisteredTabs = @{} }
        $tabKey = if ($global:ActiveTabId) { $global:ActiveTabId } else { "DEFAULT" }

        if (-not $global:WebDialogRegisteredTabs.ContainsKey($tabKey)) {
            # ネイティブ側のダイアログ捕捉ハンドラを生成して登録する。
            if ($null -eq $global:WebDialogHandler) {
                $global:WebDialogHandler = [System.EventHandler[Microsoft.Web.WebView2.Core.CoreWebView2ScriptDialogOpeningEventArgs]] {
                    param($sender, $e)
                    try {
                        $global:LastDialogKind    = $e.Kind.ToString()
                        $global:LastDialogMessage = $e.Message

                        if ($e.Kind -eq [Microsoft.Web.WebView2.Core.CoreWebView2ScriptDialogKind]::Prompt) {
                            if (-not [string]::IsNullOrEmpty($global:DialogPromptInput)) {
                                $e.ResultText = $global:DialogPromptInput
                            } elseif ($null -ne $e.DefaultText) {
                                $e.ResultText = $e.DefaultText
                            }
                        }
                        if ($global:DialogAutoAction -eq "Accept") {
                            $e.Accept()
                        }
                        Write-DebugLog -Message "[Dialog] 自動応答($($global:DialogAutoAction)): Kind=$($global:LastDialogKind), Msg='$($global:LastDialogMessage)'" -Level Info
                    } catch {
                        Write-DebugLog -Message "[Dialog] エラー: ダイアログ自動応答中に例外発生 ($($_.Exception.Message))" -Level Error
                    }
                }
            }
            $webview.CoreWebView2.add_ScriptDialogOpening($global:WebDialogHandler)
            $global:WebDialogRegisteredTabs[$tabKey] = $true
            $global:WebDialogRegistered = $true
            Write-DebugLog -Message "[$func] ダイアログ自動応答を有効化しました (Action=$Action, PromptInput='$PromptInput')" -Level Info
        } else {
            Write-DebugLog -Message "[$func] ダイアログ応答設定を更新: Action=$Action, PromptInput='$PromptInput'" -Level Info
        }

        # 既に開いているページの標準ダイアログに対しても即座に設定を反映させるため、JSフック側の設定オブジェクトを同期する。
        $actB64    = ConvertTo-JsSafeBase64 -Text $Action
        $promptB64 = ConvertTo-JsSafeBase64 -Text $PromptInput
        $jsSync = @"
            const act = decodeURIComponent(escape(atob('$actB64')));
            const prm = decodeURIComponent(escape(atob('$promptB64')));
            utilFindInFrames(window, function(win) {
                try {
                    win._rpaDialogConfig = { enabled: true, action: act, promptInput: prm };
                    win._rpaDialogLast   = { kind: '', message: '' };
                } catch(e) {}
                return null;
            });
            return true;
"@
        try { Invoke-WebScript -Js $jsSync -Retries 1 | Out-Null } catch {}

        return "DialogHandler Configured: $Action"
    } catch {
        throw (New-EngineException -Func $func -Type "初期化エラー" -Message "ダイアログ自動応答の設定に失敗しました" -Details $_.Exception.Message)
    }
}

# --- 直前に捕捉した標準ダイアログのメッセージ取得 ---
# 自動応答したダイアログのテキストを取得し、保持変数をクリアする。
function Get-WebDialogText {
    # JSフック側で捕捉されたメッセージを最優先で取得し、取得後にクリアする。
    $jsGet = @"
        let msg = '';
        utilFindInFrames(window, function(win) {
            try {
                if (win._rpaDialogLast && win._rpaDialogLast.message) {
                    if (!msg) { msg = win._rpaDialogLast.message; }
                    win._rpaDialogLast.message = '';
                    win._rpaDialogLast.kind = '';
                }
            } catch(e) {}
            return null;
        });
        return msg;
"@
    $jsMsg = ""
    try { $jsMsg = Invoke-WebScript -Js $jsGet -Retries 1 } catch {}

    if (-not [string]::IsNullOrEmpty($jsMsg)) {
        $global:LastDialogMessage = ""
        return $jsMsg
    }

    # ネイティブイベント側で捕捉されたメッセージが存在する場合はそちらを返却する。
    $nativeMsg = if ($null -ne $global:LastDialogMessage) { $global:LastDialogMessage } else { "" }
    $global:LastDialogMessage = ""
    return $nativeMsg
}
