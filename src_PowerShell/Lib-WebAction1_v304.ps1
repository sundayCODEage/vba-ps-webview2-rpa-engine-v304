# ------------------------------------------------------------------------------
<#
  [Web標準操作モジュール]： 画面遷移・待機・情報取得を定義する。
#>
# ------------------------------------------------------------------------------

# ============================================================================== 1. 画面遷移・待機

# --- 指定URLへのナビゲーション実行 ---
# アクティブなWebView2インスタンスに対して、指定URLへのページ遷移を実行する。
function Invoke-WebNavigation {
    param ([Parameter(Mandatory=$true)][string]$Url)

    $func = $MyInvocation.MyCommand.Name

    try {
        # アクティブWebViewに対してNavigateを実行する。
        $activeWv = Get-ActiveWebView
        if ($null -eq $activeWv -or $null -eq $activeWv.CoreWebView2) {
            throw (New-EngineException -Func $func -Type "初期化エラー" -Message "WebView2が初期化されていないか、アクティブタブが存在しません")
        }
        $activeWv.CoreWebView2.Navigate($Url)
        return "Navigating to $Url"
    } catch {
        if ($_.Exception.Message -match "^\[.*?\] \[.*?\]:") { throw $_ }
        throw (New-EngineException -Func $func -Type "ネイティブエラー" -Message "指定されたURLへのナビゲーションに失敗しました" -Details $_.Exception.Message)
    }
}

# --- ページ読み込み完了（iframe含む完全ロード）の待機 ---
# DOMの readyState=complete を全iframe含めて再帰的に待機する。
function Wait-WebPageLoad {
    param ([int]$TimeoutSec = $global:CONFIG.DefaultTimeoutSec)

    $func = $MyInvocation.MyCommand.Name

    # readyState=completeおよび全iframeのDOM完成の再帰チェック：
    $condition = {
        try {
            $js = @"
                function isLoaded(win) {
                    try {
                        // ドキュメントの状態が完了(complete)でなければfalseを返す。
                        if (win.document.readyState !== 'complete') return false;

                        // iframeのDOMがまだ構築中のケースに対応する。
                        const frames = win.frames;
                        for (let i = 0; i < frames.length; i++) {
                            try {
                                // 子フレームに対しても再帰的に状態をチェックする。
                                if (!isLoaded(frames[i])) return false;
                            } catch(e) {
                                // アクセス不可(CORS)は無視する。
                            }
                        }
                        return true;
                    } catch(e) {
                        return false;
                    }
                }
                return isLoaded(window);
"@

            # CDPモード時におけるネイティブ実行を強制する。
            $res = Invoke-WebView2NativeScript -Js $js -Retries 1 -TimeoutSec $TimeoutSec

            if ($res -eq $true) {
                # DOM安定化のため追加待機を実行する。
                Start-Sleep -Milliseconds 300
                return $true
            }
        } catch {}
        return $false
    }
    $errMsg = "タイムアウト: ページまたは iframe のロード未完了"
    Wait-Condition -ConditionBlock $condition -TimeoutSec $TimeoutSec -TimeoutMessage $errMsg -CallerFunc $func | Out-Null

    return $true
}

# --- 画面全体の読み込みステータス（complete）待機 ---
# 画面全体の読み込みステータス完了を高速に待機する。
function Wait-WebDocumentReady {
    param ([int]$TimeoutSec = $global:CONFIG.DefaultTimeoutSec)

    $func = $MyInvocation.MyCommand.Name

    # 親ドキュメント自身の readyState === 'complete' のみを直接評価する（子iframeの先行completeによる早抜けおよび注入関数依存を回避）。
    $js = "return (document.readyState === 'complete');"

    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $isReady = $false

    while ($sw.Elapsed.TotalSeconds -lt $TimeoutSec) {
        try {
            # ページ遷移過渡期の瞬間的なコンテキスト破棄エラーを吸収しつつBooleanを受け取る。
            $state = Invoke-WebScript -Js $js -Retries 1
            if ($state -eq $true) {
                $isReady = $true
                break
            }
        } catch {}
        # UIをフリーズさせないためにイベントを処理する。
        [System.Windows.Forms.Application]::DoEvents()
        Start-Sleep -Milliseconds 300
    }

    if (-not $isReady) {
        throw (New-EngineException -Func $func -Type "Timeout" -Message "Document ReadyState が制限時間内に complete になりませんでした" -Details "Timeout: ${TimeoutSec}s")
    }
}

# --- URLの部分一致待機 ---
# URLに指定文字列が含まれるまで待機する。
function Wait-WebUrlContains {
    param (
        [Parameter(Mandatory=$true)][string]$Substring,
        [int]$TimeoutSec = $global:CONFIG.DefaultTimeoutSec
    )

    $func = $MyInvocation.MyCommand.Name

    # URLへの指定文字列包含待機： 現在のURLに指定文字列が含まれるか部分一致検索する。
    $condition = {
        $webview = Get-ActiveWebView
        if ($webview -and $webview.Source) {
            # 現在のURL文字列を取得し、大文字小文字を区別せず部分一致するか判定する（? や [] のワイルドカード誤解釈を防止）。
            $url = $webview.Source.ToString()
            if ($url.IndexOf($Substring, [System.StringComparison]::OrdinalIgnoreCase) -ge 0) { return $true }
        }
        return $false
    }
    $errMsg = "タイムアウト: URL不一致 ($Substring)"
    Wait-Condition -ConditionBlock $condition -TimeoutSec $TimeoutSec -PollIntervalMs 300 -TimeoutMessage $errMsg -CallerFunc $func | Out-Null

    return "URL matched: $(Get-WebUrl)"
}

# --- ページタイトルの部分一致待機 ---
# タイトルに指定文字列が含まれるまで待機する。
function Wait-WebTitleContains {
    param (
        [Parameter(Mandatory=$true)][string]$Substring,
        [int]$TimeoutSec = $global:CONFIG.DefaultTimeoutSec
    )

    $func = $MyInvocation.MyCommand.Name

    # タイトルへの指定文字列包含待機：
    $condition = {
        try {
            $webview = Get-ActiveWebView
            if ($null -ne $webview -and $null -ne $webview.CoreWebView2) {
                # WebView2コントロールのプロパティから直接タイトルを取得し、大文字小文字を区別せずに一致判定する。
                $title = $webview.CoreWebView2.DocumentTitle
                if ($title -and $title.Trim().IndexOf($Substring, [System.StringComparison]::OrdinalIgnoreCase) -ge 0) {
                    return $true
                }
            }
        } catch {}
        return $false
    }
    $errMsg = "タイムアウト: タイトル不一致 ($Substring)"
    Wait-Condition -ConditionBlock $condition -TimeoutSec $TimeoutSec -PollIntervalMs 300 -TimeoutMessage $errMsg -CallerFunc $func | Out-Null

    return "Title matched: $(Get-WebTitle)"
}

# --- 指定要素の出現および可視化待機 ---
# 指定要素がDOM上に出現し、かつ画面上に可視化されるまで待機する。
function Wait-WebElement {
    param (
        [Parameter(Mandatory=$true)][string]$Selector,
        [int]$TimeoutSec = $global:CONFIG.DefaultTimeoutSec
    )

    $func = $MyInvocation.MyCommand.Name
    # Base64エンコードを利用してサニタイズする。
    $selB64 = ConvertTo-JsSafeBase64 -Text $Selector

    # DOM出現および可視判定： display/visibility/opacity/rectを利用して要素の状態を判定する。
    $condition = {
        try {
            $js = @"
                const selector = decodeURIComponent(escape(atob('$selB64')));
                const found = utilFindInFrames(window, function(win) {
                    try {
                        // 共通関数を利用し、Shadow DOM内を含めて要素を探索する。
                        const el = deepQuerySelector(selector, win.document);
                        if (el) {
                            // 要素が存在する場合、スタイルとサイズを取得して可視状態を判定する。
                            const style = win.getComputedStyle(el);
                            const rect = el.getBoundingClientRect();
                            // 要素が存在し、かつ可視状態なら true を返す。
                            return (style.display !== 'none'
                                    && style.visibility !== 'hidden'
                                    && style.opacity !== '0'
                                    && rect.width > 0 && rect.height > 0);
                        }
                    } catch(e) {}
                    return null;
                });
                return found === true;
"@

            $res = Invoke-WebScript -Js $js
            if ($res) { return $true }
            
        } catch {}
        return $false
    }
    $errMsg = "タイムアウト: 要素の未出現または非表示 ($Selector)"
    Wait-Condition -ConditionBlock $condition -TimeoutSec $TimeoutSec -TimeoutMessage $errMsg -CallerFunc $func | Out-Null

    return $true
}

# --- iframe内要素の出現および可視化待機 ---
# 指定したiframe内の要素が出現・可視化されるまで待機する。
function Wait-WebElementInFrame {
    param (
        [Parameter(Mandatory=$true)][string]$FrameSelector,
        [Parameter(Mandatory=$true)][string]$ElementSelector,
        [int]$TimeoutSec = $global:CONFIG.DefaultTimeoutSec
    )

    $func = $MyInvocation.MyCommand.Name
    # Base64エンコードを利用してサニタイズする。
    $frameB64 = ConvertTo-JsSafeBase64 -Text $FrameSelector
    $elementB64 = ConvertTo-JsSafeBase64 -Text $ElementSelector

    # iframe.contentDocumentを用いた直接探索： iframe内部へ直接アクセスし要素の可視性を判定する。
    $condition = {
        try {
            $js = @"
                const frmSel = decodeURIComponent(escape(atob('$frameB64')));
                const elSel = decodeURIComponent(escape(atob('$elementB64')));

                // 親ドキュメント（多段iframe・Shadow DOM含む）からiframe要素を特定する。
                const frm = utilFindInFrames(window, function(win) {
                    try { return deepQuerySelector(frmSel, win.document); } catch(e) { return null; }
                });
                if (!frm || !frm.contentDocument) return 'frame_not_found';
                // iframe内部のドキュメント（Shadow DOM含む）から目的の要素を特定する。
                const el = deepQuerySelector(elSel, frm.contentDocument);
                if (!el) return 'not_found';
                // iframe内部のwindowコンテキストでスタイルを取得し、可視状態を判定する。
                const style = frm.contentWindow.getComputedStyle(el);
                const rect = el.getBoundingClientRect();
                const isVisible = (style.display !== 'none'
                                 && style.visibility !== 'hidden'
                                 && style.opacity !== '0'
                                 && rect.width > 0 && rect.height > 0);
                return isVisible ? 'visible' : 'hidden';
"@

            $res = Invoke-WebScript -Js $js
            if ($res -eq "visible") { return $true }
        } catch {}
        return $false
    }
    $errMsg = "タイムアウト: iframe内要素の未出現 ($ElementSelector)"
    Wait-Condition -ConditionBlock $condition -TimeoutSec $TimeoutSec -TimeoutMessage $errMsg -CallerFunc $func | Out-Null

    return $true
}

# --- 指定要素の非表示またはDOM削除待機 ---
# 指定要素が非表示になる、またはDOMから消滅するまで待機する。
function Wait-WebElementInvisible {
    param (
        [Parameter(Mandatory=$true)][string]$Selector,
        [int]$TimeoutSec = $global:CONFIG.DefaultTimeoutSec
    )

    $func = $MyInvocation.MyCommand.Name
    # Base64エンコードを利用してサニタイズする。
    $selB64 = ConvertTo-JsSafeBase64 -Text $Selector

    # 多段iframe対応および可視判定： display/visibility/opacity/rectを利用して要素の状態を判定する。
    $condition = {
        try {
            $js = @"
                const selector = decodeURIComponent(escape(atob('$selB64')));
                const found = utilFindInFrames(window, function(win) {
                    try {
                        const el = deepQuerySelector(selector, win.document);
                        if (el) {
                            const style = win.getComputedStyle(el);
                            const rect = el.getBoundingClientRect();
                            const isVisible = (style.display !== 'none' && style.visibility !== 'hidden' && style.opacity !== '0' && rect.width > 0 && rect.height > 0);
                            if (isVisible) return true; // まだ表示されている状態を示す。
                        }
                    } catch(e) {}
                    return null;
                });
                // どこにも無いか、あっても非表示なら 'hidden' を返す。
                return found === true ? 'visible' : 'hidden';
"@

            $res = Invoke-WebScript -Js $js
            if ($res -eq "hidden") { return $true }
        } catch {}
        return $false
    }
    $errMsg = "タイムアウト: 要素が非表示になりません ($Selector)"
    Wait-Condition -ConditionBlock $condition -TimeoutSec $TimeoutSec -TimeoutMessage $errMsg -CallerFunc $func | Out-Null

    return $true
}

# --- 画面のローディングマスク解除待機（汎用） ---
# 業務システム特有のローディングマスク（透過レイヤー）の解除を待機する。
function Wait-WebScreenUnlock {
    param ([int]$TimeoutSec = $global:CONFIG.DefaultTimeoutSec)

    $func = $MyInvocation.MyCommand.Name

    <#
      ※ 汎用マスク判定ロジック
      z-indexが100以上で、画面の80%以上を覆っており、透明でないdiv要素をローディングマスクとみなす。
      また、iframe内のマスクも再帰的に検知する。
    #>
    $js = @"
        function checkMask(doc, win) {
            // 画面上のすべてのdiv要素を取得する。
            const divs = doc.querySelectorAll('div');
            for (const d of divs) {
                const s = win.getComputedStyle(d);
                // s.zIndexが "auto" や空文字だった場合に "0" としてパースさせる。
                const z = parseInt(s.zIndex || "0", 10);
                // 汎用判定： 一般的なローディングスピナーやオーバーレイのCSS特性を満たすか判定する。
                if (!isNaN(z) && z >= 100 && (s.position === 'fixed' || s.position === 'absolute') &&
                    d.offsetWidth >= win.innerWidth * 0.8 && d.offsetHeight >= win.innerHeight * 0.8 &&
                    s.display !== 'none' && s.visibility !== 'hidden' && s.opacity !== '0') {
                    return true;
                }
            }
            
            // iframe / frame の中も再帰的に探査する。
            const frames = doc.querySelectorAll('iframe, frame');
            for (const f of frames) {
                try {
                    if (f.contentDocument && f.contentWindow) {
                        if (checkMask(f.contentDocument, f.contentWindow)) return true;
                    }
                } catch(e) {
                    // クロスドメイン(CORS)のセキュリティエラーは安全に無視する。
                }
            }
            return false;
        }
        return checkMask(document, window);
"@

    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $wasBlocked = $false
    $initialGraceMs = 500 # ボタン押下後のマスク描画猶予時間(ms)

    while ($sw.Elapsed.TotalSeconds -lt $TimeoutSec) {
        try {
            $rawResult = Invoke-WebScript -Js $js

            # 真偽値の判定ロジック： ラッパーにより保証されたBoolean型として直接評価する。
            $blockedBool = [bool]$rawResult

            if ($blockedBool) {
                # マスク出現を検知する。
                $wasBlocked = $true
            }
            else {
                # マスク非表示時の完了判定： 一度でもマスクを検知した、または描画猶予時間を過ぎていれば完了とする。
                if ($wasBlocked -or $sw.ElapsedMilliseconds -gt $initialGraceMs) {
                    if ($wasBlocked) {
                        Write-DebugLog -Message "[$func] 情報: マスク解除を確認しました" -Level Info
                    }
                    return "Screen Unlocked"
                }
            }
        } catch {
            # DOMアクセスエラー等は無視してリトライする。
        }

        [System.Windows.Forms.Application]::DoEvents()
        Start-Sleep -Milliseconds 200
    }
    throw (New-EngineException -Func $func -Type "Timeout" -Message "画面のマスク解除がタイムアウトしました。誤検知またはシステム遅延の可能性があります。" -Details "Timeout: ${TimeoutSec}s")
}

# --- 非同期通信（Ajax/Fetch）の静止待機 ---
# 全フレームの実行中リクエストが0になり、指定ミリ秒間新たな通信が発生しない状態まで待機する。
function Wait-WebNetworkIdle {
    param (
        [int]$IdleTimeMs = 500,
        [int]$TimeoutSec = $global:CONFIG.DefaultTimeoutSec
    )

    $func = $MyInvocation.MyCommand.Name
    $idleMsLocal = $IdleTimeMs

    # 全フレームの非同期通信カウンタと最終通信からの経過時間を再帰的に評価する。
    $condition = {
        try {
            $js = @"
                function isFrameIdle(win, requiredIdleMs) {
                    try {
                        // ドキュメントの読み込みが完了していない場合は待機を継続する。
                        if (win.document.readyState !== 'complete') return false;
                        const t = win._rpaNetTracker;
                        if (t) {
                            // 実行中の通信が存在する場合、または指定した静止時間に達していない場合はfalseを返す。
                            if (t.active > 0) return false;
                            if ((win.performance.now() - t.lastTime) < requiredIdleMs) return false;
                        }
                        // 子フレームに対しても再帰的に静止状態を確認する。
                        for (let i = 0; i < win.frames.length; i++) {
                            try {
                                if (!isFrameIdle(win.frames[i], requiredIdleMs)) return false;
                            } catch(e) {}
                        }
                        return true;
                    } catch(e) {
                        return true;
                    }
                }
                return isFrameIdle(window, $idleMsLocal);
"@
            $res = Invoke-WebScript -Js $js -Retries 1
            if ($res -eq $true) { return $true }
        } catch {}
        return $false
    }

    $errMsg = "タイムアウト: 非同期通信(Ajax/Fetch)が静止状態になりませんでした"
    Wait-Condition -ConditionBlock $condition -TimeoutSec $TimeoutSec -TimeoutMessage $errMsg -CallerFunc $func | Out-Null
    return "Network Idle Confirmed"
}

# ============================================================================== 2. 情報取得・確認

# --- 指定要素のテキスト取得 ---
# 要素のタグを判別し、入力系要素(input/textarea/select)は value、それ以外は innerText を取得する。
function Get-WebText {
    param (
        [Parameter(Mandatory=$true)][string]$Selector,
        [int]$TimeoutSec = $global:CONFIG.DefaultTimeoutSec
    )

    # Base64エンコードを利用してサニタイズする。
    $selB64 = ConvertTo-JsSafeBase64 -Text $Selector

    # 要素出現を待機する。
    Wait-WebElement -Selector $Selector -TimeoutSec $TimeoutSec | Out-Null

    # innerTextまたはvalueの返却：
    $js = @"
        const selector = decodeURIComponent(escape(atob('$selB64')));
        const text = utilFindInFrames(window, function(win) {
            try {
                const el = deepQuerySelector(selector, win.document);
                // 要素があれば String、無ければ null を返す。
                if (el) {
                    const tag = el.tagName ? el.tagName.toLowerCase() : '';
                    if (tag === 'input' || tag === 'textarea' || tag === 'select') {
                        return el.value || '';
                    }
                    return el.innerText || el.value || '';
                }
            } catch(e) {}
            return null;
        });
        return text !== null ? text : '';
"@

    return Invoke-WebScript -Js $js
}

# --- 指定要素の存在確認 ---
# 指定要素の存在確認を行い、例外を投げず True/False の文字列を返す。
function Test-WebElement {
    param (
        [string]$Selector = "",
        [string]$XPath = "",
        [int]$TimeoutSec = $global:CONFIG.DefaultTimeoutSec
    )

    $func = $MyInvocation.MyCommand.Name

    if ([string]::IsNullOrEmpty($Selector) -and [string]::IsNullOrEmpty($XPath)) {
        throw (New-EngineException -Func $func -Type "引数エラー" -Message "Selector または XPath のいずれかを指定してください。")
    }

    try {
        if (-not [string]::IsNullOrEmpty($Selector)) {
            Wait-WebElement -Selector $Selector -TimeoutSec $TimeoutSec | Out-Null
        } else {
            Wait-WebXPathElement -XPath $XPath -TimeoutSec $TimeoutSec | Out-Null
        }
        return "True"
    } catch {
        # タイムアウト等、要素が見つからなかった場合は例外を握りつぶして False を返す。
        return "False"
    }
}

# --- Web要素の属性値(Attribute)を取得 ---
# 指定したWeb要素のHTML属性値、または動的DOMプロパティ(checked/disabled/readOnly/selected)を取得する。
function Get-WebAttribute {
    param (
        [string]$Selector = "",
        [string]$XPath = "",
        [string]$Attribute = "",
        [string]$FrameSelector = "",
        [int]$TimeoutSec = $global:CONFIG.DefaultTimeoutSec
    )

    $func = $MyInvocation.MyCommand.Name

    # 1. パラメータの必須チェック：
    if ([string]::IsNullOrEmpty($Attribute)) {
        throw (New-EngineException -Func $func -Type "引数エラー" -Message "Attribute パラメータは必須です。")
    }
    if ([string]::IsNullOrEmpty($Selector) -and [string]::IsNullOrEmpty($XPath)) {
        throw (New-EngineException -Func $func -Type "引数エラー" -Message "Selector または XPath のいずれかを指定してください。")
    }
    # Base64エンコードを利用してサニタイズする。
    $attrB64 = ConvertTo-JsSafeBase64 -Text $Attribute
    $frameB64 = ConvertTo-JsSafeBase64 -Text $FrameSelector

    try {
        $js = ""
        # 2. Selector または XPath に応じた待機処理とJS組み立て：
        if (-not [string]::IsNullOrEmpty($Selector)) {
            # 待機関数が返す余分な "True" を $null で破棄して戻り値への混入を防ぐ。
            if (-not [string]::IsNullOrEmpty($FrameSelector)) {
                $null = Wait-WebElementInFrame -FrameSelector $FrameSelector -ElementSelector $Selector -TimeoutSec $TimeoutSec
            } else {
                $null = Wait-WebElement -Selector $Selector -TimeoutSec $TimeoutSec
            }
            
            $selB64 = ConvertTo-JsSafeBase64 -Text $Selector
            # セレクタで特定した要素の指定属性を取得して返却するJSを構築する。
            $js = @"
                const sel = decodeURIComponent(escape(atob('$selB64')));
                const attr = decodeURIComponent(escape(atob('$attrB64')));
                const frmSel = decodeURIComponent(escape(atob('$frameB64')));
                const extractAttr = function(el, a) {
                    if (!el) return null;
                    const propMap = { checked: 'checked', disabled: 'disabled', readonly: 'readOnly', selected: 'selected' };
                    const lowerA = String(a).toLowerCase();
                    if (propMap[lowerA]) return el[propMap[lowerA]] ? 'true' : null;
                    const val = el.getAttribute(a);
                    if (val !== null) return val;
                    return null;
                };
                if (frmSel) {
                    const frm = utilFindInFrames(window, function(win) {
                        try { return deepQuerySelector(frmSel, win.document); } catch(e) { return null; }
                    });
                    if (!frm || !frm.contentDocument) return null;
                    const el = deepQuerySelector(sel, frm.contentDocument);
                    return extractAttr(el, attr);
                }
                const hit = utilFindInFrames(window, function(win) {
                    try {
                        const el = deepQuerySelector(sel, win.document);
                        if (!el) return null;
                        return { found: true, value: extractAttr(el, attr) };
                    } catch(e) { return null; }
                });
                return hit ? hit.value : null;
"@
        
        }
        elseif (-not [string]::IsNullOrEmpty($XPath)) {
            $xpathNorm = Normalize-XPath -XPath $XPath
            $xpathB64 = ConvertTo-JsSafeBase64 -Text $xpathNorm

            # FrameSelector指定時は指定iframe内でのXPath出現を待機し、未指定時は標準XPath待機を行う。
            if (-not [string]::IsNullOrEmpty($FrameSelector)) {
                $condInFrame = {
                    try {
                        $jsWait = @"
                            const frmSel = decodeURIComponent(escape(atob('$frameB64')));
                            const xpath = decodeURIComponent(escape(atob('$xpathB64')));
                            const frm = utilFindInFrames(window, function(win) {
                                try { return deepQuerySelector(frmSel, win.document); } catch(e) { return null; }
                            });
                            if (!frm || !frm.contentDocument) return false;
                            const node = frm.contentDocument.evaluate(xpath, frm.contentDocument, null, XPathResult.FIRST_ORDERED_NODE_TYPE, null).singleNodeValue;
                            return node !== null;
"@
                        return (Invoke-WebScript -Js $jsWait) -eq $true
                    } catch { return $false }
                }
                Wait-Condition -ConditionBlock $condInFrame -TimeoutSec $TimeoutSec -TimeoutMessage "タイムアウト: iframe内XPath要素の未出現 ($XPath)" -CallerFunc $func | Out-Null
            } else {
                # 待機関数が返す余分な "True" を $null で破棄して戻り値への混入を防ぐ。
                $null = Wait-WebXPathElement -XPath $XPath -TimeoutSec $TimeoutSec
            }
            # XPathで特定した要素の指定属性を取得して返却するJSを構築する。
            $js = @"
                const xpath = decodeURIComponent(escape(atob('$xpathB64')));
                const attr = decodeURIComponent(escape(atob('$attrB64')));
                const frmSel = decodeURIComponent(escape(atob('$frameB64')));
                const extractAttr = function(el, a) {
                    if (!el) return null;
                    const propMap = { checked: 'checked', disabled: 'disabled', readonly: 'readOnly', selected: 'selected' };
                    const lowerA = String(a).toLowerCase();
                    if (propMap[lowerA]) return el[propMap[lowerA]] ? 'true' : null;
                    const val = el.getAttribute(a);
                    return val !== null ? val : null;
                };
                if (frmSel) {
                    const frm = utilFindInFrames(window, function(win) {
                        try { return deepQuerySelector(frmSel, win.document); } catch(e) { return null; }
                    });
                    if (!frm || !frm.contentDocument) return null;
                    const node = frm.contentDocument.evaluate(xpath, frm.contentDocument, null, XPathResult.FIRST_ORDERED_NODE_TYPE, null).singleNodeValue;
                    return extractAttr(node, attr);
                }
                const hit = utilFindInFrames(window, function(win) {
                    try {
                        const node = win.document.evaluate(xpath, win.document, null, XPathResult.FIRST_ORDERED_NODE_TYPE, null).singleNodeValue;
                        if (!node) return null;
                        return { found: true, value: extractAttr(node, attr) };
                    } catch(e) { return null; }
                });
                return hit ? hit.value : null;
"@

        }

        # 3. JSの実行： 内部関数を利用してブラウザに命令する。
        $result = Invoke-WebScript -Js $js
        
        # 取得結果が null の場合は空文字を返す。
        if ($null -eq $result) {
            return ""
        }
        return $result
    }
    catch {
        # すでに New-EngineException で生成されたフォーマット済みエラーなら、そのまま上へ投げる。
        if ($_.Exception.Message -match "^\[.*?\] \[.*?\]:") {
            throw $_
        }
        
        # 純粋なJS構文エラー等の場合のみラップして投げる。
        throw (New-EngineException -Func $func -Type "JSエラー" -Message "属性値の取得中にエラーが発生しました。" -Details $_.Exception.Message)
    }
}

# --- 現在のページURLの取得 ---
function Get-WebUrl {
    # アクティブなWebView2インスタンスから直接URLを取得する。
    $webview = Get-ActiveWebView
    if ($webview -and $webview.Source) {
        return $webview.Source.ToString()
    }
    return $null
}

# --- 現在のページタイトルの取得 ---
function Get-WebTitle {
    # JSを経由してDOMのtitleプロパティを取得する。
    try { return Invoke-WebScript -Js "return document.title;" }
    catch { return $null }
}
