# ------------------------------------------------------------------------------
<#
  [UIAccessibility (UIA) API と WebView2 (DOM) を連携させた要素ピッカー]： UIA情報をもとに
  ブラウザ内から最適なCSSセレクタを算出・逆引きし、自動化コードを生成する。
#>
# ------------------------------------------------------------------------------

# --- DOM逆引きコア ---
# UIA情報をもとにブラウザ内から最適なCSSセレクタを算出する（位置ベース優先）。
function Get-WebSelectorFromUia {
    param(
        [string]$UiaName,
        [string]$UiaType,
        [string]$UiaId,
        [string]$UiaHelpText,
        [System.Windows.Automation.AutomationElement]$UiaElement
    )

    $func = $MyInvocation.MyCommand.Name

    # 1. UIA (OSレベル) の絶対座標計算： UIA要素のOS画面上での境界矩形(BoundingRectangle)を取得する。
    $rect = $UiaElement.Current.BoundingRectangle
    # 要素の物理的な中心X座標、中心Y座標を算出する。
    $screenX = $rect.Left + ($rect.Width / 2.0)
    $screenY = $rect.Top  + ($rect.Height / 2.0)

    # 2. OS絶対座標からブラウザ相対座標(Client座標)への変換： WebView2コントロールを基準とした相対座標へ変換する。
    $clientX = $screenX
    $clientY = $screenY
    $activeWv = Get-ActiveWebView
    if ($null -ne $activeWv) {
        try {
            # 算出したOS座標からPointオブジェクトを生成する。
            $pt = New-Object System.Drawing.Point([int]$screenX, [int]$screenY)
            # WebView2コントロールの左上を原点(0,0)とした相対座標に変換する。
            $clientPt = $activeWv.PointToClient($pt)
            $clientX = $clientPt.X
            $clientY = $clientPt.Y
        } catch {}
    }
    Write-DebugLog -Message "[UiaMatch] Screen(X=$screenX, Y=$screenY) -> Client(X=$clientX, Y=$clientY)" -Level Info

    # 3. DPR(画面拡大率)とスクロール量の取得およびUIA座標の補正： ブラウザ内部のDPRとスクロール量を取得し、DOM絶対座標を算出する。
    $dpr = 1.0
    $scrollX = 0
    $scrollY = 0
    try {
        # ブラウザ内部のDPRおよび現在のスクロール量を取得するJSを定義する。
        $jsMetrics = "return JSON.stringify({ dpr: window.devicePixelRatio || 1, scrollX: window.scrollX || 0, scrollY: window.scrollY || 0 });"
        # JSを実行し、結果をPowerShellオブジェクトへデコードする。
        $metricsRes = Invoke-WebScript -Js $jsMetrics
        if (-not [string]::IsNullOrWhiteSpace($metricsRes)) {
            $metrics = $metricsRes | ConvertFrom-Json
            if ($metrics.dpr -gt 0) { $dpr = $metrics.dpr }
            $scrollX = $metrics.scrollX
            $scrollY = $metrics.scrollY
        }
    } catch {}

    # DOMとの比較用座標の算出： 物理ピクセルを論理ピクセルへ戻し、スクロール量を足してDOM全体での絶対座標とする。
    $uiaCenterX = ($clientX / $dpr) + $scrollX
    $uiaCenterY = ($clientY / $dpr) + $scrollY
    Write-DebugLog -Message "[UiaMatch] Dpr=$dpr, Scroll(X=$scrollX, Y=$scrollY), Target(X=$uiaCenterX, Y=$uiaCenterY)" -Level Info

    # 4. 事前取得した DOMSnapshot の展開： ピッカー起動時に記録しておいた全DOM要素の情報を取得する。
    $domNodes = $global:DomNodes
    if (-not $domNodes -or $domNodes.Count -eq 0) {
        Write-DebugLog -Message "[$func] 警告: 比較用のDOMSnapshotが存在しません" -Level Warning
        return $null
    }

    # 5. 位置ベース UIA → DOM マッチング (最優先ルート)： 座標のユークリッド距離を用いて最も近い要素を特定する。
    $bestNode = $null
    $bestScore = [double]::NegativeInfinity

    foreach ($node in $domNodes) {
        # 座標情報を持たない非表示要素などはスキップする。
        if (-not $node.boundingBox) { continue }

        $bb = $node.boundingBox
        # DOM要素の中心座標を算出する。
        $domCenterX = $bb.x + ($bb.width / 2.0)
        $domCenterY = $bb.y + ($bb.height / 2.0)

        # ユークリッド距離による近接度計算： X軸とY軸の差分から、直線距離をピクセル単位で算出する。
        $dx = $domCenterX - $uiaCenterX
        $dy = $domCenterY - $uiaCenterY
        $distance = [math]::Sqrt($dx * $dx + $dy * $dy)

        # UIA座標とDOM座標が大きく乖離している(150px以上)場合は誤爆とみなしてスキップする。
        if ($distance -gt 150) { continue }
        # 距離が近いほどスコアが高くなるように反比例の式を適用する。
        $score = 1000.0 / (1.0 + $distance)
        
        # RPAの操作対象になりやすいタグを優遇加点する。
        if ($node.tagName -eq "input") { $score += 100 }
        if ($node.tagName -eq "button") { $score += 50 }
        
        # プレースホルダの一致判定： UIA側でHelpTextとして認識されるため、一致すれば同一要素の可能性が高い。
        if ($node.placeholder -and $UiaHelpText -and $node.placeholder -eq $UiaHelpText) {
            $score += 200
        }

        # スコアがこれまでの最高値を上回ったら、候補を更新する。
        if ($score -gt $bestScore) {
            $bestScore = $score
            $bestNode = $node
        }
    }

    # 6. 位置マッチング成功時のセレクタ生成： スコアに基づく有力候補からCSSセレクタを生成する。
    if ($bestNode) {
        Write-DebugLog -Message "[UiaMatch] 有力候補: Tag=$($bestNode.tagName), Id=$($bestNode.id), Name=$($bestNode.name) (Score: $([math]::Round($bestScore, 2)))" -Level Info
        
        # 堅牢なセレクタ(IDとNameの複合)を生成する。
        $tagName = if ($bestNode.tagName) { $bestNode.tagName } else { "*" }
        $escName = if ($bestNode.name) { [regex]::Replace($bestNode.name, '(["\\])', '\$1') } else { "" }
        $idPart  = if ($bestNode.id) {
            if ($bestNode.id -match '^\d|\s') { '[id="' + ([regex]::Replace($bestNode.id, '(["\\])', '\$1')) + '"]' }
            else { '#' + ([regex]::Replace($bestNode.id, '([!"#$%&''()*+,./:;<=>?@\[\\\]^`{|}~])', '\$1')) }
        } else { "" }
        if ($bestNode.id -and $bestNode.name) {
            return "${tagName}${idPart}[name=`"$escName`"]"
        }
        if ($bestNode.name)     { return ($tagName + '[name="' + $escName + '"]') }
        if ($bestNode.id)       { return $idPart }
        if ($bestNode.ariaLabel) {
            $escAria = [regex]::Replace($bestNode.ariaLabel, '(["\\])', '\$1')
            return ($tagName + '[aria-label="' + $escAria + '"]')
        }
        if ($bestNode.tagName -in @("button", "a") -and -not [string]::IsNullOrWhiteSpace($bestNode.innerText)) {
            $txtClean = ($bestNode.innerText -replace '\s+', ' ').Trim()
            if ($txtClean.Length -gt 0 -and $txtClean.Length -lt 30 -and $txtClean -notmatch '[''"]') {
                return "XPATH://$($bestNode.tagName)[contains(normalize-space(.), '$txtClean')]"
            }
        }
    }

    # 7. フォールバック： レーベンシュタイン距離による類似テキスト検索へ移行する。
    Write-DebugLog -Message "[$func] 情報: 有効な候補が見つからず、Fuzzy検索へフォールバックします" -Level Info
    $cssSelector = Get-WebSelectorFromUiaFuzzy -UiaName $UiaName -UiaType $UiaType -UiaId $UiaId -UiaHelpText $UiaHelpText
    if ($cssSelector) { return $cssSelector }

    return $null
}

# ------------------------------------------------------------------------------
# --- フォールバック解析 ---
# レーベンシュタイン距離を用いた曖昧 (Fuzzy) 検索を実行する。
function Get-WebSelectorFromUiaFuzzy {
    param(
        [string]$UiaName,
        [string]$UiaType,
        [string]$UiaId,
        [string]$UiaHelpText
    )

    $domNodes = $global:DomNodes
    if (-not $domNodes -or $domNodes.Count -eq 0) { return $null }

    # レーベンシュタイン距離の高速計算： 1次元配列を使い回してメモリ割り当てを抑制する。
    function Get-LevenshteinDistanceFast {
        param([string]$SourceStr, [string]$TargetStr)
        $s = $SourceStr
        $t = $TargetStr

        # 片方が空文字列の場合は、もう一方の長さをそのまま距離として返す。
        if ([string]::IsNullOrEmpty($s)) { return $t.Length }
        if ([string]::IsNullOrEmpty($t)) { return $s.Length }
        # 計算用の1次元配列(行のバッファ)を2つ用意する。
        $v0 = New-Object int[] ($t.Length + 1)
        $v1 = New-Object int[] ($t.Length + 1)

        # 初期化： 空文字列からtへの変換コスト(純粋な追加コスト)を計算する。
        for ($i = 0; $i -le $t.Length; $i++) { $v0[$i] = $i }
        # 動的計画法(DP)によるマトリックス計算を開始する。
        for ($i = 0; $i -lt $s.Length; $i++) {
            # 行の先頭は、空文字列からsへの変換コストとする。
            $v1[0] = $i + 1
            for ($j = 0; $j -lt $t.Length; $j++) {
                # 文字が一致していれば置換コストは0、異なれば1とする。
                $cost = if ($s[$i] -eq $t[$j]) { 0 } else { 1 }
                # 削除、挿入、置換の中で最もコストの小さい経路を選択する。
                $v1[$j + 1] = [Math]::Min([Math]::Min($v1[$j] + 1, $v0[$j + 1] + 1), ($v0[$j] + $cost))
            }
            # 次の行の計算に向けて配列状態をコピーする。
            for ($j = 0; $j -le $t.Length; $j++) { $v0[$j] = $v1[$j] }
        }
        return $v1[$t.Length]
    }

    $bestNode = $null
    $bestScore = [double]::NegativeInfinity
    
    # UIA側の情報から比較用のベース文字列を生成する（大文字・小文字の違いによる差異を防ぐため小文字へ正規化）。
    $uiaText = ("$UiaName $UiaHelpText $UiaId $UiaType").Trim().ToLower()
    if ([string]::IsNullOrWhiteSpace($uiaText)) { return $null }
    
    # 探索対象を操作可能な要素に絞り込み、計算コストを削減する。
    $interactiveTags = @("input", "button", "a", "select", "textarea", "label", "span", "div", "img", "body")

    foreach ($node in $domNodes) {
        if (-not $node.tagName -or $node.tagName -notin $interactiveTags) { continue }
        # DOM側の情報からも比較用のベース文字列を生成する（小文字へ正規化）。
        $domText = "$($node.placeholder) $($node.name) $($node.id) $($node.ariaLabel) $($node.tagName) $($node.innerText)".Trim().ToLower()
        if (-not $domText) { continue }

        # 新スコアリングロジック： 属性の一致度と文字列の類似度から総合スコアを算出する。
        $score = 0

        $uiaIdEsc   = if ($UiaId) { [regex]::Escape($UiaId) } else { "" }
        $uiaNameEsc = if ($UiaName) { [regex]::Escape($UiaName) } else { "" }
        $nodeIdEsc  = if ($node.id) { [regex]::Escape($node.id) } else { "" }
        $nodeNameEsc = if ($node.name) { [regex]::Escape($node.name) } else { "" }
        $nodePhEsc  = if ($node.placeholder) { [regex]::Escape($node.placeholder) } else { "" }
        $nodeAriaEsc = if ($node.ariaLabel) { [regex]::Escape($node.ariaLabel) } else { "" }

        # 1. IDまたはNameの直接比較： UIAのID・NameとDOM属性を比較しスコアを加算する。
        if ($UiaId -and $node.id) {
            # IDが完全一致する場合は高いスコア(800点)を付与する。
            if ($node.id -eq $UiaId) { $score += 800 }
            # IDが部分一致(包含関係)の場合は中得点を付与する。
            elseif ($node.id -match $uiaIdEsc -or $UiaId -match $nodeIdEsc) { $score += 300 }
        }
        if ($UiaName) {
            # Nameやプレースホルダが完全一致する場合は高得点を付与する。
            if ($node.name -eq $UiaName -or $node.placeholder -eq $UiaName -or $node.ariaLabel -eq $UiaName) { $score += 600 }
            # innerText(画面表示テキスト)が一致した場合は大幅に加点する（歳出管理などのメニュー要素を救済する）。
            elseif ($node.innerText -and $node.innerText -eq $UiaName) { $score += 600 }
            elseif ($node.innerText -and $node.innerText -match $uiaNameEsc) { $score += 200 }
            # 部分一致の場合は加点する。
            elseif (($node.name -and $node.name -match $uiaNameEsc) -or ($node.placeholder -and $node.placeholder -match $uiaNameEsc) -or ($node.ariaLabel -and $node.ariaLabel -match $uiaNameEsc)) { $score += 200 }
            elseif (($node.name -and $UiaName -match $nodeNameEsc) -or ($node.placeholder -and $UiaName -match $nodePhEsc) -or ($node.ariaLabel -and $UiaName -match $nodeAriaEsc)) { $score += 200 }
        }

        # 2. レーベンシュタイン距離を補助スコアとして加算： 類似文字列の編集距離から加点スコアを算出する。
        # 編集距離が小さい（文字列が似ている）ほど加点が大きくなるように反比例の式を適用する。
        $dist = Get-LevenshteinDistanceFast -SourceStr $uiaText -TargetStr $domText
        $score += (500.0 / (1.0 + $dist))

        # 3. RPAで操作されやすいタグの優遇： 入力要素やボタンに加点する。
        if ($node.tagName -eq "input") { $score += 50 }
        if ($node.tagName -eq "button") { $score += 40 }
        # スコアがこれまでの最高値を上回ったら、候補を更新する。
        if ($score -gt $bestScore) {
            $bestScore = $score
            $bestNode = $node
        }
    }

    # スコアの足切りライン(100点)を設け、無関係なinputタグの誤爆を防ぐ。
    if ($bestNode -and $bestScore -ge 100) {
        $escName = if ($bestNode.name) { [regex]::Replace($bestNode.name, '(["\\])', '\$1') } else { "" }
        $idPart  = if ($bestNode.id) {
            if ($bestNode.id -match '^\d|\s') { '[id="' + ([regex]::Replace($bestNode.id, '(["\\])', '\$1')) + '"]' }
            else { '#' + ([regex]::Replace($bestNode.id, '([!"#$%&''()*+,./:;<=>?@\[\\\]^`{|}~])', '\$1')) }
        } else { "" }
        if ($bestNode.id -and $bestNode.name) { return "$($bestNode.tagName)${idPart}[name=`"$escName`"]" }
        if ($bestNode.name)     { return $bestNode.tagName + '[name="' + $escName + '"]' }
        if ($bestNode.id)       { return $idPart }
        if ($bestNode.ariaLabel) {
            $escAria = [regex]::Replace($bestNode.ariaLabel, '(["\\])', '\$1')
            return ($bestNode.tagName + '[aria-label="' + $escAria + '"]')
        }
        if ($bestNode.tagName -in @("button", "a") -and -not [string]::IsNullOrWhiteSpace($bestNode.innerText)) {
            $txtClean = ($bestNode.innerText -replace '\s+', ' ').Trim()
            if ($txtClean.Length -gt 0 -and $txtClean.Length -lt 30 -and $txtClean -notmatch '[''"]') {
                return "XPATH://$($bestNode.tagName)[contains(normalize-space(.), '$txtClean')]"
            }
        }
    }
    return $null
}

# ==============================================================================
# --- 要素ピッカーの実行要求窓口 ---
# マウスポインタ下の要素を特定し、最適なCSSセレクタとRPAコマンドを自動生成する（VBAエントリーポイント）。
# ==============================================================================
function Invoke-UiaRecordStep {
    param (
        [int]$WaitSec = 3,
        [Alias("UsePointReverse")][string]$UsePointReverseFlg = "false"
    )

    $func = $MyInvocation.MyCommand.Name

    $usePointReverse = try { [System.Convert]::ToBoolean($UsePointReverseFlg) } catch { $false }
    Write-DebugLog -Message "================================================================================" -Level Info
<#
  座標逆引き（$UsePointReverseFlg = "false"、VBAフォーム側の既定値は True）：
  Fuzzy検索は要素が innerText や aria-label などの文字列を持っていることが前提となるため、
  モダンなWebアプリでは「虫眼鏡アイコンだけの検索ボタン（SVG画像のみ）」やハンバーガーメニューなど、テキストを持たない要素が多々ある。
  UIA側にもDOM側にもテキストが存在しない場合、Fuzzy検索は空振りする。この時、マウスの物理的な位置から要素を取得する。
  • スイッチOFF（UIA-DOM / Fuzzyルート）： 属性ベースの簡潔なCSSセレクタが生成されやすい。
  • スイッチON（PointReverseルート）： Shadow DOM・iframe貫通およびXPathフォールバックにより座標から直接要素を特定する。
#>

    try {
        # ユーザーが対象要素にマウスを合わせるための待機: （現在 $WaitSec=0、VBA側で制御している。）
        if ($WaitSec -gt 0) {
            Start-Sleep -Seconds $WaitSec
        }
        
        # スナップショットの初期化： 先にUIA要素を確定させ、CDP取得直後のUIAタイムアウトやマウス移動ズレを防ぐため、ルートB移行時にオンデマンド取得する。
        $global:DomNodes = $null

        # メイン処理： 要素特定オーケストレーターへ処理を委譲する。
        $generatedCode = Process-RecordAction -UsePointReverse $usePointReverse

        if ([string]::IsNullOrWhiteSpace($generatedCode)) {
            throw (New-EngineException -Func $func -Type "未発見" -Message "対象要素の取得、またはコードの生成に失敗しました")
        }
        return $generatedCode

    } catch {
        if ($_.Exception.Message -match "^\[.*?\] \[.*?\]:") { throw $_ }
        # VBA側に On Error Resume Next がある前提で例外を投げる。
        throw (New-EngineException -Func $func -Type "UIAエラー" -Message "UIA要素の記録処理中にエラーが発生しました" -Details $_.Exception.Message)
    }
}

# ------------------------------------------------------------------------------
# --- 共通JSコア ---
# 物理座標から要素を逆引きするShadow DOM貫通ロジックをJSとして定義する。
function Get-CorePointReverseJs {
    param(
        [int]$ClientX,
        [int]$ClientY
    )

    $clientXLocal = $ClientX
    $clientYLocal = $ClientY
    return @"
    try {
        // PowerShellから渡されたブラウザ相対座標を変数へ格納する。
        let targetX = $clientXLocal;
        let targetY = $clientYLocal;
        // OSのディスプレイ拡大率(DPR)を取得する。
        const dpr = window.devicePixelRatio || 1;

        // 物理ピクセル座標を、ブラウザ内部の論理ピクセル座標(CSSピクセル)へ変換する。
        targetX = targetX / dpr;
        targetY = targetY / dpr;

        // 座標から最も深い要素(Shadow DOM / iframeを貫通)を特定する再帰関数
        function deepElementFromPoint(x, y, rootNode) {
            // Shadow DOM内部を探索するための補助関数
            function probeShadow(root, px, py) {
                try {
                    if (!root) return null;
                    // ルート内で指定座標にある要素を取得する。
                    if (root.elementFromPoint) {
                        const el = root.elementFromPoint(px, py);
                        if (el) return el;
                    }
                    // APIが利用できない場合のフォールバックとして、操作可能な主要要素を抽出する。
                    const candidates = root.querySelectorAll ? root.querySelectorAll('input,button,textarea,select,a,[role="search"],[role="textbox"]') : [];
                    if (candidates && candidates.length) return candidates[0];
                } catch (e) {}
                return null;
            }

            let stacked = [];
            try {
                // 指定座標に重なっているすべての要素を配列(stacked)として取得する。ブラウザの互換性を考慮して複数APIを試行する。
                if (rootNode.elementsFromPoint) {
                    stacked = rootNode.elementsFromPoint(x, y);
                } else if (document.elementsFromPoint) {
                    stacked = document.elementsFromPoint(x, y);
                } else if (document.msElementsFromPoint) {
                    stacked = document.msElementsFromPoint(x, y);
                } else {
                    // 重なり要素が取得できない場合は、最前面の単一要素のみを配列に格納する。
                    const el = (rootNode.elementFromPoint || document.elementFromPoint).call(rootNode || document, x, y);
                    if (el) stacked = [el];
                }
            } catch (e) {
                stacked = [];
            }

            // 取得した重なり要素を前面(Z-Indexが高い)順に検証する。
            for (let i = 0; i < stacked.length; i++) {
                const el = stacked[i];
                if (!el) continue;
                // ShadowRoot内部の探索時は、elementsFromPointが返すShadow外の親要素(ホストや外側LABEL等)をスキップする。
                if (rootNode && rootNode.host && el.getRootNode && el.getRootNode() !== rootNode) continue;

                // 隠しフィールド(type="hidden")は操作不能なためスキップする。
                if (el.tagName === 'INPUT' && el.type === 'hidden') continue;
                // RPAの主要操作対象の特定（優先順位付き）： 操作頻度の高い要素から順に判定する。
             
                // 優先度1: contenteditableな要素 (TinyMCE等のリッチテキストエディタのBodyを最優先)
                if (el.isContentEditable) return el;
             
                // 優先度2: 一般的なフォーム入力要素
                if (/^(INPUT|BUTTON|TEXTAREA|SELECT)$/.test(el.tagName)) return el;
             
                // 優先度3: Aタグ (透明な巨大オーバーレイの誤爆を防ぐため、テキストかhrefが実在するものに限定)
                if (el.tagName === 'A') {
                    if (!el.innerText.trim() && !el.getAttribute('aria-label') && !el.href) continue;
                    if (el.classList.contains('anchor-link')) continue;
                    return el;
                }
             
                // 優先度4: ARIAロールによるモダンWeb(SPA)のカスタムボタン・テキストボックス等
                const elRole = el.getAttribute ? el.getAttribute('role') : null;
                if (elRole && /^(button|link|checkbox|menuitem|tab|searchbox|textbox)$/i.test(elRole)) return el;

                // すり替え候補の要素が実際に画面上で可視サイズを持っているか判定するヘルパー関数
                const isSubstitutable = function(cand) {
                    if (!cand) return false;
                    if (window.DOMUtils && typeof window.DOMUtils.isVisible === 'function') {
                        return window.DOMUtils.isVisible(cand, { silent: true });
                    }
                    const r = cand.getBoundingClientRect();
                    return (r.width > 0 && r.height > 0);
                };

                // LABELタグがクリックされた場合、関連付けられた実際の入力フォーム(Input等)へ対象をすり替える。
                if (el.tagName === 'LABEL') {
                    const forId = el.getAttribute('for');
                    if (forId) {
                        const linked = (rootNode && rootNode.getElementById) ? rootNode.getElementById(forId) : document.getElementById(forId);
                        if (isSubstitutable(linked)) return linked;
                    }
                    const innerInput = el.querySelector('input,textarea,select');
                    if (isSubstitutable(innerInput)) return innerInput;
                    // 内部のinputが透明化・隠蔽されている場合(モダンUI)は、最前面の視覚要素(stacked[0])またはLABEL自身を即確定する。
                    if (innerInput) return (stacked[0] && stacked[0] !== el) ? stacked[0] : el;
                }

                // マウス位置の要素がデザイン用の DIV や SPAN だった場合、その親要素の枠内に、本物の SELECT や INPUT が隠れていないか探索してすり替える。
                if (/^(DIV|SPAN|I|SVG|P|B)$/.test(el.tagName) && el.parentElement) {
                    try {
                        const siblings = el.parentElement.querySelectorAll('select, input:not([type="hidden"]), textarea, button');
                        // 親要素内にフォーム部品が1つだけ存在する場合のみ検証する（巨大コンテナからの誤抽出防止）。
                        if (siblings && siblings.length === 1) {
                            if (isSubstitutable(siblings[0])) return siblings[0];
                            // 隣のinputが透明・サイズ0の隠蔽要素(T04のモダンラジオボタン等)である場合は、現在の装飾用要素(span等)を確定して返す。
                            return el;
                        }
                    } catch(e) {}
                }

                // 要素の内部に操作対象が含まれている場合(DIVで包まれたボタン等)の抽出処理
                try {
                    const inners = el.querySelectorAll ? el.querySelectorAll('input:not([type="hidden"]),textarea,select,button,a,[role="textbox"],[role="search"]') : [];
                    // コンテナ内に操作要素が1つだけ包まれている場合のみ採用する（.shadow-box全体から先頭の#shadow-selectを誤抽出するのを防ぐ）。
                    if (inners.length === 1 && isSubstitutable(inners[0])) return inners[0];
                } catch (e) {}

                // Shadow DOMのさらに内部にあるスロット(SLOT)要素の透過処理
                try {
                    if (el.tagName === 'SLOT') {
                        const assigned = el.assignedElements ? el.assignedElements() : [];
                        if (assigned && assigned.length) {
                            for (const a of assigned) {
                                const found = deepElementFromPoint(x, y, a.ownerDocument || document);
                                if (found) return found;
                            }
                        }
                    }
                } catch (e) {}

                // 要素がShadow DOM(カプセル化されたコンポーネント)を持っている場合の透過処理
                try {
                    if (el.shadowRoot && el.shadowRoot !== rootNode) {
                        // ShadowRootを新たなルートとしてdeepElementFromPointを再帰呼び出しし、内部の優先度判定・すり替えロジックを適用する。
                        const deep = deepElementFromPoint(x, y, el.shadowRoot);
                        if (deep && deep !== el) return deep;

                        const sEl = probeShadow(el.shadowRoot, x, y);
                        if (sEl && sEl !== el) return sEl;
                    }
                } catch (e) {}

                // iframeまたはframe内部の要素である場合、座標を内部相対値に再計算し、透過して探索を継続する。
                try {
                    if (el.tagName === 'IFRAME' || el.tagName === 'FRAME') {
                        const rect = el.getBoundingClientRect();
                        const iframeX = x - rect.left - (el.clientLeft || 0);
                        const iframeY = y - rect.top  - (el.clientTop  || 0);
                        const doc = el.contentDocument;
                        if (doc) {
                            const inner = deepElementFromPoint(iframeX, iframeY, doc);
                            if (inner) return inner;
                        }
                    }
                } catch (e) {}
            }

            // 上記の判定ですべて弾かれた場合、通常の最前面要素を強制的に採用する(最終フォールバック)
            try {
                const fallback = (rootNode.elementFromPoint || document.elementFromPoint).call(rootNode || document, x, y);
                if (fallback) {
                    if (fallback.tagName === 'LABEL') {
                        const isVis = function(cand) {
                            if (!cand) return false;
                            if (window.DOMUtils && typeof window.DOMUtils.isVisible === 'function') {
                                return window.DOMUtils.isVisible(cand, { silent: true });
                            }
                            const r = cand.getBoundingClientRect();
                            return (r.width > 0 && r.height > 0);
                        };
                        const forId = fallback.getAttribute && fallback.getAttribute('for');
                        if (forId) {
                            const linked = (rootNode && rootNode.getElementById) ? rootNode.getElementById(forId) : document.getElementById(forId);
                            if (isVis(linked)) return linked;
                        }
                        const innerInput = fallback.querySelector && fallback.querySelector('input,textarea,select');
                        if (isVis(innerInput)) return innerInput;
                    }
                    return fallback;
                }
            } catch (e) {}

            return null;
        }

        // 特定した要素から一意なCSSセレクタを構築する関数
        function buildCssSelector(el) {
            if (!el) return '';
            // CSS.escapeが存在すれば利用し、無ければ何もしない無名関数を定義する。
            const cssEsc = (typeof CSS !== 'undefined' && CSS.escape) ? CSS.escape : s => s;
            // 属性値（ダブルクォート内）のエスケープ関数を定義する。
            const attrEsc = s => String(s).replace(/\\/g, '\\\\').replace(/"/g, '\\"').replace(/\r?\n|\r/g, ' ');
            // Shadow DOM内部やiframe内部でも正確に一意性を判定するため、要素が属するルートノード(ShadowRootまたはDocument)を取得する。
            const root = (el.getRootNode && el.getRootNode()) ? el.getRootNode() : (el.ownerDocument || document);

            // IDが存在する場合は最優先でIDセレクタを採用する。
            if (el.id) {
                const idSel = '#' + cssEsc(el.id);
                try { if (root.querySelectorAll && root.querySelectorAll(idSel).length === 1) return idSel; } catch(e) {}
                // ID単体で一意にならなければ、name属性との複合で一意性を確認し、非一意なら後続のクラス・XPath生成へ委譲する。
                if (el.name) {
                    const idNameSel = el.tagName.toLowerCase() + idSel + '[name="' + attrEsc(el.name) + '"]';
                    try { if (root.querySelectorAll && root.querySelectorAll(idNameSel).length === 1) return idNameSel; } catch(e) {}
                }
            }
            // name属性が一意に特定できる場合のみ採用する（ラジオボタン群の誤爆防止）。
            if (el.name) {
                const nameSel = el.tagName.toLowerCase() + '[name="' + attrEsc(el.name) + '"]';
                try { if (root.querySelectorAll && root.querySelectorAll(nameSel).length === 1) return nameSel; } catch(e) {}
            }
            // クラス結合セレクタが一意に特定できる場合のみ採用する（同名クラス重複の誤爆防止）。
            if (el.className && typeof el.className === 'string') {
                const classes = el.className.trim().split(/\s+/).map(cls => cssEsc(cls)).join('.');
                if (classes) {
                    const clsSel = el.tagName.toLowerCase() + '.' + classes;
                    try { if (root.querySelectorAll && root.querySelectorAll(clsSel).length === 1) return clsSel; } catch(e) {}
                }
            }
            // 要素がShadow DOM内部(ShadowRoot配下)にある場合は、XPathが機能しないためDOMUtilsの階層CSSセレクタ生成を適用する。
            if (root && root.host && window.DOMUtils && typeof window.DOMUtils.generateCssSelector === 'function') {
                try {
                    return window.DOMUtils.generateCssSelector(el, root);
                } catch (e) {}
            }
            return '';
        }

        // CSSセレクタで一意に特定できない場合のための堅牢なXPathを構築する関数
        function buildRobustXPath(el) {
            if (!el) return '';
            const evalDoc = el.ownerDocument || document;
            const isUniqueXPath = function(xp) {
                try {
                    return evalDoc.evaluate(xp, evalDoc, null, XPathResult.ORDERED_NODE_SNAPSHOT_TYPE, null).snapshotLength === 1;
                } catch (e) { return false; }
            };
            // ID、Name属性での単独指定（XPath版・一意に特定できる場合のみ採用）
            if (el.id && el.id.indexOf('"') === -1) {
                const xpId = '//' + el.tagName.toLowerCase() + '[@id="' + el.id + '"]';
                if (isUniqueXPath(xpId)) return xpId;
            }
            if (el.name && el.name.indexOf('"') === -1) {
                const xpName = '//' + el.tagName.toLowerCase() + '[@name="' + el.name + '"]';
                if (isUniqueXPath(xpName)) return xpName;
            }
            // ボタンやリンクの場合、内部のテキストを利用した結合検索(contains)を試みる。
            const text = (el.innerText || el.textContent || '').replace(/\s+/g, ' ').trim();
            if (text && text.length > 0 && text.length < 30 && (el.tagName === 'BUTTON' || el.tagName === 'A')) {
                if (text.indexOf("'") === -1 && text.indexOf('"') === -1) {
                    const xpText = '//' + el.tagName.toLowerCase() + '[contains(normalize-space(.), \'' + text + '\')]';
                    if (isUniqueXPath(xpText)) return xpText;
                }
            }

            // 上記の条件で特定できない場合、ルートから階層を遡りながら絶対パスXPathを構築する。
            let xpath = '';
            let node = el;
            while (node && node.nodeType === 1) {
                if (node.id && node.id.indexOf('"') === -1) {
                    // 親階層でIDを持つ要素が見つかり、かつ文書内で一意に特定できる場合のみパスを短縮する。
                    const candidate = '//' + node.tagName.toLowerCase() + '[@id="' + node.id + '"]' + xpath;
                    if (isUniqueXPath(candidate)) {
                        return candidate;
                    }
                }

                // 兄弟要素の中でのインデックス位置(1始まり)を計算する。
                const siblings = node.parentNode ? node.parentNode.children : [];
                let count = 0, index = 1;
                for (let i = 0; i < siblings.length; i++) {
                    if (siblings[i].tagName === node.tagName) {
                        count++;
                        if (siblings[i] === node) { index = count; }
                    }
                }

                // インデックスを付加してパスを連結する。
                const idxStr = (count > 1) ? '[' + index + ']' : '';
                xpath = '/' + node.tagName.toLowerCase() + idxStr + xpath;
                node = node.parentNode;
            }
            return xpath;
        }

        // メイン処理： 座標から要素を抽出する。
        const targetElement = deepElementFromPoint(targetX, targetY, document);

        // 視覚フィードバック用の枠線・背景色を適用する前に、元DOMのouterHTMLを退避する。
        const rawOuterHtml = targetElement ? (targetElement.outerHTML || '') : '';

        // iframe内要素かどうかの確実な判定を行う。
        let isFrame = false;
        try {
            // targetElementが所属するドキュメントが、現在のトップドキュメント(document)と異なるかで判定する。
            isFrame = (targetElement && targetElement.ownerDocument !== document);
        } catch(e) {}

        // ピッカー操作の視覚的フィードバックを実行する。
        if (targetElement && targetElement.style !== undefined) {
            try {
                const oldOutline = targetElement.style.outline;
                const oldOutlineOffset = targetElement.style.outlineOffset;
                const oldBackground = targetElement.style.backgroundColor; // 元の背景色を保存する。
                
                targetElement.style.outline = '2px solid red';
                targetElement.style.outlineOffset = '-2px';
                
                // iframe内の要素だった場合、背景色を薄黄色にして視覚的に警告する。
                if (isFrame) {
                    targetElement.style.backgroundColor = '#ffffcc';
                }

                // 2秒後に枠線と背景色を元の状態へ復元する。
                setTimeout(function() {
                    targetElement.style.outline = oldOutline;
                    targetElement.style.outlineOffset = oldOutlineOffset;
                    if (isFrame) {
                        targetElement.style.backgroundColor = oldBackground;
                    }
                }, 2000);
            } catch(e) {}
        }

        // デバッグ・追跡用のログオブジェクトを構築する。
        const log = {
            dpr: dpr,
            targetX: targetX,
            targetY: targetY,
            elementTag: targetElement ? targetElement.tagName : null,
            elementId: targetElement ? targetElement.id : null,
            elementName: targetElement ? targetElement.name : null
        };

        if (!targetElement) {
            return JSON.stringify({ error: 'elementFromPoint=null', log: log });
        }

        // セレクタの構築および判定。強固なCSSセレクタが得られなかった場合はXPATHへフォールバックする。
        const rootNode = (targetElement.getRootNode && targetElement.getRootNode()) ? targetElement.getRootNode() : document;
        const isInsideShadow = !!(rootNode && rootNode.host);
        const cssResult = buildCssSelector(targetElement);
        const finalSelector = (cssResult && (isInsideShadow || cssResult.indexOf('#') !== -1 || cssResult.indexOf('[name=') !== -1 || cssResult.indexOf('.') !== -1 || cssResult.indexOf('>') !== -1))
            ? cssResult : 'XPATH:' + buildRobustXPath(targetElement);

        // 要素の絶対座標（iframeオフセットおよびスクロール量加算済）を算出する。
        function getAbsoluteBoundingBox(el) {
            const r = el.getBoundingClientRect();
            let left = r.left;
            let top  = r.top;
            let win  = (el.ownerDocument && el.ownerDocument.defaultView) ? el.ownerDocument.defaultView : window;

            // iframe内部の要素である場合、親フレームの枠座標(frameElement)をトップウィンドウまで再帰的に加算する。
            while (win && win !== window.top) {
                try {
                    const frameEl = win.frameElement;
                    if (!frameEl) break;
                    const frameRect = frameEl.getBoundingClientRect();
                    left += frameRect.left + (frameEl.clientLeft || 0);
                    top  += frameRect.top  + (frameEl.clientTop  || 0);
                    win = win.parent;
                } catch (e) {
                    break;
                }
            }
            const sx = window.scrollX || window.pageXOffset || 0;
            const sy = window.scrollY || window.pageYOffset || 0;
            return {
                x: Math.round(left + sx),
                y: Math.round(top + sy),
                width: Math.round(r.width),
                height: Math.round(r.height)
            };
        }
        const absBox = getAbsoluteBoundingBox(targetElement);

        // 最終的な解析結果をJSONとしてPowerShellへ返却する。
        return JSON.stringify({
            selector: finalSelector,
            outerHtml: rawOuterHtml,
            boundingBox: absBox,
            isInsideFrame: isFrame, // 判定結果を渡す。
            log: log
        });
    } catch (e) {
        return JSON.stringify({ error: e && e.message ? e.message : String(e) });
    }
"@
}

# ------------------------------------------------------------------------------
# --- 物理座標ベースの要素逆引きおよび座標補正 ---
# ルートA： OS物理座標をブラウザ論理座標へ変換し、DOM要素を逆引き・補正する。
function Invoke-BrowserPointReverse {
    param(
        [System.Windows.Point]$ScreenPoint,
        [string]$TargetControlType,
        [string]$CurrentValue
    )

    # 1. スクリーン座標(OS)からクライアント座標(ブラウザ内)への変換： OS物理座標を相対座標へ変換する。
    $clientX = $ScreenPoint.X
    $clientY = $ScreenPoint.Y
    $activeWv = Get-ActiveWebView
    if ($null -ne $activeWv) {
        try {
            $pt = New-Object System.Drawing.Point([int]$ScreenPoint.X, [int]$ScreenPoint.Y)
            $clientPt = $activeWv.PointToClient($pt)
            $clientX = $clientPt.X
            $clientY = $clientPt.Y
        } catch {}
    }
    Write-DebugLog -Message "[PointReverse] Screen(X=$($ScreenPoint.X), Y=$($ScreenPoint.Y)) -> Client(X=$clientX, Y=$clientY)" -Level Info

    # 2. ブラウザ内でのヒットテスト（共通JSロジック）： コアJSロジックを利用して要素を逆引きする。
    # コアJSロジック(Get-CorePointReverseJs)に変換済みのX/Y座標を埋め込んでJSコードを生成する。
    $jsPoint = Get-CorePointReverseJs -ClientX $clientX -ClientY $clientY
    # 生成したJSをブラウザで実行し、JSON結果を取得する。
    $resRaw = Invoke-WebScript -Js $jsPoint
    if (-not $resRaw) { return $null }
    # JSON文字列をPowerShellオブジェクトへ変換する。
    $domData = if ($resRaw -is [string]) { try { $resRaw | ConvertFrom-Json } catch { $null } } else { $resRaw }
    if ($null -eq $domData) { return $null }

    if ($domData.log) {
        Write-DebugLog -Message "[PointReverse] Dpr=$($domData.log.dpr), Target(X=$($domData.log.targetX), Y=$($domData.log.targetY))" -Level Info
        Write-DebugLog -Message "[PointReverse] elementFromPoint => Tag=$($domData.log.elementTag), Id=$($domData.log.elementId), Name=$($domData.log.elementName)" -Level Info
    }

    if ($domData.error) { return $null }

    # 3. 座標補正ロジック： JSで取得した座標はズレが生じやすいため、CDP(DevTools)で事前取得した正確なDOMスナップショットの座標で上書き補正する。
    # ※ iframe内要素はJS側(getAbsoluteBoundingBox)で親フレームの枠オフセットを加算済みのため、子フレーム相対のDOMSnapshotでは上書きしない。
    if (-not $domData.isInsideFrame -and $domData.boundingBox -and $global:DomNodes) {
        $matchedNode = $null
        if ($domData.log) {
            # セレクタで一致しない場合、タグとID・Nameの組み合わせで厳密に同定を試みる。
            $matchedNode = $global:DomNodes | Where-Object {
                $isMatch = $true
                $hasId = -not [string]::IsNullOrEmpty($domData.log.elementId)
                $hasName = -not [string]::IsNullOrEmpty($domData.log.elementName)
            
                # IDもNameも無い場合は確証が得られないため除外（誤爆防止）
                if (-not $hasId -and -not $hasName) { return $false }
            
                # 双方が存在する場合は両方の一致を必須とし(Yahoo路線等の重複ID対策)、
                # 片方のみの場合はその片方の一致を必須とする。
                if ($hasId -and $_.id -ne $domData.log.elementId) { $isMatch = $false }
                if ($hasName -and $_.name -ne $domData.log.elementName) { $isMatch = $false }
           
                return $isMatch
            } | Select-Object -First 1
        }

        # CDP座標による上書き： JS算出のBoundingBoxを、CDPスナップショットのBoundingBoxで上書きする。
        if ($matchedNode -and $matchedNode.boundingBox) {
            Write-DebugLog -Message "[PointReverse] 情報: DOMスナップショット(CDP)の正確なBoundingBoxで座標を補正(同期)します" -Level Info
            $domData.boundingBox = $matchedNode.boundingBox
        }
    }
    Write-DebugLog -Message "[PointReverse] 確定結果: Selector='$($domData.selector)' | 座標(x:$($domData.boundingBox.x), y:$($domData.boundingBox.y))" -Level Info

    # 取得した情報から最終的なPowerShellコード文字列(RPAコマンド)を組み上げて返却する。
    $isFrame = if ($domData.isInsideFrame) { $true } else { $false }
    return (ConvertTo-RpaCommandCode -Selector $domData.selector -ControlType $TargetControlType -CurrentValue $CurrentValue -OuterHtml $domData.outerHtml -BoundingBox $domData.boundingBox -IsInsideFrame $isFrame)
}

# ------------------------------------------------------------------------------
# --- UIAメタデータからのDOM逆引き ---
# ルートB： UIAのテキスト情報をもとにDOM要素を特定する。
function Invoke-UiaDomResolution {
    param(
        [string]$TargetName,
        [string]$TargetControlType,
        [string]$TargetId,
        [string]$TargetHelpText = "",
        [System.Windows.Automation.AutomationElement]$TargetElement,
        [string]$CurrentValue
    )

    # UIA情報をもとに最適なCSSセレクタを算出する。
    $cssSelector = Get-WebSelectorFromUia -UiaName $TargetName -UiaType $TargetControlType -UiaId $TargetId -UiaHelpText $TargetHelpText -UiaElement $TargetElement
    if ([string]::IsNullOrWhiteSpace($cssSelector)) { return $null }

    # Base64エンコードを利用してサニタイズする。
    $selB64 = ConvertTo-JsSafeBase64 -Text $cssSelector

    $scriptDom = @"
        try {
            // Base64をデコードしてセレクタ文字列を復元する。
            const sel = decodeURIComponent(escape(atob('$selB64')));
            // XPATH: から始まる場合はXPath評価、それ以外はquerySelectorを利用して要素を取得する。
            const el = utilFindInFrames(window, function(win) {
                try {
                    return sel.indexOf('XPATH:') === 0
                        ? win.document.evaluate(sel.substring(6), win.document, null, XPathResult.FIRST_ORDERED_NODE_TYPE, null).singleNodeValue
                        : deepQuerySelector(sel, win.document);
                } catch(e) { return null; }
            });
            if(!el) return null;

            // 座標補正： 隠されたInput要素の代わりにLabelの可視座標を抽出する。
            // 取得した要素のBoundingBoxとスタイル情報を取得する。
            let targetForBox = el;
            const rectCheck = el.getBoundingClientRect();
            const elWin = (el.ownerDocument && el.ownerDocument.defaultView) ? el.ownerDocument.defaultView : window;
            const style = elWin.getComputedStyle(el);

            // チェックボックスやラジオボタンなど、実体(Input)が透明化・サイズ0にされて隠されている場合を検知する。
            if (el.tagName === 'INPUT' && (rectCheck.width === 0 || rectCheck.height === 0 || style.opacity === '0' || style.position === 'absolute')) {
                try {
                    // IDが存在する場合、for属性で紐づいているlabel要素を探す。
                    if (el.id) {
                        const escId = (window.DOMUtils && window.DOMUtils.cssEscape) ? window.DOMUtils.cssEscape(el.id) : el.id;
                        const root = (el.getRootNode && el.getRootNode()) ? el.getRootNode() : document;
                        const label = root.querySelector ? root.querySelector('label[for="' + escId + '"]') : null;
                        if (label) targetForBox = label;
                    }
                    // labelが見つからず、かつ親要素がlabelである場合(Inputを内包するLabel)は、親を座標取得の対象とする。
                    if (targetForBox === el && el.parentElement && el.parentElement.tagName === 'LABEL') {
                        targetForBox = el.parentElement;
                    }
                } catch(e) {}
            }

            // 補正された要素から座標を取得し、親iframeオフセットおよびスクロール量を加算して絶対座標とする。
            const rect = targetForBox.getBoundingClientRect();
            let left = rect.left;
            let top  = rect.top;
            let win  = (targetForBox.ownerDocument && targetForBox.ownerDocument.defaultView) ? targetForBox.ownerDocument.defaultView : window;
            while (win && win !== window.top) {
                try {
                    const frameEl = win.frameElement;
                    if (!frameEl) break;
                    const frameRect = frameEl.getBoundingClientRect();
                    left += frameRect.left + (frameEl.clientLeft || 0);
                    top  += frameRect.top  + (frameEl.clientTop  || 0);
                    win = win.parent;
                } catch (e) { break; }
            }
            const sx = window.scrollX || window.pageXOffset || 0;
            const sy = window.scrollY || window.pageYOffset || 0;
            // 外側のHTML構造と座標情報をJSON文字列で返却する。
            return JSON.stringify({
                outerHtml: el.outerHTML || '',
                isInsideFrame: (el.ownerDocument !== document),
                boundingBox: {
                    x: Math.round(left + sx),
                    y: Math.round(top + sy),
                    width: Math.round(rect.width),
                    height: Math.round(rect.height)
                }
            });
        } catch(e) { return null; }
"@

    # 構築したJSを実行し、要素の詳細情報を取得する。
    $resultDom = Invoke-WebScript -Js $scriptDom
    $parsedInfo = if ($resultDom -is [string]) { try { $resultDom | ConvertFrom-Json } catch { $null } } else { $resultDom }

    # 取得情報からHTML文字列とBoundingBoxを取り出す。
    $outHtml = if ($parsedInfo -and $parsedInfo.outerHtml) { $parsedInfo.outerHtml } else { "" }
    $bbox = if ($parsedInfo -and $parsedInfo.boundingBox) { $parsedInfo.boundingBox } else { $null }
    $isFrame = if ($parsedInfo -and $parsedInfo.isInsideFrame) { $true } else { $false }

    # 取得した情報をもとにRPAコマンド文字列を組み上げて返却する。
    return (ConvertTo-RpaCommandCode -Selector $cssSelector -ControlType $TargetControlType -CurrentValue $CurrentValue -OuterHtml $outHtml -BoundingBox $bbox -IsInsideFrame $isFrame)
}

# ------------------------------------------------------------------------------
# --- デスクトップ要素(UIAモード)へのフォールバック ---
# ルートC： ブラウザ以外のネイティブWindowsアプリがターゲットになった場合のコードを生成する。
function Build-FallbackStepCode {
    param(
        [string]$WindowName,
        [string]$TargetName,
        [string]$TargetId = "",
        [string]$ControlType,
        [string]$CurrentValue
    )

    # コントロール種別に応じて発行するUIAアクション(GetText / Input / Click)を決定する。
    $uiaAction = if ($ControlType -eq "Edit") { "Input" } else { "Click" }

    # ネイティブUIA用のコマンド(Invoke-UiaAction)を組み立てる関数を呼び出す。
    $stepCode = Build-RpaStepCode `
        -Action $uiaAction `
        -WindowName $WindowName `
        -TargetName $TargetName `
        -TargetId $TargetId `
        -ActionValue $CurrentValue

    # 文字列ではなく、ハッシュテーブルとして返却する。
    return @{
        command     = $stepCode
        selector    = ""
        value       = $CurrentValue
        outerHtml   = ""
        boundingBox = $null
        isInsideFrame = $false
    }
}

# ------------------------------------------------------------------------------
# --- 最終的なRPAコマンドの組み上げ ---
# ヘルパー： 特定された情報をもとに、VBAから実行可能なRPAコマンド文字列(JSON)を最終出力する。
function ConvertTo-RpaCommandCode {
    param(
        [string]$Selector,
        [string]$ControlType,
        [string]$CurrentValue,
        [string]$OuterHtml,
        [object]$BoundingBox,
        [bool]$IsInsideFrame = $false
    )

    # 文字列内に含まれる特殊文字(`/$)とダブルクォートをエスケープし、改行をスペースにしてVBA側への受け渡しを安全にする。
    $outHtmlSafe = if ($OuterHtml) { ($OuterHtml -replace '`', '``' -replace '\$', '`$' -replace '"', "'" -replace "`r`n|`n|`r", " ") } else { "" }
    # 座標オブジェクト(BoundingBox)を圧縮されたJSON文字列に変換する。
    $bboxStr = if ($BoundingBox) { $BoundingBox | ConvertTo-Json -Compress -Depth 5 } else { "" }
    # 入力値に含まれる特殊文字(`/$)およびダブルクォートをPowerShellのエスケープシーケンスへ置換する。
    $safeValue    = if ($CurrentValue) { $CurrentValue -replace '`', '``' -replace '\$', '`$' -replace '"', '`"' } else { "" }
    $safeSelector = if ($Selector)     { $Selector     -replace '`', '``' -replace '\$', '`$' -replace '"', '`"' } else { "" }
    $safeBboxStr  = if ($bboxStr)      { $bboxStr      -replace '`', '``' -replace '\$', '`$' -replace '"', '`"' } else { "" }

    # コマンド文字列の生成： セレクタがXPath形式かどうかで発行するコマンド(WebXPath系かWeb系か)を分岐させる。
    $cmdStr = ""
    if ($Selector.StartsWith("XPATH:")) {
        $safeXp = $Selector.Substring(6) -replace '`', '``' -replace '\$', '`$' -replace '"', '`"'
        if ($ControlType -eq "Edit") {
            # テキスト入力ボックス(Edit)の場合、入力コマンド(Set-WebXPathTextInput)を発行する。
            $cmdStr = "Set-WebXPathTextInput -XPath `"$safeXp`" -Value `"$safeValue`" -OuterHtml `"$outHtmlSafe`" -BoundingBox `"$safeBboxStr`""
        } else {
            # それ以外はクリックコマンド(Invoke-WebXPathClick)を発行する。
            $cmdStr = "Invoke-WebXPathClick -XPath `"$safeXp`" -OuterHtml `"$outHtmlSafe`" -BoundingBox `"$safeBboxStr`""
        }
    } else {
        if ($ControlType -eq "Edit") {
            # CSSセレクタでのテキスト入力コマンド(Set-WebTextInput)を発行する。
            $cmdStr = "Set-WebTextInput -Selector `"$safeSelector`" -Value `"$safeValue`" -OuterHtml `"$outHtmlSafe`" -BoundingBox `"$safeBboxStr`""
        } else {
            # CSSセレクタでのクリックコマンド(Invoke-WebClick)を発行する。
            $cmdStr = "Invoke-WebClick -Selector `"$safeSelector`" -OuterHtml `"$outHtmlSafe`" -BoundingBox `"$safeBboxStr`""
        }
    }

    # 各要素を綺麗に分割したハッシュテーブルとして返却する。
    return @{
        command       = $cmdStr
        selector      = $Selector
        value         = $CurrentValue
        outerHtml     = $outHtmlSafe
        boundingBox   = $BoundingBox
        isInsideFrame = $IsInsideFrame
    }
}

# ==============================================================================
# --- メインオーケストレーター ---
# 要素情報をもとに、DOM逆引き・UIA照合・フォールバック等のルート分岐を制御する。
# ==============================================================================
function Process-RecordAction {
    param(
        [bool]$UsePointReverse = $false
    )

    $func = $MyInvocation.MyCommand.Name

    try {
        # 1. OSレベルでのUIA要素取得 (対象要素の特定)： ピッカーによる操作対象を特定する。
        $elementInfo = Get-UiaTargetInfoFromCursor
        if (-not $elementInfo) { return $null }

        $targetElement     = $elementInfo.TargetElement
        $stepWindowName    = $elementInfo.WindowName
        $targetName        = $targetElement.Current.Name
        $targetId          = $targetElement.Current.AutomationId
        $targetHelpText    = $targetElement.Current.HelpText
               
        $pName = $targetElement.Current.ControlType.ProgrammaticName
        $targetControlType = if ($pName) { $pName.Replace("ControlType.", "") } else { "Unknown" }

        # 2. UIAから現在の入力値（ValuePattern）を物理的に取得： DOM側で保持されていない値の奪取。
        $currentValue = ""
        $valuePattern = $null
        if ($targetElement.TryGetCurrentPattern([System.Windows.Automation.ValuePattern]::Pattern, [ref]$valuePattern)) {
            $currentValue = $valuePattern.Current.Value -replace "`r`n|`n|`r", " "
        }

        # 対象ウィンドウが本エンジンのRPAブラウザ自身であるかHWNDで厳密判定し、外部Edge/ChromeやOSダイアログへのDOM誤照合を防ぐ。
        $isBrowserWin = $false
        try {
            if ($null -ne $global:BrowserForm -and -not $global:BrowserForm.IsDisposed -and $null -ne $elementInfo.TargetWindow) {
                $isBrowserWin = ([int64]$elementInfo.TargetWindow.Current.NativeWindowHandle -eq $global:BrowserForm.Handle.ToInt64())
            }
        } catch {}
        if (-not $isBrowserWin -and $stepWindowName -match "RPA Browser") {
            $isBrowserWin = $true
        }

        # ルートA： 物理座標からのDOM逆引き。
        if ($UsePointReverse -and $isBrowserWin) {
            # UIA側の誤認識（巨大枠や別要素への吸い寄せ）に引きずられないよう、実際のマウスカーソルの物理座標を直接使用する。
            $cursorPos = [System.Windows.Forms.Cursor]::Position
            $pt = New-Object System.Windows.Point($cursorPos.X, $cursorPos.Y)
            $resObj = Invoke-BrowserPointReverse -ScreenPoint $pt -TargetControlType $targetControlType -CurrentValue $currentValue
            if ($resObj) {
                $resObj.command = "[PointReverse] " + $resObj.command
                return ($resObj | ConvertTo-Json -Compress -Depth 5)
            }
        }

        # ルートB： UIAメタデータからのDOM逆引き。
        if ($isBrowserWin) {
            # ルートA(PointReverse)で未取得またはフォールバックした場合のみ、DOMスナップショットをオンデマンド取得する。
            if (-not $global:DomNodes) {
                $global:DomNodes = Get-DomSnapshotWithBoxModel
            }
            $resObj = Invoke-UiaDomResolution -TargetName $targetName -TargetControlType $targetControlType -TargetId $targetId -TargetHelpText $targetHelpText -TargetElement $targetElement -CurrentValue $currentValue
            if ($resObj) {
                $resObj.command = "[UIA-DOM] " + $resObj.command
                return ($resObj | ConvertTo-Json -Compress -Depth 5)
            }
        }

        # ルートC： デスクトップ要素へのフォールバック。
        $resObj = Build-FallbackStepCode -WindowName $stepWindowName -TargetName $targetName -TargetId $targetId -ControlType $targetControlType -CurrentValue $currentValue
        $resObj.command = "[Desktop-UIA] " + $resObj.command
        return ($resObj | ConvertTo-Json -Compress -Depth 5)

    } catch {
        if ($_.Exception.Message -match "^\[.*?\] \[.*?\]:") { throw $_ }
        throw (New-EngineException -Func $func -Type "内部エラー" -Message "記録アクション生成中にエラーが発生しました" -Details $_.Exception.Message)
    }
}

# ------------------------------------------------------------------------------

# --- 最小単位要素の取得 ---
# 巨大コンテナ(Window等)を除外し、座標から最小単位のUIA要素を取得する。
function Get-UiaElementFromPoint {
    $func = $MyInvocation.MyCommand.Name

    try {
        # STAスレッドの未処理メッセージを消化してから、現在のマウスカーソルのOS物理座標を取得する。
        [System.Windows.Forms.Application]::DoEvents()
        $point = New-Object System.Windows.Point([System.Windows.Forms.Cursor]::Position.X, [System.Windows.Forms.Cursor]::Position.Y)
        $maxRetries = 15
        $waitMs = 200
        $errCount = 0
        $element = $null
        
        # 透明なオーバーレイや描画遅延を考慮し、一定回数リトライしながら要素を取得する。
        for ($retry = 1; $retry -le $maxRetries; $retry++) {
            try {
                # 指定座標にある最前面のUIA要素を取得する。
                $element = [System.Windows.Automation.AutomationElement]::FromPoint($point)
            } catch {
                $errCount++
                if ($errCount -ge 2) { throw }
                [System.Windows.Forms.Application]::DoEvents()
                Start-Sleep -Milliseconds $waitMs
                continue
            }
            # 取得した要素が操作対象として不適切な巨大コンテナ(Document, Pane, Window)でないか判定する。
            if ($null -ne $element -and
                $element.Current.ControlType -ne [System.Windows.Automation.ControlType]::Document -and
                $element.Current.ControlType -ne [System.Windows.Automation.ControlType]::Pane -and
                $element.Current.ControlType -ne [System.Windows.Automation.ControlType]::Window -and
                $element.Current.AutomationId -ne "__next") {
                
                return $element
            }
            [System.Windows.Forms.Application]::DoEvents()
            Start-Sleep -Milliseconds $waitMs
        }
        return $element
    } catch {
        throw (New-EngineException -Func $func -Type "UIAエラー" -Message "座標からのUIA要素取得に失敗しました" -Details $_.Exception.Message)
    }
}

# --- 所属ウィンドウの特定 ---
# 要素の親階層を遡り、所属するウィンドウのUIA要素を特定する。
function Get-UiaWindowFromElement {
    param( [System.Windows.Automation.AutomationElement]$TargetElement )

    $func = $MyInvocation.MyCommand.Name

    try {
        # UIAのTreeWalkerを初期化し、コントロールとビューのみを対象としてツリーを探索可能にする。
        $walker = [System.Windows.Automation.TreeWalker]::ControlViewWalker
        $current = $TargetElement
        # 要素がnullになるか、タイプがWindow(ウィンドウそのもの)に到達するまでループする。
        while ($null -ne $current -and $current.Current.ControlType -ne [System.Windows.Automation.ControlType]::Window) {
            # ひとつ上の親要素へ移動する。
            $current = $walker.GetParent($current)
        }
        return $current
    } catch {
        throw (New-EngineException -Func $func -Type "UIAエラー" -Message "親ウィンドウの特定に失敗しました" -Details $_.Exception.Message)
    }
}

# --- ウィンドウタイトルの正規化 ---
# ブラウザ特有の動的文字、ページ数等の揺れを吸収・正規化する。
function Format-UiaWindowName {
    param( [string]$RawWindowName )

    if ([string]::IsNullOrWhiteSpace($RawWindowName)) { return "" }
    return $RawWindowName `
        -replace "\s*および他\s*\d+\s*ページ.*$", "" `
        -replace "\s*-\s*(個人|仕事|InPrivate)(?=\s*-).*$", "" `
        -replace "\s*-[^-]+$", ""
}

# --- ターゲット要素のヒューリスティック探索 ---
# 直上の親要素も含めたスコアリング評価を行い、最適なUIA要素を探索する。
function Get-UiaTargetInfoFromCursor {
    $func = $MyInvocation.MyCommand.Name

    try {
        $targetElement = Get-UiaElementFromPoint
        if (-not $targetElement) { return $null }

        $walker = [System.Windows.Automation.TreeWalker]::ControlViewWalker
        $current = $targetElement

        # Window にぶつかるまで親を遡り(最大20階層)、最もRPA操作に適した要素を評価する。
        $bestCandidate = $null
        $bestScore = -1
        $depth = 0

        # 無限ループ防止のため最大20階層まで親を遡るループを実行する。
        while ($null -ne $current -and $depth -lt 20) {
            # 現在評価中の要素のプロパティを取得する。
            $name = $current.Current.Name
            $id   = $current.Current.AutomationId
            $type = $current.Current.ControlType.ProgrammaticName.Replace("ControlType.","")

            # 巨大なコンテナ要素(Window, Document, Pane)に到達した場合は探索を打ち切る。
            if ($current.Current.ControlType -eq [System.Windows.Automation.ControlType]::Window -or
                $current.Current.ControlType -eq [System.Windows.Automation.ControlType]::Document -or
                $current.Current.ControlType -eq [System.Windows.Automation.ControlType]::Pane -or
                $id -eq "__next") {
                break
            }

            $score = 0
            # NameやAutomationIdが存在すれば、セレクタとしての信頼性が高いため加点する。
            if (-not [string]::IsNullOrWhiteSpace($name)) { $score += 50 }
            if (-not [string]::IsNullOrWhiteSpace($id))   { $score += 40 }
            
            # 入力・操作系のコントロールタイプは優遇する。
            if ($type -in @("Edit","ComboBox","Button","Hyperlink","CheckBox","RadioButton")) {
                $score += 30
            }
            # 深すぎる階層は減点する（より直下の子要素を優先する）。
            $score -= ($depth * 2)

            # スコアがこれまでの最高値を上回ったら、候補を更新する。
            if ($score -gt $bestScore) {
                $bestScore = $score
                $bestCandidate = $current
            }
            # 次のループに向けて親要素へ移動し、階層カウンタを進める。
            $current = $walker.GetParent($current)
            $depth++
        }

        if ($bestCandidate) {
            $targetElement = $bestCandidate
        }

        $targetWindow = Get-UiaWindowFromElement -TargetElement $targetElement
        $windowName = if ($targetWindow) { Format-UiaWindowName -RawWindowName $targetWindow.Current.Name } else { "" }

        return @{
            TargetElement = $targetElement;
            TargetWindow  = $targetWindow;
            WindowName    = $windowName
        }
    } catch {
        throw (New-EngineException -Func $func -Type "UIAエラー" -Message "UIA探索中にエラー" -Details $_.Exception.Message)
    }
}

# --- 実行コマンド文字列の組み立て ---
# デスクトップUIA用の実行コマンド文字列(Invoke-UiaAction)を組み立てる。
function Build-RpaStepCode {
    param(
        [string]$Action,
        [string]$WindowName,
        [string]$TargetName,
        [string]$TargetId = "",
        [string]$ActionValue = ""
    )

    $func = $MyInvocation.MyCommand.Name

    try {
        # 文字列内のダブルクォートをエスケープ： VBAやPSで安全に実行するため処理する。
        $safeActionValue = if ($ActionValue) { $ActionValue -replace '`', '``' -replace '\$', '`$' -replace '"', '`"' } else { "" }
        $safeTargetName  = if ($TargetName)  { $TargetName  -replace '`', '``' -replace '\$', '`$' -replace '"', '`"' } else { "" }
        $safeWindowName  = if ($WindowName)  { $WindowName  -replace '`', '``' -replace '\$', '`$' -replace '"', '`"' } else { "" }
        $safeTargetId    = if ($TargetId)    { $TargetId    -replace '`', '``' -replace '\$', '`$' -replace '"', '`"' } else { "" }

        $idParam  = if (-not [string]::IsNullOrWhiteSpace($safeTargetId)) { " -AutomationId `"$safeTargetId`"" } else { "" }
        $winNote  = if (-not [string]::IsNullOrWhiteSpace($safeWindowName)) { " (Window: $safeWindowName)" } else { "" }

        if ($Action -in @("GetName", "GetText", "GetValue")) {
            # 取得アクションの場合、Invoke-UiaAction (GetText) 用の実行コマンド文字列を組み立てる。
            return "Invoke-UiaAction -Action `"GetText`" -Name `"$safeTargetName`"$idParam -TimeoutSec 10$winNote"
        } elseif ($Action -eq "Input") {
            # 入力アクションの場合、Value付きの Invoke-UiaAction コマンド文字列を組み立てる。
            return "Invoke-UiaAction -Action `"Input`" -Name `"$safeTargetName`"$idParam -Value `"$safeActionValue`" -TimeoutSec 10$winNote"
        } else {
            # クリックなどの標準アクションの場合、そのまま実行用コマンドを組み立てて返却する。
            return "Invoke-UiaAction -Action `"$Action`" -Name `"$safeTargetName`"$idParam -TimeoutSec 10$winNote"
        }
    } catch {
        throw (New-EngineException -Func $func -Type "内部エラー" -Message "ステップコードの生成に失敗しました" -Details $_.Exception.Message)
    }
}

# ==============================================================================
# --- 指定座標からの要素取得検証 ---
# 指定座標からの要素取得を検証する（VBAエントリーポイント・テスト用）。
# ==============================================================================
function Test-WebPointReverse {
    param (
        [int]$ClientX,
        [int]$ClientY
    )

    $func = $MyInvocation.MyCommand.Name
    Write-DebugLog -Message "================================================================================" -Level Info
    Write-DebugLog -Message "[$func] TEST座標: Client(X=$ClientX, Y=$ClientY)" -Level Info

    try {
        # 共通JSロジックを呼び出す。
        $jsPoint = Get-CorePointReverseJs -ClientX $ClientX -ClientY $ClientY

        # 手動ピッカーと同じ安全な関数(Invoke-WebScript)を使用してJSを実行する。
        $resRaw = Invoke-WebScript -Js $jsPoint
        Write-DebugLog -Message "[$func] 解析結果: $resRaw" -Level Info
        
        return $resRaw

    } catch {
        throw (New-EngineException -Func $func -Type "JSエラー" -Message "テスト用JSの評価中にエラーが発生しました" -Details $_.Exception.Message)
    }
}
