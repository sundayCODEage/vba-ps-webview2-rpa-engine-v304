# ------------------------------------------------------------------------------
<#
  [専用拡張モジュール]： 複合UI制御・一括フォーム入力・複数ページテーブル抽出・関数オーバーライト機構を定義する。
  業務システム特有の難所UI（2層構造和暦日付・ダミーボタン・readonlyペア要素）の突破に加え、
  複数項目の一括高速入力やページ送りテーブルの自動結合など、実務特化の応用拡張機能を提供する。
#>
# ------------------------------------------------------------------------------
<#
   =============================================================================
   [1. 専用拡張コマンド（複合UI・業務応用操作）]
   - Set-WebIpkDateInput       : 2層構造の和暦日付コンポーネント（dsp_表示用 + hidden送信用）への入力・確定
   - Set-WebPairedInput        : 表示用要素と送信用hidden要素のペア更新および仮想DOM（React/Vue等）のState同期
   - Set-WebFormBatch          : 複数フォーム項目（2層日付・readonly・Select・Checkbox含む）の一括高速入力
   - Export-WebPagedTableToCsv : 次ページボタンの自動クリックによる複数ページWebテーブルの一括結合・CSV出力
   - Invoke-WebIpkFuncClick    : フォーカス受け要素を経由したファンクションボタン（#FUNCxx）のクリック

■ [2. ドットソース・オーバーライト検証用ラッパー関数] ※テスト用コード
   - Set-WebTextInput_Custom   : #dsp_ 要素検知時に Set-WebIpkDateInput へ自動委譲する拡張ラッパー
   - Invoke-WebClick_Custom    : #HJ-SET-FOCUSFUNCTION / #FUNC 要素検知時に Invoke-WebIpkFuncClick へ自動委譲する拡張ラッパー
   =============================================================================
#>

# --- IPK 2層構造日付入力 ---
# 2層構造の和暦日付コンポーネント（DateTag：dsp_表示用 + hidden送信用）へ7桁和暦を入力し確定させる。
function Set-WebIpkDateInput {
    param (
        [Parameter(Mandatory=$true)][string]$Selector,
        [Parameter(Mandatory=$true)][AllowEmptyString()][string]$Value,
        [string]$DisplayValue = "",
        [int]$TimeoutSec = $global:CONFIG.DefaultTimeoutSec
    )

    $func = $MyInvocation.MyCommand.Name

    # セレクタの正規化： CSSエスケープや接頭辞（#, dsp_）を除去してベース項目名を抽出する。
    $cleanName = ($Selector -replace '\\(.)', '$1').TrimStart('#')
    if ($cleanName.StartsWith("dsp_")) {
        $cleanName = $cleanName.Substring(4)
    }
    $dspId   = "dsp_$cleanName"
    $hidName = $cleanName

    # 和暦表示文字列の自動生成： DisplayValue省略時、7桁和暦（GYYMMDD）から表示文字列を算出する。
    $dispVal = $DisplayValue
    if ([string]::IsNullOrEmpty($dispVal) -and $Value -match '^([1-5])(\d{2})(\d{2})(\d{2})$') {
        $gengoMap = @{
            "5" = "令和"
            "4" = "平成"
            "3" = "昭和"
            "2" = "大正"
            "1" = "明治"
        }
        $dispVal = "{0}{1}年{2}月{3}日" -f $gengoMap[$Matches[1]], $Matches[2], $Matches[3], $Matches[4]
    }

    # JS埋め込み用パラメータのBase64化： 構文破壊を防ぐためUTF-8 Base64へ変換する。
    $dspIdB64   = ConvertTo-JsSafeBase64 -Text $dspId
    $hidNameB64 = ConvertTo-JsSafeBase64 -Text $hidName
    $val7B64    = ConvertTo-JsSafeBase64 -Text $Value
    $dispB64    = ConvertTo-JsSafeBase64 -Text $dispVal

    $jsCode = @"
return (function() {
    const fromB64 = (s) => s ? decodeURIComponent(escape(window.atob(s))) : '';
    const dspId   = fromB64('$dspIdB64');
    const hidName = fromB64('$hidNameB64');
    const val7    = fromB64('$val7B64');
    const dispStr = fromB64('$dispB64');

    // トップ画面および同一オリジンframe/iframe内を再帰探索する。
    function findIpkElements(doc) {
        let dspEl = doc.getElementById(dspId);
        let hidEl = null;
        const inputs = doc.getElementsByTagName('input');
        for (let i = 0; i < inputs.length; i++) {
            if (inputs[i].type === 'hidden' && (inputs[i].name === hidName || inputs[i].id === hidName)) {
                hidEl = inputs[i];
                break;
            }
        }
        if (!hidEl && dspEl && dspEl.nextElementSibling && dspEl.nextElementSibling.type === 'hidden') {
            hidEl = dspEl.nextElementSibling;
        }
        if (dspEl || hidEl) {
            return { dsp: dspEl, hid: hidEl, win: doc.defaultView || window };
        }
        const frames = doc.querySelectorAll('iframe, frame');
        for (let i = 0; i < frames.length; i++) {
            try {
                const subDoc = frames[i].contentDocument || (frames[i].contentWindow && frames[i].contentWindow.document);
                if (subDoc) {
                    const found = findIpkElements(subDoc);
                    if (found) return found;
                }
            } catch (e) {}
        }
        return null;
    }

    const target = findIpkElements(document);
    if (!target || (!target.dsp && !target.hid)) {
        return JSON.stringify({ status: 'NOT_FOUND', dspId: dspId });
    }

    const dsp = target.dsp;
    const hid = target.hid;
    const win = target.win;

    if (dsp) {
        // フォーカス処理の発火： ネイティブfocusを優先し、未変換時のみcustomOnFocusを呼び出す。
        try {
            dsp.focus();
            if ((!hid || dsp.value !== hid.value) && win.DateTag && typeof win.DateTag.customOnFocus === 'function') {
                win.DateTag.customOnFocus(dsp);
            } else if ((!hid || dsp.value !== hid.value) && typeof dsp.onfocus === 'function') {
                dsp.onfocus.call(dsp, new win.FocusEvent('focus'));
            }
            if (win.DateTag && typeof win.DateTag.customOnMouseup === 'function') {
                win.DateTag.customOnMouseup(dsp);
            }
        } catch (e) {}

        // 7桁和暦数値の設定： 入力値をセットし各種変更イベントを発火させる。
        dsp.value = val7;
        dsp.dispatchEvent(new win.Event('input',  { bubbles: true }));
        dsp.dispatchEvent(new win.Event('change', { bubbles: true }));

        // フォーカスアウト処理の発火： ネイティブblurを優先し、7桁のまま未変換の場合のみcustomOnblurを呼び出す。
        try {
            dsp.blur();
            if (dsp.value === val7) {
                const blurEvt = new win.FocusEvent('blur', { bubbles: false, cancelable: true });
                if (win.DateTag && typeof win.DateTag.customOnblur === 'function') {
                    win.DateTag.customOnblur(blurEvt, dsp, '#FFE6ED');
                } else if (typeof dsp.onblur === 'function') {
                    dsp.onblur.call(dsp, blurEvt);
                }
            }
        } catch (e) {}

        // 表示値・orgvalue・missdate属性の同期： 非アクティブ時でも表示値と保持属性を一致させる。
        if (dispStr !== '') {
            dsp.value = dispStr;
            dsp.setAttribute('orgvalue', dispStr);
        } else {
            dsp.setAttribute('orgvalue', dsp.value);
        }
        if (dsp.hasAttribute('missdate')) {
            dsp.setAttribute('missdate', 'false');
        }
    }

    // 送信用hidden要素の更新： サーバー送信用の実データ値を更新する。
    if (hid) {
        hid.value = val7;
    }

    return JSON.stringify({
        status:   'OK',
        dspValue: dsp ? dsp.value : '',
        orgValue: dsp ? dsp.getAttribute('orgvalue') : '',
        hidName:  hid ? (hid.name || hid.id) : '(none)',
        hidValue: hid ? hid.value : ''
    });
})();
"@

    $state = @{ Result = "" }

    # 要素出現および更新完了をポーリング待機する。
    Wait-Condition -TimeoutSec $TimeoutSec -TimeoutMessage "対象の日付要素が見つかりませんでした (dspId=$dspId)" -CallerFunc $func -ConditionBlock {
        $rawRes = try { Invoke-WebScript -Js $jsCode } catch { $null }
        if (-not [string]::IsNullOrEmpty($rawRes)) {
            try {
                $parsed = $rawRes | ConvertFrom-Json
                if ($parsed.status -eq "OK") {
                    $state.Result = $rawRes
                    Write-DebugLog -Message "[$func] 成功: dsp='$($parsed.dspValue)' (org='$($parsed.orgValue)'), hidden($($parsed.hidName))='$($parsed.hidValue)'" -Level Success
                    return $true
                }
            } catch {}
        }
        return $false
    } | Out-Null

    return $state.Result
}

# --- 汎用ペア要素入力 ---
# 表示用要素と送信用hidden要素のペア更新、およびReact/Vue等の仮想DOM State更新を一括実行する。
function Set-WebPairedInput {
    param (
        [Parameter(Mandatory=$true)][string]$Selector,
        [Parameter(Mandatory=$true)][AllowEmptyString()][string]$Value,
        [string]$DisplayValue = "",
        [string]$HiddenSelector = "",
        [Alias("ForceReadonly")][string]$ForceReadonlyFlg = "true",
        [int]$TimeoutSec = $global:CONFIG.DefaultTimeoutSec
    )

    $func = $MyInvocation.MyCommand.Name

    # 真偽値フラグの変換： 文字列引数をBooleanへ変換し、JS埋め込み用の真偽値文字列を生成する。
    $forceRo = try { [System.Convert]::ToBoolean($ForceReadonlyFlg) } catch { $true }
    $forceRoJs = if ($forceRo) { "true" } else { "false" }

    # JS埋め込み用パラメータのBase64化： 各引数をUTF-8 Base64へ変換する。
    $selB64    = ConvertTo-JsSafeBase64 -Text $Selector
    $hidSelB64 = ConvertTo-JsSafeBase64 -Text $HiddenSelector
    $valB64    = ConvertTo-JsSafeBase64 -Text $Value
    $dispB64   = ConvertTo-JsSafeBase64 -Text $DisplayValue

    $jsCode = @"
return (function() {
    const fromB64 = (s) => s ? decodeURIComponent(escape(window.atob(s))) : '';
    const sel     = fromB64('$selB64');
    const hidSel  = fromB64('$hidSelB64');
    const rawVal  = fromB64('$valB64');
    const dispVal = fromB64('$dispB64');
    const forceRo = $forceRoJs;

    // Shadow DOMおよび同一オリジンframe/iframeを透過して要素を探索する。
    function findEl(doc, query) {
        if (!query) return null;
        try {
            if (doc.defaultView && typeof doc.defaultView.deepQuerySelector === 'function') {
                const el = doc.defaultView.deepQuerySelector(query, doc);
                if (el) return el;
            }
            const direct = doc.querySelector(query);
            if (direct) return direct;
        } catch (e) {}

        const frames = doc.querySelectorAll('iframe, frame');
        for (let i = 0; i < frames.length; i++) {
            try {
                const subDoc = frames[i].contentDocument || (frames[i].contentWindow && frames[i].contentWindow.document);
                if (subDoc) {
                    const found = findEl(subDoc, query);
                    if (found) return found;
                }
            } catch (e) {}
        }
        return null;
    }

    const dsp = findEl(document, sel);
    if (!dsp) {
        return JSON.stringify({ status: 'NOT_FOUND', selector: sel });
    }

    const win = (dsp.ownerDocument || document).defaultView || window;

    // 送信用hidden要素の特定： 明示指定時は自動フォールバックせず厳密一致とし、無関係なhidden要素の誤上書きを防ぐ。
    let hid = null;
    if (hidSel) {
        hid = findEl(document, hidSel);
        if (!hid) {
            return JSON.stringify({ status: 'HIDDEN_NOT_FOUND', hiddenSelector: hidSel });
        }
    } else {
        if (dsp.nextElementSibling && dsp.nextElementSibling.type === 'hidden') {
            hid = dsp.nextElementSibling;
        } else if (dsp.parentElement) {
            hid = dsp.parentElement.querySelector('input[type="hidden"]');
        }
    }

    // 仮想DOM（React/Vue等）のStateトラッカーを反応させるためプロトタイプのネイティブセッターを呼び出す。
    function setNativeValue(el, val) {
        try {
            const desc1 = Object.getOwnPropertyDescriptor(el, 'value');
            const desc2 = Object.getOwnPropertyDescriptor(Object.getPrototypeOf(el), 'value');
            const setter = desc1 ? desc1.set : null;
            const protoSetter = desc2 ? desc2.set : null;
            if (setter && setter !== protoSetter && protoSetter) {
                protoSetter.call(el, val);
            } else if (setter) {
                setter.call(el, val);
            } else {
                el.value = val;
            }
        } catch (e) {
            el.value = val;
        }
    }

    // readonly属性の一時解除： カレンダー入力欄等の書き込み制限を一時的に解除する。
    const wasRo = dsp.readOnly;
    if (forceRo && wasRo) {
        dsp.readOnly = false;
    }

    // フォーカス・値変更・フォーカスアウトの一連のイベントを発火させる。
    try {
        dsp.focus();
        dsp.dispatchEvent(new win.FocusEvent('focus', { bubbles: false }));
    } catch (e) {}

    setNativeValue(dsp, rawVal);
    dsp.dispatchEvent(new win.Event('input',  { bubbles: true }));
    dsp.dispatchEvent(new win.Event('change', { bubbles: true }));

    try {
        dsp.blur();
        dsp.dispatchEvent(new win.FocusEvent('blur', { bubbles: false }));
    } catch (e) {}

    // 表示用文字列と保持属性の同期： DisplayValue指定時は表示値とorgvalue等を更新する。
    if (dispVal !== '') {
        setNativeValue(dsp, dispVal);
        if (dsp.hasAttribute('orgvalue')) {
            dsp.setAttribute('orgvalue', dispVal);
        }
        if (dsp.hasAttribute('data-old-value')) {
            dsp.setAttribute('data-old-value', dispVal);
        }
    }

    if (forceRo && wasRo) {
        dsp.readOnly = true;
    }

    // ペアとなる送信用hidden要素の値を更新する。
    if (hid) {
        setNativeValue(hid, rawVal);
        hid.dispatchEvent(new win.Event('change', { bubbles: true }));
    }

    return JSON.stringify({
        status:   'OK',
        dspValue: dsp.value,
        orgValue: dsp.getAttribute('orgvalue') || '',
        hidName:  hid ? (hid.name || hid.id) : '(none)',
        hidValue: hid ? hid.value : ''
    });
})();
"@

    $state = @{ Result = ""; LastStatus = "" }

    # 要素出現および更新完了をポーリング待機する。
    try {
        Wait-Condition -TimeoutSec $TimeoutSec -TimeoutMessage "対象要素が見つかりませんでした (Selector=$Selector)" -CallerFunc $func -ConditionBlock {
            $rawRes = try { Invoke-WebScript -Js $jsCode } catch { $null }
            if (-not [string]::IsNullOrEmpty($rawRes)) {
                try {
                    $parsed = $rawRes | ConvertFrom-Json
                    $state.LastStatus = [string]$parsed.status
                    if ($parsed.status -eq "OK") {
                        $state.Result = $rawRes
                        Write-DebugLog -Message "[$func] 成功: dsp='$($parsed.dspValue)', hidden($($parsed.hidName))='$($parsed.hidValue)'" -Level Success
                        return $true
                    }
                } catch {}
            }
            return $false
        } | Out-Null
    } catch {
        if ($_.Exception.Message -match "^\[$func\] \[Timeout\]:" -and $state.LastStatus -eq "HIDDEN_NOT_FOUND") {
            throw (New-EngineException -Func $func -Type "Timeout" -Message "指定された送信用hidden要素が見つかりませんでした" -Details "HiddenSelector=$HiddenSelector")
        }
        throw $_
    }
    return $state.Result
}

# --- 複数フォーム項目の一括高速入力 ---
# JSON形式で渡された複数項目のセレクタと値のペアを解析し、1回のJS実行で一括入力およびイベント発火を行う。
function Set-WebFormBatch {
    param (
        [Parameter(Mandatory=$true)][string]$FieldsJson,
        [Alias("ForceReadonly")][string]$ForceReadonlyFlg = "true",
        [int]$TimeoutSec = $global:CONFIG.DefaultTimeoutSec
    )

    $func = $MyInvocation.MyCommand.Name

    # 真偽値フラグの変換： 文字列引数をBooleanへ変換し、JS埋め込み用の真偽値文字列を生成する。
    $forceRo = try { [System.Convert]::ToBoolean($ForceReadonlyFlg) } catch { $true }
    $forceRoJs = if ($forceRo) { "true" } else { "false" }

    # JS埋め込み用パラメータのBase64化： 構文破壊を防ぐためUTF-8 Base64へ変換する。
    $jsonB64 = ConvertTo-JsSafeBase64 -Text $FieldsJson

    $jsCode = @"
return (function() {
    const fromB64 = (s) => s ? decodeURIComponent(escape(window.atob(s))) : '';
    const rawJson = fromB64('$jsonB64');
    const forceRo = $forceRoJs;

    let parsedInput = null;
    try {
        parsedInput = JSON.parse(rawJson);
    } catch (e) {
        try {
            // CSSエスケープ用の単一バックスラッシュ(\~ 等)のみを保護付きで二重エスケープへ補正して再パースする。
            const safeJson = rawJson.replace(/\\(["\\/bfnrtu])|\\/g, function(m, g1) {
                return g1 ? m : '\\\\';
            });
            parsedInput = JSON.parse(safeJson);
        } catch (e2) {
            return JSON.stringify({ status: 'JSON_ERROR', message: e2.message });
        }
    }

    // 入力データの正規化： 配列形式と連想配列(オブジェクト)形式の双方を { selector, value } の配列へ統一する。
    const items = [];
    if (Array.isArray(parsedInput)) {
        for (let i = 0; i < parsedInput.length; i++) {
            const it = parsedInput[i];
            if (it && (it.Selector || it.selector)) {
                const rawVal = (it.Value !== undefined) ? it.Value : it.value;
                items.push({
                    selector: String(it.Selector || it.selector),
                    value:    (rawVal !== undefined && rawVal !== null) ? String(rawVal) : ''
                });
            }
        }
    } else if (parsedInput && typeof parsedInput === 'object') {
        const keys = Object.keys(parsedInput);
        for (let i = 0; i < keys.length; i++) {
            const k = keys[i];
            items.push({
                selector: k,
                value:    (parsedInput[k] !== undefined && parsedInput[k] !== null) ? String(parsedInput[k]) : ''
            });
        }
    }

    if (items.length === 0) {
        return JSON.stringify({ status: 'EMPTY_ITEMS', message: '入力対象項目が空です' });
    }

    // Shadow DOMおよび同一オリジンframe/iframeを透過して要素を探索する。
    function findEl(doc, query) {
        if (!query) return null;
        try {
            if (doc.defaultView && typeof doc.defaultView.deepQuerySelector === 'function') {
                const el = doc.defaultView.deepQuerySelector(query, doc);
                if (el) return el;
            }
            const direct = doc.querySelector(query);
            if (direct) return direct;
        } catch (e) {}

        // CSSエスケープされたチルダ(\~)等を含むID指定のフォールバック探索を行う。
        if (query.charAt(0) === '#') {
            const rawId = query.substring(1).replace(/\\(.)/g, '$1');
            const byId  = doc.getElementById(rawId);
            if (byId) return byId;
        }

        const frames = doc.querySelectorAll('iframe, frame');
        for (let i = 0; i < frames.length; i++) {
            try {
                const subDoc = frames[i].contentDocument || (frames[i].contentWindow && frames[i].contentWindow.document);
                if (subDoc) {
                    const found = findEl(subDoc, query);
                    if (found) return found;
                }
            } catch (e) {}
        }
        return null;
    }

    // 仮想DOM（React/Vue等）のStateトラッカーを反応させるためプロトタイプのネイティブセッターを呼び出す。
    function setNativeValue(el, val) {
        try {
            const desc1 = Object.getOwnPropertyDescriptor(el, 'value');
            const desc2 = Object.getOwnPropertyDescriptor(Object.getPrototypeOf(el), 'value');
            const setter = desc1 ? desc1.set : null;
            const protoSetter = desc2 ? desc2.set : null;
            if (setter && setter !== protoSetter && protoSetter) {
                protoSetter.call(el, val);
            } else if (setter) {
                setter.call(el, val);
            } else {
                el.value = val;
            }
        } catch (e) {
            el.value = val;
        }
    }

    // 7桁和暦（GYYMMDD）から和暦表示文字列（令和YY年MM月DD日等）を算出する。
    function formatWareki7(val7) {
        const m = String(val7).match(/^([1-5])(\d{2})(\d{2})(\d{2})$/);
        if (!m) return '';
        const gMap = { '5': '令和', '4': '平成', '3': '昭和', '2': '大正', '1': '明治' };
        return gMap[m[1]] + m[2] + '年' + m[3] + '月' + m[4] + '日';
    }

    const results = [];
    let updatedCount = 0;

    // パス1： 途中入力によるイベント多重発火を防ぐため、事前に全対象要素およびselect選択肢の存在を一括確認する。
    const resolvedTargets = [];
    for (let i = 0; i < items.length; i++) {
        const sel = items[i].selector;
        const val = items[i].value;
        const el  = findEl(document, sel);
        if (!el) {
            return JSON.stringify({ status: 'NOT_FOUND', missingSelector: sel });
        }
        if ((el.tagName || '').toLowerCase() === 'select' && el.options && !Array.from(el.options).some(o => o.value === val)) {
            return JSON.stringify({ status: 'OPTION_NOT_FOUND', selector: sel, value: val });
        }
        resolvedTargets.push({ selector: sel, value: val, el: el });
    }

    // パス2： 全要素の存在確定後に一括入力およびイベント発火を実行する。
    for (let i = 0; i < resolvedTargets.length; i++) {
        const sel = resolvedTargets[i].selector;
        const val = resolvedTargets[i].value;
        const el  = resolvedTargets[i].el;

        const doc = el.ownerDocument || document;
        const win = doc.defaultView || window;
        const tag = (el.tagName || '').toLowerCase();
        const type = (el.type || '').toLowerCase();
        const idStr = el.id || '';

        // パターン1： 2層構造和暦日付コンポーネント（#dsp_）の入力とhidden同期を行う。
        if (idStr.indexOf('dsp_') === 0 || /^#?dsp_/.test(sel)) {
            const hidName = idStr ? idStr.replace(/^dsp_/, '') : sel.replace(/^#?dsp_/, '').replace(/\\(.)/g, '$1');
            let hid = null;
            const inputs = doc.getElementsByTagName('input');
            for (let k = 0; k < inputs.length; k++) {
                if (inputs[k].type === 'hidden' && (inputs[k].name === hidName || inputs[k].id === hidName)) {
                    hid = inputs[k];
                    break;
                }
            }
            if (!hid && el.nextElementSibling && el.nextElementSibling.type === 'hidden') {
                hid = el.nextElementSibling;
            }

            const wasRo = el.readOnly;
            if (forceRo && wasRo) el.readOnly = false;

            try {
                el.focus();
                if ((!hid || el.value !== hid.value) && win.DateTag && typeof win.DateTag.customOnFocus === 'function') {
                    win.DateTag.customOnFocus(el);
                } else if ((!hid || el.value !== hid.value) && typeof el.onfocus === 'function') {
                    el.onfocus.call(el, new win.FocusEvent('focus'));
                }
            } catch (e) {}

            setNativeValue(el, val);
            el.dispatchEvent(new win.Event('input', { bubbles: true }));

            try {
                el.blur();
                if (el.value === val) {
                    const blurEvt = new win.FocusEvent('blur', { bubbles: false, cancelable: true });
                    if (win.DateTag && typeof win.DateTag.customOnblur === 'function') {
                        win.DateTag.customOnblur(blurEvt, el, '#FFE6ED');
                    } else if (typeof el.onblur === 'function') {
                        el.onblur.call(el, blurEvt);
                    }
                }
            } catch (e) {}

            const dispStr = formatWareki7(val);
            if (dispStr !== '') {
                setNativeValue(el, dispStr);
                el.setAttribute('orgvalue', dispStr);
            } else if (el.hasAttribute('orgvalue')) {
                el.setAttribute('orgvalue', el.value);
            }
            if (el.hasAttribute('missdate')) {
                el.setAttribute('missdate', 'false');
            }
            if (forceRo && wasRo) el.readOnly = true;
            if (hid) {
                setNativeValue(hid, val);
                hid.dispatchEvent(new win.Event('change', { bubbles: true }));
            }
            // 和暦表示文字列およびhidden値の確定後にchangeイベントを発火させる。
            el.dispatchEvent(new win.Event('change', { bubbles: true }));

            updatedCount++;
            results.push({ selector: sel, value: el.value, hiddenValue: hid ? hid.value : '' });
            continue;
        }

        // パターン2： チェックボックスまたはラジオボタンの状態変更を行う。
        if (tag === 'input' && (type === 'checkbox' || type === 'radio')) {
            const targetState = /^(true|1|on|checked)$/i.test(val);
            if (el.checked !== targetState) {
                el.click();
                if (el.checked !== targetState) {
                    el.checked = targetState;
                    el.dispatchEvent(new win.Event('change', { bubbles: true }));
                }
            }
            updatedCount++;
            results.push({ selector: sel, value: String(el.checked) });
            continue;
        }

        // パターン3： ドロップダウン（select）の選択変更を行う。
        if (tag === 'select') {
            el.focus();
            el.value = val;
            el.dispatchEvent(new win.Event('change', { bubbles: true }));
            el.blur();
            updatedCount++;
            results.push({ selector: sel, value: el.value });
            continue;
        }

        // パターン4： 標準テキスト入力欄・テキストエリア・readonlyペア要素の更新を行う。
        const wasRo = el.readOnly;
        if (forceRo && wasRo) el.readOnly = false;

        el.focus();
        setNativeValue(el, val);
        el.dispatchEvent(new win.Event('input',  { bubbles: true }));
        el.dispatchEvent(new win.Event('change', { bubbles: true }));
        el.blur();

        if (forceRo && wasRo) el.readOnly = true;

        if (el.nextElementSibling && el.nextElementSibling.type === 'hidden') {
            setNativeValue(el.nextElementSibling, val);
            el.nextElementSibling.dispatchEvent(new win.Event('change', { bubbles: true }));
        }

        updatedCount++;
        results.push({ selector: sel, value: el.value });
    }

    return JSON.stringify({
        status:  'OK',
        total:   items.length,
        updated: updatedCount,
        details: results
    });
})();
"@
    $state = @{ Result = ""; LastMissingSel = ""; LastMissingOption = "" }

    # 全対象要素の出現および一括更新完了をポーリング待機する。
    try {
        Wait-Condition -TimeoutSec $TimeoutSec -TimeoutMessage "一括入力対象の要素が見つかりませんでした" -CallerFunc $func -ConditionBlock {
            $rawRes = try { Invoke-WebScript -Js $jsCode } catch { $null }
            if (-not [string]::IsNullOrEmpty($rawRes)) {
                try {
                    $parsed = $rawRes | ConvertFrom-Json
                    if ($parsed.status -eq "OK") {
                        $state.Result = $rawRes
                        Write-DebugLog -Message "[$func] 成功: 全 $($parsed.updated)/$($parsed.total) 項目を一括入力しました。" -Level Success
                        return $true
                    } elseif ($parsed.status -eq "NOT_FOUND") {
                        $state.LastMissingSel = $parsed.missingSelector
                        $state.LastMissingOption = ""
                    } elseif ($parsed.status -eq "OPTION_NOT_FOUND") {
                        $state.LastMissingOption = "$($parsed.selector) / Value='$($parsed.value)'"
                        $state.LastMissingSel = ""
                    } elseif ($parsed.status -eq "JSON_ERROR" -or $parsed.status -eq "EMPTY_ITEMS") {
                        throw (New-EngineException -Func $func -Type "引数エラー" -Message "FieldsJsonの解析に失敗しました" -Details $parsed.message)
                    }
                } catch {
                    if ($_.Exception.Message -match "^\[.*?\] \[.*?\]:") { throw $_ }
                }
            }
            return $false
        } | Out-Null
    } catch {
        if ($_.Exception.Message -match "^\[$func\] \[Timeout\]:") {
            if (-not [string]::IsNullOrEmpty($state.LastMissingOption)) {
                throw (New-EngineException -Func $func -Type "Timeout" -Message "ドロップダウンリストに指定された選択肢(Value)が出現しませんでした" -Details $state.LastMissingOption)
            }
            if (-not [string]::IsNullOrEmpty($state.LastMissingSel)) {
                throw (New-EngineException -Func $func -Type "Timeout" -Message "一括入力対象の要素が見つかりませんでした" -Details $state.LastMissingSel)
            }
        }
        throw $_
    }

    return $state.Result
}

# --- 複数ページWebテーブルの自動ページめくり＆一括結合抽出 ---
# 次ページボタンを自動クリックしながら複数ページのテーブルを抽出し、見出し行の重複を除いて単一のCSVおよびVBA配列文字列へ結合する。
function Export-WebPagedTableToCsv {
    param (
        [Parameter(Mandatory=$true)][string]$Selector,
        [Parameter(Mandatory=$true)][string]$NextButtonSelector,
        [string]$FileName = "WebPagedTable.csv",
        [int]$MaxPages = 50,
        [int]$WaitAfterClickMs = 300,
        [Alias("ExpandMergedCells")][string]$ExpandMergedCellsFlg = "false",
        [int]$TimeoutSec = $global:CONFIG.DefaultTimeoutSec
    )

    $func = $MyInvocation.MyCommand.Name

    # 1ページ目のテーブルが出現するまで待機する。
    Wait-WebElement -Selector $Selector -TimeoutSec $TimeoutSec | Out-Null

    $expandBool  = try { [System.Convert]::ToBoolean($ExpandMergedCellsFlg) } catch { $false }
    $expandJsStr = $expandBool.ToString().ToLower()
    $selB64      = ConvertTo-JsSafeBase64 -Text $Selector
    $nextBtnNorm = if ($NextButtonSelector.StartsWith("XPATH:") -and (Get-Command -Name "Normalize-XPath" -ErrorAction SilentlyContinue)) {
        "XPATH:" + (Normalize-XPath -XPath $NextButtonSelector.Substring(6))
    } else { $NextButtonSelector }
    $nextBtnB64  = ConvertTo-JsSafeBase64 -Text $nextBtnNorm

    # 現在のページからテーブルのCSV行配列とVBA行配列を抽出するJSコードを定義する。
    $jsExtractPage = @"
return (function() {
    const sel = decodeURIComponent(escape(atob('$selB64')));
    const expandMerged = $expandJsStr;

    const table = utilFindInFrames(window, function(win) {
        try { return deepQuerySelector(sel, win.document) || null; }
        catch(e) { return null; }
    });
    if (!table) return JSON.stringify({ status: 'NOT_FOUND' });

    const rows = Array.from(table.rows);
    if (rows.length === 0) return JSON.stringify({ status: 'EMPTY_TABLE' });

    // <thead>内の行数（見出し行数）を特定する（<thead>不在時は先頭行に<th>がある場合のみ1行を見出しとみなす）。
    const hasHeadTh = rows[0] && rows[0].querySelector && rows[0].querySelector('th') !== null;
    const headerRowCount = (table.tHead && table.tHead.rows && table.tHead.rows.length > 0)
        ? table.tHead.rows.length
        : (hasHeadTh ? 1 : 0);

    function extractCellVal(cell, useImgFallback) {
        const text = (cell.innerText || '').trim().replace(/\r?\n|\r/g, ' ');
        if (text !== '' || !useImgFallback) return text;
        const img = cell.querySelector('img');
        if (img && img.src) {
            const parts = img.src.split('/');
            return parts[parts.length - 1];
        }
        return '';
    }

    function buildMatrix(useImgFallback) {
        const grid = [];
        for (let r = 0; r < rows.length; r++) {
            if (!grid[r]) grid[r] = [];
            const cells = Array.from(rows[r].cells);
            let cIdx = 0;
            for (let c = 0; c < cells.length; c++) {
                while (grid[r][cIdx] !== undefined) { cIdx++; }
                const cell = cells[c];
                const val = extractCellVal(cell, useImgFallback);
                const rSpan = expandMerged ? (cell.rowSpan || 1) : 1;
                const cSpan = expandMerged ? (cell.colSpan || 1) : 1;
                for (let rs = 0; rs < rSpan; rs++) {
                    for (let cs = 0; cs < cSpan; cs++) {
                        if (!grid[r + rs]) grid[r + rs] = [];
                        grid[r + rs][cIdx + cs] = val;
                    }
                }
                cIdx += cSpan;
            }
        }
        return grid;
    }

    const csvGrid = buildMatrix(false);
    const csvRows = csvGrid.map(rowArr => {
        return rowArr.map(val => {
            const safeVal = (val !== undefined && val !== null) ? String(val) : '';
            return '"' + safeVal.replace(/"/g, '""') + '"';
        }).join(',');
    });

    const vbaGrid = buildMatrix(true);
    const vbaRows = vbaGrid.map(rowArr => {
        return rowArr.map(val => {
            return (val !== undefined && val !== null) ? String(val) : '';
        }).join('<T>');
    });

    return JSON.stringify({
        status:         'OK',
        headerRowCount: headerRowCount,
        csvRows:        csvRows,
        vbaRows:        vbaRows,
        signature:      vbaRows.slice(headerRowCount).join('<R>')
    });
})();
"@

    # 次へボタンの有効性判定およびクリックを行うJSコードを定義する。
    $jsClickNext = @"
return (function() {
    const nextSel = decodeURIComponent(escape(atob('$nextBtnB64')));

    const btn = utilFindInFrames(window, function(win) {
        try {
            if (nextSel.indexOf('XPATH:') === 0) {
                return win.document.evaluate(nextSel.substring(6), win.document, null, XPathResult.FIRST_ORDERED_NODE_TYPE, null).singleNodeValue;
            }
            return deepQuerySelector(nextSel, win.document);
        } catch(e) { return null; }
    });

    if (!btn) return 'NO_BUTTON';

    // 非表示判定を行う。
    if (window.DOMUtils && typeof window.DOMUtils.isVisible === 'function') {
        if (!window.DOMUtils.isVisible(btn, { silent: true })) return 'HIDDEN';
    }

    // disabled属性・aria-disabled属性・親要素含むdisabledクラスによる終端判定を行う。
    if (btn.disabled === true) return 'DISABLED';
    const ariaDis = (btn.getAttribute && btn.getAttribute('aria-disabled')) || '';
    if (ariaDis.toLowerCase() === 'true' || btn.hasAttribute('disabled')) return 'DISABLED';

    const cls = ((btn.className && typeof btn.className === 'string') ? btn.className : '') + ' ' +
                ((btn.parentElement && typeof btn.parentElement.className === 'string') ? btn.parentElement.className : '');
    if (/(?:^|\s)(disabled|is-disabled|inactive|is-end|page-end)(?:\s|$)/i.test(cls)) return 'DISABLED';

    btn.scrollIntoView({ block: 'center', inline: 'center' });
    btn.click();
    return 'CLICKED';
})();
"@

    $allCsvRows = New-Object System.Collections.Generic.List[string]
    $allVbaRows = New-Object System.Collections.Generic.List[string]
    $prevSignature = $null
    $pageCount = 0
    $reachedEnd = $false

    while ($pageCount -lt $MaxPages) {
        $pageCount++
        $pageObj = $null

        # 2ページ目以降は非同期描画の完了を待つため、テーブル内容が前ページから変化するまでポーリングを行う。
        $swPage = [System.Diagnostics.Stopwatch]::StartNew()
        while ($swPage.Elapsed.TotalSeconds -lt $TimeoutSec) {
            $rawPage = try { Invoke-WebScript -Js $jsExtractPage -Retries 1 } catch { $null }
            $pageObj = if (-not [string]::IsNullOrEmpty($rawPage)) { try { ConvertFrom-JsonSafe -Json $rawPage } catch { $null } } else { $null }

            if ($null -ne $pageObj -and $pageObj.status -eq "OK") {
                if ($null -eq $prevSignature -or $pageObj.signature -ne $prevSignature) {
                    break
                }
            }
            [System.Windows.Forms.Application]::DoEvents()
            Start-Sleep -Milliseconds 150
        }

        if ($null -eq $pageObj -or $pageObj.status -ne "OK") {
            if ($pageCount -eq 1) {
                throw (New-EngineException -Func $func -Type "未発見" -Message "指定されたテーブルが見つからないか空です" -Details $Selector)
            }
            break
        }

        # ポーリング待機後も直前ページとデータ行が完全一致する場合は、最終ページ到達とみなしてループを終了する。
        if ($null -ne $prevSignature -and $pageObj.signature -eq $prevSignature) {
            Write-DebugLog -Message "[$func] 情報: データ行の変化がないため最終ページと判定しました (Page=$pageCount)" -Level Info
            $reachedEnd = $true
            break
        }
        $prevSignature = $pageObj.signature

        # 1ページ目は見出し行を含めて全行を追加し、2ページ目以降は見出し行をスキップしてデータ行のみを追加する。
        $startIdx = if ($pageCount -eq 1) { 0 } else { [int]$pageObj.headerRowCount }
        # <thead>/<th>が無い業務テーブルで先頭行が見出しの<td>行である場合も、1ページ目先頭行と完全一致すれば重複除外する。
        if ($pageCount -gt 1 -and $startIdx -eq 0 -and $allVbaRows.Count -gt 0 -and $pageObj.vbaRows.Count -gt 0) {
            if ([string]$pageObj.vbaRows[0] -eq $allVbaRows[0]) { $startIdx = 1 }
        }
        for ($i = $startIdx; $i -lt $pageObj.csvRows.Count; $i++) {
            $allCsvRows.Add([string]$pageObj.csvRows[$i])
            $allVbaRows.Add([string]$pageObj.vbaRows[$i])
        }

        Write-DebugLog -Message "[$func] ページ $pageCount 抽出完了 (累積行数: $($allVbaRows.Count))" -Level Info
        # 最大ページ数上限に達した場合は、不要な次ページクリックおよび待機を行わずに終了する。
        if ($pageCount -ge $MaxPages) { break }

        # 次へボタンの状態を確認し、有効であればクリックして次ページへ進む。
        $nextState = Invoke-WebScript -Js $jsClickNext
        if ($nextState -ne "CLICKED") {
            Write-DebugLog -Message "[$func] 情報: 次ページボタン終端検知 ($nextState) により全 $pageCount ページで完了しました。" -Level Success
            $reachedEnd = $true
            break
        }

        # ページ送り後の非同期通信（Ajax/Fetch）および描画安定を待機する。
        [System.Windows.Forms.Application]::DoEvents()
        Start-Sleep -Milliseconds $WaitAfterClickMs
        if (Get-Command -Name "Wait-WebNetworkIdle" -ErrorAction SilentlyContinue) {
            try { Wait-WebNetworkIdle -IdleTimeMs 300 -TimeoutSec $TimeoutSec | Out-Null } catch {}
        }
    }

    if (-not $reachedEnd -and $pageCount -ge $MaxPages) {
        Write-DebugLog -Message "[$func] 警告: 最大ページ数上限 (MaxPages=$MaxPages) に到達したため抽出を終了しました。" -Level Warning
    }

    # ファイル名が指定されている場合はUTF-8でCSVファイルを保存する。
    if (-not [string]::IsNullOrEmpty($FileName) -and $null -ne $global:LogDir -and (Test-Path $global:LogDir)) {
        try {
            $savePath = Join-Path $global:LogDir $FileName
            $csvContent = $allCsvRows -join "`r`n"
            $csvContent | Out-File -LiteralPath $savePath -Encoding UTF8 -Force -ErrorAction Stop
            Write-DebugLog -Message "[$func] CSV保存完了: $savePath" -Level Info
        } catch {
            throw (New-EngineException -Func $func -Type "ファイルエラー" -Message "複数ページテーブルのCSV保存に失敗しました" -Details $_.Exception.Message)
        }
    }

    return ($allVbaRows -join "<R>")
}

# --- IPK ファンクションボタンクリック ---
# フォーカス受けボタン（#HJ-SET-FOCUSFUNCTIONxx）へフォーカスを移動し、前項目のblurを確定させてから親要素（#FUNCxx）をクリックする。
function Invoke-WebIpkFuncClick {
    param (
        [int]$FuncNumber = 0,
        [string]$Selector = "",
        [int]$TimeoutSec = $global:CONFIG.DefaultTimeoutSec
    )

    $func = $MyInvocation.MyCommand.Name

    if ($FuncNumber -le 0 -and [string]::IsNullOrWhiteSpace($Selector)) {
        throw (New-EngineException -Func $func -Type "引数エラー" -Message "FuncNumber または Selector のいずれかを指定してください")
    }

    # 対象IDの決定： FuncNumberまたはSelector（#HJ-SET-FOCUSFUNCTION11等も含む）から番号を抽出する。
    $numPart = if ($FuncNumber -gt 0) {
        "$FuncNumber"
    } elseif ($Selector -match '(?:HJ-SET-FOCUSFUNCTION|FUNC)(\d+)') {
        $Matches[1]
    } else {
        $Selector -replace '[^0-9]', ''
    }
    $funcId  = if (-not [string]::IsNullOrEmpty($numPart)) { "FUNC$numPart" } else { $Selector.TrimStart('#') }
    $focusId = "HJ-SET-FOCUSFUNCTION$numPart"

    Write-DebugLog -Message "[$func] 実行: FuncId='#$funcId', FocusId='#$focusId'" -Level Info

    $funcIdB64  = ConvertTo-JsSafeBase64 -Text $funcId
    $focusIdB64 = ConvertTo-JsSafeBase64 -Text $focusId

    $jsCode = @"
return (function() {
    const fromB64 = (s) => s ? decodeURIComponent(escape(window.atob(s))) : '';
    const funcId  = fromB64('$funcIdB64');
    const focusId = fromB64('$focusIdB64');

    // トップ画面および同一オリジンframe/iframe内を再帰探索する。
    function findInDoc(doc) {
        const fEl = doc.getElementById(funcId);
        if (fEl) {
            return {
                funcEl:   fEl,
                focusBtn: doc.getElementById(focusId),
                doc:      doc
            };
        }
        const frames = doc.querySelectorAll('iframe, frame');
        for (let i = 0; i < frames.length; i++) {
            try {
                const subDoc = frames[i].contentDocument || (frames[i].contentWindow && frames[i].contentWindow.document);
                if (subDoc) {
                    const found = findInDoc(subDoc);
                    if (found) return found;
                }
            } catch (e) {}
        }
        return null;
    }

    const target = findInDoc(document);
    if (!target || !target.funcEl) return 'NOT_FOUND';

    // 直前に入力していた項目のonblurを確実に発火させるため、フォーカス受けボタンへフォーカスを移す。
    try {
        if (target.focusBtn) {
            target.focusBtn.focus();
        } else if (target.doc.activeElement && typeof target.doc.activeElement.blur === 'function') {
            target.doc.activeElement.blur();
        }
    } catch (e) {}

    // onclickイベントを持つ親要素をクリックする。
    target.funcEl.click();
    return 'OK';
})();
"@

    Wait-Condition -TimeoutSec $TimeoutSec -TimeoutMessage "対象のファンクション要素 (#$funcId) が見つかりませんでした" -CallerFunc $func -ConditionBlock {
        $res = try { Invoke-WebScript -Js $jsCode } catch { $null }
        return ($res -eq "OK")
    } | Out-Null

    return "OK"
}

# ==============================================================================
# [ドットソースによる既存関数のオーバーライト機構（比較テスト＆手動切替対応）]
# ==============================================================================

# 標準モジュール（Lib-WebAction2）の元関数を別名で退避する。
if ((Test-Path Function:\Set-WebTextInput) -and -not (Test-Path Function:\Original_Set-WebTextInput)) {
    Copy-Item Function:\Set-WebTextInput Function:\Original_Set-WebTextInput
}
if ((Test-Path Function:\Invoke-WebClick) -and -not (Test-Path Function:\Original_Invoke-WebClick)) {
    Copy-Item Function:\Invoke-WebClick Function:\Original_Invoke-WebClick
}

# --- オーバーライト検証用テキスト入力 ---
# ※ 手動オーバーライト確認時は、関数名末尾の「_Custom」を削除して「Set-WebTextInput」とする。
function Set-WebTextInput_Custom {
    param (
        [Parameter(Mandatory=$true)][string]$Selector,
        [Parameter(Mandatory=$true)][AllowEmptyString()][string]$Value,
        [string]$OuterHtml = "",
        [string]$BoundingBox = "",
        [int]$TimeoutSec = $global:CONFIG.DefaultTimeoutSec
    )

    # セレクタが #dsp_ を含む2層構造項目であれば、自動的にカスタム日付入力へルーティングする。
    if ($Selector -match '^#?dsp_') {
        Write-DebugLog -Message "[OverwriteRouting] #dsp_ 要素を検知したため Set-WebIpkDateInput へ自動委譲します ($Selector)" -Level Info
        return Set-WebIpkDateInput -Selector $Selector -Value $Value -TimeoutSec $TimeoutSec
    }

    # 通常要素の場合は退避した標準の Set-WebTextInput をそのまま実行する。
    return Original_Set-WebTextInput @PSBoundParameters
}

# --- オーバーライト検証用クリック ---
# ※ 手動オーバーライト確認時は、関数名末尾の「_Custom」を削除して「Invoke-WebClick」とする。
function Invoke-WebClick_Custom {
    param (
        [Parameter(Mandatory=$true)][string]$Selector,
        [string]$OuterHtml = "",
        [string]$BoundingBox = "",
        [int]$TimeoutSec = $global:CONFIG.DefaultTimeoutSec
    )

    # ピッカーが取得した #HJ-SET-FOCUSFUNCTIONxx または #FUNCxx であれば、Invoke-WebIpkFuncClick へ自動委譲する。
    if ($Selector -match '^#?(HJ-SET-FOCUSFUNCTION|FUNC)\d+$') {
        Write-DebugLog -Message "[OverwriteRouting] ファンクション要素を検知したため Invoke-WebIpkFuncClick へ自動委譲します ($Selector)" -Level Info
        return Invoke-WebIpkFuncClick -Selector $Selector -TimeoutSec $TimeoutSec
    }

    # 通常要素の場合は退避した標準の Invoke-WebClick をそのまま実行する。
    return Original_Invoke-WebClick @PSBoundParameters
}
