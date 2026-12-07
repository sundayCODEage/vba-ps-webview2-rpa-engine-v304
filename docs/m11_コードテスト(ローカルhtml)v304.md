<h4 align="center">コードテスト（ローカルHTMLでのテスト 利用） v304</h4>

<p align="right">
  更新日: 2026年11月29日<br>
  作成者: System beginner & AI Collaborator (Gemini)
</p>

#### 🧪 sandbox（_ローカルHTML_）

RPA開発でよく遭遇する「ナゼかクリックできない？」「ナゼ終わるまで待ってくれないの？」といった挙動を再現したローカルHTML群です。

<details>
  <summary>&emsp;🔍 <i> <b>sandbox Screens: </b> ローカルHTMLテスト画面 ( 01 ～ 08 )</i></summary>

  ![プレビュー画像](/docs/screenshot/sandboxT1_01-08_cropped.png)

</details>

ローカルHTML（`sandbox` 配下 01 ～ 08）および一部公開サイトに対し、VBA（`Mod_TestRun_sandboxローカル.bas`）から各コンポーネントを呼び出し、その動作速度と安定性をミリ秒単位で実測・評価します。

* **[T1] 基礎操作と待機 :** <sub>XPath / CSS / CDP での操作比較、要素存在確認・属性取得、および非同期通信（ローディングスピナー）の出現/消滅待機。</sub>
* **[T2-1] 疑似バッチ監視 :** <sub>業務システム特有の「操作不可マスク（グレーアウト）」の解除待機、標準ダイアログ（`alert`）の自動応答、およびF4検索によるステータスポーリング制御。</sub>
* **[T2-2] ポップアップ制御 :** <sub>親画面から子画面（別窓）を仮想タブとして捕獲（List-Tabs確認）し、選択後に自ら閉じた際（window.close）の親画面への自動フォーカス復帰。</sub>
* **[T2-3] PDF裏側取得 :** <sub>`<embed>` 表示されたPDFビューアに対し、UI操作に頼らず Fetch API を用いてセッションを維持したまま高速サイレント保存。</sub>
* **[T2-4] Robust DOM :** <sub>レスポンシブ特有の「裏側に隠れた非表示メニュー」を回避し、画面に見えている要素だけを狙撃する可視性判定と全デバッグ証跡の一括出力。</sub>

<details>
  <summary>&emsp;✅ <i><b>VBA: </b> テストシナリオ選択 (Mod_TestRun_sandboxローカル.bas)</i></summary>

```vba
    prompt = "パートを選んでください：" & vbCrLf & _
            "1.【T1】  基礎・汎用コンポーネント動作テスト" & vbCrLf & _
            "2.【T2-1】(SYS)：バッチ処理監視＆ポーリング制御" & vbCrLf & _
            "3.【T2-2】親画面⇒ポップアップ子画面 制御" & vbCrLf & _
            "4.【T2-3】Fetch APIによるPDFサイレントダウンロード" & vbCrLf & _
            "5.【T2-4】(Robust)デバッグ証跡出力＆曖昧テキスト解析"
    ans = InputBox(prompt, "テストパート選択")
```
</details>

_（1. マクロファイルを開く。）_<br>
&emsp;2. `Mod_TestRun_sandboxローカル` モジュール内の Test_Run0_Sandbox マクロを実行。<br>
&emsp;3. ダイアログが表示されるので、実行したいテストパートの番号を入力すると操作テストが開始されます。

---

&emsp; 👉 [総合テスト・関数一覧表（ローカルHTMLでのテスト）v304](/docs/m03_Engine(%E9%96%A2%E6%95%B0TEST)%E3%83%AD%E3%83%BC%E3%82%AB%E3%83%ABv304.md)&emsp;↗️ (docs/)

---

#### 【T1】 基礎操作と待機 (TEST_Part_T10)
**1. DOM操作：** / (テストコード 1/4) <br>
画面: `01_basic_form.html`<br>
全く同じフォーム要素に対して、「パターンA：XPath指定」「パターンB：CSSセレクタ指定（要素存在確認 Test-WebElement・属性取得 Get-WebAttribute・チェックボックス制御 Set-WebCheckbox 含む）」、そしてエンジン起動パラメータ `useCdpPort=9222` を活かした「パターンC：CDP経由のJS/物理イベント実行」という3つのアプローチで検証します。

| <sub>操作対象</sub> | <sub>パターンA: XPath指定例</sub> | <sub>パターンB: CSSセレクタ指定例</sub> | <sub>パターンC: CDP / Native指定例</sub> |
| :--- | :--- | :--- | :--- |
| <sub>事前確認・属性取得</sub> | <sub>―</sub> | <sub>Test-WebElement / Get-WebAttribute (`#txtInput`)</sub> | <sub>Invoke-CdpCommand (`Browser.getVersion`)</sub> |
| <sub>テキスト入力</sub> | <sub>Set-WebXPathTextInput (`//input[@id='txtInput']`)</sub> | <sub>Set-WebTextInput (`#txtInput`)</sub> | <sub>Set-CdpNativeTextInput (`#txtInput`)</sub> |
| <sub>ドロップダウン</sub> | <sub>Select-WebDropdown (`#selDept`)</sub> | <sub>Select-WebDropdown (`#selDept`)</sub> | <sub>―</sub> |
| <sub>チェックボックス</sub> | <sub>Invoke-WebXPathClick (`//input[@id='chkAgree']`)</sub> | <sub>Set-WebCheckbox (`#chkAgree`, `State:=False`)</sub> | <sub>―</sub> |
| <sub>ボタンクリック</sub> | <sub>Invoke-WebXPathClick (`//button[@id='btnApply']`)</sub> | <sub>Invoke-WebClick (`#btnApply`)</sub> | <sub>Invoke-CdpNativeClick (`#btnApply`)</sub> |

**2. ページロード待機：** / (テストコード 2/4)<br>
画面: `02_async_load.html`<br>

Wait-WebPageLoad と Wait-WebDocumentReady の2つの待機命令で、ミリ秒単位のベンチマークを測定します。

```vba
' --- 親ドキュメントの読み込み完了のみを高速待機 (子iframe再帰待機なし) ---
rpaEngine.RunAction "Wait-WebDocumentReady"

' --- 画像・全リソース・同一オリジンiframe完了を含めて完全待機 (467.25 ms) ---
rpaEngine.RunAction "Wait-WebPageLoad"
```

_※ 注意：<sub>PC負荷やキャッシュ状態により、Wait-WebPageLoad と Wait-WebDocumentReady の所要時間が前後する場合があります。</sub>_<br>

💡 _使い分けの技術基準_
| <sub>待機コマンド</sub> | <sub>平均所要時間</sub> | <sub>判定基準</sub> | <sub>最適な利用シーン</sub> |
| :--- | :--- | :--- | :--- |
| <sub>Wait-WebDocumentReady</sub> | <sub>~150 ms</sub> | <sub>親ドキュメントの `document.readyState === 'complete'`</sub> | <sub>高速処理、背景通信で「無限ロード」が発生する画面、`file://`＋iframe画面</sub> |
| <sub>Wait-WebPageLoad</sub> | <sub>~470 ms</sub> | <sub>全フレームcomplete＋300ms安定待機</sub> | <sub>【原則デフォルト】 画面描画の完了を確実に保証したい遷移時</sub> |

**非同期UI：** Webシステムで多用される「処理中に回るスピナー（ローディング表示）」の消滅待機 Wait-WebElementInvisible を実装し、画面表示の「出現」だけでなく「非表示（消滅）」までポーリング監視することで、処理完了前の空振りクリック事故を防止します。

```text
[処理開始ボタン押下]
        ↓
 [ #loadingSpinner 出現 ] ──► Wait-WebElementInvisible で非表示化を監視 (消滅待機)
        ↓
 [ #asyncResult 出現 ]    ──► Wait-WebXPathElement で要素出現を検出 (可視化待機)
```

**3. テーブル抽出 と `file://` プロトコルの iframe セキュリティ制限** / (テストコード 3/4)<br>
画面: `03_table_data.html`<br>

* **テーブル抽出 (Export-WebTableToCsv):**<br>
HTML上の `<table id="sampleTable">` を2次元データとしてパースします。引数に `FileName=""`（空文字）を指定することでディスク出力をスキップし、データをメモリ上に直接文字列（`<R>` / `<T>` 区切り）として保持できます（パターンA）。また、ファイル名を指定すれば `Logs` フォルダ配下にUTF-8のCSVファイルとして直接出力されます（パターンB：約140〜170 ms）。

> [!NOTE]
> _ローカル環境（`file://`）での外部 iframe 制限事項_<br>
> Chromiumの厳格な Same-Origin Policy（同一生成元ポリシー）により、ローカルファイル同士の外部ファイル `iframe` アクセスは `Origin: null` と判定され、JavaScriptからのアクセスがブラウザ通信層でブロックされます。<br>
> ※本番のWebシステム（`http://` / `https://`）や `srcdoc` フレームではこの制限は発生しません。本テストでは直後に公開テストサイト `https://the-internet.herokuapp.com/iframe` へ遷移し、Wait-WebElementInFrame と Invoke-WebClickInFrame の正常動作（`body#tinymce` の検出・クリック）を検証しています。

```vba
' 公開Webサイト(https://)での iframe 内の要素操作
rpaEngine.RunAction "Wait-WebElementInFrame", CreateParams( _
    "FrameSelector", "#mce_0_ifr", _
    "ElementSelector", "body#tinymce", _
    "TimeoutSec", 15)

rpaEngine.RunAction "Invoke-WebClickInFrame", CreateParams( _
    "FrameSelector", "#mce_0_ifr", _
    "ElementSelector", "body#tinymce")
```

**4. サイレントダウンロード** / (テストコード 4/4)<br>
画面: `04_file_download.html`<br>

* **サイレントダウンロード (Enable-SilentDownload ＆ Wait-FileDownload):**<br>
  WebView2の `DownloadStarting` イベントを制御してOSの「名前を付けて保存」ダイアログを抑止します。指定パスへ直接CSVを保存し、一時ファイル（`.crdownload`）の消滅と排他ロック解除をミリ秒単位で検出します。

**5. 実行ログ（イミディエイトウィンドウ出力結果）**<br>
```text
==========================================================
【T1】基礎・汎用コンポーネント動作テスト
==========================================================
 >> [** 1/4 **] 01_basic_form.html テスト開始...
 ◆ [URL]: file:///.../sandbox/01_basic_form.html
 ◆ [Title]: 01. 標準フォーム操作テスト画面
 >> [パターン:A] XPathによる一連の操作を実行...
 ◆ [XPath結果] 画面反映テキスト: GEMINI 太郎 / 財政課 / 同意あり
 >> [パターン:B] CSSセレクタによる一連の操作（上書き実行）...
 ◆ [存在確認] #txtInput IsExist: True
 ◆ [属性取得] #txtInput placeholder: 名前を入力してください
 ◆ [状態取得] #chkAgree checked状態: '' (空文字=OFF)
 ◆ [CSS結果] 画面反映テキスト: GEMINI 花子 / 総務課 / 同意なし
 >> [パターン:C] JSネイティブ実行およびCDPネイティブ操作...
 ◆ [CDP結果] 画面反映テキスト: GEMINI 三郎 (CDP) / 総務課 / 同意なし

 >> [** 2/4 **] 02_async_load.html テスト開始...
 ◆ 計測/Wait-WebDocumentReady (TimeMs) : 139.64 ms (DOM解析完了)
 ◆ 計測/Wait-WebPageLoad (TimeMs) : 508.49 ms (全リソースロード完了)
 >> ローディング表示の消滅(Wait-WebElementInvisible)を監視中...
 ◆ [成功] ローカルスピナーの非表示(Invisible)を確認しました
 ◆ [成功] 非同期結果要素の出現(Visible)を確認しました

 >> [** 3/4 **] 03_table_data.html テスト開始...
 ◆ [成功:パターンA] メモリ抽出完了 (総行数: 4 行)
 ◆ テーブル出力所要時間: 168.18 ミリ秒
 ◆ [成功:パターンB] CSVファイル直接出力完了 (Logsフォルダ内: Ch1_ExportedTable.csv)
 >> 公開Webサイト(https://)での iframe 明示操作検証...
 ◆ [Wait-WebElementInFrame] iframe内のエディタ要素(body#tinymce)出現を確認
 ◆ [Invoke-WebClickInFrame] iframe内のエディタ本体クリックを実行しました

 >> [** 4/4 **] 04_file_download.html テスト開始...
 ◆ 計測/DL所要時間 (TimeMs) : 879.66 ミリ秒
 ◆ 保存/SilentDownload (C:\...\RPA_Downloads\Ch1_DownloadTest.csv)
```

---
#### 【T2-1】 業務バッチ処理のポーリング監視 ＆ マスク解除待機 (05_business_batch)
基幹Webシステムでは、処理実行中に画面全体をグレーアウトする「オペレーションマスク（操作遮断画面）」や完了通知の `alert` ダイアログが発生します。

```text
 [Enable-WebDialogHandler 設定 (一括自動モード時)]
        ↓
 [F11: バッチ起動 (Invoke-WebIpkFuncClick)] ──► [#opmask 出現] ──► Wait-WebScreenUnlock (マスク解除)
        ↓                                                              ↓
 [alert 自動応答 ＆ Get-WebDialogText 取得]    ◄─────────────────────────┘
        ↓
   ┌───────────────────────────────────────────────────────────────┐
   │   Do Until (2秒間隔ポーリング)                                 │
   │     F4検索実行 ──► #opmask 消滅待機 ──► テーブルメモリ抽出       │
   │     最上段(最新処理)が「正常終了(帳票○)」になるまでループ         │
   └───────────────────────────────────────────────────────────────┘
```

💡 _**実装のポイント**_
* **標準ダイアログの自動応答:** 一括実行モード（`isFlag1 = True`）では Enable-WebDialogHandler により、バッチ起動時の `alert` を画面停止ゼロで自動応答し、Get-WebDialogText で通知本文を取得します。
* **マスク消滅の確実な捕捉:** XPath指定の Wait-WebXPathElementDisappear と、セレクタ不要で巨大オーバーレイを検知する Wait-WebScreenUnlock の双方に対応しています。
* **メモリ内高速パース:** Export-WebTableToCsv を `FileName=""` で実行し、戻り値の文字列（`<R>` / `<T>` 区切り）から最新行のステータス変化を判定します。

```text
==========================================================
【T2-1】（業務システム）：バッチ処理監視 ＆ ポーリング制御
==========================================================
 >> [自動応答モード(isFlag1=True)] Enable-WebDialogHandler を設定します...
 >> F11: バッチ処理を起動します（拡張関数 Invoke-WebIpkFuncClick）...
 ◆ [自動応答Alert取得]: 【システム通知】バッチ処理（受付番号: 100011）を正常に起動しました。...
 >> 検索1回目（処理中ステータスの確認）...
 -> [F4検索結果] 行数: 3 | 処理番号RAW: 100011 | 状態: × -> 判定値: 100011
 ◆ [1回目判定結果] 処理番号: 100011 (まだ処理中)
 >> 検索2回目（バッチ完了まで2秒間隔でポーリング監視）...
 -> [F4検索結果] 行数: 3 | 処理番号RAW: 100011 | 状態: ○ -> 判定値: 1000011
 ◆ [バッチ完了] 処理番号: 100011 のバッチ処理が正常終了しました。
```

| <sub>検証項目</sub> | <sub>実行コマンド・ログ出力</sub> | <sub>動作・判定基準</sub> |
| :--- | :--- | :--- |
| <sub>F11: バッチ起動・マスク解除</sub> | <sub>Invoke-WebIpkFuncClick / Wait-WebScreenUnlock</sub> | <sub>ファンクションボタン（`#FUNC11`）のクリックと1秒間の画面マスク消滅を自動検知。</sub> |
| <sub>標準ダイアログ自動応答</sub> | <sub>Enable-WebDialogHandler / Get-WebDialogText</sub> | <sub>バッチ起動通知の `alert` を自動承認し、通知メッセージを正確に取得。</sub> |
| <sub>検索1回目（処理中）</sub> | <sub>状態: × → 判定値: 100011</sub> | <sub>最新処理行（最上段）を取得し、未完了状態（×）であることを正確に判定。</sub> |
| <sub>検索2回目（完了）</sub> | <sub>状態: ○ → 判定値: 1000011</sub> | <sub>2秒間隔のポーリング監視により、状態変化（○）とオフセット加算（+900000）を検知。</sub> |

---
#### 【T2-2】 親画面 ⇒ ポップアップ子画面の制御 (06_popup_parent)
window.open() で開くポップアップ検索画面の制御において、本エンジンは仮想タブ構造として別ウィンドウを捕獲・操作します。

```vba
' 1. 親画面で F2(検索) ボタンを押下し、List-Tabs で子画面捕獲(2件)を確認
rpaEngine.RunAction "Invoke-WebXPathClick", CreateParams("XPath", "//li[@id='FUNC2']")
Debug.Print rpaEngine.RunAction("List-Tabs")
' 2. タイトル指定で子画面(ポップアップ)へフォーカス切替
rpaEngine.RunAction "Switch-TabByTitle", CreateParams("TitleSubstring", "部門検索")
' 3. 子画面内で絞り込み ＆ 行選択 (JavaScript の window.close() が発火して自動破棄)
rpaEngine.RunAction "Invoke-WebXPathClick", CreateParams("XPath", "//button[@id='btnSelect_D02']")
' 4. 親画面へフォーカス復帰 ＆ 値引き継ぎの検証 (Get-WebText / Get-WebXPathText)
rpaEngine.RunAction "Switch-TabByTitle", CreateParams("TitleSubstring", "伝票入力")
resCode = rpaEngine.RunAction("Get-WebText", CreateParams("Selector", "#deptCode"))
resName = rpaEngine.RunAction("Get-WebXPathText", CreateParams("XPath", "//input[@id='deptName']"))
```

💡 _**ライフサイクル自動制御の仕組み**_
1. window.open 発生時、WebView2レイヤーが新規仮想タブ（GUID）として自動捕獲（List-Tabs で2件に増加）。
2. 子画面側で window.close() が実行されると、エンジンがそれを検知してゴーストタブを自動破棄（Dispose）し、親タブ（`P01`）へ自動復帰します。これにより、操作対象ウィンドウの突然の消滅によるクラッシュを未然に防ぎます。

```text
==========================================================
【T2-2】親画面 ⇒ ポップアップ子画面 制御
==========================================================
 >> [親画面] F2: 部門検索(子画面) を呼び出します...
 ◆ [List-Tabs (子画面起動時)]: [{"TabId":"P01",...},{"TabId":"2b339dc0-...", "Title":"[IP100801] 部門検索（子画面）","IsActive":true}]
 >> [タブ切替] 子画面（部門検索）へフォーカスを移動...
 >> [子画面] 財政課(D02) を選択して確定する...
 >> [タブ切替] 親画面（伝票入力）へフォーカスを復帰する...
 ◆ [List-Tabs (自動クローズ後)]: [{"TabId":"P01","Title":"[IP100800] 伝票入力（親画面）","IsActive":true}]
 ◆ [反映確認②: Get-WebText/XPathText] 部門コード: D02 | 部門名称: 財政課
```

| <sub>検証ステップ</sub> | <sub>処理内容</sub> | <sub>ログ出力・検出結果</sub> | <sub>動作・判定基準</sub> |
| :--- | :--- | :--- | :--- |
| <sub>子画面起動</sub> | <sub>F2（`#FUNC2`）クリック / List-Tabs</sub> | <sub>新規ウィンドウ要求を検知。タブ数: 2</sub> | <sub>window.open によるポップアップ要求を仮想タブとして安全に捕獲。</sub> |
| <sub>タブ切替</sub> | <sub>Switch-TabByTitle</sub> | <sub>部門検索 → タブ切り替え成功</sub> | <sub>タイトル部分一致により、子画面タブへのフォーカスとCDP接続が正常に遷移。</sub> |
| <sub>自動復帰・値検証</sub> | <sub>window.close() / Get-WebText</sub> | <sub>ゴーストを削除し親タブ(`P01`)へ自動復帰 / D02 財政課</sub> | <sub>クローズ発火でタブが1件に戻り、親画面の `input` 要素へ引き継がれた値を正確に取得。</sub> |

---
#### 【T2-3】 Fetch APIによるPDFサイレントダウンロード (07_pdf_embed)
Chromium（Edge）上で `<embed src="sample_report.pdf">` のようにPDFが内蔵されている画面では、ブラウザ標準のPDFビューアが立ち上がり、DOM要素としてのボタン操作が受け付けられなくなります。

> 💡 _**解決策：DOMの裏側から Fetch API でバイナリを直接取得**_<br>
> 画面上のUI操作を行わず、JavaScriptの fetch() を使ってブラウザのセッション・Cookieを維持したまま裏側でPDFバイナリを直接取得し、Blob変換してサイレントダウンロードを発火させます。<br>
> また、実務のRPA開発では「ダウンロード後に元の画面へ安全に復帰し、次の処理へループさせる」ための後処理（画面戻り）が重要になるため、そのノウハウもコード内に記載しています。

```vba
' 1. ダウンロード先フォルダとファイル名を事前予約（OS保存ダイアログの抑制）
rpaEngine.RunAction "Enable-SilentDownload", CreateParams("DownloadDirectory", saveDir, "FileName", "Ch2_FetchDownloaded.pdf")
' 2. PDF画面へ遷移し、embed要素の出現を待機
rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", targetUrl)
rpaEngine.RunAction "Wait-WebXPathElement", CreateParams("XPath", "//embed", "TimeoutSec", 15)
' 3. 埋め込みPDF(embed)の絶対URLを動的に取得する
actualPdfUrl = rpaEngine.RunAction("Get-WebEmbedPdfUrl")
' 4. Fetch APIによる裏側からのPDFバイナリ取得とダウンロード発火
rpaEngine.RunAction "Invoke-WebFetchDownload", CreateParams("TargetUrl", actualPdfUrl)
' 5. 一時ファイル（.crdownload）の消滅とファイル確定(排他ロック解除)を待機
rpaEngine.RunAction "Wait-FileDownload", CreateParams("FilePath", fullSavePath, "TimeoutSec", 30)
```

* 後処理（画面戻り）の例

```vba
' -----------------------------------------------------------
' 6. 【実務向け】後処理（元の画面への復帰）の方向性
' -----------------------------------------------------------
' パターンA: 同じタブ内で遷移したPDF画面から「戻る」場合
rpaEngine.RunAction "Invoke-WebScript", CreateParams("Js", "window.history.back();")
rpaEngine.RunAction "Wait-WebPageLoad"  ' 元画面の読み込み完了を待機

' パターンB: 別ウィンドウで開いたPDF画面を「閉じる」場合
rpaEngine.RunAction "Invoke-WebScript", CreateParams("Js", "window.close();")
' ※エンジン側でタブ破棄と親画面へのフォーカス自動復帰が行われるため、そのまま後続処理へ
```

```text
==========================================================
【T2-3】Fetch APIによるPDFサイレントダウンロード
==========================================================
 ◆ [解析成功] 抽出した絶対PDF-URL: file:///.../sandbox/sample_report.pdf
 >> Fetch API による自己ダウンロードイベントを発火中...
 ◆ 計測/DL所要時間: 773.19 ミリ秒
 ◆ [Fetch DL完了] 保存先: C:\...\RPA_Downloads\Ch2_FetchDownloaded.pdf
```

| <sub>検証ステップ</sub> | <sub>処理内容</sub> | <sub>ログ出力・検出結果</sub> | <sub>動作・判定基準</sub> |
| :--- | :--- | :--- | :--- |
| <sub>DL設定</sub> | <sub>Enable-SilentDownload</sub> | <sub>サイレントダウンロードを有効化</sub> | <sub>OSの「名前を付けて保存」ダイアログをバイパスし、保存パスの事前予約が完了。</sub> |
| <sub>URL動的抽出</sub> | <sub>Get-WebEmbedPdfUrl</sub> | <sub>[解析成功] 抽出した絶対PDF-URL: ...</sub> | <sub>`<embed>` タグの属性を解析し、相対パスから正確な絶対URLを動的取得。</sub> |
| <sub>Fetch取得</sub> | <sub>Invoke-WebFetchDownload</sub> | <sub>自己ダウンロードイベントを発火</sub> | <sub>`<embed>` のUIに干渉せず、動的抽出したURLへFetch API（Data URI変換対応）で要求を発行。</sub> |
| <sub>生成待機</sub> | <sub>Wait-FileDownload</sub> | <sub>計測/DL所要時間: 773.19 ミリ秒</sub> | <sub>一時ファイルを監視し、ファイル生成完了と排他ロック解除をミリ秒単位で正確に待機。</sub> |

---
#### 【T2-4】 Robust DOM：隠し要素の誤爆防止 ＆ デバッグ証跡出力 (08_robust_dom)
HTML構造上にレスポンシブ用の非表示メニュー（`display:none`）や隠し要素（`visibility:hidden`）が同名で存在する場合、不可視要素への誤クリックを防ぐ2段階の安全機構と、全デバッグ証跡の一括出力を検証します。

💡 _**1. 可視性判定 ＆ 最適CSSセレクタ逆生成**_
文字列指定（例: 『ニュース』『検索』）から該当候補をDOMツリーから列挙し、window.DOMUtils.isVisible でスタイルの可視性とサイズを判定。目視で見えている要素だけを特定し、一意のCSSセレクタを動的生成してクリックします。

```vba
' 文字列「ニュース」を含む要素群から、可視状態の要素だけを特定してCSSセレクタを逆生成
cssSelector = rpaEngine.RunAction("Get-WebCssSelectorHint", CreateParams("XPath", fuzzyXPath))
' 生成したセレクタを使って、画面中央へスクロールしつつ安全にクリック
rpaEngine.RunAction "Invoke-WebSafeClick", CreateParams("Selector", cssSelector, "TimeoutSec", 10)
```

💡 _**2. 全デバッグ証跡の一括エクスポート (Export_DebugInfo_All)**_
トラブル発生時や処理完了時、デバッグメモ・画面キャプチャ・HTML・要素一覧・フレーム階層・OSウィンドウ階層・CDPスナップショットを一括出力します。

```vba
' 1. デバッグメモの追記保存とHTML・画面スクショ・ウィンドウ全体スクショの保存
rpaEngine.RunAction "Write-DebugTextFile", CreateParams("Text", userComment, "FileName", "DebugMemo_" & timeStamp & ".txt")
rpaEngine.RunAction "Export-WebHtml", CreateParams("Prefix", "WebHtml")
rpaEngine.RunAction "Export-WebScreenshot", CreateParams("Prefix", "WebScreenshot")
rpaEngine.RunAction "Export-WindowScreenshot", CreateParams("Prefix", "WindowScreenshot")

' 2. 操作可能要素一覧・iframe階層ツリー・OSウィンドウ階層のCSV出力
rpaEngine.RunAction "Export-WebElementsToCsv", CreateParams("FileName", "WebElements_" & timeStamp & ".csv")
rpaEngine.RunAction "Export-WebFrameTreeToCsv", CreateParams("FileName", "WebFrameTree_" & timeStamp & ".csv")
rpaEngine.RunAction "Export-WindowHierarchyToCsv", CreateParams("FileName", "WindowHierarchy_" & timeStamp & ".csv")

' 3. CDP経由のDOMスナップショット・レイアウトメトリクスJSON出力 (CDP有効時)
rpaEngine.RunAction "Export-WebDomSnapshot", CreateParams("Prefix", "DomSnapshot")
rpaEngine.RunAction "Export-WebLayoutDump", CreateParams("Prefix", "LayoutDump")
```

```text
==========================================================
【T2-4】（Robust DOM Utilities）デバッグ証跡出力 ＆ 曖昧テキスト自動解析テスト
==========================================================
 >> [Robust DOM] テキストターゲット探索: 『ニュース』 ...
  [Robust DOM] XPath検索: [ニュース] に合致する要素を 3 件発見しました。
   -> 候補 1:[非表示] #mobile-news-link
   -> 候補 2:[可視〇] #news-main-btn
   -> 候補 3:[非表示] div.hidden-footer-area > a:nth-of-type(1)
 ◆ [解析成功] 生成された最適CSSセレクタ: #news-main-btn
 ◆ [狙撃成功] 隠し要素を回避し、目的の『ニュース』を安全にクリックしました！
 >> [Robust DOM] テキストターゲット探索: 『検索』 ...
 ◆ [解析成功] 生成された最適CSSセレクタ: #btn-do-search
 ◆ [狙撃成功] 隠し要素を回避し、目的の『検索』を安全にクリックしました！
 ◆ [検索ボタンAlert捕捉]: 検索が実行されました！
 >> デバッグ証跡エクスポート開始 [Robust DOM 自動テスト完了時の全証跡] ...
 ◆ [完了] デバッグ・証跡ファイルを Logs フォルダへ出力しました。
```

| <sub>検証ステップ</sub> | <sub>ターゲット文字列</sub> | <sub>ログの解析結果</sub> | <sub>動作・判定基準</sub> |
| :--- | :--- | :--- | :--- |
| <sub>要素狙撃</sub> | <sub>『ニュース』</sub> | <sub>候補2: [可視〇] `#news-main-btn`</sub> | <sub>同名タグ3件の中から非表示（`display:none` 等）を排除し、可視要素をピンポイントで特定。</sub> |
| <sub>安全操作・Alert捕捉</sub> | <sub>『検索』</sub> | <sub>[可視〇] `#btn-do-search` / Alert自動応答</sub> | <sub>特定した要素へ自動スクロールしてクリックを発火し、直後の `alert` も自動捕捉。</sub> |
| <sub>全証跡出力</sub> | <sub>Export_DebugInfo_All</sub> | <sub>HTML / PNG / CSV / Snapshot / Layout</sub> | <sub>画面内の操作可能要素属性、iframe階層、ウィンドウ全体スクショ、DOMSnapshotを一括出力。</sub> |

---
#### おわりに
既存のRPAツールで躓きやすい「ポーリング監視」「ポップアップ制御」「PDFサイレント取得」「隠し要素誤爆」「標準ダイアログ停止」に対するアプローチでした。VBAとPowerShell（WebView2/CDP）を組み合わせることで、外部インストーラー不要でありながら高速・堅牢なRPAを構築することが可能です。<br>
