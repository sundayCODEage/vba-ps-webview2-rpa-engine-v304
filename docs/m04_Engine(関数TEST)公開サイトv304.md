
<h4 align="center">総合テスト・関数一覧表（公開サイト 利用） v304</h4>

<p align="right">
  更新日: 2026年11月29日<br>
  作成者: System beginner & AI Collaborator (Gemini)
</p>

#### 1. 位置づけ
本RPAエンジン（VBA × PowerShell × WebView2 ハイブリッド制御基盤）の機能網羅性を確認し、コードのブラッシュアップ時に既存機能が破損していないかを確認する「リグレッションテスト（回帰テスト）」の一覧です。

&emsp;&emsp;&emsp; ├── `Mod_TestRun1_Base一般的な.bas` ( 公開サイトでのテスト1 ) /&emsp; **Test_Run1_Base**<br>
&emsp;&emsp;&emsp; ├── `Mod_TestRun2_Base少し高度.bas` ( 公開サイトでのテスト2 ) /&emsp; **Test_Run2_Base**<br>
&emsp;&emsp;&emsp; ├── `Mod_TestRun3_Base拡張機能.bas` ( 拡張機能・複合UIテスト3 ) /&emsp; **Test_Run3_Base**<br>
&emsp;&emsp;&emsp; └── `Mod_TestRun_Regression検証.bas` ( エッジケース・異常系回帰テスト ) /&emsp; **Test_Run_Regression検証**<br>

「テスト」列に ✓ があるものは、公開サイト利用でのテストコードのPart番号です。

--- VBA: 公開サイトでのテスト1：一般的な ---

```vba
    prompt = "パートを選んでください：" & vbCrLf & _
            " 0. ** 全パート( 10:UIA除く )一括テスト **" & vbCrLf & _
            " ---" & vbCrLf & _
            " 1. エンジン設定とキャッシュ操作" & vbCrLf & _
            " 2. ナビゲーションと取得系" & vbCrLf & _
            "     ＋ CSSセレクタによる標準DOM操作" & vbCrLf & _
            " 4. XPathによる要素操作" & vbCrLf & _
            " 5. ドロップダウン・チェックボックス" & vbCrLf & _
            " 6. JSネイティブ実行およびCDPネイティブ操作" & vbCrLf & _
            " 7. iframeとタブ(Window)管理" & vbCrLf & _
            " 8. エクスポート・証跡保存・テーブル解析" & vbCrLf & _
            " 9. サイレントダウンロードの正常系テスト" & vbCrLf & _
            " ---" & vbCrLf & _
            "10. UIA(デスクトップ操作)の正常系テスト(メモ帳を使用)"
    ans = InputBox(prompt, "テストパート選択")
```

--- VBA: 公開サイトでのテスト2：少し高度 ---

```vba
    prompt = "パートを選んでください：" & vbCrLf & _
            " 0. ** 全パート( --:除く )一括テスト **" & vbCrLf & _
            " ---" & vbCrLf & _
            "11. Web上の Shadow DOM ページ (テキスト取得)" & vbCrLf & _
            "12. Virtual Shadow DOM での操作テスト" & vbCrLf & _
            "13.（マスク）、スピナー・ローディング待機" & vbCrLf & _
            "14.（PDF） UIA保存テスト（アプローチ検証）" & vbCrLf & _
            "15. Fetch API によるバイナリのサイレントDL" & vbCrLf & _
            "16. Robust DOM(SafeAction)＆物理フォールバック検証" & vbCrLf & _
            "21. PDFをﾌﾞﾗｳｻﾞ内蔵ビューアで（Adobe Acrobat等）"
    ans = InputBox(prompt, "テストパート選択")
```

--- VBA: 拡張機能・複合UIのテスト3 ---

```vba
    prompt = "パートを選んでください：" & vbCrLf & _
            " 0. ** 全パート( --:除く )一括テスト **" & vbCrLf & _
            " ---" & vbCrLf & _
            "22. 仮想タブ（ポップアップ）でのサイレントDL自動継承" & vbCrLf & _
            "23. 業務システム複合UI拡張＆オーバーライト・帳票DL" & vbCrLf & _
            "24. 標準ダイアログ制御/ キー送信/ NetworkIdle待機" & vbCrLf & _
            "25. 拡張機能 (一括高速入力/ 複数ページ自動めくり)"
    ans = InputBox(prompt, "テストパート選択")
```

--- VBA: エッジケース・回帰テスト ---

```vba
    prompt = "パートを選んでください：" & vbCrLf & _
            " 起動する CDPモードに注意（B03-B05, D06-1, D07 はCDP専用）" & vbCrLf & _
            " 0. ** 全パート( エッジケース回帰 )一括テスト **" & vbCrLf & _
            " ---" & vbCrLf & _
            "91. [A01-A14] 通信基盤・例外パース・引数ガード・Cache・I/O・2MB超JSON" & vbCrLf & _
            "92. [B01-B12] 非同期耐性・CDP/Native制御・タブ同期・物理/UIA操作" & vbCrLf & _
            "93. [C01-C10] フォーム・テーブル・DOM属性・複合UI（完全ローカル）" & vbCrLf & _
            "94. [D01-D07] セレクタ安定性・XPath生成・SafeAction・DPR座標/Snapshot"
    ans = InputBox(prompt, "テストパート選択")
```

<details>
  <summary>&emsp;🔍 <i> <b>sandbox Screens: </b> ローカルHTMLテスト画面 ( 10 ～ 15 )</i></summary>

  ![プレビュー画像](/docs/screenshot/sandboxT2_10-15_cropped.png)

</details>

---
#### 2. テストシナリオ検証

| 関数名 (Command) | テスト | 実行パート | テスト概要・機能説明 |
| :--- | :---: | :--- | :--- |
| **【1.システム設定・キャッシュ制御】** | | | |
| Set-EngineConfig | ✓ | 1 | エンジンのハイライト設定等の内部フラグ書き換え |
| Write-DebugTextFile | ✓ | 1 | PowerShell側からのテキストファイル直接出力 |
| Clear-WebCache | ✓ | 1 | Cookieやキャッシュの初期化（全クリア） |
| **【2.ナビゲーション・待機制御】** | | | |
| Invoke-WebNavigation | ✓ | 2, 4, 5, 6, 7, 8, 9, 11, 12, 13, 14, 15, 16, 21, 22, 23, 24, 25 | URLへの画面遷移とロード発火 |
| Wait-WebPageLoad | ✓ | 2, 4, 5, 6, 7, 8, 9, 11, 12, 13, 15, 16, 22, 23, 24, 25 | ドキュメントおよび同一オリジンiframeの読み込み完了待機 |
| Wait-WebDocumentReady | ✓ | 2, 13, 16 | 親ドキュメントの `readyState=complete` 完了（子iframe再帰なしの軽量待機） |
| Wait-WebUrlContains | ✓ | 2, 13 | 遷移後のURLに特定の文字列が含まれるまでの待機 |
| Wait-WebTitleContains | ✓ | 2 | 画面タイトルが指定文字列に変化するまでの待機 |
| Wait-WebNetworkIdle | ✓ | 24, 25 | 非同期通信（Ajax/Fetch）の実行中リクエストが0になり指定ミリ秒静止するまで待機 |
| **【3.要素の取得・状態判定】** | | | |
| Get-WebUrl | ✓ | 2 | 現在表示中の絶対URLの取得 |
| Get-WebTitle | ✓ | 2 | 現在のウィンドウタイトルの取得 |
| Get-WebText | ✓ | 3, 7, 11, 12, 13, 16, 22, 23, 24, 25 | CSS指定によるテキスト抽出 |
| Get-WebXPathText | ✓ | 4, 13 | XPath指定によるテキスト抽出 |
| Get-WebAttribute | ✓ | 3, 5, 9, 12, 15, 22 | HTML要素の属性値(`href`, `name`, `value`, `checked` 等)の動的取得 |
| Get-WebCssSelectorHint | ✓ | 16 | XPath指定に合致する要素群から、可視要素のCSSセレクタを逆生成 |
| Get-WebEmbedPdfUrl | ✓ | 21 | 要素の属性を解析し、埋め込みPDFの絶対URLを動的取得 |
| Get-WebDialogText | ✓ | 24 | 直前に自動応答したブラウザ標準ダイアログ（`alert` / `confirm` / `prompt`）のメッセージ本文を取得 |
| **【4. DOM操作 (CSS/XPath)・ダイアログ制御】** | | | |
| Wait-WebElement /<br> Wait-WebXPathElement | ✓ | 3, 4, 8, 11, 12, 14 | 対象要素が画面上に出現(可視化)するまでの待機 |
| Test-WebElement | ✓ | 15, 21 | 指定要素の存在確認（例外を投げず `"True"` / `"False"` の文字列を返す） |
| Wait-WebElementInvisible /<br> Wait-WebXPathElementDisappear | ✓ | 3, 4, 13 | 対象要素が画面から消える（非表示化）までの待機 |
| Wait-WebScreenUnlock | ✓ | 13 | 画面全体を覆うオーバーレイマスク(ロック)解除の自動検知・待機 |
| Set-WebTextInput /<br> Set-WebXPathTextInput | ✓ | 3, 4, 12, 16, 23, 24 | テキストボックスへの文字列入力（失敗時は物理入力へフォールバック） |
| Invoke-WebClick /<br> Invoke-WebXPathClick | ✓ | 3, 4, 7, 9, 12, 13, 22, 23, 24 | ボタンやリンクへのクリック発火（失敗時は物理クリックへフォールバック） |
| Invoke-WebSafeClick | ✓ | 16 | 要素の可視性とサイズを判定し、画面中央へスクロール後にクリック |
| Send-WebKey | ✓ | 24 | OSフォーカスに依存せず、指定要素へキーボードイベント（`Enter`, `Tab`, `F1`〜`F12` 等）を発火 |
| Set-WebCheckbox | ✓ | 5 | チェックボックスの `ON` / `OFF` 状態の指定 |
| Select-WebDropdown | ✓ | 5, 12 | ドロップダウン（`<select>`）の `value` 値による選択 |
| Enable-WebDialogHandler | ✓ | 24 | ブラウザ標準ダイアログ（`alert` / `confirm` / `prompt`）を抑制し、`Accept` / `Dismiss`・入力値を自動応答 |
| **【5. iframe・タブ(ウィンドウ)管理】** | | | |
| Wait-WebElementInFrame | ✓ | 7 | iframe内部の要素が出現するまでの透過待機 |
| Invoke-WebClickInFrame | ✓ | 7 | iframe内部の要素への直接クリック操作 |
| List-Tabs | ✓ | 7, 22, 23 | 現在開かれている全タブ（仮想ID含む）のリスト取得 |
| Set-ActiveTab | ✓ | 7 | 指定タブID（`P01` 等）へのアクティブタブ切り替え |
| Switch-Tab /<br> Switch-TabByTitle | ✓ | 7, 22 | タブIDおよびタイトル名によるウィンドウ切り替え（CDP再接続含む） |
| **【6. JavaScript / CDPネイティブ通信】** | | | |
| Invoke-WebView2NativeScript | ✓ | 6 | WebView2標準APIを利用したJS実行と戻り値取得 |
| Invoke-CdpScript | ✓ | 6 | CDP通信を経由したJS実行（Runtime.evaluate） |
| Invoke-WebScript | ✓ | 5, 6, 7, 16, 22 | JS実行の共通窓口（CDP接続時はCDP、未接続・失敗時はNativeへルーティング） |
| Invoke-CdpCommand | ✓ | 6, 8 | CDPの生メソッド（Browser.getVersion等）の直接実行 |
| Set-CdpNativeTextInput /<br> Invoke-CdpNativeClick | ✓ | 6 | DOMイベントを介さないCDPレイヤーからの直接操作 |
| **【7.証跡出力・テーブル解析・ダウンロード】** | | | |
| Export-WebTableToCsv | ✓ | 8 | HTMLテーブルの2次元配列化およびメモリ展開・CSV出力 |
| Export-WebHtml /<br> Export-WebScreenshot | ✓ | 8, 11, 12 | 画面のDOMソースおよび全体キャプチャの保存 |
| Export-WebElementsToCsv /<br> Export-WebFrameTreeToCsv | ✓ | 8, 11 | 操作可能な全要素リスト・iframe階層ツリーの出力 |
| Export-WebDomSnapshot /<br> Export-WebLayoutDump | ✓ | 8 | CDP経由でのDOMツリー・座標スナップショットとレイアウト情報のJSON保存 |
| Enable-SilentDownload | ✓ | 9, 15, 21, 22, 23 | OSの保存ダイアログを抑止したサイレントDL予約（仮想タブへの自動継承対応） |
| Invoke-WebFetchDownload | ✓ | 15, 21 | Fetch APIを利用した裏側からのバイナリ直接ダウンロード |
| Wait-FileDownload | ✓ | 9, 15, 21, 22, 23 | `.crdownload` の監視およびロック解除確認によるファイル保存完了待機 |
| **【8.デスクトップ(UIA)操作・その他】** | | | |
| Switch-AppWindow | ✓ | 10, 14 | 外部アプリ（メモ帳等）の最前面化とフォーカス確保 |
| Invoke-DesktopCenterClick | ✓ | 14 | アクティブウィンドウの中央を物理クリック |
| Invoke-DesktopCoordinateClick | ✓ | 16 | 指定したOS絶対スクリーン座標（物理ピクセル）への物理クリック |
| Invoke-UiaAction | ✓ | 10, 14 | UIAによるUI要素（ボタン・入力欄）の取得と操作（Safeモード自動フォールバック付） |
| Invoke-DesktopSendKeys | ✓ | 10, 14, 16 | 物理キーボードエミュレーションによるキー・ショートカット送信 |
| Invoke-UiaSafeSaveAs | ✓ | 10, 14 | 「名前を付けて保存」ダイアログに対する安全なファイル保存 |
| Export-WindowScreenshot /<br> Export-WindowHierarchyToCsv | ✓ | 8 | デスクトップウィンドウのキャプチャおよびUI階層出力 |
| **【9.専用拡張・複合UI制御 (Lib-WebCustomUI)】** | | | |
| Set-WebIpkDateInput | ✓ | 23 | 2層構造の和暦日付（`dsp_` 表示用 + `hidden` 送信用）への7桁和暦入力・確定 |
| Set-WebPairedInput | ✓ | 23 | 表示用要素（`readonly` 一時解除対応）と送信用 `hidden` 要素のペア更新・仮想DOM同期 |
| Invoke-WebIpkFuncClick | ✓ | 23 | フォーカス受けダミーボタン（`#HJ-SET-FOCUSFUNCTIONxx`）経由での親要素（`#FUNCxx`）クリック |
| Set-WebTextInput_Custom /<br> Invoke-WebClick_Custom | ✓ | 23 | 特殊セレクタ検知時に専用拡張関数へ自動委譲するオーバーライト検証ラッパー |
| Set-WebFormBatch | ✓ | 25 | 複数フォーム項目（2層和暦日付・`readonly`・Select・Checkbox含む）の一括高速入力 |
| Export-WebPagedTableToCsv | ✓ | 25 | 次ページボタンの自動クリックによる複数ページWebテーブルの一括結合・CSV出力 |
| **【10.内部関数】** | | | |
| Write-DebugLog | ✓ | | コンソール出力とファイル出力 |
| New-EngineException | ✓ | | 例外情報の標準フォーマット化 |
| Get-ActiveWebView | ✓ | | 現在アクティブなタブのWebView2インスタンスを取得 |
| Wait-Condition | ✓ | | UIフリーズを防止しつつ、指定条件が `True` になるまで待機 |
| Connect-CdpSession | ✓ | | `/json` エンドポイントからTargetIdを探査し、WebSocketセッションを確立 |
| Normalize-XPath | ✓ | | XPathの表記揺れ（改行・空白）を自動補正 |
| ConvertTo-JsSafeBase64 | ✓ | | JSインジェクション防止のため、文字列をUTF-8 Base64へエンコード |
| ConvertFrom-JsonSafe | ✓ | 91 | PowerShell 5.1 の 2MB 上限を超過する JSON 応答を JavaScriptSerializer でデコード |
| Convert-BoundingBoxToScreenPoint | ✓ | 16 | 論理座標（BoundingBox）を自動スクロール・DPR補正してOSスクリーン座標へ変換 |

---
#### 3. エッジケース・異常系・回帰テスト一覧（Part 91 ～ Part 94）
通常シナリオ（Part 1 ～ Part 25）とは別に、通信境界・異常系ガード・二重発火防止・ファイルI/O耐性・DPR/iframe座標整合など全43項目のエッジケース回帰確認を行う専用テスト群です（`Mod_TestRun_Regression検証.bas` に収録）。

**91. [A01-A14] 通信基盤・例外パース・引数ガード・キャッシュ・ファイルI/O・2MB超JSON（完全ローカル完結）**
| ID | 対象関数 / 機構 | 対象モジュール | 内容（エッジケース・異常系・回帰ポイント） |
| :-: | :--- | :--- | :--- |
| A01 | `List-Tabs` | <sub>Ps_Engine_Core</sub> | タブ1件時でも JSON配列形式（`[{...}]`）で返却されアンラップされないこと |
| A02 | `ParseRpaError` | <sub>Ps_Bridge (VBA)</sub> | XPath内の丸括弧ネストや本文内括弧を含むエラー文字列から `Message` / `Details` を正確に分離すること（A02-1 / A02-2） |
| A03 | `Clear-WebCache` | <sub>Lib-WebView2_Init</sub> | `Mode="CacheOnly"` および `Mode="All"` の双方で例外なくキャッシュ削除が完了すること（A03-1 / A03-2） |
| A04 | `Clear-WebCache`<br>メインループ例外正規化 | <sub>Lib-WebView2_Init<br>Ps_Engine_Core</sub> | 不正 `Mode` 指定が `ValidateSet` で拒否され、`[Clear-WebCache] [引数エラー]` 形式で返却されること |
| A05 | `Invoke-UiaAction` | <sub>Lib-DesktopUIA</sub> | `Name` と `AutomationId` の双方が未指定の場合に `[引数エラー]` が送出されること |
| A06 | `Switch-AppWindow` | <sub>Lib-DesktopUIA</sub> | `Name=""` および空白のみ（`"   "`）の指定時に無関係ウィンドウを前面化せず `[引数エラー]` が送出されること |
| A07 | `Test-SelectorStability` | <sub>Lib-WebDebug</sub> | 必須パラメータ `Selector` 未指定時に `[引数エラー]` として拒否されること |
| A08 | `Invoke-WebFetchDownload` | <sub>Lib-WebAction2</sub> | 存在しないローカルファイル（`file://`）指定時に即座に `[ファイルエラー]` で遮断されること |
| A09 | `Write-DebugTextFile` | <sub>Lib-WebDebug</sub> | 出力先ファイルが他プロセスで排他ロック中の場合に `[OK]` を誤返却せず `[ファイルエラー]` を送出すること（`-ErrorAction Stop`） |
| A10 | `Invoke-WebFetchDownload`<br>`Wait-FileDownload`<br>`Write-DebugTextFile` 他 | <sub>Lib-WebAction2<br>Lib-WebDebug<br>Lib-WebCustomUI</sub> | 角括弧 `[ ]` を含むパス・ファイル名でDL待機（A10-1）および出力系4種（`Out-File` / `Export-Csv` / `Set-Content`：A10-2）が正常保存できること（`-LiteralPath`） |
| A11 | `Wait-Condition`<br>`Wait-WebElement` | <sub>Ps_Engine_Core<br>Lib-WebAction1</sub> | タイムアウト発生時に呼び出し元関数名（`-CallerFunc`）が例外へ正しく伝播すること |
| A12 | `Invoke-WebScript` | <sub>Ps_Engine_Core</sub> | JS実行時例外を Native へ無駄フォールバックせず `[JSエラー]` で即時送出し、後続セッションが継続すること（A12-1 / A12-2） |
| A13 | `Invoke-UiaAction` | <sub>Lib-DesktopUIA</sub> | 不正な `Mode` 指定が `ValidateSet` により `[引数エラー]` として拒否されること |
| A14 | `ConvertFrom-JsonSafe`<br>`Export-WebHtml` | <sub>Ps_Engine_Core<br>Lib-WebCDP / Native</sub> | PS 5.1 の 2MB 上限を超過する約2.1MBのDOM応答を `JavaScriptSerializer` 経由で正常デコード・HTML保存できること |


**92. [B01-B12] 非同期耐性・CDP/Native制御・タブ同期・物理/UIA操作**
| ID | 対象関数 / 機構 | 対象モジュール | 内容（エッジケース・異常系・回帰ポイント） |
| :-: | :--- | :--- | :--- |
| B01 | `_rpaNetTracker`<br>`Wait-WebNetworkIdle` | <sub>Lib-WebJS<br>Lib-WebAction1</sub> | `XHR.send()` の同期例外発生後にリクエストカウンタが 0 に戻り `NetworkIdle` が詰まらないこと |
| B02 | `Invoke-WebView2NativeScript` | <sub>Lib-WebView2_Native</sub> | `TimeoutSec` 超過時に永久待機せず `[Timeout]` を返し、終了後に後続操作へ復帰すること（B02-1 / B02-2） |
| B03 | `Invoke-CdpScript` | <sub>Lib-WebCDP</sub> | `MemoryStream` 一括デコードによる 16KB超 UTF-8 マルチバイト長文の正常受信（CDP専用） |
| B04 | `Set-CdpNativeTextInput` | <sub>Lib-WebCDP</sub> | 空文字クリア（`Value=""`）時に値消去とともに `input` / `change` イベントが各1回補完発火すること（CDP専用） |
| B05 | `Connect-CdpSession`<br>`Switch-Tab` | <sub>Lib-WebCDP<br>Ps_Engine_Core</sub> | クエリ `?` を含むURL＋ハッシュ変化時の前方一致ルートでワイルドカード誤解釈なくCDP再接続できること（CDP専用） |
| B06 | `Switch-TabByTitle`<br>`Set-ActiveTab` | <sub>Ps_Engine_Core<br>Lib-WebCDP</sub> | タブ切替後に CDPセッションが新タブへ再接続・同期され、`window.close` 後に親タブへ復帰すること |
| B07 | `Invoke-WebXPathClick` | <sub>Lib-WebXPath</sub> | `BoundingBox` 付与かつ XPath存在時の二重クリック防止（B07-1）および XPath未発見時の物理クリック自動フォールバック（B07-2） |
| B08 | `Switch-AppWindow` | <sub>Lib-DesktopUIA</sub> | 実行後も最大化済みRPAブラウザのウィンドウサイズが解除されず維持されること |
| B09 | `Invoke-UiaAction` | <sub>Lib-DesktopUIA</sub> | `Name` 省略＋`AutomationId` 単独指定がパラメータバインドエラーにならず受理されること |
| B10 | `Build-RpaStepCode` | <sub>Lib-DevTools</sub> | デスクトップUIAフォールバック（ルートC）用の `Invoke-UiaAction` コマンド文字列が正しく生成されること |
| B11 | `ConvertTo-RpaCommandCode` | <sub>Lib-DevTools</sub> | セレクタ・入力値に `` ` `` / `$` / `"` を含む場合でも PowerShell 変数誤展開されないエスケープ文字列を生成すること |
| B12 | `Invoke-UiaSafeSaveAs` | <sub>Lib-DesktopUIA</sub> | 保存先に同名ファイルが事前残存し上書き確認ダイアログで停止した際、古い既存ファイルで誤成功せず `[Timeout]` を送出すること |

**93. [C01-C10] フォーム・テーブル・DOM属性・複合UI（完全ローカル完結）**
| ID | 対象関数 / 機構 | 対象モジュール | 内容（エッジケース・異常系・回帰ポイント） |
| :-: | :--- | :--- | :--- |
| C01 | `Set-WebCheckbox` | <sub>Lib-WebAction2</sub> | チェック状態変更時に `change` イベントが二重発火せず1回のみ発火すること |
| C02 | `Set-WebFormBatch` | <sub>Lib-WebCustomUI</sub> | 連想配列形式だけでなく配列形式 JSON（`[{Selector, Value}, ...]`）で一括入力できること |
| C03 | `Set-WebFormBatch` | <sub>Lib-WebCustomUI</sub> | 配列形式 JSON の `Value:null` が `"null"` 文字列化せず空文字 `""` として設定されること |
| C04 | `Set-WebFormBatch` | <sub>Lib-WebCustomUI</sub> | 一括入力内のチェックボックス更新で `change` イベントが二重発火せず1回のみ発火すること |
| C05 | `Select-WebDropdown`<br>`Set-WebFormBatch` | <sub>Lib-WebAction2<br>Lib-WebCustomUI</sub> | 不在 `<option>` 値の `[Timeout]` 検知（C05-1）、遅延生成 `<option>` の自動待機選択（C05-2）、一括入力パス1での途中書き込み防止（C05-3）、空文字 `""` 指定による未選択リセット（C05-4） |
| C06 | `Export-WebPagedTableToCsv` | <sub>Lib-WebCustomUI</sub> | `NextButtonSelector` への `XPATH:` 指定で `Normalize-XPath` が適用され全3ページ（9行）結合できること |
| C07 | `Export-WebPagedTableToCsv` | <sub>Lib-WebCustomUI</sub> | `<thead>` / `<th>` を持たないテーブルで2ページ目先頭データ行がスキップされず全行結合されること |
| C08 | `Get-WebAttribute` | <sub>Lib-WebAction1</sub> | 親要素の設定済み属性取得・未設定属性の空文字確定（子iframe越境誤取得防止）・`FrameSelector` 明示取得の3ルート（C08-1〜3） |
| C09 | `Set-WebPairedInput` | <sub>Lib-WebCustomUI</sub> | 明示指定した `HiddenSelector` が未発見時に隣接 `hidden` へ誤フォールバックせず `[Timeout]` で遮断すること |
| C10 | `Set-WebIpkDateInput`<br>`Set-WebPairedInput` | <sub>Lib-WebCustomUI</sub> | `$state` ローカル化後の回帰確認として正常に同期および結果JSON返却が行われること（C10-1 / C10-2） |

**94. [D01-D07] セレクタ安定性・XPath生成・SafeAction・DPR座標/Snapshot**
| ID | 対象関数 / 機構 | 対象モジュール | 内容（エッジケース・異常系・回帰ポイント） |
| :-: | :--- | :--- | :--- |
| D01 | `Test-SelectorStability` | <sub>Lib-WebDebug</sub> | 途中で消滅する不安定（Flaky）要素を `[OK]` と誤認せず不合格判定すること |
| D02 | `Test-WebPointReverse`<br>`buildRobustXPath` | <sub>Lib-DevTools</sub> | ID/Class無しの複数兄弟要素の先頭（`th` 等）へ `[1]` インデックスが正しく付与されること |
| D03 | `Test-WebPointReverse`<br>`buildRobustXPath` | <sub>Lib-DevTools</sub> | 親要素の `id` にダブルクォート `"` を含むケース（D03-1）および重複親 `id` 配下の2番目要素（D03-2）で一意かつ評価可能な XPath を生成すること |
| D04 | `Test-WebPointReverse`<br>`buildRobustXPath` | <sub>Lib-DevTools</sub> | 改行・連続空白を含むボタンテキストから1行正規化済み `contains(normalize-space(.), ...)` XPath を生成すること |
| D05 | `Get-WebCssSelectorHint` | <sub>Lib-WebSafeAction</sub> | `//a[text()='ニュース']` 等の表記揺れに対して `Normalize-XPath` が適用され可視要素を抽出できること |
| D06 | `Export-WebDomSnapshot`<br>`Test-WebPointReverse` | <sub>Lib-WebDebug<br>Lib-DevTools</sub> | `DOMSnapshot` の DPR 除算済み CSS 論理座標一致（D06-1・CDP専用）および iframe 内要素の `isInsideFrame=true`・親枠オフセット加算座標一致（D06-2） |
| D07 | `Export-WebDomSnapshot`<br>`Convert-DomSnapshotFlat` | <sub>Lib-WebDebug</sub> | iframeを含むページでDOMスナップショットのテキスト結合オフセットが破綻せず、JSON内にiframeテキストが実在すること（CDP専用） |

##### 🐛 [Debug] デバッグ・証跡モジュール
* (Export-WebDomSnapshot: 画面上のDOMツリーとスタイルをCDP経由で一括取得し、JSONとして保存。)
* (Export-WebLayoutDump: Page.getLayoutMetrics を用い、DPRやViewportを含むレイアウト情報を保存。)
* **Test-SelectorStability:** 指定したセレクタで要素が継続して取得できるかを検証。（※ Part 91 検証A07 で必須引数ガード / Part 94 検証D01 でFlaky検知を検証）
* **Convert-DomSnapshotFlat:** CDPの1次元配列および `layout.bounds` を、オブジェクトリストに展開。[内部関数]（※ Part 94 検証D06-1 / 検証D07 で検証）
* **Get-DomSnapshotWithBoxModel:** インタラクティブ要素に限定し、DOM構造と座標（`layout.bounds` / `BoxModel`）を取得。[内部関数]

##### 🔍 [DevTools] 要素ピッカー・コード自動生成モジュール
* **Invoke-UiaRecordStep:** マウスポインタ下の要素を特定し、セレクタとRPAコマンド情報を生成（ピッカー機能のメイン窓口）。
* **Test-WebPointReverse:** 指定したClient座標からの要素取得を検証（自動テスト用）。（※ Part 94 検証D02・D03・D04・D06-2 で検証）
* **Process-RecordAction:** 取得した要素情報をもとに、DOM逆引き・UIA照合・フォールバック等のルート分岐を制御。[内部関数] (他 Get-WebSelectorFromUia, Get-WebSelectorFromUiaFuzzy, Invoke-BrowserPointReverse, Get-CorePointReverseJs, Build-RpaStepCode（※ Part 92 検証B10 で検証）, ConvertTo-RpaCommandCode（※ Part 92 検証B11 で検証） 等)
