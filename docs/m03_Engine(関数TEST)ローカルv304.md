<h4 align="center">総合テスト・関数一覧表（ローカルHTML 利用） v304</h4>

<p align="right">
  更新日: 2026年11月29日<br>
  作成者: System beginner & AI Collaborator (Gemini)
</p>

#### 1. 位置づけ
本RPAエンジン（VBA × PowerShell × WebView2 ハイブリッド制御基盤）の機能網羅性を確認し、コードのブラッシュアップ時に既存機能が破損していないかを確認する「リグレッションテスト（回帰テスト）」兼「実装リファレンス」の一覧です。

&emsp;&emsp;&emsp; └── `Mod_TestRun_sandboxローカル.bas` ( ローカルHTML・業務UI検証テスト ) /&emsp; **Test_Run0_Sandbox**<br>
&emsp;&emsp;&emsp;&emsp;&emsp;&emsp; ├─ TEST_Part_T10 : 【T1】 基礎・汎用コンポーネント動作テスト (01 ～ 04)<br>
&emsp;&emsp;&emsp;&emsp;&emsp;&emsp; ├─ TEST_Part_T21 : 【T2-1】 (SYS) バッチ処理監視 ＆ ポーリング制御 (05)<br>
&emsp;&emsp;&emsp;&emsp;&emsp;&emsp; ├─ TEST_Part_T22 : 【T2-2】 親画面 ⇒ ポップアップ子画面 制御 (06)<br>
&emsp;&emsp;&emsp;&emsp;&emsp;&emsp; ├─ TEST_Part_T23 : 【T2-3】 Fetch APIによるPDFサイレントダウンロード (07)<br>
&emsp;&emsp;&emsp;&emsp;&emsp;&emsp; └─ TEST_Part_T24 : 【T2-4】 (Robust) デバッグ証跡出力 ＆ 曖昧テキスト解析 (08)<br>

```vba
    prompt = "パートを選んでください：" & vbCrLf & _
            " 0. ** 全パート( --:除く )一括テスト **" & vbCrLf & _
            " ---" & vbCrLf & _
            "1.【T1】  基礎・汎用コンポーネント動作テスト" & vbCrLf & _
            "2.【T2-1】(SYS)：バッチ処理監視＆ポーリング制御" & vbCrLf & _
            "3.【T2-2】親画面⇒ポップアップ子画面 制御" & vbCrLf & _
            "4.【T2-3】Fetch APIによるPDFサイレントダウンロード" & vbCrLf & _
            "5.【T2-4】(Robust)デバッグ証跡出力＆曖昧テキスト解析"
    ans = InputBox(prompt, "テストパート選択")
```

<details>
  <summary>&emsp;🔍 <i> <b>sandbox Screens: </b> ローカルHTMLテスト画面 ( 01 ～ 08 )</i></summary>

  ![プレビュー画像](/docs/screenshot/sandboxT1_01-08_cropped.png)

</details>

---
#### 2. テストシナリオ検証

#### 2.1 システム制御・ライフサイクル
| テストID | コマンド / 関数名 | パラメータ例・主な仕様 | 検証対象シナリオ | 期待される動作・合格判定基準 |
| :--- | :--- | :--- | :--- | :--- |
| <sub>SYS-01</sub> | StartEngine | useCdpPort:=9222, isDebugMode:=True | 全テスト共通 (起動時) | PowerShellエンジンが非同期起動し、CDPポート(9222)のListen状態と親プロセス(EXCEL)監視が正常に開始されること。 |
| <sub>SYS-02</sub> | Set-EngineConfig | EnableHighlight:=True | シナリオ開始時 (T1等) | XPath待機時に対象のDOM要素が赤枠でハイライト表示されること。 |
| <sub>SYS-03</sub> | Clear-WebCache | Mode:="CacheOnly" /<br> "All" | T1 (3/4, 4/4) | WebView2のメモリ/ディスクキャッシュ、Cookie、LocalStorageがモードに応じて安全にクリアされること。 |
| <sub>SYS-04</sub> | CloseEngine | (なし) | CleanUp 処理内 | PowerShellプロセスが安全にシャットダウンされ、プロセスやポートが解放されること。 |

#### 2.2 ナビゲーション・待機ロジック
| テストID | コマンド / 関数名 | パラメータ例・主な仕様 | 検証対象シナリオ | 期待される動作・合格判定基準 |
| :--- | :--- | :--- | :--- | :--- |
| <sub>DOM-01</sub> | Invoke-WebNavigation | Url:="file:///..." | 全シナリオ (01 ～ 08) | 指定されたURLへのページ遷移が正常に開始されること。 |
| <sub>DOM-02</sub> | Wait-WebPageLoad | TimeoutSec:=15 (省略時) | 01, 02, 04, 05, 06, 08 | 同一オリジンiframeを含め、DOMの `readyState=complete` になるまで同期待機されること。 |
| <sub>DOM-03</sub> | Wait-WebDocumentReady | (省略時デフォルト15秒) | `02_async_load.html`<br>`03_table_data.html` | `file://` プロトコル制約下等において、子iframe再帰待機を省略し親ドキュメントの `readyState=complete` のみを検知して即時復帰できること。 |
| <sub>DOM-04</sub> | Wait-WebUrlContains | Substring:="basic_form" | `01_basic_form.html` | 現在のURLに指定文字列が含まれるまでポーリング待機して通過すること。 |
| <sub>DOM-05</sub> | Wait-WebTitleContains | Substring:="標準フォーム操作" | `01_basic_form.html` | ページタイトルに指定文字列が含まれるまでポーリング待機して通過すること。 |
| <sub>DOM-06</sub> | Wait-WebElement (※内包) /<br>Wait-WebXPathElement | Selector:="#txtInput" (内部待機)<br>XPath:="//div[@id='asyncResult']" | 01, `02_async_load.html`<br>`07_pdf_embed.html` | 3秒後に動的出現する非同期要素や `<embed>` 要素の出現・可視化を検知して正常通過すること。 |
| <sub>DOM-07</sub> | Wait-WebElementInvisible | Selector:="#loadingSpinner" | `02_async_load.html` | 非同期処理中のローディングスピナーが非表示(`display:none`)になるまで待機すること。 |
| <sub>ASY-01</sub> | Wait-WebXPathElementDisappear | XPath:="//*[@id='opmask' ...]" | `05_business_batch.html` | 処理実行中に画面全体を覆うグレーアウト(`#opmask`)の消滅を検知し、消えた瞬間に次処理へ進むこと。 |
| <sub>ASY-02</sub> | Wait-WebScreenUnlock | TimeoutSec:=30 | `05_business_batch.html` | セレクタ指定なしで画面の80%以上を覆うオーバーレイマスク(`z-index>=100`)の解除を自動検知すること。 |
| <sub>FRM-01</sub> | Wait-WebElementInFrame | FrameSelector:="#mce_0_ifr",<br>ElementSelector:="body#tinymce" | `03_table_data.html`<br>(公開サイト検証) | 同一オリジンiframe内部の要素が出現・可視化されるまで透過待機できること。 |

#### 2.3 標準DOM操作・要素取得 (CSS / XPath)
| テストID | コマンド / 関数名 | パラメータ例・主な仕様 | 検証対象シナリオ | 期待される動作・合格判定基準 |
| :--- | :--- | :--- | :--- | :--- |
| <sub>ACT-01</sub> | Set-WebTextInput /<br>Set-WebXPathTextInput | Selector:="#txtInput", Value:="..."<br>XPath:="//input[@id='txtInput']" | `01_basic_form.html`<br>05, 06 | 指定した入力欄に文字列が挿入され、`input` / `change` イベントが発火すること。 |
| <sub>ACT-02</sub> | Select-WebDropdown | Selector:="#selDept", Value:="D02" | `01_basic_form.html` | `<select>` 要素のドロップダウン項目(指定Value)が選択され、`change` イベントが発火すること。 |
| <sub>ACT-03</sub> | Set-WebCheckbox | Selector:="#chkAgree", State:=False | `01_basic_form.html` | チェックボックスの現在状態を判定し、目標状態(`True` / `False`)へ正確に切り替えられること。 |
| <sub>ACT-04</sub> | Invoke-WebClick /<br>Invoke-WebXPathClick | Selector:="#btnApply"<br>XPath:="//button[@id='btnApply']" | 01, 02, 04, 05, 06 | ボタンやリンク、チェックボックスのクリックイベントが正常に発火すること。 |
| <sub>ACT-05</sub> | Invoke-WebClickInFrame | FrameSelector:="#mce_0_ifr",<br>ElementSelector:="body#tinymce" | `03_table_data.html`<br>(公開サイト検証) | 指定したiframe内部の要素を中央へスクロールしてクリックできること。 |
| <sub>GET-01</sub> | Get-WebUrl / Get-WebTitle | (なし) | `01_basic_form.html` | 現在表示中の絶対URLおよびページタイトル文字列を正確に取得できること。 |
| <sub>GET-02</sub> | Get-WebText /<br>Get-WebXPathText | Selector:="#lblDisplay"<br>XPath:="//input[@id='deptName']" | `01_basic_form.html`<br>`06_popup_parent.html` | 要素の表示テキスト(`innerText`)または入力欄の現在値(`value`)を正確に取得できること。 |
| <sub>GET-03</sub> | Test-WebElement | Selector:="#txtInput", TimeoutSec:=3 | `01_basic_form.html` | 要素の有無を例外停止させずに `"True"` / `"False"` の文字列として取得できること。 |
| <sub>GET-04</sub> | Get-WebAttribute | Selector:="#chkAgree",<br>Attribute:="checked" / "placeholder" | `01_basic_form.html` | HTML属性値および `checked` / `readonly` 等の動的DOMプロパティ状態を取得できること。 |
| <sub>TBL-01</sub> | Export-WebTableToCsv | Selector:="#sampleTable",<br>FileName:="" / "Ch1_ExportedTable.csv" | `03_table_data.html`<br>`05_business_batch.html` | テーブル全行・列データが `<R>` (行)・`<T>` (列) 区切り文字列としてメモリ展開およびCSV保存できること。 |

#### 2.4 高度なDOM操作・専用拡張・ダイアログ制御 (Robust DOM / CDP / CustomUI)
| テストID | コマンド / 関数名 | パラメータ例・主な仕様 | 検証対象シナリオ | 期待される動作・合格判定基準 |
| :--- | :--- | :--- | :--- | :--- |
| <sub>ROB-01</sub> | Get-WebCssSelectorHint | XPath:="//*[...][contains(.,'ニュース')]" | `08_robust_dom.html` | 非表示の同名ダミー要素を弾き、可視要素(`isVisible`)から一意のCSSセレクタを逆生成できること。 |
| <sub>ROB-02</sub> | Invoke-WebSafeClick | Selector:="#news-main-btn" | `08_robust_dom.html` | 要素を画面中央へスクロールさせ、最終可視性チェックをパスした上で安全にクリックできること。 |
| <sub>DLG-01</sub> | Enable-WebDialogHandler | Action:="Accept" | `05_business_batch.html`<br>`08_robust_dom.html` | 画面上で発火する `window.alert` 等の標準ダイアログを画面停止させず即座に自動応答すること。 |
| <sub>DLG-02</sub> | Get-WebDialogText | (なし) | `05_business_batch.html`<br>`08_robust_dom.html` | 自動応答したダイアログのメッセージ本文を取得し、内部保持変数をクリアできること。 |
| <sub>CUS-01</sub> | Invoke-WebIpkFuncClick | FuncNumber:=11 | `05_business_batch.html` | ファンクション要素（`#FUNC11`）を特定し、前項目のフォーカス確定を伴ってクリックできること。 |
| <sub>CDP-01</sub> | Invoke-CdpCommand | Method:="Browser.getVersion" | `01_basic_form.html`<br>`08_robust_dom.html` | WebSocket(9222)へ接続し、CDPプロトコル経由で直接ブラウザ情報を取得できること。 |
| <sub>CDP-02</sub> | Invoke-WebView2NativeScript /<br>Invoke-CdpScript | Js:="return navigator.userAgent;"<br>Js:="return document.title;" | `01_basic_form.html` | Native APIおよびCDP `Runtime.evaluate` の双方でJavaScriptを評価し、戻り値を取得できること。 |
| <sub>CDP-03</sub> | Set-CdpNativeTextInput /<br>Invoke-CdpNativeClick | Selector:="#txtInput", Value:="..."<br>Selector:="#btnApply" | `01_basic_form.html` | OSレベルの物理キーストローク・マウスイベントをCDP経由で直接エミュレートできること。 |

#### 2.5 ポップアップ（仮想タブ）制御・ダウンロード
| テストID | コマンド / 関数名 | パラメータ例・主な仕様 | 検証対象シナリオ | 期待される動作・合格判定基準 |
| :--- | :--- | :--- | :--- | :--- |
| <sub>TAB-01</sub> | List-Tabs | (なし) | `06_popup_parent.html` | 子画面起動時(2件)および `window.close()` 自動破棄後(1件)の全タブ情報をJSON配列で取得できること。 |
| <sub>TAB-02</sub> | Switch-TabByTitle | TitleSubstring:="部門検索" / "伝票入力" | `06_popup_parent.html` | ポップアップ起動後、タイトル部分一致で操作対象タブを子画面・親画面へ切り替えられること。 |
| <sub>SCR-01</sub> | Invoke-WebScript | Js:="return document.getElementById..." | `06_popup_parent.html` | JavaScriptを実行し、子画面から親画面の入力欄に引き継がれた値を取得・検証できること。 |
| <sub>DL-01</sub> | Enable-SilentDownload | DownloadDirectory:="...", FileName:="..." | `04_file_download.html`<br>`07_pdf_embed.html` | OSの「名前を付けて保存」ダイアログを抑制し、保存先フォルダとファイル名を事前予約できること。 |
| <sub>DL-02</sub> | Get-WebEmbedPdfUrl | (なし) | `07_pdf_embed.html` | `<embed>` タグの `src` 属性から、対象PDFの絶対URLを動的に抽出できること。 |
| <sub>DL-03</sub> | Invoke-WebFetchDownload | TargetUrl:="file:///.../sample_report.pdf" | `07_pdf_embed.html` | PDFビューアのUIを介さず、Fetch API(Data URI変換対応)により裏側からダウンロードを発火させること。 |
| <sub>DL-04</sub> | Wait-FileDownload | FilePath:="...", TimeoutSec:=30 | `04_file_download.html`<br>`07_pdf_embed.html` | `.crdownload` の消失および排他ロック解除を監視し、ファイル保存完了を確認できること。 |

#### 2.6 デバッグ・証跡エクスポート
| テストID | コマンド / 関数名 | パラメータ例・主な仕様 | 検証対象シナリオ | 期待される動作・合格判定基準 |
| :--- | :--- | :--- | :--- | :--- |
| <sub>DBG-01</sub> | Write-DebugTextFile | Text:="...", FileName:="DebugMemo_..." | `08_robust_dom.html` | 任意のデバッグコメントや状態メモがテキストファイルへ追記保存されること。 |
| <sub>DBG-02</sub> | Export-WebHtml | Prefix:="WebHtml" | `08_robust_dom.html` | 同一オリジンiframe構造を含む、画面全体のHTMLソースが保存されること。 |
| <sub>DBG-03</sub> | Export-WebScreenshot /<br>Export-WindowScreenshot | Prefix:="WebScreenshot"<br>Prefix:="WindowScreenshot" | `08_robust_dom.html`<br>エラー発生時等 | ブラウザ描画領域および外枠を含むウィンドウ全体の画像(PNG)が保存されること。 |
| <sub>DBG-04</sub> | Export-WebElementsToCsv | FileName:="WebElements_...csv" | `08_robust_dom.html` | 画面内の操作可能な全要素(`input`, `button`, `a` 等)の属性値や可視状態がCSV一覧として出力されること。 |
| <sub>DBG-05</sub> | Export-WebFrameTreeToCsv | FileName:="WebFrameTree_...csv" | `08_robust_dom.html` | ページ内に存在するiframe/frameのネスト階層構造がツリー形式でCSV化されること。 |
| <sub>DBG-06</sub> | Export-WindowHierarchyToCsv | FileName:="WindowHierarchy_...csv" | `08_robust_dom.html` | OS上で起動している全ウィンドウのプロセス名・ハンドル・タイトル一覧がCSV出力されること。 |
| <sub>DBG-07</sub> | Export-WebDomSnapshot /<br>Export-WebLayoutDump | Prefix:="DomSnapshot"<br>Prefix:="LayoutDump" | `08_robust_dom.html`<br>(CDP有効時) | CDP経由で画面上のDOMツリー・スタイル・絶対座標およびレイアウトメトリクスがJSON保存されること。 |
