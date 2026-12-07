<p align="left">
  <sub>
  <a href="./README.md">🏠 トップ (README) へ戻る</a> ｜ <a href="./README_Extensions.md">🧩 拡張モジュール＆オーバーライト編 (README_Extensions) へ進む</a>
  </sub>     
</p>

<h3 align="center">汎用RPA操作エンジン (VBA × PowerShell × WebView2 Hybrid-Engine / v304)</h3>

<p align="right">
  <sub>更新日: 2026年12月6日 / 作成者: System beginner &amp; AI Collaborator (Gemini)</sub>
</p>

<p align="center">
  <img src="/docs/images/engine_core_anim_Light.svg" width="820" alt="RPA Engine Core Architecture Demo">
</p>
<h5 align="center">RPA Engine Core Architecture Demo</h5>

---

### 🚀 概要 (Overview)

レガシーなイントラネット業務システム（財務会計システム等）から、Shadow DOM、多段iframe、動的生成UIなどのDOM構造を持つWebアプリケーションまでを操作するための汎用RPAエンジンです。  
ブラウザ更新に伴う外部WebDriver（Selenium等）のバージョン不一致や、専用ソフトウェアのインストール作業を不要とし、Windows標準の **PowerShell 5.1** と **WebView2ランタイム**（および同梱のDLLファイル配置）で稼働します。

また、開発者ツール（F12）が制限された業務端末でのシナリオ作成を補助するため、マウスポインタ位置からセレクタと座標を逆引きしてVBA向けコマンド情報を自動生成する **要素ピッカー（DevToolsモジュール）** を備えています。

* **標準ダイアログ自動応答 (Enable-WebDialogHandler `/` Get-WebDialogText):** WebView2ネイティブイベントとJSフック（`_rpaDialogConfig`）のハイブリッド機構により、`alert` / `confirm` / `prompt` による画面停止を防ぎ、応答（`Accept` / `Dismiss` / 入力値）とメッセージ本文取得を即座に実行します。
* **OSフォーカス非依存のキー送信 (Send-WebKey):** ブラウザが背面に隠れていても、対象要素へ `Enter`・`Tab`・`F1`〜`F12` 等のキーボードイベント（`key` / `code` / `keyCode` 両対応）を直接ディスパッチします。
* **非同期通信の静止待機 (Wait-WebNetworkIdle):** ローディングマスクを表示せずに裏側で走る fetch / XMLHttpRequest（および直後の遅延タイマー）を自動追跡（`_rpaNetTracker`）し、固定 Sleep なしで通信完了と静止を待機します。
* **複数項目の一括高速入力 (Set-WebFormBatch):** 2層構造和暦日付・`readonly` ペア要素・プルダウン・チェックボックスを含む複数項目を1回のJSON送信で一括更新します。
* **複数ページ表の自動めくり結合 (Export-WebPagedTableToCsv):** 次ページボタンの終端（`disabled` 等）を検知するまで自動ページ送りし、見出し重複を除いて単一のCSV・VBA配列へ結合抽出します。
* **業務複合UI制御 (Set-WebIpkDateInput `/` Set-WebPairedInput `/` Invoke-WebIpkFuncClick):** 2層構造和暦日付コンポーネントやフォーカス受けダミーボタンを確実に操作します（詳細は [README_Extensions.md](./README_Extensions.md) を参照）。
* **仮想タブ設定の自動継承 ＆ エンジン基盤の安定化:** 新規仮想タブ生成時に親画面の「サイレントDL設定」および「ダイアログ自動応答設定」を自動継承します。あわせて Invoke-UiaSafeSaveAs のWin32API直接捕捉化（PDFビューアでのUIAタイムアウト解消）、画面外要素の自動スクロール物理フォールバック、DPI物理矩形キャプチャ、例外パース（ParseRpaError）の丸括弧ネスト深度解析を実装しています。

---

### 🔍 要素ピッカー デモ (DevTools Picker)

<p align="center">
  <img src="/docs/images/picker_demo_anim_Light.svg" width="820" alt="DevTools Picker Animation Demo">
</p>
<h5 align="center">DevTools Picker Animation Demo</h5>

| 項目 | 内容 |
| :--- | :--- |
| <sub>① Shadow DOM内のセレクタ生成と安定性テスト</sub> | <sub>`el.getRootNode()`（ShadowRoot基準）で一意性を判定し、ShadowRoot外の親要素への誤捕捉を防ぎます。IDやクラスがない要素でも `DOMUtils.generateCssSelector` で階層CSSセレクタを生成し、`deepQuerySelector` による3回連続の安定性テストまで一貫して動作します。</sub> |
| <sub>② 同一オリジンiframe内の座標算出</sub> | <sub>`getAbsoluteBoundingBox` により、親フレーム（`win.frameElement`）の枠オフセットを `window.top` まで再帰的に加算し、トップ画面基準の絶対論理座標および物理Client座標を算出します。</sub> |
| <sub>③ 透過・隠蔽UI（モダンUI）の判別</sub> | <sub>本来の `<input>` が透明化・サイズ0で隠蔽されているモダンUIにおいて、`isSubstitutable` 関数により可視サイズ（幅・高さ・不透明度）を検証し、画面上に表示されている装飾要素（`<span>` 等）を捕捉します。</sub> |
| <sub>④ リアルタイム・ホバーハイライト</sub> | <sub>マウス移動（`mousemove`）に追従し、Shadow DOMや同一オリジンiframe内部の要素も赤枠でリアルタイムに表示します。</sub> |
| <sub>⑤ ピッカー取得時の通信負荷と応答速度</sub> | <sub>UIA要素確定後のオンデマンド取得へ統一し、座標逆引き（PointReverse）優先時はDOMスナップショット取得を省略（応答約1秒）。ルートB移行時も `layout.bounds` 一括展開と非表示要素の `BoxModel` 通信スキップで高速化しています。</sub> |

---

### ✨ 主要な設計方針 (Core Concepts)

* **インストーラー不要のポータブル構成 (Portable Operation)**  
  インストーラーの実行や管理者権限を必要とせず、スクリプトと必要ライブラリ（`Libs` フォルダ内のWebView2 DLL群および `JsonConverter.bas`）の配置のみで稼働します。制限のある端末環境でも運用可能です。
* **複数制御方式の併用 (Native + CDP + UIA)**  
  JavaScriptによるDOM操作が機能しないWeb要素に対し、CDP（Chrome DevTools Protocol）や UIAutomation / Win32 API を用いたOSレベルの物理操作（自動スクロール補正付きマウスクリック・キーボード入力）へフォールバックします。
* **「基幹」と「拡張」のモジュール分離 (Core & Extension Architecture)**  
  ブラウザ起動と通信を担う「基幹モジュール」と、用途に応じた「拡張モジュール」にファイルを分離しています。Win32 APIやアセンブリのロードは `Ps_Engine_Core_v304.ps1` に集約しています。
* **JSONによる型と状態の維持 (Type Retention)**  
  VBA ⇔ PowerShell ⇔ JavaScript のプロセス間通信において、通信データをJSONペイロードに規格化しています。また、動的パラメータは Base64エンコード（ConvertTo-JsSafeBase64）を介して受け渡すことで構文エラーを防ぎ、10種の構造化エラー型（New-EngineException `/` ParseRpaError）に基づいたエラーハンドリングを行います。

---

### 🏗️ アーキテクチャ図解 (Architecture)

プロセス間の独立性を保ちながら、標準入出力（パイプ）を介して非同期・疎結合に同期をとります。

```text
  +-------------------------------------------------------------+
  |                         VBA (Excel)                         |
  |  - JSONペイロード送信 ／ 応答待ち・タイムアウト監視             |
  +------------------------------+------------------------------+
                                 | (標準入出力パイプ通信)
                                 v
  +-------------------------------------------------------------+
  |               PowerShell 5.1 (Ps_Engine_Core)               |
  |  - Win32 API一括ロード ／ JSONルーティング / 例外パース        |
  +------------------------------+------------------------------+
                   (ドットソース結合モジュール群)
              | (基幹モジュール)                 | (拡張モジュール)
              v                                  v
  +-----------------------+              +----------------------+
  | WebView2_Init/Native  |              | WebAction / WebXPath |
  | WebCDP / WebJS        |              | DesktopUIA / DevTools|
  |                       |              | WebDebug / SafeAction|
  |                       |              | CustomUI             |
  +-----------------------+              +----------------------+
                 WebView2 フォーム・ブラウザコア
              |                                  |
              | (経路A: Native制御)               | (経路B: CDP / UIA制御)
              | - ExecuteScriptAsync             | - WebSocket通信 / Win32 API
              v                                  v
  +-------------------------------------------------------------+
  |    ターゲットWebページ (DOM / iframe / Shadow DOM) / OS       |
  +-------------------------------------------------------------+
```

---

### ⚡ クイックスタート (VBA記述イメージ)

VBA側からは、多段iframeやShadow DOMの階層を個別に指定することなく、共通のコマンド形式でWeb画面を操作できます。

```vba
Dim rpaEngine As New Ps_Engine

' 1. エンジンの起動 (標準Nativeモード: 0 / CDP高速通信モード: 9222)
rpaEngine.StartEngine "SESSION_01", ThisWorkbook.Path & "\Ps_Engine_Core_v304.ps1", 9222, True

' 2. ページ遷移と読み込み待機 (同一オリジンiframeのDOM完了まで再帰チェック)
rpaEngine.RunAction "Invoke-WebNavigation", CreateParams("Url", "https://example.com/login")
rpaEngine.RunAction "Wait-WebPageLoad"

' 3. 標準ダイアログ(alert/confirm/prompt)の自動応答設定とフォーム入力・キー送信
rpaEngine.RunAction "Enable-WebDialogHandler", CreateParams("Action", "Accept")
rpaEngine.RunAction "Set-WebTextInput", CreateParams("Selector", "#deptCode", "Value", "20010")
rpaEngine.RunAction "Send-WebKey", CreateParams("Selector", "#deptCode", "Key", "Enter")

' 4. 非同期通信(Ajax/Fetch)の静止待機 ＆ ローディングマスク解除待機
rpaEngine.RunAction "Wait-WebNetworkIdle", CreateParams("IdleTimeMs", 500, "TimeoutSec", 10)
rpaEngine.RunAction "Wait-WebScreenUnlock", CreateParams("TimeoutSec", 30)

' 5. 複数ページのWebテーブルを自動ページめくりで一括結合・CSV保存＆VBA配列取得
Dim vbaData As String
vbaData = rpaEngine.RunAction("Export-WebPagedTableToCsv", CreateParams( _
    "Selector", "#tblExpense", _
    "NextButtonSelector", "#btnNextPage", _
    "FileName", "AllPages.csv"))

' 6. 終了時は明示的にシャットダウンしてプロセスとリソースを解放
rpaEngine.CloseEngine
```

---

### 🎯 主な機能 (Key Features)

#### 🛡️ Robust DOM (非表示要素の除外とクリック)
* **フェーズ1 (Get-WebCssSelectorHint):** XPath指定から画面上に表示されている要素を抽出し、CSSセレクタを逆算生成します。
* **フェーズ2 (Invoke-WebSafeClick):** `display: none` だけでなく、CSS透明度（`opacity`）や要素サイズ（幅・高さ）を評価し、画面中央へのスクロールと可視性確認を行ってからクリックを実行します。

#### 👻 多段iframe ＆ Shadow DOM の透過探索
WebView2の初期化フェーズにて、Shadow DOMを再帰探索する関数（deepQuerySelector）、同一オリジンiframeを透過探索する関数（utilFindInFrames）、非同期通信トラッカー（`_rpaNetTracker`）、標準ダイアログフック（`_rpaDialogConfig`）を AddScriptToExecuteOnDocumentCreatedAsync で自動注入します。

#### ⏱️ 画面挙動に応じた待機コマンドの使い分け
* **Wait-WebPageLoad（標準待機）:** 親画面および同一オリジン子iframeすべての `readyState === 'complete'` と安定化待機（300ms）を確認します。
* **Wait-WebDocumentReady（軽量待機）:** 子iframeの再帰待機や追加安定化待機を省略し、親ドキュメント自身の `readyState === 'complete'` を確認した時点で即時復帰します。
* **Wait-WebScreenUnlock `/` Wait-WebXPathElementDisappear（マスク待機）:** 画面全体を覆うオーバーレイマスクの解除を検知します。
* **Wait-WebNetworkIdle（非同期通信待機）:** fetch / XMLHttpRequest の実行中カウンタが0になり、指定ミリ秒間静止するまで待機します。

#### 🧩 業務システム向け高速化・複合UI制御 (Lib-WebCustomUI)
* **一括高速入力 (Set-WebFormBatch):** 2層構造和暦日付・`readonly` ペア要素・プルダウン・チェックボックスを含む複数項目をJSON一括送信し、1項目あたり数十ミリ秒で更新します。
* **複数ページ表の自動結合 (Export-WebPagedTableToCsv):** 次ページボタンのクリック・Ajax更新待機・終端判定を自動で行い、結合セル展開（`ExpandMergedCells`）にも対応した単一データを出力します。
* **ダイアログ制御 ＆ 背面キー送信 (Enable-WebDialogHandler `/` Send-WebKey):** 画面停止を招くJS標準ダイアログを自動応答しつつ、OSフォーカスを奪わずにキーイベントを発火します。
* 👉 業務UI突破の詳細・オーバーライト機構・AIテンプレートは **[README_Extensions.md](./README_Extensions.md)** をご覧ください。

#### 🔍 OS・ブラウザ間の座標変換と要素ピッカー (DevTools)
マウスポインタ下の要素を画面上から取得し、セレクタとコマンド情報を出力するGUIピッカー機能を備えています。
* **リアルタイム・ホバーハイライト (Set-WebHoverHighlight):** マウス移動に追従し、Shadow DOMや同一オリジンiframe内部の要素を赤枠でハイライト表示します。
* **座標逆引きとUIA照合 (`PointReverse` ＆ `UIA-DOM`):** OS物理座標からDPR（ディスプレイ拡大率 125%等）とスクロール量、親iframeの枠オフセットを補正してDOM要素を特定します。また、本来の `<input>` が透明化・サイズ0で隠蔽されているモダンUIでは、可視サイズを持つ装飾要素（`<span>` 等）を判別して捕捉します。
* **セレクタ安定性テスト (Test-SelectorStability):** 要素取得直後にセレクタの連続存在確認テストを実行し、動的IDやDOM再描画によるセレクタの不整合を確認します。
* **セレクタ解決ルート診断 (Test-WebSelectorResolution):** フォームの `(TEST)` ボタンから、カーソル下要素に対する3ルート（PointReverse / UIA位置照合 / Fuzzy検索）の解決結果をシート非転記で一括比較します。

```mermaid
flowchart LR
    subgraph P1 ["Phase 1: 透過ホバー & 座標取得"]
        direction TB
        U1["🖱️ Set-WebHoverHighlight<br/>(Shadow/iframe透過赤枠)"] --> U2["📍 Invoke-UiaRecordStep<br/>(生マウス座標 / UIA取得)"]
    end

    subgraph P2 ["Phase 2: 3ルート探索 (Process-RecordAction)"]
        direction TB
        U2 --> R{"探索ルート分岐"}
        R -->|"Route A (優先)"| RA["🎯 PointReverse (座標逆引き)<br/>elementsFromPoint 貫通<br/>getRootNode + DOMUtils"]
        R -->|"Route B (代替)"| RB["🔎 UIA-DOM 照合<br/>CDP layout.bounds<br/>+ Fuzzy(編集距離)検索"]
        R -->|"Route C (OS枠)"| RC["🖥️ Desktop-UIA<br/>Build-FallbackStepCode<br/>/ Build-RpaStepCode"]
    end

    subgraph P3 ["Phase 3 & 4: 検証 & コード生成"]
        direction TB
        RA & RB & RC --> C1["📝 ConvertTo-RpaCommandCode<br/>(純粋CSS / XPath / BBox付与)"]
        C1 --> C2["✔ Test-SelectorStability<br/>(deepQuerySelector 3回連続検証)"]
        C2 & RC --> C3["📊 Excel シートへ自動転記"]
    end

    style U1 fill:#dc2626,stroke:#fff,color:#fff
    style RA fill:#4f46e5,stroke:#fff,color:#fff
    style RB fill:#0284c7,stroke:#fff,color:#fff
    style C2 fill:#16a34a,stroke:#fff,color:#fff
    style C3 fill:#217346,stroke:#fff,color:#fff
```

#### 📚 Fetch APIによるバックグラウンド保存 ＆ 仮想タブ管理
* **ダイアログを介さないファイル保存 (Enable-SilentDownload `/` Get-WebEmbedPdfUrl `/` Invoke-WebFetchDownload):** Edge内蔵のPDFビューア等で「名前を付けて保存」ダイアログの操作が不安定になるケースに対し、現在のセッション（Cookie等）を維持したまま Fetch API でバイナリデータを取得し、指定パスへ直接保存します。
* **ポップアップの仮想タブ化と設定継承:** window.open や `target="_blank"` の別ウィンドウ要求をインターセプトし、サイレントDL設定およびダイアログ自動応答設定を継承した仮想タブとして生成します。`window.opener` の親子関係を維持したまま操作し、window.close 時は自動でコントロールの破棄と親画面への復帰を行います。

---

### 📁 ディレクトリ構成 (Directory Structure)

システム一式を任意のローカルフォルダに配置するだけで稼働します。

```text
 [RPA実行ルートフォルダ]
 ├─ Ps_Engine_Core_v304.ps1        (司令塔・ルーター・Win32API/UIA一括ロード)
 │
 ├─✨ [基幹モジュール] (ブラウザ起動と通信に使用する4ファイル)
 │   ├─ Lib-WebJS_v304.ps1           (ブラウザ全画面へのJS自動注入ユーティリティ)
 │   ├─ Lib-WebView2_Init_v304.ps1   (ブラウザ画面生成・仮想タブ管理・クラッシュ保護)
 │   ├─ Lib-WebView2_Native_v304.ps1 (Native API通信・指数バックオフリトライ)
 │   └─ Lib-WebCDP_v304.ps1          (WebSocket・CDP通信)
 │
 ├─✨ [拡張モジュール] (用途に応じた機能群・計8ファイル)
 │   ├─ Lib-WebAction1_v304.ps1      (画面遷移・待機・情報取得)
 │   ├─ Lib-WebAction2_v304.ps1      (DOM操作・入力・キー送信・DL・ダイアログ制御)
 │   ├─ Lib-WebXPath_v304.ps1        (XPath操作・表記揺れ正規化)
 │   ├─ Lib-WebDebug_v304.ps1        (DOMスナップショット・結合対応テーブルCSV・証跡保存)
 │   ├─ Lib-DesktopUIA_v304.ps1      (OSネイティブ・Win32API物理操作・ダイアログ操作)
 │   ├─ Lib-DevTools_v304.ps1        (GUIピッカー・座標逆引き・セレクタ生成)
 │   ├─ Lib-WebSafeAction_v304.ps1   (可視性確認クリック・透過ホバーハイライト・セレクタ解決診断)
 │   └─ Lib-WebCustomUI_v304.ps1     (業務複合UI制御・一括フォーム入力・複数ページ表抽出)
 │
 ├─ 実行用マクロファイル.xlsm        (VBA司令塔: Ps_Engine.cls / Ps_Bridge.bas / UserForm_Picker)
 │
 ├─ [ Libs ]                         (WebView2関連DLL: Core, WinForms, Loader)
 │  ├─ Microsoft.Web.WebView2.Core.dll
 │  ├─ Microsoft.Web.WebView2.WinForms.dll
 │  └─ WebView2Loader.dll
 │
 ├─ [ sandbox ]                      (ローカル検証用テストHTML群: 01〜08, 10〜15)
 ├─ [ Logs ]                         (実行ログ・スクショ等の出力先: 5世代自動ローテーション)
 └─ [ UserData ]                     (WebView2独立ユーザーデータフォルダ: 通常Edgeと環境分離)
```

---

### 🛠️ 必要なもの (Requirements)

* Windows 10 / 11
* PowerShell 5.1 (Windows標準)
* Microsoft Edge WebView2 ランタイム
* Microsoft Excel (VBA環境)
* VBAライブラリ: VBA-JSON v2.3.1 (`JsonConverter.bas`)

> [!NOTE]
> VBEの `[ツール]` → `[参照設定]` にて **`Microsoft Scripting Runtime`** にチェックを入れてください。

---

### 📚 ドキュメント (Documentation) /docs

モジュール別の関数リファレンスや通信プロトコル、各テストの実行記録については以下のドキュメントを参照してください。

| カテゴリ | ドキュメントファイル(v304) | 内容 |
| :--- | :--- | :--- |
| 拡張ガイド | <sub>[README_Extensions.md](./README_Extensions.md)</sub> | 業務複合UI突破・オーバーライト機構・AI依頼用テンプレート |
| 導入ガイド | <sub>[m01_セットアップ(Getting Started).md](/docs/m01_%E3%82%BB%E3%83%83%E3%83%88%E3%82%A2%E3%83%83%E3%83%97(Getting%20Started)v304.md)</sub> | 初期配置、DLLの準備、Excel参照設定などの導入手順 |
| 総合仕様書 | <sub>[m02_rpa-Engine(開発・運用)仕様書.md](/docs/m02_rpa-Engine(%E9%96%8B%E7%99%BA%E3%83%BB%E9%81%8B%E7%94%A8)%E4%BB%95%E6%A7%98%E6%9B%B8v304.md)</sub> | 設計思想、座標変換の数理モデル、コーディング規約、全関数リファレンス |
| 関数テスト | <sub>[m03_Engine(関数TEST)ローカル.md](/docs/m03_Engine(%E9%96%A2%E6%95%B0TEST)%E3%83%AD%E3%83%BC%E3%82%AB%E3%83%ABv304.md)<br>[m04_Engine(関数TEST)公開サイト.md](/docs/m04_Engine(%E9%96%A2%E6%95%B0TEST)%E5%85%AC%E9%96%8B%E3%82%B5%E3%82%A4%E3%83%88v304.md) </sub>| 各モジュール関数の単体・結合テスト仕様（ローカル / 公開サイト） |
| シナリオ検証 | <sub>[m11_コードテスト(ローカルhtml).md](/docs/m11_%E3%82%B3%E3%83%BC%E3%83%89%E3%83%86%E3%82%B9%E3%83%88(%E3%83%AD%E3%83%BC%E3%82%AB%E3%83%ABhtml)v304.md)<br>[m12_コードテスト(公開サイト).md](/docs/m12_%E3%82%B3%E3%83%BC%E3%83%89%E3%83%86%E3%82%B9%E3%83%88(%E5%85%AC%E9%96%8B%E3%82%B5%E3%82%A4%E3%83%88)v304.md)<br>[m13_コードテスト(要素ピッカー).md](/docs/m13_%E3%82%B3%E3%83%BC%E3%83%89%E3%83%86%E3%82%B9%E3%83%88(%E8%A6%81%E7%B4%A0%E3%83%94%E3%83%83%E3%82%AB%E3%83%BC)v304.md)</sub> | Shadow DOM、マスク待機、PDFサイレントDL、<br>要素ピッカー座標テスト（T01〜T33）の実行記録 |

---

### 📜 ライセンス (License)

This project is licensed under the MIT License - see the [LICENSE](LICENSE) file for details.  
このプロジェクトは **MIT License** の下で公開されています。詳しくは [LICENSE](LICENSE) ファイルをご覧ください。  
本エンジンおよび各モジュールは、制限のある業務端末環境や日々の定型業務の自動化において、どなたでも自由にご利用・改変・組み込みしていただけます。

---

<sub>Keywords: Excel VBA / PowerShell 5.1 / WebView2 / 自作RPA / ブラウザ自動化 / Selenium不要 / WebDriver不要 / IEモード移行 / 多段iframe ＆ Shadow DOMの透過探索 / 要素ピッカー</sub>
