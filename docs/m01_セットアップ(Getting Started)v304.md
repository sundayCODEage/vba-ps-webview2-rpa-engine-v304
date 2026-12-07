<h4 align="center">🚀 セットアップ (Getting Started) v304</h4>

<p align="right">
  更新日: 2026年11月29日<br>
  作成者: System beginner &amp; AI Collaborator (Gemini)
</p>

#### 1.1 ディレクトリ構成

```text
📁
 ├── 📁 docs/                    # ドキュメント・仕様書・テスト検証記録
 ├── 📁 src_PowerShell/          # PowerShell モジュール (Core・基幹4・拡張8) 群
 ├── 📁 src_VBA/                 # Excel VBA クラス・標準モジュール・ユーザーフォーム
 ├── 📁 sandbox/                 # テスト用ローカルHTML群
 │    ├── 01_basic_form.html                ( 標準Webフォーム操作とXPath/CSS/CDP比較 )
 │    ├── 02_async_load.html                ( 非同期要素の出現待機 ＆ ローディング非表示待機 )
 │    ├── 03_table_data.html                ( テーブルデータのCSV抽出 ＆ iframe操作テスト )
 │    ├── 03_frame_child.html               ( iframeテスト用の子ドキュメント )
 │    ├── 04_file_download.html             ( 標準的なファイルダウンロード制御 )
 │    ├── 05_business_batch.html            ( 業務システム特有のバッチ監視 ＆ 動的ポーリング待機 )
 │    ├── 06_popup_parent.html              ( 親画面からポップアップ子画面の呼び出し ＆ 復帰待機 )
 │    ├── 06_popup_child.html               ( ポップアップ子画面側の操作と自動破棄検証 )
 │    ├── 07_pdf_embed.html                 ( Fetch APIによる内蔵PDFビューアからの裏側サイレント保存 )
 │    ├── 08_robust_dom.html                ( レスポンシブな隠し要素の回避・可視判定・証跡出力テスト )
 │    ├──
 │    ├── 🚀 テストコード公開サイト・拡張機能用（補足）
 │    ├── 10_shadow_dom.html                ( Shadow DOM 操作テスト )
 │    ├── 11_overlay_mask.html              ( 画面オーバーレイ（マスク）待機テスト )
 │    ├── 12_scroll_shadow_dom.html         ( スクロール / Shadow DOM / モダンUI / 動的要素 ※DevTools兼用 )
 │    ├── 13_popup_dl_and_custom_ui.html    ( 仮想タブ自動DL ＆ 業務複合UI・オーバーライト検証 )
 │    ├── 14_dialog_key_netidle.html        ( 標準ダイアログ自動応答 / キー送信 / NetworkIdle待機 )
 │    ├── 15_batch_form_and_paged_table.html( 一括フォーム入力 Set-WebFormBatch / 自動ページめくり抽出 )
 │    ├──
 │    ├── sample_report.pdf                 ( Fetchダウンロードテスト用のダミーPDFファイル )
 │    └── style_common.css                  ( テスト用HTML共通のスタイル定義 )
 ├── 📁 Libs/                    # WebView2 DLL配置用フォルダ (必須)
 └── 📊 sample_rpa_test304.xlsm  # Excel VBA ( テストシナリオ・要素ピッカー同梱 )
```

#### 🧪 sandbox（_ローカルHTMLでのテスト_）

<details>
  <summary>&emsp;🔍 <i> <b>sandbox Screens: </b> ローカルHTMLテスト画面 ( 01 ～ 08 )</i></summary>

  ![プレビュー画像](/docs/screenshot/sandboxT1_01-08_cropped.png)

</details>

<details>
  <summary>&emsp;🔍 <i> <b>sandbox Screens: </b> ローカルHTMLテスト画面 ( 10 ～ 15 )</i></summary>

  ![プレビュー画像](/docs/screenshot/sandboxT2_10-15_cropped.png)

</details>

#### 1.2 RPA実行ルートフォルダ

```text
📁 [RPA実行ルートフォルダ]
 ├─ Ps_Engine_Core_v304.ps1          ( 司令塔・ルーター・Win32API/UIA一括ロード )
 │
 ├─ [基幹モジュール] ( ブラウザ起動と通信に必須の4ファイル )
 │   ├─ Lib-WebJS_v304.ps1           ( ブラウザ全画面へのJS自動注入ユーティリティ )
 │   ├─ Lib-WebView2_Init_v304.ps1   ( ブラウザ画面生成・仮想タブ管理・クラッシュ保護 )
 │   ├─ Lib-WebView2_Native_v304.ps1 ( Native API通信・指数バックオフリトライ )
 │   └─ Lib-WebCDP_v304.ps1          ( WebSocket・CDP高速通信 )
 │
 ├─ [拡張モジュール] ( 用途に応じた機能群・計8ファイル )
 │   ├─ Lib-WebAction1_v304.ps1      ( 画面遷移・待機・情報取得 )
 │   ├─ Lib-WebAction2_v304.ps1      ( DOM操作・入力・キー送信・DL・ダイアログ制御 )
 │   ├─ Lib-WebXPath_v304.ps1        ( XPath操作・表記揺れ正規化 )
 │   ├─ Lib-WebDebug_v304.ps1        ( DOMスナップショット・結合対応テーブルCSV・証跡保存 )
 │   ├─ Lib-DesktopUIA_v304.ps1      ( OSネイティブ・Win32API物理操作・保存ダイアログ制御 )
 │   ├─ Lib-DevTools_v304.ps1        ( GUIピッカー・座標逆引き・セレクタ生成 )
 │   ├─ Lib-WebSafeAction_v304.ps1   ( 可視性確認クリック・透過ホバーハイライト・セレクタ解決診断 )
 │   └─ Lib-WebCustomUI_v304.ps1     ( 業務複合UI制御・一括フォーム入力・複数ページ表抽出 )
 │
 ├─ 📊 実行用マクロファイル.xlsm     ( VBA司令塔 )
 │
 ├── [ Libs ]                        ( WebView2関連DLL: Core, WinForms, Loader )
 ├── [ sandbox ]                     ( テスト用ローカルHTML群 )
 ├── [ Logs ]               *自動作成 ( 実行ログ・スクショ・証跡出力先: 5世代自動ローテーション )
 ├── [ RPA_Downloads ]      *自動作成 ( テスト用ダウンロード出力先 )
 └── [ UserData ]           *自動作成 ( WebView2独立ユーザーデータフォルダ: 通常Edgeと環境分離 )
```

> [!IMPORTANT]
> **配置フォルダのパスに関する注意（角括弧 `[ ]` の禁止）:**<br>
> PowerShell 5.1 の DLL ロード処理（`Add-Type -Path` 等）は角括弧 `[` `]` をワイルドカード記号として解釈するため、本エンジン一式を配置するローカルフォルダのパスには `[` `]` を含めないでください（例: `C:\work\[v304]\` は不可、`C:\work\rpa_v304\` は可）。<br>
> ※ 操作対象のダウンロードファイル・各種証跡出力ファイル名（例: `[2026]帳票.csv`）は `-LiteralPath` で対応済みのため問題ありません。

#### 1.3 外部依存ライブラリの準備

1. **VBA-JSON v2.3.1 (`JsonConverter.bas`) の準備**

> [!NOTE]
> プロセス間通信におけるJSON解析のため、VBE（Visual Basic Editor）の参照設定にて **`Microsoft Scripting Runtime`** の有効化が必須です。  
> `[ツール]` → `[参照設定]` → **`Microsoft Scripting Runtime`** にチェックを入れてください。

2. **WebView2 DLL群の配置 (`Libs` フォルダ)**  
   WebView2をWinFormsで駆動させるための以下3ファイルを `Libs` フォルダに配置してください（NuGet等から取得できます）。
   * **`Microsoft.Web.WebView2.Core.dll`:** （基本コア）
   * **`Microsoft.Web.WebView2.WinForms.dll`:** （UI表示用）
   * **`WebView2Loader.dll`:** （PC内のEdgeランタイム本体と接続するネイティブDLL。PowerShellから直接ロードはされませんが配置必須）

> [!NOTE]
> 同梱ツール「**WebView2 DLL 自動セットアップ**」を実行することで、上記3つのDLLが自動ダウンロードされ `Libs` フォルダへ格納されます（※必要に応じて最新バージョンを確認してください）。

<details>
  <summary>&emsp;💻 <i>( <b>PowerShell:</b> WebView2 DLL 自動セットアップ実行例 )</i></summary>

```text
==================================================
 WebView2 DLL セットアップツール
==================================================
現在の実行ディレクトリ: C:\●●\RPA-TEST

【注意】ここはRPAプロジェクトのルートフォルダではない可能性があります。
 本来は 'sandbox' や 'Libs' フォルダが存在する階層で実行する必要があります。
このまま現在の場所に Libs フォルダを作成して処理を続行しますか？ (Y/N): y

--- WebView2 コンポーネント取得開始 ---
Target Version: 1.0.4370.26
1. Downloading WebView2 SDK from NuGet... [Success]
2. Extracting package... [Success]
3. Installing DLLs to Libs folder...
  -> Microsoft.Web.WebView2.Core.dll... [Done]
  -> Microsoft.Web.WebView2.WinForms.dll... [Done]
  -> WebView2Loader.dll... [Done]
4. Cleaning up temporary files... [Done]

セットアップ完了！
以下のファイルが D:\TTTアルゴン\Libs に配置されました:

Name                                Length
----                                ------
Microsoft.Web.WebView2.Core.dll     703328
Microsoft.Web.WebView2.WinForms.dll  38752
WebView2Loader.dll                  195424

Enterキーを押して終了してください...:
```

</details>

---

#### 2.1 [実行用マクロファイル] の構成

```text
📊 sample_rpa_test.xlsm               # VBA ( テストシナリオ・要素ピッカー同梱 )
 ├─ [クラスモジュール]
 │   └─ Ps_Engine.cls                 ( プロセス通信とAPI実行を担うRPAエンジンのコアクラス )
 ├─ [標準モジュール（共通基盤）]
 │   ├─ JsonConverter.bas             ( VBA-JSON v2.3.1: VBAでのJSONシリアライズ/パース )
 │   └─ Ps_Bridge.bas                 ( CreateParams・ParseRpaError・ウィンドウ前面化等 )
 ├─ [標準モジュール（テストシナリオ）]
 │   ├─ Mod_TestRun_sandboxローカル.bas ( ローカルHTML検証 T1〜T2-4 )        / Test_Run0_Sandbox
 │   ├─ Mod_TestRun1_Base一般的な.bas   ( 公開サイト検証 Part 1〜10 )        / Test_Run1_Base
 │   ├─ Mod_TestRun2_Base少し高度.bas   ( 応用DOM・DL検証 Part 11〜21 )      / Test_Run2_Base
 │   ├─ Mod_TestRun3_Base拡張機能.bas   ( 仮想タブDL・複合UI・v304拡張 Part 22〜25 ) / Test_Run3_Base
 │   ├─ Mod_TestRun_Regression検証.bas  ( エッジケース・異常系回帰 Part 91〜94 ) / Test_Run_Regression検証
 │   ├─ Mod_TestDevTools.bas           ( 画面情報エクスポート＆要素ピッカー ) / Test_DevTools
 │   ├
 │   └─  Mod_RPA_Challengeデータ同梱.bas ( RPAチャレンジ: 個別XPath / 一括Batch比較 ) / Test_RPAchallenge
 └─ [フォーム]
     └─ UserForm_Picker.frm           ( GUI要素ピッカー・タブ切替・エクスポート操作画面 )
```

---

#### 3.1 [実行ログファイルの例]

```text
<2026-11-dd hh:00:10> <Info> [System] 情報: Browser/ Width-Height (1920) - (1020) | DPR: 1.25
👉 VBA側から指定: If Not rpaEngine.StartEngine(sessionId, enginePath, useCdpPort, True) Then
                      <Info> [Engine] 実行: 関数名 | Params: { パラメータ } / False: パラメータを出力しない。
<2026-11-dd hh:00:10> <Info> [System] 情報: 開発モードスイッチ (True)
<2026-11-dd hh:00:10> <Info> [System] 情報: 通信モードスイッチ (9222)
<2026-11-dd hh:00:10> <Success> [System] 成功: モジュールをロード (Lib-WebJS_v304.ps1)
<2026-11-dd hh:00:10> <Info> [System] 開始: ブラウザシステムの初期化 ...
<2026-11-dd hh:00:10> <Success> [System] 成功: DLLロード (Microsoft.Web.WebView2.Core.dll Version: 1.0.4370.26)
<2026-11-dd hh:00:10> <Success> [System] 成功: DLLロード (Microsoft.Web.WebView2.WinForms.dll Version: 1.0.4370.26)
<2026-11-dd hh:00:11> <Info> [System] 起動モード: CDP有効 (Port: 9222)
<2026-11-dd hh:00:12> <Success> [System] 成功: WebView2エンジン初期化およびJS自動注入
<2026-11-dd hh:00:12> <Info> [System] 情報: 接続先ランタイム (Version: 158.0.4370.61)
<2026-11-dd hh:00:12> <Success> [System] 成功: モジュールをロード (Lib-WebView2_Init_v304.ps1)
<2026-11-dd hh:00:12> <Success> [System] 成功: モジュールをロード (Lib-WebView2_Native_v304.ps1)
<2026-11-dd hh:00:13> <Success> [System] 成功: モジュールをロード (Lib-WebAction1_v304.ps1)
<2026-11-dd hh:00:13> <Success> [System] 成功: モジュールをロード (Lib-WebAction2_v304.ps1)
<2026-11-dd hh:00:13> <Success> [System] 成功: モジュールをロード (Lib-WebXPath_v304.ps1)
<2026-11-dd hh:00:13> <Success> [System] 成功: モジュールをロード (Lib-WebDebug_v304.ps1)
<2026-11-dd hh:00:13> <Success> [System] 成功: モジュールをロード (Lib-DesktopUIA_v304.ps1)
<2026-11-dd hh:00:13> <Success> [System] 成功: モジュールをロード (Lib-DevTools_v304.ps1)
<2026-11-dd hh:00:13> <Success> [System] 成功: モジュールをロード (Lib-WebSafeAction_v304.ps1)
<2026-11-dd hh:00:13> <Success> [System] 成功: モジュールをロード (Lib-WebCustomUI_v304.ps1)
<2026-11-dd hh:00:13> <Success> [System] 成功: モジュールをロード (Lib-WebCDP_v304.ps1)
<2026-11-dd hh:00:17> <Info> [System] 情報: CDPポート (9222) の状態 - Listen (127.0.0.1)
<2026-11-dd hh:00:18> <Info> [System] 情報: 親プロセス監視開始 (PID: 13552, Name: EXCEL)
👉 起動完了
<2026-11-dd hh:00:25> <Info> [Engine] 実行: Invoke-WebNavigation | Params: {"Url":"https://●●●/"}
<2026-11-dd hh:00:25> <Info> [Engine] 実行: Wait-WebDocumentReady | Params: {"TimeoutSec":15}
<2026-11-dd hh:00:28> <Info> [P01] URL更新: https://●●●/
<2026-11-dd hh:00:32> <Info> [Engine] 実行: Set-WebHoverHighlight | Params: {"Enable":true}
<2026-11-dd hh:00:35> <Info> [Engine] 実行: Set-WebHoverHighlight | Params: {"Enable":false}
<2026-11-dd hh:00:35> <Info> [Engine] 実行: Invoke-UiaRecordStep | Params: {"WaitSec":0,"UsePointReverse":true}
👉 基本的にコマンドの実行・エラー情報等、必要以上にはログを出力しない。
```
