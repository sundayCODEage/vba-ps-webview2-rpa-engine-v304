<h3 align="center">汎用RPA操作エンジン (VBA × PowerShell × WebView2 Hybrid-Engine / v304)</h3>
<p align="center"><b>インストーラー不要・ポータブル稼働 ／ 要素ピッカー ＆ 業務UI拡張・AI開発テンプレート同梱</b></p>

<p align="right">
  <sub>更新日: 2026年12月6日 / 作成者: System beginner &amp; AI Collaborator (Gemini)</sub>
</p>

<p align="center">
  <img src="/docs/images/engine_core_anim_Light.svg" width="820" alt="RPA Engine Core Architecture Demo">
</p>
<h5 align="center">RPA Engine Core Architecture Demo</h5>

---

### 🚀 プロジェクト概要 (Overview)

レガシーなイントラネット業務システム（財務会計システム等）から、Shadow DOM・多段iframe・動的生成UIを含むWebアプリケーションまでを操作する汎用RPAエンジンです。  
外部WebDriver（Selenium等）のバージョン管理や管理者権限を伴うインストールを不要とし、Windows標準の **PowerShell 5.1** と **Microsoft Edge WebView2 ランタイム**（および同梱DLL配置）のみで稼働します。

本リポジトリは**「エンジン本体＋要素ピッカー」**と**「現場の独自UIに合わせて自分で拡張する機構＋AIテンプレート」**の2本柱で構成されています。詳細は以下のメインガイドをご覧ください。

---

### 📖 メインガイド（2本の詳細記事）

| 記事タイトル | 概要・主なトピック | リンク |
| :--- | :--- | :---: |
| ① 汎用RPA操作エンジン ＆ 要素ピッカー編 | **エンジンの全体設計・基本機能・GUI要素ピッカーの解説**<br>・Native / CDP / UIA のハイブリッド制御とアーキテクチャ<br>・v304新機能（標準ダイアログ自動応答・背面キー送信・NetworkIdle待機・仮想タブ設定継承）<br>・F12禁止環境向けの **要素ピッカー（Shadow DOM・iframe透過 / 安定性テスト）**<br>・VBAクイックスタート ＆ ディレクトリ構成 |  <sub>👉<br> [README_Engine.md](./README_Engine.md)</sub> |
| ② 拡張モジュール ＆ オーバーライト編 | **業務システム固有の難所UI突破・AIによる独自拡張手法の解説**<br>・基幹コード無改修で機能追加・上書きできる **ドットソース＆オーバーライト機構**<br>・2層構造和暦日付（`#dsp_` + `hidden`）・ダミーボタン（`#HJ-SET-FOCUSFUNCTIONxx`）の解決策<br>・6項目一括高速入力（Set-WebFormBatch）・複数ページ自動めくり（Export-WebPagedTableToCsv）<br>・最小トークンで独自拡張関数をAIに作らせる AI依頼用プロンプトテンプレート |  <sub>👉<br> [README_Extensions.md](./README_Extensions.md)</sub> |

---

### 🆕 v304 主なハイライト

* **標準ダイアログ自動応答 (Enable-WebDialogHandler `/` Get-WebDialogText)：** `alert` / `confirm` / `prompt` による画面停止をゼロにし、応答制御と本文取得を自動化。
* **OSフォーカス非依存キー送信 (Send-WebKey) ＆ 通信静止待機 (Wait-WebNetworkIdle)：** 背面ウィンドウでも `Enter` / `F1`〜`F12` を発火し、fetch / XHR の完了を固定 Sleep なしで検知。
* **業務高速化拡張 (Set-WebFormBatch `/` Export-WebPagedTableToCsv)：** 複合フォーム6項目を一括高速入力（実測約235ms）、複数ページ表を自動めくり結合（全3頁・実測約1.79秒）。
* **仮想タブ自動継承 ＆ 安定化パッチ：** 新規仮想タブへのサイレントDL・ダイアログ設定自動継承、Invoke-UiaSafeSaveAs のWin32API直接捕捉化、ShadowRoot貫通ピッカー安定化、丸括弧ネスト対応例外パーサー（ParseRpaError）を搭載。

---

### 🛠️ 動作要件 (Requirements)

* **OS:** Windows 10 / 11
* **Framework:** PowerShell 5.1（Windows標準）
* **ランタイム:** Microsoft Edge WebView2 ランタイム
* **実行元:** Microsoft Excel（VBA環境）
* **VBAライブラリ:** VBA-JSON v2.3.1（`JsonConverter.bas`）

> [!NOTE]
> VBE（Visual Basic Editor）の `[ツール]` → `[参照設定]` にて **`Microsoft Scripting Runtime`** にチェックを入れてください。初期配置とDLL準備の手順は [セットアップガイド](/docs/m01_%E3%82%BB%E3%83%83%E3%83%88%E3%82%A2%E3%83%83%E3%83%97(Getting%20Started)v304.md) を参照してください。

---

### 📚 ドキュメント一覧 (/docs)

| カテゴリ | ドキュメント | 内容 |
| :--- | :--- | :--- |
| メインガイド | <sub>[README_Engine.md](./README_Engine.md)<br>[README_Extensions.md](./README_Extensions.md)</sub> | エンジン本体・要素ピッカー解説<br>業務UI拡張・オーバーライト・AI開発テンプレート |
| 導入ガイド | <sub>[m01_セットアップ(Getting Started)v304.md](/docs/m01_%E3%82%BB%E3%83%83%E3%83%88%E3%82%A2%E3%83%83%E3%83%97(Getting%20Started)v304.md)</sub> | 初期配置、WebView2 DLLの準備、Excel参照設定 |
| 総合仕様書 | <sub>[m02_rpa-Engine(開発・運用)仕様書v304.md](/docs/m02_rpa-Engine(%E9%96%8B%E7%99%BA%E3%83%BB%E9%81%8B%E7%94%A8)%E4%BB%95%E6%A7%98%E6%9B%B8v304.md)</sub> | 設計思想、座標変換の数理モデル、コーディング規約、全関数リファレンス |
| 関数テスト一覧 | <sub>[m03_Engine(関数TEST)ローカルv304.md](/docs/m03_Engine(%E9%96%A2%E6%95%B0TEST)%E3%83%AD%E3%83%BC%E3%82%AB%E3%83%ABv304.md)<br>[m04_Engine(関数TEST)公開サイトv304.md](/docs/m04_Engine(%E9%96%A2%E6%95%B0TEST)%E5%85%AC%E9%96%8B%E3%82%B5%E3%82%A4%E3%83%88v304.md)</sub> | 各モジュール関数の単体・結合テスト仕様（ローカルHTML / 公開サイト・拡張機能） |
| シナリオ検証記録 | <sub>[m11_コードテスト(ローカルhtml)v304.md](/docs/m11_%E3%82%B3%E3%83%BC%E3%83%89%E3%83%86%E3%82%B9%E3%83%88(%E3%83%AD%E3%83%BC%E3%82%AB%E3%83%ABhtml)v304.md)<br>[m12_コードテスト(公開サイト)v304.md](/docs/m12_%E3%82%B3%E3%83%BC%E3%83%89%E3%83%86%E3%82%B9%E3%83%88(%E5%85%AC%E9%96%8B%E3%82%B5%E3%82%A4%E3%83%88)v304.md)<br>[m13_コードテスト(要素ピッカー)v304.md](/docs/m13_%E3%82%B3%E3%83%BC%E3%83%89%E3%83%86%E3%82%B9%E3%83%88(%E8%A6%81%E7%B4%A0%E3%83%94%E3%83%83%E3%82%AB%E3%83%BC)v304.md) </sub>| Shadow DOM、マスク待機、PDFサイレントDL、v304複合UI・一括入力・自動めくり、要素ピッカー座標テスト（T01〜T33）の実測記録 |

---

### 📜 ライセンス (License)

This project is licensed under the MIT License - see the [LICENSE](LICENSE) file for details.  
このプロジェクトは **MIT License** の下で公開されています。制限のある業務端末環境や日々の定型業務の自動化において、どなたでも自由にご利用・改変・組み込みしていただけます。

---
<sub>Keywords: Excel VBA / PowerShell 5.1 / WebView2 / 自作RPA / ブラウザ自動化 / Selenium不要 / WebDriver不要 / IEモード移行 / 多段iframe ＆ Shadow DOM透過探索 / 要素ピッカー / 2層構造日付 / ドットソース 関数オーバーライト / サイレントダウンロード / 一括フォーム入力 / 複数ページ自動めくり / AIプロンプト</sub>
