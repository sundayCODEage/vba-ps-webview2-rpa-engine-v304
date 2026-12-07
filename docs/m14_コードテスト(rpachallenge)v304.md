
<h4 align="center">コードテスト（RPA Challenge（動的フォーム入力ベンチマーク）） </h4>

<p align="right">
  更新日: 2026年11月29日<br>
  作成者: System beginner & AI Collaborator (Gemini)
</p>

#### 🏆 RPA Challenge（動的フォーム入力ベンチマーク：個別XPath vs 一括JSON）
RPAの自動化ベンチマークとして広く利用されている「RPA Challenge」（全10ラウンド・70項目入力＋10回Submit）に対する入力テストの実測レポートです。

本テストでは、Submit ボタンを押すたびに入力欄（ラベルと `<input>` 要素の配置関係）がランダムにシャッフルされる「動的フォーム（Dynamic Form）」を対象に、標準の個別XPath入力（モード1）と 一括高速入力（モード2：**Set-WebFormBatch**）でパイプ通信オーバーヘッドと処理速度を比較検証しました。

#### 📋 テスト概要 ＆ 仕様一覧

| 項目 | 内容・技術仕様 |
| :--- | :--- |
| 対象サイト | `[https://rpachallenge.com/](https://rpachallenge.com/)` |
| テストモジュール | `Mod_RPA_Challengeデータ同梱.bas` |
| テストデータ | 10行 × 7列（全70項目）の顧客データ（Arrayからシートへ一括展開可能） |
| フォーム特性 | Submitごとに各入力項目のDOM配置（位置）が入れ替わる動的レイアウト |
| モード1<br>（標準・個別） | `//label[normalize-space(text())='項目名']/following-sibling::input` による相対XPath個別入力（計81回通信） |
| モード2<br>（高速・一括） | `input[ng-reflect-name='...']` を7項目まとめてJSON化し、Set-WebFormBatch で1ラウンド1通信入力（計21回通信） |
| 計測条件 | 同一PC / `EnableHighlight = False`（Ps初期値: `True`） / `isDebugLog = False` / CDP Port `9222` |

#### ⚡ 実測ベンチマーク結果（約 3倍の高速化）
同一PC・`EnableHighlight = False`・`isDebugLog = False`・CDP Port `9222` の条件で、モード1とモード2の処理時間を実測比較しました。

| 比較項目 | モード1：XPath個別 | モード2：Set-WebFormBatch一括 | 効果 |
| :--- | :---: | :---: | :---: |
| VBA ⇔ PS 通信回数 | 81 回 | 21 回 | 74.1% 削減 |
| 実測 (全70項目＋Submit 10回) | 15.47 秒 | 5.28 秒 | 約 2.93 倍高速化 |
| 1ラウンド平均 | 1.55 秒 | 0.53 秒 | -1.02 秒 / ラウンド |
| 1項目平均 (70項目換算) | 220.99 ms | 75.49 ms | -145.50 ms / 項目 |

<details>
  <summary>&emsp;🔍 <i>( 実測ログ抜粋：モード1 vs モード2 )</i></summary>

```text
==========================================================
 >> RPA Challenge 開始 [Set-WebXPathTextInput 個別モード]
... (70項目個別入力 + Submit 10回) ...
 ◆ 計測/RPA Challenge (TimeMs) : 15468.96 ms

==========================================================
 >> RPA Challenge 開始 [Set-WebFormBatch 一括モード]
PS_STDOUT: [LOG] <Success> [Set-WebFormBatch] 成功: 全 7/7 項目を一括入力しました。
... (10ラウンド完走) ...
 ◆ 計測/RPA Challenge (TimeMs) : 5283.98 ms
```

</details>

#### 💡 技術・制御ロジック
#### 1. 動的レイアウトを攻略する2つの入力モード
RPA Challengeでは、ラウンドごとに First Name や Email などの要素位置（IDやCSS階層）が変化するため、固定セレクタでは誤入力が発生します。`Mod_RPA_Challengeデータ同梱.bas` では、以下の2方式を切り替え比較できるように実装しています。

* **モード1（標準・個別入力）：** ラベルテキストを基準に隣接する `<input>` タグを捉える相対XPath（`//label[normalize-space(text())='First Name']/following-sibling::input`）で、1項目ずつ Set-WebXPathTextInput を実行します（計81回通信）。
* **モード2（高速・一括JSON入力）：** 動的シャッフル時も不変の属性（`input[ng-reflect-name='...']`）を7項目まとめてJSON化し、Set-WebFormBatch で1ラウンド1通信で一括入力します（計21回通信）。

```vba
' --- モード1：ラベル名「First Name」の兄弟要素である input タグを個別指定 ---
rpaEngine.RunAction "Set-WebXPathTextInput", CreateParams( _
    "XPath", "//label[normalize-space(text())='First Name']/following-sibling::input", _
    "Value", CStr(ws.Cells(r, 1).Value))
```

```vba
' --- モード2：Set-WebFormBatch による1ラウンド7項目の一括高速入力 ---
Set batchDict = CreateParams( _
    "input[ng-reflect-name='labelFirstName']", CStr(ws.Cells(r, 1).Value), _
    "input[ng-reflect-name='labelLastName']", CStr(ws.Cells(r, 2).Value), _
    "input[ng-reflect-name='labelCompanyName']", CStr(ws.Cells(r, 3).Value), _
    "input[ng-reflect-name='labelRole']", CStr(ws.Cells(r, 4).Value), _
    "input[ng-reflect-name='labelAddress']", CStr(ws.Cells(r, 5).Value), _
    "input[ng-reflect-name='labelEmail']", CStr(ws.Cells(r, 6).Value), _
    "input[ng-reflect-name='labelPhone']", CStr(ws.Cells(r, 7).Value))

fieldsJson = JsonConverter.ConvertToJson(batchDict)
rpaEngine.RunAction "Set-WebFormBatch", CreateParams("FieldsJson", fieldsJson)
rpaEngine.RunAction "Invoke-WebClick", CreateParams("Selector", "input[type='submit']")
```

#### 2. デモ用データの自動初期化（ワンクリックセットアップ）
テスト開始時、アクティブシートの見出しを判定し、未セットアップの場合はVBA内部保持の配列（10行×7列）からシートへ展開する自動セットアップ機能を内蔵しています。

<details>
  <summary>&emsp;🔍 <i>( ワンクリックセットアップ )</i></summary>

```vba
    ' --- 1. データシートの確認および自動展開 ---
    msg = "【データシートの確認】" & vbCrLf & _
          "アクティブシート（このシート）にデータ準備が未済でしたら、" & vbCrLf & _
          "Array保存データをアクティブシートへ展開しますか？" & vbCrLf & _
          "     ( ※ 必要に応じてサイト最新のテストデータもご確認ください )"
    If ws.Cells(1, 1).Value = "First Name" And ws.Cells(1, 2).Value = "Last Name" Then
        ' データ設定済み
    Else
        ans = MsgBox(msg, vbQuestion + vbYesNo, "データ自動展開の確認")
        If ans = vbYes Then
            Call DeployDataWithHeaderToActiveSheet(ws)
        Else
            MsgBox "テストデータが無いため処理を中止します。", vbExclamation
            Exit Sub
        End If
    End If
```
</details>

#### 📝 まとめ
RPA Challengeのようなシャッフル型動的フォームに対しても、相対XPath（`following-sibling`）や不変属性セレクタを活用することで、配置変更によるエラーを起こさず全70項目を正確に完走できました。

特にプロセス間通信を伴うハイブリッド構成では「通信往復回数」がボトルネックになりやすいため、Set-WebFormBatch で複数項目の入力を1回のJSONペイロードへ束ねることで通信回数を削減し、高速化を達成しています。
