<img src="images/Monaca_store.png" align="right" width="130" alt="Monaca Mascot" />

# SeqAnalyzer - シーケンス解析・マクロスクリプト編集・多言語仕様書＆AI 支援ツール

👉 [← Monaca アプリ工房（トップ）に戻る](https://github.com/Monaca-App/store)

---

[![Platform](https://img.shields.io/badge/Platform-Windows%2010%20%2F%2011-blue.svg)](https://www.microsoft.com/)
[![Input](https://img.shields.io/badge/Input-CSV%20%2F%20TSV%20%2F%20XLSX%20%2F%20XML-green.svg)]()
[![Framework](https://img.shields.io/badge/.NET%20Framework-4.8-purple.svg)](https://dotnet.microsoft.com/)
[![Architecture](https://img.shields.io/badge/Architecture-GUI%20%2F%20CLI%20Dual-orange.svg)]()
[![Status](https://img.shields.io/badge/Status-Active%20(v1.0)-brightgreen.svg)]()

## 📖 概要

**SeqAnalyzer** は、「Monacaアプリ工房」シリーズ（[GpibAddIn](https://github.com/Monaca-App/GpibAddIn) ・ [TermAddIn](https://github.com/Monaca-App/TermAddIn) ・ [VisionAddIn](https://github.com/Monaca-App/VisionAddIn) ・ [DBAddIn](https://github.com/Monaca-App/DBAddIn)）で利用するマクロスクリプト（CSV / TSV / `.seq` / Excel `.xlsx`・`.xlsm` / キャッシュ＆プロファイル・エミュレータ `.xml`）を対象に、 **非破壊ラウンドトリップ編集（生 CSV ⇔ 構造化表）・静的構文チェック（Lint）＆ 環境プリフライト・多言語仕様書（`.Md`）＆ オフライン SVG フロー図プレビュー・ドライラン実行・スタンドアローン AI 生成＆対話型チャット（AES-256＋HMAC-SHA256 暗号化知識ベース `.mkb`）** を完全オフラインで完結させる公式開発支援ワークベンチです。

引数なしの標準起動では直感的な **3 ペイン GUI ツール** として、引数指定実行では CI・バッチ一括検証に最適な **ヘッドレス CLI ツール** として動作するデュアル構成を採用しています。

> [!NOTE]
> **公開ステータスおよび詳細操作説明書のご案内**  
> 本ツールは **Active** ステータスの無償開発支援ツールです。画面構成・エラーコード一覧・CLI 実行手順の詳細は **[SeqAnalyzer 操作説明書](./Manual/SeqAnalyzer操作説明書.Md)** 、システム設計の詳細は **SeqAnalyzer設計仕様書.md** をご参照ください。

> [!IMPORTANT]
> ### 💡 本ツール最大の設計思想・特長
> **「実機接続前の 100% 静的品質ゲート ＆ 現場シーケンスからのワンクリック多言語仕様書化」**
>
> * **エクステンション分散文法（Zero-Hardcode）**: 実行環境に導入済みの各エクステンション DLL からコマンド文法・固有チェックルール・多言語説明・必要ライセンス定義を動的ロードします。新しいエクステンションが追加されても本体改修なしで最新文法に対応します。
> * **環境プリフライト統合（DLL 導入有無 ＋ RSA-2048 ライセンス検証）**: コマンド単位で必要なエクステンション DLL の導入有無と正規ライセンスの有効性（有効／10 分試用／期限切れ／端末不一致）を一括検査できます。
> * **完全オフライン・Excel 不要**: Microsoft Excel 本体や外部翻訳 API、サードパーティ製ライブラリを一切不要とし、ローカル環境のみで高速・安全に完結します。

```mermaid
flowchart TD
    In["入力ソース (CSV / TSV / キャッシュ XML / 複数ファイル・プロジェクト)"]
    In --> Reader["マルチ形式入力リーダー ／ 文字コード自動判別・依存グラフ構築"]
    Reader --> Lint["静的構文チェック ＆ 環境プリフライトエンジン"]

    Ext["導入済みエクステンション DLL 群 (GPIB / Term / Vision / DB)"] -->|動的ロード| Lint
    Ext -->|導入・ライセンス検証| Lic["共通ライセンス検証基盤 (RSA-2048)"]
    Lic --> Lint

    Ext --> DocGen["多言語仕様書 ＆ Mermaid フロー図自動生成エンジン"]
    Reader --> DocGen
    Lint --> DocGen

    DocGen --> GUI["3ペイン GUI ツール (D&D入力 / 行ジャンプ / ライブプレビュー)"]
    DocGen --> CLI["ヘッドレス CLI モード (check / export / generate / knowledge)"]
```

---

## ✨ 主な機能・特徴

### 1. マルチ形式入力 ＆ 複数ファイル分割構成の横断解析
* **CSV / TSV / `.seq`**: BOM 有無・UTF-8 / Shift-JIS（CP932）を自動判別し、実行ランタイムと同一仕様で 1 行内のカンマ `,`・タブ `\t`・スペース混在、行末 `;` コメント、および `TITLE` / `COMMAND` / `GENERAL` / `PARAM` / `SEQUENCE`・コメント行（`;` / `#` / `//`）を完全保持して解析します。
* **Excel シーケンスブック（`.xlsx` / `.xlsm`）**: Excel 本体や外部ライブラリを使わず（.NET 標準 `ZipArchive` / `XDocument` のみ）、2 行 1 組構造（`開始位置`・`Wait(ms)`・`Result`・パラメータ見出し）の直接読込、ガイドシート記載または同一フォルダの参照 CSV 自動連携によるマクロ名スペルミス QuickFix 検証、および保存時の 2 行結合 3D ハイパーリンクボタン・構造メタ情報完全復元に対応します。
* **キャッシュ＆プロファイル・エミュレータ XML（`.xml`）**: シーケンスキャッシュ XML に加え、6 種のプロファイル／エミュレータ設定 XML（`VisionCameraProfile` / `VisionEmulatorConfig` / `TermEmulatorProfile` / `DbEmulatorConfig` / `DbProfiles` / `GpibDevice`）の直接読込・編集・静的妥当性検証（`PROF-E001` / `PROF-W001` / `PROF-W002`）に対応します。
* **複数ファイル・プロジェクト横断**: メイン工程・共通初期化・測定サブルーチン・後処理など複数に分割されたファイル群について、自動依存解決（Call Graph 構築）・複数ファイル同時投入・プロジェクト定義ファイル（`seq-project.json`）の 3 方式で横断解析します。

### 2. 全 22 項目の静的構文チェック（Lint）＆ 環境プリフライト（`SEQ-E001`〜`E010` / `W001`〜`W008` / `I001` ＋ `PROF-E001` / `W001`〜`W002`）
* **構文・論理エラー検出（`SEQ-E001`〜`SEQ-E008`）**: 未定義コマンド（類似コマンドのワンクリック修正候補提示付き）、必須引数不足、型・範囲違反、未定義ラベル参照、ループ不整合、未定義サブルーチン、外部参照ファイル欠落、ファイル間循環呼び出しを網羅的に検出します。
* **導入・ライセンス検証（`SEQ-E009` / `SEQ-E010` / `SEQ-W007` / `SEQ-I001`）**: 使用コマンドに必要なエクステンション DLL が導入済みか、また正規ライセンスが有効かを一括検証します。本番前プリフライト用 `--require-license` オプション指定時は、未認証・期限切れをエラーとして CI ゲートでブロックできます。
* **ファイル横断の品質警告（`SEQ-W001`〜`SEQ-W006`）**: 未使用ラベル、到達不能ステップ、余剰引数、複数ファイル横断での `Open` ➔ `Close`・トランザクション開閉漏れ、平文パスワード混入懸念、未初期化変数参照を警告します。

### 3. 多言語仕様書（`.Md` / スタンドアロン HTML ビューア＆出力）＆ 収集データグラフ・報告書作成
* **HTML 仕様書ビューア ＆ 印刷出力**: Markdown 記法を知らないユーザーでもそのまま閲覧・ブラウザ印刷（PDF 化）できるよう、右ペイン先頭に **仕様書ビューア (HTML)**（Mermaid フロー図をオフライン SVG へ自動埋込）を標準搭載し、`.html` 出力（CLI `--html` 含む）に対応します。
* **収集データグラフ化 ＆ 3 スタイル報告書ウィザード**: `.xlsx` / `.csv` の測定テーブルを自動抽出し、統計サマリー（$N$・平均・$\sigma$・$C_p$ / $C_{pk}$・合格率）＋ 3 種オフライン SVG グラフ（時系列トレンド・ヒストグラム・X-Y 特性）＋ 3 種の報告書スタイル（出荷検査成績書・評価試験報告書・異常解析レポート：`.Md` / `.svg` / 印刷用 `.html`）をウィザードまたは CLI `report` でワンクリック生成できます。
* **仕様書標準構成の自動生成（3 セクション出力）**: ① ドキュメントヘッダ＆環境プリフライト表、② AST から自動構築した Mermaid フローチャート＆引数名・意味を自動付与したステップ詳細手順表、③ 構文チェック診断レポートを一括生成します。
* **出力分割モード選択（`--split`）**: 顧客提出・PDF 化向けの **統合 1 ファイル（`none`）** と、全体目次＆依存グラフ付き **`INDEX.md` ＋ファイル別分割リンク（`per-file`）** をワンクリックで切り替えられます。
* **多言語・バイリンガル出力**: 見出し・コマンド説明・引数定義・Lint メッセージは内蔵辞書で完全オフライン多言語化（`ja` / `en` / `zh-CN` / `ko` / `de` および日英併記 `ja+en`）。自由コメントは原文保持を既定とし、CLI オプション `--glossary` で現場対訳辞書 CSV（`glossary.csv`）による完全オフライン置換にも対応します。

### 4. マクロスクリプト統合編集・オフライン SVG フロー図・ドライラン実行
* **双方向リアルタイム同期編集**: 生 CSV 編集（`Ctrl+Space` インテリセンス・350ms デバウンス再解析）と構造化表（`COMMAND` / `,PARAM` / `,SEQUENCE`）を非破壊で同期し、Shift-JIS + CRLF 安全保存（`.bak` 自動バックアップ・共通 Undo/Redo）に対応します。
* **完全オフライン SVG プレビュー＆ドライラン（`F5`）**: 外部ネットワーク不要でフロー図 SVG をライブ描画・保存でき、実機なしで変数展開・制御フローをステップ実行トレースおよびエミュレータ連携起動（`TermEmulator` / `DbEmulator` / `VisionEmulator`）を行えます。

### 5. 「出来る事（CSV）」と「やりたいこと（Excel）」の AI 2 層統合・チャット・自己学習（`.mkb`）
* **【出来る事】2 段階 AI 部品生成 ＆ Lint 自己修復**: ローカル PDF/テキストからの軽量 RAG により `*_prompt.md` ＋ `*.csv` 部品を自動生成し、Lint エラーを自己修復（ローカル LLM 未起動時はオフラインテンプレート合成へ自動フォールバック）。
* **【AI 編成】やりたいこと ➔ 実行可能 Excel（`.xlsx`）自動生成**: 自然言語の検査要件から、既存 CSV 部品・`.mkb` 知識ベースを自動マッチングして不足部品を検出し、3D ハイパーリンクボタン・`Wait`/`Result`/引数見出し付きの実行可能 `.xlsx` をワンクリック（または CLI `plan`）で編成します。
* **暗号化知識ベース ＆ 2 台分離運用**: `<Desktop>\Monaca\AIKnowledge\knowledge_store.mkb` へ AES-256-CBC ＋ HMAC-SHA256 で改ざん防止保存。社内オンライン PC で学習した `.mkb` をオフライン現場 PC へコピーするだけでそのまま稼働します。
* **右ペイン対話型 AI チャット**: 開いているシーケンスの要約・エラー修正案のワンクリック適用・コマンド＆知識検索を対話的に支援します。

---

## 🖥️ GUI 画面の構成と操作方法

### 1. 3 ペイン GUI メイン画面（`SeqAnalyzer.exe` 標準起動）

![SeqAnalyzer 3ペイン GUI ツール画面イメージ](./Manual/images/seq_analyzer_main_gui.svg)

* **左ペイン（入力＆依存ツリー＆必要ライセンス）**: CSV / TSV / `.xml` / フォルダのドラッグ＆ドロップ受付、単体一覧／プロジェクト依存ツリー切替、ファイルごとの合否バッジ表示、必要アドイン＆ライセンス状態の自動集約表示を行います。
* **中央ペイン（ソース＆構文チェック）**: シーケンスソース表示、エラー／警告行のハイライト、診断クリックでの該当ファイル・該当行ジャンプ、および類似コマンドのワンクリック置換に対応します。
* **右ペイン（多言語 `.Md` ライブプレビュー＆出力）**: 出力言語（6 言語）・出力分割モード・各種セクション出力設定に応じたリアルタイムプレビューと、ワンクリック保存・一括出力を提供します。

### 2. 複数ファイル依存グラフ ＆ 環境プリフライト画面

![複数ファイル依存グラフおよび環境プリフライト画面イメージ](./Manual/images/seq_analyzer_project_graph.svg)

### 3. 設定・出力オプションダイアログ

![設定および出力オプションダイアログイメージ](./Manual/images/seq_analyzer_settings.svg)

### 4. スタンドアローン AI サンプル自動生成・知識管理ダイアログ

![スタンドアローン AI サンプル自動生成・知識管理ダイアログイメージ](./Manual/images/seq_analyzer_ai_generate.svg)

---

## ⌨️ コマンドライン（CLI）モード

引数付きで実行するとヘッドレス CLI モードで起動し、CI / CD パイプラインや夜間バッチによる全シーケンス自動品質チェック・仕様書一括生成へ組み込めます。

| サブコマンド / オプション | 説明 | 実行例 |
| :--- | :--- | :--- |
| `check <path>` | 静的構文チェックのみ実行（単体・複数ファイル横断・CI 品質ゲート用） | `SeqAnalyzer.exe check .\Sample\ --require-license` |
| `export <path>` | 構文チェック ＋ 多言語仕様書 `.Md`（`--html` で印刷用スタンドアロン HTML 同時出力）自動生成 | `SeqAnalyzer.exe export .\Main.csv -o .\Doc\ --lang ja+en --split per-file --html` |
| `report <path>` | `.xlsx` / `.csv` 測定データから統計・SVG グラフ（`--chart`）＆ 3 スタイル報告書一式（`--style`, `--lsl`, `--usl`, `--unit`, `-o`）を出力 | `SeqAnalyzer.exe report .\Book.xlsx --style inspection --lsl 9.8 --usl 10.0 -o .\Report\` |
| `--ext-dir <path>` | 文法プロバイダ（エクステンション DLL）探索ディレクトリを指定 | `--ext-dir "C:\Program Files\MonacaApp"` |
| `--catalog <path>` | コマンドカタログ定義ファイル（JSON）を明示指定 | `--catalog .\catalog.json` |
| `--require-license` | エクステンション存在時のライセンス未認証／期限切れを Error（`SEQ-E010`）扱い | `SeqAnalyzer.exe check .\Main.csv --require-license` |
| `--split <mode>` | 出力分割方式（`none`：統合 1 冊 ／ `per-file`：`INDEX.md` 付分割） | `--split per-file` |
| `--lang <codes>` | 出力言語指定（`ja`, `en`, `ja+en`, `zh-CN`, `ko`, `de`） | `--lang ja+en` |
| `--glossary <csv>` | 現場対訳辞書 CSV 指定（オフラインコメント置換） | `--glossary .\glossary.csv` |
| `md2html <path>` | 作成済み `.Md` ファイルまたはフォルダ配下を一括 HTML 変換（相対 `.Md` リンクの `.html` 自動書換・画像コピー付） | `SeqAnalyzer.exe md2html .\Doc\ -o .\Doc_Html\` |
| `plan` | 自然言語の「やりたいこと」（`--intent`）から既存シーケンス部品（`--catalog-dir`）を AI 編成し実行可能 `.xlsx`（`-o`）を自動生成 | `SeqAnalyzer.exe plan --intent "ADCMT_7461A で直流電圧を6回測定" --catalog-dir .\Sample\ -o .\Out.xlsx` |
| `generate` | 機器マニュアル・指示から `*_prompt.md` ＋ `*.csv` をスタンドアローン AI 自動生成（`--device`, `--domain`, `--manual`, `--instruction`, `--endpoint`, `--model`, `--offline-only`, `--external-teacher`, `--api-key`, `--knowledge-store`, `-o`） | `SeqAnalyzer.exe generate --device "Yoko_G200" --domain GPIB --manual ".\IMGS210.pdf" -o .\Out` |
| `knowledge` | 暗号化知識ベース（`.mkb` / `.xml`）の `import`（マージ）・`export`（`--split` で公開分割出力）・`bootstrap`（`--domain` でサンプル一括構築）・`--knowledge-store` 指定 | `SeqAnalyzer.exe knowledge bootstrap .\Sample\ --domain GPIB` |
| `--open <path>` | GUI 編集モードで指定ファイル・指定行を直接開く（他アプリ連携用） | `SeqAnalyzer.exe --open .\Main.csv --line 25` |
| `--learn` | `check` / `export` 実行時に Error 0 ファイルを暗号化知識ベースへ自動学習（`--knowledge-store <path>` 指定可） | `SeqAnalyzer.exe check .\Sample\ --learn` |
| **終了コード** | `0`: 正常（Error 0） ／ `1`: 構文・プリフライトエラー検出 ／ `2`: 引数・I/O エラー | CI パイプライン判定に直結 |

---

## 💻 動作環境・システム要件

| 項目 | システム要件 |
| :--- | :--- |
| **OS** | Windows 10 / Windows 11 (64bit / 32bit) |
| **必須ランタイム** | .NET Framework 4.8（※ Microsoft Excel 本体不要・完全オフライン動作） |
| **対応入力形式** | CSV / TSV / `.seq`（Shift-JIS・UTF-8 自動判別）、Excel シーケンスブック（`.xlsx` / `.xlsm`）、キャッシュ＆プロファイル・エミュレータ `.xml`、`seq-project.json` |
| **連携対象シリーズ** | [GpibAddIn](https://github.com/Monaca-App/GpibAddIn) ・ [TermAddIn](https://github.com/Monaca-App/TermAddIn) ・ [VisionAddIn](https://github.com/Monaca-App/VisionAddIn) ・ [DBAddIn](https://github.com/Monaca-App/DBAddIn) |
| **提供形態** | 単独実行バイナリ（`SeqAnalyzer.exe`）／ MSI インストーラー配布（**Active**） |

---

## 🚀 セットアップ・起動手順

<a href="https://github.com/Monaca-App/SeqAnalyzer/raw/main/Setup/SeqAnalyzer_Setup.zip" title="クリックするとセットアッププログラム一式をダウンロードします">
  <img src="images/Monaca_app_get.jpg" width="140" alt="プログラム（入手）" />
</a>

> 上記の **「プログラム（入手）」アイコン** をクリックすると、セットアッププログラム一式（[`SeqAnalyzer_Setup.zip`](https://github.com/Monaca-App/SeqAnalyzer/raw/main/Setup/SeqAnalyzer_Setup.zip)）が直接ダウンロードされます。展開後、`SeqAnalyzer\setup.exe`（または `SeqAnalyzer.Setup.msi`）を実行してください。

### インストール・起動ステップ
1. 配布アーカイブ **[`SeqAnalyzer_Setup.zip`](https://github.com/Monaca-App/SeqAnalyzer/raw/main/Setup/SeqAnalyzer_Setup.zip)** を展開し、 **`SeqAnalyzer/`** フォルダ内の **`setup.exe`** （または **`SeqAnalyzer.Setup.msi`** ）を実行します。
   * ※ インストール時は管理者権限（UAC 承認）が必要です（Microsoft Excel 本体不要・完全オフライン動作）。
   * ※ 既定のインストール先は `C:\Program Files (x86)\Monaca_App_Store\Monaca SeqAnalyzer\` です。
2. スタートメニューまたはインストールフォルダ内の **`SeqAnalyzer.exe`** を起動します（無償ツールのためライセンスファイル不要で全機能をご利用いただけます）。

### ⚠️ インストール・初回起動時にセキュリティ確認が表示される場合
* **Microsoft Defender SmartScreen（「Windows によって PC が保護されました」）**: 画面内の **「詳細情報」** → **「実行」** をクリックしてください。
* **ダウンロードファイルのブロック**: ファイルのプロパティ（「全般」タブ下部）で **「許可する」** （または「ブロックの解除」）にチェックを入れて適用してください。

### アンインストール手順
* 稼働中の `SeqAnalyzer.exe` を終了した上で、Windows の「設定」>「アプリ」>「インストールされているアプリ」から **`Monaca SeqAnalyzer`** を選択してアンインストールしてください。

---

## 💳 提供形態・ライセンス方針

* **位置づけ**: [c2c](https://github.com/Monaca-App/c2c) や [TermEmulator](https://github.com/Monaca-App/TermEmulator) と並ぶ **Monacaアプリ工房 公式開発支援コンパニオンツール** として単独配布（無償ツール）しており、各製品・エミュレータ環境と連携して利用できます。
* **配布・利用条件**: 単独実行バイナリ（`SeqAnalyzer.exe`）および MSI インストーラーとして提供しています（Excel 本体不要・完全オフライン動作）。

---

## 📄 ライセンス & サポート

* **開発元**: [Monaca アプリ工房 (Monaca App Store)](https://github.com/Monaca-App/store)
* **関連製品・コンパニオンツール**: [GpibAddIn](https://github.com/Monaca-App/GpibAddIn) ／ [TermAddIn](https://github.com/Monaca-App/TermAddIn) ／ [VisionAddIn](https://github.com/Monaca-App/VisionAddIn) ／ [DBAddIn](https://github.com/Monaca-App/DBAddIn) ／ [c2c](https://github.com/Monaca-App/c2c) ／ [TermEmulator](https://github.com/Monaca-App/TermEmulator)
* **Copyright**: Copyright (C) Monaca App Store 2026 All rights reserved.
* **お問い合わせ**: ご要望やお問い合わせは GitHub の Issue までお気軽にご連絡ください。
