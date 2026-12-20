# Slide Engine - 運用・実行マニュアル (README.md)

**設計時の事前計算（Build-time）と、実行時の高速・単純レンダリング（Run-time）を分離したエンタープライズ向け PowerPoint 自動生成エンジン**

本ドキュメントは、`slide_engine` のアーキテクチャ概要、環境構築、CLI / Docker 実行、およびデザイン変更・テンプレート改修時の運用ワークフローを定義します。

> **関連ドキュメント（SSOT）:**
>
> - アーキテクチャ憲法・設計原則・テンプレート開発契約・テスト規約 ➔ **`AGENTS.md`** を参照。

---

## 1. システム概要とアーキテクチャ思想

`slide_engine` は、生成AI（LLM）が出力した構造化JSONデータを、全社標準デザインの PowerPoint（`.pptx`）ファイルへ高速かつ決定論的に変換するレンダリングエンジンです。

### コア設計原則（4層分離アーキテクチャ）

1. **第1層 SSOT (`_ooxml.py`, `core_base.py`, `core_charts.py`, `models.py`, `render_core_*.py`)**:
   OpenXML 低レベル操作の腐敗防止層（`_ooxml.py`）、`SlideMaster`・図形・表プリミティブ（`core_base.py`）、6種ネイティブチャート描画サブシステム（`core_charts.py`）、プラグイン基底契約（`models.py`）、および各テンプレート定義（`render_core_*.py`）を一元管理します。
2. **第2層 Build-time 逆算・Pre-flight 監査 (`audit.py`, `devtools.py`, `examples/core_*.json`)**:
   純粋インメモリ監査モジュール（`audit.py`）が実寸枠と固定フォントサイズから安全率（見出し90%・本文/セル80%）適用後の上限文字数（`rec_chars`）を逆算し、`devtools.py` が `artifacts/AI_SLIDE_RULES.md`・`artifacts/ai_slide_rules.json`・`examples/sample_deck.json`・`README.md` カタログ・目視確認用スライド（`artifacts/visual_check_deck.pptx`、Git 未追跡）を一括同期します。また `audit_deck` / `devtools --audit` により実枠容量・Tier 2 審美/密度 Lint の非破壊監査を提供します。
3. **第3層 上流 LLM・プレイブック (`AI_SLIDE_RULES.md`, `slide-engine-mcp`, `.agents/skills/`)**:
   生成AIは `artifacts/AI_SLIDE_RULES.md`・`ai_slide_rules.json` または公式 MCP Server（`slide-engine-mcp`）の段階的開示ツールを参照し、上限文字数内に要約した構造化 JSON を生成します（リポジトリ同梱の `.agents/skills/` には上流スライド構成プレイブックと出力後 Visual QA 補助手順を収録）。
4. **第4層 Run-time Dumb Renderer (`controller.py`, `__main__.py`, `mcp_server.py`)**:
   本番レンダラーは実行時の文字幅推測や動的フォント縮小ループを一切行わず、「OpenXML や物理枠を破壊する Tier 1 構造整合性」のみを検証して固定座標・固定フォントで `.pptx` を決定論的に出力します（1,000字以内の文字数超過・審美 Lint の微調整は上流の監査ループまたは PowerPoint 上の最終調整に委ねます）。

---

## 2. ディレクトリ構成

```text
slide-engine/
├── .agents/skills/               # 上流エージェント用スキル定義 (slide-engine 本体から完全疎結合)
│   ├── slide-deck-author/        # 資料構成〜MCP監査〜Visual QA プレイブック、PNG書き出し/Excel同期スクリプト & 標準ブリッジひな形 (.xlsx)
│   └── slide-visual-review/      # 完成スライド視覚デザイン評価スキル
├── .github/workflows/ci.yml      # CIパイプライン定義 (Ruff, Mypy, Devtools/Excelひな形ゼロドリフト検査, Pytest, Docker)
├── .githooks/
│   └── pre-commit                # コミット時に devtools と Excelひな形同期を自動実行・ステージングするローカルGitフック
├── artifacts/                    # 【開発ツールが出力する自動生成成果物】
│   ├── AI_SLIDE_RULES.md         # 生成AIに読み込ませるテンプレート選択・上限文字数ルール定義書
│   ├── ai_slide_rules.json       # 上流オーケストレーター・段階的プロンプト配信用の機械可読ルール＆JSON Schema
│   └── visual_check_deck.pptx    # 逆算された上限文字数（安全率適用後）を流し込んだ目視確認用サンプルスライド
├── examples/                     # 【サンプル出力用JSONデータ一式（単一フォルダ集約）】
│   ├── core_*.json               # [SSOT] テンプレート別・全ケース網羅の一貫ストーリーサンプルJSON (本番同一デック形式)
│   └── sample_deck.json          # [自動同期] examples/core_*.json 全ケースを順序統合した全体通しデックJSON
├── output/                       # 生成された .pptx の出力先ディレクトリ
├── src/slide_engine/             # 【本番レンダラー & 共有資産 (SSOT)】
│   ├── __init__.py               # パッケージ公開SDK (PresentationDeck / generate_presentation / audit_deck / text_width_em 等)
│   ├── __main__.py               # 本番実行用CLIエントリポイント (STDIN/STDOUT・テレメトリ出力・終了コード制御)
│   ├── _ooxml.py                 # [ACL] python-pptx/OOXML 低レベル操作の腐敗防止層（Lint/Mypy免除をここに局所化）
│   ├── core_base.py              # [SSOT] SlideMaster (固定フォント/余白/色)、BoundingBox、ShapeBuilder (図形/テキスト/表)、共通フレーム描画 (render_standard_frame)
│   ├── core_charts.py            # [SSOT] ChartStyle・ComboChartStyle・入力検証・6種ネイティブチャート描画サブシステム
│   ├── models.py                 # [SSOT] プラグイン基底データ契約 (StrictModel、SafeText、FiniteFloat、BasePayload、TemplateSpec)
│   ├── controller.py             # Deckモデル (SlideDefinition、PresentationDeck)・プラグイン探索/統合レジストリ (discover_core_files / get_template_registry)・描画オーケストレーター
│   ├── audit.py                  # [SDK] 純粋インメモリ実枠容量計算・加重幅計測 (text_width_em)・Pre-flight 監査 (audit_deck / FieldCapacity / LintIssue)
│   ├── devtools.py               # [Build-time] サンプル包絡検証・AIルール/サンプルJSON/READMEカタログ一括同期・監査不動点検証・`--audit` CLI
│   ├── mcp_server.py             # [Agent/MCP] 公式 MCP Server (`slide-engine-mcp`, オプション `[mcp]` 依存): 段階的スキーマ配信＆実枠監査・確定出力
│   └── render_core_*.py          # [SSOT] 標準テンプレートプラグイン群 (動的ディスカバリ対象)
├── tests/
│   └── test_engine.py            # 6大システム不変条件・境界契約・ゼロドリフト検証テスト
├── Dockerfile                    # マルチステージ・非root実行コンテナ定義
├── docker-compose.yml            # ローカル実行・ボリュームマウント定義
├── pyproject.toml                # 依存関係・Ruff (TID251, SLF001, C901等)・Mypy strict 設定
├── AGENTS.md                     # アーキテクチャ憲法・設計原則・テンプレート開発＆テスト規約（正本）
└── README.md                     # 本ドキュメント（運用・実行マニュアル）
```

---

## 3. セットアップと品質検査コマンド

### 必要環境

- Python 3.12 以上

### インストールと検証コマンド

```bash
# 仮想環境の作成と有効化
python3.12 -m venv .venv
source .venv/bin/activate

# パッケージと開発用依存ライブラリのインストール（公式 MCP サーバー含む）
pip install -e ".[dev]"

# 本番 CLI のみ（軽量2依存）、または MCP サーバー付きで導入する場合
# pip install .
# pip install ".[mcp]"

# 初回のみ推奨: コミット時の自動同期フック (.githooks/pre-commit) を有効化
git config core.hooksPath .githooks

# 1. 開発ツールによる派生ファイル一括同期 (AIルール / sample_deck.json / READMEカタログ / 目視確認用PPTX) & 第3層Excelひな形同期
python -m slide_engine.devtools
python .agents/skills/slide-deck-author/scripts/sync_bridge_template.py

# 2. 派生ファイルおよび第3層Excelひな形のゼロドリフト検査
python -m slide_engine.devtools --check
python .agents/skills/slide-deck-author/scripts/sync_bridge_template.py --check

# 3. 厳格な静的型チェック (strict mode)
mypy src tests .agents

# 4. リンター＆フォーマットチェック (TID251: 禁止API, SLF001: プライベート参照, C901: 複雑度10以下 等)
ruff check src tests .agents
ruff format --check src tests .agents

# 5. テストスイート＆6大システム不変条件・境界契約検証（DAG・Fail-Fast・幾何・ゼロドリフト等）の実行
pytest tests/ -v

# 6. 第3層補助スクリプト（.agents/）の独立テスト検証
pytest -o pythonpath= .agents/ -v
```

---

## 4. 本番運用フロー（スライド生成の実行）

### Step 1: 生成AI（LLM）によるJSONの作成と Pre-flight レイアウト監査

上流の生成AI（Microsoft 365 Copilot エージェント等）には、用途に応じて以下のいずれかの形式でルールを供給します。

- **単発プロンプト運用:** `artifacts/AI_SLIDE_RULES.md` をシステムプロンプトまたは知識ベースへ登録する。
- **公式 MCP Server 運用（`slide-engine-mcp`・推奨）:** オプション依存 `pip install ".[mcp]"`（または `.[dev]`）を導入し、ローカル AI エージェント（VS Code Copilot / Claude Desktop 等）から `stdio` MCP サーバーとして直接接続する。
  - `get_slide_catalog()`: 軽量なテンプレート一覧・共通フレーム制約・執筆基本原則のみを返却（約 11 KB）。
  - `get_template_contracts(template_ids)`: 採用した 1〜10 種のスキーマ・下限 `rec_chars`・テンプレート規律のみを Progressive Disclosure で返却（チャート系を含む場合のみ `chart_prompt_rules` を自動同梱）。
  - `audit_and_render(deck, output_path, allow_tier2_warnings=false, include_all_fields=false)`: Tier 1 構造検証＋実枠 `FieldCapacity` トリアージ（超過 `over_budget_fields`・Tier 2 警告 `lint_issues`・最小枠から1.5倍以上拡張された低充填本文セル `expansion_candidates`）を一括返却し、収束後（または明示 `allow_tier2_warnings=true` 時）に `--output-dir` 配下の `.pptx` を確定出力する。
- **独自オーケストレーター／2段階配信運用:** 機械可読な `artifacts/ai_slide_rules.json` を直接読み込み、段階的プロンプト配信を実装する。

```json
// 例: VS Code (.vscode/mcp.json) または MCP クライアント設定
{
  "servers": {
    "slide-engine": {
      "command": "slide-engine-mcp",
      "args": ["--output-dir", "./output"]
    }
  }
}
```

生成されたJSONは、本番レンダリング前に `devtools --audit`（または Python SDK の `slide_engine.audit_deck`）で実寸フレームに対する非破壊レイアウト監査を行えます（Run-time は文字数超過や審美・密度規律を素通し描画する一方、監査では全テキストフィールドの実枠容量 `rec_chars`・使用量 `used`・残余 `headroom`・充填率 `fill_ratio`・判定 `status`・計測単位 `unit` [`em`/`char`] を `fields`、審美・密度警告を `lint_issues` として単一行 JSON で返却。超過のみ出力したい場合は `--over-only` を併用可能。全項目枠内かつ警告ゼロなら Exit `0`、超過・警告・引数不正・入力サイズ超過・スキーマ不正なら Exit `1`、エンジン障害なら Exit `2`、I/O エラーなら Exit `3`）。

```bash
# ファイル指定での Pre-flight 監査（全フィールドの容量・充填率を出力）
python -m slide_engine.devtools --audit examples/sample_deck.json

# STDIN パイプでの Pre-flight 監査（エージェント自己修正ループ向け・超過項目のみ出力）
cat draft_deck.json | python -m slide_engine.devtools --audit - --over-only
```

### Step 2: CLI / Docker による `.pptx` ファイルの生成

出力されたJSONを指定して、`slide-engine` を実行します。

```bash
# パターンA: ローカル CLI でファイルを指定して実行
slide-engine --input examples/sample_deck.json --output output/presentation.pptx

# パターンB: Python モジュールとして直接実行
python -m slide_engine --input examples/sample_deck.json --output output/presentation.pptx

# パターンC: 標準入出力 (STDIN / STDOUT) パイプライン実行
cat examples/sample_deck.json | slide-engine > output/streamed.pptx

# パターンD: Docker Compose による実行 (ホストにPython環境がなくても動作)
docker compose run --rm engine \
  --input /app/examples/sample_deck.json \
  --output /app/output/generated.pptx
```

#### CLI 終了コード（Exit Codes）仕様

本番レンダラーは「OpenXMLを破壊する構造エラー」のみを遮断し、上限文字数の超過では停止しません。

| 終了コード | 状態 | 発生条件と対処方法 |
| :---: | :--- | :--- |
| **`0`** | **正常完了 (Success)** | すべてのスライドが正常に `.pptx` として出力された状態。 |
| **`1`** | **入力・構造検証エラー (Validation Error)** | 不正な CLI 引数、入力サイズ上限（10 MiB）超過、JSON構文エラー、未知の `template_id`、必須キーの欠落、リスト要素数の上限・下限違反、テーブルの列数不一致、チャートの系列数不一致などがある場合。`STDERR` の単一行 JSON テレメトリで原因箇所を確認して修正します。 |
| **`2`** | **エンジン実行時エラー (Engine Error)** | 描画ディスパッチやプレゼンテーション生成中に継続不可能な例外が発生した場合。 |
| **`3`** | **入出力エラー (I/O Error)** | 入力 JSON ファイルの読み込み失敗、または出力先ディレクトリの書き込み権限不足・保存失敗時。 |

<!-- BEGIN_SPEC_SUMMARY -->
*(※現行凍結仕様：上余白 `0.320in`・下余白 `0.340in`・実効ボディ高 `5.100in`（`takeaway` 併用時は `4.340in`）、共通タイトル `24pt`（1行厳守・上限33字・必須）／リード `16pt`（2行以内・上限87字・必須）／下段帯 `takeaway` `12pt`（2行以内・上限112字・任意／対応テンプレート限定）／フッター・ページ番号 `10pt`／発表者ノート `notes`（任意・最大4,000字・複数段落可）、フォント階層 `24 → 16 → 14 → 12 → 11 → 10pt`（表紙タイトル `36pt`・表紙サブ `22pt`・KPI数値/中扉タイトル `36pt`/`26pt`）、和欧フォント分離（和文 `BIZ UDPGothic` / 欧文 `Arial`）、16:9 白紙プレゼンテーション固定生成。)*
<!-- END_SPEC_SUMMARY -->

#### 構造化テレメトリログ

すべての終了経路（Exit Code `0 / 1 / 2 / 3`）において、**標準エラー出力（`STDERR`）** には単一行 JSON テレメトリのみが出力されます。

- **Exit Code `0`（成功）:** `{"event": "deck_generation_summary", "total_slides": 90, "rendered_slides": 90, "duration_ms": 135.4}`
- **Exit Code `1`（入力・検証エラー）:** `event: "validation_error"`（構造化 `errors` 配列）、`event: "cli_usage_error"`、または `event: "input_size_error"`（`max_bytes` 付き）
- **Exit Code `2`（エンジン障害）:** `event: "fatal_engine_error"`（`error_type`, `message`, `traceback` 付き）
- **Exit Code `3`（I/O エラー）:** `event: "io_error"`（`stage: "input" | "output"`, `error_type`, `message` 付き）

### Step 3: 人間による最終確認・微調整（Post-Process）

生成された `.pptx` ファイルをPowerPointで開き、以下の最終仕上げを行います。

1. **`CORE-50`（ビジュアルガイド枠）への図解・外部Excelチャート挿入:** ガイド枠内の `placeholder_label`・`brief` 指示に従い、仮設ガイド枠（上部テーブル）を削除したうえで（下部 `caption` は残存）、システム構成図・画面キャプチャ、または第 3 層同梱の標準 Excel ブリッジひな形（`.agents/skills/slide-deck-author/assets/waterfall_bridge_template.xlsx`、`BIZ UDPGothic` / `Arial`・標準カラー・`CORE-50` 実寸枠へ自動同期済み）で作成した **ウォーターフォール（増減ブリッジ）** 等を枠内へ貼り付けます。なお、ネイティブ生成された 6 チャート（`CORE-30` 集合縦棒・`CORE-31` 集合横棒・`CORE-32` 折れ線・`CORE-33` 2軸複合・`CORE-34` 実数積上縦棒・`CORE-35` 100%縦積み）および同梱ひな形から貼り付けた Office 純正ウォーターフォールは、PowerPoint 上の「データの編集」から直接数値を手直しできます。
2. **微細な文字溢れの調整:** 生成AIが上限文字数を超えて出力した箇所がある場合、PowerPoint上で該当テキストを数文字削るか改行位置を整えます。単一テーブル統合済みテンプレート（`CORE-02`, `CORE-04`, `CORE-10`, `CORE-25`, `CORE-70`, `CORE-90`）では行削除や行高調整に後続行が自動追従しますが、テーブル下端が直下の `takeaway` 帯やフッターと干渉しないよう、最終的には文言の短縮・改行調整または表高さの引き上げと連動して枠内に収めてください。独立カード・チャート要素（`CORE-03`, `CORE-20`, `CORE-30`, `CORE-31`, `CORE-32`, `CORE-33`, `CORE-34`, `CORE-35`, `CORE-40`, `CORE-60`）では自動押し下げを行わないため、文言の調整で収めてください。なお、各スライドの口頭スクリプトや算定前提は `SlideDefinition.notes` 経由で PowerPoint の発表者ノート領域へ出力されます。
3. **手作業仕上げ後のオンデマンド視覚レビュー（重要資料向け・任意）:** `CORE-50` への図表・画像貼付や PowerPoint 上での手作業微調整を終えた後は、エンジンの幾何保証・配色統制の射程外となるため、必要に応じて重要提案書や役員提出前の最終 `.pptx` に対し `.agents/skills/slide-visual-review/`（`production` モード・読み取り専用レポート出力）で全体調和・可読性・視線誘導の最終確認を行えます（手作業済み `.pptx` を JSON から上書き再生成しないでください）。

---

## 5. 標準テンプレートカタログ

<!-- BEGIN_TEMPLATE_CATALOG -->
登録テンプレート数: **18種**（`src/slide_engine/render_core_*.py` から自動同期）

| ID | テンプレート名 | 左右分割 | 下段帯 | 用途・構造制約 |
| :--- | :--- | :---: | :---: | :--- |
| `CORE-01` | Cover Slide | 不可 | 不可 | プレゼンテーション表紙タイトル・サブタイトル・発表者・日付・機密区分 |
| `CORE-02` | Executive Summary | 不可 | 不可 | エグゼクティブサマリー・縦積みストーリーラインと定量インパクト (3〜5段) |
| `CORE-03` | Parallel Pillars | 不可 | 不可 | 時系列・評価軸なしで共通テーマを2〜4本の対等なMECE柱へ横並列分解 (単体全幅専用・各1〜3ポイント・番号/バッジ禁止) |
| `CORE-04` | Section Divider / Agenda | 不可 | 不可 | 章扉・アジェンダ区切り (シンプル中扉／2〜6章アジェンダ一覧＋現在地ハイライト対応) |
| `CORE-10` | Data Table | 不可 | 対応 | 可変構造化表・評価比較マトリクス (1〜5列 × 1〜5行・単体全幅専用)・単位表記・行見出し・行/列ハイライト・列揃え・列幅比率 |
| `CORE-20` | Process Flow | 不可 | 不可 | 時系列・業務ステップ・フェーズ移行 (2〜5段階、矢羽根フロー＋オープン詳細列) |
| `CORE-25` | Timeline / Roadmap | 不可 | 不可 | 横軸期間スロット×縦軸ワークストリームの並行ロードマップ (3〜6期間 × 2〜5行、任意のマイルストーン行・領域補足・強調凡例対応) |
| `CORE-30` | Native Clustered Column Chart | 対応 | 対応 | OpenXML 集合縦棒グラフ (単体2〜6カテゴリ / 分割時2〜4カテゴリ・1〜4系列・系列または単一系列カテゴリ強調) |
| `CORE-31` | Native Clustered Horizontal Bar Chart | 対応 | 対応 | OpenXML 集合横棒グラフ (単体2〜6カテゴリ / 分割時2〜5カテゴリ・1〜2系列・長項目ラベルのランキング/比較・系列または単一系列カテゴリ強調) |
| `CORE-32` | Native Line Trend Chart | 対応 | 対応 | OpenXML マーカー付き折れ線グラフ (単体2〜12カテゴリ・分割時2〜8カテゴリ・1〜4系列・時系列推移/トレンド比較・系列強調) |
| `CORE-33` | Native Dual-Axis Combo Chart | 対応 | 対応 | OpenXML 2軸複合グラフ (集合縦棒1〜2系列×折れ線1系列・単体3〜8 / 分割時3〜5カテゴリ・左右異単位並列) |
| `CORE-34` | Native Stacked Column Chart | 対応 | 対応 | OpenXML 実数積み上げ縦棒グラフ (単体2〜6・分割時2〜4カテゴリ × 2〜4系列・総額推移＋内訳実数寄与・先頭系列強調) |
| `CORE-35` | 100% Stacked Composition Chart | 対応 | 対応 | 100%積み上げ縦棒グラフ (単体2〜6・分割時2〜4カテゴリ × 2〜4系列・構成比自動正規化・両端系列強調・母数注記推奨) |
| `CORE-40` | 2x2 Matrix | 不可 | 不可 | 縦軸・横軸（両極ラベル可変）付き4象限マトリクス (各象限1〜3点箇条書き・強調は最大1象限) |
| `CORE-50` | Visual Guide Frame | 対応 (40%可) | 対応 | 手動図解・スクショ・外部Excelブリッジチャート貼付用 WIP ガイド枠（作図指示メモ付き）＋下部キャプション |
| `CORE-60` | KPI Summary Cards | 対応 | 不可 | 重要指標ビッグナンバー縦積み横長カード (2〜3枚／左バー異常値強調・単位統合・要因解説必須) |
| `CORE-70` | Comparison Box | 不可 | 不可 | 観点軸で水平アラインされた Before/After・As-Is/To-Be 対比表 (2〜5観点) |
| `CORE-90` | Structured Takeaways | 対応 (40%可) | 不可 | 事実に対する示唆・論点整理ブロック (2〜3項目×各1〜2ポイント、単体全幅2カラム／左右分割縦積み対応) |
<!-- END_TEMPLATE_CATALOG -->

---

## 6. デザイン変更・テンプレート改修時の運用ワークフロー

ビジネス部門から「全社標準のフォントサイズを変更したい」「カード内の余白を広げたい」「特定テンプレートのレイアウトを調整したい」という要求が発生した場合は、以下のワークフローに従って変更を適用します。

### 6.1 役割分担

- **ビジネスオーナー / スライドデザイナー:** 変更したいデザイン要件（例：「本文フォントを `10.0pt` から `10.5pt` に変更」「カードのパディングを `0.20in` から `0.22in` に変更」）を決定し、エンジニアへ依頼します。
- **Pythonエンジニア（保守担当者）:** コード（SSOT）の定数修正、開発ツールの実行によるAI文字数ルールの再生成、および目視確認用 `.pptx` での品質確認を行います。

### 6.2 作業手順（エンジニア向け）

#### 手順1：SSOT（単一情報源）の修正

- 全社共通のフォントサイズや余白の変更 ➔ `src/slide_engine/core_base.py` の `SlideMaster` 定数を書き換えます。
- 個別テンプレートの箱の割り方や比率の変更 ➔ `src/slide_engine/render_core_XX.py` の `render_core_xx` 関数（および必要に応じて `examples/core_XX.json` のサンプルJSON）を書き換えます。

#### 手順2：派生ファイルの自動同期（CLI / pre-commit / CI検証）

`git config core.hooksPath .githooks` を実行済みであれば、`git commit` 時に自動で同期・ステージングされます。CI パイプラインでは `python -m slide_engine.devtools --check` および `python .agents/skills/slide-deck-author/scripts/sync_bridge_template.py --check` によって派生ファイルと第 3 層 Excel ひな形のゼロドリフトが機械的に検査されます。

手動で即時生成・確認する場合は以下のコマンドを実行します（`slide-engine-devtools` コマンドも同義です）。

```bash
python -m slide_engine.devtools
python .agents/skills/slide-deck-author/scripts/sync_bridge_template.py
```

これらにより全テンプレートの枠寸法・固定フォントサイズ・`SPEC` 定義から以下が一括同期されます。

- `artifacts/AI_SLIDE_RULES.md`（最新の上限文字数が反映されたAI用プロンプト仕様書）
- `artifacts/ai_slide_rules.json`（段階的プロンプト配信・Structured Outputs 向けの機械可読ルール＆JSON Schema・`design_tokens`）
- `examples/sample_deck.json`（全テンプレートの全ケースを一貫ストーリーで統合した通しサンプルJSON）
- `README.md`（標準テンプレートカタログ一覧テーブルおよび登録数）
- `artifacts/visual_check_deck.pptx`（最新の上限文字数・安全率適用後を詰め込んだ目視確認用スライド）
- `.agents/skills/slide-deck-author/assets/waterfall_bridge_template.xlsx`（`design_tokens` と完全同期された第 3 層標準 Excel ブリッジひな形）

#### 手順3：目視確認・視覚品質認証と品質検査（Type / Lint / Test）

1. `artifacts/visual_check_deck.pptx` をPowerPointで開き、変更後のフォントサイズや余白でテキストが枠内に美しく収まっていることを視覚的に確認します。
2. **エージェント視覚品質ゲート（PowerPoint 利用可能環境・推奨）:** `.agents/skills/slide-visual-review/` スキルを用いて 12 項目のデザイン・描画品質を検証します（PowerPoint 非導入の Linux/CI 環境では人間目視または別環境で書き出した PNG で代替します）。
   - **`SlideMaster`・共通描画基盤（`core_base.py` / `core_charts.py`）変更時**: `artifacts/visual_check_deck.pptx` 全スライドを `--timeout 300` で PNG 化し、`template-stress` モードで評価します。
   - **個別テンプレート `CORE-XX` 追加・改修時**: `artifacts/visual_check_deck.pptx` を `--timeout 300` で PNG 化して該当テンプレート登場スライド（`examples/sample_deck.json` の `template_id` / `right_template_id` 一致分）のみを `template-stress` モードで評価するとともに、`python -m slide_engine --input examples/core_XX.json --output output/core_XX.pptx` で出力した実用例デックを `production` モードで評価します。
3. 以下のコマンドでコード品質・テスト・差分ゼロ（`--check`）を検証します。

```bash
python -m slide_engine.devtools --check
python .agents/skills/slide-deck-author/scripts/sync_bridge_template.py --check
mypy src tests .agents
ruff check src tests .agents
ruff format --check src tests .agents
pytest tests/ -v
pytest -o pythonpath= .agents/ -v
```

#### 手順4：コミットとプルリクエスト

変更した `.py` ファイルと、自動同期された `artifacts/AI_SLIDE_RULES.md`・`artifacts/ai_slide_rules.json`・`examples/sample_deck.json`・`README.md`・`.agents/skills/slide-deck-author/assets/waterfall_bridge_template.xlsx` をコミットしてプルリクエストを作成します（pre-commit フック有効時は自動ステージングされます）。
