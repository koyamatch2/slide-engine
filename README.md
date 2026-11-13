# Slide Engine - 運用・実行マニュアル (README.md)

**設計時の事前計算（Build-time）と、実行時の高速・単純レンダリング（Run-time）を分離したエンタープライズ向け PowerPoint 自動生成エンジン**

本ドキュメントは、`slide_engine` のアーキテクチャ概要、環境構築、CLI / Docker 実行、企業スライドマスター（`.pptx`）の配置、およびデザイン変更・テンプレート改修時の運用ワークフローを定義します。

> **関連ドキュメント（SSOT）:**
>
> - 最上位の設計原則・責務分界・禁止アンチパターン ➔ **`Rule.md`** を参照。
> - 新規テンプレート（`CORE-XX`）の追加・レイアウト改修リファレンス ➔ **`TEMPLATE_DEV_GUIDE.md`** を参照。

---

## 1. システム概要とアーキテクチャ思想

`slide_engine` は、生成AI（LLM）が出力した構造化JSONデータを、全社標準デザインの PowerPoint（`.pptx`）ファイルへ高速かつ決定論的に変換するレンダリングエンジンです。

### コア設計原則（4層分離アーキテクチャ）

1. **単一情報源（SSOT: `src/slide_engine/`）:**
   スライド寸法、余白（`GRID_GAP`, `CARD_PADDING_X`, `CARD_PADDING_Y`, `SPLIT_GAP`）、カラーパレット、および階層別の固定フォントサイズ（`FONT_PT_*`）を `SlideMaster`（`core_base.py`）で一元管理し、各テンプレート（`render_core_*.py`）は相対座標の分割と固定フォント描画のみを定義します。
2. **設計時の上限文字数逆算（Build-time: `src/slide_engine/devtools.py`）:**
   開発ツール（`python -m slide_engine.devtools`）が全テンプレートにマーカー文字列を注入してダミー描画を行い、各テキスト枠の実寸と固定フォントサイズから「推奨文字数（見出し安全率90%・本文/セル安全率80%）」を自動逆算して、生成AI用のルール定義書（`artifacts/AI_SLIDE_RULES.md`）と目視確認用スライド（`artifacts/visual_check_deck.pptx`）を出力します。
3. **上流AIによる文字数統制（LLM Prompting）:**
   生成AIは `artifacts/AI_SLIDE_RULES.md` をシステムプロンプト（知識ベース）として読み込み、指定された推奨文字数以内に要約したJSONペイロードを生成します。
4. **実行時の単純・高速描画（Run-time: Dumb Renderer）:**
   本番レンダラーは、実行時に文字幅の推測や動的フォント縮小ループを一切行いません。受け取ったJSONの「OpenXMLを破壊する構造整合性」のみを検証し、固定座標・固定フォントサイズでそのまま `.pptx` を出力します（万一の数文字のはみ出しはエラー停止させず、出力後に人間がPowerPoint上で微調整する運用とします）。

---

## 2. ディレクトリ構成

```text
slide-engine/
├── .github/workflows/ci.yml      # CIパイプライン定義 (Ruff, Mypy strict, Pytest, Devtools, Docker)
├── artifacts/                    # 【開発ツールが出力する自動生成成果物】
│   ├── AI_SLIDE_RULES.md         # 生成AIに読み込ませるテンプレート選択・推奨文字数ルール定義書
│   └── visual_check_deck.pptx    # 逆算された推奨文字数を流し込んだ目視確認用サンプルスライド
├── assets/                       # 企業マスター (.pptx) 格納ディレクトリ
│   └── corporate_blue.pptx       # デフォルト参照されるベーステンプレート (任意配置)
├── examples/
│   └── sample_deck.json          # 全テンプレート・複合分割を網羅した動作確認用サンプルJSON
├── output/                       # 生成された .pptx の出力先ディレクトリ
├── src/slide_engine/             # 【本番レンダラー & 共有資産 (SSOT)】
│   ├── __init__.py               # パッケージ公開API
│   ├── __main__.py               # 本番実行用CLIエントリポイント (STDIN/STDOUT・テレメトリ出力・終了コード制御)
│   ├── core_base.py              # [SSOT] SlideMaster (固定フォント/余白/色)、BoundingBox、ShapeBuilder、natural_sort_key
│   ├── models.py                 # [SSOT] StrictModel、SafeText、TemplateSpec、Deckモデル、遅延不変レジストリ (get_template_registry)
│   ├── controller.py             # スライド生成オーケストレーター (動的ディスパッチ・テレメトリ集計)
│   ├── devtools.py               # [Build-time] 上限文字数の自動逆算・AIルール生成・目視確認用PPTX出力ツール
│   └── render_core_*.py          # [SSOT] 厳選10種テンプレートプラグイン (CORE-01〜CORE-80)
├── tests/
│   └── test_engine.py            # ディスパッチ整合性・構造バリデーション・長文素通し・描画完走の単体テスト
├── Dockerfile                    # マルチステージ・非root実行コンテナ定義
├── docker-compose.yml            # ローカル実行・ボリュームマウント定義
├── pyproject.toml                # 依存関係・Ruff (TID251, SLF001, C901)・Mypy strict 設定
├── Rule.md                       # 最上位アーキテクチャ憲法
├── TEMPLATE_DEV_GUIDE.md         # テンプレート新規開発・改修リファレンス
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

# パッケージと開発用依存ライブラリのインストール
pip install -e ".[dev]"

# 1. 厳格な静的型チェック (strict mode)
mypy src tests

# 2. リンター＆複雑度チェック (TID251: 禁止API, SLF001: プライベート参照, C901: 複雑度10以下)
ruff check src tests

# 3. テストスイートの実行
pytest tests/ -v

# 4. 開発ツールによる AI ルール定義書 & 目視確認用 PPTX の生成
python -m slide_engine.devtools
```

---

## 4. 本番運用フロー（スライド生成の実行）

### Step 1: 生成AI（LLM）によるJSONの作成

上流の生成AI（Microsoft 365 Copilot エージェント等）のシステムプロンプトまたは知識ベースに、最新版の `artifacts/AI_SLIDE_RULES.md` を登録します。生成AIは記載された「単体配置時・左右分割時のフィールド別推奨文字数」および執筆ルール（体言止め等）に従ってプレゼンテーション構成JSONを出力します。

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

本番レンダラーは「OpenXMLを破壊する構造エラー」のみを遮断し、推奨文字数の超過では停止しません。

| 終了コード | 状態 | 発生条件と対処方法 |
| :---: | :--- | :--- |
| **`0`** | **正常完了 (Success)** | すべてのスライドが正常に `.pptx` として出力された状態。 |
| **`1`** | **入力・構造検証エラー (Validation Error)** | JSON構文エラー、未知の `template_id`、必須キーの欠落、リスト要素数の上限・下限違反、テーブルの列数不一致、チャートの系列数不一致など、構造的な不整合がある場合。`STDERR` のエラー箇所を確認してJSONを修正します。 |
| **`2`** | **エンジン実行時エラー (Engine Error)** | 描画ディスパッチやプレゼンテーション生成中に継続不可能な例外が発生した場合。 |
| **`3`** | **入出力・マスター破損エラー (I/O Error)** | 出力先ディレクトリの書き込み権限不足・保存失敗、または配置された企業マスター `.pptx` が破損しており読み込み・パージに失敗した場合（`MasterAssetError`）。 |

*(※旧バージョンの `--fail-on-fallback` オプション、Exit Code `4`、および `CORE-00` 退避スライド機能は廃止されました)*

#### 構造化テレメトリログ

生成完了時、**標準エラー出力（`STDERR`）** に以下の JSON ログが1行出力されます。

```json
{"event": "deck_generation_summary", "total_slides": 12, "rendered_slides": 12, "duration_ms": 135.4, "theme_name": "corporate_blue", "master_loaded": true}
```

### Step 3: 人間による最終確認・微調整（Post-Process）

生成された `.pptx` ファイルをPowerPointで開き、以下の最終仕上げを行います。

1. **`CORE-50`（ビジュアルガイド枠）への図解挿入:** ガイド枠の指示テキストに従い、システム構成図やスクリーンショット等の画像を貼り付けます。
2. **微細な文字溢れの調整:** 生成AIが推奨文字数を超えて出力した箇所がある場合、PowerPoint上で該当テキストを数文字削るか改行位置を整えます。

---

## 5. 企業スライドマスター（.pptx）の配置と標準テンプレートカタログ

### 5.1 企業スライドマスターの継承仕様

1. **配置場所:** PowerPoint で作成したマスターファイルを `assets/{theme_name}.pptx`（デフォルトは `assets/corporate_blue.pptx`）として配置します。
2. **不在時のフォールバック:** 指定された `.pptx` が存在しない場合、エラー終了せず、自動的に 16:9（13.333 × 7.5 インチ）の白紙プレゼンテーションをメモリ上で初期化します（テレメトリの `master_loaded: false`）。
3. **破損・ロード失敗時の厳格停止:** マスターファイルが存在するにもかかわらず破損していたりアクセス権限がない場合、サイレントに白紙フォールバックせず、Exit Code 3（I/O Error: `MasterAssetError`）で即座にエラー停止して障害検知を可能とします。
4. **既存ダミースライドの自動パージと初期枠消去:** マスター `.pptx` 内の既存スライドはロード時に自動削除され、各スライド生成直後に `clean_slide_canvas()` によってスライド上の図形（レイアウトプレースホルダー等）がすべて消去されクリーンな描画領域が確保されます（マスター／レイアウト側の背景グラフィック・企業ロゴ・フッターはそのまま維持されます）。

### 5.2 標準テンプレートカタログ一覧（厳選10種）

| ID | 名称 | 用途・構造制約 | 左右分割 |
| :--- | :--- | :--- | :---: |
| `CORE-01` | 表紙 (Cover) | プレゼンテーション表紙タイトル・サブタイトル・発表者・日付 | 不可 |
| `CORE-02` | アジェンダ (Agenda) | 目次・セクション中扉・現在地ハイライト（1〜8項目） | 不可 |
| `CORE-10` | データテーブル (Table) | 可変構造化表（1〜8列 × 1〜15行）・特定行ハイライト | **対応** |
| `CORE-20` | プロセスフロー (Process) | 時系列・業務ステップ（2〜6段階） | **対応** |
| `CORE-30` | ネイティブチャート (Chart) | OpenXML 縦棒・横棒・折れ線・円グラフ（円グラフは単一系列のみ） | **対応** |
| `CORE-40` | 2×2マトリクス (Matrix) | 縦軸・横軸ラベル付き4象限ポジショニングマップ | **対応** |
| `CORE-50` | ビジュアル枠 (Visual Frame) | 手動図解・スクショ貼付用ガイド枠＋下部キャプション | **対応** |
| `CORE-60` | KPIカード (KPI Cards) | 重要指標ビッグナンバー並列カード（2〜4枚） | **対応** |
| `CORE-70` | 左右対比 (Comparison) | Before/After・As-Is/To-Be 比較ボックス（各列1〜6ポイント） | **対応** |
| `CORE-80` | ウォーターフォール (Waterfall) | 累積・増減ステップチャート（2〜8段階、幾何トポロジー完全接続） | **対応** |

---

## 6. デザイン変更・テンプレート改修時の運用ワークフロー

ビジネス部門から「全社標準のフォントサイズを変更したい」「カード内の余白を広げたい」「特定テンプレートのレイアウトを調整したい」という要求が発生した場合は、以下のワークフローに従って変更を適用します。

### 6.1 役割分担

- **ビジネスオーナー / スライドデザイナー:** 変更したいデザイン要件（例：「本文フォントを `10.0pt` から `10.5pt` に変更」「カードのパディングを `0.20in` から `0.22in` に変更」）を決定し、エンジニアへ依頼します。
- **Pythonエンジニア（保守担当者）:** コード（SSOT）の定数修正、開発ツールの実行によるAI文字数ルールの再生成、および目視確認用 `.pptx` での品質確認を行います。

### 6.2 作業手順（エンジニア向け）

#### 手順1：SSOT（単一情報源）の修正

- 全社共通のフォントサイズや余白の変更 ➔ `src/slide_engine/core_base.py` の `SlideMaster` 定数を書き換えます。
- 個別テンプレートの箱の割り方や比率の変更 ➔ `src/slide_engine/render_core_XX.py` の `render_core_xx` 関数を書き換えます。

#### 手順2：開発ツールの実行（AIルール定義書の自動更新）

修正後、必ず以下のコマンドを実行します。

```bash
python -m slide_engine.devtools
```

このモジュールが全テンプレートの新しい枠寸法と固定フォントサイズをフックして逆算し、以下を自動出力します。

- `artifacts/AI_SLIDE_RULES.md`（最新の推奨文字数が反映されたAI用プロンプト仕様書）
- `artifacts/visual_check_deck.pptx`（最新の推奨文字数を詰め込んだ目視確認用スライド）

#### 手順3：目視確認と品質検査（Type / Lint / Test）

1. `artifacts/visual_check_deck.pptx` をPowerPointで開き、変更後のフォントサイズや余白でテキストが枠内に美しく収まっていることを視覚的に確認します。
2. 以下のコマンドでコード品質とテストを検証します。

```bash
mypy src tests
ruff check src tests
pytest tests/ -v
```

#### 手順4：コミットとプルリクエスト

変更した `.py` ファイルと、自動更新された `artifacts/AI_SLIDE_RULES.md` をセットでコミットしてプルリクエストを作成します。
