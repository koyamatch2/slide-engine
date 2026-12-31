# Slide Engine - System Governance & AI Coding Instructions

本ドキュメントは `slide_engine` の設計・開発規約（SSOT）である。すべての変更は本規約に従うこと。詳細な API・実装様式はコード自体を正本とし、本規約には普遍的なアーキテクチャ原則と境界契約のみを定める。

---

## 1. アーキテクチャ憲法

### 4層分離と単方向 DAG・OCP
1. **第1層 SSOT (`_ooxml.py`, `core_base.py`, `core_charts.py`, `models.py`, `render_core_*.py`)**: `_ooxml.py`（OOXML 低レベル操作の腐敗防止層）、`SlideMaster`（寸法・余白・色・固定フォント）と汎用図形・表プリミティブ（`core_base.py`）、ネイティブチャート描画・検証サブシステム（`core_charts.py`）、プラグイン基底契約（`models.py`）、および各テンプレートの自己完結定義を保持する。
2. **第2層 Build-time 逆算・Pre-flight 監査 (`audit.py`, `devtools.py`, `examples/core_*.json`)**: 純粋インメモリ監査モジュール `audit.py`（公開 SDK 層、ディスク I/O 禁止）が `observe_layout()` で実効枠と `ParagraphSpec` を傍受して上限文字数逆算および非破壊 Pre-flight 監査（実枠容量 `FieldCapacity` ＋ Tier 2 審美・密度 `LintIssue`）を実行する。`devtools.py` は単一フォルダ `examples/` 配下のテンプレート別サンプルデック JSON（`examples/core_*.json`）を本番同一の `PresentationDeck.model_validate_json` で読み込み、Git 管理下の派生成果物（`artifacts/AI_SLIDE_RULES.md`・`artifacts/ai_slide_rules.json`・`examples/sample_deck.json`・`README.md` カタログ）と Git 未追跡の目視確認用 `.pptx`（`artifacts/visual_check_deck.pptx`）を同期するとともに、`--check` でテキスト成果物のゼロドリフト・`visual_check_deck.pptx` のインメモリ生成・監査不動点（偽陽性 0・偽陰性 0）を自己検証する。
3. **第3層 上流 LLM・スキル境界 (`.agents/skills/`)**: `AI_SLIDE_RULES.md`・`ai_slide_rules.json` または公式 MCP Server（`slide-engine-mcp`）の Progressive Disclosure ツールを参照し、上限文字数内に要約した構造化 JSON を出力する（エージェント運用時は `audit_and_render` / `audit_deck` で自己修正ループを回す）。`.agents/skills/` 配下の上流プレイブック、出力後 Visual QA 補助 CLI（`export_slides.py`）、および標準 Excel ブリッジひな形（`assets/waterfall_bridge_template.xlsx`）＋純 Python 同期/検査 CLI（`sync_bridge_template.py`）は第 3 層／出力後検収ツールとして `src/slide_engine/` および `tests/` から完全疎結合（相互インポート禁止、`ai_slide_rules.json` の `design_tokens` 経由のみでトークン同期）に保つ。
4. **第4層 Run-time Dumb Renderer・エージェント境界 (`controller.py`, `cli.py`, `__main__.py`, `mcp_server.py`)**: 統合プラグインレジストリとデッキ構造契約で入力 JSON を検証し、固定座標・固定フォントで OpenXML へ変換する。CLI 引数解析・`STDERR` JSON テレメトリ・終了コード写像は `cli.py` に集約する。`mcp_server.py`（オプション `mcp` 依存）は Build-time 逆算済みルールバンドルを用いた段階的スキーマ配信と、実枠監査＋条件付き `.pptx` 確定出力の `stdio` サーバーを提供する。
- **DAG 原則**: 依存方向は `(_ooxml, models) ← core_base ← core_charts`、`(core_base, core_charts, models) ← render_core_*`、`(core_base, models) ← controller ← audit ← (__init__ / mcp_server)`、`controller ← cli ← (__main__ / mcp_server / devtools)`、`(core_base, core_charts, models, controller, audit, cli) ← devtools` に厳格固定する（`_ooxml` への直接参照は `core_base` と `core_charts` に限定し、`controller` / `audit` / `__init__` から `cli` への依存、`controller` / `audit` / `mcp_server` から `core_charts` への依存、`mcp_server` から `devtools` への依存、`__init__` / `__main__` からの低層直参照、およびテンプレート間の横参照を禁ずる）。

### Dumb Renderer と二元バリデーション（Tier 1 / Tier 2 分離）
- **Dumb Renderer 原則**: 実行時の文字幅推測・禁則シミュレーション・入力文字数に応じた動的フォント縮小やスタイル分岐は全面禁止。`SlideMaster` 定数に従って決定論的に描画する。
- **二元バリデーション**:
  - **Tier 1（構造・物理枠エラーのみ即遮断）**: OpenXML 破壊・実行時クラッシュ・スライド面テキスト 1,000 文字超・`notes`（`NotesText`：複数段落 `\n` 保持、最大 4,000 文字）超・物理枠寸法を決める要素数上限違反などの構造的違反のみ Pydantic で遮断する（Exit Code 1）。Build-time（`devtools.py`）では `quota` 等の容量破綻も即座に `ValueError` で遮断する。
  - **Tier 2（文字数超過・審美密度規律は Run-time 無条件素通し／Audit 検出）**: 1,000 文字以内のスライド面文字数超過および描画自体は安全に行える審美・密度規律（`BasePayload.lint_payload`：複数同時ハイライト、ラベル過密、中段ハイライト推奨等）は Run-time で遮断・警告・切り詰めせずそのまま描画し、微調整は PowerPoint 操作に委ねる一方、`audit_deck` / `audit_and_render` では `over_budget` / `lint_issues` として検出し上流エージェントへフィードバックする（発表者ノート `notes` はスライド面容量監査の対象外）。

### セキュリティ・CLI・MCP 境界
- **ランタイム外部画像 I/O 禁止**: パストラバーサル・画像爆弾対策のため `slide_engine` 本体は外部画像を一切読み込まない（`.agents/skills/` の出力後 Visual QA 用 PNG 書き出しは本体ランタイム外の補助境界）。
- **ストリーム分離と終了コード**: 本番 CLI では `STDOUT` を `.pptx` バイナリ専用、`STDERR` を単一行 JSON テレメトリ専用とする。公式 MCP サーバー（`slide-engine-mcp`）では `STDOUT` を JSON-RPC フレーム専用、`STDERR` を起動エラー JSON 専用とする。OS 終了コードは `0: 成功 / 1: 検証エラー / 2: エンジン障害 / 3: I/O エラー` で Fail-Closed に停止させる。
- **MCP 出力パス境界と Tier 2 書き込みゲート**: `audit_and_render` の `output_path` は起動時 `--output-dir` 配下の `.pptx` ファイルに厳格限定し、パストラバーサル・許可外ルート・非 `.pptx`・未存在親ディレクトリを書き込み前に Fail-Closed 遮断する。Tier 2 超過または Lint 警告が存在する間は既定でディスク書き込みを行わず（`rendered: false`）、自律収束後または明示 `allow_tier2_warnings=true` 時のみ `.pptx` を確定出力する。

---

## 2. 修正・設計原則（足し算のパッチ当て禁止）

不具合や規約違反に対し、場当たり的な `if` 分岐・救済フォールバック・個別テストを積み上げてはならない。以下の優先順で解決せよ。

1. **Step 1（設計縮小・SSOT・Fail-Fast）**
   - 広い入力空間が原因なら、`models.py` の基底型や各テンプレートの `Field` / `SPEC` 制約を狭めて原因ごと消去する。
   - 複数箇所の重複ロジックは汎用ヘルパーへ統合して SSOT 化する。責務の境界を伴わない無意味なバケツリレー分割や、未発生ケースへの先行回避コード（YAGNI 違反）を禁ずる（観測と判定の分離、AST・要素種別ごとの分割、`parametrize` による展開はこれに該当しない）。
   - 容量破綻を最小値クランプ等で隠蔽せず、破綻時は即座に例外送出する。
2. **Step 2（宣言的制約で吸収）**
   - テンプレート固有の相関制約は `render_core_XX.py` の `@model_validator` と `examples/core_XX.json` のサンプル値で完結させ、`tests/` へ個別検証を持ち込まない。
3. **Step 3（創発的性質と外部境界契約のみ `tests/` へ）**
   - 本番コードに入れない全体整合性（4層 DAG・カプセル化、幾何包含・非重複、OOXML・フォント不変性、逆算単調性）と外部プロセス境界（CLI / MCP `stdio`）の Fail-Closed 契約のみを `tests/` で検証する（全量ゼロドリフトと監査不動点は `devtools --check` で検証する）。

---

## 3. テンプレート開発契約（`src/slide_engine/render_core_XX.py` / `examples/core_XX.json`）

- **自己完結（Zero-Touch）**: テンプレートの追加・改修・削除は `src/slide_engine/render_core_<正の整数>.py` と `examples/core_<正の整数>.json` の対＋`python -m slide_engine.devtools` 実行で完結させる。本番コード（`src/slide_engine/`）へのサンプルデータのハードコードは禁ずる。基盤層（`_ooxml.py` / `core_base.py` / `core_charts.py` / `models.py` / `controller.py` / `cli.py` / `audit.py` / `devtools.py` / `mcp_server.py`）および `tests/` は変更しない。なお、§2 の重複統合（SSOT）と本節の境界として、描画アルゴリズム・境界検証などの実行ロジックは基盤層（`core_base.py` / `core_charts.py` / `models.py`）へ SSOT 化する一方、宣言的な Pydantic スキーマ（`CoreXXPayload`）と数行の描画アダプタは局所性と Zero-Touch を優先して各テンプレートに独立保持する（意図的 WET）。
- **正本参照**: 描画プリミティブ・組版指定・定数トークンは `src/slide_engine/core_base.py`、`src/slide_engine/core_charts.py` および `src/slide_engine/models.py` の実装を直接参照すること。
- **最小契約**:
  - `render_core_<正の整数>.py` および `examples/core_<正の整数>.json` の数値 ID は 1 対 1 で対応させ、既存テンプレートと重複させない（ゼロ埋めの有無が異なる `01` と `1` の併存も禁止）。
  - ペイロードは `BasePayload`、文字列は `SafeText`（および派生型 `AsciiText` / `UnitText`）を使用し、`SPEC = TemplateSpec(...)` と `render_core_<数値>(slide, payload, box) -> None` を定義する。
  - `examples/core_<数値>.json` は本番同一の `PresentationDeck`（`{"slides": [...]}`）形式とし、全テンプレート共通の一貫したストーリーのもと、先頭スライドに単体配置の最小枠ワーストケース（最大要素数・最小期間スパン・最多系列数等）、続けて左右分割・任意項目有無・要素数境界等の全パターンケースを網羅する。
  - 共通の寸法・余白・色・フォントサイズは `SlideMaster` 定数と `ColorKey` を参照し、テンプレート固有の局所寸法・組版パラメータのみモジュール先頭の `Final` 定数として定義する（インラインのマジックナンバーや `Length` への `Inches()` 二重スケーリングは禁止）。
  - 図形・テキスト・表の描画は `ShapeBuilder` プリミティブ経由、ネイティブチャートの描画は `add_chart()` / `add_combo_chart()` 経由で行い、`box` 起点の相対座標で 1 EMU 以内に収め、`observe_layout()` の逆算経路に乗せる。

---

## 4. `tests/` 記述規約（フラット構造・6大不変条件）

- **フラット構造（DAMP）**: 独自テスト DSL・ダミーモデル群・複雑なヘルパーを作らず、フラットな `def test_*` または単純な `@pytest.mark.parametrize` で記述する。テスト内の補助コードが肥大化した場合は引き算で整理する。
  - `pyproject.toml` の `per-file-ignores` において `tests/*` に許容するのは `PLR2004` のみとし、複雑度系ルール（`C901`, `PLR0912`, `PLR0913`, `PLR0915`）や広域免除の追加、および `ignore` の拡張や上限閾値（`max-complexity`, `max-args`, `max-branches`, `max-statements`）の引き上げを禁止する。
  - テストの肥大化で Linter に抵触した場合は免除を足さず、観測と判定の分離または `parametrize` 分割で引き算する。
  - 技術的理由で局所的な免除が避けられない場合のみ、該当行へ理由コメント付きの `# noqa: <RULE>  # 理由` を付す（ルール指定なき `# noqa` は `PGH004`、不要な `# noqa` は `RUF100` で機械遮断する）。
- **普遍性とカプセル化**:
  - プライベートメンバ（`_` 始まり）へのアクセス・インポート、およびパッケージ公開 SDK（`__init__.__all__`）や層境界（`<module>.__all__`）へ不要な内部実装をテスト目的で公開することを禁ずる。
  - `tests/` および `.agents/` テストは本番コード（`src/slide_engine/`・`.agents/` 補助スクリプト）をインポートせず、外部サブプロセス境界（CLI / MCP `stdio`）と独立仕様リテラルのみで検証する。
  - 個別プラグイン（`render_core_*`）のインポートや特定テンプレート ID（`CORE-COMMON` を除く）のハードコードを禁ずる。プラグイン層は全登録テンプレートに対する普遍的不変条件として検証する。
- **トートロジー・1対1ミラー禁止**: 本番の計算式・定数・OpenXML 属性代入を 1 対 1 でなぞる正常系単体テスト、型・Pydantic で保証済みの再アサート、`devtools --check` と重複するテスト、およびテスト自身を検査する自己 AST メタテストは記述しない。仕様定数（寸法・書体・許容フォントサイズ・文字数上限）の期待値は本番コードからインポートせず、テスト側に独立リテラルとして保持すること。`tests/` および `.agents/` 配下の第 3 層テスト（`test_*.py`）の両方において、不変条件化できない外部 OS/COM モックや対象関数差し替え（`monkeypatch` / `unittest.mock` / `sys.modules` / `setattr` / `delattr`）を禁ずる。
- **不変条件の検証枠組み（`tests/` ＋ `devtools --check`）**:
  1. 4層単方向 DAG・`__all__` カプセル化・ランタイム Filesystem Purity・第 3 層隔離（テンプレート／サンプル／ルールの全単射と未観測フィールド遮断は `devtools --check` へ内蔵）
  2. XML 1.0 文字安全境界契約（有効境界文字の正規化描画と禁止制御文字・サロゲートの CLI Fail-Closed 遮断）
  3. 1 EMU 幾何包含・非重複・ECMA-376 OOXML 準拠・1,000 文字全文素通し時のレイアウト／フォント不変性（ネイティブチャート内部は PowerPoint 自動レイアウト領域のため射程外とし、近似幅による上限文字数逆算で衝突リスクを緩和する）
  4. 分割幅縮小に対する逆算上限文字数の単調性（全量ゼロドリフト・実枠単調性・100% 充填／+1 単位摂動の監査不動点は `devtools --check` へ内蔵）
  5. 本番 CLI（`STDOUT` バイナリ／`STDERR` 単一行 JSON）・公式 MCP サーバー（Progressive Disclosure・出力サンドボックス・Tier 2 書き込みゲート開閉・`stdio` JSON-RPC 往復）のストリーム純粋性と共通終了コード（`0/1/2/3`）

---

## 5. 変更完了時の必須検証ゲート

コード・テンプレート・規約を変更した際は、以下 8 コマンドすべてがエラーゼロ（Exit Code 0）であることを確認せよ。

```bash
python -m slide_engine.devtools
python -m slide_engine.devtools --check
python .agents/skills/slide-deck-author/scripts/sync_bridge_template.py --check
mypy src tests .agents
ruff check src tests .agents
ruff format --check src tests .agents
pytest tests/ -v
pytest -o pythonpath= .agents/ -v
```
