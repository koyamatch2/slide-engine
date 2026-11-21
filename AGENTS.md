# Slide Engine - System Governance & AI Coding Instructions

本ドキュメントは `slide_engine` の唯一の設計・開発規約（SSOT）である。すべての変更（人間・AI エージェント）は本規約に絶対服従すること。

---

## 1. アーキテクチャ憲法

### 4層分離と単方向 DAG・OCP
1. **第1層 SSOT (`core_base.py`, `render_core_*.py`)**: `SlideMaster`（寸法・余白・色・固定フォント）と各テンプレートの自己完結定義を保持する。
2. **第2層 Build-time 逆算 (`devtools.py`)**: `observe_layout()` で実効枠と `ParagraphSpec` を傍受し、安全率（見出し 90% / 本文・セル 80%）で推奨文字数（内部 `rec_chars`。`artifacts/AI_SLIDE_RULES.md` 上では過充填防止のため 100% 物理上限を非公開とし「上限文字数」として提示）を逆算し、`artifacts/AI_SLIDE_RULES.md`・`examples/sample_deck.json`・`README.md` カタログ・`artifacts/visual_check_deck.pptx` を同期する。
3. **第3層 上流 LLM**: `AI_SLIDE_RULES.md` を参照し、上限文字数内に要約した構造化 JSON を出力する。
4. **第4層 Run-time Dumb Renderer (`controller.py`, `__main__.py`)**: 受け取った JSON を固定座標・固定フォントで OpenXML へ変換する。
- **DAG 原則**: 依存方向は `core_base` ← `models` ← `render_core_*` ← `controller` ← `__main__` / `devtools` に厳格固定し、テンプレート間の横参照を禁ずる。

### Dumb Renderer・二元バリデーション・2特例
- **Dumb Renderer 原則**: 実行時の文字幅推測・禁則シミュレーション・動的フォント縮小ループは全面禁止。`SlideMaster` 定数と固定行高倍率で愚直に描画する。
- **構造エラーのみ遮断**: OpenXML 破壊・実行時クラッシュ・1,000文字超を防ぐ構造的エラーのみ Pydantic で即遮断する（Exit Code 1）。`renders_header=True` テンプレートでは `title`（24pt / `max_lines=1` / `is_heading=True` / `MSO_ANCHOR.TOP` 固定）と `lead`（16pt / `max_lines=2` / `is_heading=False`）の双方を構造上必須とする。
- **Build-time `quota` Fail-Fast 契約**: モデル定義に明示された `quota`（`[max, rec]`）が `observe_layout()` 実測の物理容量を超過した場合、`devtools.py` は Build-time で即座に `ValueError` を送出して停止する（Run-time の超過文字数無警告素通し原則は不変）。
- **文字数超過は無条件素通し**: 上限文字数（内部推奨 `rec_chars` / 物理 `max_chars`）超過（1,000文字以内）や左右分割時の密度超過は遮断・警告・退避置換せずそのまま描画し、微調整は人間の PowerPoint 操作に委ねる。
- **動的フォント切替の2特例**: 入力文字数に応じたスタイル分岐は厳禁。幾何・要素密度による固定トークン切替のみ以下2箇所を許可する。
  - `CORE-10`（データテーブル）: 行数 > 6、列数 > 4、または左右分割時（`box.width < SlideMaster.CONTENT_BOX.width`）に `FONT_PT_TABLE_COMPACT`、標準時は `FONT_PT_TABLE_CELL`。
  - `CORE-60`（KPI サマリー）: 要素数 > 3 または左右分割時（`box.width < SlideMaster.CONTENT_BOX.width`）に `FONT_PT_KPI_SPLIT`、標準時は `FONT_PT_KPI_VALUE`。

### セキュリティ・CLI 境界憲法
- **外部画像 I/O 禁止**: パストラバーサル・画像爆弾対策のため外部画像は読み込まず、`CORE-50` ガイド枠で代替する。
- **ストリーム分離**: `STDOUT` は `.pptx` バイナリ専用（ログ混入厳禁）、`STDERR` へ単一行 JSON テレメトリを出力する。
- **終了コードと Fail-Closed**: OS 終了コードは `0: 成功 / 1: 検証エラー / 2: エンジン障害 / 3: I/O エラー`。プレゼンテーションは常に 16:9 白紙プレゼンテーションをメモリ上で固定生成し、入出力失敗時は Exit Code 3 で即停止させる。

---

## 2. 修正・設計原則（足し算のパッチ当て禁止）

不具合や規約違反に対し、場当たり的な `if` 分岐・救済フォールバック・個別テストを積み上げてはならない。関数・定数の適切な整理による凝集度向上を基本とし、以下の優先順で解決せよ。

1. **Step 1（設計縮小・SSOT・Fail-Fast）**
   - 不要に広い入力空間が原因なら、`models.py` の基底型（`SafeText` 等）や各テンプレートの `Field` / `SPEC` 制約を狭めて原因ごと消去する。
   - 本番コード（`src/`）で複雑度・引数上限回避のための無意味なバケツリレー関数分割や冗長分岐を禁ずる。
   - 公開 API・プラグイン境界の正当な Fail-Fast 検証は維持しつつ、身内コード検閲用の過剰な実行時メタ検査（型木ウォーカーや `inspect.signature` 文字列比較等）を増やさない。
   - YAGNI 徹底：現存テンプレートで発生しない仮定ケースへの先行回避コードを `src/` に入れない。
   - 設計・逆算・境界検証時の容量破綻を最小値クランプ等で 1 以上に偽装・隠蔽しない。既存式・順序を正しく差し替え、破綻時は本体・`devtools.py` で即座に例外送出する（正常な視覚表現上の最小寸法定数と混同しない）。
   - 複数関数・モジュール間の重複ロジックは汎用ヘルパーへ統合して SSOT 化する。
2. **Step 2（宣言的制約で吸収）**
   - テンプレート固有の複合・相関制約は `render_core_XX.py` の `@model_validator` で宣言的に完結させ、`tests/` へ個別検証を持ち込まない。
   - 未到達の極性・密度・バリエーション分岐は、まず `SPEC.sample_payload` / `secondary_sample_payload` の代表値選定で踏ませる。
   - `tests/` の汎用変成は型非依存の `1_char` / `300_chars` / `opt_none` に限定し、型アノテーション走査や数値変成ヘルパーを足さない。
3. **Step 3（創発的性質と基盤境界契約のみ `tests/` へ）**
   - Dumb Renderer 原則を守るため本番に入れない全体整合性（1 EMU 幾何包含・2D 非重複、1文字 vs 300文字フォント不変性、逆算単調性、ゼロドリフト）と基盤層公開 API の Fail-Fast 契約に限り `tests/` の6大不変条件内で検証する。

---

## 3. テンプレート開発契約（`src/slide_engine/render_core_XX.py`）

- **1ファイル完結（Zero-Touch）**: テンプレートの追加・改修・削除は `src/slide_engine/render_core_<正の整数>.py` 1ファイル＋`python -m slide_engine.devtools` 実行で完結させる。`models.py` / `controller.py` / `core_base.py` / `tests/` は変更しない（ID 順は `natural_sort_key` で統一）。
- **正本参照先（API・実装様式はコード自体を正本として直接参照せよ）**:
  - 基盤・定数・描画プリミティブ: `src/slide_engine/core_base.py`
  - 基底型・`TemplateSpec` 契約: `src/slide_engine/models.py`
  - 実装例: `src/slide_engine/render_core_40.py`（基本構成）、`src/slide_engine/render_core_30.py`（`@model_validator`・左右分割）
- **最小契約**:
  - ペイロードは `BasePayload`、文字列フィールドは `SafeText` を継承・使用し、`SPEC = TemplateSpec(...)` を定義する。
  - フォントサイズ・余白・色は必ず `SlideMaster` 定数と `ColorKey` のみを参照する（独自数値のハードコード禁止）。
  - エントリーポイントは `render_core_<数値>(slide: Slide, payload: CoreXXPayload, box: BoundingBox) -> None` とし、`box` 起点の相対座標で全図形を 1 EMU 以内に収める。
  - 同一ペイン内の縦積み見出しと本文は別ボックスに上下分割せず、`ShapeBuilder.add_styled_paragraph_stack`（または `add_styled_card` / `add_headed_card` / `add_styled_textbox` / `add_table` / `add_chart`）に統一し、図形・矢印描画には `add_rect` / `add_arrow` を使用して `devtools.py` の `observe_layout()` 傍受経路に乗せる。
- **実装上の落とし穴**:
  - **EMU 二重スケーリング厳禁**: `box.left` 等はすでに EMU（`Length`）のため `Inches(box.left + ...)` は厳禁。EMU 演算結果は必ず `Length(int(...))` でラップする。
  - **`ParagraphSpec` の宣言的組版指定**: `bold` と `is_heading`（既定 `False`）は独立であり、見出し（安全率90%・既定1行）には `is_heading=True` を明示し、非見出しの1行固定ラベルには `max_lines=1` を明示する。`bold_lead_in=True` は `bold=False` の場合にのみ `"："` または `": "` の先頭一致位置で決定論的に 2-Run 分割（先頭記号・空白を除いた前半および後半がともに非空の場合のみ）を行う。
  - **セマンティックカラー規律とオープン設計**: `status_positive` / `status_negative` は数値・増減の極性表現専用とし、`accent` は戦略・最重要項目の強調専用として意味を分離する。`CardStyle` で背景なし（`bg_color=None`）とする場合は `border_color=None` 必須とし、区切りには `bottom_rule_color="border"`（`SlideMaster.RULE_THICKNESS` 固定）を用いる。
  - **メタデータ書式**: `Field(description="...")`、`json_schema_extra={"quota": [max, rec]}`（`quota` はリスト表記）。

---

## 4. `tests/` 記述規約（フラット構造・6大不変条件）

- **DAMP 原則のフラット構造**: テスト関数数に固定上限を設けず、ヘルパー量産で複雑度を横に逃がさない。フラットな `def test_*` または単純な `@pytest.mark.parametrize` データテーブルで記述する（Ruff ルールや `# noqa` の無断緩和は禁止）。
- **禁止事項**:
  - 独自テストフレームワーク（クロージャ生成 DSL・メタ検査用ダミーモデル群・自前ファザー）、本番計算式をなぞる1対1正常系単体テスト、Pydantic 等の外部フレームワーク自体の再テスト。
  - プライベートメンバ（`_` 始まり）へのアクセス・インポート、およびランタイム層（`core_base` / `models` / `controller`）の内部ヘルパーから `_` を剥がして本番未使用の公開 API（`__all__`）へ偽装すること（`devtools.py` の共有ヘルパーを除く）。
  - 個別プラグイン（`slide_engine.render_core_*`）のインポート、特定テンプレート ID（`CORE-COMMON` を除く）のハードコード、特定プラグインの要素数依存マジックナンバー。
  - プラグイン層の検証は `TEMPLATE_REGISTRY` 全体に対する普遍的不変条件（`@pytest.mark.parametrize("tid", ...)` 等）として記述する。
  - プロダクションの計算式・係数・閾値のコピー（トートロジー）および構築・型制約で保証済み値の再アサート。
  - 条件分岐でアサーション 0 件のまま素通りする空振り parametrize、および `devtools --check`（成果物同期・監査デッキ描画検証）と重複するテストの再実装。
- **6大不変条件の枠組み**:
  1. DAG・OCP・全単射
  2. 基盤層 Fail-Fast 境界契約
  3. プラグイン二元検証（構造エラー遮断・1,000文字素通し）
  4. 1 EMU 幾何包含・非重複とフォント不変性
  5. 逆算の単調性（ゼロドリフトと監査デッキ検証は `devtools --check` に一本化）
  6. CLI ストリーム分離と終了コード
- **事後剪定**: テスト内の非 `test_*` ヘルパー／ダミークラスや本番 `__all__` のテスト専用 API が肥大化した場合は、禁止ルール追加ではなく別タスクの引き算でフラットに戻す。

---

## 5. 変更完了時の必須検証ゲート

コード・テンプレート・規約を変更した際は、以下 6 コマンドすべてがエラーゼロ（Exit Code 0）であることを確認せよ。

```bash
python -m slide_engine.devtools
python -m slide_engine.devtools --check
mypy src tests
ruff check src tests
ruff format --check src tests
pytest tests/ -v
```
