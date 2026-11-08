# Slide Engine 新アーキテクチャ実装計画書 (IMPLEMENTATION_PLAN.md)

本ドキュメントは、スライド自動生成エンジン「Slide Engine」のアーキテクチャ・リファクタリングをエラーゼロで完遂するための、詳細かつ段階的な実行計画書である。
`DESIGN_SPECIFICATION.md` に定義された設計仕様に基づき、全16ステップを計画的に実行する。

---

## 1. 実装方針と基本ルール

### 1.1 基本規約
1. **Python 3.12+ のモダン構文:** 型ヒント、パターンマッチング、f-strings を徹底。
2. **Pydantic V2 準拠:** `model_validator`, `Field` による構造的防御の徹底。
3. **マジックナンバーの根絶:** すべての寸法・余白・フォントサイズは `SlideMaster` 定数を参照。
4. **チャット上への不要な大量コード出力禁止:** ファイル編集・作成・削除を直接実行し、進捗と検証結果を簡潔に報告。

### 1.2 完了確認ゲート (Acceptance Criteria)
全ステップ完了後、以下の4コマンドを順次実行し、**すべてエラーゼロ（Exit Code 0）** であることを必須条件とする：
```bash
mypy src tests
ruff check src tests
pytest tests/ -v
python -m slide_engine.devtools
```

---

## 2. 段階的実装ロードマップ（全16ステップ）

```text
【Phase 1: コア基盤・制御層】
Step 1: render_core_00.py 削除
Step 2: core_base.py 改修 (SlideMaster定数拡張・動的組版全廃・固定フォント化)
Step 3: models.py 改修 (文字数緩和・退避属性削除・構造検証純化)
Step 4: controller.py 改修 (退避置換削除・例外上位送出・テレメトリスリム化)
Step 5: __main__.py, __init__.py, ci.yml 改修 (--fail-on-fallback 削除)

【Phase 2: テンプレート層個別改修】
Step 6: render_core_01.py (表紙)
Step 7: render_core_02.py (アジェンダ)
Step 8: render_core_10.py (データテーブル)
Step 9: render_core_20.py (プロセスフロー)
Step 10: render_core_30.py (ネイティブチャート)
Step 11: render_core_40.py (2x2マトリクス)
Step 12: render_core_50.py (ビジュアル枠) & render_core_60.py (KPIカード)
Step 13: render_core_70.py (左右対比) & render_core_80.py (ウォーターフォール)
★ [中間チェック] mypy src/slide_engine & ruff check src/slide_engine

【Phase 3: 開発ツール・テスト層・最終検証】
Step 14: src/slide_engine/devtools.py 新規実装
Step 15: tests/test_engine.py 全面刷新
Step 16: 完了確認ゲート実行 (mypy, ruff, pytest, devtools)
```

---

## 3. 各ステップの詳細作業仕様

### Phase 1: コア基盤・データ契約・制御層の刷新

#### Step 1: `src/slide_engine/render_core_00.py` の物理削除
- **対象:** `src/slide_engine/render_core_00.py`
- **作業:** ファイルを物理削除。動的ディスカバリ時の競合やインポートエラーを事前に排除。

#### Step 2: `src/slide_engine/core_base.py` の改修
- **対象:** `src/slide_engine/core_base.py`
- **作業:**
  1. `SlideMaster` に共通スペーシング定数（`GRID_GAP`, `CARD_PADDING_X`, `CARD_PADDING_Y`, `SPLIT_GAP`, `CONTENT_BOX_LEFT_HALF`, `TABLE_CELL_MARGIN_X_PT`, `TABLE_CELL_MARGIN_Y_PT`）および固定フォントサイズ定数（`FONT_PT_*`, `LINE_HEIGHT_MULTIPLIER`）を追加。
  2. `FontEngine` から動的計算メソッド群（`calculate_font_size`, `estimate_text_lines`, `_tokenize_paragraph`, `_wrap_tokens`, `_char_em`, 禁則文字群等）を全削除し、`FontEngine.pt(size: float)` のみ維持。
  3. `ParagraphSpec` を新シグネチャ（`text`, `font_pt`, `color_key`, `bold`, `alignment`, `font_family`, `space_after_pt`）に変更。
  4. `_allocate_stack_budgets`, `_resolve_stack_spaces`, `_compute_spec_min_lines` などの高さ予算配分関数を削除。
  5. `ShapeBuilder.add_styled_paragraph`, `add_styled_textbox`, `populate_paragraph_stack`, `add_styled_paragraph_stack` を固定フォントサイズ適用仕様に刷新。
  6. `render_standard_header` 内のハードコード数値を `SlideMaster` 定数に置換。

#### Step 3: `src/slide_engine/models.py` の改修
- **対象:** `src/slide_engine/models.py`
- **作業:**
  1. `MAX_SHORT_TEXT_LEN = 1000`, `MAX_SAFE_TEXT_LEN = 1000` に緩和。
  2. `BasePayload` から `validate_split_density` を削除。
  3. `TemplateSpec` から `is_fallback: bool` と `create_fallback_payload` メソッドを削除。
  4. `SlideDefinition.validate_split_constraints` 内の `validate_split_density` 呼び出しを削除し、純粋な構造的検証のみを維持。

#### Step 4: `src/slide_engine/controller.py` の改修
- **対象:** `src/slide_engine/controller.py`
- **作業:**
  1. `_handle_slide_fallback` 関数を削除。
  2. `_render_slide_with_failsoft` の例外握り潰しとフォールバック置換を削除（例外時はそのまま上位へ送出）。
  3. `generate_presentation` のテレメトリ集計から `fallback_slides` を削除。

#### Step 5: `src/slide_engine/__main__.py` 等の改修
- **対象:** `src/slide_engine/__main__.py`, `src/slide_engine/__init__.py`, `.github/workflows/ci.yml`
- **作業:**
  1. `__main__.py` から `--fail-on-fallback` CLIオプションと Exit Code 4 の分岐を削除。
  2. `__init__.py` の docstring を新仕様に同期。
  3. `.github/workflows/ci.yml` の Docker 実行ステップから `--fail-on-fallback` を削除し、`python -m slide_engine.devtools` および `git diff --exit-code artifacts/AI_SLIDE_RULES.md` を追加。

---

### Phase 2: テンプレート層の個別改修

#### Step 6: `src/slide_engine/render_core_01.py` (表紙)
- **作業:**
  - `SPEC` から `is_fallback=False` を削除。
  - タイトルに `FONT_PT_COVER_TITLE (28.0)`、サブタイトルに `FONT_PT_COVER_SUB (14.0)`、メタ情報に `FONT_PT_SUBTITLE (10.0)` を適用。
  - `_INVALID_SAMPLES_CORE01` から文字数超過サンプルを削除し、構造エラー（必須フィールド欠落等）に置換。

#### Step 7: `src/slide_engine/render_core_02.py` (アジェンダ)
- **作業:**
  - `validate_agenda_density` および文字数超過の `_INVALID_SAMPLES_CORE02` を削除。
  - バッジ・見出し・説明文を `SlideMaster.FONT_PT_*` および共通スペーシング定数に置換。

#### Step 8: `src/slide_engine/render_core_10.py` (データテーブル)
- **作業:**
  - `validate_table_integrity` からセル文字数チェックを削除（列数一致と `highlight_row_index` 範囲検証のみ維持）。
  - `validate_split_density` を削除。
  - ヘッダーセルに `FONT_PT_TABLE_HEADER (10.0)`、通常データセルに `FONT_PT_TABLE_CELL (9.5)`、高密度/分割時（`len(rows) > 8` または `len(headers) > 4` または `box.width < CONTENT_BOX.width`）に `FONT_PT_TABLE_COMPACT (8.5)` を適用。

#### Step 9: `src/slide_engine/render_core_20.py` (プロセスフロー)
- **作業:**
  - `validate_split_density` を削除。
  - `_render_compact_step_card` と `_render_standard_step_card` の分岐を統合し、`ShapeBuilder.add_styled_paragraph_stack`（バッジ `FONT_PT_CAPTION`、見出し `FONT_PT_CARD_TITLE`、本文 `FONT_PT_BODY`）の3段落スタックに統一。
  - 余白を `SlideMaster.GRID_GAP`, `CARD_PADDING_X`, `CARD_PADDING_Y` に置換。

#### Step 10: `src/slide_engine/render_core_30.py` (ネイティブチャート)
- **作業:**
  - `validate_split_density` を削除。
  - 系列長一致と円グラフ1系列制約（`validate_chart_integrity`）を維持。

#### Step 11: `src/slide_engine/render_core_40.py` (2x2マトリクス)
- **作業:**
  - 独自短文型 `AxisLabel`, `BadgeText` を廃止し `ShortText` に統一。
  - `validate_split_density` を削除。
  - 余白・ギャップを `SlideMaster.GRID_GAP`, `CARD_PADDING_X/Y` に置換。
  - 軸ラベル `FONT_PT_SUBTITLE`、カード見出し `FONT_PT_CARD_TITLE`、本文 `FONT_PT_BODY` を適用。

#### Step 12: `render_core_50.py` (ビジュアル枠) & `render_core_60.py` (KPIカード)
- **作業:**
  - `CORE-50`: ガイド枠ラベル `FONT_PT_CARD_TITLE`、キャプション `FONT_PT_CAPTION` を適用。
  - `CORE-60`: 独自短文型を `ShortText` に統一。独自Run追加を廃止し、3段落スタック（指標名 `FONT_PT_CAPTION`、数値 `FONT_PT_KPI_VALUE (32.0)` / 分割時 `FONT_PT_KPI_SPLIT (24.0)`、トレンド `FONT_PT_BODY`）に統一。

#### Step 13: `render_core_70.py` (左右対比) & `render_core_80.py` (ウォーターフォール)
- **作業:**
  - `CORE-70`: `validate_split_density` を削除。余白を `CARD_PADDING_X/Y`、フォントを `FONT_PT_CARD_TITLE`, `FONT_PT_SUBTITLE`, `FONT_PT_BODY` に統一。
  - `CORE-80`: 独自型 `StepLabel`, `StepUnit` を `ShortText` に統一。`validate_split_density` を削除。フォントを `FONT_PT_CAPTION` に統一。
- **★ 中間チェック:**
  `mypy src/slide_engine` および `ruff check src/slide_engine` を実行し、本体コードの静的解析エラーがゼロであることを確認。

---

### Phase 3: 開発ツール・テスト層の実装と最終検証

#### Step 14: `src/slide_engine/devtools.py` の新規実装
- **作業:**
  1. `TEMPLATE_REGISTRY` の全テンプレートから各文字列フィールドを抽出し、`__FIELD:<path>__` マーカーを埋め込んだダミーペイロードを動的生成。
  2. 単体配置（`CONTENT_BOX`）と分割配置（`CONTENT_BOX_LEFT_HALF`）の2パターンで `render_core_xx` を実行。
  3. `ShapeBuilder.add_styled_paragraph_stack` およびテーブル・チャート描画をフックして実寸・フォントサイズを傍受し、安全率を適用した推奨文字数を逆算。
  4. `artifacts/AI_SLIDE_RULES.md`（Markdownルール表）と `artifacts/visual_check_deck.pptx`（推奨文字数ぴったりの日本語ダミーテキストを流し込んだ目視確認用スライド）を出力。

#### Step 15: `tests/test_engine.py` の全面刷新
- **作業:**
  旧組版オラクルを全削除し、以下の3テストクラスを実装：
  1. `TestDynamicDispatch`: テンプレート一覧の完全一致、`CORE-00` 不在、3引数シグネチャの検証。
  2. `TestSchemaAndStructuralDefenses`: 各種構造エラーの遮断検証、および **300文字長文の素通し検証**。
  3. `TestGeometryAndRendering`: `examples/sample_deck.json` の完走検証、および絶対サイズ `font.size` と `line_spacing` の刻印検証。

#### Step 16: 完了確認ゲートの実行と最終検証
- **作業:**
  以下の4コマンドを順次実行し、全コマンドの Exit Code 0 を確認：
  ```bash
  mypy src tests
  ruff check src tests
  pytest tests/ -v
  python -m slide_engine.devtools
  ```
  出力された `artifacts/AI_SLIDE_RULES.md` と `artifacts/visual_check_deck.pptx` の存在と整合性を最終検証。

