# Slide Engine - テンプレート拡張・改修リファレンス (TEMPLATE_DEV_GUIDE.md)

本ドキュメントは、`slide_engine` における個別テンプレート（`src/slide_engine/render_core_*.py`）の新規開発およびレイアウト改修を行うエンジニア・AIコーディングエージェント向けの**絶対遵守仕様書**である。すべての実装は最上位規約である `Rule.md` に100%準拠しなければならない。

---

## 1. テンプレート実装の絶対原則（完全プラグイン化：変更対象は1ファイルのみ）

本エンジンは完全自己完結型プラグインアーキテクチャ（`SPEC: TemplateSpec` と描画関数の動的ディスカバリ）を採用している。各テンプレートファイル（`src/slide_engine/render_core_XX.py`）の責務は**「データ構造（Pydantic）の定義」と「与えられた `BoundingBox` に対する相対座標分割・固定フォント描画」のみ**である。

- **1ファイル自己完結（Zero-Touch Modification）:**
  新規テンプレート（例：`CORE-90`）の追加や既存テンプレートの削除は、`src/slide_engine/render_core_XX.py` 1ファイルの作成・削除（および `python -m slide_engine.devtools` の実行）のみで完了する。`models.py`, `controller.py`, `core_base.py`, `tests/test_engine.py` などの既存コードを編集する必要は一切ない。
- **デザイントークンのハードコード禁止:**
  余白（パディング・ギャップ）、色、フォントサイズ（pt）の数値をファイル内で独自にハードコードしてはならない。必ず `SlideMaster`（`core_base.py`）の共通定数を参照すること。
- **文字数計算・縮小ロジック・文字数例外の記述禁止:**
  文字数のカウント、文字数や密度超過によるバリデーションエラー（旧 `validate_split_density` 等）、および実行時のフォントサイズ動的計算は一切記述してはならない。
- **高水準描画API（`ParagraphSpec` スタック・`ShapeBuilder`）への統一:**
  カード内の見出しと本文は別々のテキストボックスに分割せず、必ず `ParagraphSpec` と `ShapeBuilder.add_styled_paragraph_stack`（単一段落の場合は `ShapeBuilder.add_styled_textbox`、テーブルの場合は `ShapeBuilder.add_styled_table`）を用いて描画すること。これにより、開発ツール（`src/slide_engine/devtools.py`）が `observe_layout()` を通じて描画時の実寸と固定フォントサイズを自動傍受し、`artifacts/AI_SLIDE_RULES.md` の推奨文字数を自動逆算できる。

---

## 2. 静的解析・テスト通過のための8大制約 (Governance as Code)

コードは `mypy src tests`、`ruff check src tests`、`pytest tests/ -v`、`python -m slide_engine.devtools` によって機械的に検査される。以下の制約に1つでも違反するとゲートが失敗する。

1. **禁止APIの直接インポート禁止（Ruff `TID251`）:**
   - ❌ `from pptx.dml.color import RGBColor` は**インポート禁止**。色は必ず `SlideMaster.COLORS["primary"]` 等の辞書から取得せよ。
   - ❌ `from pptx.util import Pt` は**インポート禁止**。線幅等のポイント指定には必ず `FontEngine.pt(...)` を使用し、段落フォントサイズには `SlideMaster.FONT_PT_*` 定数を使用せよ。
   - ⭕ `from pptx.util import Inches, Length` および `from pptx.enum.text import PP_ALIGN, MSO_ANCHOR` のインポートは許可されている。
2. **座標型と二重スケーリングの厳禁（最重要バグ防止）:**
   - ❌ `Inches(box.left + Inches(0.200))` は**重大バグ**。`box.left` はすでに EMU 単位の `Length` 型であるため、加算結果を `Inches()` に渡すと 914,400 倍に巨大化してスライド外へ飛び出す。
   - ⭕ EMU 同士の加算・減算・乗除算の結果は、必ず **`Length(int(...))`** でラップして `BoundingBox` に渡せ。
3. **関数名と3引数シグネチャの完全一致（Pytest 検査対象）:**
   - ファイル名は `src/slide_engine/render_core_{小文字ID}.py`（例：`render_core_40.py`）。
   - エントリーポイント関数名は `render_core_{小文字ID}`（例：`render_core_40`）。
   - 引数名・順序・型アノテーションは **`(slide: Slide, payload: CoreXXPayload, box: BoundingBox) -> None`** に完全一致させよ。引数名を `s` や `b` に変えると `TestDynamicDispatch` で即座にテストが落ちる。
4. **`BoundingBox` 相対座標計算と幾何封じ込めの厳守（1 EMU 許容誤差）:**
   - スライドのヘッダー、リード文（`lead_text`）、および左右分割（`split_horizontal`）は上位の `controller.py` が処理し、描画可能な残り領域が `box: BoundingBox` として渡される。
   - 図形やテキストを配置する際は、**必ず `box.left`, `box.top`, `box.width`, `box.height` を起点とした相対座標**で計算せよ。
   - **幾何封じ込め（1 EMU 許容誤差）の絶対遵守**: レンダラーが生成するすべての図形（Shape）は、渡された `box`（表紙など `renders_header=False` の場合はスライド外周）の四辺から **1 EMU もはみ出してはならない**（`shape.left >= box.left - 1`, `shape.right <= box.right + 1` 等）。テストスイートの不変条件検査 `test_plugin_geometry_containment_invariant` で厳格に検証される。
5. **McCabe 循環的複雑度 10以下（Ruff `C901`）とプライベート保護（`SLF001`）:**
   - 1つの関数の循環的複雑度は最大 **10**（`max-complexity = 10`）に制限されている。条件分岐やループが深くなる場合は、単一責任のヘルパー関数に分割せよ。
   - 外部モジュールのプライベートメンバ（`_` 始まり）にアクセスしてはならない。
6. **厳格な型アノテーション（Mypy `--strict`）:**
   - ファイル先頭に `from __future__ import annotations` を記述し、すべての関数（ヘルパー関数含む）に完全な型ヒントを付与せよ。
7. **文字数制限型の独自定義禁止とテスト責務の一元化:**
   - 文字列フィールドには必ず `models.py` の `ShortText` または `SafeText`（ともに `max_length=1000`）を使用せよ。テンプレート内で `StringConstraints(max_length=20)` のような独自の短い文字数制限型を定義すると、長文素通しテストや `devtools.py` のマーカー注入（`__FIELD:...__`）がクラッシュするため厳禁とする。
   - なお、1,000文字超過（DoS攻撃防御）の境界テストは共通テスト（`test_engine.py` の `_verify_dos_and_optional_stripping`）が一元的に網羅検証するため、各プラグイン側で `MAX_SHORT_TEXT_LEN` をインポートして `invalid_sample_payloads` に重複定義してはならない（プラグインは要素数範囲や必須キー欠落など、固有のスキーマ制約の異常系サンプルに専念せよ）。
8. **異常系サンプルの単一責任規約（Single Violation Rule）:**
   - 各プラグインの `SPEC.invalid_sample_payloads` に定義するサンプルは、**「正常サンプルからの最小差分で作成し、1 サンプルにつき 1 つの制約違反のみを含めること（`len(errors()) == 1`）」**を義務付ける。
   - 複合的なエラー（複数キーの同時欠落や、別制約との同時違反）を含むサンプルは禁止する。これにより「意図しないエラーで偶発的に通過する」偽陽性を排除し、テスト `test_plugin_schema_validation_defenses` で各境界防御が独立して機能していることを保証する。
9. **`SPEC.summary_ja` の日本語定義義務付け（AI_SLIDE_RULES.md 同期）:**
   - `SPEC: TemplateSpec` には必ず `summary_ja="日本語の用途・構造制約"`（例：`summary_ja="可変構造化表 (1〜8列 × 1〜15行)・特定行ハイライト"`）を定義せよ。
   - `devtools.py` が生成する `artifacts/AI_SLIDE_RULES.md` の第2章カタログ一覧表およびプロンプト指示として直接利用されるため、英語ボイラープレートのまま放置してはならない（テスト `test_all_templates_define_valid_summary_ja` で日本語文字列の存在が自動検証される）。

---

## 3. `core_base.py` 公開API・SSOT定数チートシート

### 3.1 `SlideMaster` 共通スペーシング＆固定フォント定数（SSOT）

各テンプレート内の余白やフォントサイズは、必ず以下の定数から選択して指定すること。

```python
class SlideMaster:
    # --- スライド・コンテンツ領域定数 (外周余白・ヘッダー高さから計算導出) ---
    SLIDE_WIDTH = Inches(13.333)
    SLIDE_HEIGHT = Inches(7.500)
    HEADER_BODY_GAP = Inches(0.200)
    CONTENT_BOX = BoundingBox(
        left=MARGIN_LEFT,
        top=Length(MARGIN_TOP + HEADER_HEIGHT + HEADER_BODY_GAP),
        width=Length(SLIDE_WIDTH - MARGIN_LEFT - MARGIN_RIGHT),
        height=Length(SLIDE_HEIGHT - MARGIN_BOTTOM - (MARGIN_TOP + HEADER_HEIGHT + HEADER_BODY_GAP)),
    )
    CONTENT_BOX_LEFT_HALF = split_horizontal(CONTENT_BOX)[0]

    # --- 共通スペーシング定数 ---
    GRID_GAP = Inches(0.200)          # カード・要素間の標準ギャップ
    CARD_PADDING_X = Inches(0.200)    # カード内の左右余白
    CARD_PADDING_Y = Inches(0.160)    # カード内の上下余白
    SPLIT_GAP = Inches(0.400)         # 左右分割時のペイン間ギャップ

    # --- 共通タイポグラフィ定数 (固定ポイントサイズ) ---
    FONT_PT_COVER_TITLE = 28.0        # 表紙メインタイトル
    FONT_PT_COVER_SUB = 14.0          # 表紙サブタイトル
    FONT_PT_SLIDE_TITLE = 20.0        # スライドヘッダータイトル
    FONT_PT_SUBTITLE = 10.0           # サブタイトル・軸ラベル・サブヘッダー・メタ情報
    FONT_PT_LEAD = 10.5               # リード文（エグゼクティブサマリー）
    FONT_PT_CARD_TITLE = 12.0         # カード・象限・ステップ・比較列の見出し
    FONT_PT_BODY = 10.0               # 標準本文・説明文・箇条書き・トレンドラベル
    FONT_PT_TABLE_HEADER = 10.0       # テーブルヘッダー行
    FONT_PT_TABLE_CELL = 9.5          # テーブルデータセル (標準時)
    FONT_PT_TABLE_COMPACT = 8.5       # テーブルデータセル (高密度 または 左右分割時)
    FONT_PT_CAPTION = 9.0             # 注釈・バッジ・キャプション・チャート軸/凡例
    FONT_PT_KPI_VALUE = 32.0          # KPI ビッグナンバー (単体時)
    FONT_PT_KPI_SPLIT = 24.0          # KPI ビッグナンバー (左右分割時)

    LINE_HEIGHT_MULTIPLIER = 1.3      # 標準行高倍率 (OpenXML <a:spcPts> 刻印用)

    # --- フォントファミリー定数 ---
    FONT_FAMILY_PRIMARY = "Meiryo UI" # 日本語標準
    FONT_FAMILY_SECONDARY = "Arial"   # 英数字・KPI・数値ラベル用
```

- **カラーパレット辞書 (`SlideMaster.COLORS[key]`):**
  - `"primary"`: ディープネイビー（メイン見出し、強調カード背景、テーブルヘッダー）
  - `"secondary"`: スチールブルー（サブ見出し、バッジ番号、ポジティブトレンド）
  - `"accent"`: バーントオレンジ（ハイライト枠線、アクティブバッジ、ネガティブトレンド）
  - `"text_dark"`: オフブラック（標準の本文テキスト）
  - `"text_light"`: オフホワイト（濃色背景上の白抜き文字）
  - `"text_muted"`: グレー（注釈、キャプション、非強調ラベル）
  - `"bg_light"`: ライトクールグレー（標準カードの塗りつぶし背景）
  - `"bg_white"`: ピュアホワイト（白背景カード、テーブル偶数行）
  - `"border"`: ボーダーグレー（標準カードの枠線、コネクタ線）
  - `"fallback_bg"`: ソフトアンバー（テーブルハイライト行背景等）
  - `"fallback_text"`: ダークアンバー

### 3.2 `BoundingBox`（幾何領域計算・自動レイアウト）

```python
# 1. 余白インセット（SlideMaster の共通パディング定数を使用）
inner_box = card_box.inset(
    SlideMaster.CARD_PADDING_X,
    SlideMaster.CARD_PADDING_Y,
    max_ratio_x=0.08,
    max_ratio_y=0.08,
)

# 2. 均等グリッド分割（例: 2×2 マトリクス）
cells = quad_area.sub_grid(rows=2, cols=2, gap_x=SlideMaster.GRID_GAP, gap_y=SlideMaster.GRID_GAP)

# 3. アダプティブグリッド（幅が min_col_width を下回ると自動で列落ちし複数行化）
grid_cells = box.adaptive_grid(
    num_items=len(payload.steps),
    min_col_width=MIN_STEP_COL_WIDTH,
    gap_x=SlideMaster.GRID_GAP,
    gap_y=SlideMaster.GRID_GAP,
    balance_rows=False,
)
```

### 3.3 `ParagraphSpec` と `ShapeBuilder`（固定フォント描画API）

動的縮小は廃止され、指定した `font_pt` がそのまま刻印される。

```python
@dataclass(frozen=True)
class ParagraphSpec:
    text: str | None
    font_pt: float = SlideMaster.FONT_PT_BODY
    color_key: ColorKey = "text_dark"
    bold: bool = False
    alignment: PP_ALIGN | None = None
    font_family: str = SlideMaster.FONT_FAMILY_PRIMARY
    space_after_pt: float | None = None
    max_lines: int | None = None
    is_heading: bool | None = None

    @property
    def effective_is_heading(self) -> bool:
        """Resolve whether this paragraph acts as a heading (90% safety margin)."""
        return self.bold if self.is_heading is None else self.is_heading

    @property
    def effective_max_lines(self) -> int | None:
        """Resolve explicit line limit (1 for headings by default unless overridden)."""
        if self.max_lines is not None:
            return self.max_lines
        return 1 if self.effective_is_heading else None
```

- **組版メタデータの明示:**
  - 通常の見出し（`bold=True`）は自動的に `effective_is_heading=True`, `effective_max_lines=1` となるため指定不要。
  - 「非太字だが1行制限（安全率80%）」のラベル（例：`CORE-60` の `trend`）は、`ParagraphSpec(..., max_lines=1, is_heading=False)` と指定する。
  - 「太字だが複数行折り返し可能なデータセル（安全率80%）」は、`ParagraphSpec(..., bold=True, max_lines=None, is_heading=False)` と指定する。

```python
# 1. カード背景図形の追加
ShapeBuilder.add_card(
    slide,
    card_box,
    bg_color=SlideMaster.COLORS["bg_light"],
    border_color=SlideMaster.COLORS["border"],
    border_width_pt=1.0,
)

# 2. 複数段落スタックの描画 (見出し + 本文)
ShapeBuilder.add_styled_paragraph_stack(
    slide,
    inner_box,
    [
        ParagraphSpec(
            text=header_text,
            font_pt=SlideMaster.FONT_PT_CARD_TITLE,
            color_key="primary",
            bold=True,
            space_after_pt=4.0,
        ),
        ParagraphSpec(
            text=quadrant.description,
            font_pt=SlideMaster.FONT_PT_BODY,
            color_key="text_dark",
        ),
    ],
)

# 3. 単一テキストボックスの描画 (内部で add_styled_paragraph_stack に委譲される)
ShapeBuilder.add_styled_textbox(
    slide,
    axis_box,
    f"◀ {payload.x_axis_label}  |  {payload.y_axis_label} ▶",
    font_pt=SlideMaster.FONT_PT_SUBTITLE,
    color_key="secondary",
    bold=True,
    alignment=PP_ALIGN.CENTER,
)

# 4. スタイル付きテーブルの描画 (CORE-10 等)
# 内部で plan_table を呼び出し、均等配分・マージン・セルフォント・セル座標計画を行い、描画と同時に実効セルを observer へ通知
ShapeBuilder.add_styled_table(
    slide,
    table_box,
    headers=payload.headers,
    rows=payload.rows,
    highlight_row_index=payload.highlight_row_index,
)

# 5. ネイティブチャートの描画 (CORE-30 等)
# build_chart_data で安全にデータを構築し、add_styled_chart で描画（軸・凡例スペックも自動通知）
series_items = [(s.name, s.values) for s in payload.series]
chart_data = ShapeBuilder.build_chart_data(payload.categories, series_items)
ShapeBuilder.add_styled_chart(
    slide=slide,
    chart_type=XL_CHART_TYPE.COLUMN_CLUSTERED,
    box=chart_box,
    chart_data=chart_data,
    font_family=SlideMaster.FONT_FAMILY_PRIMARY,
    series_colors=[SlideMaster.COLORS["primary"], SlideMaster.COLORS["secondary"]],
)
```

### 3.4 Pydantic モデルの自己記述メタデータ規約（SSOT）

開発ツール（`devtools.py`）が外部辞書や文字列当て推量に依存せず、テンプレート自身から完全自動で `AI_SLIDE_RULES.md` を生成できるよう、Pydantic モデルに以下の標準メタデータを記述する。

1. **`description: str`（AI向け執筆ガイド）:**
   - フィールドの役割や執筆ガイドを自然な日本語で記述する。
   - 動的プレースホルダー（`{num_cols}`, `{num_rows}`, `{num_cats}`, `{num_series}`）を記述すると、ペイロードの実際の行列数や系列数に展開される（例：`"テーブルデータセル ({num_cols}列 × {num_rows}行)"`）。
2. **`json_schema_extra` 拡張メタデータ:**
   - **`rule_group: str`**: 同一のサブモデルを持つ複数フィールドのマーカーパス統合用（例：`CORE-40` の `top_left`〜`bottom_right` に `rule_group="quadrants"` を付与すると、ルール定義書で `quadrants.title`, `quadrants.description` として美しく統合される）。
   - **`quota: tuple[int, int]`**: 物理枠幅にかかわらず意味論的な文字数上限を持つ短尺補助フィールドの `(最大文字数, 推奨文字数)` 固定値（例：`date_str` ➔ `(20, 14)`、`badge` / `number` / `unit` ➔ `(6, 4)`）。
   - **`ratio_quota: float`**: 同一段落内で隣接フィールドと幅を分け合う比率制限（例：`CORE-60` の `unit` に `ratio_quota=0.30, quota=(6, 4)` を付与）。
3. **`TemplateSpec` による高密度・分割モード宣言:**
   - `sample_payload`: 単体標準時の代表サンプルデータ。
   - `split_sample_payload`: 左右分割時または高密度時の代表サンプルデータ。
   - `invalid_sample_payloads`: スキーマバリデーション拒絶を検証するための異常系サンプルリスト。**正常サンプルからの最小差分で作成し、1 サンプルにつき 1 つの制約違反のみを含めること（`len(errors()) == 1`）**。
   - `secondary_mode_label`: 高密度モードの表示名（例：`CORE-02` では `"高密度 (8項目)"`）。
   - `has_secondary_layout`: 高密度・分割モードの有無を表すプロパティ（`supports_split or split_sample_payload is not None`）。

---

## 4. 条件分岐によるフォント切替の禁止と「2つの特例」

原則として、`render_core_xx` 内でデータ内容や文字数に応じてフォントサイズを切り替える `if` 文を記述してはならない。ただし、以下の **2テンプレートの幾何・密度条件分岐のみ** 特例として認められる。

### 4.1 特例1：`CORE-10`（データテーブル）のセルフォント切替

`ShapeBuilder.add_styled_table`（内部の `plan_table`）が以下の条件を自動判定し、フォントサイズを切り替える。テンプレート側で個別分岐を記述する必要はない。

```python
is_compact = (
    len(payload.rows) > SlideMaster.TABLE_COMPACT_ROW_THRESHOLD
    or len(payload.headers) > SlideMaster.TABLE_COMPACT_COL_THRESHOLD
    or box.width < SlideMaster.CONTENT_BOX.width
)
cell_font_pt = (
    SlideMaster.FONT_PT_TABLE_COMPACT
    if is_compact
    else SlideMaster.FONT_PT_TABLE_CELL
)
```

### 4.2 特例2：`CORE-60`（KPIサマリー）のビッグナンバーフォント切替

```python
is_split = box.width < SlideMaster.CONTENT_BOX.width
val_font_pt = (
    SlideMaster.FONT_PT_KPI_SPLIT
    if is_split
    else SlideMaster.FONT_PT_KPI_VALUE
)
```

---

## 5. `devtools.py` による逆算の仕組みと代表要素数仕様

`src/slide_engine/devtools.py` は、テンプレート固有のコードや文字列当て推量を一切持たず、各テンプレートが自己記述したメタデータと描画フックのみを用いて決定論的にルール定義書と目視確認用デッキを出力する汎用エンジンである。

### 5.1 逆算パイプラインの全体フロー

```mermaid
flowchart TD
    A["1. 代表サンプルのロード<br/>(SPEC.sample_payload / split_sample_payload)"] --> B["2. 汎用マーカー注入<br/>(__FIELD:path__ を再帰埋め込み)"]
    B --> C["3. observe_layout による実寸傍受<br/>(ShapeBuilder.notify_paragraph_stack)"]
    C --> D["4. メタデータ駆動の汎用逆算<br/>(ParagraphSpec & Pydantic Field クォータ)"]
    D --> E["5. AI_SLIDE_RULES.md 出力<br/>(説明文・プレースホルダー置換・推奨文字数)"]
    D --> F["6. visual_check_deck.pptx 出力<br/>(推奨文字数ダミーテキストによる15枚デッキ自動構築)"]
```

1. **完全SSOTによるマーカー注入:**
   `devtools.py` 内にダミー生成関数は存在しない。各テンプレートの `SPEC.sample_payload`（単体標準）および `SPEC.split_sample_payload`（左右分割または高密度標準）から直接読み込み、Pydantic モデルの `rule_group` メタデータを解決しながら `__FIELD:<path>__` を再帰注入する。
2. **`observe_layout()` による統一傍受:**
   `devtools.py` は `with observe_layout(_hook):` でレンダラーを実行する。通常のテキストスタックだけでなく、テーブル（`plan_table` 経由）の実効セル枠やチャート（`plan_chart_labels` 経由）の軸・凡例枠もすべて内部通知経路（`ShapeBuilder.notify_paragraph_stack`）を通じて一元的に傍受される。
3. **組版メタデータによる汎用逆算アルゴリズム:**
   - `spec.effective_max_lines` が設定されている段落の高さを差し引き、残余高さを本文などの可変行段落で均等配分する。
   - 見出し（`spec.effective_is_heading=True`）は **安全率90%**、本文・セル・非見出し（`spec.effective_is_heading=False`）は **安全率80%** で推奨文字数を算出する。
   - Pydantic モデルに `quota`（短尺固定上限）や `ratio_quota`（同一行幅配分）が定義されている場合は、幾何逆算値と比較してより安全な側を自動適用する。
4. **決定論的 Markdown 出力 (`artifacts/AI_SLIDE_RULES.md`):**
   テンプレート自身が定義した `description`（動的プレースホルダー自動展開）と算出された推奨文字数を組み合わせ、差分ゼロの再現可能な Markdown を生成する。
5. **汎用視覚検証デッキ生成 (`artifacts/visual_check_deck.pptx`):**
   逆算された `rec_chars` 文字数の自然な日本語テキスト（`generate_exact_japanese_text`）を自動生成して注入し、全テンプレートの単体スライド（10枚）＋非分割高密度スライド（1枚）＋分割ペアリングスライド（4枚）＝計15枚を完全汎用ループで構築する。

### 5.2 代表要素数仕様（各テンプレートの `sample_payload` / `split_sample_payload` のSSOT値）

各テンプレートの代表サンプルは、以下の要素数で厳密に一元定義されている。

| テンプレート種別 | 単体配置時 (`box = CONTENT_BOX`) | 左右分割・高密度配置時 (`box = CONTENT_BOX_LEFT_HALF`) |
| :--- | :--- | :--- |
| **固定要素系** (`CORE-01`, `40`, `50`) | 固定構造（単体フル幅） | 固定構造（分割ペイン幅 ※`01` は分割非対応） |
| **`CORE-02`（アジェンダ）** | 4項目（単体標準） | 8項目（単体高密度 ※分割非対応） |
| **`CORE-10`（データテーブル）** | 4列 × 6行（`9.5pt`） | 6列 × 10行（分割幅・`8.5pt`） |
| **`CORE-20`（プロセスフロー）** | 4ステップ | 6ステップ（分割幅・2段グリッド） |
| **`CORE-30`（ネイティブチャート）** | 4カテゴリ × 2系列 | 8カテゴリ × 3系列（分割幅） |
| **`CORE-60`（KPIサマリー）** | 3枚横並び（`32.0pt`） | 4枚・2×2グリッド（分割幅・`24.0pt`） |
| **`CORE-70`（左右対比）** | 各列 4ポイント（左右並び） | 各列 6ポイント（分割幅・上下積み） |
| **`CORE-80`（ウォーターフォール）** | 5ステップ | 8ステップ（分割幅） |

---

## 6. 完全な実装リファレンス例（`render_core_40.py`）

新規テンプレート（または既存テンプレートの改修）は、以下の構造に厳密に従って記述すること。
Pydantic フィールドには `description` および必要に応じて `json_schema_extra`（`rule_group`, `quota` 等）を付与する。

```python
"""Renderer for 2x2 Matrix slide (CORE-40).

Renders a four-quadrant positioning map with custom X/Y axis labels,
distinct card backgrounds, and category badges.
"""

from __future__ import annotations

from typing import TYPE_CHECKING, Any

from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Length
from pydantic import Field

from slide_engine.core_base import (
    BoundingBox,
    ParagraphSpec,
    ShapeBuilder,
    SlideMaster,
    clamp_length,
)
from slide_engine.models import BasePayload, SafeText, ShortText, TemplateSpec

if TYPE_CHECKING:
    from pptx.slide import Slide


class MatrixQuadrant(BasePayload):
    """Quadrant definition for 2x2 Matrix."""

    title: ShortText = Field(description="象限タイトル見出し")
    description: SafeText = Field(description="象限詳細説明文")
    badge: ShortText | None = Field(
        default=None,
        description="象限識別バッジ (P0等)",
        json_schema_extra=dict[str, Any](quota=(6, 4)),
    )


class Core40Payload(BasePayload):
    """Payload for 2x2 Matrix slide (CORE-40)."""

    x_axis_label: ShortText = Field(description="横軸（X軸）評価軸ラベル")
    y_axis_label: ShortText = Field(description="縦軸（Y軸）評価軸ラベル")
    top_left: MatrixQuadrant = Field(
        description="左上象限データ",
        json_schema_extra=dict[str, Any](rule_group="quadrants"),
    )
    top_right: MatrixQuadrant = Field(
        description="右上象限データ",
        json_schema_extra=dict[str, Any](rule_group="quadrants"),
    )
    bottom_left: MatrixQuadrant = Field(
        description="左下象限データ",
        json_schema_extra=dict[str, Any](rule_group="quadrants"),
    )
    bottom_right: MatrixQuadrant = Field(
        description="右下象限データ",
        json_schema_extra=dict[str, Any](rule_group="quadrants"),
    )


_SAMPLE_CORE40: dict[str, Any] = {
    "x_axis_label": "業務定着コスト・移行難易度",
    "y_axis_label": "全社財務インパクト・戦略貢献度",
    "top_left": {
        "title": "重点投資領域",
        "badge": "P1",
        "description": "中長期的な競争優位性を確立するための次世代AIプラットフォーム投資。",
    },
    "top_right": {
        "title": "最優先推進（コア）",
        "badge": "P0",
        "description": "直ちに全社展開し収益拡大を牽引するミッションクリティカル施策。",
    },
    "bottom_left": {
        "title": "段階的縮退・廃止",
        "badge": "P3",
        "description": "保守コストが高止まりしている老朽化オンプレミス資産の計画的廃棄。",
    },
    "bottom_right": {
        "title": "クイックウィン",
        "badge": "P2",
        "description": "既存業務プロセスの自動化により短期で投資回収が可能な改善施策。",
    },
}

_INVALID_SAMPLES_CORE40: list[dict[str, Any]] = [
    {k: v for k, v in _SAMPLE_CORE40.items() if k != "top_left"},  # Missing required 'top_left' field (len(errors()) == 1)
]

SPEC = TemplateSpec(
    payload_type=Core40Payload,
    supports_split=True,
    description="2x2 Matrix",
    sample_payload=_SAMPLE_CORE40,
    invalid_sample_payloads=_INVALID_SAMPLES_CORE40,
)

# Matrix Geometry Constants
AXIS_LABEL_SIZE = Inches(0.350)
AXIS_TOP_OFFSET = Inches(0.080)
QUAD_HEADER_SPACE_PT = 4.0


def _render_quadrant_card(
    slide: Slide,
    quadrant: MatrixQuadrant,
    box: BoundingBox,
) -> None:
    """Render a single quadrant card with title, badge, and description."""
    ShapeBuilder.add_card(
        slide,
        box,
        bg_color=SlideMaster.COLORS["bg_light"],
        border_color=SlideMaster.COLORS["border"],
        border_width_pt=1.0,
    )

    inner_box = box.inset(
        SlideMaster.CARD_PADDING_X,
        SlideMaster.CARD_PADDING_Y,
        max_ratio_x=0.08,
        max_ratio_y=0.08,
    )
    header_text = f"[{quadrant.badge}] {quadrant.title}" if quadrant.badge else quadrant.title
    ShapeBuilder.add_styled_paragraph_stack(
        slide,
        inner_box,
        [
            ParagraphSpec(
                text=header_text,
                font_pt=SlideMaster.FONT_PT_CARD_TITLE,
                color_key="primary",
                bold=True,
                space_after_pt=QUAD_HEADER_SPACE_PT,
            ),
            ParagraphSpec(
                text=quadrant.description,
                font_pt=SlideMaster.FONT_PT_BODY,
                color_key="text_dark",
            ),
        ],
    )


def render_core_40(slide: Slide, payload: Core40Payload, box: BoundingBox) -> None:
    """Render 2x2 matrix with axis headers.

    Args:
        slide: Target slide.
        payload: Core40Payload instance.
        box: Content BoundingBox.
    """
    axis_h = clamp_length(AXIS_LABEL_SIZE, max_val=box.height * 0.10)
    axis_box = BoundingBox(box.left, box.top, box.width, axis_h)
    ShapeBuilder.add_styled_textbox(
        slide,
        axis_box,
        f"◀ {payload.x_axis_label}  |  {payload.y_axis_label} ▶",
        font_pt=SlideMaster.FONT_PT_SUBTITLE,
        color_key="secondary",
        bold=True,
        alignment=PP_ALIGN.CENTER,
    )

    gap_x = clamp_length(SlideMaster.GRID_GAP, max_val=box.width * 0.04)
    gap_y = clamp_length(SlideMaster.GRID_GAP, max_val=box.height * 0.04)
    top_offset = clamp_length(AXIS_TOP_OFFSET, max_val=box.height * 0.02)

    quad_top = Length(box.top + axis_h + top_offset)
    quad_area_h = Length(box.height - axis_h - top_offset)
    quad_area = BoundingBox(box.left, quad_top, box.width, quad_area_h)
    grid = quad_area.sub_grid(2, 2, gap_x, gap_y)

    quadrants = [payload.top_left, payload.top_right, payload.bottom_left, payload.bottom_right]
    for quad_data, cell_box in zip(quadrants, grid, strict=True):
        _render_quadrant_card(slide, quad_data, cell_box)
```

---

## 7. 開発・改修時の必須ワークフロー（完了確認ゲート）

テンプレートの新規作成、または既存テンプレートの座標・`SlideMaster` 定数を変更した際は、以下の4コマンドを順番通りに実行し、**すべてエラーゼロ（Exit Code 0）**であることを確認すること。

```bash
# 1. Mypy 厳格型チェック (strict mode)
mypy src tests

# 2. Ruff リンター (TID251, C901, SLF001, PLR2004 等)
ruff check src tests

# 3. Pytest テストスイート実行
pytest tests/ -v

# 4. 開発ツールによる AI ルール定義書 & 目視確認用 PPTX の自動生成
python -m slide_engine.devtools
```

1. `artifacts/visual_check_deck.pptx` をPowerPointで開き、逆算された推奨文字数のダミーテキストが枠内に美しく収まっていることを目視確認する。
2. 更新された `artifacts/AI_SLIDE_RULES.md` を**必ずコード変更と同じコミット（PR）に含めること**。
