# Slide Engine 新アーキテクチャ詳細設計仕様書 (DESIGN_SPECIFICATION.md)

本ドキュメントは、スライド自動生成エンジン「Slide Engine」の抜本的リファクタリングにおけるシステム全体の詳細設計仕様書である。
最上位規約である `Rule.md`、開発リファレンス `TEMPLATE_DEV_GUIDE.md`、運用マニュアル `README.md` に完全準拠する。

---

## 1. アーキテクチャ概要と設計方針

### 1.1 背景と課題（Why）
現行エンジンは、Python実行時（Runtime）に文字幅シミュレーションや禁則処理を行い、枠内に収めるためのフォント自動縮小ループ（旧 `FontEngine.calculate_font_size`）や、超過時の例外停止・退避スライド（旧 `CORE-00`）への置換を行っていた。
これにより、以下の構造的欠陥が生じていた：
1. **カード間のデザイン不統一:** 同一スライド内であっても、文字数に応じてフォントサイズがカードごとにバラバラになる。
2. **生成AIの数文字超過による業務停止:** 上流AIがわずかに文字数を超過しただけで、スライドが黄色いエラー画面（`CORE-00`）に潰れる。
3. **テストの過剰設計:** `tests/test_engine.py` に独自の組版オラクルが重複実装され、保守性が著しく低下。

### 1.2 目指すべきゴール（What）
**「設計時・オフラインの文字数逆算（Build-time）」と「実行時の高速・単純レンダリング（Run-time）」を完全分離した4層アーキテクチャ**へ移行する。
- **デザインの完全統一:** 全スライド・全カードで、`SlideMaster` に定義された固定余白と固定フォントサイズ（見出し12pt、本文10pt等）を一貫適用。
- **文字数の上流統制と素通し出力:** 文字数制限は「エラー条件」ではなく「上流AIへのプロンプトルール」とし、本番レンダラーは1,000文字以内の超過であれば停止せず素通し出力する。
- **二重管理の排除（SSOT）:** テンプレート（`render_core_XX.py`）を単一情報源とし、開発ツール（`src/slide_engine/devtools.py`）がマーカー注入と描画フックによって実寸から推奨文字数を自動逆算し、ルール定義書（`artifacts/AI_SLIDE_RULES.md`）を出力する。

### 1.3 採用アーキテクチャ（案B：マーカー注入＆描画フック方式）
各テンプレートは `render_core_xx` の1関数構造を維持し、カード内の見出しと本文は1つのテキストボックス内の段落スタック（`ParagraphSpec`）として描画する。
別ボックス分割（案A）を排することで、PowerPoint上でのテキスト衝突事故を防止し、編集性を最大化する。

---

## 2. コア基盤改修仕様 (`src/slide_engine/core_base.py`)

### 2.1 `SlideMaster` 定数の一元化（SSOT）
既存の `SLIDE_WIDTH`, `SLIDE_HEIGHT`, `CONTENT_BOX`, `COLORS` に加え、共通スペーシング定数、固定フォントサイズ定数、テーブルマージン定数を追加する。

```python
class SlideMaster:
    # 既存寸法
    SLIDE_WIDTH = Inches(13.333)
    SLIDE_HEIGHT = Inches(7.500)
    MARGIN_LEFT = Inches(0.800)
    MARGIN_RIGHT = Inches(0.800)
    MARGIN_TOP = Inches(0.600)
    MARGIN_BOTTOM = Inches(0.600)
    CONTENT_BOX = BoundingBox(
        left=Inches(0.800),
        top=Inches(1.800),
        width=Inches(11.733),
        height=Inches(5.100),
    )
    CONTENT_BOX_LEFT_HALF = BoundingBox(
        left=Inches(0.800),
        top=Inches(1.800),
        width=Inches(5.666),
        height=Inches(5.100),
    )

    LEAD_TEXT_HEIGHT = Inches(0.600)
    LEAD_TEXT_GAP = Inches(0.250)

    # --- 共通スペーシング定数 (SSOT) ---
    GRID_GAP = Inches(0.200)          # カード・要素間の標準ギャップ
    CARD_PADDING_X = Inches(0.200)    # カード内の左右余白
    CARD_PADDING_Y = Inches(0.160)    # カード内の上下余白
    SPLIT_GAP = Inches(0.400)         # 左右分割時のペイン間ギャップ

    # --- テーブルセルマージン定数 (SSOT) ---
    TABLE_CELL_MARGIN_X_PT = 3.0      # 左右セルマージン (片側)
    TABLE_CELL_MARGIN_Y_PT = 1.5      # 上下セルマージン (片側)

    # --- 共通タイポグラフィ定数 (固定ポイントサイズ) ---
    FONT_PT_COVER_TITLE = 28.0        # 表紙タイトル
    FONT_PT_COVER_SUB = 14.0          # 表紙サブタイトル
    FONT_PT_SLIDE_TITLE = 20.0        # スライドヘッダータイトル
    FONT_PT_SUBTITLE = 10.0           # スライドサブタイトル・軸ラベル・メタ情報
    FONT_PT_LEAD = 10.5               # リード文
    FONT_PT_CARD_TITLE = 12.0         # カード・象限・ステップ見出し
    FONT_PT_BODY = 10.0               # 本文・説明文・箇条書き
    FONT_PT_TABLE_HEADER = 10.0       # テーブルヘッダー
    FONT_PT_TABLE_CELL = 9.5          # テーブルセル (標準時)
    FONT_PT_TABLE_COMPACT = 8.5       # テーブルセル (高密度 または 左右分割時)
    FONT_PT_CAPTION = 9.0             # 注釈・バッジ・キャプション・チャート軸
    FONT_PT_KPI_VALUE = 32.0          # KPI (単体時)
    FONT_PT_KPI_SPLIT = 24.0          # KPI (左右分割時)

    LINE_HEIGHT_MULTIPLIER = 1.3      # 標準行高倍率 (OpenXML <a:spcPts> 刻印用)

    # フォントファミリー
    FONT_FAMILY_PRIMARY = "Meiryo UI"
    FONT_FAMILY_SECONDARY = "Arial"
```

### 2.2 `FontEngine` のスリム化
- `calculate_font_size`, `estimate_text_lines`, `_tokenize_paragraph`, `_wrap_tokens`, 禁則文字セット（`KINSOKU_*`）、および文字幅係数辞書を全削除。
- `TID251`（`pptx.util.Pt` 直インポート禁止）に対応するため、以下の1メソッドのみを維持。
```python
class FontEngine:
    @staticmethod
    def pt(size: float) -> Length:
        return Length(Pt(size))
```

### 2.3 `ParagraphSpec` の新シグネチャ
動的縮小引数（`weight`, `max_pt`, `min_pt`）を廃止し、固定の `font_pt` を適用。
```python
@dataclass(frozen=True)
class ParagraphSpec:
    text: str | None
    font_pt: float = SlideMaster.FONT_PT_BODY
    color_key: str = "text_dark"
    bold: bool = False
    alignment: PP_ALIGN | None = None
    font_family: str = SlideMaster.FONT_FAMILY_PRIMARY
    space_after_pt: float | None = None
```

### 2.4 `ShapeBuilder` の新シグネチャと描画パイプラインの統一
- `_allocate_stack_budgets`, `_resolve_stack_spaces`, `_compute_spec_min_lines` 等の動的配分関数を全削除。
- `add_styled_paragraph`: 引数から `max_pt`, `min_pt`, `max_lines` を削除。渡された `font_pt` の絶対値で `p.font.size` と `p.line_spacing = FontEngine.pt(font_pt * line_height_multiplier)` を刻印。
- `add_styled_textbox`: 単一テキスト描画用。内部で単一要素の `[ParagraphSpec(text=text, font_pt=font_pt, ...)]` を構築し、`add_styled_paragraph_stack` に委譲。
- `populate_paragraph_stack`: `valid_specs = [s for s in specs if s.text and s.text.strip()]` を順次 `add_styled_paragraph` で追加。
- `add_styled_paragraph_stack`: テキストボックスを作成し `populate_paragraph_stack` を呼び出す。全テキストボックス描画の統一エントリーポイント。
- `render_standard_header`: ハードコードされた数値（`10.0`, `20.0`, `12.0`, `Inches(0.200)` 等）を `SlideMaster` 定数に置換。

---

## 3. データ契約・制御層改修仕様

### 3.1 `src/slide_engine/models.py`
- 文字列上限の緩和:
  ```python
  MAX_SHORT_TEXT_LEN = 1000
  MAX_SAFE_TEXT_LEN = 1000
  ```
- `BasePayload`: `validate_split_density` メソッドを削除。
- `TemplateSpec`: `is_fallback: bool` および `create_fallback_payload` メソッドを削除。
- `SlideDefinition`:
  - `validate_split_constraints` 内の `self.payload.validate_split_density(...)` 呼び出しを削除。
  - 構造的整合性（`supports_split` の検証、`right_template_id` と `right_payload` のペア検証）のみを維持。

### 3.2 `src/slide_engine/controller.py`
- `_handle_slide_fallback` 関数を削除。
- `_render_slide_with_failsoft`: 例外握り潰しと退避置換を廃止。描画中にエラーが発生した場合は即座に上位へ例外を送出。
- `generate_presentation`: テレメトリサマリーから `"fallback_slides"` を削除。
  ```python
  summary = {
      "event": "deck_generation_summary",
      "total_slides": len(deck.slides),
      "rendered_slides": rendered_count,
      "duration_ms": round(elapsed_ms, 2),
  }
  ```

### 3.3 `src/slide_engine/__main__.py` & CI
- `__main__.py`:
  - `--fail-on-fallback` CLIオプションの定義を削除。
  - 終了コード4の処理を削除。
  - 終了コード体系:
    - `0`: 正常終了
    - `1`: スキーマ・構造バリデーションエラー
    - `2`: エンジン実行時エラー
    - `3`: 出力I/Oエラー
- `.github/workflows/ci.yml`:
  - Docker実行ステップから `--fail-on-fallback` を削除。
  - `python -m slide_engine.devtools` および `git diff --exit-code artifacts/AI_SLIDE_RULES.md` によるルール同期検査を追加。

### 3.4 `src/slide_engine/render_core_00.py`
- 退避スライドモジュールを物理削除。

---

## 4. 各テンプレート層（`CORE-01`〜`80`）改修仕様

各ファイル内の `render_core_xx` 1関数構造を維持し、文字数バリデーションを全廃して固定フォント化する。

### 4.1 フィールド・フォントマッピング一覧表

| テンプレート | 対象要素 | 適用定数 (`SlideMaster.`) | ポイント値 | 備考 |
| :--- | :--- | :--- | :---: | :--- |
| **`CORE-01`** | タイトル<br>サブタイトル<br>発表者・日付 | `FONT_PT_COVER_TITLE`<br>`FONT_PT_COVER_SUB`<br>`FONT_PT_SUBTITLE` | 28.0<br>14.0<br>10.0 | `is_fallback=False` 削除。<br>文字数超過異常サンプルを削除し構造エラーに置換。 |
| **`CORE-02`** | 番号バッジ<br>項目タイトル<br>項目説明 | `FONT_PT_CARD_TITLE`<br>`FONT_PT_CARD_TITLE`<br>`FONT_PT_BODY` | 12.0<br>12.0<br>10.0 | `validate_agenda_density` 削除。<br>余白を `SlideMaster.CARD_PADDING_X/Y` に置換。 |
| **`CORE-10`** | ヘッダーセル<br>通常データセル<br>高密度/分割セル | `FONT_PT_TABLE_HEADER`<br>`FONT_PT_TABLE_CELL`<br>`FONT_PT_TABLE_COMPACT` | 10.0<br>9.5<br>8.5 | セル文字数例外・`validate_split_density` 削除。<br>列数一致・ハイライト行インデックス検証は維持。 |
| **`CORE-20`** | ステップ番号<br>ステップ見出し<br>ステップ本文 | `FONT_PT_CAPTION`<br>`FONT_PT_CARD_TITLE`<br>`FONT_PT_BODY` | 9.0<br>12.0<br>10.0 | `validate_split_density` 削除。<br>3段落スタック（`ShapeBuilder.add_styled_paragraph_stack`）に完全統一。 |
| **`CORE-30`** | 凡例<br>軸ラベル | `FONT_PT_CAPTION`<br>`FONT_PT_TABLE_COMPACT` | 9.0<br>8.5 | `validate_split_density` 削除。<br>系列長一致・円グラフ1系列制約は維持。 |
| **`CORE-40`** | 軸ラベル<br>象限見出し<br>象限本文 | `FONT_PT_SUBTITLE`<br>`FONT_PT_CARD_TITLE`<br>`FONT_PT_BODY` | 10.0<br>12.0<br>10.0 | 独自型 `AxisLabel`, `BadgeText` 廃止 ➔ `ShortText` に統一。<br>`validate_split_density` 削除。 |
| **`CORE-50`** | ガイド枠ラベル<br>下部キャプション | `FONT_PT_CARD_TITLE`<br>`FONT_PT_CAPTION` | 12.0<br>9.0 | 固定フォント化。 |
| **`CORE-60`** | 指標名ラベル<br>KPI数値 (単体)<br>KPI数値 (分割)<br>トレンド指標 | `FONT_PT_CAPTION`<br>`FONT_PT_KPI_VALUE`<br>`FONT_PT_KPI_SPLIT`<br>`FONT_PT_BODY` | 9.0<br>32.0<br>24.0<br>10.0 | 独自型廃止 ➔ `ShortText`。<br>独自Run追加を廃止し、3段落スタック（`add_styled_paragraph_stack`）に統一。 |
| **`CORE-70`** | 列ヘッダー<br>列サブヘッダー<br>箇条書きポイント | `FONT_PT_CARD_TITLE`<br>`FONT_PT_SUBTITLE`<br>`FONT_PT_BODY` | 12.0<br>10.0<br>10.0 | `validate_split_density` 削除。<br>共通スペーシング定数化。 |
| **`CORE-80`** | 数値ラベル<br>ステップ名 | `FONT_PT_CAPTION`<br>`FONT_PT_CAPTION` | 9.0<br>9.0 | 独自型廃止 ➔ `ShortText`。<br>`validate_split_density` 削除。 |

---

## 5. 開発ツール仕様 (`src/slide_engine/devtools.py`)

### 5.1 マーカー注入とダミー実行
- `TEMPLATE_REGISTRY` の全テンプレートについて、Pydanticモデル定義を走査。
- すべての文字列フィールドに `__FIELD:<field_path>__` 形式の一意マーカー文字列を自動注入したダミーデータを生成。
- 単体配置時（`box = SlideMaster.CONTENT_BOX`）および左右分割配置時（`box = SlideMaster.CONTENT_BOX_LEFT_HALF`）の2パターンで `render_core_xx` をメモリ上プレゼンテーションに対して実行。

### 5.2 描画関数フックと逆算式
`render_core_xx` 実行中、`ShapeBuilder.add_styled_paragraph_stack` およびテーブル・チャート描画を `unittest.mock.patch` でフックし、実寸とフォントサイズから上限文字数を算出。

**【テキストボックス（段落スタック）の逆算式】**
1. `bold=True` の段落（見出し等）はすべて1行固定とみなす。
   `header_height_pt = sum(spec.font_pt * 1.3 + (spec.space_after_pt or 0) for spec in specs if spec.bold)`
2. `bold=False` の本文段落数 $N$ で残りの高さを分け合う。
   $N > 0$ の場合: `rem_h_pt = max(0.0, box.height.pt - header_height_pt)`, `body_h_pt = rem_h_pt / N`
3. 各 `spec` について：
   - `chars_per_line = floor(box.width.pt / spec.font_pt)`
   - `bold=True` なら: `上限文字数 = chars_per_line`、安全率 **90%**
   - `bold=False` なら: `最大行数 = max(1, floor(body_h_pt / (spec.font_pt * 1.3)))`、`上限文字数 = chars_per_line * 最大行数`、安全率 **80%**
4. 結合マーカー（例: `[badge] title` や `x_axis | y_axis`）は、装飾文字長を控除して各フィールドに按分。

**【テーブル（`CORE-10`）の逆算式】**
1. `col_w = box.width.pt / num_cols - (SlideMaster.TABLE_CELL_MARGIN_X_PT * 2)`
2. `row_h = box.height.pt / (num_rows + 1) - (SlideMaster.TABLE_CELL_MARGIN_Y_PT * 2)`
3. `chars_per_line = floor(col_w / font_pt)`、`max_lines = max(1, floor(row_h / (font_pt * 1.3)))`、安全率 **80%**。

### 5.3 出力成果物
1. **`artifacts/AI_SLIDE_RULES.md`:** 決定論的（タイムスタンプ非依存）な Markdown テーブル。テンプレート別・単体/分割別のフィールド推奨文字数と執筆ガイドライン。
2. **`artifacts/visual_check_deck.pptx`:** 逆算した推奨文字数ちょうどの日本語ダミーテキストを流し込んだ全パターンの目視確認用スライド。

---

## 6. テストスイート仕様 (`tests/test_engine.py`)

物理オーバーフロー推測ヘルパーを全廃し、以下の3クラスに刷新する：

1. **`TestDynamicDispatch`:**
   - `render_core_*.py` と `TEMPLATE_REGISTRY` が1対1で完全一致すること。
   - `CORE-00` が存在しないこと。
   - 各レンダラーのシグネチャが `(slide, payload, box)` の3引数であること。
2. **`TestSchemaAndStructuralDefenses`:**
   - 構造エラー（列数不一致、要素数超過/不足、円グラフ複数系列など）が正しく `ValidationError` になること。
   - 文字列フィールドに **300文字の長文（`"あ" * 300`）** を投入しても例外にならず素通りすること。
3. **`TestGeometryAndRendering`:**
   - `examples/sample_deck.json` の処理がエラーゼロで完走すること。
   - 全テキスト段落に絶対サイズの `font.size` と `line_spacing` が刻印されていること。

