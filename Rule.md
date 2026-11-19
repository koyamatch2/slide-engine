# Slide Engine アーキテクチャ憲法 (System Governance & Principles)

本ドキュメントは、スライド自動生成エンジン（`slide_engine`）の設計思想、責務分界、モジュール依存関係、および品質統制原則を定義する最上位のアーキテクチャ規約である。すべての人間の開発者およびAIコーディングエージェントは、いかなる機能追加・修正においても本規約に絶対服従しなければならない。

> **関連ドキュメントとの役割分担（SSOT）:**
>
> - 環境構築・CLI/Docker実行・マスター配置・本番運用・デザイン変更手順 ➔ **`README.md`** を参照。
> - 新規テンプレート（`CORE-XX`）の追加・レイアウト改修手順・内部API仕様 ➔ **`TEMPLATE_DEV_GUIDE.md`** を参照。

---

## 1. コアアーキテクチャ原則（4層分離・SSOT・DAG・OCP）

本システムは「実行時の複雑な組版推論」を完全に排除し、設計時（Build-time）の事前計算と実行時（Run-time）の単純描画を厳格に分離した4層アーキテクチャで構成される。

### 1.1 第1層：単一情報源（SSOT: Single Source of Truth）

- **`SlideMaster` (`src/slide_engine/core_base.py`):**
  スライド寸法（16:9 / 13.333 × 7.5インチ）、外周マージン、カラーパレット（`COLORS`）、共通スペーシング定数（`GRID_GAP`, `CARD_PADDING_X`, `CARD_PADDING_Y`, `SPLIT_GAP`）、および階層別の固定フォントサイズ（`FONT_PT_*`）と行高倍率（`LINE_HEIGHT_MULTIPLIER = 1.3`）を一元管理する。標準描画領域定数（`CONTENT_BOX`）も外周マージンやヘッダー高さ・ギャップ定数（`HEADER_BODY_GAP`）から計算で導出され、左右分割領域は `BoundingBox.split_horizontal` によって統一的に算出される。
- **個別テンプレート群 (`src/slide_engine/render_core_*.py`):**
  各テンプレートのデータ構造（Pydanticモデル）、日本語説明・短尺クォータ定義（`Field` メタデータ）、代表サンプルデータ（`SPEC.sample_payload` / `SPEC.secondary_sample_payload`）、および与えられた描画領域（`BoundingBox`）に対する図形配置・固定フォント描画ロジック（`render_core_xx`）を1ファイル自己完結で管理する。なお番号体系は業務カテゴリ別の飛び番（01, 02, 10, 20...）を採用しており、将来の拡張時（CORE-100等）も含め、エンジン・開発ツール・テストにおけるテンプレートIDのソートはすべて `natural_sort_key` による自然順序（数値順）で統一する。

### 1.2 第2層：オフライン開発ツール（Build-time: `src/slide_engine/devtools.py`）

- テンプレートの新規作成・レイアウト修正・`SlideMaster` 定数変更時に実行される逆算ジェネレーター（`python -m slide_engine.devtools`）である。
- `get_template_registry()` の全テンプレートに対し、各テンプレートの `sample_payload` / `secondary_sample_payload` をもとにフィールドマーカー（`__FIELD:...__`）を再帰注入したダミーペイロードを動的生成し、単体配置（`body_box`）および左右分割・高密度配置（`body_box.split_horizontal()[0]` 等）の2パターンで実際の `render_core_xx` を実行する。
- 描画中に `observe_layout()` を通じて登録された observer により、`ShapeBuilder`（段落スタック・テーブル・チャート）の内部通知経路（`notify_paragraph_stack`）へ渡される実効 `BoundingBox` と `ParagraphSpec`（固定 `font_pt`、`max_lines`、`is_heading`）を傍受し、枠の実寸、固定フォントサイズ、および Pydantic フィールドメタデータから「物理限界文字数（100%）」および「生成AI向け推奨文字数（見出し安全率90%・本文/セル安全率80%）」を汎用逆算する。
- 逆算結果および各テンプレートの `SPEC` メタデータに基づき、生成AI用システムプロンプト／ルール定義書（`artifacts/AI_SLIDE_RULES.md`）、動作確認用サンプルデッキ（`examples/sample_deck.json`）、`README.md` のテンプレートカタログ一覧、および人間による目視確認用スライド（`artifacts/visual_check_deck.pptx`）を決定論的に一括同期する。特定テンプレートID（`CORE-XX`）やフィールド名に対するハードコード分岐は一切持たない。

### 1.3 第3層：上流工程：生成AI（LLM）

- 開発ツールが出力した `artifacts/AI_SLIDE_RULES.md` をシステムプロンプト（知識ベース）として読み込み、スライド構成の立案、テンプレート選択、および指定された推奨文字数以内に収まるテキストの要約・執筆を行い、構造化されたJSONを出力する。
- 「枠に収まるように文字数や要素数を調整する」責務はすべてこの上流工程（LLM）が負う。

### 1.4 第4層：オンライン本番レンダラー（Run-time: `src/slide_engine/`）

- 上流が出力したJSONを受け取り、OpenXML（`.pptx`）へ変換する「超高速・単純な土管（Dumb Renderer）」である。
- 実行時に文字列の幅計算、禁則処理や行数のシミュレーション、フォントサイズの動的縮小ループは一切行わない。SSOTで定義された相対座標に、固定フォントサイズと固定行高倍率で愚直に図形とテキストを刻印して出力する。
- 万一、生成AIが推奨文字数を超過してテキストを出力した場合でも、エラー停止や退避スライドへの置換は行わずそのまま描画し、最終的な微調整は出力後の人間のPowerPoint操作（Post-Process）に委ねる。

### 1.5 単方向依存グラフ（DAG原則）と開放閉鎖原則（OCP）

モジュール間の依存関係は以下の有向非巡回グラフ（DAG）を厳格に維持し、循環参照およびレイヤー違反を物理的に遮断する。

```text
[ core_base.py ] (基盤層: SlideMaster定数・BoundingBox・ParagraphSpec・ShapeBuilder・natural_sort_key) ── 依存ゼロ
       ▲
[   models.py  ] (基底契約層: StrictModel, BasePayload, SafeText, TemplateSpec, Deckモデル, 遅延レジストリ) ── core_base のみ参照
       ▲
       │ (型継承・SPEC宣言・プラグイン間の横参照は厳禁・インポート時循環ゼロ)
[ render_core_*.py ] (プラグイン層: 1テンプレート＝1ファイル自己完結。Payload・描画・サンプルを集約)
       ▲
       ├── [ controller.py ] (統合制御層: プレゼン初期化・レイアウト解決・標準ヘッダー描画・ディスパッチ)
       │          ▲
       │   [  __main__.py  ] (CLI層: STDIN/STDOUT・テレメトリ出力・OS終了コード制御)
       │
       └── [  devtools.py  ] (オフライン開発ツール: マーカー注入・描画フック逆算・AIルール/確認用PPTX出力)
```

- **完全自己完結プラグイン（Zero-Touch Modification）:**
  テンプレートの追加・変更・削除は、対象の `src/slide_engine/render_core_XX.py` 1ファイルの追加・変更・削除（および `python -m slide_engine.devtools` によるルール再生成）のみで完結させる。新規テンプレート追加に際し、`models.py`, `controller.py`, `core_base.py`, `tests/` の改修を不要とする。

---

## 2. バリデーションの二元原則（検証境界の厳格化）

Pydanticモデル（`src/slide_engine/models.py` および各 `render_core_*.py`）における入力検証は、「OpenXMLの物理的破壊や実行時クラッシュを防ぐ構造検証」と「視覚的な組版・文字数制約」を明確に分離して扱う。

### 2.1 厳格に遮断すべき「構造的エラー（Structural Errors）」

以下の不整合はOpenXMLの破損や描画時の致命的な例外（`IndexError` / `ValueError` / リソース枯渇）を引き起こすため、Pydanticのバリデータで厳格に検知し、即座にエラー停止（CLI Exit Code `1`）させなければならない。

- 必須フィールドの欠落、未定義フィールドの混入（`extra="forbid"`）、データ型の不一致（数値フィールドへの `bool` 混入や非有限浮動小数点を含む）、および空文字列・空白のみ文字列（`SafeText` は `min_length=1`、前後空白トリムおよび改行コードの半角スペース正規化を強制）。
- デッキ全体の最大スライド数超過（`MAX_SLIDES_PER_DECK = 100`）。
- リスト要素数の構造的上限・下限違反（例：`CORE-02` アジェンダの1〜6項目、`CORE-10` テーブルの1〜6列×1〜10行、`CORE-20` プロセスフローの2〜6ステップ、`CORE-30` チャートの1〜8カテゴリ×1〜4系列、`CORE-60` KPIの2〜4枚、`CORE-70` 比較の1〜6ポイント、`CORE-80` ウォーターフォールの2〜8ステップ）。
- 左右分割非対応テンプレート（`supports_split=False`: `CORE-01`, `CORE-02`, `CORE-40`, `CORE-80`）に対する分割指定、または `right_template_id` と `right_payload` の片方のみの指定。
- テーブル（`CORE-10`）における `headers` の列数と各 `rows` の要素数の不一致、`highlight_row_index` の範囲外指定。
- チャート（`CORE-30`）における `categories` の要素数と各 `series.values` の要素数の不一致、円グラフ（`pie`）における複数系列の指定（`len(series) != 1`）。
- ウォーターフォール（`CORE-80`）における2ステップ目以降の合計バー（`is_total=True`）と直前までの累積和の不一致。
- DoS攻撃やプロンプト暴走を防ぐための絶対的な異常長文字列（1フィールドあたり `1,000文字` 超：`MAX_TEXT_LEN = 1000`）。
- 外部画像ファイルの読み込み（パストラバーサルや画像展開爆弾のリスクを根絶するため、外部画像I/Oは一切行わず、`CORE-50` の手動貼付用ガイド枠で代替する）。

### 2.2 一切遮断してはならない「レイアウト・文字数超過（Layout / Length Overflow）」

以下の事象は本番レンダラー側でエラーにしてはならない（バリデータによる例外送出を全面禁止する）。

- 見出しや本文、バッジ、軸ラベル、テーブルセルのテキストが「AI向け推奨文字数（例：30文字、60文字）」や「物理限界文字数」を超過していること（1,000文字以内であれば長文でもすべて素通しさせる）。
- 左右分割時（`split_horizontal`）における文字数密度や要素密度の超過（旧 `validate_split_density` による例外送出の禁止）。
- ※本番レンダラーには推奨文字数の判定ロジックや事後警告すら持たせず、無条件でそのまま `.pptx` に描画して完走させること。

---

## 3. 廃止されたアンチパターン（再実装の絶対禁止）

過去のアーキテクチャで技術的負債となった以下の仕組みは完全に廃止された。理由の如何を問わず、これらをコードベースに再実装することを固く禁じる。

1. **❌ 実行時の動的フォント縮小・組版推論（旧 `FontEngine`）の禁止:**
   文字種ごとの幅係数（em）の推測、JIS X 4051 禁則処理シミュレーション、0.5pt刻みのフォント縮小ループ（旧 `calculate_font_size`）、および段落ごとの重み付け高さ予算配分（旧 `_allocate_stack_budgets` / `ParagraphSpec.weight`）は、スライド間の視覚的統一感を破壊しコードを肥大化させるため全面禁止する（旧 `FontEngine` クラス自体も完全に廃止され、ポイント指定は `float` トークンを `ShapeBuilder` プリミティブへ渡す方式に統一された）。
2. **❌ エラー退避スライド（旧 `CORE-00`）およびフォールバック置換の禁止:**
   描画エラーやバリデーションエラー発生時に、スライドを強制的に「エラー退避スライド（`CORE-00`）」へ差し替える処理（旧 `_handle_slide_fallback`）、`TemplateSpec.is_fallback`、および CLI の `--fail-on-fallback` オプション（旧 Exit Code 4）は廃止された。構造エラーは即座に失敗させ、文字数超過はそのまま指定テンプレートで描画せよ。
3. **❌ テンプレート内でのデザイントークン（フォントサイズ・標準余白）のハードコード禁止:**
   各 `render_core_*.py` の内部で、独自のフォントサイズ数値（例：`12.5`, `11.5`, `9.5` 等）や独自のカード余白を直接ハードコードしてはならない。必ず `SlideMaster` に定義された共通定数（`FONT_PT_*`, `GRID_GAP`, `CARD_PADDING_X`, `CARD_PADDING_Y` 等）を参照すること。
4. **❌ 入力文字数に応じた動的スタイル分岐の禁止（※幾何・要素密度による2つの特例を除く）:**
   入力されたテキストの文字列長に応じて、描画関数内でフォントサイズや余白を動的に切り替える `if` 文の実装を禁止する。
   ただし、与えられた `box` の幾何寸法（単体か分割か）や行列数によって枠面積が劇的に変動する以下の **2箇所の固定定数切替のみ** を明示的な特例として許可する：
   - **【特例1：`CORE-10`（データテーブル）のセルフォント切替】**
     `len(payload.rows) > 8` または `len(payload.headers) > 4`、あるいは左右分割ペイン（`box.width < SlideMaster.CONTENT_BOX.width`）のいずれかに該当する場合は `SlideMaster.FONT_PT_TABLE_COMPACT`（`8.5pt`）、それ以外の標準時は `SlideMaster.FONT_PT_TABLE_CELL`（`9.5pt`）を適用する。
   - **【特例2：`CORE-60`（KPIサマリー）の数値フォント切替】**
     左右分割ペイン（`box.width < SlideMaster.CONTENT_BOX.width`）の場合は `SlideMaster.FONT_PT_KPI_SPLIT`（`24.0pt`）、単体配置時は `SlideMaster.FONT_PT_KPI_VALUE`（`32.0pt`）を適用する。
5. **❌ テストコードにおける独自組版オラクル・独自テストフレームワーク・実装式複写（トートロジー）の禁止:**
   `tests/` において、物理オーバーフロー推論（旧 `_estimate_physical_text_lines` 等）、本番計算式をなぞるだけの1対1正常系単体テスト、特定プラグイン固有の個別テスト、プロダクションの計算式・マジックナンバーを複写した同語反復テスト、および複数の独立した境界検証を直列ループで1つのテスト裏へ隠蔽する実装を行ってはならない。また、クロージャ生成DSL・過度なダミーモデル群・自前ファザー等の独自テストフレームワークを構築せず、1テスト1意図のフラットな `def test_*` 関数と単純な `@pytest.mark.parametrize`（DAMP原則）を用いて、「① DAG・OCP・全単射境界」「② 基盤層 Fail-Fast 境界契約」「③ プラグイン二元バリデーション（構造エラー遮断と長文素通し）」「④ 1 EMU 幾何封じ込め・非重複と1文字vs300文字フォント不変性」「⑤ 逆算の単調性とゼロドリフト」「⑥ CLIストリーム分離と終了コード」の6大不変条件を検証せよ。分岐網羅はまず `SPEC` サンプルの値選定で行い、テストの汎用変成は `1_char`・`300_chars`・`opt_none` のみに限定せよ（型アノテーション走査ヘルパーや数値変成を足さないこと）。さらに、条件分岐でアサーション 0 件のまま素通りする空振り parametrize、モデル構築・型制約で保証済み値の再アサート、および `devtools` のデッキ構築集計をなぞるテストは禁止する（監査デッキは生成・描画スモーク、同期は `devtools --check` で担保せよ）。

---

## 4. テンプレート描画と逆算フックの統一規約

すべての個別テンプレート（`render_core_XX.py`）は、本番レンダラーのシンプルさと開発ツール（`devtools.py`）による自動逆算の正確性を両立するため、以下の統一規約に従わなければならない。

1. **単一エントリーポイント構造の維持:**
   各テンプレートは `render_core_xx(slide: Slide, payload: CoreXXPayload, box: BoundingBox) -> None` の3引数関数をエントリーポイントとし、与えられた `box` 内の相対座標計算と図形描画を行う。
2. **段落スタック（`ParagraphSpec`）と組版メタデータ（`max_lines`, `is_heading`）:**
   カード内の見出しと本文は、別々のテキストボックス図形に分割して重なり事故を招くのではなく、**1つのテキストボックス内の段落スタック（`ShapeBuilder.add_styled_paragraph_stack`）**として描画する。
   `ParagraphSpec` は組版メタデータとして `max_lines: int | None = None` および `is_heading: bool | None = None` を保持する。
   - `effective_is_heading`: `self.bold if self.is_heading is None else self.is_heading`（見出し判定。安全率90%を適用）。
   - `effective_max_lines`: `self.max_lines if self.max_lines is not None else (1 if self.effective_is_heading else None)`（固定行数制約）。
   - これにより、「非太字だが1行制限の段落（例：`CORE-60` の `trend`）」は `ParagraphSpec(..., max_lines=1, is_heading=False)`、「太字だが複数行折り返し可能な段落（例：`CORE-10` ハイライト行セル）」は `ParagraphSpec(..., bold=True, max_lines=None, is_heading=False)` と宣言的に記述でき、開発ツール側の文字列推測ハックを完全に排除する。
3. **描画プリミティブ（Mechanism）とテンプレート仕様（Policy）の分離:**
   すべてのテキスト・テーブル・チャート描画は `ShapeBuilder` の型安全な汎用プリミティブへ集約され、`observe_layout()` コンテキストマネージャで登録された observer へ内部通知経路（`ShapeBuilder.notify_paragraph_stack`）を通じて一元通知される。テンプレート固有の配色・密度判定はプラグイン側で決定し、`core_base.py` には OpenXML 操作と実効枠通知の共通機構のみを保持する。
   - **データテーブル（`CORE-10` 等）:** テンプレート側でセル単位の `(ParagraphSpec, ColorKey)` 2次元グリッドを構築し、`ShapeBuilder.add_table` を呼び出す。`add_table` 内部でセルマージン（左右3pt・上下1.5pt）を控除した実効セル `BoundingBox` が算出され、自動的に observer へ通知される。
   - **ネイティブチャート（`CORE-30` 等）:** `ShapeBuilder.add_chart` にカテゴリ文字列列・系列データ・系列 `ColorKey` を渡し、OpenXML チャート構築と同時にカテゴリ軸ラベルおよび系列凡例ラベルの仮想 `ParagraphSpec` スタックを自動的に observer へ通知させる。
4. **Pydantic モデル自己記述メタデータ規約:**
   各テンプレートの Pydantic モデルは、開発ツールが外部辞書なしで完全自己完結的にルールを生成できるよう、以下の標準メタデータを記述しなければならない。
   - `Field(description="...")`: `AI_SLIDE_RULES.md` の「説明・執筆ガイド」欄に出力する日本語説明文。動的プレースホルダー（リスト型フィールド名に基づく `{num_headers}`, `{num_rows}`, `{num_categories}`, `{num_series}` 等）の自動置換をサポートする。
   - `Field(json_schema_extra={"rule_group": "..."})`: 同一のサブモデルを持つ複数フィールド（例：`CORE-40` の `top_left`〜`bottom_right` ➔ `"quadrants"`、`CORE-70` の `left_column` / `right_column` ➔ `"column"`）のマーカーパス統合用グループ名。
   - `Field(json_schema_extra={"quota": (max_chars, rec_chars)})`: 枠幅にかかわらず意味論的な文字数上限を持つ短尺・数値フィールド（例：`date_str`: `(20, 14)`、`CORE-60` の `value`: `(10, 8)`、`badge` / `number` / `unit`: `(6, 4)`）の固定上限。
5. **固定フォントサイズと明示的行高の刻印:**
   `ParagraphSpec` は固定の `font_pt: float`（デフォルト `SlideMaster.FONT_PT_BODY`）を受け取り、`ShapeBuilder` は渡された `font_pt` の絶対値で `p.font.size` および `p.line_spacing`（`font_pt * SlideMaster.LINE_HEIGHT_MULTIPLIER`）を OpenXML に直接刻印する。箇条書き等で `hanging_indent_pt`（`SlideMaster.BULLET_HANGING_INDENT_PT`）が指定された場合は、OpenXML `<a:pPr>` の `marL` および負の `indent` に刻印してぶら下げインデントを適用する。
6. **`devtools.py` による実寸傍受と汎用逆算アルゴリズム:**
   `devtools.py` はレンダラー実行中に `observe_layout()` コンテキストマネージャで observer を登録し（内部では `ShapeBuilder.notify_paragraph_stack` を経由）、実効 `BoundingBox` と `specs: Sequence[ParagraphSpec]` を傍受して、以下の統一式で推奨文字数を算出する：
   1. **行数・高さ予算の配分と容量破綻の即時遮断:**
      `effective_max_lines` が設定されている段落（見出しや固定行ラベル等）の所要高さを `fixed_h = sum(s.font_pt * 1.3 * s.effective_max_lines + (s.space_after_pt or 0) for s in specs if s.effective_max_lines)` として差し引き、残余高さを可変行段落（本文等）で均等配分して各段落の許容最大行数 `allowed_lines` を決定する。このとき許容行数が `1` 行未満となる場合（物理的な縦幅オーバーフロー）は `max(1, ...)` 等で隠蔽せず、ビルド時に即座に `ValueError` を送出させる。
   2. **文字数・安全率の計算（ぶら下げインデント幅控除）:**
      1文字あたり幅 `char_width_pt`（`spec.font_family == SlideMaster.FONT_FAMILY_SECONDARY` の場合は `spec.font_pt * SlideMaster.FONT_WIDTH_RATIO_SECONDARY`、それ以外は `spec.font_pt`）および実効行幅 `eff_w_pt = box.width.pt - (spec.hanging_indent_pt or 0)` から 1行あたり文字数を `chars_per_line = floor(eff_w_pt / char_width_pt)`（`1` 未満は `ValueError`）とし、`allowed_chars = chars_per_line * allowed_lines` を算出する。
      - 見出し（`spec.effective_is_heading=True`）: **安全率90%**（`floor(allowed_chars * 0.90)`）
      - 本文・セル・非見出し（`spec.effective_is_heading=False`）: **安全率80%**（`floor(allowed_chars * 0.80)`）
   3. **短尺クォータの適用:**
      フィールドに `quota` が定義されている場合は、上記の実寸逆算値とクォータ値のより安全な側（小さい側）を最終上限として採用する。

---

## 5. 品質統制（Governance as Code）と CI によるルール同期

人間の注意力に依存せず、`pyproject.toml` および CI パイプライン（`.github/workflows/ci.yml`）によって以下の統制を機械的に強制する。

1. **デザインの単一情報源化 (`Ruff TID251`):**
   - `core_base.py` 以外のモジュールにおいて、`pptx.dml.color.RGBColor` および `pptx.util.Pt` の直接インポートを禁止する。すべての色指定は `ColorKey` / `SlideMaster.COLORS`、すべてのポイントサイズ指定は `SlideMaster.FONT_PT_*` 等の `float` トークンから `ShapeBuilder` プリミティブを経由させる。
2. **本番コードの複雑度・引数・マジックナンバーの統制 (`Ruff C901, PLR0913, PLR2004, SIM, PIE, RET, TRY301`):**
   - 本番コード（`src/`）におけるすべての関数の McCabe 循環的複雑度（`max-complexity = 10`）および実引数を **6個以下（`max-args = 6`）** に制限し、未使用引数（`ARG`）、マジックナンバー直書き（`PLR2004`）、冗長分岐（`SIM`/`PIE`/`RET`/`TRY301`）を機械的に禁止する。
   - 一方、テストコード（`tests/`）では可読性（DAMP原則）とフラットな構造を優先し、ヘルパー乱立を招く複雑度・文数・引数・マジックナンバー制限（`C901`, `PLR0912`, `PLR0913`, `PLR0915`, `PLR2004`）を適用除外とする。テストの肥大化や過剰な抽象化は事前禁止の追加ではなく事後観測と定期的な引き算（剪定）によって抑制する。
3. **カプセル化・厳格型検査 (`Ruff SLF001`, `Mypy --strict`):**
   - 外部モジュールのプライベートメンバ（`_` 始まり）へのアクセスおよびテストから呼ぶための「`_` 剥がし公開化」（本番未使用の `__all__` 追加）を禁止し、すべての関数シグネチャに完全な型アノテーションを要求する。
4. **開発ツールによる派生成果物の完全同期統制:**
   - `SlideMaster` の定数や各テンプレートの追加・修正・削除を行った場合、`python -m slide_engine.devtools`（または `.githooks/pre-commit`）によって最新の `artifacts/AI_SLIDE_RULES.md`、`examples/sample_deck.json`、`README.md` カタログ、および `artifacts/visual_check_deck.pptx` を一括同期し、CI の `--check` およびテストスイートでゼロドリフトを保証しなければならない。
5. **可観測性原則 (Observability) と終了コード規約:**
   - CLIエントリーポイント（`__main__.py`）は生成完了時に `STDERR` へ単一行の JSON 構造化テレメトリ（`event`, `total_slides`, `rendered_slides`, `duration_ms`, `theme_name`, `master_loaded`）を出力する。標準出力（`STDOUT`）は `.pptx` バイナリストリーム専用とし、ログや警告の混入を厳禁とする。
   - OS終了コードは `0: 成功`, `1: バリデーションエラー`, `2: エンジン致命的障害`, `3: 入出力・マスター破損エラー (I/O Error)` として厳格に区別し、配置された企業マスター `.pptx` が破損していた場合はサイレントフォールバックせず Exit Code 3 で即座にエラー停止する。
