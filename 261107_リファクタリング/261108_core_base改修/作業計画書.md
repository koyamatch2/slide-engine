# core_base.py 責務分離リファクタリング 実装計画書

## 目的と前提

[core_base.py](file:///c:/Users/koyam/OneDrive/Desktop/slide-engine/src/slide_engine/core_base.py)（1,041行）に混在している **データ（デザイントークン）**・**純粋計算（幾何・レイアウト計画）**・**副作用（pptx 操作）**・**制御（プレゼン全体の操作・検査用フック）** を分離する。

### 絶対条件（全 Step 共通）

| # | 条件 | 根拠 |
|---|---|---|
| C1 | **描画結果を変えない**（変更を許可する Step は明記する） | Rule.md §1.4 |
| C2 | `from slide_engine.core_base import X` を **最後まで壊さない**（`render_core_*.py` を変更しない） | Rule.md §1.5（Zero-Touch） |
| C3 | DAG を守る（core 層から `models` / `render_core_*` への依存を作らない） | Rule.md §1.5 |
| C4 | `RGBColor` / `Pt` を直接 import してよいのは core 層だけ（TID251）、関数の複雑度は 10 以下（C901）、`mypy --strict` を通す | Rule.md §5 |
| C5 | `artifacts/AI_SLIDE_RULES.md` の差分ゼロ | CI の `git diff --exit-code` |

### 各 Step 共通の検証ゲート（G）

```bash
ruff check src tests
mypy src tests
pytest tests/ -v
python -m slide_engine.devtools && git diff --exit-code artifacts/AI_SLIDE_RULES.md
python scratch/dump_layout_snapshot.py > snapshot_after.json && diff snapshot_before.json snapshot_after.json
```

> [!IMPORTANT]
> 1 Step につき 1 コミット。ゲートを通らなければその Step を取り消してやり直す。**Windows 側の Python ではなく、既存の Linux 用 venv（Docker / WSL）で実行する。**

---

## 全体ロードマップ

```mermaid
flowchart LR
    P0["Phase 0<br/>ベースライン<br/>(S0-1〜2)"] --> P1["Phase 1<br/>低リスク修正<br/>(S1-1〜6)"]
    P1 --> P2["Phase 2<br/>型安全化<br/>(S2-1〜2)"]
    P2 --> P3["Phase 3<br/>幾何の純粋化<br/>(S3-1〜2)"]
    P3 --> P4["Phase 4<br/>Spec駆動化<br/>(S4-1〜2)"]
    P4 --> P5["Phase 5<br/>Plan/Render分離<br/>(S5-1〜4)"]
    P5 --> P6["Phase 6<br/>Observer化<br/>(S6-1〜4)"]
    P6 --> P7["Phase 7<br/>ファイル内整理<br/>(S7-1 必須 / S7-2 任意)"]
    P7 --> P8["Phase 8<br/>規約・文書同期<br/>(S8-1〜3)"]
```

> [!NOTE]
> **ファイル分割の方針：** 責務の分離は関数・型の境界（Phase 3〜6）で行い、ファイルは原則 1 つのまま保つ。11 ファイルへの分割は、二重 API・中継メソッド・規約書き換えの費用が効果を上回るため取りやめた。分割するとしても `geometry.py` と `tokens.py` の 2 ファイルまでとし、Phase 7 の S7-2 で任意とする。
>
> **Phase 6（Observer化）を Phase 7 より前に置く理由：** 現在の検査用フックは `patch.object(ShapeBuilder, "notify_paragraph_stack")` に依存している。先に差し替え不要の仕組みへ移行しておけば、将来ファイルを分けるときも安全に進められる。

---

## Phase 0：ベースライン確立

### S0-1：作業ブランチの作成と現状確認
- **作業：** `refactor/core-base-separation` ブランチを作る。検証ゲート G のうち ruff・mypy・pytest・devtools の 4 つがすべて通ることを確認する。
- **成果物：** なし（確認のみ）

### S0-2：レイアウトスナップショット取得スクリプトの作成
- **対象：** `scratch/dump_layout_snapshot.py`（作業用。コミットしない）
- **作業：**
  1. `examples/sample_deck.json` から `generate_presentation` を実行する。
  2. 全スライド・全図形について `left/top/width/height`（EMU 単位）、段落テキスト、`font.size`、`line_spacing`、`bold`、色、塗りつぶし色を JSON に出力する。
  3. devtools の傍受結果（`box` と `specs`）も JSON に出力する。
  4. `snapshot_before.json` として保存する。
- **目的：** 「描画結果が変わっていない」ことを EMU 単位で機械的に判定できるようにする。
- **ゲート：** スクリプトを 2 回実行して出力が一致すること（実行ごとに揺れがないことの確認）。

---

## Phase 1：低リスク修正（出力は変わらない）

### S1-1：`clean_slide_canvas` の docstring を修正
- **作業：** 「空の図形のみ削除」「逆順に処理」という誤った記述を、実際の動作（「スライド上の図形をすべて削除する。マスター／レイアウト側の背景は対象外」）に合わせて書き直す。
- **ゲート：** G

### S1-2：`render_standard_header` で `MARGIN_RIGHT` を使う
- **作業：** `SLIDE_WIDTH - MARGIN_LEFT * 2` を `SLIDE_WIDTH - MARGIN_LEFT - MARGIN_RIGHT` に変える（現在は左右が同じ値なので結果は同じ）。
- **ゲート：** G

### S1-3：`CONTENT_BOX` を他の定数から計算する
- **作業：**
  1. 新しい定数 `HEADER_BODY_GAP = Inches(0.200)` を追加する（`GRID_GAP` と値は同じだが意味が違うので別定数にする）。
  2. `CONTENT_BOX` を次の式で定義する。
     - `left = MARGIN_LEFT`
     - `top = MARGIN_TOP + HEADER_HEIGHT + HEADER_BODY_GAP`
     - `width = SLIDE_WIDTH - MARGIN_LEFT - MARGIN_RIGHT`
     - `height = SLIDE_HEIGHT - MARGIN_BOTTOM - top`
  3. 従来の直書き値と EMU で完全に一致することを確認するテストを追加する（事前の試算では 4 値とも一致する見込み）。
- **ゲート：** G ＋ 追加したテスト

### S1-4：⚠️ `CONTENT_BOX_LEFT_HALF` の扱いを決める（要判断）
- **現状：** 直書きの `width = Inches(5.666)` は 5,180,990 EMU。一方、実際の描画で `controller` が使う `split_horizontal(CONTENT_BOX, 0.5)` の結果は 5,181,447 EMU で、**約 457 EMU（約 0.036pt）ずれている**。つまり devtools は本番より少しだけ狭い枠で文字数を逆算している。
- **選択肢：**
  - **A（推奨）：** `split_horizontal(CONTENT_BOX)[0]` から計算する。本番と devtools が完全に一致する（SSOT）。ただし `AI_SLIDE_RULES.md` の数値が変わる可能性がある。
  - **B：** 直書きのまま残し、「devtools 用の安全側の値」とコメントで明記する。
- **作業（A の場合）：** 計算式に置き換えて devtools を再実行し、`AI_SLIDE_RULES.md` の差分をレビューしたうえでコミットする（**C5 の例外として扱う**）。
- **ゲート：** G（A の場合、C5 はレビュー済みの差分で代替する）

### S1-5：埋め込まれた数値に名前を付ける
- **作業：** 値は変えずに、次の定数を `SlideMaster` に追加する。
  - `TABLE_COMPACT_ROW_THRESHOLD = 8`、`TABLE_COMPACT_COL_THRESHOLD = 4`（Rule.md §3-4 の特例1）
  - `CHART_CATEGORY_LABEL_WIDTH_RATIO = 0.85`、`CHART_SERIES_LABEL_WIDTH_RATIO = 0.80`
  - `BoundingBox.inset` の既定の最小サイズ（0.4in / 0.3in）は、幾何計算をトークンに依存させないため、`SlideMaster` ではなくモジュール定数 `DEFAULT_INSET_MIN_W` / `DEFAULT_INSET_MIN_H` にする。
- **ゲート：** G

### S1-6：`resolve_slide_layout` の対応表をメソッドの外に出す
- **作業：** メソッド内のローカル辞書 `name_targets` を、モジュール定数 `LAYOUT_NAME_TARGETS: Final[Mapping[str, tuple[str, ...]]]` にする。フォールバック先のインデックス（0 と 6）にも名前を付ける。
- **ゲート：** G

---

## Phase 2：型安全化

### S2-1：`ColorKey` 型を導入する
- **作業：**
  1. `ColorKey = Literal["primary", "secondary", ...]`（11 種類）を定義する。
  2. `COLORS: Final[Mapping[ColorKey, RGBColor]]`、`ParagraphSpec.color_key: ColorKey`、`add_styled_paragraph(color_key: ColorKey)`、`_resolve_table_row_colors` の戻り値に適用する。
  3. `Literal` は実行時には普通の `str` なので、**呼び出し側の文字列 `"primary"` は変更不要**。
- **ゲート：** G（mypy で綴りの誤りを検出できるようになる）

### S2-2：`ColorKey` 導入で出る mypy エラーを解消する
- **対象：** mypy が指摘した箇所のみ（例：`render_core_30.py` の `color_keys` リストの型注釈）
- **作業：** 型注釈を足すだけで、ロジックは変えない。
- **ゲート：** G

> [!NOTE]
> S2-2 で `render_core_*.py` を変更するのは型注釈のみで、C2 の意図（新規テンプレートの追加時に core を触らなくてよいこと）には影響しません。

---

## Phase 3：幾何計算の純粋化

### S3-1：`BoundingBox.split_horizontal` を追加する
- **作業：**
  1. `BoundingBox.split_horizontal(self, ratio: float, gap: Length) -> tuple[BoundingBox, BoundingBox]` を追加する（`gap` は必須で、トークンには依存しない）。
  2. 既存の `SlideMaster.split_horizontal` は `box.split_horizontal(ratio, gap or SPLIT_GAP)` を呼ぶだけのラッパーにする（`controller` やテストのコードは変えない）。
- **ゲート：** G

### S3-2：`get_body_box_with_lead` を幾何計算の組み合わせで書き直す
- **作業：** `BoundingBox.split_vertical_top(height, gap)` のような純粋メソッドを追加し、`get_body_box_with_lead` をそれを使った形に書き直す。
- **ゲート：** G（`test_engine.py` の既存テストで同じ結果になることを確認）

---

## Phase 4：段落描画を Spec 中心にする

### S4-1：`add_paragraph_from_spec(tf, spec, *, is_first)` を追加する
- **作業：**
  1. `ParagraphSpec` を直接受け取って段落を描画する関数を、新しい本体として追加する。
  2. `add_styled_paragraph` は、引数から `ParagraphSpec` を組み立てて本体に渡すだけのラッパーにする（公開 API として残す）。
  3. `populate_paragraph_stack` は本体を直接呼ぶ。
- **ゲート：** G

### S4-2：表の描画で、spec の項目を取り出して渡し直す処理をなくす
- **作業：** `_render_table_header` / `_render_table_data_rows` で、`spec` の項目を 1 つずつ渡し直している部分を `add_paragraph_from_spec(tf, spec, is_first=True)` に置き換える。
- **ゲート：** G

---

## Phase 5：計画（Plan）と描画（Render）の分離

### S5-1：`TableCellPlan` と `plan_table()` を導入する
- **作業：**
  1. `@dataclass(frozen=True) class TableCellPlan: row, col, box（実効セル枠）, spec, bg_color` を定義する。
  2. `@dataclass(frozen=True) class TablePlan: col_width, row_height, cells: tuple[TableCellPlan, ...]` を定義する。
  3. `plan_table(box, headers, rows, highlight_row_index) -> TablePlan` を純粋関数として実装する（pptx を使わない）。compact の判定、行の色、セル座標の計算、短い行の空文字補完をここに集める。
- **ゲート：** G（この時点では既存コードから呼ばない）

### S5-2：`add_styled_table` を「計画を作って描画する」形に書き換える
- **作業：**
  1. `add_styled_table` を「`plan_table()` → 表の図形を作成 → `plan.cells` を順に描画して通知」に置き換える。
  2. `_render_table_header` / `_render_table_data_rows` / `_resolve_table_row_colors` を削除する。
- **ゲート：** G ＋ スナップショットの差分ゼロ（表のセル座標・色・フォントが一致すること）

### S5-3：`plan_chart_labels()` を導入して適用する
- **作業：**
  1. `plan_chart_labels(box, chart_data) -> tuple[tuple[BoundingBox, ParagraphSpec], ...]` を純粋関数として実装する（S1-5 で付けた比率定数を使う）。
  2. `_notify_chart_categories` / `_notify_chart_series` を、計画を受け取って通知する処理に置き換える。
- **ゲート：** G ＋ devtools の傍受結果の差分ゼロ

### S5-4：計画関数の単体テストを追加する
- **対象：** [test_engine.py](file:///c:/Users/koyam/OneDrive/Desktop/slide-engine/tests/test_engine.py)
- **作業：** pptx を使わずに、次の点を検証するテストを追加する。
  - compact の判定（行数 8 / 9、列数 4 / 5、分割ペインの幅）
  - ハイライト行の色と太字
  - 偶数行・奇数行の背景色
  - 短い行が空文字で補完されること
  - チャートラベルの枠の幅
- **注意：** Rule.md §3-5（文字のはみ出しを推定するテストの禁止）には該当しない。テストするのは座標と方針の決定だけ。
- **ゲート：** G

---

## Phase 6：検査用フックを Observer 方式にする

### S6-1：`LayoutObserver` と `observe_layout()` を導入する
- **作業：**
  1. `class LayoutObserver(Protocol): def __call__(self, box: BoundingBox, specs: Sequence[ParagraphSpec]) -> None`
  2. `ContextVar[tuple[LayoutObserver, ...]]` と、それを使うコンテキストマネージャ `observe_layout(observer)` を用意する（入れ子にでき、スレッドセーフ）。
  3. `ShapeBuilder.notify_paragraph_stack` の中身を、登録された observer へ通知する処理にする。**メソッド名とシグネチャは変えない**ので、既存の `patch.object` もそのまま動く。
- **ゲート：** G

### S6-2：devtools を `observe_layout()` に移行する
- **対象：** [devtools.py](file:///c:/Users/koyam/OneDrive/Desktop/slide-engine/src/slide_engine/devtools.py#L180-L190)
- **作業：** `patch.object(...)` を `with observe_layout(_hook):` に置き換え、`unittest.mock` の import を削除する（本番コードからテスト用ライブラリへの依存をなくす）。
- **ゲート：** G（`AI_SLIDE_RULES.md` の差分ゼロが最も重要）

### S6-3：テストを `observe_layout()` に移行する
- **対象：** `test_engine.py` の `patch.object(ShapeBuilder, "notify_paragraph_stack", ...)` 計 6 箇所
- **作業：** 1 箇所ずつ置き換え、テストが通ることを確認しながら進める。
- **ゲート：** G

### S6-4：`patch.object` を使っている箇所がゼロであることを確認する
- **作業：** `notify_paragraph_stack` を差し替えている箇所が残っていないことを grep で確認する。docstring の「devtools とテストから差し替えられる」という記述を「observer へ通知する」に更新する。
- **ゲート：** G

---

## Phase 7：ファイル内の整理と、任意のファイル分割（最小限）

> [!IMPORTANT]
> **改訂の経緯：** 当初案の 11 ファイルへの分割は取りやめました。責務の分離は Phase 1〜6 の関数・型の境界で達成済みで、ファイルを分けても分離の度合いは増えず、`ShapeBuilder` と各モジュール関数の二重 API・約 30 個の中継メソッド・規約の書き換えといった費用だけが残るためです。ここでは「並べ替え」を必須、「最小分割」を任意とします。

### S7-1：`core_base.py` を依存の順に並べ直し、区切りコメントを入れる（必須）
- **作業：** ロジックは変えず、定義の順序と区切りコメントだけを整える。上から下へ、後ろの定義が前の定義だけに依存するようにする。

  | 順 | セクション | 内容 |
  |---|---|---|
  | 1 | Geometry | `BoundingBox`, `clamp_length`, inset 既定値の定数 |
  | 2 | Design tokens | `ColorKey`, `SlideMaster`, `FontEngine` |
  | 3 | Specs | `ParagraphSpec` |
  | 4 | Layout observer | `LayoutObserver`, `observe_layout` |
  | 5 | Primitives | `ShapeBuilder` の図形・段落・セル系メソッド |
  | 6 | Table | `TableCellPlan`, `TablePlan`, `plan_table`、`ShapeBuilder.add_styled_table` |
  | 7 | Chart | `plan_chart_labels`、`ShapeBuilder` のチャート系メソッド |
  | 8 | Presentation ops | `purge_existing_slides`, `clean_slide_canvas`（`_sldIdLst` への `# noqa: SLF001` はここだけに限定） |
  | 9 | Slide header | `render_standard_header` |

- `ShapeBuilder` の中のメソッドも、同じ順序（プリミティブ → 表 → チャート → プレゼン操作）に並べる。
- `__all__` を追加し、公開名を明示する（`ColorKey`, `observe_layout`, `LayoutObserver`, `plan_table`, `TablePlan`, `plan_chart_labels` を含む）。
- **ゲート：** G（定義の順序を変えるだけなので、スナップショットの差分はゼロになる）

### S7-2：`geometry.py` と `tokens.py` に切り出す（任意・Phase 6 完了後に判断）
- **着手の条件（どちらかを満たすとき）：**
  - `core_base.py` が約 1,500 行を超えた。
  - デザイン定数の変更とロジックの変更が、同じコミットで頻繁にぶつかるようになった。
- **注意（初稿からの訂正）：** `SlideMaster.CONTENT_BOX` などが `BoundingBox` を使うため、`tokens.py` だけを切り出すと `BoundingBox` を `core_base.py` から import することになり、循環 import になる。そのため **`geometry.py` と `tokens.py` の 2 ファイルを同時に切り出す。**
- **作業：**
  1. `geometry.py` に `BoundingBox`, `clamp_length`, inset 既定値の定数を移す（pptx.util 以外に依存しない）。
  2. `tokens.py` に `ColorKey`, `SlideMaster`, `FontEngine` を移す。`SlideMaster.resolve_slide_layout` は pptx のレイアウト型しか使わないので、実装ごと `SlideMaster` に残す。
  3. `core_base.py` は `from slide_engine.core_base.geometry ...` ではなく、同じ階層の `geometry.py` / `tokens.py` から import し、元の名前をすべて再エクスポートする（`__all__` に含める）。
  4. `pyproject.toml` の `per-file-ignores` と mypy の override に新しい 2 ファイルを加える。**ファイル名を変えないので、`core_base.py` の既存の指定は維持する。**
  5. Rule.md の更新は、§1.1（SSOT の所在）と §5-1（TID251 の例外対象）の 2 か所だけにとどめる。
- 依存の向きは `geometry.py → tokens.py → core_base.py` の 1 方向のみ。
- **ゲート：** G ＋ `python -c "import slide_engine.geometry"` のように、切り出した各ファイルを単体で import できること

> [!NOTE]
> `core_base/` パッケージ化、`specs` / `observer` / `primitives` / `table` / `chart` / `presentation_ops` / `header` / `shape_builder` への分割は、**計画に含めません。** 必要になった場合は別の計画として検討します。

---

## Phase 8：規約と文書の同期

### S8-1：Rule.md を更新する
- §1.1：`CONTENT_BOX` が他の定数から計算で導出されること（S1-3）を追記する。
- §4-3 / §4-6：フック窓口の説明を「`observe_layout()` で observer を登録する方式」に更新する（`notify_paragraph_stack` は内部の通知経路として残ると記載）。表・チャートが「計画（`plan_*`）→ 描画」の 2 段になったことも追記する。
- S7-2 を実施した場合のみ、§1.1（SSOT の所在）と §1.5（DAG の図）、§5-1（TID251 の例外対象）を更新する。実施しない場合、DAG と TID251 の記述は変更不要。

### S8-2：TEMPLATE_DEV_GUIDE.md と README.md を更新する
- `CONTENT_BOX_LEFT_HALF` の定義例（TEMPLATE_DEV_GUIDE.md 62 行目付近）と `clean_slide_canvas` の説明（README.md 145 行目付近）を実際の挙動に合わせる。
- ディレクトリ構成図（README.md 45 行目付近）は、S7-2 を実施した場合のみ更新する。

### S8-3：最終検証
- ゲート G をすべて実行する。
- `snapshot_before.json` と最終スナップショットを比べ、差分がゼロであることを確認する（S1-4 で A を選んだ場合は、その差分だけが出ていること）。
- `docker build` と、サンプルデッキの生成ができることを確認する（CI と同じ手順）。

---

## リスクと対策

| リスク | 該当 Step | 対策 |
|---|---|---|
| 浮動小数の丸めで EMU が 1 ずれる | S1-3 | 一致を確認するテストで即座に検出する。ずれた場合は該当の 1 値だけ直書きのまま残す |
| `AI_SLIDE_RULES.md` が変わる | S1-4（案 A） | 唯一の例外として明示し、差分をレビューしてからコミットする |
| 表の描画順が変わり、図形の XML 順序が変わる | S5-2 | スナップショットで順序まで比較する。描画順はヘッダー → データ行の順を維持する |
| 循環 import | S7-2（任意） | `BoundingBox` を先に `geometry.py` へ移し、依存を `geometry → tokens → core_base` の 1 方向に固定する。各ファイルを単体で import して確認する |
| 定義の並べ替えで、デフォルト引数の評価順が変わり `NameError` になる | S7-1 | `ParagraphSpec` の既定値が `SlideMaster` を参照するため、Tokens → Specs の順を守る。ゲート G の import 時点で検出できる |
| `ContextVar` が devtools の処理を跨いで残る | S6-1 | コンテキストマネージャの `finally` で必ず元に戻す。入れ子のテストも追加する |
| 関数の複雑度が上限を超える（C901） | S5-1 | `plan_table` をヘッダー計画とデータ行計画に分け、それぞれ複雑度 10 以下に保つ |

## 確定事項（ユーザー承認済み）

1. **S1-4（`CONTENT_BOX_LEFT_HALF` の計算導出）：** **案 A（計算導出・SSOT優先）を採用**。`split_horizontal(CONTENT_BOX)[0]` から導出し、本番と devtools の計算枠を完全一致させる。`artifacts/AI_SLIDE_RULES.md` に差分が生じる場合は差分内容を精査したうえで許容コミットとする。
2. **S7-2（`geometry.py` / `tokens.py` の切り出し）：** **計画通り保留**。Phase 0〜6 および S7-1（ファイル内整理）完了後のコード行数と変更頻度を踏まえて最終判断する。
3. **実施範囲：** Phase 0〜6 ＋ S7-1 ＋ Phase 8 を基本スコープとして順次進行する。
4. **計画書の永続化：** `261107_リファクタリング/` ディレクトリ配下に本計画書を格納・同期する。
