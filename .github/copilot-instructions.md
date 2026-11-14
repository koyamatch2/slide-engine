# Slide Engine - AI Coding & Governance Instructions

すべての変更は最上位規約 [Rule.md](../Rule.md) およびテンプレート仕様書 [TEMPLATE_DEV_GUIDE.md](../TEMPLATE_DEV_GUIDE.md) に絶対服従すること。

---

## 1. 責務分界：規約違反は「本体側 Fail-Fast」で遮断せよ（テストへの丸投げ禁止）

新たに規約違反や構造的不整合のパターンを発見した際、テストコード側に検査ロジックを書いて肩代わりさせてはならない。以下の判定基準で配置先を決定すること。

### Step 1：本体（`src/slide_engine/`）で事前・実行時遮断できるか？
本番実行時（`core_base.py` / `models.py` / `controller.py` / 各 `render_core_XX.py`）またはビルド時（`devtools.py`）の入力・状態から $O(1)$〜軽微な検査で検知できる違反は、**必ず本体側で即座に例外（`ValueError` / `TypeError` / `ValidationError` / `RuntimeError`）を送出（Fail-Fast）** させよ。
- デザイン・座標・API 契約違反 ➔ `BoundingBox` / `ParagraphSpec` / `ShapeBuilder` / `TemplateSpec` / `build_dynamic_dispatch_table` で拒否する。
- メタデータ・マーカー通知漏れ ➔ `devtools.py` の `extract_field_metadata` / `run_template_reverse_calculation` で拒否する。
- 個別テンプレートの複合データ制約 ➔ `render_core_XX.py` の `@model_validator` で拒否し、`SPEC.invalid_sample_payloads` に単一違反サンプル（`len(errors()) == 1`）を追加する（`tests/test_engine.py` は編集不要）。

### Step 2：本体に入れられない創発的性質のみ「不変条件」として `tests/test_engine.py` に追加せよ
本番ランタイムの「Dumb Renderer（実行時の組版・幾何推論ゼロ）」原則を守るために本番コードへ入れない全体整合性（例：2D シェイプ非重複、1文字 vs 300文字のメタモルフィック等価性、分割幅の単調性、派生成果物のゼロドリフト等）に限り、`tests/test_engine.py` への追加を許可する。

---

## 2. `tests/test_engine.py` 記述の絶対条件（肥大化防止ルール）

`tests/test_engine.py` にテストを追加・変更する場合は、以下の **3つの不変条件要件** をすべて満たさなければならない（Ruff `SLF001` および AST 検査で機械的に強制される）。

1. **1対1単体テスト・ホワイトボックステストの禁止**
   - 個別の関数・クラス・メソッドと1対1対応する入出力確認テストや、Pydantic 等の外部フレームワーク自体の再テストを書いてはならない。
   - `tests/` からプライベートメンバ（`_` 始まり）へアクセス・インポートすることは禁止されている（Ruff `SLF001` および AST 検査で失敗する）。公開 API と環境変数境界のみを通じて検証せよ。
2. **全称命題化（特定テンプレートへの結合禁止）**
   - `tests/` から個別プラグイン（`slide_engine.render_core_*`）をインポートすること、および特定テンプレートID（`"CORE-01"`, `"CORE-10"`, `"CORE-80"` 等、`CORE-COMMON` を除く）をハードコードすることは AST 検査で禁止されている。
   - すべてのテストは `TEMPLATE_REGISTRY` 全体・全スライド・全シェイプに対して成り立つ普遍的不変条件（Universal Invariant）として記述せよ。
3. **実装式・マジックナンバーからの独立（トートロジー禁止）**
   - プロダクションコードの計算式や係数・閾値をテスト側にコピーして期待値を再計算してはならない（AI が双方の式や定数を書き換えると無力化するため）。
   - 検証は必ず「幾何的包含（`±1 EMU`）・非重複」「入力変化に対する不変性・単調性」「ラウンドトリップ等価性」「不正入力に対する例外送出」のいずれかで表現せよ。

---

## 3. 変更完了時の必須検証ゲート

コードやテンプレートを変更した際は、必ず以下のコマンドを実行してすべてエラーゼロ（Exit Code 0）であることを確認せよ。

```bash
python -m slide_engine.devtools
python -m slide_engine.devtools --check
mypy src tests
ruff check src tests
ruff format --check src tests
pytest tests/ -v
```
