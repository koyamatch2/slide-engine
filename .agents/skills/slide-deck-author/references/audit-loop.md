# 実枠監査・収束ループ手順（`audit_and_render`）

`audit_and_render` の返り値に従い、最大 3 往復で Tier 1・Tier 2 を解消して `.pptx` を確定出力する。

---

## 1. 呼び出しパラメータ

```text
audit_and_render(
  deck=<デッキJSONオブジェクト または JSON文字列>,
  output_path="<案件名>.pptx",
  allow_tier2_warnings=false,
  include_all_fields=false
)
```

- **`output_path`**: MCP サーバー起動時の `--output-dir` 配下の `.pptx` ファイルに厳格限定される。パストラバーサル、拡張子 `.pptx` 以外、親ディレクトリ未存在は Fail-Closed エラーになる。
- **`include_all_fields`**: 既定は `false`（超過・Lint・拡張候補のみ返る）。全フィールドの充填率を詳細確認したい場合のみ `true` にする。
- **`allow_tier2_warnings`**: 既定は `false`。Tier 2 警告がある状態で書き出したい場合は、**必ずユーザーの事前同意を得た上で** `true` にする。

---

## 2. 返り値の読み方と対処手順

返り値のキーを確認し、上から優先して対処する。

### A. `status` が `"error"`（Tier 1 構造エラー・パスエラー）
- **`event: "validation_error"`**: Pydantic の構造・必須項目・要素数上限・ヘッダー禁止違反など。エラーメッセージの指摘箇所を `get_template_contracts()` のスキーマに照らして修正し、再実行する。
- **`event: "output_path_error"` / `"io_error"`**: `output_path` の指定を見直す（相対パス `<案件名>.pptx` を使う、親ディレクトリが存在するか確認する）。

### B. `over_budget_fields`（実枠文字数超過・Tier 2）
各要素に `slide_index`, `pane`, `template_id`, `field_path`, `over_by`, `used`, `rec_chars` が含まれる。
1. **即時の短縮**: 該当 `field_path` を **`over_by` 以上（目安は `over_by` の 1.2 倍）** 短くする。
   - 冗長な助詞・語尾・修飾語を削り、体言止めにする。
   - 計算前提や背景の数値詳細は `SlideDefinition.notes`（発表者ノート）へ退避する。
2. **2 回連続で同じスライドが超過した場合の対処**:
   小手先の言い換えで詰め込まず、**構成・レイアウトを見直す**。
   - スライドを 2 枚に分割する。
   - 左右分割（`split`）をやめて単体全幅レイアウトへ変更する。
   - 箇条書きや表の列数・項目数を減らす。

### C. `lint_issues`（審美・密度規律違反・Tier 2）
返却された `lint_issues` のメッセージに従って修正する（例：複数箇所の同時ハイライトを 1 箇所へ絞る、ラベル過密を緩和する、強調設定を見直す等）。

### D. `expansion_candidates`（任意・低充填本文セル）
狭い静的枠から実枠が大きく広がり、かつ充填率が低い本文セルが一覧化される（併せて `expansion_guidance` が返る）。
- **対応は任意**。見出しラベルやスケジュールバーは簡潔なまま保ち、スカスカで味気ない説明用本文セルのみ 1〜2 行の自然な説明へ補うと仕上がりが良くなる（80% まで埋める義務はない）。

### E. 完了判定と `next_action`
- `rendered: true` と `output_path` が返れば出力完了。
- `rendered: false` の場合は `next_action` の指示に従って修正し、再実行する。

---

## 3. 3 往復しても収束しない場合

3 回目の実行でも `over_budget_fields` または `lint_issues` が残った場合は、独断で `allow_tier2_warnings=true` を使わず、**残っている警告内容（スライド番号・フィールド・超過量）をユーザーに提示**して以下を確認する。
1. スライド分割やさらなる要約で文字数を削り切るか
2. 微調整を PowerPoint 上で行う前提で、警告付きのまま出力する（`allow_tier2_warnings=true`）か
