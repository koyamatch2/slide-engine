# MCP 導入設定と目視検収（Visual QA）ガイド

## 1. `slide-engine-mcp` の導入と接続設定

### インストール
`slide-engine` リポジトリのルートで、MCP オプション依存を含めてインストールする（仮想環境利用時はその Python 環境で実行する）。

```bash
pip install ".[mcp]"
```

また、出力先ディレクトリ（例：`output`）が事前に存在していることを確認する（未作成だと起動時または出力時に I/O エラーになる）。

### Antigravity / MCP クライアント設定例
クライアントの `mcp_config.json`（設定ファイルの正確な配置場所は `agy-customizations` スキルの MCP ガイドを参照）に以下を追加する。`--output-dir` には存在するディレクトリを**絶対パス**で指定する。

```json
{
  "mcpServers": {
    "slide-engine": {
      "command": "slide-engine-mcp",
      "args": [
        "--output-dir",
        "C:/path/to/slide-engine/output"
      ]
    }
  }
}
```

> 仮想環境内のコマンドを直接指定したい場合は、`command` に `.venv/Scripts/slide-engine-mcp.exe`（Linux/macOS は `.venv/bin/slide-engine-mcp`）の絶対パスを指定する。

---

## 2. 視覚検収用 PNG 書き出し（`scripts/export_slides.py`）

`audit_and_render` は実枠文字数と Tier 2 Lint を保証するが、ネイティブチャート内部の PowerPoint 自動レイアウト領域（凡例・データラベル同士の重なりなど）や単語途中の改行は検収対象外となる。`SKILL.md` Phase 5.5 では、付属スクリプト `scripts/export_slides.py` を用いて `.pptx` を番号付き PNG へ書き出し、[references/review-rubric.md](review-rubric.md) に基づく独立レビューを行う。

### コマンド実行例

```bash
python .agents/skills/slide-deck-author/scripts/export_slides.py output/<案件名>.pptx
```

（※ WSL 環境の `.venv` を利用する場合は `wsl -- .venv/bin/python .agents/skills/slide-deck-author/scripts/export_slides.py output/<案件名>.pptx` 等、使用する Python 実行環境に合わせて起動する。）

### 主なオプション
- `--out-dir DIR`: PNG 出力先ディレクトリ（既定: `output/qa/<pptx名>`）。書き出し前に既存の `slide_*.png` は自動削除される。
- `--width N`: 出力 PNG の横幅ピクセル（`320`〜`4096`、既定: `1600`。高さはスライド縦横比から自動算出）。
- `--timeout N`: PowerPoint COM 処理のタイムアウト秒数（既定: `120`）。

### 出力と終了コード契約
標準出力（`STDOUT`）に単一行の JSON を返し、終了コードで成否を通知する。

- **`0`（成功）**: `{"status": "ok", "pptx": "...", "out_dir": "...", "slide_count": N, "width": W, "height": H, "images": [".../slide_01.png", ...], "windows_images": ["C:\\...\\slide_01.png", ...]}`
- **`1`（入力・引数エラー）**: パス未存在、拡張子が `.pptx` 以外、破損／非 ZIP の `.pptx`、空スライド（0 枚）、オプション範囲外。
- **`2`（PowerPoint 未導入 / COM 障害 / タイムアウト / 予期せぬエラー）**: `event` により区別する。
  - `powerpoint_unavailable`: PowerShell / Windows PowerPoint COM が利用不可（Phase 5.5 では**この `event` のみ**視覚検収をスキップし、ストーリー検収のみ実施して Phase 6 で報告する）。
  - `powerpoint_error` / `timeout_error` / `unexpected_error`: 変換中の障害またはタイムアウト（タイムアウト時は新規起動した `POWERPNT` プロセスのみ回収する。視覚検収の無言スキップはせず、原因確認・再実行またはユーザー報告を行う）。
- **`3`（I/O エラー）**: 出力先作成失敗、一時コピー失敗、または書き出された PNG 枚数と実スライド枚数の不一致。

> - WSL 経由で実行した場合でも、Windows ホスト上の `read_file` で画像を確認する際は返却 JSON の `windows_images` 配列を使用する。
> - 本スクリプトは元 `.pptx` を出力先の一時ファイルへコピーしてから PowerPoint COM で開くため、ユーザーが元 `.pptx` を PowerPoint で開いたまま実行しても競合や誤クローズを起こさない。また実行前から起動していた `POWERPNT` プロセスは `Quit()` しない。

### レビュー基準と修正フロー
書き出した `slide_NN.png` と `.deck.json` を用いた視覚・ストーリー検収の詳細基準は [references/review-rubric.md](review-rubric.md)、修正ループ手順は `SKILL.md` Phase 5.5 を参照すること。

---

## 3. 標準 Excel ウォーターフォール（増減ブリッジ）ひな形

`CORE-50` で増減ブリッジ（ウォーターフォール）を採択した場合は、同梱の標準 Excel ひな形 [../assets/waterfall_bridge_template.xlsx](../assets/waterfall_bridge_template.xlsx) を使用する。

- **収録シート（`CORE-50` 貼付枠の実寸に自動同期）**:
  - `1_単体全幅_100%`（単体全幅ペイン用）
  - `2_分割広幅_60%`（`60:40`・`40:60` 広幅ペイン用）
  - `3_分割半幅_50%`（`50:50` 左右並列ペイン用）
  - `使い方・寸法早見表`（行挿入/削除手順・`takeaway` 有無別の PowerPoint 配置座標・実寸サイズ・適用済みトークン一覧）
- **SSOT トークン同期とゼロドリフト検証（純 Python・Excel 不要）**:
  `SlideMaster` の色・フォント・余白を変更した際は、`python -m slide_engine.devtools` 実行後に以下でひな形内の OpenXML トークン（色・和欧フォント・線幅・EMU 寸法・早見表）を自動同期／検査する（CI および `.githooks/pre-commit` に組み込み済み）。

```bash
# SSOT (artifacts/ai_slide_rules.json の design_tokens) からひな形を同期
python .agents/skills/slide-deck-author/scripts/sync_bridge_template.py

# ゼロドリフト検査（ドリフト時は終了コード 1）
python .agents/skills/slide-deck-author/scripts/sync_bridge_template.py --check
```
