---
name: slide-visual-review
description: PowerPoint（.pptx）または画像化済みスライド（PNG等）を、『ノンデザイナーズ・デザインブック［第4版］』（Robin Williams）、『伝わるデザインの基本 増補改訂3版』（高橋佑磨・片山なつ）、『とにかく「わかりやすい」スライドデザインの基本とアイデア』（鈴木潤・茂木香菜絵）の3冊の原則に基づくルーブリックで視覚評価するスキル。テンプレート追加・改修／SlideMaster 変更後に出力した .pptx（visual_check_deck.pptx やサンプル出力）の視覚品質検証、および完成資料（特に CORE-50 への図表貼付等の人間手作業仕上げ後）のデザインレビューで使う。src/ のコード実装・単体テスト作業そのものや、slide-deck-author の日常資料作成フロー内の内部検収（Phase 5.5）には使わない。
---

# Slide Visual Review（視覚デザイン評価スキル）

PowerPoint（`.pptx`）または PNG 画像化されたスライドを、CRAP 原則・可読性／配色／余白・視線誘導／図解最適化の 3 評価軸（12 チェック ID）で視覚評価し、裏取り済みの改善提案レポートを作成する。

---

## 1. 評価モード・対象スコープの判定と画像の準備

1. **評価モードと用途別スコープを決定する**（[references/design-rubric.md](references/design-rubric.md) §1 参照）:
   - **`production`（既定）**: 本番資料・提出用プレゼンテーション、または個別テンプレートの実用例（`examples/core_XX.json` 出力）の評価（文言・改行・オーファン・1 スライド 1 メッセージを含め全項目を厳格評価）。
   - **`template-stress`**: テンプレートの動作確認・ダミー文字充填デック（`artifacts/visual_check_deck.pptx`）の評価（機械カットされたダミー文字列起因の途中改行・オーファン・意味論を除外し、幾何・CRAP・コントラスト・余白・グラフ描画を評価）。
   - **用途別の対象スコープと手順**:
     - **`SlideMaster`・共通描画基盤（`core_base.py` / `core_charts.py`）変更後**: `artifacts/visual_check_deck.pptx` 全スライドを `--timeout 300` で PNG 化し、`template-stress` モードで評価する。
     - **個別テンプレート `CORE-XX` 追加・改修後**:
       1. `artifacts/visual_check_deck.pptx` を `--timeout 300` で PNG 化し、`examples/sample_deck.json` から該当テンプレート（`template_id` または `right_template_id`）に一致する画像ファイル名（`export_slides.py` のゼロ埋め桁数規則に一致）を抽出し、一致する `windows_images` 要素のみを `template-stress` モードで評価する。
          ```bash
          python -c "import json, pathlib; slides=json.loads(pathlib.Path('examples/sample_deck.json').read_text(encoding='utf-8'))['slides']; w=max(2,len(str(len(slides)))); print([f'slide_{i:0{w}d}.png' for i,s in enumerate(slides,1) if 'CORE-XX' in (s.get('template_id'), s.get('right_template_id'))])"
          ```
       2. `python -m slide_engine --input examples/core_XX.json --output output/core_XX.pptx` で実用例デックを出力・PNG 化し、`production` モードで評価する。
     - **人間手作業仕上げ後の完成 `.pptx`（`CORE-50` への図表貼付後・役員提出前等）**: 対象 `.pptx` 全スライドを `production` モードで評価する。**本スキルは読み取り専用の改善レポート出力に徹し、手作業済み `.pptx` を `.deck.json` から再生成して上書きすることを禁止する。**
2. **入力が `.pptx` の場合**:
   - ワークスペース内の正本スクリプト [../slide-deck-author/scripts/export_slides.py](../slide-deck-author/scripts/export_slides.py) を実行し、番号付き PNG へ書き出す。
     ```bash
     python .agents/skills/slide-deck-author/scripts/export_slides.py <対象.pptx> --out-dir output/qa/<名前> --width 1600 --timeout 300
     ```
     （WSL `.venv` 環境を使う場合は `wsl -- .venv/bin/python .agents/skills/slide-deck-author/scripts/export_slides.py ...`）
   - 終了コード契約を確認する：
     - `0`: 成功。出力 JSON の `windows_images`（Windows 上の `read_file` で読めるパス配列）と `slide_count` を取得する。
     - `1` / `3`: 入力ファイルや出力先ディレクトリのエラーをユーザーへ報告して停止する。
     - `2`: PowerPoint COM 未導入（`powerpoint_unavailable`）または障害・タイムアウト。**無言でスキップせず**、ユーザーへ PowerPoint で PNG 書き出しして画像フォルダを渡してもらうか、原因を報告して停止する。
   - **スクリプトが未配置の環境（本スキルを別リポジトリへ単体持ち出しした場合など）**: ユーザーに PowerPoint の「名前を付けて保存 → PNG」等で画像化したフォルダを用意してもらい、ステップ 3 へ進む。
3. **入力が既に PNG 等の画像群の場合**:
   - 対象画像パスをファイル名昇順で収集し、1 始まりのスライド番号と対応付ける。

---

## 2. 評価ルーブリックの読み込み

評価開始前に必ず [references/design-rubric.md](references/design-rubric.md) を読み込み、選択したモード（`production` / `template-stress`）、12 チェック ID、決定論的スコアリング規約（1〜5 点）、統一 JSON 出力スキーマを確認する。

---

## 3. 全スライドの視覚点検（バッチ分割）

1. **評価対象スライドが 10 枚以下の場合（部分抽出時は抽出枚数で判定）**:
   - 親エージェント自身で全枚の画像を `read_file` で開き、[references/design-rubric.md](references/design-rubric.md) §4 の統一 JSON スキーマに沿って採点・所見抽出を行う。
2. **評価対象スライドが 10 枚を超える場合**:
   - 読み取り専用の `research` サブエージェントを複数並列で起動し、**1 バッチ 8〜10 枚以内**（視覚的見落とし・スライド番号混同を防ぐため 11 枚以上を 1 バッチに詰め込まない）に分割して全枚数を漏れなく割り当てる。
   - 各サブエージェントへの指示に必ず以下を含める：
     - 適用モード（`production` または `template-stress`）
     - 担当スライドの `windows_images` パス一覧（メタ情報があれば併記）
     - [references/design-rubric.md](references/design-rubric.md) のパス
     - **全担当画像を必ず `read_file` で実際に開いて目視確認すること**（コードや JSON の探索・推測を禁止）
     - **出力は `design-rubric.md` §4 の統一 JSON オブジェクトのみ**（Markdown の自由記述は禁止）とし、`must` 発行前セルフチェックを必ず実施すること。

---

## 4. `must` 全件の親エージェント裏取りゲート（必須）

サブエージェントから返却された結果に `severity: "must"` が 1 件以上含まれる場合、**レポート統合へ進む前に、親エージェント自身が該当するすべての `slide_NN.png` を `read_file` で直接開いて目視確認する**（すでにそのターンで読んだ画像を除く）。

- **事実と一致する場合**: 確定 `must` として採用し、正確な位置・文字列・現象で根拠を整える。
- **サブエージェントの視覚誤認（偽陽性）またはモード除外対象の場合**: 明確な理由（例：「実画像では白文字で視認性は十分」「`template-stress` のダミー文字列由来」）を確認のうえ、`must` から**棄却**または `should` へ**格下げ**し、対応するスライド／軸スコアを決定論的規約に沿って再計算する。

---

## 5. レポート統合と出力

全バッチの確定済み JSON を機械的に集計し、以下の構成でレポートを作成する（10 枚超の場合は Markdown アーティファクトとして出力し、チャット上では要点とアーティファクトへのリンクを報告する）：

1. **全体サマリー**: 評価モード、対象総枚数、3 評価軸の平均スコア（`axis1` / `axis2` / `axis3` の算術平均）、`must` / `should` 件数、総合所見
2. **テンプレート／スライド別スコア一覧表**: 全対象を漏れなく掲載（算術平均スコア＋`must` 件数＋要約）
3. **最優先 `must` 指摘一覧（全件裏取り済み）**: `[Slide NN | Template]`・`check_id`・実画像に基づく `evidence`・`suggestion`
4. **主な `should` 改善テーマ（全体傾向・横串）** と **`good` 好事例**
5. **代表スライドの画像リンク**: 主要な優秀例・`must` 例のファイルリンク
