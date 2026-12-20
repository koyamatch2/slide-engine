---
name: slide-deck-author
description: slide-engine MCP（slide-engine-mcp）で、メモ・議事録・PDF・CSV/Excel などの素材から社内標準デザインの PowerPoint（.pptx）資料を作る上流プレイブック。構成設計 → ユーザー承認 → テンプレート割当 → コンテンツくみ上げ → JSON 執筆 → audit_and_render で実枠監査・自律修正 → .pptx 出力までを扱う。「資料を作って」「スライド化して」「役員報告／提案書／進捗報告を作って」「このデータをパワポにして」などの依頼で使う。slide-engine のレンダラーやテンプレートの開発（render_core_*.py の改修）には使わない。
---

# Slide Deck Author（上流プレイブック）

素材（メモ・議事録・PDF・CSV/Excel 等）から構成を設計し、`slide-engine` MCP（`get_slide_catalog` → `get_template_contracts` → `audit_and_render`）で実枠監査と自律修正を経て `.pptx` を確定出力する。

> **SSOT 原則**: `rec_chars`・スキーマ・要素数上限などの数値契約は記憶や転記に頼らず、必ず `get_slide_catalog` / `get_template_contracts` / `audit_and_render` の返り値を正本として参照すること。
> **フェーズ別遅延ロード（先読み禁止）**: Phase 0〜2A は [references/problem-solving-wall.md](references/problem-solving-wall.md)、Phase 2B（および一括モード）は [references/storyline-recipes.md](references/storyline-recipes.md) を参照し、Phase 2 承認前に `get_slide_catalog`・[references/template-selection.md](references/template-selection.md)・[references/audit-loop.md](references/audit-loop.md)・[references/review-rubric.md](references/review-rubric.md) を先読みしない（Phase 0 で MCP 不在時の [references/setup-and-visual-qa.md](references/setup-and-visual-qa.md) 案内を除く）。

---

## 0. 前提チェック

開始時に `slide-engine` MCP の 3 ツール（`get_slide_catalog`, `get_template_contracts`, `audit_and_render`）が利用可能か確認する。
- **利用不可の場合**: [references/setup-and-visual-qa.md](references/setup-and-visual-qa.md) をユーザーへ案内して停止する。JSON を手書きして CLI 等で迂回生成してはならない。

---

## 1. フィールドの役割（最重要）

各スライドの共通フィールドと本文テキストは次の役割で書き分ける。

- **`title`**: スライド主題の簡潔なトピック（1行厳守）。結論を詰め込まない。
- **`lead`**: スライド単体の `So What?`（本文ファクトを束ねた結論＋定量根拠、2行以内）。本文データの単なる言い換え（要約不在）も、本文に根拠のない飛躍（`Why So?` 不成立）も禁止。
- **`takeaway`**: 下段の示唆・次アクション帯（2行以内）。`lead` の言い換えは禁止。`supports_takeaway=true` のテンプレート（左右分割時は両ペイン対応時）でのみ使用する。
- **`footnote`**: 出典・集計条件・注釈フッター（1行厳守）。
- **`notes`**: 発表者ノート（任意・複数段落 `\n` 可・最大 4,000 字）。スライド面にはピラミッドの骨格（結論と最小限のファクト）のみを置き、推論の前提・留保条件・算出根拠・仮説の検証条件はすべて `notes` へ逃がす（`rec_chars` 超過を防ぐため、スライド面に条件節を詰め込まない）。
- **本文・箇条書きの作法**:
  - スライド上の文字列フィールドは単一行扱い（`\n` は除去される）。段落や項目を分ける場合は配列要素を使う。
  - 箇条書き・比較本文・`takeaway` は原則 **`要点見出し：具体的事実・根拠`**（全角コロン `：` 区切り）で冒頭太字強調を活用する（比率・時刻のみ半角 `:`）。
  - 日本語は冗長な助詞・語尾を省き、体言止めまたは短い名詞句で端的に書く。

---

## 2. ワークフロー（9 ステップ）

### Phase 0: インテーク＆既存案件判定
- **既存案件の再開・改訂判定**: ① `output/<案件名>.story.md` のみ存在する（構成合意済み・未生成の）場合は、同ファイルを読み込んで **Phase 3 へ直行**する。② `output/<案件名>.deck.json` が既に存在する（出力後の修正・改訂の）場合は、`.story.md`（未作成の旧案件で骨格変更やストーリー検収を行う場合は補完作成）と共に読み込んで **§4（修正依頼・反復推敲）へ直行**する。
- **新規案件の作業**: 目的、対象読者、意思決定事項、**本資料が答える単一の「中心イシュー（`Q`）」**、枚数目安、機密区分（`cover` 用）を整理する。
- **空振り停止の防止**: 素材が既に渡されている場合は Phase 0 だけで停止せず、そのまま Phase 1 まで実行して初回応答で Phase 2A（または一括モードの Phase 2）を提示する（機密区分・日付等の軽微な未指定項目は仮置きし同応答末尾で確認）。Phase 0 単独での停止は素材未提示または目的完全不明で分析不能な場合のみ（最大 3 問）。
- **完了条件**: 目的・読者・意思決定事項・中心イシュー（1文）が言語化できていること。

### Phase 1: ファクト抽出とファクトギャップ特定
- **入力**: ローカルのメモ、議事録、PDF、CSV/Excel 等。
- **作業**: 素材から数値・事実を抜き出し、**出典つきのファクト表**（指標・値・時点・出典元）に整理する（CSV/Excel 等は必要に応じて Python 等で集計・検算）。併せて、**「手元ファクトで立証できること」と「根拠が不足している未検証仮説（ファクトギャップ）」を切り分ける**。整理結果は Phase 2 確定時に `output/<案件名>.story.md` へ保存する。
- **厳守**: 素材にない数値・因果を捏造しない。原因（`Why`）のデータが素材にない場合は勝手に真因を断定せず、「未検証仮説（要検証）」として `notes` へ明記するか検証計画（`How`）へ回す。仮置き数値も `notes` に「仮定」と明記し、Phase 6 で報告する。
- **完了条件**: ファクト表とファクトギャップ一覧が揃っていること。

### Phase 2: ピラミッド＆ストーリーライン設計（テンプレート未定）
- **入力**: 目的・中心イシュー＋ファクト表・ギャップ一覧。テンプレート ID はまだ確定しない。
- **モード分岐**:
  - **壁打ちモード（2 段階合意：`Phase 2A` → `Phase 2B`）**: 結論 `A` や訴求軸が未確定、提案・戦略系で複数の切り口が成立、または結論を左右するファクトギャップがある場合。
    - **`Phase 2A`（骨格・切り口壁打ち）**: [references/problem-solving-wall.md](references/problem-solving-wall.md) のみ参照し、構成表はまだ出さず ①`SCQA`（案）、②頂点 `A`＋`Key Line` 切り口案（成立時のみ 2 案比較、1 筋のみなら当て馬を捏造せず 1 案）、③決裁者の想定反論とファクトギャップを短く提示して方向性を合意する（ユーザーが「案 1 でそのまま出力まで進めて」と明示した場合は `Phase 2B` の承認停止のみ省略し、[references/storyline-recipes.md](references/storyline-recipes.md) に基づく構成表設計・`.story.md` 保存は実行して Phase 3 へ進み、構成表は Phase 6 へ含める）。
    - **`Phase 2B`（スライド構成表の合意）**: [references/storyline-recipes.md](references/storyline-recipes.md) を参照し、合意した軸をトップダウン変換して `cover` → `section` → `body` の章構造と **8 列構成表**（`No | 章 | 親Key Line | 役割・順序(総括/Where・Why・How/構造・重要度) | title | lead（So What?） | 本文ファクト要約（Why So?） | 論理・データ型（並列MECE/直列/並行/2者対比/多軸表/2軸象限/KPI/離散比較・推移・2軸連動・内訳実数・構成比/示唆）`）を提示し、ユーザー承認を得る（8 列厳守・列追加禁止）。
  - **一括モード（1 段階合意）**: ユーザーが結論 `A`・構成方針を指定済み、または定型報告で切り口が一意に定まる場合は、[references/storyline-recipes.md](references/storyline-recipes.md) に従い `SCQA ＋ Key Line（横の論理順序つき）＋ 8 列構成表`（＋主要ファクトギャップ注記）を一括提示して承認を得る（「おまかせ」明言時のみ省略可。その場合も構成表は Phase 6 へ含める）。
- **永続化（正本保存）**: 構成確定時に、[references/storyline-recipes.md](references/storyline-recipes.md) §4 の 4 セクション形式で `output/<案件名>.story.md` を保存する（却下案・言い訳記載禁止）。
- **完了条件**: 承認済みピラミッド＆構成表が確定し、`output/<案件名>.story.md` が保存されていること。

### Phase 3: テンプレート割当
- **入力**: 承認済み構成表。
- **作業**: `get_slide_catalog()` を呼び出し、[references/template-selection.md](references/template-selection.md) の **4 ステップ（定性論理分岐 → チャート尺度・ハード棄却 → 非ネイティブ図解射影 → 単体/Split 2 型判定）** に従って各スライドの `template_id` と（必要なら）`split_ratio`・`right_template_id` を確定する。
- **完了条件**: 全スライドに論理・データ尺度と矛盾しないテンプレートと分割構成が割り当てられていること。

### Phase 4: コンテンツくみ上げ（箱割り設計）
- **入力**: テンプレート割当済み構成表＋ファクト表。
- **作業**: `get_template_contracts(template_ids)` を採用分だけ呼び（上限 10 件/回・超過時は分割呼出）、仕様（`payload_schema`・`limits`・固有規律・`chart_prompt_rules`）を取得した上で、**Phase 2 の位置づけ（親 `Key Line`・前後バトン）をフィルタにして**中身をくみ上げる。
  1. **前後バトン整合と枝葉削除**: 次スライドとの接続に必要な論点・用語・切り口軸を統一し、枝葉ファクトは `notes` へ回す。
  2. **定量データ整形**: 単位スケーリング（括弧なし）、小数桁統一、非時系列データの降順ソート、主役系列位置（`CORE-34` 先頭 `0`、`CORE-35` 両端）、`highlight_*`・`data_label_mode` を確定する。
  3. **定性構造の箱割り**: 表・2×2・並列柱やステップの見出し粒度と MECE 切り口を揃え、`rec_chars` の **7〜8 割程度**・`要点見出し：具体的事実` 形式で練る。
  4. **スライド内重複排除と `notes` 仕分け**: `lead`・左右ペイン・`takeaway` で役割分担し、算出前提・留保条件・口頭補足は `notes` へ逃がす。
- **例外確認**: ここは停止せず Phase 4.5 へ進む（ファクト不足で埋まらない、器の制約で構成変更が必要、またはユーザーが事前原稿確認を指定した場合のみ確認）。
- **完了条件**: 全スライドの箱割り・数値整形・前後接続・`notes` 仕分けが確定していること。

### Phase 4.5: JSON 執筆（シリアライズ）
- **作業**: スキーマ準拠のデッキ JSON を構築し、`output/<案件名>.deck.json` に保存する。
- **完了条件**: 全スライドがスキーマ準拠の JSON として構築・保存されていること。

### Phase 5: 実枠監査と出力
- **作業**: `audit_and_render(deck, output_path="<案件名>.pptx")` を実行し、[references/audit-loop.md](references/audit-loop.md) の手順で **最大 3 往復** で収束させて `.pptx` を確定出力する。構成変更（スライド分割・統合・順序変更）が生じた場合は、前後バトン再点検と併せて `output/<案件名>.story.md` の骨格マップも同期更新する。
- **完了条件**: `rendered: true` と `output_path` が返ること（3 往復で収束しない場合はユーザー確認）。

### Phase 5.5: 視覚・ストーリー検収（最大 2 周）
- **入力**: `output/<案件名>.pptx`、`output/<案件名>.deck.json`、`output/<案件名>.story.md`（Phase 0 要件・Phase 1 ファクト表＆ギャップ・Phase 2 承認済みピラミッド正本）。
- **作業**:
  1. `scripts/export_slides.py` を実行し全スライドを PNG 書き出し（[references/setup-and-visual-qa.md](references/setup-and-visual-qa.md)）。Windows ホスト上の `read_file` には `windows_images` を使用。**終了コード `2` かつ `event: "powerpoint_unavailable"` のみ**視覚検収をスキップしてストーリー検収のみ実施し Phase 6 で報告する（その他のエラーは原因確認・再実行または報告）。
  2. 自己採点禁止。親エージェントは [references/review-rubric.md](references/review-rubric.md) を先読みせず、独立した読み取り専用サブエージェント（`research`）を **2 並列** で起動して各担当に同ファイルを読ませ、補足や言い訳は渡さず、**指定成果物以外の `output/`・`examples/` 探索を明示禁止した上で**規定 JSON で報告させる。
     - **Visual Reviewer**: PNG 画像群（`windows_images`）と `VIS-01`〜`VIS-04` のみ（`.deck.json`・`.story.md` は渡さず探索も禁止）。
     - **Story Reviewer**: `output/<案件名>.story.md`、`output/<案件名>.deck.json`、`STR-01`〜`STR-07` のみ（PNG は渡さず指定外探索も禁止）。
  3. 1 周目で `severity: "must"` が返った場合、再出力前に親エージェント自身が該当 `slide_NN.png` / `.deck.json` で客観的事実を裏取りし、明確な誤認（偽陽性）は棄却する。確定 `must` が 1 件以上残れば `output/<案件名>.deck.json`（必要時は `.story.md` も同期）を修正し、**Phase 5 へ戻り再出力・再検収（2 周目）** を行う。
  4. 検収実行は **最大 2 周** とし、確定 `must` が 0 件になった時点（`should` のみ残存含む）または 2 周目終了時点で Phase 6 へ進む（2 周目で `must` が残存しても 3 周目には入らず、`should` 残存と併せて Phase 6 で報告する）。
- **完了条件**: 確定 `must` 指摘が解消されていること（または 2 周完了時点で残存指摘が整理されていること）。

### Phase 6: 最終報告
1. 出力 `.pptx`・保存した `.deck.json`・`.story.md` の各ファイルパス
2. スライド一覧（スライド番号・`title`・採用 `template_id`）
3. 置いた仮定・要確認事項（あれば）
4. 残った Tier 2 警告（ユーザー同意のもと `allow_tier2_warnings=true` 使用時）
5. 視覚・ストーリー検収結果（実施周回数・解消 `must`・残存 `should`/2 周後 `must`・視覚スキップ理由）
6. `CORE-50` ガイド枠の仕上げ案内（採用時）：ウォーターフォール採用時は同梱ひな形 `.agents/skills/slide-deck-author/assets/waterfall_bridge_template.xlsx` の該当シート（単体全幅＝`1_単体全幅_100%`／`60:40`・`40:60` 広幅＝`2_分割広幅_60%`／`50:50`＝`3_分割半幅_50%`、`takeaway` 併用時は `使い方・寸法早見表` シート参照）と期首・増減・期末の数値表・単位を提示する。手作業貼付や PowerPoint 微調整後の仕上げ確認が必要な場合は、任意で `slide-visual-review` スキルを案内する。

---

## 3. 構造ルールの要点

詳細は `get_slide_catalog()` の `writing_principles` を正本とする。代表ルール：
- `renders_header=false` のテンプレート（表紙・章扉等）では `title` / `lead` / `footnote` / `takeaway` を指定しない（`notes` は全テンプレート可）。
- 単体スライドでは `split_ratio` を指定しない。
- 左右分割時は `right_template_id` と `right_payload` をペア指定し、40% 狭幅には `supports_narrow_pane=true` のみ配置する。
- `takeaway` は `supports_takeaway=true`（左右分割時は両ペイン対応時）のみ指定する。

---

## 4. 修正依頼・反復推敲への対応（緩急分離）

1. **正本読み込みと SSOT 同期**: 出力後の修正依頼ではゼロから作り直さず、保存済みの `output/<案件名>.deck.json` と `output/<案件名>.story.md`（未作成の旧案件で骨格変更やストーリー検収を伴う場合は補完作成）を読み込む。
   - **局所修正**（文言・表現・単一スライドのテンプレート/図表調整）: `.deck.json` のみ更新する（テンプレート変更時は `get_template_contracts` を再取得）。
   - **骨格・構成変更**（`A`・`Key Line`・章構成・スライド増減/順序変更・事実前提変更）: `.story.md` も同期更新する（骨格自体の再検討なら Phase 2A/2B 相当の合意を挟む）。
2. **高速ドラフト更新（推敲途中）**:
   - 対話しながらの試行・部分修正中は **Phase 5（`audit_and_render`）のみで即座に `.pptx` を再出力**し、テンポを優先する。
   - 応答末尾に必ず **「※高速ドラフト更新（実枠・Lint 監査済み／Phase 5.5 視覚・ストーリー検収は未実施）。修正が一巡したら『仕上げ検収』と指示してください」** と明記する（チャート追加・変更や分割比率変更時は視覚検収を積極推奨する）。
3. **最終検収（Phase 5.5 必須ゲート）**: ① 初回フル生成時、② `.story.md` の骨格（`A`・`Key Line`）を組み替えた大改訂完了時、③ ユーザーが確定・仕上げ検収を指示した時は、必ず Phase 5.5（全枚 PNG ＋ 2 並列独立レビュー）を実行する。

---

## 5. 禁止事項

- 素材にない数値・事実・因果、および切り口比較のために「現象の裏返し施策」等の当て馬案を捏造すること。
- 真因（`Why`）の特定なしに悪化現象を裏返しただけの施策を提案すること、およびどの `Key Line` にも属さない遊離スライドを本編に混ぜること。
- Phase 2 の構成承認をスキップして JSON 執筆・生成へ進むこと（「おまかせ」明言時を除く）。
- ユーザーの明示的同意なしに `allow_tier2_warnings=true` を使って出力すること。
- `rec_chars` や制約値をツール確認せず推測で決めること。
- 初回生成・骨格再編・最終確定時に Phase 5.5 を省略すること、および未実施時に自己採点で検収完了を装うこと。
- `src/`、`tests/`、および `.agents/` 配下のスキル・スクリプト・テスト・ひな形自身を改変すること。
