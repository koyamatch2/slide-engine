"""Generate an inspection PowerPoint presentation for visual audit of tight boundaries."""

from __future__ import annotations

from pathlib import Path

from slide_engine.controller import generate_presentation
from slide_engine.models import PresentationDeck


def main() -> None:
    slides_data = [
        # Slide 1: Extreme Split (CORE-10 + CORE-80 @ 0.3)
        {
            "template_id": "CORE-80",
            "title": "極限スプリット検証: CORE-80 (0.3) + CORE-10 (0.7)",
            "lead_text": "狭小ウォーターフォールラベル（+120億円）とテーブルセルの境界検証。",
            "payload": {
                "unit": "億円",
                "steps": [
                    {"label": "前期実績", "value": 500.0, "is_total": True},
                    {"label": "既存伸長", "value": 120.0, "is_total": False},
                    {"label": "新規開拓", "value": 80.0, "is_total": False},
                    {"label": "投資原価", "value": -50.0, "is_total": False},
                    {"label": "当期目標", "value": 650.0, "is_total": True},
                ],
            },
            "right_template_id": "CORE-10",
            "right_payload": {
                "headers": [f"指標 {c}" for c in range(1, 5)],
                "rows": [[f"データ {r}-{c}" for c in range(1, 5)] for r in range(1, 8)],
                "highlight_row_index": 0,
            },
            "split_ratio": 0.30,
        },
        # Slide 2: CORE-40 saturated axis labels and quadrants
        {
            "template_id": "CORE-40",
            "title": "CORE-40 最大文字数飽和検証（軸ラベル・カード内寸）",
            "lead_text": "両端矢印つきの長文軸ラベルおよび各象限カードの垂直余白検証。",
            "payload": {
                "x_axis_label": "業務定着コスト・移行難易度（低 〜 高）",
                "y_axis_label": "事業変革インパクト・期待収益（小 〜 大）",
                "top_left": {
                    "title": "クイックウィン領域",
                    "badge": "P1-FAST",
                    "description": "即効性の高い改善施策を早期展開し、成功体験を組織全体へ波及させる重点施策群。",
                },
                "top_right": {
                    "title": "戦略的トランスフォーメーション領域",
                    "badge": "P0-CORE",
                    "description": "全社業務基盤の抜本刷新を伴う長期重点投資。リソースを最優先配分して完遂を図る。",
                },
                "bottom_left": {
                    "title": "現状維持・効率化領域",
                    "badge": "P3-BASE",
                    "description": "定常運用の自動化および外注見直しによる漸進的なコスト低減を推進する。",
                },
                "bottom_right": {
                    "title": "慎重検討領域",
                    "badge": "P2-HOLD",
                    "description": "投資対効果の不確実性が高く、市場環境の推移を見極めた上で段階的に意思決定する。",
                },
            },
        },
        # Slide 3: CORE-70 Dual Column saturated
        {
            "template_id": "CORE-70",
            "title": "CORE-70 左右比較（As-Is vs To-Be 最大密度）",
            "lead_text": "6項目の長文バレットポイントにおける行間固定と垂直内寸の検証。",
            "payload": {
                "left_column": {
                    "header": "現状の課題構造 (As-Is)",
                    "sub_header": "サイロ化されたレガシーアーキテクチャ",
                    "points": [
                        "各部門ごとに個別最適化されたデータベースが乱立し、全社横断のデータ連携が困難。",
                        "手動によるデータ突合およびExcel集計に多大な工数を要し、月次決算が遅延。",
                        "システムの老朽化に伴い保守運用コストが高止まりし、新規投資余力を圧迫。",
                        "障害発生時の原因究明が属人化しており、復旧までの平均所要時間（MTTR）が長期化。",
                        "セキュリティポリシーの適用状況が不均一であり、監査対応コストが増大。",
                        "API連携基盤の欠如により、外部クラウドサービスやSaaSとの迅速な接続が制限。",
                    ],
                },
                "right_column": {
                    "header": "目指すべき将来像 (To-Be)",
                    "sub_header": "モダン・イベント駆動型データメッシュ基盤",
                    "points": [
                        "統合データレイクハウスにより、リアルタイムでの全社データ集約と民主化を実現。",
                        "自動化パイプラインによるデータクレンジングと即時可視化で、経営判断を迅速化。",
                        "クラウドネイティブ移行によりインフラ運用コストを35%削減し、戦略投資へシフト。",
                        "オブザーバビリティの確立により障害予兆を自動検知し、MTTRを70%短縮。",
                        "一元的なガバナンスとゼロトラスト原則の徹底により、強固な統制と安全性を両立。",
                        "標準化されたREST/gRPC APIにより、新規ビジネス要件への俊敏な追従を可能化。",
                    ],
                    "is_highlighted": True,
                },
            },
        },
        # Slide 4: 80-character maximum title test (CORE-01)
        {
            "template_id": "CORE-01",
            "title": "大規模な基幹システム刷新における段階的移行アプローチとリスク緩和策に関する包括的実行ロードマップの策定について（文字数上限80字の極限境界検証スライド）",
            "lead_text": "タイトルが最大80文字に達した際のフォント自動縮小と行送り固定（spcPts）の視覚的検証。",
            "payload": {
                "title": "大規模な基幹システム刷新における段階的移行アプローチとリスク緩和策に関する包括的実行ロードマップの策定について（文字数上限80字の極限境界検証スライド）",
                "subtitle": "2026年度〜2028年度 中期経営計画における基幹系データベースとデータレイクハウスの完全統合アーキテクチャ設計書",
                "presenter": "デジタル変革推進本部 エンタープライズアーキテクチャグループ",
                "date_str": "2026年11月1日 (最終版)",
            },
        },
    ]

    deck = PresentationDeck.model_validate({"theme_name": "corporate_blue", "slides": slides_data})
    prs, summary = generate_presentation(deck)

    out_dir = Path("artifacts")
    out_dir.mkdir(exist_ok=True)
    out_path = out_dir / "inspection_deck.pptx"
    prs.save(str(out_path))

    print(f"Generated visual inspection deck: {out_path.resolve()}")
    print(f"Summary: total={summary['total_slides']}, rendered={summary['rendered_slides']}, fallback={summary['fallback_slides']}")


if __name__ == "__main__":
    main()
