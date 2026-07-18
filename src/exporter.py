from __future__ import annotations

from io import BytesIO

import pandas as pd


def export_excel(
    master: pd.DataFrame,
    raw_rows: pd.DataFrame,
    duplicate_log: pd.DataFrame,
    audit: pd.DataFrame,
    year: int,
    month: int,
) -> bytes:
    output = BytesIO()

    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        master.to_excel(writer, sheet_name="商品マスター", index=False)
        raw_rows.to_excel(writer, sheet_name="抽出明細", index=False)
        duplicate_log.to_excel(writer, sheet_name="重複統合履歴", index=False)
        audit.to_excel(writer, sheet_name="抽出監査", index=False)

        supplier_summary = master.groupby("仕入先", dropna=False).agg(
            商品数=("商品名", "count"),
            総数量=("総数量", "sum"),
            仕入金額=("仕入金額", "sum"),
            要確認商品数=("確認状態", lambda values: (values == "要確認").sum()),
        ).reset_index()

        supplier_summary.to_excel(
            writer,
            sheet_name="仕入先別集計",
            index=False,
        )

        rules = pd.DataFrame([
            ["仕入先", "コスコ", "カフェリコ"],
            ["仕入先", "株式会社アイスライン", "アイスライン"],
            ["商品名", "キュウニュウ", "牛乳"],
            ["単価", "伝票記載単価", "最優先"],
            ["単価", "金額÷数量", "単価欠損時のみ"],
            ["重複", "仕入先＋商品名＋規格", "同一キーを統合"],
        ], columns=["区分", "元表記・条件", "統一後・処理"])

        rules.to_excel(writer, sheet_name="統一ルール", index=False)

        workbook = writer.book
        header = workbook.add_format({
            "bold": True,
            "bg_color": "#1F4E78",
            "font_color": "white",
            "border": 1,
        })
        money = workbook.add_format({"num_format": "#,##0.00"})

        frames = {
            "商品マスター": master,
            "抽出明細": raw_rows,
            "重複統合履歴": duplicate_log,
            "抽出監査": audit,
            "仕入先別集計": supplier_summary,
            "統一ルール": rules,
        }

        for sheet_name, frame in frames.items():
            worksheet = writer.sheets[sheet_name]
            worksheet.freeze_panes(1, 0)

            if frame.shape[1] > 0:
                worksheet.autofilter(
                    0,
                    0,
                    max(len(frame), 1),
                    frame.shape[1] - 1,
                )

            for column_index, column_name in enumerate(frame.columns):
                worksheet.write(0, column_index, column_name, header)
                width = min(max(len(str(column_name)) + 4, 12), 40)
                worksheet.set_column(column_index, column_index, width)

        writer.sheets["商品マスター"].set_column("H:J", 13, money)
        writer.sheets["商品マスター"].set_column("L:M", 13, money)

    output.seek(0)
    return output.getvalue()
