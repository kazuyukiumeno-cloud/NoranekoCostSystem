from __future__ import annotations

import re
import unicodedata

import pandas as pd


PRODUCT_ALIASES = {
    "NEWカクNB（バニラ）": "NEW角NB（バニラ）",
    "キュウニュウ": "牛乳",
    "パーチバター（ム）ヨツバ": "パーチバター（無塩）よつ葉",
    "ヨツバクリームチーズ": "よつ葉クリームチーズ",
    "ロングホイップトッピング": "ホイップトッピングM",
    "S)Pマスカルポーネ": "N)マスカルポーネ",
}


def normalize_text(value: object) -> str:
    if pd.isna(value):
        return ""
    text = unicodedata.normalize("NFKC", str(value)).strip()
    return re.sub(r"[\s　・･_\-／/（）()【】\[\]×x]", "", text).lower()


def normalize_supplier(value: object) -> str:
    if pd.isna(value):
        return "要確認"

    text = unicodedata.normalize("NFKC", str(value)).strip()

    if "アイスライン" in text:
        return "アイスライン"
    if "コスコ" in text or "カフェリコ" in text:
        return "カフェリコ"
    if "めいらく" in text or "名古屋製酪" in text:
        return "めいらく"

    return text.replace("株式会社 ", "").replace("株式会社", "").strip()


def normalize_product(value: object) -> str:
    if pd.isna(value):
        return ""
    text = unicodedata.normalize("NFKC", str(value)).strip()
    return PRODUCT_ALIASES.get(text, text)


def build_product_master(
    rows: pd.DataFrame,
    year: int,
    month: int,
) -> tuple[pd.DataFrame, pd.DataFrame]:
    df = rows.copy()

    for column in ["数量", "単価", "金額"]:
        df[column] = pd.to_numeric(df[column], errors="coerce")

    df["仕入先"] = df["仕入先"].map(normalize_supplier)
    df["商品名"] = df["商品名"].map(normalize_product)

    fill_price = (
        df["単価"].isna()
        & df["金額"].notna()
        & df["数量"].notna()
        & (df["数量"] != 0)
    )
    df.loc[fill_price, "単価"] = (
        df.loc[fill_price, "金額"]
        / df.loc[fill_price, "数量"]
    )

    df = df[df["商品名"].astype(str).str.strip() != ""].copy()

    df["比較キー"] = (
        df["仕入先"].map(normalize_text)
        + "|"
        + df["商品名"].map(normalize_text)
        + "|"
        + df["規格"].map(normalize_text)
    )

    master_rows: list[dict] = []
    duplicate_rows: list[dict] = []

    grouped = df.groupby(
        ["仕入先", "商品名", "規格", "単位", "比較キー"],
        dropna=False,
    )

    for index, (key, group) in enumerate(grouped, start=1):
        supplier, product, spec, unit, comparison_key = key

        quantity_sum = group["数量"].sum(min_count=1)
        amount_sum = group["金額"].sum(min_count=1)

        weighted = group[
            group["単価"].notna()
            & group["数量"].notna()
            & (group["数量"] > 0)
        ]

        if not weighted.empty and weighted["数量"].sum() > 0:
            base_price = (
                (weighted["単価"] * weighted["数量"]).sum()
                / weighted["数量"].sum()
            )
        else:
            base_price = group["単価"].median()

        status = (
            "要確認"
            if (group["確認状態"] == "要確認").any() or pd.isna(base_price)
            else "確定"
        )

        master_rows.append({
            "商品ID": f"{year}-{index:04d}",
            "年度": year,
            "月": month,
            "仕入先": supplier,
            "商品名": product,
            "規格": spec,
            "単位": unit,
            "基準単価": base_price,
            "最低単価": group["単価"].min(),
            "最高単価": group["単価"].max(),
            "明細件数": len(group),
            "総数量": quantity_sum,
            "仕入金額": amount_sum,
            "確認状態": status,
            "比較キー": comparison_key,
            "抽出元": " / ".join(
                sorted(group["抽出元"].dropna().astype(str).unique())
            ),
        })

        if len(group) > 1:
            duplicate_rows.append({
                "仕入先": supplier,
                "商品名": product,
                "規格": spec,
                "統合件数": len(group),
                "元明細": " / ".join(group["原文"].dropna().astype(str)),
                "統合後単価": base_price,
            })

    master = pd.DataFrame(master_rows)
    duplicate_log = pd.DataFrame(duplicate_rows)

    return master, duplicate_log
