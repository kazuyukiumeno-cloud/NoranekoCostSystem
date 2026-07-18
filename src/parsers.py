from __future__ import annotations

import re
import unicodedata
from typing import Any


SUPPLIER_RULES = {
    "栄屋": ["栄屋", "サカエヤ"],
    "アイスライン": ["アイスライン", "ICE LINE"],
    "めいらく": ["めいらく", "名古屋製酪", "スジャータ"],
    "ダスキン": ["ダスキン"],
    "カフェリコ": ["カフェリコ", "コスコ"],
    "森のマルシェ": ["森のマルシェ"],
    "まるほ食品": ["まるほ食品", "丸保食品"],
    "西原商会": ["西原商会"],
    "浜田青果": ["浜田青果"],
    "有限会社ぐんぐん": ["ぐんぐん"],
}


def _nfkc(value: str) -> str:
    return unicodedata.normalize("NFKC", value or "").strip()


def detect_supplier(text: str, filename: str) -> str:
    target = _nfkc(f"{filename}\n{text}")
    for canonical, aliases in SUPPLIER_RULES.items():
        if any(alias.lower() in target.lower() for alias in aliases):
            return canonical
    return "要確認"


def _to_number(value: str) -> float | None:
    text = _nfkc(value)
    text = re.sub(r"[,，￥¥円\s]", "", text)
    text = text.replace("▲", "-").replace("△", "-")
    match = re.search(r"-?\d+(?:\.\d+)?", text)
    if not match:
        return None
    try:
        return float(match.group())
    except ValueError:
        return None


def _extract_numbers(text: str) -> list[float]:
    numbers: list[float] = []
    for token in re.findall(r"-?\d[\d,]*(?:\.\d+)?", _nfkc(text)):
        value = _to_number(token)
        if value is not None:
            numbers.append(value)
    return numbers


def _looks_like_product(text: str) -> bool:
    if len(text) < 2:
        return False

    banned = [
        "請求書", "納品書", "合計", "小計", "消費税", "税込", "税抜",
        "御中", "株式会社", "電話", "TEL", "FAX", "住所", "ページ",
        "伝票番号", "年月日", "お買上", "入金", "繰越", "請求額",
    ]
    return not any(word.lower() in text.lower() for word in banned)


def _clean_product_text(text: str) -> str:
    cleaned = re.sub(r"-?\d[\d,]*(?:\.\d+)?", " ", text)
    cleaned = re.sub(r"\s+", " ", cleaned)
    return cleaned.strip(" -:：")


def parse_lines_to_rows(
    lines: list[str],
    supplier: str,
    year: int,
    month: int,
    source: str,
    page_no: int,
) -> list[dict[str, Any]]:
    output: list[dict[str, Any]] = []

    for index, original_line in enumerate(lines):
        line = _nfkc(original_line)
        if not _looks_like_product(line):
            continue

        numbers = _extract_numbers(line)

        if len(numbers) >= 2:
            product = _clean_product_text(line)
            if not _looks_like_product(product):
                continue

            quantity = numbers[-3] if len(numbers) >= 3 else None
            unit_price = numbers[-2]
            amount = numbers[-1]

            output.append({
                "年度": year,
                "月": month,
                "仕入先": supplier,
                "店舗": None,
                "商品名": product,
                "規格": None,
                "単位": None,
                "数量": quantity,
                "単価": unit_price,
                "金額": amount,
                "確認状態": "要確認",
                "抽出元": source,
                "ページ": page_no,
                "原文": line,
            })
            continue

        following = " ".join(lines[index + 1:index + 3])
        following_numbers = _extract_numbers(following)

        if not numbers and len(following_numbers) >= 2:
            quantity = following_numbers[-3] if len(following_numbers) >= 3 else None
            unit_price = following_numbers[-2]
            amount = following_numbers[-1]

            output.append({
                "年度": year,
                "月": month,
                "仕入先": supplier,
                "店舗": None,
                "商品名": line,
                "規格": None,
                "単位": None,
                "数量": quantity,
                "単価": unit_price,
                "金額": amount,
                "確認状態": "要確認",
                "抽出元": source,
                "ページ": page_no,
                "原文": f"{line} | {following}",
            })

    return output
