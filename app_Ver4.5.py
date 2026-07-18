from __future__ import annotations

import re
import unicodedata
from io import BytesIO
from pathlib import Path

import pandas as pd
import plotly.express as px
import streamlit as st
from rapidfuzz import fuzz, process

st.set_page_config(page_title="ノラネコ原価分析 Ver4.5", page_icon="🐈", layout="wide")
st.title("🐈 ノラネコ原価分析システム Ver4.5")
st.caption("前年同月比較・商品名統合・仕入先分析・Excel出力")

ALIASES = {
    "NEWカクNB（バニラ）": "NEW角NB（バニラ）",
    "キュウニュウ": "牛乳",
    "パーチバター（ム）ヨツバ": "パーチバター（無塩）よつ葉",
    "ヨツバクリームチーズ": "よつ葉クリームチーズ",
    "ロングホイップトッピング": "ホイップトッピングM",
    "S)Pマスカルポーネ": "N)マスカルポーネ",
}
COLUMN_ALIASES = {
    "仕入先": [
        "仕入先", "仕入先名", "業者", "業者名", "取引先", "取引先名",
        "購入先", "購入先名", "基準業者", "メーカー", "ベンダー"
    ],
    "商品名": [
        "商品名", "品名", "商品", "正式商品名", "摘要", "明細名",
        "品目", "品目名", "商品名称", "品名・規格"
    ],
    "規格": [
        "規格", "容量", "サイズ", "荷姿", "入数", "商品規格",
        "規格・容量", "容量・規格"
    ],
    "単位": ["単位", "単位名", "数量単位"],
    "単価": [
        "単価", "仕入単価", "平均単価", "価格", "納入単価",
        "税抜単価", "本体単価", "原単価", "購入単価", "商品単価",
        "伝票単価", "売単価", "単価(円)", "単価（円）", "単価円"
    ],
    "数量": [
        "数量", "総数量", "数量合計", "仕入数量", "入荷数量",
        "個数", "本数", "ケース数", "数", "qty"
    ],
    "金額": [
        "金額", "仕入金額", "合計金額", "税抜金額", "本体金額",
        "明細金額", "購入金額", "金額(円)", "金額（円）", "金額円"
    ],
}

def normalize_text(value: object) -> str:
    if pd.isna(value):
        return ""
    text = unicodedata.normalize("NFKC", str(value)).strip()
    for old, new in {"ヨツバ":"よつ葉", "カク":"角", "キュウニュウ":"牛乳", "（ム）":"（無塩）"}.items():
        text = text.replace(old, new)
    return re.sub(r"[\s　・･_\-／/（）()【】\[\]×x]", "", text).lower()

def normalize_supplier(value: object) -> str:
    """仕入先名の表記揺れを吸収して比較用キーを作成する。"""
    if pd.isna(value):
        return ""

    text = unicodedata.normalize("NFKC", str(value)).strip().lower()

    # 法人格・記号・空白など、比較に不要な表記を除去
    replacements = {
        "株式会社": "",
        "有限会社": "",
        "合同会社": "",
        "合資会社": "",
        "(株)": "",
        "㈱": "",
        "(有)": "",
        "㈲": "",
        "（株）": "",
        "（有）": "",
    }
    for old, new in replacements.items():
        text = text.replace(old, new)

    text = re.sub(r"[\s　・･_\-／/（）()【】\[\].,，。]", "", text)

    # 主要仕入先の別名・支店名・会社正式名を共通化
    canonical_rules = [
        (("まるほ食品", "丸保食品"), "まるほ食品"),
        (("名古屋製酪", "スジャータめいらく", "めいらく"), "めいらく"),
        (("ダスキン",), "ダスキン"),
        (("栄屋",), "栄屋"),
        (("アイスライン",), "アイスライン"),
        (("森のマルシェ", "森のまるしぇ"), "森のマルシェ"),
    ]
    for aliases, canonical in canonical_rules:
        if any(alias.lower() in text for alias in aliases):
            return canonical

    # 営業所・支店名が末尾に付く一般的なケースを吸収
    text = re.sub(r"(岡山|倉敷|福山|広島|大阪|東京)?(営業所|支店|センター|事業所)$", "", text)
    return text

def normalize_column_name(value: object) -> str:
    if pd.isna(value):
        return ""
    text = unicodedata.normalize("NFKC", str(value))
    text = text.replace("\n", "").replace("\r", "")
    return re.sub(r"[\s　・･_\-／/（）()【】\[\].,，。:：]", "", text).lower()


def parse_number(value: object):
    """円記号、カンマ、全角数字、括弧負数などを含む数値を安全に変換する。"""
    if pd.isna(value):
        return None
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return float(value)

    text = unicodedata.normalize("NFKC", str(value)).strip()
    if not text or text.lower() in {"nan", "none", "-", "―", "ー"}:
        return None

    negative = text.startswith("(") and text.endswith(")")
    text = re.sub(r"[,\s　￥¥円@＠]", "", text)
    text = text.replace("▲", "-").replace("△", "-")
    text = re.sub(r"[^0-9.\-]", "", text)

    if text in {"", "-", ".", "-."}:
        return None
    try:
        number = float(text)
        return -abs(number) if negative else number
    except ValueError:
        return None


def match_column(columns, candidates):
    candidate_keys = {normalize_column_name(c) for c in candidates}
    for col in columns:
        if normalize_column_name(col) in candidate_keys:
            return col

    # 完全一致しない場合は「税抜単価(円)」などの部分一致も許可
    for col in columns:
        key = normalize_column_name(col)
        if any(candidate and candidate in key for candidate in candidate_keys):
            return col
    return None


def header_score(values) -> int:
    keys = [normalize_column_name(v) for v in values]
    score = 0
    for target, aliases in COLUMN_ALIASES.items():
        alias_keys = {normalize_column_name(a) for a in aliases}
        if any(any(alias == key or alias in key for alias in alias_keys) for key in keys):
            score += 3 if target in {"商品名", "単価", "金額", "数量"} else 1
    return score


def load_table(uploaded) -> pd.DataFrame:
    name = uploaded.name.lower()

    if name.endswith(".csv"):
        last_error = None
        for encoding in ("utf-8-sig", "cp932", "shift_jis"):
            try:
                uploaded.seek(0)
                return pd.read_csv(uploaded, encoding=encoding)
            except (UnicodeDecodeError, pd.errors.ParserError) as exc:
                last_error = exc
        raise ValueError(f"CSVを読み込めませんでした: {last_error}")

    if name.endswith((".xlsx", ".xlsm")):
        uploaded.seek(0)
        book = pd.ExcelFile(uploaded)
        candidates = []

        for sheet in book.sheet_names:
            uploaded.seek(0)
            raw = pd.read_excel(uploaded, sheet_name=sheet, header=None)
            if raw.empty:
                continue

            best_row, best_score = 0, -1
            for i in range(min(30, len(raw))):
                score = header_score(raw.iloc[i].tolist())
                if score > best_score:
                    best_row, best_score = i, score

            # 商品名と、単価または金額・数量が見つかるシートを優先
            if best_score >= 6:
                preferred_bonus = 5 if any(
                    key in sheet for key in ["商品マスター", "アップロード", "商品単価", "仕入台帳", "明細"]
                ) else 0
                candidates.append((best_score + preferred_bonus, sheet, best_row))

        if not candidates:
            raise ValueError(
                "商品名・単価・数量・金額の見出しを認識できるシートがありません。"
                "見出し行を確認してください。"
            )

        _, sheet, header_row = max(candidates, key=lambda x: x[0])
        uploaded.seek(0)
        df = pd.read_excel(uploaded, sheet_name=sheet, header=header_row)
        df.attrs["読込シート"] = sheet
        df.attrs["見出し行"] = header_row + 1
        return df

    raise ValueError("ExcelまたはCSVを選択してください。PDFの画像読取はOCR設定後に対応します。")

def standardize(df: pd.DataFrame, year: int) -> pd.DataFrame:
    raw = df.copy()
    source_sheet = raw.attrs.get("読込シート", "")
    header_row = raw.attrs.get("見出し行", "")

    # 入力側に同名列や、複数列が同じ標準名へ対応するケースがあるため、
    # renameではなく、採用する元列を1列ずつ明示して新しいDataFrameを作る。
    detected = {}
    selected_columns = {}
    used_source_columns = set()

    for target, candidates in COLUMN_ALIASES.items():
        col = match_column(raw.columns, candidates)
        if col is not None and col not in used_source_columns:
            selected_columns[target] = col
            detected[target] = str(col)
            used_source_columns.add(col)

    missing_base = [c for c in ["仕入先", "商品名"] if c not in selected_columns]
    if missing_base:
        raise ValueError(f"{year}年データに必要な列がありません: {', '.join(missing_base)}")

    # 単価がなくても、金額÷数量で補完できる場合は許可
    if "単価" not in selected_columns and not {"数量", "金額"}.issubset(selected_columns):
        raise ValueError(
            f"{year}年データに単価列がなく、金額÷数量でも補完できません。"
            f" 認識した列: {detected}"
        )

    standardized = pd.DataFrame(index=raw.index)
    for target in ["仕入先", "商品名", "規格", "単位", "単価", "数量", "金額"]:
        source_col = selected_columns.get(target)
        if source_col is None:
            standardized[target] = None
        else:
            source_data = raw.loc[:, source_col]
            # 同名列が複数あるとDataFrameで返るため、左端の1列だけ採用する。
            if isinstance(source_data, pd.DataFrame):
                source_data = source_data.iloc[:, 0]
            standardized[target] = source_data.to_numpy()

    df = standardized
    df["元行番号"] = range(1, len(df) + 1)

    df["仕入先"] = df["仕入先"].astype(str).str.strip()
    df["照合仕入先"] = df["仕入先"].map(normalize_supplier)
    df["商品名"] = df["商品名"].astype(str).str.strip()
    df["正式商品名"] = df["商品名"].replace(ALIASES)

    df["元単価"] = df["単価"]
    df["元数量"] = df["数量"]
    df["元金額"] = df["金額"]

    for col in ["単価", "数量", "金額"]:
        df[col] = df[col].map(parse_number)

    df["計算単価"] = pd.to_numeric(
        df.apply(
            lambda r: r["金額"] / r["数量"]
            if pd.notna(r["金額"]) and pd.notna(r["数量"]) and r["数量"] not in (0, 0.0)
            else float("nan"),
            axis=1,
        ),
        errors="coerce",
    ).astype("float64")

    # 伝票に記載された単価を最優先。単価欠損時のみ金額÷数量で補完する。
    df["採用単価"] = pd.to_numeric(df["単価"], errors="coerce").astype("float64")
    missing_price = df["採用単価"].isna() | (df["採用単価"] <= 0)

    # pandas最新版では対象が0件のloc代入でも型エラーになる場合があるため、
    # 対象行が存在するときだけ代入する。
    if missing_price.any():
        replacement_price = pd.to_numeric(
            df.loc[missing_price, "計算単価"],
            errors="coerce"
        ).astype("float64")
        df.loc[missing_price, "採用単価"] = replacement_price.to_numpy()

    df["単価取得方法"] = pd.Series(
        "単価列",
        index=df.index,
        dtype="object"
    )

    supplemented = missing_price & df["計算単価"].notna()
    if supplemented.any():
        df.loc[supplemented, "単価取得方法"] = "金額÷数量で補完"

    unavailable = df["採用単価"].isna()
    if unavailable.any():
        df.loc[unavailable, "単価取得方法"] = "取得不可"

    # 単価列と計算単価の差を診断する。自動的には上書きしない。
    # pandas最新版では空の抽出結果をfloat列へ代入するとエラーになるため、
    # float型で初期化し、有効な行がある場合だけ代入する。
    df["単価差異率"] = float("nan")
    valid_both = (
        df["単価"].notna()
        & (df["単価"] > 0)
        & df["計算単価"].notna()
        & (df["計算単価"] > 0)
    )
    if valid_both.any():
        difference_rate = (
            (df.loc[valid_both, "計算単価"] - df.loc[valid_both, "単価"]).abs()
            / df.loc[valid_both, "単価"]
        )
        df.loc[valid_both, "単価差異率"] = difference_rate.to_numpy()

    df = df.dropna(subset=["採用単価"])
    df = df[df["採用単価"] > 0]
    df = df[(df["商品名"] != "") & (df["商品名"].str.lower() != "nan")]
    df = df[(df["仕入先"] != "") & (df["仕入先"].str.lower() != "nan")]

    df["照合名"] = df["正式商品名"].map(normalize_text)
    df["照合規格"] = df["規格"].map(normalize_text)
    df["年度"] = year
    df["読込シート"] = source_sheet
    df["見出し行"] = header_row

    diagnostics = df[
        [
            "元行番号", "仕入先", "商品名", "規格",
            "元単価", "元数量", "元金額",
            "単価", "数量", "金額", "計算単価",
            "採用単価", "単価取得方法", "単価差異率"
        ]
    ].copy()

    def aggregate(g):
        qty = g["数量"].sum(min_count=1)
        amount = g["金額"].sum(min_count=1)

        # 明細単価を優先して集約する。
        # 数量が正数なら数量加重平均、数量が使えない場合は中央値を採用。
        valid = g[g["採用単価"].notna() & (g["採用単価"] > 0)].copy()
        weighted = valid[valid["数量"].notna() & (valid["数量"] > 0)]

        if not weighted.empty and weighted["数量"].sum() > 0:
            price = (weighted["採用単価"] * weighted["数量"]).sum() / weighted["数量"].sum()
            price_method = "明細単価の数量加重平均"
        elif not valid.empty:
            price = valid["採用単価"].median()
            price_method = "明細単価の中央値"
        else:
            price = None
            price_method = "取得不可"

        source_methods = " / ".join(sorted(valid["単価取得方法"].dropna().unique()))

        return pd.Series({
            "仕入先": g["仕入先"].iloc[0],
            "商品名": g["商品名"].iloc[0],
            "単価": price,
            "数量": qty,
            "金額": amount,
            "単位": g["単位"].dropna().iloc[0] if g["単位"].notna().any() else None,
            "単価集約方法": price_method,
            "単価取得方法": source_methods,
            "明細件数": len(g),
            "単価差異要確認件数": int((pd.to_numeric(g["単価差異率"], errors="coerce") > 0.05).sum()),
        })

    result = (
        df.groupby(
            ["照合仕入先", "正式商品名", "規格", "照合名", "照合規格"],
            dropna=False,
        )
        .apply(aggregate, include_groups=False)
        .reset_index()
    )
    result.attrs["単価診断"] = diagnostics
    result.attrs["認識列"] = detected
    result.attrs["読込シート"] = source_sheet
    result.attrs["見出し行"] = header_row
    return result


def normalize_product_for_match(value: object) -> str:
    """商品照合専用の強めの正規化。規格表現や一般的な接頭語の揺れを吸収する。"""
    text = normalize_text(value)
    replacements = {
        "国産": "",
        "輸入": "",
        "冷凍": "",
        "業務用": "",
        "新": "",
        "new": "",
        "n)": "",
        "a)": "",
        "s)": "",
        "m)": "",
        "l)": "",
        "ｎ)": "",
        "ａ)": "",
        "スジャータ": "",
        "めいらく": "",
    }
    for old, new in replacements.items():
        text = text.replace(normalize_text(old), new)
    return text


def numeric_signature(value: object) -> tuple[str, ...]:
    """商品名・規格に含まれる数字を照合補助として抽出する。"""
    if pd.isna(value):
        return tuple()
    text = unicodedata.normalize("NFKC", str(value)).lower()
    return tuple(re.findall(r"\d+(?:\.\d+)?", text))


def product_match_score(old_row: pd.Series, new_row: pd.Series) -> float:
    """商品名・規格を複数の方法で評価し、0～100の照合点を返す。"""
    old_name = str(old_row.get("照合名", "") or "")
    new_name = str(new_row.get("照合名", "") or "")
    old_loose = normalize_product_for_match(old_row.get("正式商品名", ""))
    new_loose = normalize_product_for_match(new_row.get("正式商品名", ""))

    if not old_name or not new_name:
        return 0.0

    if old_name == new_name:
        name_score = 100.0
    elif old_loose and old_loose == new_loose:
        name_score = 98.0
    else:
        ratio = fuzz.ratio(old_name, new_name)
        wratio = fuzz.WRatio(old_name, new_name)
        token = fuzz.token_set_ratio(
            str(old_row.get("正式商品名", "")),
            str(new_row.get("正式商品名", "")),
        )
        partial = fuzz.partial_ratio(old_name, new_name)

        containment = 0.0
        shorter = min(len(old_name), len(new_name))
        longer = max(len(old_name), len(new_name))
        if shorter >= 3 and (old_name in new_name or new_name in old_name):
            containment = 92.0 + 6.0 * (shorter / longer)

        loose_ratio = fuzz.WRatio(old_loose, new_loose) if old_loose and new_loose else 0
        name_score = max(ratio, wratio, token, partial * 0.94, containment, loose_ratio)

    old_spec = str(old_row.get("照合規格", "") or "")
    new_spec = str(new_row.get("照合規格", "") or "")

    spec_adjustment = 0.0
    if old_spec and new_spec:
        if old_spec == new_spec:
            spec_adjustment += 7.0
        else:
            spec_similarity = fuzz.WRatio(old_spec, new_spec)
            if spec_similarity >= 85:
                spec_adjustment += 4.0
            elif spec_similarity < 45:
                spec_adjustment -= 4.0
    elif not old_spec or not new_spec:
        spec_adjustment += 1.5

    old_numbers = numeric_signature(
        f"{old_row.get('正式商品名', '')} {old_row.get('規格', '')}"
    )
    new_numbers = numeric_signature(
        f"{new_row.get('正式商品名', '')} {new_row.get('規格', '')}"
    )
    if old_numbers and new_numbers:
        if old_numbers == new_numbers:
            spec_adjustment += 4.0
        elif set(old_numbers).isdisjoint(set(new_numbers)):
            spec_adjustment -= 7.0

    return max(0.0, min(100.0, name_score + spec_adjustment))


def compare(old: pd.DataFrame, new: pd.DataFrame, threshold: int = 80):
    """
    1. 仕入先＋正規化商品名の完全一致を最優先
    2. 完全一致しないものだけファジー照合
    3. 比較可能・前年のみ・当年のみを明確に分離
    4. 片年度に存在しない単価は推測で埋めない
    """
    rows = []
    reviews = []
    matched_old = set()
    matched_new = set()

    # attrs にDataFrameが入っているため、比較処理用コピーでは除去
    old_work = old.copy()
    new_work = new.copy()
    old_work.attrs = {}
    new_work.attrs = {}

    # 強めの商品照合キー
    old_work["完全照合キー"] = old_work.apply(
        lambda r: (
            str(r.get("照合仕入先", "")),
            normalize_product_for_match(r.get("正式商品名", "")),
        ),
        axis=1,
    )
    new_work["完全照合キー"] = new_work.apply(
        lambda r: (
            str(r.get("照合仕入先", "")),
            normalize_product_for_match(r.get("正式商品名", "")),
        ),
        axis=1,
    )

    # ① 完全一致
    old_key_map = {}
    for oi, o in old_work.iterrows():
        old_key_map.setdefault(o["完全照合キー"], []).append(oi)

    for ni, n in new_work.iterrows():
        candidates = [
            oi for oi in old_key_map.get(n["完全照合キー"], [])
            if oi not in matched_old
        ]
        if not candidates:
            continue

        # 同名商品が複数ある場合は規格一致を優先
        ranked = []
        for oi in candidates:
            o = old_work.loc[oi]
            spec_score = fuzz.WRatio(
                str(o.get("照合規格", "") or ""),
                str(n.get("照合規格", "") or ""),
            )
            ranked.append((spec_score, oi))
        ranked.sort(reverse=True)
        oi = ranked[0][1]

        matched_old.add(oi)
        matched_new.add(ni)

        o = old_work.loc[oi]
        p0, p1 = o["単価"], n["単価"]
        diff = p1 - p0
        rate = diff / p0 if p0 not in (0, 0.0) else None
        status = "値上がり" if diff > 0.005 else "値下がり" if diff < -0.005 else "据え置き"

        rows.append([
            n["仕入先"], n["正式商品名"], o["商品名"], n["商品名"],
            n["規格"], p0, p1, diff, rate,
            o["数量"], n["数量"],
            diff * n["数量"] if pd.notna(n["数量"]) else None,
            status, 1.0, "完全一致"
        ])

    # ② ファジー照合
    for supplier in sorted(
        set(old_work["照合仕入先"].dropna()) |
        set(new_work["照合仕入先"].dropna())
    ):
        old_part = old_work[
            (old_work["照合仕入先"] == supplier) &
            (~old_work.index.isin(matched_old))
        ]
        new_part = new_work[
            (new_work["照合仕入先"] == supplier) &
            (~new_work.index.isin(matched_new))
        ]

        candidates = []
        for ni, n in new_part.iterrows():
            for oi, o in old_part.iterrows():
                score = product_match_score(o, n)
                candidates.append((score, oi, ni))

        candidates.sort(reverse=True, key=lambda x: x[0])

        for score, oi, ni in candidates:
            if oi in matched_old or ni in matched_new:
                continue
            if score < threshold:
                continue

            # 誤照合防止：双方の最良候補であることを確認
            n = new_work.loc[ni]
            o = old_work.loc[oi]

            new_best = max(
                (
                    (product_match_score(old_work.loc[x], n), x)
                    for x in old_part.index
                    if x not in matched_old
                ),
                default=(0, None),
            )
            old_best = max(
                (
                    (product_match_score(o, new_work.loc[x]), x)
                    for x in new_part.index
                    if x not in matched_new
                ),
                default=(0, None),
            )

            if new_best[1] != oi or old_best[1] != ni:
                continue

            matched_old.add(oi)
            matched_new.add(ni)

            p0, p1 = o["単価"], n["単価"]
            diff = p1 - p0
            rate = diff / p0 if p0 not in (0, 0.0) else None
            status = "値上がり" if diff > 0.005 else "値下がり" if diff < -0.005 else "据え置き"

            match_type = "高精度類似一致" if score >= 90 else "要確認一致"
            rows.append([
                n["仕入先"], n["正式商品名"], o["商品名"], n["商品名"],
                n["規格"], p0, p1, diff, rate,
                o["数量"], n["数量"],
                diff * n["数量"] if pd.notna(n["数量"]) else None,
                status, score / 100, match_type
            ])

            if score < 90:
                reviews.append([
                    n["仕入先"], n["商品名"], o["商品名"],
                    n["規格"], o["規格"], score / 100
                ])

    # ③ 当年のみ
    for ni, n in new_work.iterrows():
        if ni in matched_new:
            continue
        rows.append([
            n["仕入先"], n["正式商品名"], None, n["商品名"],
            n["規格"], None, n["単価"], None, None,
            None, n["数量"], None,
            "当年のみ", None, "前年データなし"
        ])

    # ④ 前年のみ
    for oi, o in old_work.iterrows():
        if oi in matched_old:
            continue
        rows.append([
            o["仕入先"], o["正式商品名"], o["商品名"], None,
            o["規格"], o["単価"], None, None, None,
            o["数量"], None, None,
            "前年のみ", None, "当年データなし"
        ])

    cols = [
        "仕入先", "正式商品名", "前年商品名", "当年商品名", "規格",
        "前年単価", "当年単価", "差額", "上昇率",
        "前年数量", "当年数量", "金額影響",
        "判定", "照合精度", "照合方法"
    ]
    result = pd.DataFrame(rows, columns=cols)

    # 表示順
    order = {
        "値上がり": 0,
        "値下がり": 1,
        "据え置き": 2,
        "要確認一致": 3,
        "当年のみ": 4,
        "前年のみ": 5,
    }
    result["表示順"] = result["判定"].map(order).fillna(9)
    result = result.sort_values(
        ["表示順", "仕入先", "正式商品名"],
        ascending=[True, True, True]
    ).drop(columns=["表示順"]).reset_index(drop=True)

    return (
        result,
        pd.DataFrame(
            reviews,
            columns=[
                "仕入先", "当年商品名", "前年候補",
                "当年規格", "前年規格", "一致度"
            ],
        ),
    )

def excel_bytes(comparison, old, new, reviews):
    output = BytesIO()

    comparable = comparison[
        comparison["前年単価"].notna() &
        comparison["当年単価"].notna()
    ].copy()
    old_only = comparison[comparison["判定"] == "前年のみ"].copy()
    new_only = comparison[comparison["判定"] == "当年のみ"].copy()

    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        comparable.to_excel(writer, sheet_name="比較可能商品", index=False)
        old_only.to_excel(writer, sheet_name="前年のみ", index=False)
        new_only.to_excel(writer, sheet_name="当年のみ", index=False)
        comparison.to_excel(writer, sheet_name="全商品一覧", index=False)

        supplier = comparable.groupby("仕入先").agg(
            比較商品数=("上昇率", "count"),
            平均値上率=("上昇率", "mean"),
            値上件数=("判定", lambda x: (x == "値上がり").sum()),
            値下件数=("判定", lambda x: (x == "値下がり").sum()),
            据置件数=("判定", lambda x: (x == "据え置き").sum()),
            金額影響=("金額影響", "sum"),
        ).reset_index()

        supplier.to_excel(writer, sheet_name="仕入先分析", index=False)
        comparable.sort_values(
            "上昇率", ascending=False
        ).to_excel(writer, sheet_name="値上ランキング", index=False)

        reviews.to_excel(writer, sheet_name="要確認一覧", index=False)
        old.to_excel(writer, sheet_name="前年商品マスター", index=False)
        new.to_excel(writer, sheet_name="当年商品マスター", index=False)

        old_diag = old.attrs.get("単価診断", pd.DataFrame())
        new_diag = new.attrs.get("単価診断", pd.DataFrame())
        old_diag.to_excel(writer, sheet_name="前年単価取込診断", index=False)
        new_diag.to_excel(writer, sheet_name="当年単価取込診断", index=False)

        pd.DataFrame(
            [[k, v] for k, v in ALIASES.items()],
            columns=["変換前", "正式商品名"]
        ).to_excel(writer, sheet_name="商品名統合辞書", index=False)

        wb = writer.book
        pct = wb.add_format({"num_format": "0.0%"})
        money = wb.add_format({"num_format": "#,##0.00"})
        header = wb.add_format({
            "bold": True,
            "bg_color": "#1F4E78",
            "font_color": "white",
            "border": 1,
        })

        sheet_frames = {
            "比較可能商品": comparable,
            "前年のみ": old_only,
            "当年のみ": new_only,
            "全商品一覧": comparison,
            "仕入先分析": supplier,
            "値上ランキング": comparable,
            "要確認一覧": reviews,
            "前年商品マスター": old,
            "当年商品マスター": new,
            "前年単価取込診断": old_diag,
            "当年単価取込診断": new_diag,
            "商品名統合辞書": pd.DataFrame(
                [[k, v] for k, v in ALIASES.items()],
                columns=["変換前", "正式商品名"]
            ),
        }

        for sheet_name, frame in sheet_frames.items():
            worksheet = writer.sheets[sheet_name]
            worksheet.freeze_panes(1, 0)

            if frame.shape[1] > 0:
                worksheet.autofilter(0, 0, max(len(frame), 1), frame.shape[1] - 1)

            for col_num, value in enumerate(frame.columns):
                worksheet.write(0, col_num, value, header)

            worksheet.set_column(0, max(frame.shape[1] - 1, 0), 15)

        for sheet_name in ["比較可能商品", "全商品一覧", "値上ランキング"]:
            ws = writer.sheets[sheet_name]
            ws.set_column("A:A", 18)
            ws.set_column("B:D", 28)
            ws.set_column("E:E", 18)
            ws.set_column("F:H", 13, money)
            ws.set_column("I:I", 12, pct)
            ws.set_column("J:L", 13, money)
            ws.set_column("M:O", 15)

        writer.sheets["前年のみ"].set_column("A:E", 24)
        writer.sheets["前年のみ"].set_column("F:F", 13, money)
        writer.sheets["当年のみ"].set_column("A:E", 24)
        writer.sheets["当年のみ"].set_column("G:G", 13, money)
        writer.sheets["仕入先分析"].set_column("B:G", 13)

    output.seek(0)
    return output

left,right=st.columns(2)
with left: old_file=st.file_uploader("前年同月データ", type=["xlsx","xlsm","csv"], key="old")
with right: new_file=st.file_uploader("当年同月データ", type=["xlsx","xlsm","csv"], key="new")
threshold=st.slider("自動照合の一致度", 70, 100, 80, help="80推奨。低くすると照合件数は増えますが、要確認も増えます。")
if old_file and new_file:
    try:
        old=standardize(load_table(old_file), 2025); new=standardize(load_table(new_file), 2026)

        with st.expander("単価取込診断", expanded=False):
            st.markdown("**前年データ**")
            st.caption(
                f"読込シート: {old.attrs.get('読込シート', '-')} ／ "
                f"見出し行: {old.attrs.get('見出し行', '-')} ／ "
                f"認識列: {old.attrs.get('認識列', {})}"
            )
            old_diag = old.attrs.get("単価診断", pd.DataFrame())
            if not old_diag.empty:
                st.dataframe(
                    old_diag.sort_values(
                        ["単価取得方法", "単価差異率"],
                        ascending=[True, False],
                        na_position="last"
                    ),
                    use_container_width=True,
                    hide_index=True,
                )

            st.markdown("**当年データ**")
            st.caption(
                f"読込シート: {new.attrs.get('読込シート', '-')} ／ "
                f"見出し行: {new.attrs.get('見出し行', '-')} ／ "
                f"認識列: {new.attrs.get('認識列', {})}"
            )
            new_diag = new.attrs.get("単価診断", pd.DataFrame())
            if not new_diag.empty:
                st.dataframe(
                    new_diag.sort_values(
                        ["単価取得方法", "単価差異率"],
                        ascending=[True, False],
                        na_position="last"
                    ),
                    use_container_width=True,
                    hide_index=True,
                )

        comparison,reviews=compare(old,new,threshold)
        comparable = comparison[
            comparison["前年単価"].notna() &
            comparison["当年単価"].notna()
        ].copy()
        old_only = comparison[comparison["判定"] == "前年のみ"].copy()
        new_only = comparison[comparison["判定"] == "当年のみ"].copy()

        c1, c2, c3, c4, c5 = st.columns(5)
        c1.metric("前年取込商品", len(old))
        c2.metric("当年取込商品", len(new))
        c3.metric("比較可能商品", len(comparable))
        c4.metric("前年のみ", len(old_only))
        c5.metric("当年のみ", len(new_only))

        if len(old) != len(new):
            st.info(
                "前年と当年で取込商品数が異なるため、片年度に存在しない商品には"
                "反対年度の単価は入りません。比較可能商品は両年度の単価が揃ったものだけ表示します。"
            )

        q = st.text_input("商品名検索")
        suppliers = st.multiselect(
            "仕入先",
            sorted(comparison["仕入先"].dropna().unique())
        )

        def filter_view(frame):
            view = frame.copy()
            if q:
                view = view[
                    view["正式商品名"].str.contains(q, case=False, na=False)
                ]
            if suppliers:
                view = view[view["仕入先"].isin(suppliers)]
            return view

        tab1, tab2, tab3, tab4 = st.tabs([
            f"比較可能（{len(comparable)}）",
            f"前年のみ（{len(old_only)}）",
            f"当年のみ（{len(new_only)}）",
            f"要確認（{len(reviews)}）",
        ])

        with tab1:
            view = filter_view(comparable)
            st.dataframe(
                view.sort_values(
                    "上昇率",
                    ascending=False,
                    na_position="last"
                ),
                use_container_width=True,
                hide_index=True,
            )

            chart = comparable.nlargest(20, "上昇率").copy()
            chart["表示名"] = (
                chart["仕入先"] + "｜" + chart["正式商品名"]
            )
            if not chart.empty:
                fig = px.bar(
                    chart,
                    x="上昇率",
                    y="表示名",
                    orientation="h",
                    title="値上率 上位20商品",
                )
                fig.update_layout(
                    yaxis={"categoryorder": "total ascending"},
                    xaxis_tickformat=".0%",
                )
                st.plotly_chart(fig, use_container_width=True)

        with tab2:
            st.caption("当年データに同一商品がないため、当年単価は表示されません。")
            st.dataframe(
                filter_view(old_only),
                use_container_width=True,
                hide_index=True,
            )

        with tab3:
            st.caption("前年データに同一商品がないため、前年単価は表示されません。")
            st.dataframe(
                filter_view(new_only),
                use_container_width=True,
                hide_index=True,
            )

        with tab4:
            if len(reviews):
                st.dataframe(
                    reviews,
                    use_container_width=True,
                    hide_index=True,
                )
            else:
                st.success("要確認の商品はありません。")
        st.download_button("分析結果をExcel出力",excel_bytes(comparison,old,new,reviews),"ノラネコ原価比較_Ver4.5.xlsx","application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    except Exception as exc:
        st.error(f"処理に失敗しました: {exc}")
        with st.expander("エラー詳細"):
            import traceback
            st.code(traceback.format_exc())
else:
    st.info("前年同月と当年同月のExcelまたはCSVをアップロードしてください。")
