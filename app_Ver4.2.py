from __future__ import annotations

import re
import unicodedata
from io import BytesIO
from pathlib import Path

import pandas as pd
import plotly.express as px
import streamlit as st
from rapidfuzz import fuzz, process

st.set_page_config(page_title="ノラネコ原価分析 Ver4.2", page_icon="🐈", layout="wide")
st.title("🐈 ノラネコ原価分析システム Ver4.2")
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
    "仕入先": ["仕入先", "業者", "業者名", "基準業者", "メーカー"],
    "商品名": ["商品名", "品名", "商品", "正式商品名"],
    "規格": ["規格", "容量", "サイズ"],
    "単位": ["単位"],
    "単価": ["単価", "仕入単価", "平均単価", "価格"],
    "数量": ["数量", "総数量", "数量合計"],
    "金額": ["金額", "仕入金額"],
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

def load_table(uploaded) -> pd.DataFrame:
    name = uploaded.name.lower()
    if name.endswith(".csv"):
        try:
            return pd.read_csv(uploaded, encoding="utf-8-sig")
        except UnicodeDecodeError:
            uploaded.seek(0)
            return pd.read_csv(uploaded, encoding="cp932")
    if name.endswith((".xlsx", ".xlsm")):
        book = pd.ExcelFile(uploaded)
        preferred = [s for s in book.sheet_names if any(k in s for k in ["商品マスター", "アップロード用", "商品単価", "仕入台帳"])]
        sheet = preferred[0] if preferred else book.sheet_names[0]
        raw = pd.read_excel(uploaded, sheet_name=sheet, header=None)
        header_row = 0
        for i in range(min(12, len(raw))):
            vals = raw.iloc[i].astype(str).tolist()
            if any(v in vals for v in ["商品名", "品名"]) and any(v in vals for v in ["単価", "平均単価"]):
                header_row = i
                break
        uploaded.seek(0)
        return pd.read_excel(uploaded, sheet_name=sheet, header=header_row)
    raise ValueError("ExcelまたはCSVを選択してください。PDFの画像読取はOCR設定後に対応します。")

def standardize(df: pd.DataFrame, year: int) -> pd.DataFrame:
    df = df.copy()
    rename = {}
    for target, candidates in COLUMN_ALIASES.items():
        for col in df.columns:
            if str(col).strip() in candidates:
                rename[col] = target
                break
    df = df.rename(columns=rename)
    missing = [c for c in ["仕入先", "商品名", "単価"] if c not in df.columns]
    if missing:
        raise ValueError(f"{year}年データに必要な列がありません: {', '.join(missing)}")
    for col in ["規格", "単位", "数量", "金額"]:
        if col not in df.columns:
            df[col] = None
    df = df[["仕入先", "商品名", "規格", "単位", "単価", "数量", "金額"]].copy()
    df["仕入先"] = df["仕入先"].astype(str).str.strip()
    df["照合仕入先"] = df["仕入先"].map(normalize_supplier)
    df["商品名"] = df["商品名"].astype(str).str.strip()
    df["正式商品名"] = df["商品名"].replace(ALIASES)
    for col in ["単価", "数量", "金額"]:
        df[col] = pd.to_numeric(df[col].astype(str).str.replace(",", "", regex=False).str.replace("円", "", regex=False), errors="coerce")
    df = df.dropna(subset=["単価"])
    df = df[(df["商品名"] != "") & (df["商品名"].str.lower() != "nan")]
    df["照合名"] = df["正式商品名"].map(normalize_text)
    df["照合規格"] = df["規格"].map(normalize_text)
    df["年度"] = year
    def aggregate(g):
        qty = g["数量"].sum(min_count=1)
        amount = g["金額"].sum(min_count=1)
        price = amount / qty if pd.notna(amount) and pd.notna(qty) and qty != 0 else g["単価"].mean()
        return pd.Series({
            "仕入先": g["仕入先"].iloc[0],
            "商品名": g["商品名"].iloc[0],
            "単価": price,
            "数量": qty,
            "金額": amount,
            "単位": g["単位"].dropna().iloc[0] if g["単位"].notna().any() else None
        })
    return (
        df.groupby(
            ["照合仕入先", "正式商品名", "規格", "照合名", "照合規格"],
            dropna=False
        )
        .apply(aggregate, include_groups=False)
        .reset_index()
    )

def compare(old: pd.DataFrame, new: pd.DataFrame, threshold: int = 88):
    rows, reviews, used_old = [], [], set()
    for ni, n in new.iterrows():
        candidates = old[old["照合仕入先"] == n["照合仕入先"]]
        best_idx, best_score = None, 0
        for oi, o in candidates.iterrows():
            name_score = fuzz.ratio(o["照合名"], n["照合名"])
            spec_bonus = 10 if o["照合規格"] == n["照合規格"] else (4 if not o["照合規格"] or not n["照合規格"] else 0)
            score = min(100, name_score * 0.9 + spec_bonus)
            if score > best_score:
                best_idx, best_score = oi, score
        o = old.loc[best_idx] if best_idx is not None and best_score >= threshold else None
        if o is not None:
            used_old.add(best_idx)
        elif best_idx is not None and best_score >= 70:
            cand = old.loc[best_idx]
            reviews.append([n["仕入先"], n["商品名"], cand["商品名"], n["規格"], cand["規格"], best_score / 100])
        p0 = o["単価"] if o is not None else None
        p1 = n["単価"]
        diff = p1 - p0 if p0 is not None else None
        rate = diff / p0 if p0 not in (None, 0) else None
        status = "新商品" if o is None else ("値上がり" if diff > .005 else "値下がり" if diff < -.005 else "据え置き")
        rows.append([n["仕入先"], n["正式商品名"], o["商品名"] if o is not None else None, n["商品名"], n["規格"], p0, p1, diff, rate, o["数量"] if o is not None else None, n["数量"], diff*n["数量"] if diff is not None and pd.notna(n["数量"]) else None, status, best_score/100])
    for oi, o in old.iterrows():
        if oi not in used_old:
            rows.append([o["仕入先"], o["正式商品名"], o["商品名"], None, o["規格"], o["単価"], None, None, None, o["数量"], None, None, "廃番・未仕入", None])
    cols=["仕入先","正式商品名","前年商品名","当年商品名","規格","前年単価","当年単価","差額","上昇率","前年数量","当年数量","金額影響","判定","照合精度"]
    return pd.DataFrame(rows, columns=cols), pd.DataFrame(reviews, columns=["仕入先","当年商品名","前年候補","当年規格","前年規格","一致度"])

def excel_bytes(comparison, old, new, reviews):
    output = BytesIO()
    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        comparison.to_excel(writer, sheet_name="商品比較", index=False)
        supplier = comparison.groupby("仕入先").agg(比較商品数=("上昇率","count"), 平均値上率=("上昇率","mean"), 値上件数=("判定",lambda x:(x=="値上がり").sum()), 値下件数=("判定",lambda x:(x=="値下がり").sum()), 新商品数=("判定",lambda x:(x=="新商品").sum()), 金額影響=("金額影響","sum")).reset_index()
        supplier.to_excel(writer, sheet_name="仕入先分析", index=False)
        comparison.sort_values("上昇率", ascending=False).to_excel(writer, sheet_name="値上ランキング", index=False)
        reviews.to_excel(writer, sheet_name="要確認一覧", index=False)
        old.to_excel(writer, sheet_name="前年商品マスター", index=False)
        new.to_excel(writer, sheet_name="当年商品マスター", index=False)
        pd.DataFrame([[k,v] for k,v in ALIASES.items()], columns=["変換前","正式商品名"]).to_excel(writer, sheet_name="商品名統合辞書", index=False)
        wb=writer.book
        pct=wb.add_format({"num_format":"0.0%"}); money=wb.add_format({"num_format":"#,##0.00"})
        for sheet_name, worksheet in writer.sheets.items():
            worksheet.freeze_panes(1, 0)
            if sheet_name == "商品比較":
                rows, cols = comparison.shape
            elif sheet_name == "仕入先分析":
                rows, cols = supplier.shape
            elif sheet_name == "値上ランキング":
                rows, cols = comparison.shape
            elif sheet_name == "要確認一覧":
                rows, cols = reviews.shape
            elif sheet_name == "前年商品マスター":
                rows, cols = old.shape
            elif sheet_name == "当年商品マスター":
                rows, cols = new.shape
            else:
                rows, cols = len(ALIASES), 2
            if cols > 0:
                worksheet.autofilter(0, 0, max(rows, 1), cols - 1)
        writer.sheets["商品比較"].set_column("F:H",13,money); writer.sheets["商品比較"].set_column("I:I",12,pct)
    output.seek(0); return output

left,right=st.columns(2)
with left: old_file=st.file_uploader("前年同月データ", type=["xlsx","xlsm","csv"], key="old")
with right: new_file=st.file_uploader("当年同月データ", type=["xlsx","xlsm","csv"], key="new")
threshold=st.slider("自動照合の一致度", 75, 100, 88)
if old_file and new_file:
    try:
        old=standardize(load_table(old_file), 2025); new=standardize(load_table(new_file), 2026)
        comparison,reviews=compare(old,new,threshold)
        comparable=comparison.dropna(subset=["上昇率"])
        c1,c2,c3,c4,c5=st.columns(5)
        c1.metric("比較商品数",len(comparable)); c2.metric("平均値上率",f"{comparable['上昇率'].mean():.1%}" if len(comparable) else "-")
        c3.metric("値上商品",int((comparison["判定"]=="値上がり").sum())); c4.metric("新商品",int((comparison["判定"]=="新商品").sum())); c5.metric("要確認",len(reviews))
        q=st.text_input("商品名検索")
        suppliers=st.multiselect("仕入先",sorted(comparison["仕入先"].dropna().unique()))
        with st.expander("仕入先名の照合状況"):
            old_suppliers = old[["仕入先", "照合仕入先"]].drop_duplicates().rename(
                columns={"仕入先": "前年仕入先", "照合仕入先": "照合キー"}
            )
            new_suppliers = new[["仕入先", "照合仕入先"]].drop_duplicates().rename(
                columns={"仕入先": "当年仕入先", "照合仕入先": "照合キー"}
            )
            supplier_check = old_suppliers.merge(new_suppliers, on="照合キー", how="outer")
            supplier_check["照合結果"] = supplier_check.apply(
                lambda r: "比較対象" if pd.notna(r["前年仕入先"]) and pd.notna(r["当年仕入先"])
                else "前年のみ" if pd.notna(r["前年仕入先"]) else "当年のみ",
                axis=1
            )
            st.dataframe(supplier_check, use_container_width=True, hide_index=True)
        view=comparison.copy()
        if q: view=view[view["正式商品名"].str.contains(q,case=False,na=False)]
        if suppliers: view=view[view["仕入先"].isin(suppliers)]
        st.dataframe(view.sort_values("上昇率",ascending=False,na_position="last"),use_container_width=True,hide_index=True)
        chart=comparable.nlargest(20,"上昇率").copy(); chart["表示名"]=chart["仕入先"]+"｜"+chart["正式商品名"]
        if not chart.empty:
            fig=px.bar(chart,x="上昇率",y="表示名",orientation="h",title="値上率 上位20商品"); fig.update_layout(yaxis={"categoryorder":"total ascending"},xaxis_tickformat=".0%")
            st.plotly_chart(fig,use_container_width=True)
        if len(reviews):
            with st.expander("要確認一覧"): st.dataframe(reviews,use_container_width=True,hide_index=True)
        st.download_button("分析結果をExcel出力",excel_bytes(comparison,old,new,reviews),"ノラネコ原価比較_Ver4.2.xlsx","application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    except Exception as exc:
        st.error(f"処理に失敗しました: {exc}")
else:
    st.info("前年同月と当年同月のExcelまたはCSVをアップロードしてください。")
