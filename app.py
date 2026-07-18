from __future__ import annotations

from pathlib import Path
import tempfile

import pandas as pd
import streamlit as st

from src.extractor import extract_pdf_rows
from src.normalizer import build_product_master
from src.exporter import export_excel

st.set_page_config(
    page_title="ノラネコ原価分析 Ver5.0",
    page_icon="🐈",
    layout="wide",
)

st.title("🐈 ノラネコ原価分析システム Ver5.0")
st.caption("仕入伝票PDFから商品明細を直接抽出し、商品マスターを作成します。")

with st.sidebar:
    st.header("処理設定")
    year = st.number_input("対象年", min_value=2020, max_value=2100, value=2026, step=1)
    month = st.number_input("対象月", min_value=1, max_value=12, value=6, step=1)
    use_ocr = st.checkbox("画像PDFにOCRを使用", value=True)
    st.caption("OCR結果は必ず画面上で確認・修正してください。")

uploaded_files = st.file_uploader(
    "仕入伝票PDFをまとめて選択",
    type=["pdf"],
    accept_multiple_files=True,
)

if uploaded_files:
    st.info(f"{len(uploaded_files)}ファイルを選択しています。")

    if st.button("PDFから商品明細を抽出", type="primary"):
        all_rows: list[dict] = []
        all_audit: list[dict] = []

        progress = st.progress(0)
        status = st.empty()

        with tempfile.TemporaryDirectory() as tmpdir:
            for index, uploaded in enumerate(uploaded_files, start=1):
                status.write(f"処理中：{uploaded.name}")
                pdf_path = Path(tmpdir) / uploaded.name
                pdf_path.write_bytes(uploaded.getvalue())

                rows, audit = extract_pdf_rows(
                    pdf_path=pdf_path,
                    year=int(year),
                    month=int(month),
                    use_ocr=use_ocr,
                )
                all_rows.extend(rows)
                all_audit.extend(audit)
                progress.progress(index / len(uploaded_files))

        st.session_state["raw_rows"] = pd.DataFrame(all_rows)
        st.session_state["audit_rows"] = pd.DataFrame(all_audit)
        progress.empty()
        status.success("抽出処理が完了しました。")

if "raw_rows" in st.session_state:
    raw = st.session_state["raw_rows"].copy()
    audit = st.session_state.get("audit_rows", pd.DataFrame()).copy()

    required_columns = [
        "年度", "月", "仕入先", "店舗", "商品名", "規格", "単位",
        "数量", "単価", "金額", "確認状態", "抽出元", "ページ", "原文"
    ]
    for column in required_columns:
        if column not in raw.columns:
            raw[column] = None
    raw = raw[required_columns]

    st.subheader("1. 抽出明細の確認・修正")
    st.warning("OCRは誤読することがあります。商品名・数量・単価・金額を必ず確認してください。")

    edited = st.data_editor(
        raw,
        use_container_width=True,
        hide_index=True,
        num_rows="dynamic",
        column_config={
            "数量": st.column_config.NumberColumn(format="%.3f"),
            "単価": st.column_config.NumberColumn(format="%.2f"),
            "金額": st.column_config.NumberColumn(format="%.2f"),
            "原文": st.column_config.TextColumn(width="large"),
        },
    )

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("抽出明細数", len(edited))
    c2.metric("仕入先数", edited["仕入先"].dropna().nunique())
    c3.metric("要確認", int((edited["確認状態"] == "要確認").sum()))
    c4.metric("単価未取得", int(pd.to_numeric(edited["単価"], errors="coerce").isna().sum()))

    st.subheader("2. 商品マスター作成")

    if st.button("重複を統合して商品マスターを作成"):
        master, duplicate_log = build_product_master(
            edited,
            year=int(year),
            month=int(month),
        )
        st.session_state["product_master"] = master
        st.session_state["duplicate_log"] = duplicate_log

if "product_master" in st.session_state:
    master = st.session_state["product_master"]
    duplicate_log = st.session_state["duplicate_log"]
    audit = st.session_state.get("audit_rows", pd.DataFrame())
    raw = st.session_state["raw_rows"]

    st.subheader("3. 商品マスター")
    st.dataframe(master, use_container_width=True, hide_index=True)

    m1, m2, m3 = st.columns(3)
    m1.metric("商品数", len(master))
    m2.metric("重複統合グループ", len(duplicate_log))
    m3.metric("要確認商品", int((master["確認状態"] == "要確認").sum()))

    if not duplicate_log.empty:
        with st.expander("重複統合履歴"):
            st.dataframe(duplicate_log, use_container_width=True, hide_index=True)

    if not audit.empty:
        with st.expander("抽出監査"):
            st.dataframe(audit, use_container_width=True, hide_index=True)

    excel_data = export_excel(
        master=master,
        raw_rows=raw,
        duplicate_log=duplicate_log,
        audit=audit,
        year=int(year),
        month=int(month),
    )

    st.download_button(
        "商品マスターExcelをダウンロード",
        data=excel_data,
        file_name=f"ノラネコ{int(year)}年{int(month)}月_商品マスター_Ver5.0.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
