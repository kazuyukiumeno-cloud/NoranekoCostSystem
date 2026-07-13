from io import BytesIO

import pandas as pd
import plotly.express as px
import streamlit as st


st.set_page_config(
    page_title="ノラネコ原価分析システム",
    page_icon="🐈",
    layout="wide",
)

st.title("🐈 ノラネコ原価分析システム")
st.caption("2025年・2026年 仕入単価比較")


def load_file(uploaded_file):
    """ExcelまたはCSVを読み込む"""
    if uploaded_file is None:
        return None

    filename = uploaded_file.name.lower()

    try:
        if filename.endswith(".csv"):
            try:
                return pd.read_csv(uploaded_file, encoding="utf-8-sig")
            except UnicodeDecodeError:
                uploaded_file.seek(0)
                return pd.read_csv(uploaded_file, encoding="cp932")

        if filename.endswith(".xlsx"):
            return pd.read_excel(uploaded_file)

        st.error("CSVまたはxlsxファイルを選択してください。")
        return None

    except Exception as exc:
        st.error(f"ファイルの読み込みに失敗しました：{exc}")
        return None


def normalize_columns(df):
    """列名をシステム用に統一する"""
    column_map = {
        "仕入先": "仕入先",
        "業者名": "仕入先",
        "メーカー": "仕入先",
        "商品名": "商品名",
        "品名": "商品名",
        "商品": "商品名",
        "単価": "単価",
        "仕入単価": "単価",
        "価格": "単価",
    }

    renamed = {}

    for col in df.columns:
        clean_col = str(col).strip()
        if clean_col in column_map:
            renamed[col] = column_map[clean_col]

    return df.rename(columns=renamed)


def prepare_data(df, year):
    """比較に必要な列だけを整える"""
    df = normalize_columns(df.copy())

    required = ["仕入先", "商品名", "単価"]
    missing = [col for col in required if col not in df.columns]

    if missing:
        raise ValueError(
            f"{year}年データに必要な列がありません：{', '.join(missing)}"
        )

    result = df[required].copy()

    result["仕入先"] = result["仕入先"].astype(str).str.strip()
    result["商品名"] = result["商品名"].astype(str).str.strip()

    result["単価"] = (
        result["単価"]
        .astype(str)
        .str.replace(",", "", regex=False)
        .str.replace("円", "", regex=False)
    )

    result["単価"] = pd.to_numeric(result["単価"], errors="coerce")

    result = result.dropna(subset=["商品名", "単価"])
    result = result[result["商品名"] != ""]

    result = (
        result.groupby(["仕入先", "商品名"], as_index=False)["単価"]
        .mean()
    )

    result = result.rename(columns={"単価": f"{year}年単価"})

    return result


def create_comparison(df_2025, df_2026):
    """2025年と2026年を比較する"""
    comparison = pd.merge(
        df_2025,
        df_2026,
        on=["仕入先", "商品名"],
        how="outer",
    )

    comparison["単価差額"] = (
        comparison["2026年単価"] - comparison["2025年単価"]
    )

    comparison["値上がり率"] = (
        comparison["単価差額"] / comparison["2025年単価"]
    )

    comparison["比較状況"] = "比較可能"

    comparison.loc[
        comparison["2025年単価"].isna(),
        "比較状況",
    ] = "2026年新規"

    comparison.loc[
        comparison["2026年単価"].isna(),
        "比較状況",
    ] = "2026年未仕入"

    comparison.loc[
        comparison["2025年単価"].eq(0),
        "値上がり率",
    ] = pd.NA

    return comparison


def create_excel_download(comparison):
    """比較結果をExcelにする"""
    output = BytesIO()

    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        comparison.to_excel(
            writer,
            sheet_name="商品別比較",
            index=False,
        )

        supplier_summary = (
            comparison.dropna(subset=["値上がり率"])
            .groupby("仕入先", as_index=False)
            .agg(
                商品数=("商品名", "count"),
                平均値上がり率=("値上がり率", "mean"),
                平均単価差額=("単価差額", "mean"),
            )
        )

        supplier_summary.to_excel(
            writer,
            sheet_name="仕入先別集計",
            index=False,
        )

        workbook = writer.book
        percent_format = workbook.add_format({"num_format": "0.0%"})
        money_format = workbook.add_format({"num_format": "#,##0.00"})

        comparison_sheet = writer.sheets["商品別比較"]
        comparison_sheet.set_column("A:A", 20)
        comparison_sheet.set_column("B:B", 35)
        comparison_sheet.set_column("C:E", 14, money_format)
        comparison_sheet.set_column("F:F", 14, percent_format)
        comparison_sheet.set_column("G:G", 16)

        summary_sheet = writer.sheets["仕入先別集計"]
        summary_sheet.set_column("A:A", 20)
        summary_sheet.set_column("B:B", 10)
        summary_sheet.set_column("C:C", 18, percent_format)
        summary_sheet.set_column("D:D", 16, money_format)

    output.seek(0)
    return output


col1, col2 = st.columns(2)

with col1:
    file_2025 = st.file_uploader(
        "2025年の仕入データ",
        type=["xlsx", "csv"],
        key="file_2025",
    )

with col2:
    file_2026 = st.file_uploader(
        "2026年の仕入データ",
        type=["xlsx", "csv"],
        key="file_2026",
    )


df_raw_2025 = load_file(file_2025)
df_raw_2026 = load_file(file_2026)

if df_raw_2025 is not None:
    with st.expander("2025年データを確認"):
        st.dataframe(df_raw_2025, use_container_width=True)

if df_raw_2026 is not None:
    with st.expander("2026年データを確認"):
        st.dataframe(df_raw_2026, use_container_width=True)


if df_raw_2025 is not None and df_raw_2026 is not None:
    try:
        df_2025 = prepare_data(df_raw_2025, 2025)
        df_2026 = prepare_data(df_raw_2026, 2026)

        comparison = create_comparison(df_2025, df_2026)

        comparable = comparison.dropna(
            subset=["2025年単価", "2026年単価", "値上がり率"]
        )

        st.divider()
        st.subheader("比較結果")

        kpi1, kpi2, kpi3, kpi4 = st.columns(4)

        kpi1.metric(
            "比較商品数",
            f"{len(comparable):,}件",
        )

        average_rate = comparable["値上がり率"].mean()

        kpi2.metric(
            "平均値上がり率",
            f"{average_rate:.1%}" if pd.notna(average_rate) else "-",
        )

        price_up_count = int(
            (comparable["単価差額"] > 0).sum()
        )

        kpi3.metric(
            "値上がり商品",
            f"{price_up_count:,}件",
        )

        new_count = int(
            (comparison["比較状況"] == "2026年新規").sum()
        )

        kpi4.metric(
            "2026年新規商品",
            f"{new_count:,}件",
        )

        supplier_options = sorted(
            comparison["仕入先"].dropna().unique().tolist()
        )

        selected_suppliers = st.multiselect(
            "仕入先で絞り込み",
            supplier_options,
        )

        filtered = comparison.copy()

        if selected_suppliers:
            filtered = filtered[
                filtered["仕入先"].isin(selected_suppliers)
            ]

        min_rate = st.slider(
            "表示する最低値上がり率",
            min_value=-100,
            max_value=200,
            value=-100,
            step=1,
            format="%d%%",
        )

        filtered = filtered[
            filtered["値上がり率"].isna()
            | (filtered["値上がり率"] >= min_rate / 100)
        ]

        display_df = filtered.copy()

        display_df["2025年単価"] = display_df["2025年単価"].round(2)
        display_df["2026年単価"] = display_df["2026年単価"].round(2)
        display_df["単価差額"] = display_df["単価差額"].round(2)
        display_df["値上がり率"] = (
            display_df["値上がり率"] * 100
        ).round(1)

        display_df = display_df.rename(
            columns={"値上がり率": "値上がり率（%）"}
        )

        st.dataframe(
            display_df.sort_values(
                "値上がり率（%）",
                ascending=False,
                na_position="last",
            ),
            use_container_width=True,
            hide_index=True,
        )

        chart_data = (
            comparable.sort_values(
                "値上がり率",
                ascending=False,
            )
            .head(20)
            .copy()
        )

        if not chart_data.empty:
            chart_data["表示名"] = (
                chart_data["仕入先"]
                + "｜"
                + chart_data["商品名"]
            )

            fig = px.bar(
                chart_data,
                x="値上がり率",
                y="表示名",
                orientation="h",
                title="値上がり率 上位20商品",
                labels={
                    "値上がり率": "値上がり率",
                    "表示名": "商品",
                },
            )

            fig.update_layout(
                yaxis={"categoryorder": "total ascending"},
                xaxis_tickformat=".0%",
            )

            st.plotly_chart(fig, use_container_width=True)

        excel_data = create_excel_download(comparison)

        st.download_button(
            label="比較結果をExcelでダウンロード",
            data=excel_data,
            file_name="ノラネコ原価比較結果.xlsx",
            mime=(
                "application/vnd.openxmlformats-officedocument."
                "spreadsheetml.sheet"
            ),
        )

    except ValueError as exc:
        st.error(str(exc))

        st.info(
            "アップロードするファイルには、"
            "「仕入先」「商品名」「単価」の3列が必要です。"
        )

    except Exception as exc:
        st.error(f"処理中にエラーが発生しました：{exc}")

else:
    st.info(
        "2025年と2026年のExcelまたはCSVを"
        "それぞれアップロードしてください。"
    )