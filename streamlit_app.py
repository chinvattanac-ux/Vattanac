
import io
import datetime as dt
from typing import List

import pandas as pd
import streamlit as st

st.set_page_config(page_title="Production Tracking - Monthly Dashboard", layout="wide")

REQUIRED_COLS = [
    "Date", "Product", "Quantity Produced", "Quantity Sold",
    "Cost per Unit ($)", "Selling Price per Unit ($)", "Expiry Date"
]

def ensure_columns(df: pd.DataFrame, cols: List[str]) -> pd.DataFrame:
    out = df.copy()
    for c in cols:
        if c not in out.columns:
            out[c] = pd.Series([None] * len(out))
    return out[cols]

def parse_dates(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    if "Date" in df.columns:
        df["Date"] = pd.to_datetime(df["Date"], errors="coerce")
    if "Expiry Date" in df.columns:
        df["Expiry Date"] = pd.to_datetime(df["Expiry Date"], errors="coerce")
    return df

def coerce_numeric(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    num_cols = ["Quantity Produced", "Quantity Sold", "Cost per Unit ($)", "Selling Price per Unit ($)"]
    for c in num_cols:
        if c in df.columns:
            df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0.0)
    return df

def load_excel(upload) -> dict:
    with pd.ExcelFile(upload) as xls:
        sheets = {name: pd.read_excel(xls, sheet_name=name) for name in xls.sheet_names}
    return sheets

def save_excel(sheets: dict) -> bytes:
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        for name, df in sheets.items():
            if isinstance(df, pd.DataFrame):
                df.to_excel(writer, index=False, sheet_name=name[:31] or "Sheet1")
    buffer.seek(0)
    return buffer.read()

def compute_metrics(plog: pd.DataFrame):
    df = parse_dates(coerce_numeric(plog))
    df["Revenue"] = df["Quantity Sold"] * df["Selling Price per Unit ($)"]
    df["Cost"] = df["Quantity Produced"] * df["Cost per Unit ($)"]
    df["Profit"] = df["Revenue"] - df["Cost"]
    df["Month"] = df["Date"].dt.to_period("M").dt.to_timestamp()
    return df

def make_dashboard_tabs(df: pd.DataFrame):
    kpi1, kpi2, kpi3, kpi4, kpi5 = st.columns(5)
    total_prod = int(df["Quantity Produced"].sum())
    total_sales = int(df["Quantity Sold"].sum())
    total_rev = float(df["Revenue"].sum())
    total_cost = float(df["Cost"].sum())
    total_profit = float(df["Profit"].sum())

    kpi1.metric("Total Production", f"{total_prod:,}")
    kpi2.metric("Total Sales", f"{total_sales:,}")
    kpi3.metric("Total Revenue ($)", f"{total_rev:,.2f}")
    kpi4.metric("Total Cost ($)", f"{total_cost:,.2f}")
    kpi5.metric("Profit ($)", f"{total_profit:,.2f}")

    st.markdown("---")

    tab1, tab2, tab3, tab4 = st.tabs([
        "Monthly Trends", "By Product", "Stock Balance", "Expiry Alerts"
    ])

    with tab1:
        monthly = df.groupby("Month", as_index=False)[["Quantity Produced", "Quantity Sold", "Revenue", "Cost", "Profit"]].sum()
        st.subheader("Production vs Sales (Monthly)")
        st.line_chart(monthly.set_index("Month")[["Quantity Produced", "Quantity Sold"]])
        st.subheader("Revenue, Cost, Profit (Monthly)")
        st.line_chart(monthly.set_index("Month")[["Revenue", "Cost", "Profit"]])

    with tab2:
        by_prod = df.groupby("Product", as_index=False)[["Quantity Sold", "Revenue", "Profit"]].sum().sort_values("Revenue", ascending=False)
        st.subheader("Top Products by Revenue")
        st.bar_chart(by_prod.set_index("Product")["Revenue"])
        st.dataframe(by_prod, use_container_width=True)

    with tab3:
        stock = df.groupby("Product", as_index=False)[["Quantity Produced", "Quantity Sold"]].sum()
        stock["Stock Balance"] = stock["Quantity Produced"] - stock["Quantity Sold"]
        st.subheader("Stock Balance by Product")
        st.bar_chart(stock.set_index("Product")["Stock Balance"])
        st.dataframe(stock.sort_values("Stock Balance", ascending=False), use_container_width=True)

    with tab4:
        today = pd.Timestamp(dt.date.today())
        alerts = df.copy()
        alerts["Days to Expiry"] = (alerts["Expiry Date"] - today).dt.days
        alerts = alerts[alerts["Days to Expiry"].notna()]
        soon = alerts[alerts["Days to Expiry"] <= 30].sort_values("Days to Expiry")
        st.subheader("Expiring within 30 days")
        st.dataframe(soon[["Date","Product","Quantity Produced","Quantity Sold","Expiry Date","Days to Expiry"]], use_container_width=True)

def main():
    st.title("📦 Production Tracking – Monthly Platform")

    uploaded = st.file_uploader("Upload Excel (.xlsx)", type=["xlsx"])
    sheets = {}
    if uploaded is not None:
        sheets = load_excel(uploaded)

    summary_df = None
    for name in ["Summary", "Master Data"]:
        if name in sheets:
            summary_df = sheets[name]
            break

    if "Production Log" in sheets:
        plog = sheets["Production Log"]
    else:
        plog = pd.DataFrame(columns=REQUIRED_COLS)

    plog = ensure_columns(plog, REQUIRED_COLS)
    plog = parse_dates(coerce_numeric(plog))

    st.markdown("### Edit Production Log")
    edited = st.data_editor(
        plog,
        num_rows="dynamic",
        use_container_width=True,
        hide_index=True,
        key="plog_editor"
    )

    if len(edited) > 0:
        df_metrics = compute_metrics(edited)
        make_dashboard_tabs(df_metrics)
    else:
        st.warning("No data. Please add production records.")

    export_sheets = {}
    if summary_df is not None:
        export_sheets["Summary"] = summary_df
    export_sheets["Production Log"] = edited

    if len(edited) > 0:
        metrics_df = compute_metrics(edited)
        monthly = metrics_df.groupby("Month", as_index=False)[["Quantity Produced","Quantity Sold","Revenue","Cost","Profit"]].sum()
        export_sheets["Dashboard_Monthly"] = monthly

    xlsx_bytes = save_excel(export_sheets)
    st.download_button(
        label="Download updated Excel",
        data=xlsx_bytes,
        file_name="Production_Tracking_Updated.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

if __name__ == "__main__":
    main()
