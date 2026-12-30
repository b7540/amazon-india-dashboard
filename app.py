import io
import re
from typing import Dict, List, Optional, Tuple

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

st.set_page_config(
    page_title="Amazon India Dashboard | SAPPhiRE IQ",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown(
    """
    <style>
    .block-container { padding-top: 1.4rem; padding-bottom: 2.5rem; }
    .top-banner {
        background: linear-gradient(135deg, #131921 0%, #1e3a8a 60%, #4f46e5 100%);
        color: #ffffff;
        padding: 1.15rem 1.5rem;
        border-radius: 14px;
        margin-bottom: 1rem;
        border-bottom: 4px solid #ff9900;
    }
    .top-banner .tag {
        color: #ff9900;
        font-size: 0.75rem;
        font-weight: 700;
        letter-spacing: 0.08em;
        text-transform: uppercase;
    }
    .top-banner h1 {
        color: #ffffff;
        font-size: 1.55rem;
        font-weight: 800;
        margin: 0.15rem 0 0.25rem 0;
        padding: 0;
    }
    .top-banner p {
        color: #cbd5e1;
        font-size: 0.86rem;
        margin: 0;
    }
    .kpi-box {
        background: var(--secondary-background-color);
        border: 1px solid rgba(128, 128, 128, 0.22);
        border-radius: 12px;
        padding: 0.9rem 1rem;
        height: 100%;
    }
    .kpi-title {
        font-size: 0.78rem;
        font-weight: 600;
        opacity: 0.75;
        margin-bottom: 0.25rem;
    }
    .kpi-value {
        font-size: 1.4rem;
        font-weight: 800;
        line-height: 1.2;
        font-variant-numeric: tabular-nums;
    }
    .kpi-sub {
        font-size: 0.74rem;
        opacity: 0.72;
        margin-top: 0.3rem;
        font-variant-numeric: tabular-nums;
    }
    .insight-card {
        background: rgba(37, 99, 235, 0.07);
        border-left: 4px solid #2563eb;
        border-radius: 10px;
        padding: 0.85rem 1.1rem;
        margin-bottom: 1rem;
        font-size: 0.92rem;
    }
    .insight-card.loss {
        background: rgba(225, 29, 72, 0.07);
        border-left-color: #e11d48;
    }
    .insight-card.geo {
        background: rgba(5, 150, 105, 0.07);
        border-left-color: #059669;
    }
    .insight-q {
        font-size: 0.74rem;
        font-weight: 700;
        text-transform: uppercase;
        letter-spacing: 0.05em;
        opacity: 0.8;
        margin-bottom: 0.2rem;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


def format_indian_Grouping(num: float, decimals: int = 0) -> str:
    sign = "-" if num < 0 else ""
    num = abs(float(num))
    if decimals > 0:
        whole_str, dec_str = f"{num:.{decimals}f}".split(".")
    else:
        whole_str, dec_str = str(int(round(num))), ""

    if len(whole_str) > 3:
        last3 = whole_str[-3:]
        rest = whole_str[:-3]
        groups = []
        while len(rest) > 2:
            groups.append(rest[-2:])
            rest = rest[:-2]
        if rest:
            groups.append(rest)
        formatted = ",".join(reversed(groups)) + "," + last3
    else:
        formatted = whole_str

    return f"{sign}{formatted}.{dec_str}" if decimals > 0 else f"{sign}{formatted}"


def fmt_inr(val: float, compact: bool = True) -> str:
    if pd.isna(val):
        return "₹0"
    if not compact:
        return f"₹{format_indian_Grouping(val, 0)}"
    abs_v = abs(val)
    sign = "-" if val < 0 else ""
    if abs_v >= 1e7:
        return f"{sign}₹{abs_v / 1e7:.2f} Cr"
    if abs_v >= 1e5:
        return f"{sign}₹{abs_v / 1e5:.2f} L"
    if abs_v >= 1e3:
        return f"{sign}₹{abs_v / 1e3:.1f} K"
    return f"{sign}₹{format_indian_Grouping(abs_v, 0)}"


def fmt_exact_inr(val: float) -> str:
    if pd.isna(val):
        return "₹0"
    return f"₹{format_indian_Grouping(val, 0)}"


def fmt_int(val: float) -> str:
    if pd.isna(val):
        return "0"
    return format_indian_Grouping(val, 0)


def render_kpi_row(items: List[Tuple[str, str, str]]) -> None:
    cols = st.columns(len(items))
    for col, (title, value, sub) in zip(cols, items):
        with col:
            st.markdown(
                f"""
                <div class="kpi-box">
                    <div class="kpi-title">{title}</div>
                    <div class="kpi-value">{value}</div>
                    <div class="kpi-sub">{sub}</div>
                </div>
                """,
                unsafe_allow_html=True,
            )


REQUIRED_FIELDS = {
    "order_id": ("Order ID", ["order_id", "orderid", "order id", "id", "invoice_id"]),
    "order_date": ("Order Date", ["order_date", "orderdate", "order date", "date", "purchase_date"]),
    "category": ("Category", ["category", "product_category", "product category", "dept", "department"]),
    "product": ("Product", ["product", "product_name", "product name", "item", "sku_name"]),
    "quantity": ("Quantity", ["quantity", "qty", "units", "units_sold"]),
    "sales": ("Total Sales (INR)", ["total_sales_inr", "total_sales", "sales_inr", "sales", "revenue", "amount", "order_amount"]),
    "profit": ("Profit (INR)", ["profit_inr", "profit", "net_profit", "margin_inr"]),
    "payment": ("Payment Method", ["payment_method", "payment method", "payment", "payment_mode", "pay_mode"]),
    "fulfillment": ("Fulfillment Method", ["fulfillment", "fulfilment", "fulfillment_method", "fulfilment_method", "shipping_channel"]),
    "status": ("Order Status", ["order_status", "order status", "status", "delivery_status"]),
    "state": ("Ship State", ["ship_state", "ship state", "state", "customer_state", "delivery_state", "region"]),
}

OPTIONAL_FIELDS = {
    "unit_price": ("Unit Price (INR)", ["unit_price_inr", "unit_price", "price"]),
    "discount": ("Discount %", ["discount_pct", "discount", "disc_pct", "discount_%"]),
}


def clean_numeric_series(series: pd.Series) -> pd.Series:
    if pd.api.types.is_numeric_dtype(series):
        return pd.to_numeric(series, errors="coerce").fillna(0.0)
    cleaned = (
        series.astype(str)
        .str.replace("₹", "", regex=False)
        .str.replace("$", "", regex=False)
        .str.replace(",", "", regex=False)
        .str.replace("%", "", regex=False)
        .str.strip()
    )
    return pd.to_numeric(cleaned, errors="coerce").fillna(0.0)


@st.cache_data(show_spinner=False)
def read_raw_file(file_bytes: bytes, file_name: str, sheet_name: Optional[str] = None) -> Tuple[pd.DataFrame, List[str]]:
    lower = file_name.lower()
    buf = io.BytesIO(file_bytes)
    if lower.endswith(".csv"):
        try:
            df = pd.read_csv(buf)
        except UnicodeDecodeError:
            buf.seek(0)
            df = pd.read_csv(buf, encoding="latin1")
        return df, []
    else:
        xl = pd.ExcelFile(buf)
        sheets = xl.sheet_names
        target_sheet = sheet_name if sheet_name in sheets else sheets[0]
        df = xl.parse(target_sheet)
        return df, sheets


def auto_match_column(columns: List[str], candidates: List[str]) -> Optional[str]:
    norm_map = {re.sub(r"[^a-z0-9]+", "_", str(c).strip().lower()).strip("_"): c for c in columns}
    for cand in candidates:
        norm_cand = re.sub(r"[^a-z0-9]+", "_", cand.lower()).strip("_")
        if norm_cand in norm_map:
            return norm_map[norm_cand]
    for norm_col, orig_col in norm_map.items():
        for cand in candidates:
            norm_cand = re.sub(r"[^a-z0-9]+", "_", cand.lower()).strip("_")
            if norm_cand and norm_cand in norm_col:
                return orig_col
    return None


def classify_order_status(raw_status: pd.Series) -> pd.Series:
    s = raw_status.astype(str).str.strip()
    low = s.str.lower()
    out = pd.Series("Other", index=raw_status.index)
    out[low.str.contains("deliver|complete", regex=True, na=False)] = "Delivered"
    out[low.str.contains("ship|transit|dispatch|out for", regex=True, na=False)] = "Shipped"
    out[low.str.contains("return|refund|rto", regex=True, na=False)] = "Returned"
    out[low.str.contains("cancel|reject|fail", regex=True, na=False)] = "Cancelled"
    return out


INDIA_STATE_COORDS: Dict[str, Tuple[float, float]] = {
    "andhra pradesh": (15.9129, 79.7400),
    "assam": (26.2006, 92.9376),
    "bihar": (25.0961, 85.3131),
    "chhattisgarh": (21.2787, 81.8661),
    "delhi": (28.6139, 77.2090),
    "new delhi": (28.6139, 77.2090),
    "goa": (15.2993, 74.1240),
    "gujarat": (22.2587, 71.1924),
    "haryana": (29.0588, 76.0856),
    "himachal pradesh": (31.1048, 77.1734),
    "jharkhand": (23.6102, 85.2799),
    "karnataka": (15.3173, 75.7139),
    "kerala": (10.8505, 76.2711),
    "madhya pradesh": (22.9734, 78.6569),
    "maharashtra": (19.7515, 75.7139),
    "odisha": (20.9517, 85.0985),
    "punjab": (31.1471, 75.3412),
    "rajasthan": (27.0238, 74.2179),
    "tamil nadu": (11.1271, 78.6569),
    "telangana": (18.1124, 79.0193),
    "uttar pradesh": (26.8467, 80.9462),
    "uttarakhand": (30.0668, 79.0193),
    "west bengal": (22.9868, 87.8550),
    "chandigarh": (30.7333, 76.7794),
    "jammu & kashmir": (33.7782, 76.5762),
}


def build_summary_excel(df: pd.DataFrame) -> bytes:
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        monthly = (
            df.groupby("_year_month", as_index=False)
            .agg(
                Orders=("_order_id", "count"),
                Units_Sold=("_qty", "sum"),
                Total_Sales_INR=("_sales", "sum"),
                Total_Profit_INR=("_profit", "sum"),
            )
            .rename(columns={"_year_month": "Month"})
        )
        monthly["Profit_Margin_Pct"] = (monthly["Total_Profit_INR"] / monthly["Total_Sales_INR"].replace(0, pd.NA) * 100).fillna(0).round(2)
        monthly.to_excel(writer, index=False, sheet_name="Monthly_Trend")

        cat_df = (
            df.groupby("_category", as_index=False)
            .agg(
                Orders=("_order_id", "count"),
                Units_Sold=("_qty", "sum"),
                Total_Sales_INR=("_sales", "sum"),
                Total_Profit_INR=("_profit", "sum"),
            )
            .sort_values("Total_Sales_INR", ascending=False)
            .rename(columns={"_category": "Category"})
        )
        cat_df.to_excel(writer, index=False, sheet_name="Category_Summary")

        prod_df = (
            df.groupby(["_product", "_category"], as_index=False)
            .agg(
                Orders=("_order_id", "count"),
                Units_Sold=("_qty", "sum"),
                Total_Sales_INR=("_sales", "sum"),
                Total_Profit_INR=("_profit", "sum"),
            )
            .sort_values("Total_Sales_INR", ascending=False)
            .rename(columns={"_product": "Product", "_category": "Category"})
        )
        prod_df.to_excel(writer, index=False, sheet_name="Product_Summary")

        state_df = (
            df.groupby("_state", as_index=False)
            .agg(
                Orders=("_order_id", "count"),
                Units_Sold=("_qty", "sum"),
                Total_Sales_INR=("_sales", "sum"),
                Total_Profit_INR=("_profit", "sum"),
            )
            .sort_values("Total_Sales_INR", ascending=False)
            .rename(columns={"_state": "State"})
        )
        state_df.to_excel(writer, index=False, sheet_name="State_Summary")
    return output.getvalue()


st.markdown(
    """
    <div class="top-banner">
        <div class="tag">SAPPhiRE IQ • Dynamic Python Analytics</div>
        <h1>Amazon India Management Dashboard</h1>
        <p>Upload any Order Excel (.xlsx) or CSV dataset to dynamically analyze Sales, Profit, Categories, Products, Order Status, Payments, Fulfillment &amp; Geographic Performance.</p>
    </div>
    """,
    unsafe_allow_html=True,
)

with st.sidebar:
    st.header("📂 1. Upload Dataset")
    uploaded_file = st.file_uploader(
        "Upload Excel (.xlsx) or CSV file",
        type=["xlsx", "xls", "csv"],
        help="No data is hardcoded. Upload your Amazon India orders file to generate the dashboard.",
    )

if uploaded_file is None:
    st.info("👆 **Upload an Excel (`.xlsx`) or CSV (`.csv`) dataset** using the uploader below or in the left sidebar to begin your analysis.")
    center_upload = st.file_uploader(
        "Drag and drop your Amazon India Orders file here (.xlsx or .csv)",
        type=["xlsx", "xls", "csv"],
        key="main_uploader",
    )
    if center_upload is not None:
        uploaded_file = center_upload

if uploaded_file is None:
    with st.expander("📋 Expected Dataset Columns (Auto-Detected)", expanded=True):
        st.markdown(
            """
            The app automatically detects and cleans your columns upon upload (zero hardcoded values):
            - **Order Details**: `Order_ID`, `Order_Date`, `Order_Status`
            - **Product Hierarchy**: `Category`, `Product`, `Quantity` *(optional: `Unit_Price_INR`, `Discount_Pct`)*
            - **Financials**: `Total_Sales_INR`, `Profit_INR`
            - **Channels & Geography**: `Payment_Method`, `Fulfillment`, `Ship_State`
            """
        )
    st.stop()

file_bytes = uploaded_file.getvalue()
_, sheet_list = read_raw_file(file_bytes, uploaded_file.name)

selected_sheet = None
if len(sheet_list) > 1:
    with st.sidebar:
        selected_sheet = st.selectbox("Select Worksheet", sheet_list)

raw_df, _ = read_raw_file(file_bytes, uploaded_file.name, selected_sheet)
if raw_df.empty:
    st.error("The uploaded file contains no rows. Please upload a non-empty dataset.")
    st.stop()

cols_available = list(raw_df.columns)
auto_map = {k: auto_match_column(cols_available, cands) for k, (_, cands) in REQUIRED_FIELDS.items()}
opt_map = {k: auto_match_column(cols_available, cands) for k, (_, cands) in OPTIONAL_FIELDS.items()}
missing_keys = [k for k, v in auto_map.items() if v is None]

with st.sidebar:
    with st.expander("⚙️ Column Mapping", expanded=bool(missing_keys)):
        st.caption("Verify or adjust how uploaded columns map to dashboard metrics:")
        col_mapping: Dict[str, Optional[str]] = {}
        for k, (label, _) in REQUIRED_FIELDS.items():
            default_idx = cols_available.index(auto_map[k]) if auto_map[k] in cols_available else 0
            col_mapping[k] = st.selectbox(label, options=cols_available, index=default_idx, key=f"map_{k}")
        for k, (label, _) in OPTIONAL_FIELDS.items():
            opts = ["(None)"] + cols_available
            default_idx = opts.index(opt_map[k]) if opt_map[k] in opts else 0
            picked = st.selectbox(f"{label} (Optional)", options=opts, index=default_idx, key=f"map_opt_{k}")
            col_mapping[k] = None if picked == "(None)" else picked

df = raw_df.copy()
df["_order_id"] = df[col_mapping["order_id"]].astype(str).str.strip()
df["_date"] = pd.to_datetime(df[col_mapping["order_date"]], errors="coerce")
df = df.dropna(subset=["_date"]).copy()

if df.empty:
    st.error("Could not parse valid dates from the selected Order Date column. Check Column Mapping in the sidebar.")
    st.stop()

df["_category"] = df[col_mapping["category"]].fillna("Uncategorized").astype(str).str.strip()
df["_product"] = df[col_mapping["product"]].fillna("Unknown Product").astype(str).str.strip()
df["_qty"] = clean_numeric_series(df[col_mapping["quantity"]])
df["_sales"] = clean_numeric_series(df[col_mapping["sales"]])
df["_profit"] = clean_numeric_series(df[col_mapping["profit"]])
df["_payment"] = df[col_mapping["payment"]].fillna("Unknown").astype(str).str.strip()
df["_fulfillment"] = df[col_mapping["fulfillment"]].fillna("Unknown").astype(str).str.strip()
df["_status_raw"] = df[col_mapping["status"]].fillna("Unknown").astype(str).str.strip()
df["_status_bucket"] = classify_order_status(df["_status_raw"])
df["_state"] = df[col_mapping["state"]].fillna("Unknown").astype(str).str.strip()

df["_year"] = df["_date"].dt.year
df["_year_month"] = df["_date"].dt.strftime("%Y-%m")
df["_year_quarter"] = df["_date"].dt.year.astype(str) + "-Q" + df["_date"].dt.quarter.astype(str)

with st.sidebar:
    st.divider()
    st.header("🎛️ 2. Display & Filters")
    compact_currency = st.toggle("Use Cr / Lakh Format (₹)", value=True, help="Switch between ₹ Cr / Lakh and exact Rupee numbers")

    all_years = sorted(df["_year"].unique().tolist())
    sel_years = st.multiselect("Year", options=all_years, default=all_years)

    min_d, max_d = df["_date"].min().date(), df["_date"].max().date()
    date_range = st.date_input("Date Range", value=(min_d, max_d), min_value=min_d, max_value=max_d)

    all_cats = sorted(df["_category"].unique().tolist())
    sel_cats = st.multiselect("Category", options=all_cats, default=all_cats)

    all_statuses = sorted(df["_status_raw"].unique().tolist())
    sel_statuses = st.multiselect("Order Status", options=all_statuses, default=all_statuses)

    all_states = sorted(df["_state"].unique().tolist())
    sel_states = st.multiselect("Ship State", options=all_states, default=all_states)

    all_fuls = sorted(df["_fulfillment"].unique().tolist())
    sel_fuls = st.multiselect("Fulfillment Method", options=all_fuls, default=all_fuls)

    all_pays = sorted(df["_payment"].unique().tolist())
    sel_pays = st.multiselect("Payment Method", options=all_pays, default=all_pays)

mask = (
    df["_year"].isin(sel_years)
    & df["_category"].isin(sel_cats)
    & df["_status_raw"].isin(sel_statuses)
    & df["_state"].isin(sel_states)
    & df["_fulfillment"].isin(sel_fuls)
    & df["_payment"].isin(sel_pays)
)
if isinstance(date_range, (list, tuple)) and len(date_range) == 2:
    start_d, end_d = pd.to_datetime(date_range[0]), pd.to_datetime(date_range[1]) + pd.Timedelta(days=1) - pd.Timedelta(seconds=1)
    mask = mask & (df["_date"] >= start_d) & (df["_date"] <= end_d)

fdf = df.loc[mask].copy()

with st.sidebar:
    st.caption(f"**Active Records:** {fmt_int(len(fdf))} of {fmt_int(len(df))} uploaded orders")

if fdf.empty:
    st.warning("No orders match the current sidebar filter selection. Adjust one or more filters in the left sidebar.")
    st.stop()

tab1, tab2, tab3, tab4, tab5 = st.tabs(
    [
        "1) Overall Sales & Profit",
        "2) Category & Products",
        "3) Order Status & Revenue Loss",
        "4) Payment, Fulfillment & Geography",
        "5) Data Explorer & Export",
    ]
)

with tab1:
    total_sales = float(fdf["_sales"].sum())
    total_profit = float(fdf["_profit"].sum())
    total_orders = int(len(fdf))
    total_units = float(fdf["_qty"].sum())
    aov = total_sales / total_orders if total_orders else 0.0
    profit_margin = (total_profit / total_sales * 100) if total_sales else 0.0

    realized_mask = fdf["_status_bucket"].isin(["Delivered", "Shipped"])
    realized_sales = float(fdf.loc[realized_mask, "_sales"].sum())
    realized_margin = (total_profit / realized_sales * 100) if realized_sales else 0.0

    monthly_agg = (
        fdf.groupby("_year_month", as_index=False)
        .agg(Sales=("_sales", "sum"), Profit=("_profit", "sum"), Orders=("_order_id", "count"), Units=("_qty", "sum"))
        .sort_values("_year_month")
    )
    peak_row = monthly_agg.loc[monthly_agg["Sales"].idxmax()]

    st.markdown(
        f"""
        <div class="insight-card">
            <div class="insight-q">Business Question 1 • How is the business performing overall?</div>
            Across <strong>{fmt_int(total_orders)} orders</strong> ({fmt_int(total_units)} units sold) from <strong>{uploaded_file.name}</strong>,
            total sales reached <strong>{fmt_inr(total_sales, compact_currency)}</strong>
            (<strong>{fmt_inr(realized_sales, compact_currency)}</strong> net realized from active/delivered orders)
            with <strong>{fmt_inr(total_profit, compact_currency)}</strong> in total profit
            (<strong>{profit_margin:.2f}%</strong> overall profit margin; <strong>{realized_margin:.2f}%</strong> on realized sales).
            Monthly sales peaked in <strong>{peak_row['_year_month']}</strong> at <strong>{fmt_inr(peak_row['Sales'], compact_currency)}</strong>.
        </div>
        """,
        unsafe_allow_html=True,
    )

    render_kpi_row(
        [
            ("Total Sales", fmt_inr(total_sales, compact_currency), f"Exact: {fmt_exact_inr(total_sales)}"),
            ("Total Profit", fmt_inr(total_profit, compact_currency), f"Exact: {fmt_exact_inr(total_profit)}"),
            ("Total Orders", fmt_int(total_orders), f"{fmt_int(realized_mask.sum())} Delivered / Shipped"),
            ("Total Units Sold", fmt_int(total_units), f"{total_units / total_orders:.2f} units / order"),
            ("Average Order Value", fmt_exact_inr(aov), f"Realized Sales: {fmt_inr(realized_sales, True)}"),
            ("Profit Margin %", f"{profit_margin:.2f}%", f"{realized_margin:.2f}% on realized sales"),
        ]
    )

    st.write("")
    c_left, c_right = st.columns([2.2, 1])

    with c_left:
        gran = st.radio(
            "Trend Granularity",
            options=["Monthly", "Quarterly", "Yearly"],
            horizontal=True,
            label_visibility="collapsed",
        )
        g_col = "_year_month" if gran == "Monthly" else "_year_quarter" if gran == "Quarterly" else "_year"
        trend_df = (
            fdf.groupby(g_col, as_index=False)
            .agg(Sales=("_sales", "sum"), Profit=("_profit", "sum"), Orders=("_order_id", "count"))
            .sort_values(g_col)
        )
        trend_df["Period"] = trend_df[g_col].astype(str)
        trend_df["Margin_Pct"] = (trend_df["Profit"] / trend_df["Sales"].replace(0, pd.NA) * 100).fillna(0)

        fig_trend = go.Figure()
        fig_trend.add_trace(
            go.Bar(
                x=trend_df["Period"],
                y=trend_df["Sales"],
                name="Total Sales (₹)",
                marker_color="#2563eb",
                opacity=0.85,
                customdata=trend_df[["Orders", "Margin_Pct"]],
                hovertemplate="<b>%{x}</b><br>Sales: ₹%{y:,.2f}<br>Orders: %{customdata[0]:,}<extra></extra>",
            )
        )
        fig_trend.add_trace(
            go.Scatter(
                x=trend_df["Period"],
                y=trend_df["Profit"],
                name="Total Profit (₹)",
                mode="lines+markers",
                line=dict(color="#10b981", width=3),
                marker=dict(size=7, color="#10b981"),
                customdata=trend_df[["Margin_Pct"]],
                hovertemplate="<b>%{x}</b><br>Profit: ₹%{y:,.2f}<br>Margin: %{customdata[0]:.2f}%<extra></extra>",
            )
        )
        fig_trend.update_layout(
            title=f"{gran} Sales & Profit Trend",
            xaxis_title=gran,
            yaxis_title="Amount (INR ₹)",
            xaxis=dict(type="category"),
            legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
            height=400,
            margin=dict(l=20, r=20, t=55, b=30),
            hovermode="x unified",
        )
        st.plotly_chart(fig_trend, use_container_width=True)

    with c_right:
        st.subheader("Yearly Performance Summary")
        yr_summary = (
            fdf.groupby("_year", as_index=False)
            .agg(
                Months=("_year_month", "nunique"),
                Orders=("_order_id", "count"),
                Units=("_qty", "sum"),
                Sales=("_sales", "sum"),
                Profit=("_profit", "sum"),
            )
            .sort_values("_year")
        )
        yr_summary["Monthly_Avg_Sales"] = yr_summary["Sales"] / yr_summary["Months"].replace(0, 1)
        yr_summary["Margin_%"] = (yr_summary["Profit"] / yr_summary["Sales"].replace(0, pd.NA) * 100).fillna(0)

        disp_yr = pd.DataFrame(
            {
                "Year": yr_summary["_year"].astype(str),
                "Active Mos": yr_summary["Months"],
                "Orders": yr_summary["Orders"].map(fmt_int),
                "Total Sales": yr_summary["Sales"].map(lambda v: fmt_inr(v, compact_currency)),
                "Total Profit": yr_summary["Profit"].map(lambda v: fmt_inr(v, compact_currency)),
                "Avg Sales / Mo": yr_summary["Monthly_Avg_Sales"].map(lambda v: fmt_inr(v, compact_currency)),
                "Margin %": yr_summary["Margin_%"].map(lambda v: f"{v:.2f}%"),
            }
        )
        st.dataframe(disp_yr, use_container_width=True, hide_index=True)

with tab2:
    cat_agg = (
        fdf.groupby("_category", as_index=False)
        .agg(
            Sales=("_sales", "sum"),
            Profit=("_profit", "sum"),
            Units=("_qty", "sum"),
            Orders=("_order_id", "count"),
        )
        .sort_values("Sales", ascending=False)
    )
    cat_agg["Sales_Share_%"] = (cat_agg["Sales"] / cat_agg["Sales"].sum() * 100) if cat_agg["Sales"].sum() else 0.0
    cat_agg["Margin_%"] = (cat_agg["Profit"] / cat_agg["Sales"].replace(0, pd.NA) * 100).fillna(0)

    prod_agg = (
        fdf.groupby(["_product", "_category"], as_index=False)
        .agg(
            Sales=("_sales", "sum"),
            Profit=("_profit", "sum"),
            Units=("_qty", "sum"),
            Orders=("_order_id", "count"),
        )
        .sort_values("Sales", ascending=False)
    )
    prod_agg["Margin_%"] = (prod_agg["Profit"] / prod_agg["Sales"].replace(0, pd.NA) * 100).fillna(0)

    top_cat = cat_agg.iloc[0]
    top_prod = prod_agg.iloc[0]
    low_prod = prod_agg.iloc[-1]

    st.markdown(
        f"""
        <div class="insight-card">
            <div class="insight-q">Business Question 2 • Which products and categories are driving the business?</div>
            <strong>{top_cat['_category']}</strong> is the primary revenue driver at <strong>{fmt_inr(top_cat['Sales'], compact_currency)}</strong>
            (<strong>{top_cat['Sales_Share_%']:.1f}%</strong> of sales) and <strong>{fmt_inr(top_cat['Profit'], compact_currency)}</strong> in profit,
            led by <strong>{top_prod['_product']}</strong> ({fmt_inr(top_prod['Sales'], compact_currency)}).
            At the other end, <strong>{low_prod['_product']}</strong> ({fmt_inr(low_prod['Sales'], compact_currency)}) has the lowest revenue contribution and may benefit from bundling or visibility campaigns.
        </div>
        """,
        unsafe_allow_html=True,
    )

    c1, c2, c3 = st.columns(3)
    with c1:
        fig_cs = px.bar(
            cat_agg.sort_values("Sales", ascending=True),
            x="Sales",
            y="_category",
            orientation="h",
            title="Category-wise Sales",
            color="_category",
            text=cat_agg.sort_values("Sales", ascending=True)["Sales"].map(lambda v: fmt_inr(v, True)),
            color_discrete_sequence=px.colors.qualitative.Bold,
        )
        fig_cs.update_traces(textposition="outside", cliponaxis=False)
        fig_cs.update_layout(showlegend=False, yaxis_title="", xaxis_title="Sales (₹)", height=340, margin=dict(l=10, r=45, t=45, b=20))
        st.plotly_chart(fig_cs, use_container_width=True)

    with c2:
        fig_cp = px.bar(
            cat_agg.sort_values("Profit", ascending=True),
            x="Profit",
            y="_category",
            orientation="h",
            title="Category-wise Profit",
            text=cat_agg.sort_values("Profit", ascending=True)["Profit"].map(lambda v: fmt_inr(v, True)),
            color_discrete_sequence=["#10b981"],
        )
        fig_cp.update_traces(textposition="outside", cliponaxis=False)
        fig_cp.update_layout(showlegend=False, yaxis_title="", xaxis_title="Profit (₹)", height=340, margin=dict(l=10, r=45, t=45, b=20))
        st.plotly_chart(fig_cp, use_container_width=True)

    with c3:
        fig_cu = px.bar(
            cat_agg.sort_values("Units", ascending=True),
            x="Units",
            y="_category",
            orientation="h",
            title="Category-wise Units Sold",
            text=cat_agg.sort_values("Units", ascending=True)["Units"].map(fmt_int),
            color_discrete_sequence=["#6366f1"],
        )
        fig_cu.update_traces(textposition="outside", cliponaxis=False)
        fig_cu.update_layout(showlegend=False, yaxis_title="", xaxis_title="Units Sold", height=340, margin=dict(l=10, r=45, t=45, b=20))
        st.plotly_chart(fig_cu, use_container_width=True)

    p_ctrl1, p_ctrl2 = st.columns([2, 1])
    with p_ctrl1:
        prod_view = st.radio(
            "Product View",
            options=["Top 10 Products by Sales", "Bottom 10 Products (Needs Attention)", "All Products"],
            horizontal=True,
        )
    with p_ctrl2:
        prod_metric = st.selectbox("Rank Metric", ["Sales", "Profit", "Units", "Orders"])

    ranked_prods = prod_agg.sort_values(prod_metric, ascending=(prod_view.startswith("Bottom")))
    if not prod_view.startswith("All"):
        ranked_prods = ranked_prods.head(10)

    p_chart_col, p_tbl_col = st.columns([1.35, 1.15])
    with p_chart_col:
        plot_p = ranked_prods.iloc[::-1]
        fig_top_p = px.bar(
            plot_p,
            x=prod_metric,
            y="_product",
            color="_category",
            orientation="h",
            title=f"{prod_view} ({prod_metric})",
            text=plot_p[prod_metric].map(lambda v: fmt_inr(v, True) if prod_metric in ("Sales", "Profit") else fmt_int(v)),
            color_discrete_sequence=px.colors.qualitative.Bold,
        )
        fig_top_p.update_traces(textposition="outside", cliponaxis=False)
        fig_top_p.update_layout(
            yaxis_title="",
            xaxis_title=prod_metric,
            legend_title="Category",
            height=max(380, len(ranked_prods) * 28 + 90),
            margin=dict(l=10, r=55, t=45, b=20),
        )
        st.plotly_chart(fig_top_p, use_container_width=True)

    with p_tbl_col:
        st.markdown("##### Product Performance Table")
        disp_prod = pd.DataFrame(
            {
                "Product": ranked_prods["_product"],
                "Category": ranked_prods["_category"],
                "Sales": ranked_prods["Sales"].map(lambda v: fmt_inr(v, compact_currency)),
                "Profit": ranked_prods["Profit"].map(lambda v: fmt_inr(v, compact_currency)),
                "Margin %": ranked_prods["Margin_%"].map(lambda v: f"{v:.2f}%"),
                "Units": ranked_prods["Units"].map(fmt_int),
                "Orders": ranked_prods["Orders"].map(fmt_int),
            }
        )
        st.dataframe(disp_prod, use_container_width=True, hide_index=True, height=380)

with tab3:
    n_tot = len(fdf)
    deliv_df = fdf[fdf["_status_bucket"] == "Delivered"]
    ship_df = fdf[fdf["_status_bucket"] == "Shipped"]
    ret_df = fdf[fdf["_status_bucket"] == "Returned"]
    can_df = fdf[fdf["_status_bucket"] == "Cancelled"]

    n_deliv, n_ship, n_ret, n_can = len(deliv_df), len(ship_df), len(ret_df), len(can_df)
    ret_rate = (n_ret / n_tot * 100) if n_tot else 0.0
    can_rate = (n_can / n_tot * 100) if n_tot else 0.0
    ret_loss = float(ret_df["_sales"].sum())
    can_loss = float(can_df["_sales"].sum())
    tot_loss = ret_loss + can_loss

    st.markdown(
        f"""
        <div class="insight-card loss">
            <div class="insight-q">Business Question 3 • How many orders are successfully completed and how many are being lost?</div>
            <strong>{(n_deliv + n_ship) / n_tot * 100:.2f}%</strong> of orders ({fmt_int(n_deliv + n_ship)}) are Delivered or Shipped,
            while <strong>{fmt_int(n_ret + n_can)} orders ({ret_rate + can_rate:.2f}%)</strong> were lost to Returns ({ret_rate:.2f}%)
            and Cancellations ({can_rate:.2f}%)—representing <strong>{fmt_inr(tot_loss, compact_currency)}</strong>
            ({fmt_exact_inr(tot_loss)}) in uncaptured revenue.
        </div>
        """,
        unsafe_allow_html=True,
    )

    render_kpi_row(
        [
            ("Delivered Orders", fmt_int(n_deliv), f"{n_deliv / n_tot * 100:.1f}% • {fmt_inr(deliv_df['_sales'].sum(), True)}"),
            ("Shipped Orders", fmt_int(n_ship), f"{n_ship / n_tot * 100:.1f}% • {fmt_inr(ship_df['_sales'].sum(), True)}"),
            ("Returned Orders", fmt_int(n_ret), f"Lost: {fmt_inr(ret_loss, compact_currency)}"),
            ("Cancelled Orders", fmt_int(n_can), f"Lost: {fmt_inr(can_loss, compact_currency)}"),
            ("Return Rate %", f"{ret_rate:.2f}%", f"{fmt_int(n_ret)} of {fmt_int(n_tot)} orders"),
            ("Cancellation Rate %", f"{can_rate:.2f}%", f"Total Lost: {fmt_inr(tot_loss, compact_currency)}"),
        ]
    )

    st.write("")
    s_col1, s_col2 = st.columns([1, 1.5])

    with s_col1:
        st_dist = (
            fdf.groupby("_status_raw", as_index=False)
            .agg(Orders=("_order_id", "count"), Sales=("_sales", "sum"))
            .sort_values("Orders", ascending=False)
        )
        color_map = {"Delivered": "#10b981", "Shipped": "#0284c7", "Returned": "#f59e0b", "Cancelled": "#e11d48"}
        fig_donut = px.pie(
            st_dist,
            names="_status_raw",
            values="Orders",
            hole=0.56,
            title="Customer Order Status Distribution",
            color="_status_raw",
            color_discrete_map=color_map,
        )
        fig_donut.update_traces(textinfo="percent+label")
        fig_donut.update_layout(height=380, margin=dict(l=10, r=10, t=50, b=10), showlegend=True)
        st.plotly_chart(fig_donut, use_container_width=True)

    with s_col2:
        loss_view = st.radio(
            "Category Loss Metric",
            options=["Order Count (Returned vs Cancelled)", "Loss Rate %", "Revenue Lost (₹)"],
            horizontal=True,
        )
        cat_status = []
        for cat_name, grp in fdf.groupby("_category"):
            c_tot = len(grp)
            c_ret = grp[grp["_status_bucket"] == "Returned"]
            c_can = grp[grp["_status_bucket"] == "Cancelled"]
            cat_status.append(
                {
                    "Category": cat_name,
                    "Total_Orders": c_tot,
                    "Returned_Orders": len(c_ret),
                    "Cancelled_Orders": len(c_can),
                    "Return_Rate_%": len(c_ret) / c_tot * 100 if c_tot else 0.0,
                    "Cancel_Rate_%": len(c_can) / c_tot * 100 if c_tot else 0.0,
                    "Returned_Revenue": float(c_ret["_sales"].sum()),
                    "Cancelled_Revenue": float(c_can["_sales"].sum()),
                    "Total_Revenue_Lost": float(c_ret["_sales"].sum() + c_can["_sales"].sum()),
                }
            )
        cat_loss_df = pd.DataFrame(cat_status).sort_values("Total_Revenue_Lost", ascending=False)

        if loss_view.startswith("Order Count"):
            y_cols, y_lbl = ["Returned_Orders", "Cancelled_Orders"], "Orders"
        elif loss_view.startswith("Loss Rate"):
            y_cols, y_lbl = ["Return_Rate_%", "Cancel_Rate_%"], "Rate (%)"
        else:
            y_cols, y_lbl = ["Returned_Revenue", "Cancelled_Revenue"], "Revenue Lost (₹)"

        fig_loss = go.Figure()
        fig_loss.add_trace(go.Bar(name="Returned", x=cat_loss_df["Category"], y=cat_loss_df[y_cols[0]], marker_color="#f59e0b"))
        fig_loss.add_trace(go.Bar(name="Cancelled", x=cat_loss_df["Category"], y=cat_loss_df[y_cols[1]], marker_color="#e11d48"))
        fig_loss.update_layout(
            barmode="group",
            title="Category-wise Returns & Cancellations",
            yaxis_title=y_lbl,
            xaxis_title="",
            height=340,
            margin=dict(l=15, r=15, t=45, b=20),
            legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
        )
        st.plotly_chart(fig_loss, use_container_width=True)

    disp_loss = pd.DataFrame(
        {
            "Category": cat_loss_df["Category"],
            "Total Orders": cat_loss_df["Total_Orders"].map(fmt_int),
            "Returned Orders": cat_loss_df["Returned_Orders"].map(fmt_int),
            "Return Rate %": cat_loss_df["Return_Rate_%"].map(lambda v: f"{v:.2f}%"),
            "Cancelled Orders": cat_loss_df["Cancelled_Orders"].map(fmt_int),
            "Cancellation Rate %": cat_loss_df["Cancel_Rate_%"].map(lambda v: f"{v:.2f}%"),
            "Revenue Lost (Returns)": cat_loss_df["Returned_Revenue"].map(lambda v: fmt_inr(v, compact_currency)),
            "Revenue Lost (Cancellations)": cat_loss_df["Cancelled_Revenue"].map(lambda v: fmt_inr(v, compact_currency)),
            "Total Revenue Lost": cat_loss_df["Total_Revenue_Lost"].map(lambda v: fmt_inr(v, compact_currency)),
        }
    )
    st.dataframe(disp_loss, use_container_width=True, hide_index=True)

with tab4:
    pay_agg = (
        fdf.groupby("_payment", as_index=False)
        .agg(Sales=("_sales", "sum"), Profit=("_profit", "sum"), Orders=("_order_id", "count"))
        .sort_values("Sales", ascending=False)
    )
    ful_agg = (
        fdf.groupby("_fulfillment", as_index=False)
        .agg(Sales=("_sales", "sum"), Profit=("_profit", "sum"), Orders=("_order_id", "count"))
        .sort_values("Sales", ascending=False)
    )
    state_agg = (
        fdf.groupby("_state", as_index=False)
        .agg(Sales=("_sales", "sum"), Profit=("_profit", "sum"), Orders=("_order_id", "count"), Units=("_qty", "sum"))
        .sort_values("Sales", ascending=False)
    )
    state_agg["Sales_Share_%"] = (state_agg["Sales"] / state_agg["Sales"].sum() * 100) if state_agg["Sales"].sum() else 0.0

    st.markdown(
        f"""
        <div class="insight-card geo">
            <div class="insight-q">Business Question 4 • Which payment methods, fulfillment methods and states are generating business?</div>
            <strong>{pay_agg.iloc[0]['_payment']}</strong> leads payment modes with <strong>{fmt_inr(pay_agg.iloc[0]['Sales'], compact_currency)}</strong> in sales
            and <strong>{fmt_inr(pay_agg.iloc[0]['Profit'], compact_currency)}</strong> in profit.
            <strong>{ful_agg.iloc[0]['_fulfillment']}</strong> drives <strong>{ful_agg.iloc[0]['Orders'] / len(fdf) * 100:.1f}%</strong> of orders
            ({fmt_inr(ful_agg.iloc[0]['Sales'], compact_currency)} sales).
            Geographically, <strong>{state_agg.iloc[0]['_state']}</strong> is the #1 market with
            <strong>{fmt_inr(state_agg.iloc[0]['Sales'], compact_currency)}</strong> in sales and <strong>{fmt_int(state_agg.iloc[0]['Orders'])}</strong> orders.
        </div>
        """,
        unsafe_allow_html=True,
    )

    pf_col1, pf_col2 = st.columns(2)
    with pf_col1:
        pay_plot = pay_agg.sort_values("Sales", ascending=True)
        fig_pay = go.Figure()
        fig_pay.add_trace(go.Bar(y=pay_plot["_payment"], x=pay_plot["Sales"], name="Sales (₹)", orientation="h", marker_color="#2563eb"))
        fig_pay.add_trace(go.Bar(y=pay_plot["_payment"], x=pay_plot["Profit"], name="Profit (₹)", orientation="h", marker_color="#10b981"))
        fig_pay.update_layout(
            barmode="group",
            title="Sales & Profit by Payment Method",
            xaxis_title="Amount (₹)",
            yaxis_title="",
            height=350,
            margin=dict(l=10, r=20, t=50, b=20),
            legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
        )
        st.plotly_chart(fig_pay, use_container_width=True)

    with pf_col2:
        ful_plot = ful_agg.sort_values("Sales", ascending=True)
        fig_ful = go.Figure()
        fig_ful.add_trace(go.Bar(y=ful_plot["_fulfillment"], x=ful_plot["Sales"], name="Sales (₹)", orientation="h", marker_color="#7c3aed"))
        fig_ful.add_trace(go.Bar(y=ful_plot["_fulfillment"], x=ful_plot["Profit"], name="Profit (₹)", orientation="h", marker_color="#10b981"))
        fig_ful.update_layout(
            barmode="group",
            title="Sales & Profit by Fulfillment Method",
            xaxis_title="Amount (₹)",
            yaxis_title="",
            height=350,
            margin=dict(l=10, r=20, t=50, b=20),
            legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
        )
        st.plotly_chart(fig_ful, use_container_width=True)

    st.subheader("Geographic Performance (State-wise Sales, Profit & Orders)")
    geo_metric = st.radio("Select State Comparison Metric", ["Sales", "Profit", "Orders"], horizontal=True)

    g_col1, g_col2 = st.columns([1.15, 1.35])
    with g_col1:
        map_rows = []
        for _, row in state_agg.iterrows():
            coords = INDIA_STATE_COORDS.get(str(row["_state"]).strip().lower())
            if coords:
                map_rows.append(
                    {
                        "State": row["_state"],
                        "lat": coords[0],
                        "lon": coords[1],
                        "Sales": row["Sales"],
                        "Profit": row["Profit"],
                        "Orders": row["Orders"],
                        "Metric": row[geo_metric],
                    }
                )
        if map_rows:
            map_df = pd.DataFrame(map_rows)
            fig_map = px.scatter_geo(
                map_df,
                lat="lat",
                lon="lon",
                size="Metric",
                color="Metric",
                hover_name="State",
                hover_data={"Sales": ":,.2f", "Profit": ":,.2f", "Orders": ":,", "lat": False, "lon": False, "Metric": False},
                size_max=34,
                color_continuous_scale="Blues",
                title=f"India State Map — {geo_metric}",
            )
            fig_map.update_geos(
                visible=True,
                resolution=50,
                showcountries=True,
                countrycolor="#94a3b8",
                showcoastlines=True,
                coastlinecolor="#94a3b8",
                showland=True,
                landcolor="#f8fafc",
                lataxis_range=[6, 37],
                lonaxis_range=[67, 98],
            )
            fig_map.update_layout(height=420, margin=dict(l=0, r=0, t=45, b=0), coloraxis_showscale=False)
            st.plotly_chart(fig_map, use_container_width=True)
        else:
            fig_st_bar = px.bar(
                state_agg.sort_values(geo_metric, ascending=True),
                x=geo_metric,
                y="_state",
                orientation="h",
                title=f"State-wise {geo_metric}",
                color_discrete_sequence=["#2563eb"],
            )
            st.plotly_chart(fig_st_bar, use_container_width=True)

    with g_col2:
        st_sorted = state_agg.sort_values(geo_metric, ascending=False)
        disp_state = pd.DataFrame(
            {
                "Rank": range(1, len(st_sorted) + 1),
                "State": st_sorted["_state"],
                "State-wise Sales": st_sorted["Sales"].map(lambda v: fmt_inr(v, compact_currency)),
                "Sales Share %": st_sorted["Sales_Share_%"].map(lambda v: f"{v:.1f}%"),
                "State-wise Profit": st_sorted["Profit"].map(lambda v: fmt_inr(v, compact_currency)),
                "State-wise Orders": st_sorted["Orders"].map(fmt_int),
                "Units Sold": st_sorted["Units"].map(fmt_int),
            }
        )
        st.dataframe(disp_state, use_container_width=True, hide_index=True, height=400)

with tab5:
    st.subheader(f"Filtered Dataset Explorer ({fmt_int(len(fdf))} rows)")
    d_col1, d_col2, d_col3 = st.columns([2, 1, 1])
    with d_col1:
        q_search = st.text_input("Search by Order ID, Product, Category, or State", placeholder="Type to filter rows...")
    with d_col2:
        csv_bytes = raw_df.loc[fdf.index].to_csv(index=False).encode("utf-8")
        st.download_button(
            "⬇ Download Filtered CSV",
            data=csv_bytes,
            file_name="Filtered_Orders_Export.csv",
            mime="text/csv",
            use_container_width=True,
        )
    with d_col3:
        xlsx_bytes = build_summary_excel(fdf)
        st.download_button(
            "📊 Download Summary Excel (.xlsx)",
            data=xlsx_bytes,
            file_name="Executive_Dashboard_Summary.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

    view_raw = raw_df.loc[fdf.index]
    if q_search.strip():
        q_low = q_search.strip().lower()
        row_match = (
            fdf["_order_id"].str.lower().str.contains(q_low, na=False)
            | fdf["_product"].str.lower().str.contains(q_low, na=False)
            | fdf["_category"].str.lower().str.contains(q_low, na=False)
            | fdf["_state"].str.lower().str.contains(q_low, na=False)
        )
        view_raw = raw_df.loc[fdf.index[row_match]]

    st.dataframe(view_raw, use_container_width=True, height=440)
