import streamlit as st
import pandas as pd
import plotly.express as px
from io import BytesIO

st.set_page_config(
    page_title="PharmaPredict AI",
    page_icon="💊",
    layout="wide"
)

# -------------------------
# LANGUAGE
# -------------------------

if "language" not in st.session_state:
    st.session_state.language = "English"

lang = st.sidebar.selectbox(
    "Language / اللغة",
    ["English", "العربية"],
    index=0 if st.session_state.language == "English" else 1,
    key="language"
)

ar = lang == "العربية"

if ar:
    st.markdown("""
    <style>
    .main, .stMarkdown, .stMetric, [data-testid="stMetricValue"] {
        direction: rtl;
        text-align: right;
    }
    [data-testid="stSidebar"] * {
        text-align: right;
    }
    </style>
    """, unsafe_allow_html=True)

T = {
    "title": "فارما بريديكت AI" if ar else "PharmaPredict AI",
    "subtitle": "نظام ذكي لإدارة مخازن الأدوية" if ar else "Smart Pharmaceutical Warehouse Management System",
    "control": "لوحة التحكم" if ar else "Control Panel",
    "upload": "ارفع ملف Excel" if ar else "Upload Inventory Excel File",
    "template": "تحميل نموذج Excel" if ar else "Download Excel Template",
    "warehouse": "اختر المخزن" if ar else "Select Warehouse",
    "all": "كل المخازن" if ar else "All Warehouses",
    "dashboard": "لوحة متابعة المخزون" if ar else "Inventory Dashboard",
    "products": "عدد المنتجات" if ar else "Total Products",
    "stock": "إجمالي وحدات المخزون" if ar else "Total Stock Units",
    "alerts": "تنبيهات نقص المخزون" if ar else "Low Stock Alerts",
    "alert_title": "تنبيهات نقص المخزون" if ar else "Low Stock Alerts",
    "alert_message": "منتج يحتاج إلى مراجعة المخزون." if ar else "product record(s) need stock review.",
    "no_alerts": "لا توجد تنبيهات نقص مخزون في المخزن المحدد." if ar else "No low-stock alerts in the selected warehouse.",
    "details": "تفاصيل المخزون" if ar else "Inventory Details",
    "chart": "المخزون حسب المنتج" if ar else "Stock by Product",
    "summary": "ملخص المخازن" if ar else "Warehouse Summary",
    "export": "تصدير تقرير المخزون" if ar else "Export Inventory Report",
    "download": "تحميل تقرير المخزون CSV" if ar else "Download Inventory Report (CSV)",
    "success": "تم رفع ملف Excel بنجاح!" if ar else "Excel file uploaded successfully!",
    "demo": "يتم عرض بيانات تجريبية. ارفع ملف Excel لعرض بيانات مخزونك." if ar else "Demo data is being displayed. Upload your Excel file to use your inventory data.",
    "missing": "الأعمدة المطلوبة غير موجودة:" if ar else "Missing required columns:",
    "required": "الأعمدة المطلوبة: المخزن، الدواء، المخزون الحالي، حد إعادة الطلب" if ar else "Required columns: warehouse, product, current_stock, reorder_level",
    "available": "متوفر" if ar else "Available",
    "low": "مخزون منخفض" if ar else "Low Stock",
    "important": "مهم: البيانات التجريبية للتوضيح فقط. تحقق من بيانات المخزون قبل اتخاذ قرارات فعلية." if ar else "Important: Demo data is illustrative only. Verify uploaded stock records before making inventory decisions.",
    "warehouse_col": "المخزن" if ar else "Warehouse",
    "product_col": "الدواء" if ar else "Product",
    "stock_col": "المخزون الحالي" if ar else "Current Stock",
    "reorder_col": "حد إعادة الطلب" if ar else "Reorder Level",
    "sales_col": "متوسط البيع اليومي" if ar else "Average Daily Sales",
    "status_col": "حالة المخزون" if ar else "Stock Status",
    "days_col": "أيام المخزون المتبقية" if ar else "Days Remaining",
    "products_summary": "عدد المنتجات" if ar else "Products",
    "total_summary": "إجمالي المخزون" if ar else "Total Stock",
    "alerts_summary": "تنبيهات النقص" if ar else "Low Stock Alerts",
    "chart_title": "مستويات المخزون الحالية" if ar else "Current Stock Levels",
    "chart_product": "المنتج" if ar else "Product",
    "chart_stock": "المخزون الحالي" if ar else "Current Stock",
}

st.title("💊 " + T["title"])
st.caption(T["subtitle"])
st.sidebar.title("⚙️ " + T["control"])

# -------------------------
# DEMO DATA
# -------------------------

demo_data = pd.DataFrame({
    "warehouse": [
        "Cairo Central", "Cairo Central",
        "Alexandria West", "Alexandria West",
        "Mansoura Hub", "Mansoura Hub"
    ],
    "product": [
        "Medicine A", "Medicine B",
        "Medicine A", "Medicine C",
        "Medicine B", "Medicine C"
    ],
    "current_stock": [180, 25, 12, 90, 15, 200],
    "reorder_level": [50, 30, 40, 40, 35, 50],
    "avg_daily_sales": [8, 3, 5, 2, 4, 6]
})

# -------------------------
# EXCEL TEMPLATE
# -------------------------

template = pd.DataFrame({
    "warehouse": ["Cairo Central", "Alexandria West"],
    "product": ["Medicine A", "Medicine B"],
    "current_stock": [180, 75],
    "reorder_level": [50, 30],
    "avg_daily_sales": [8, 4]
})

buffer = BytesIO()
with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
    template.to_excel(writer, index=False, sheet_name="Inventory")

st.sidebar.download_button(
    T["template"],
    data=buffer.getvalue(),
    file_name="PharmaPredict_Template.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
)

uploaded_file = st.sidebar.file_uploader(
    T["upload"],
    type=["xlsx", "xls", "csv"]
)

# -------------------------
# LOAD DATA
# -------------------------

if uploaded_file is not None:
    try:
        if uploaded_file.name.lower().endswith(".csv"):
            raw_data = pd.read_csv(uploaded_file)
        else:
            raw_data = pd.read_excel(uploaded_file)

        st.success(T["success"])

    except Exception as e:
        st.error(f"Could not read file: {e}")
        st.stop()
else:
    raw_data = demo_data.copy()
    st.info(T["demo"])

# -------------------------
# COLUMN MAPPING
# -------------------------

aliases = {
    "warehouse": ["warehouse", "المخزن", "اسم المخزن", "المستودع"],
    "product": ["product", "medicine", "drug", "الدواء", "اسم الدواء", "المنتج"],
    "current_stock": ["current_stock", "stock", "المخزون الحالي", "الكمية الحالية", "الرصيد الحالي"],
    "reorder_level": ["reorder_level", "minimum_stock", "حد إعادة الطلب", "الحد الأدنى", "حد الطلب"],
    "avg_daily_sales": ["avg_daily_sales", "daily_sales", "متوسط البيع اليومي", "متوسط المبيعات اليومية"]
}

column_lookup = {
    str(column).strip().lower(): column
    for column in raw_data.columns
}

rename_columns = {}

for standard_name, possible_names in aliases.items():
    for possible_name in possible_names:
        key = possible_name.strip().lower()
        if key in column_lookup:
            rename_columns[column_lookup[key]] = standard_name
            break

data = raw_data.rename(columns=rename_columns).copy()

required_columns = [
    "warehouse", "product", "current_stock", "reorder_level"
]

missing = [c for c in required_columns if c not in data.columns]

if missing:
    st.error(T["missing"] + " " + ", ".join(missing))
    st.info(T["required"])
    st.stop()

if "avg_daily_sales" not in data.columns:
    data["avg_daily_sales"] = 0

data["warehouse"] = data["warehouse"].fillna("").astype(str)
data["product"] = data["product"].fillna("").astype(str)

for column in ["current_stock", "reorder_level", "avg_daily_sales"]:
    data[column] = pd.to_numeric(data[column], errors="coerce").fillna(0)

data = data[
    (data["warehouse"].str.strip() != "") &
    (data["product"].str.strip() != "")
].copy()

if data.empty:
    st.warning("No valid inventory records were found.")
    st.stop()

# -------------------------
# INVENTORY STATUS
# -------------------------

data["status"] = data.apply(
    lambda row: "Low Stock"
    if row["current_stock"] <= row["reorder_level"]
    else "Available",
    axis=1
)

data["days_remaining"] = data.apply(
    lambda row: round(row["current_stock"] / row["avg_daily_sales"], 1)
    if row["avg_daily_sales"] > 0 else None,
    axis=1
)

# -------------------------
# WAREHOUSE FILTER
# -------------------------

warehouses = [T["all"]] + sorted(data["warehouse"].unique().tolist())

selected_warehouse = st.sidebar.selectbox(
    T["warehouse"],
    warehouses
)

if selected_warehouse == T["all"]:
    filtered_data = data.copy()
else:
    filtered_data = data[data["warehouse"] == selected_warehouse].copy()

# -------------------------
# DASHBOARD
# -------------------------

st.subheader("📊 " + T["dashboard"])

low_stock_data = filtered_data[
    filtered_data["status"] == "Low Stock"
]

col1, col2, col3 = st.columns(3)

col1.metric(T["products"], len(filtered_data))
col2.metric(T["stock"], f'{filtered_data["current_stock"].sum():,.0f}')
col3.metric(T["alerts"], len(low_stock_data))

# -------------------------
# LOW STOCK ALERTS
# -------------------------

st.divider()
st.subheader("🚨 " + T["alert_title"])

if not low_stock_data.empty:
    st.warning(f"{len(low_stock_data)} {T['alert_message']}")

    alert_display = low_stock_data[
        ["warehouse", "product", "current_stock", "reorder_level"]
    ].rename(columns={
        "warehouse": T["warehouse_col"],
        "product": T["product_col"],
        "current_stock": T["stock_col"],
        "reorder_level": T["reorder_col"]
    })

    st.dataframe(alert_display, use_container_width=True, hide_index=True)
else:
    st.success(T["no_alerts"])

# -------------------------
# INVENTORY TABLE
# -------------------------

st.divider()
st.subheader("📦 " + T["details"])

display_data = filtered_data.copy()
display_data["status"] = display_data["status"].map({
    "Available": T["available"],
    "Low Stock": T["low"]
})

display_data = display_data.rename(columns={
    "warehouse": T["warehouse_col"],
    "product": T["product_col"],
    "current_stock": T["stock_col"],
    "reorder_level": T["reorder_col"],
    "avg_daily_sales": T["sales_col"],
    "status": T["status_col"],
    "days_remaining": T["days_col"]
})

st.dataframe(display_data, use_container_width=True, hide_index=True)

# -------------------------
# CHART
# -------------------------

st.divider()
st.subheader("📈 " + T["chart"])

chart = px.bar(
    filtered_data,
    x="product",
    y="current_stock",
    color="warehouse",
    barmode="group",
    title=T["chart_title"],
    labels={
        "product": T["chart_product"],
        "current_stock": T["chart_stock"],
        "warehouse": T["warehouse_col"]
    }
)

st.plotly_chart(chart, use_container_width=True)

# -------------------------
# WAREHOUSE SUMMARY
# -------------------------

st.divider()
st.subheader("🏢 " + T["summary"])

warehouse_summary = (
    data.groupby("warehouse")
    .agg(
        Products=("product", "count"),
        Total_Stock=("current_stock", "sum"),
        Low_Stock_Alerts=("status", lambda values: (values == "Low Stock").sum())
    )
    .reset_index()
)

warehouse_summary = warehouse_summary.rename(columns={
    "warehouse": T["warehouse_col"],
    "Products": T["products_summary"],
    "Total_Stock": T["total_summary"],
    "Low_Stock_Alerts": T["alerts_summary"]
})

st.dataframe(warehouse_summary, use_container_width=True, hide_index=True)

# -------------------------
# EXPORT
# -------------------------

st.divider()
st.subheader("📥 " + T["export"])

export_data = filtered_data.rename(columns={
    "warehouse": T["warehouse_col"],
    "product": T["product_col"],
    "current_stock": T["stock_col"],
    "reorder_level": T["reorder_col"],
    "avg_daily_sales": T["sales_col"],
    "status": T["status_col"],
    "days_remaining": T["days_col"]
}).copy()

export_data[T["status_col"]] = export_data[T["status_col"]].map({
    "Available": T["available"],
    "Low Stock": T["low"]
})

csv_data = export_data.to_csv(index=False).encode("utf-8-sig")

st.download_button(
    T["download"],
    data=csv_data,
    file_name="PharmaPredict_Inventory_Report.csv",
    mime="text/csv"
)

st.caption(T["important"])
st.caption("PharmaPredict AI | Inventory Management Edition")