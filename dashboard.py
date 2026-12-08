"""MY_Daily_Report advanced interactive dashboard.
Student: Sachin kumar | Registration No.: 12621099 | Roll No.: RD1P2631B64
Run: python -m streamlit run dashboard.py
"""
from io import BytesIO
import re
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

st.set_page_config(page_title="MY Daily Report Dashboard", page_icon="📊", layout="wide")
st.title("📊 MY_Daily_Report - Interactive Dashboard")
st.markdown("**Student:** Sachin kumar  |  **Registration No.:** 12621099  |  **Roll No.:** RD1P2631B64")
st.caption("Upload an Excel workbook to explore activities, time usage, wellbeing, trends and data quality.")

DURATIONS = ["Sleep (min)", "Fitness (min)", "Study (min)", "Coding (min)", "Class (min)", "Other Activities (min)"]
CATEGORIES = ["Day's Feeling", "Satisfaction Level", "Energy Level"]


def norm(value):
    return re.sub(r"\s+", " ", str(value).strip()).lower()


def detect_header(excel, sheet, max_rows=15):
    """Detect the header row when a title or instructions appear above the table."""
    for row in range(max_rows):
        try:
            sample = pd.read_excel(excel, sheet_name=sheet, header=row, nrows=5)
            names = [norm(c) for c in sample.columns]
            has_date = any(n == "date" or n.startswith("date ") for n in names)
            has_activity = any(any(word in n for word in ["study", "coding", "fitness"]) for n in names)
            if has_date and has_activity:
                return row
        except Exception:
            pass
    return 0


def load_sheet(upload, sheet):
    excel = pd.ExcelFile(upload)
    header = detect_header(excel, sheet)
    data = pd.read_excel(excel, sheet_name=sheet, header=header)
    data = data.dropna(how="all").dropna(axis=1, how="all").copy()
    data.columns = [str(c).strip() for c in data.columns]
    data = data.loc[:, ~data.columns.duplicated()]

    date_cols = []
    for col in data.columns:
        if "date" in norm(col) or norm(col) == "day":
            parsed = pd.to_datetime(data[col], errors="coerce")
            if parsed.notna().sum():
                data[col] = parsed
                date_cols.append(col)

    # Convert columns that contain mostly numeric values.
    for col in data.columns:
        if col in date_cols or pd.api.types.is_numeric_dtype(data[col]):
            continue
        parsed = pd.to_numeric(data[col], errors="coerce")
        existing = data[col].notna().sum()
        if existing and parsed.notna().sum() / existing >= 0.85:
            data[col] = parsed

    for col in data.select_dtypes(include=["object", "string"]).columns:
        data[col] = data[col].astype("string").str.strip().replace("", pd.NA)
        if norm(col) in ["day's feeling", "days feeling", "feeling"]:
            data[col] = data[col].replace({"avg": "Neutral", "AVG": "Neutral", "average": "Neutral"})
        if norm(col) in ["satisfaction level", "satisfaction"]:
            data[col] = data[col].replace({"not satisfied": "Unsatisfied", "Not satisfied": "Unsatisfied", "NOT SATISFIED": "Unsatisfied"})

    activity_cols = [c for c in DURATIONS if c in data.columns]
    if activity_cols:
        data["Total Tracked (min)"] = data[activity_cols].sum(axis=1, min_count=1)
        data["Free/Unaccounted (min)"] = 1440 - data["Total Tracked (min)"]
    if date_cols:
        data = data.sort_values(date_cols[0])
    return data.reset_index(drop=True), date_cols, header


def display_chart(fig, key):
    fig.update_layout(template="plotly_white", margin=dict(l=20, r=20, t=60, b=20), legend_title_text="")
    st.plotly_chart(fig, use_container_width=True, key=key)


def make_excel(data):
    buffer = BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        data.to_excel(writer, index=False, sheet_name="Filtered Data")
    buffer.seek(0)
    return buffer.getvalue()


# Upload and worksheet selection
with st.sidebar:
    st.header("📁 Upload Workbook")
    upload = st.file_uploader("Choose your Daily Report Excel file", type=["xlsx"])
if upload is None:
    st.info("Upload your Daily_report.xlsx file using the left sidebar to start.")
    st.markdown("### Included: KPI cards, activity charts, line and area trends, histogram, box and violin plots, pie/donut charts, scatter and bubble plots, heatmap, custom chart builder, data-quality report and downloads.")
    st.stop()

try:
    excel = pd.ExcelFile(upload)
    sheets = excel.sheet_names
except Exception as exc:
    st.error(f"Cannot open this workbook: {exc}")
    st.stop()
default_sheet = "Daily Log" if "Daily Log" in sheets else sheets[0]
with st.sidebar:
    sheet = st.selectbox("Select worksheet", sheets, index=sheets.index(default_sheet))
try:
    df, date_cols, header_row = load_sheet(upload, sheet)
except Exception as exc:
    st.error(f"Cannot read this worksheet: {exc}")
    st.stop()
if df.empty:
    st.warning("The selected worksheet has no records.")
    st.stop()

numeric_cols = df.select_dtypes(include="number").columns.tolist()
category_cols = [c for c in df.columns if c not in numeric_cols and c not in date_cols]
activity_cols = [c for c in DURATIONS if c in df.columns]

# Sidebar filters
filtered = df.copy()
with st.sidebar:
    st.success(f"Loaded {len(df):,} rows")
    st.caption(f"Sheet: {sheet} | Header row: {header_row + 1}")
    st.divider()
    st.header("🔎 Filters")
    if date_cols:
        date_filter = st.selectbox("Date column", date_cols)
        valid = filtered[date_filter].dropna()
        if not valid.empty:
            min_date, max_date = valid.min().date(), valid.max().date()
            chosen_range = st.date_input("Date range", value=(min_date, max_date), min_value=min_date, max_value=max_date)
            if isinstance(chosen_range, (tuple, list)) and len(chosen_range) == 2:
                filtered = filtered[filtered[date_filter].dt.date.between(chosen_range[0], chosen_range[1])]
    filter_categories = [c for c in category_cols if df[c].nunique(dropna=True) <= 100][:4]
    for i, col in enumerate(filter_categories):
        options = sorted(df[col].dropna().astype(str).unique().tolist())
        selected = st.multiselect(f"Filter: {col}", options, default=options, key=f"filter_{i}")
        if selected:
            filtered = filtered[filtered[col].astype(str).isin(selected)]
        else:
            filtered = filtered.iloc[0:0]
if filtered.empty:
    st.warning("No rows match the selected filters. Change the filters in the sidebar.")
    st.stop()

# KPI overview
st.header("📌 Dashboard Overview")
kpis = st.columns(4)
metrics = [("Total Records", f"{len(filtered):,}"), ("Total Columns", f"{len(filtered.columns):,}"), ("Missing Cells", f"{int(filtered.isna().sum().sum()):,}"), ("Duplicate Rows", f"{int(filtered.duplicated().sum()):,}")]
for box, (label, value) in zip(kpis, metrics):
    box.metric(label, value)
if activity_cols:
    activity_kpis = st.columns(min(4, len(activity_cols)))
    for box, col in zip(activity_kpis, activity_cols[:4]):
        avg = pd.to_numeric(filtered[col], errors="coerce").mean()
        box.metric(f"Average {col}", f"{avg:.1f} min" if pd.notna(avg) else "—")
st.divider()

# Main dashboard tabs
tabs = st.tabs(["📊 Overview", "🏃 Activity Analysis", "📅 Time Trends", "😊 Wellbeing", "🔗 Relationships", "🧰 Custom Charts", "🧹 Data Quality & Records"])

# Overview tab
with tabs[0]:
    st.subheader("Average Time Spent on Activities")
    if activity_cols:
        averages = filtered[activity_cols].mean().rename_axis("Activity").reset_index(name="Average Minutes")
        fig = px.bar(averages, x="Activity", y="Average Minutes", color="Activity", text_auto=".1f", title="Activity Comparison")
        fig.update_layout(showlegend=False)
        display_chart(fig, "overview_activity")
    elif numeric_cols:
        metric = st.selectbox("Numeric field", numeric_cols, key="overview_numeric")
        st.metric(f"Average {metric}", f"{filtered[metric].mean():.2f}")
    else:
        st.info("No numeric fields are available.")
    if date_cols and numeric_cols:
        metric = st.selectbox("Choose a metric for the trend", numeric_cols, key="overview_trend_metric")
        trend = filtered[[date_cols[0], metric]].dropna().groupby(date_cols[0], as_index=False)[metric].mean()
        if not trend.empty:
            display_chart(px.line(trend, x=date_cols[0], y=metric, markers=True, title=f"{metric} over time"), "overview_line")
    if numeric_cols:
        st.subheader("Numerical Summary")
        st.dataframe(filtered[numeric_cols].describe().T, use_container_width=True)

# Activity tab
with tabs[1]:
    st.subheader("Activity Comparison and Distribution")
    if activity_cols:
        left, right = st.columns(2)
        with left:
            avg = filtered[activity_cols].mean().rename_axis("Activity").reset_index(name="Average Minutes")
            fig = px.bar(avg, x="Activity", y="Average Minutes", color="Activity", text_auto=".1f", title="Average Activity Time")
            fig.update_layout(showlegend=False)
            display_chart(fig, "activity_bar")
        with right:
            display_chart(px.box(filtered, y=activity_cols, points="all", title="Activity Box Plot"), "activity_box")
        if date_cols:
            by_date = filtered[[date_cols[0]] + activity_cols].groupby(date_cols[0], as_index=False).sum(numeric_only=True)
            display_chart(px.area(by_date, x=date_cols[0], y=activity_cols, title="Stacked Area: Daily Activity Composition"), "activity_area")
            display_chart(px.bar(by_date, x=date_cols[0], y=activity_cols, title="Stacked Bar: Daily Activity Minutes", barmode="stack"), "activity_stacked")
    else:
        st.info("Activity charts need numeric activity columns.")
    if numeric_cols:
        col = st.selectbox("Choose a numeric field", numeric_cols, key="distribution_field")
        left, right = st.columns(2)
        with left:
            display_chart(px.histogram(filtered, x=col, nbins=20, marginal="rug", title=f"Histogram: {col}"), "histogram")
        with right:
            display_chart(px.violin(filtered, y=col, box=True, points="all", title=f"Violin Plot: {col}"), "violin")

# Time trends tab
with tabs[2]:
    st.subheader("Daily, Weekly and Weekday Trends")
    if date_cols:
        date_col = st.selectbox("Date field", date_cols, key="time_date")
        if numeric_cols:
            metric = st.selectbox("Metric", numeric_cols, key="time_metric")
            trend = filtered[[date_col, metric]].dropna().groupby(date_col, as_index=False)[metric].mean().sort_values(date_col)
            if not trend.empty:
                left, right = st.columns(2)
                with left:
                    display_chart(px.line(trend, x=date_col, y=metric, markers=True, title=f"Line: {metric} by Date"), "trend_line")
                with right:
                    display_chart(px.area(trend, x=date_col, y=metric, title=f"Area: {metric} by Date"), "trend_area")
                weekly = trend.copy()
                weekly["Week"] = weekly[date_col].dt.to_period("W").astype(str)
                weekly = weekly.groupby("Week", as_index=False)[metric].mean()
                display_chart(px.bar(weekly, x="Week", y=metric, text_auto=".1f", title=f"Weekly Average: {metric}"), "weekly_bar")
        weekday = filtered[[date_col]].dropna().copy()
        weekday["Weekday"] = weekday[date_col].dt.day_name()
        order = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]
        counts = weekday["Weekday"].value_counts().reindex(order, fill_value=0).rename_axis("Weekday").reset_index(name="Records")
        display_chart(px.bar(counts, x="Weekday", y="Records", title="Records by Weekday"), "weekday_count")
        if numeric_cols:
            metric = st.selectbox("Metric for weekday comparison", numeric_cols, key="weekday_metric")
            temp = filtered[[date_col, metric]].dropna().copy()
            temp["Weekday"] = temp[date_col].dt.day_name()
            avg = temp.groupby("Weekday", as_index=False)[metric].mean()
            avg["Weekday"] = pd.Categorical(avg["Weekday"], categories=order, ordered=True)
            avg = avg.sort_values("Weekday")
            display_chart(
    px.bar(
        avg,
        x="Weekday",
        y=metric,
        title=f"Average {metric} by Weekday"
    ),
    f"weekday_metric_chart"
)
    else:
        st.info("Time charts need a date column.")

# Wellbeing tab
with tabs[3]:
    st.subheader("Feeling, Satisfaction and Energy")
    wellbeing_cols = [c for c in CATEGORIES if c in filtered.columns]
    if not wellbeing_cols:
        wellbeing_cols = [c for c in category_cols if filtered[c].nunique(dropna=True) <= 30]
    if wellbeing_cols:
        col = st.selectbox("Category to analyse", wellbeing_cols, key="wellbeing_category")
        counts = filtered[col].fillna("Not recorded").astype(str).value_counts().rename_axis("Category").reset_index(name="Records")
        left, right = st.columns(2)
        with left:
            fig = px.bar(counts, x="Category", y="Records", color="Category", text="Records", title=f"{col}: Bar Chart")
            fig.update_layout(showlegend=False)
            display_chart(fig, "wellbeing_bar")
        with right:
            display_chart(px.pie(counts, names="Category", values="Records", title=f"{col}: Pie Chart"), "wellbeing_pie")
        display_chart(px.pie(counts, names="Category", values="Records", hole=0.55, title=f"{col}: Donut Chart"), "wellbeing_donut")
        if date_cols:
            over_time = filtered[[date_cols[0], col]].dropna().copy()
            over_time[col] = over_time[col].astype(str)
            over_time = over_time.groupby([date_cols[0], col]).size().reset_index(name="Records")
            fig = px.bar(over_time, x=date_cols[0], y="Records", color=col, title="Category by Date")
            fig.update_layout(barmode="stack")
            display_chart(fig, "wellbeing_time")
    else:
        st.info("No suitable category columns were found.")
    if "Sleep (min)" in filtered.columns:
        avg_sleep = pd.to_numeric(filtered["Sleep (min)"], errors="coerce").mean()
        goal = st.number_input("Daily sleep target (hours)", min_value=1.0, max_value=16.0, value=8.0, step=0.5)
        if pd.notna(avg_sleep):
            fig = go.Figure(go.Indicator(mode="gauge+number", value=avg_sleep / 60, number={"suffix": " hrs", "valueformat": ".1f"}, title={"text": "Average Sleep vs Target"}, gauge={"axis": {"range": [0, max(12, goal)]}, "bar": {"color": "#2878B5"}, "threshold": {"line": {"color": "red", "width": 4}, "value": goal}}))
            display_chart(fig, "sleep_gauge")

# Relationships tab
with tabs[4]:
    st.subheader("Relationships Between Numeric Fields")
    if len(numeric_cols) >= 2:
        left, right = st.columns(2)
        with left:
            x_col = st.selectbox("X-axis", numeric_cols, key="rel_x")
        with right:
            y_col = st.selectbox("Y-axis", numeric_cols, index=1, key="rel_y")
        colour_options = ["No grouping"] + [c for c in category_cols if filtered[c].nunique(dropna=True) <= 20]
        colour = st.selectbox("Colour by", colour_options, key="rel_colour")
        colour_arg = None if colour == "No grouping" else colour
        display_chart(px.scatter(filtered, x=x_col, y=y_col, color=colour_arg, hover_data=date_cols, title=f"Scatter: {x_col} vs {y_col}"), "scatter")
        size_options = ["No bubble size"] + [c for c in numeric_cols if c not in [x_col, y_col]]
        size = st.selectbox("Bubble size (optional)", size_options, key="rel_size")
        if size != "No bubble size":
            display_chart(px.scatter(filtered, x=x_col, y=y_col, size=size, color=colour_arg, hover_data=date_cols, title=f"Bubble: {x_col} vs {y_col}"), "bubble")
        corr = filtered[numeric_cols].corr(numeric_only=True)
        display_chart(px.imshow(corr, text_auto=".2f", aspect="auto", color_continuous_scale="RdBu_r", zmin=-1, zmax=1, title="Correlation Heatmap"), "correlation")
        st.caption("Correlation shows association; it does not prove that one activity causes another.")
    else:
        st.info("At least two numeric columns are needed for scatter and correlation charts.")

# Custom chart builder
with tabs[5]:
    st.subheader("Build Your Own Chart")
    chart_types = ["Bar Chart", "Line Chart", "Area Chart", "Scatter Plot", "Histogram", "Box Plot", "Violin Plot", "Pie Chart", "Donut Chart", "Treemap"]
    chart_type = st.selectbox("Chart type", chart_types, key="custom_type")
    x = st.selectbox("Category / X-axis", filtered.columns.tolist(), key="custom_x")
    y_options = numeric_cols if numeric_cols else filtered.columns.tolist()
    y = st.selectbox("Value / Y-axis", y_options, key="custom_y")
    colour_options = ["No grouping"] + [c for c in category_cols if c != x]
    colour = st.selectbox("Optional colour grouping", colour_options, key="custom_colour")
    colour_arg = None if colour == "No grouping" else colour
    try:
        fig = None
        if chart_type == "Bar Chart":
            if y in numeric_cols:
                grouped = filtered.groupby(x, dropna=False)[y].mean().reset_index()
                fig = px.bar(grouped, x=x, y=y, title=f"{y} by {x}")
            else:
                counts = filtered[x].astype(str).value_counts().reset_index()
                counts.columns = [x, "Count"]
                fig = px.bar(counts, x=x, y="Count", title=f"Count by {x}")
        elif chart_type in ["Line Chart", "Area Chart"]:
            if y not in numeric_cols:
                st.warning("Choose a numeric Y-axis for line and area charts.")
            else:
                grouped = filtered.groupby(x, dropna=False)[y].mean().reset_index()
                fig = px.line(grouped, x=x, y=y, markers=True, title=f"{y} by {x}") if chart_type == "Line Chart" else px.area(grouped, x=x, y=y, title=f"{y} by {x}")
        elif chart_type == "Scatter Plot":
            if x in numeric_cols and y in numeric_cols:
                fig = px.scatter(filtered, x=x, y=y, color=colour_arg, title=f"{x} vs {y}")
            else:
                st.warning("Scatter plots need numeric columns on both axes.")
        elif chart_type == "Histogram":
            if x in numeric_cols:
                fig = px.histogram(filtered, x=x, nbins=20, title=f"Distribution of {x}")
            else:
                st.warning("Choose a numeric X-axis for a histogram.")
        elif chart_type in ["Box Plot", "Violin Plot"]:
            if y in numeric_cols:
                fig = px.box(filtered, x=x, y=y, color=colour_arg, points="all", title=f"{y} by {x}") if chart_type == "Box Plot" else px.violin(filtered, x=x, y=y, color=colour_arg, box=True, points="all", title=f"{y} by {x}")
            else:
                st.warning("Box and violin plots need a numeric Y-axis.")
        elif chart_type in ["Pie Chart", "Donut Chart", "Treemap"]:
            counts = filtered[x].fillna("Not recorded").astype(str).value_counts().reset_index()
            counts.columns = [x, "Count"]
            if chart_type == "Pie Chart":
                fig = px.pie(counts, names=x, values="Count", title=f"Pie: {x}")
            elif chart_type == "Donut Chart":
                fig = px.pie(counts, names=x, values="Count", hole=0.5, title=f"Donut: {x}")
            else:
                fig = px.treemap(counts, path=[x], values="Count", title=f"Treemap: {x}")
        if fig is not None:
            display_chart(fig, "custom_output")
    except Exception as exc:
        st.error(f"Could not create this chart with the selected columns: {exc}")

# Data quality and records
with tabs[6]:
    st.subheader("Data Quality Report")
    quality = pd.DataFrame({
        "Column": filtered.columns,
        "Data Type": [str(filtered[c].dtype) for c in filtered.columns],
        "Non-empty Values": [int(filtered[c].notna().sum()) for c in filtered.columns],
        "Missing Values": [int(filtered[c].isna().sum()) for c in filtered.columns],
        "Missing Percentage": [round(filtered[c].isna().mean() * 100, 2) for c in filtered.columns],
        "Unique Values": [int(filtered[c].nunique(dropna=True)) for c in filtered.columns]
    })
    st.dataframe(quality, use_container_width=True, hide_index=True)
    missing = quality[quality["Missing Values"] > 0].sort_values("Missing Values", ascending=False)
    if not missing.empty:
        display_chart(px.bar(missing, x="Column", y="Missing Values", text="Missing Values", title="Missing Values by Column"), "missing_chart")
    else:
        st.success("No missing values were found in the filtered records.")
    st.subheader("Filtered Records")
    st.dataframe(filtered, use_container_width=True, hide_index=True, height=420)
    csv_bytes = filtered.to_csv(index=False).encode("utf-8-sig")
    xlsx_bytes = make_excel(filtered)
    left, right = st.columns(2)
    with left:
        st.download_button("⬇️ Download CSV", csv_bytes, "MY_Daily_Report_Filtered_Data.csv", "text/csv")
    with right:
        st.download_button("⬇️ Download Excel", xlsx_bytes, "MY_Daily_Report_Filtered_Data.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    with st.expander("Show duplicate rows"):
        duplicates = filtered[filtered.duplicated(keep=False)]
        st.dataframe(duplicates, use_container_width=True, hide_index=True) if not duplicates.empty else st.write("No fully duplicate rows found.")

st.divider()
st.caption("MY_Daily_Report Dashboard | Python • Streamlit • Pandas • Plotly | Original Excel workbook is not modified.")
