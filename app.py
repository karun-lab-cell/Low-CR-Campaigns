import streamlit as st
import pandas as pd
import plotly.express as px
import numpy as np
from io import BytesIO
from openpyxl.styles import PatternFill, Font

# ==================================================
# PAGE CONFIGURATION
# ==================================================

st.set_page_config(
    page_title="Campaign & Affiliate Performance Analyzer",
    page_icon="📊",
    layout="wide"
)

st.title("📊 Campaign & Affiliate Performance Analyzer")
st.caption(
    "Identify Campaigns or Affiliate IDs (Publisher IDs) with high clicks "
    "but low or zero conversions."
)

# ==================================================
# VERTICAL-WISE CONFIG (EDIT HERE IF LIMITS CHANGE)
# ==================================================

# Verticals to KEEP (key = cleaned lowercase, value = display name).
# Everything else (DTCX, India COD Ecom, Lead Gen Global, Branding,
# Lead Gen US, blanks, etc.) is deleted.
KEEP_VERTICALS = {
    "ecommerce": "Ecommerce",
    "travel": "Travel",
    "utility": "Utility",
    "lead gen india": "Lead Gen India",
}

# Global cluster: clicks must be GREATER than this limit
GLOBAL_LIMITS = {
    "Ecommerce": 10000,
    "Travel": 5000,
    "Utility": 3000,
}

# India cluster: same limit for every India vertical
INDIA_LIMIT = 1000

# Cluster rules by vertical (override the "India in campaign name" logic):
#   Lead Gen India -> always India cluster (never Global)
#   Utility        -> always Global cluster (never India)
# Ecommerce & Travel follow the Campaign name logic (contains "India" -> India)
FORCE_INDIA_VERTICALS = ["Lead Gen India"]
FORCE_GLOBAL_VERTICALS = ["Utility"]

CLUSTERS = ["Global", "India"]

VERTICAL_COLS = [
    "Campaign ID",
    "Campaign",
    "Cluster",
    "Campaign Vertical",
    "Click Limit",
    "Clicks",
    "Pending Conversions",
    "CR (%)",
    "Status"
]

# ==================================================
# SIDEBAR SETTINGS
# ==================================================

st.sidebar.header("⚙️ Analysis Settings")

click_threshold = st.sidebar.number_input(
    "Minimum Click Threshold",
    min_value=0,
    value=1000,
    step=100
)

cr_threshold = st.sidebar.number_input(
    "Low CR Threshold (%)",
    min_value=0.0,
    max_value=100.0,
    value=0.5,
    step=0.1,
    format="%.2f"
)

st.sidebar.info(
    "Campaigns or Affiliate IDs with clicks greater than the selected "
    "threshold will be analyzed."
)

st.sidebar.info(
    "**Vertical wise CR** uses its own click limits:\n\n"
    "- Global: Ecommerce > 10,000, Travel > 5,000, Utility > 3,000\n"
    "- India: Ecommerce, Travel, Lead Gen India > 1,000\n\n"
    "The Low CR Threshold above still applies."
)

# ==================================================
# DATA PROCESSING - CAMPAIGN WISE (EXISTING)
# ==================================================

def process_data(df):

    required_columns = [
        "Campaign",
        "Campaign ID",
        "Clicks",
        "Pending Conversions"
    ]

    missing_columns = [
        col for col in required_columns
        if col not in df.columns
    ]

    if missing_columns:
        raise ValueError(
            f"Missing required columns: {missing_columns}"
        )

    df = df.copy()

    # Clean campaign information
    df["Campaign"] = df["Campaign"].astype("string").str.strip()

    df = df.dropna(
        subset=["Campaign ID", "Campaign"]
    )

    # Convert numeric columns safely
    df["Clicks"] = pd.to_numeric(
        df["Clicks"], errors="coerce"
    ).fillna(0).astype("float64")

    df["Pending Conversions"] = pd.to_numeric(
        df["Pending Conversions"], errors="coerce"
    ).fillna(0).astype("float64")

    # Aggregate data campaign-wise
    campaign_data = df.groupby(
        ["Campaign ID", "Campaign"],
        as_index=False
    ).agg({
        "Clicks": "sum",
        "Pending Conversions": "sum"
    })

    # Ensure numeric data types
    campaign_data["Clicks"] = pd.to_numeric(
        campaign_data["Clicks"], errors="coerce"
    ).fillna(0).astype("float64")

    campaign_data["Pending Conversions"] = pd.to_numeric(
        campaign_data["Pending Conversions"], errors="coerce"
    ).fillna(0).astype("float64")

    # Calculate CR safely
    campaign_data["CR (%)"] = np.where(
        campaign_data["Clicks"] > 0,
        (
            campaign_data["Pending Conversions"]
            / campaign_data["Clicks"]
        ) * 100,
        0.0
    )

    # Explicitly ensure CR is numeric
    campaign_data["CR (%)"] = pd.to_numeric(
        campaign_data["CR (%)"],
        errors="coerce"
    ).fillna(0).astype("float64")

    return campaign_data


# ==================================================
# DATA PROCESSING - AFFILIATE ID WISE (EXISTING)
# ==================================================

def process_affiliate_data(df):

    required_columns = [
        "Publisher ID",
        "Clicks",
        "Pending Conversions"
    ]

    missing_columns = [
        col for col in required_columns
        if col not in df.columns
    ]

    if missing_columns:
        raise ValueError(
            f"Missing required columns: {missing_columns}"
        )

    df = df.copy()

    # Clean Publisher ID (removes trailing .0 if read as float)
    df = df.dropna(subset=["Publisher ID"])
    df["Publisher ID"] = (
        df["Publisher ID"]
        .astype(str)
        .str.strip()
        .str.replace(r"\.0$", "", regex=True)
    )

    # Convert numeric columns safely
    df["Clicks"] = pd.to_numeric(
        df["Clicks"], errors="coerce"
    ).fillna(0).astype("float64")

    df["Pending Conversions"] = pd.to_numeric(
        df["Pending Conversions"], errors="coerce"
    ).fillna(0).astype("float64")

    # Aggregate strictly by Publisher ID
    agg_dict = {
        "Clicks": "sum",
        "Pending Conversions": "sum"
    }
    if "Campaign ID" in df.columns:
        agg_dict["Campaign ID"] = "nunique"

    affiliate_data = df.groupby(
        ["Publisher ID"],
        as_index=False
    ).agg(agg_dict)

    if "Campaign ID" in affiliate_data.columns:
        affiliate_data = affiliate_data.rename(
            columns={"Campaign ID": "Active Campaigns"}
        )

    # Calculate CR safely
    affiliate_data["CR (%)"] = np.where(
        affiliate_data["Clicks"] > 0,
        (
            affiliate_data["Pending Conversions"]
            / affiliate_data["Clicks"]
        ) * 100,
        0.0
    )

    affiliate_data["CR (%)"] = pd.to_numeric(
        affiliate_data["CR (%)"],
        errors="coerce"
    ).fillna(0).astype("float64")

    return affiliate_data


# ==================================================
# DATA PROCESSING - VERTICAL WISE (NEW)
# ==================================================

def process_vertical_data(df, cr_limit):
    """
    Step 1: keep only Ecommerce / Travel / Utility / Lead Gen India
            (blank and all other verticals are deleted)
    Step 2: add Cluster column -> India if Campaign contains 'India'
            (case-insensitive, same as Excel SEARCH), else Global
    Step 3: aggregate by Campaign, calculate CR, apply click limits
    Returns: (prepared_df, rows_removed, rows_kept)
    """

    required_columns = [
        "Campaign",
        "Campaign ID",
        "Campaign Vertical",
        "Clicks",
        "Pending Conversions"
    ]

    missing_columns = [
        col for col in required_columns
        if col not in df.columns
    ]

    if missing_columns:
        raise ValueError(
            f"Missing required columns: {missing_columns}"
        )

    df = df.copy()
    total_rows = len(df)

    # ---- STEP 1: vertical cleanup ----
    df["_vkey"] = (
        df["Campaign Vertical"]
        .astype("string")
        .str.strip()
        .str.lower()
    )
    df["Campaign Vertical"] = df["_vkey"].map(KEEP_VERTICALS)

    # Anything not mapped (other verticals / blanks) becomes NaN -> deleted
    df = df.dropna(subset=["Campaign Vertical"])
    df = df.drop(columns=["_vkey"])

    # Drop rows with blank campaign info
    df["Campaign"] = df["Campaign"].astype("string").str.strip()
    df = df.dropna(subset=["Campaign ID", "Campaign"])
    df = df[df["Campaign"] != ""]

    rows_kept = len(df)
    rows_removed = total_rows - rows_kept

    # ---- STEP 2: Cluster column (India / Global) ----
    df["Cluster"] = np.where(
        df["Campaign"].str.contains("india", case=False, na=False),
        "India",
        "Global"
    )

    # Vertical rules: Lead Gen India is India only, Utility is Global only
    df.loc[
        df["Campaign Vertical"].isin(FORCE_INDIA_VERTICALS),
        "Cluster"
    ] = "India"
    df.loc[
        df["Campaign Vertical"].isin(FORCE_GLOBAL_VERTICALS),
        "Cluster"
    ] = "Global"

    # Numeric cleanup
    df["Clicks"] = pd.to_numeric(
        df["Clicks"], errors="coerce"
    ).fillna(0).astype("float64")

    df["Pending Conversions"] = pd.to_numeric(
        df["Pending Conversions"], errors="coerce"
    ).fillna(0).astype("float64")

    # ---- STEP 3: aggregate (Publisher ID intentionally ignored) ----
    data = df.groupby(
        ["Campaign ID", "Campaign", "Cluster", "Campaign Vertical"],
        as_index=False
    ).agg({
        "Clicks": "sum",
        "Pending Conversions": "sum"
    })

    data["CR (%)"] = np.where(
        data["Clicks"] > 0,
        (data["Pending Conversions"] / data["Clicks"]) * 100,
        0.0
    )
    data["CR (%)"] = pd.to_numeric(
        data["CR (%)"], errors="coerce"
    ).fillna(0).astype("float64")

    # Click limit per Cluster + Vertical
    def get_limit(row):
        if row["Cluster"] == "India":
            return INDIA_LIMIT
        return GLOBAL_LIMITS[row["Campaign Vertical"]]

    if data.empty:
        data["Click Limit"] = pd.Series(dtype="float64")
    else:
        data["Click Limit"] = data.apply(get_limit, axis=1).astype("float64")

    # Eligible = clicks GREATER than the limit
    data["Eligible"] = data["Clicks"] > data["Click Limit"]

    data["Status"] = "Not Eligible"
    data.loc[data["Eligible"], "Status"] = "Healthy CR"

    data.loc[
        data["Eligible"] & (data["Pending Conversions"] == 0),
        "Status"
    ] = "Zero Conversions"

    data.loc[
        data["Eligible"]
        & (data["Pending Conversions"] > 0)
        & (data["CR (%)"] < cr_limit),
        "Status"
    ] = "Low CR"

    return data, rows_removed, rows_kept


# ==================================================
# ROW HIGHLIGHTING HELPER FOR STREAMLIT TABLE
# ==================================================

def highlight_affiliate_status(row):
    status = row.get("Status", "")
    if status == "Zero Conversions":
        return ["background-color: #ffd6d6; color: #7a0000; font-weight: 600;"] * len(row)
    elif status == "Low CR":
        return ["background-color: #fff0cc; color: #7a4f00; font-weight: 600;"] * len(row)
    return [""] * len(row)


# ==================================================
# EXCEL EXPORT - CAMPAIGN WISE (EXISTING)
# ==================================================

def create_excel_report(zero_df, low_df, all_df):

    output = BytesIO()

    with pd.ExcelWriter(
        output,
        engine="openpyxl"
    ) as writer:

        zero_df.to_excel(
            writer,
            sheet_name="Zero Conversions",
            index=False
        )

        low_df.to_excel(
            writer,
            sheet_name="Low CR",
            index=False
        )

        all_df.to_excel(
            writer,
            sheet_name="All Campaigns",
            index=False
        )

        # Excel formatting
        for sheet in writer.sheets.values():

            sheet.freeze_panes = "A2"
            sheet.auto_filter.ref = sheet.dimensions

            for column_cells in sheet.columns:

                max_length = max(
                    len(str(cell.value or ""))
                    for cell in column_cells
                )

                column_letter = column_cells[0].column_letter

                sheet.column_dimensions[
                    column_letter
                ].width = min(max_length + 3, 45)

            # Format CR column
            for cell in sheet[1]:
                if cell.value == "CR (%)":
                    col_letter = cell.column_letter

                    for row in range(2, sheet.max_row + 1):
                        sheet[f"{col_letter}{row}"].number_format = '0.00"%"'

    output.seek(0)

    return output.getvalue()


# ==================================================
# EXCEL EXPORT - AFFILIATE ID WISE (EXISTING, HIGHLIGHTED)
# ==================================================

def create_affiliate_excel_report(flagged_df, zero_df, low_df, all_df):

    output = BytesIO()

    with pd.ExcelWriter(
        output,
        engine="openpyxl"
    ) as writer:

        flagged_df.to_excel(
            writer,
            sheet_name="Low CR Summary",
            index=False
        )

        zero_df.to_excel(
            writer,
            sheet_name="Zero Conversions",
            index=False
        )

        low_df.to_excel(
            writer,
            sheet_name="Low CR Affiliates",
            index=False
        )

        all_df.to_excel(
            writer,
            sheet_name="All Eligible Affiliates",
            index=False
        )

        # Highlight styles
        zero_fill = PatternFill(
            start_color="FFC7CE",
            end_color="FFC7CE",
            fill_type="solid"
        )
        zero_font = Font(color="9C0006", bold=True)

        low_fill = PatternFill(
            start_color="FFEB9C",
            end_color="FFEB9C",
            fill_type="solid"
        )
        low_font = Font(color="9C6500", bold=True)

        # Excel formatting
        for sheet in writer.sheets.values():

            sheet.freeze_panes = "A2"
            sheet.auto_filter.ref = sheet.dimensions

            for column_cells in sheet.columns:
                max_length = max(
                    len(str(cell.value or ""))
                    for cell in column_cells
                )
                column_letter = column_cells[0].column_letter
                sheet.column_dimensions[
                    column_letter
                ].width = min(max_length + 3, 45)

            cr_col_letter = None
            status_col_idx = None

            for idx, cell in enumerate(sheet[1], start=1):
                if cell.value == "CR (%)":
                    cr_col_letter = cell.column_letter
                if cell.value == "Status":
                    status_col_idx = idx

            # Format CR column
            if cr_col_letter:
                for row in range(2, sheet.max_row + 1):
                    sheet[f"{cr_col_letter}{row}"].number_format = '0.00"%"'

            # Highlight Zero Conversions (red) and Low CR (amber) rows
            if status_col_idx:
                for row in range(2, sheet.max_row + 1):
                    status_val = sheet.cell(
                        row=row,
                        column=status_col_idx
                    ).value

                    if status_val == "Zero Conversions":
                        for col in range(1, sheet.max_column + 1):
                            cell = sheet.cell(row=row, column=col)
                            cell.fill = zero_fill
                            cell.font = zero_font
                    elif status_val == "Low CR":
                        for col in range(1, sheet.max_column + 1):
                            cell = sheet.cell(row=row, column=col)
                            cell.fill = low_fill
                            cell.font = low_font

    output.seek(0)

    return output.getvalue()


# ==================================================
# EXCEL EXPORT - VERTICAL WISE (NEW)
# Separate sheets: Global/India x Zero Conversions/Low CR
# ==================================================

def create_vertical_excel_report(prepared_df):

    output = BytesIO()

    sheets = {}
    for cluster in CLUSTERS:
        cdf = prepared_df[
            (prepared_df["Cluster"] == cluster) & (prepared_df["Eligible"])
        ]
        sheets[f"{cluster} - Zero Conversions"] = (
            cdf[cdf["Status"] == "Zero Conversions"]
            .sort_values(["Campaign Vertical", "Clicks"], ascending=[True, False])
        )
        sheets[f"{cluster} - Low CR"] = (
            cdf[cdf["Status"] == "Low CR"]
            .sort_values(["Campaign Vertical", "CR (%)"], ascending=[True, True])
        )

    sheets["All Prepared Data"] = prepared_df.sort_values(
        ["Cluster", "Campaign Vertical", "Clicks"],
        ascending=[False, True, False]
    )

    zero_fill = PatternFill(
        start_color="FFC7CE", end_color="FFC7CE", fill_type="solid"
    )
    zero_font = Font(color="9C0006", bold=True)
    low_fill = PatternFill(
        start_color="FFEB9C", end_color="FFEB9C", fill_type="solid"
    )
    low_font = Font(color="9C6500", bold=True)

    with pd.ExcelWriter(output, engine="openpyxl") as writer:

        for name, sdf in sheets.items():
            sdf[VERTICAL_COLS].to_excel(
                writer,
                sheet_name=name,
                index=False
            )

        for sheet in writer.sheets.values():

            sheet.freeze_panes = "A2"
            sheet.auto_filter.ref = sheet.dimensions

            for column_cells in sheet.columns:
                max_length = max(
                    len(str(cell.value or ""))
                    for cell in column_cells
                )
                sheet.column_dimensions[
                    column_cells[0].column_letter
                ].width = min(max_length + 3, 45)

            cr_col_letter = None
            status_col_idx = None

            for idx, cell in enumerate(sheet[1], start=1):
                if cell.value == "CR (%)":
                    cr_col_letter = cell.column_letter
                if cell.value == "Status":
                    status_col_idx = idx

            if cr_col_letter:
                for row in range(2, sheet.max_row + 1):
                    sheet[f"{cr_col_letter}{row}"].number_format = '0.00"%"'

            if status_col_idx:
                for row in range(2, sheet.max_row + 1):
                    status_val = sheet.cell(
                        row=row, column=status_col_idx
                    ).value

                    if status_val == "Zero Conversions":
                        for col in range(1, sheet.max_column + 1):
                            cell = sheet.cell(row=row, column=col)
                            cell.fill = zero_fill
                            cell.font = zero_font
                    elif status_val == "Low CR":
                        for col in range(1, sheet.max_column + 1):
                            cell = sheet.cell(row=row, column=col)
                            cell.fill = low_fill
                            cell.font = low_font

    output.seek(0)

    return output.getvalue()


# ==================================================
# SESSION STATE INITIALIZATION
# ==================================================

if "run_analysis" not in st.session_state:
    st.session_state["run_analysis"] = False
if "last_file_key" not in st.session_state:
    st.session_state["last_file_key"] = None
if "last_analysis_type" not in st.session_state:
    st.session_state["last_analysis_type"] = None


# ==================================================
# FILE UPLOAD & ANALYSIS SELECTION
# ==================================================

uploaded_file = st.file_uploader(
    "📂 Upload Campaign Data",
    type=["csv", "xlsx", "xls"]
)

if uploaded_file is not None:

    # Reset analysis state if a new file is uploaded
    current_file_key = f"{uploaded_file.name}_{uploaded_file.size}"
    if st.session_state["last_file_key"] != current_file_key:
        st.session_state["run_analysis"] = False
        st.session_state["last_file_key"] = current_file_key

    try:
        uploaded_file.seek(0)
        if uploaded_file.name.lower().endswith(".csv"):
            raw_df = pd.read_csv(uploaded_file)
        else:
            raw_df = pd.read_excel(uploaded_file)

        st.success(
            f"File uploaded successfully! "
            f"{len(raw_df):,} rows loaded."
        )

        # --------------------------------------------------
        # DROPDOWN TO CHOOSE ANALYSIS TYPE + RUN BUTTON
        # --------------------------------------------------
        st.divider()
        st.subheader("🧭 Select Analysis Type")

        sel_col1, sel_col2 = st.columns([3, 1])

        with sel_col1:
            analysis_type = st.selectbox(
                "Choose the report you want to run:",
                options=[
                    "Campaign-wise CR",
                    "Affiliate_ID-wise CR",
                    "Vertical wise CR"
                ],
                index=0
            )

        # Reset run flag if user switches dropdown option
        if st.session_state["last_analysis_type"] != analysis_type:
            st.session_state["run_analysis"] = False
            st.session_state["last_analysis_type"] = analysis_type

        with sel_col2:
            st.markdown("<div style='height: 28px;'></div>", unsafe_allow_html=True)
            if st.button("🚀 Start Analysis", type="primary", use_container_width=True):
                st.session_state["run_analysis"] = True

        # Wait until user clicks "Start Analysis"
        if not st.session_state["run_analysis"]:
            st.info(
                f"Selected **{analysis_type}**. Click **🚀 Start Analysis** "
                "to run the report."
            )
            st.stop()

        # ==================================================
        # OPTION 1: CAMPAIGN-WISE CR (EXISTING CODE)
        # ==================================================
        if analysis_type == "Campaign-wise CR":

            # Process data
            campaign_df = process_data(raw_df)

            # Campaign classification
            eligible_df = campaign_df[
                campaign_df["Clicks"] > click_threshold
            ].copy()

            zero_df = eligible_df[
                eligible_df["Pending Conversions"] == 0
            ].copy()

            low_df = eligible_df[
                (eligible_df["Pending Conversions"] > 0) &
                (eligible_df["CR (%)"] < cr_threshold)
            ].copy()

            healthy_df = eligible_df[
                (eligible_df["Pending Conversions"] > 0) &
                (eligible_df["CR (%)"] >= cr_threshold)
            ].copy()

            flagged_df = pd.concat(
                [zero_df, low_df],
                ignore_index=True
            )

            # Sort results
            zero_df = zero_df.sort_values(
                "Clicks", ascending=False
            )

            low_df = low_df.sort_values(
                "CR (%)", ascending=True
            )

            flagged_df = flagged_df.sort_values(
                "Clicks", ascending=False
            )

            # KPI Dashboard
            st.divider()
            st.subheader("📌 Campaign Overview")

            c1, c2, c3, c4 = st.columns(4)

            c1.metric("Total Campaigns", f"{len(campaign_df):,}")
            c2.metric("Eligible Campaigns", f"{len(eligible_df):,}")
            c3.metric("Zero Conversions", f"{len(zero_df):,}")
            c4.metric("Total Flagged", f"{len(flagged_df):,}")

            # Performance Summary
            st.divider()
            st.subheader("📊 Performance Summary")

            total_clicks = eligible_df["Clicks"].sum()
            total_conversions = eligible_df["Pending Conversions"].sum()
            overall_cr = (
                (total_conversions / total_clicks) * 100
                if total_clicks > 0 else 0
            )

            m1, m2, m3 = st.columns(3)

            m1.metric("Total Eligible Clicks", f"{total_clicks:,.0f}")
            m2.metric("Total Conversions", f"{total_conversions:,.0f}")
            m3.metric("Overall CR", f"{overall_cr:.2f}%")

            # Charts
            st.divider()
            st.subheader("📈 Campaign Analysis")

            chart_col1, chart_col2 = st.columns(2)

            with chart_col1:
                category_df = pd.DataFrame({
                    "Category": [
                        "Zero Conversions",
                        "Low CR",
                        "Healthy CR"
                    ],
                    "Campaigns": [
                        len(zero_df),
                        len(low_df),
                        len(healthy_df)
                    ]
                })

                fig = px.pie(
                    category_df,
                    names="Category",
                    values="Campaigns",
                    hole=0.45,
                    title="Campaign Distribution"
                )

                st.plotly_chart(fig, use_container_width=True)

            with chart_col2:
                if not flagged_df.empty:
                    top_campaigns = flagged_df.nsmallest(
                        10, "CR (%)"
                    ).copy()

                    top_campaigns["Campaign Label"] = (
                        top_campaigns["Campaign"].astype(str).str.slice(0, 35)
                        + " ("
                        + top_campaigns["Campaign ID"].astype(str)
                        + ")"
                    )

                    fig = px.bar(
                        top_campaigns.sort_values("CR (%)"),
                        x="CR (%)",
                        y="Campaign Label",
                        orientation="h",
                        hover_data=[
                            "Campaign ID",
                            "Clicks",
                            "Pending Conversions"
                        ],
                        title="10 Lowest CR Campaigns"
                    )

                    st.plotly_chart(fig, use_container_width=True)
                else:
                    st.info("No low CR campaigns found.")

            # Filters
            st.divider()
            st.subheader("🔍 Filter Campaigns")

            filter_col1, filter_col2 = st.columns(2)

            if "Campaign Vertical" in raw_df.columns:
                vertical_options = (
                    raw_df["Campaign Vertical"]
                    .dropna()
                    .astype(str)
                    .unique()
                    .tolist()
                )
                vertical_options = ["All"] + sorted(vertical_options)
            else:
                vertical_options = ["All"]

            with filter_col1:
                selected_vertical = st.selectbox(
                    "Campaign Vertical",
                    vertical_options
                )

            with filter_col2:
                search_campaign = st.text_input(
                    "Search Campaign ID or Campaign Name"
                )

            # Vertical mapping
            display_df = campaign_df.copy()

            if "Campaign Vertical" in raw_df.columns:
                vertical_map = (
                    raw_df.groupby(
                        ["Campaign ID", "Campaign"]
                    )["Campaign Vertical"]
                    .agg(
                        lambda x: ", ".join(
                            sorted(set(x.dropna().astype(str)))
                        )
                    )
                    .reset_index()
                )

                display_df = display_df.merge(
                    vertical_map,
                    on=["Campaign ID", "Campaign"],
                    how="left"
                )
            else:
                display_df["Campaign Vertical"] = "Not Available"

            if selected_vertical != "All":
                display_df = display_df[
                    display_df["Campaign Vertical"].apply(
                        lambda x: selected_vertical in str(x).split(", ")
                    )
                ]

            if search_campaign.strip():
                search_text = search_campaign.strip().lower()
                display_df = display_df[
                    display_df["Campaign"].astype(str)
                    .str.lower().str.contains(search_text, na=False) |
                    display_df["Campaign ID"].astype(str)
                    .str.contains(search_text, na=False)
                ]

            display_df = display_df[
                display_df["Clicks"] > click_threshold
            ].copy()

            display_df["Status"] = "Healthy CR"

            display_df.loc[
                display_df["Pending Conversions"] == 0,
                "Status"
            ] = "Zero Conversions"

            display_df.loc[
                (display_df["Pending Conversions"] > 0) &
                (display_df["CR (%)"] < cr_threshold),
                "Status"
            ] = "Low CR"

            # Tabs
            tab1, tab2, tab3, tab4 = st.tabs([
                "🚨 All Flagged",
                "🔴 Zero Conversions",
                "🟠 Low CR",
                "🟢 Healthy Campaigns"
            ])

            columns_to_show = [
                "Campaign ID",
                "Campaign",
                "Campaign Vertical",
                "Clicks",
                "Pending Conversions",
                "CR (%)"
            ]

            filtered_zero = display_df[display_df["Status"] == "Zero Conversions"]
            filtered_low = display_df[display_df["Status"] == "Low CR"]
            filtered_healthy = display_df[display_df["Status"] == "Healthy CR"]
            filtered_flagged = display_df[
                display_df["Status"].isin(["Zero Conversions", "Low CR"])
            ]

            with tab1:
                st.write(f"Total flagged campaigns: **{len(filtered_flagged)}**")
                st.dataframe(
                    filtered_flagged[columns_to_show + ["Status"]],
                    use_container_width=True,
                    hide_index=True,
                    column_config={
                        "CR (%)": st.column_config.NumberColumn(
                            "CR (%)",
                            format="%.2f%%"
                        )
                    }
                )

            with tab2:
                st.write(f"Zero conversion campaigns: **{len(filtered_zero)}**")
                st.dataframe(
                    filtered_zero[columns_to_show],
                    use_container_width=True,
                    hide_index=True
                )

            with tab3:
                st.write(f"Low CR campaigns: **{len(filtered_low)}**")
                st.dataframe(
                    filtered_low[columns_to_show],
                    use_container_width=True,
                    hide_index=True
                )

            with tab4:
                st.write(f"Healthy campaigns: **{len(filtered_healthy)}**")
                st.dataframe(
                    filtered_healthy[columns_to_show],
                    use_container_width=True,
                    hide_index=True
                )

            # Excel download
            st.divider()
            st.subheader("📥 Download Campaign Excel Report")

            excel_data = create_excel_report(
                zero_df,
                low_df,
                eligible_df.sort_values("Clicks", ascending=False)
            )

            st.download_button(
                label="⬇️ Download Campaign-wise Excel Report",
                data=excel_data,
                file_name="Campaign_Low_CR_Analysis.xlsx",
                mime=(
                    "application/vnd.openxmlformats-officedocument."
                    "spreadsheetml.sheet"
                ),
                use_container_width=True
            )

            st.caption(
                "Excel contains three sheets: Zero Conversions, "
                "Low CR and All Campaigns."
            )

        # ==================================================
        # OPTION 2: AFFILIATE_ID-WISE CR (EXISTING)
        # ==================================================
        elif analysis_type == "Affiliate_ID-wise CR":

            # Process affiliate data using Publisher ID only
            affiliate_df = process_affiliate_data(raw_df)

            # Classify eligible affiliates
            eligible_aff = affiliate_df[
                affiliate_df["Clicks"] > click_threshold
            ].copy()

            eligible_aff["Status"] = "Healthy CR"

            eligible_aff.loc[
                eligible_aff["Pending Conversions"] == 0,
                "Status"
            ] = "Zero Conversions"

            eligible_aff.loc[
                (eligible_aff["Pending Conversions"] > 0) &
                (eligible_aff["CR (%)"] < cr_threshold),
                "Status"
            ] = "Low CR"

            zero_aff = eligible_aff[
                eligible_aff["Status"] == "Zero Conversions"
            ].sort_values("Clicks", ascending=False).copy()

            low_aff = eligible_aff[
                eligible_aff["Status"] == "Low CR"
            ].sort_values("CR (%)", ascending=True).copy()

            healthy_aff = eligible_aff[
                eligible_aff["Status"] == "Healthy CR"
            ].sort_values("Clicks", ascending=False).copy()

            flagged_aff = eligible_aff[
                eligible_aff["Status"].isin(["Zero Conversions", "Low CR"])
            ].sort_values(["Status", "Clicks"], ascending=[False, False]).copy()

            # KPI Dashboard
            st.divider()
            st.subheader("🤝 Affiliate_ID (Publisher ID) Overview")

            a1, a2, a3, a4, a5 = st.columns(5)

            a1.metric("Total Affiliate IDs", f"{len(affiliate_df):,}")
            a2.metric("Eligible Affiliate IDs", f"{len(eligible_aff):,}")
            a3.metric("Zero Conversions", f"{len(zero_aff):,}")
            a4.metric("Low CR Affiliates", f"{len(low_aff):,}")
            a5.metric("Total Flagged", f"{len(flagged_aff):,}")

            # Performance Summary
            st.divider()
            st.subheader("📊 Affiliate Performance Summary")

            total_aff_clicks = eligible_aff["Clicks"].sum()
            total_aff_conv = eligible_aff["Pending Conversions"].sum()
            flagged_clicks = flagged_aff["Clicks"].sum()
            overall_aff_cr = (
                (total_aff_conv / total_aff_clicks) * 100
                if total_aff_clicks > 0 else 0
            )

            pm1, pm2, pm3, pm4 = st.columns(4)

            pm1.metric("Total Eligible Clicks", f"{total_aff_clicks:,.0f}")
            pm2.metric("Flagged (Low/Zero CR) Clicks", f"{flagged_clicks:,.0f}")
            pm3.metric("Total Conversions", f"{total_aff_conv:,.0f}")
            pm4.metric("Overall CR", f"{overall_aff_cr:.2f}%")

            # Charts
            st.divider()
            st.subheader("📈 Affiliate_ID CR Analysis")

            aff_chart1, aff_chart2 = st.columns(2)

            with aff_chart1:
                aff_cat_df = pd.DataFrame({
                    "Category": [
                        "Zero Conversions",
                        "Low CR",
                        "Healthy CR"
                    ],
                    "Affiliates": [
                        len(zero_aff),
                        len(low_aff),
                        len(healthy_aff)
                    ]
                })

                fig_pie = px.pie(
                    aff_cat_df,
                    names="Category",
                    values="Affiliates",
                    hole=0.45,
                    color="Category",
                    color_discrete_map={
                        "Zero Conversions": "#e74c3c",
                        "Low CR": "#f39c12",
                        "Healthy CR": "#2ecc71"
                    },
                    title="Affiliate_ID Distribution"
                )

                st.plotly_chart(fig_pie, use_container_width=True)

            with aff_chart2:
                if not flagged_aff.empty:
                    top_flagged_aff = flagged_aff.nlargest(
                        10, "Clicks"
                    ).copy()
                    top_flagged_aff["Publisher ID"] = (
                        "ID: " + top_flagged_aff["Publisher ID"].astype(str)
                    )

                    fig_bar = px.bar(
                        top_flagged_aff.sort_values("Clicks", ascending=True),
                        x="Clicks",
                        y="Publisher ID",
                        color="Status",
                        color_discrete_map={
                            "Zero Conversions": "#e74c3c",
                            "Low CR": "#f39c12"
                        },
                        orientation="h",
                        hover_data=["Pending Conversions", "CR (%)"],
                        title="Top 10 Flagged Affiliate IDs by Clicks"
                    )

                    st.plotly_chart(fig_bar, use_container_width=True)
                else:
                    st.info("No low CR Affiliate IDs found.")

            # Search Filter
            st.divider()
            st.subheader("🔍 Highlighted Low CR Affiliate_ID Summary")

            search_aff = st.text_input(
                "Search Publisher ID (Affiliate ID)"
            )

            aff_display = eligible_aff.copy()

            if search_aff.strip():
                search_text = search_aff.strip().lower()
                aff_display = aff_display[
                    aff_display["Publisher ID"].astype(str)
                    .str.lower().str.contains(search_text, na=False)
                ]

            aff_cols = ["Publisher ID"]
            if "Active Campaigns" in aff_display.columns:
                aff_cols.append("Active Campaigns")
            aff_cols += ["Clicks", "Pending Conversions", "CR (%)", "Status"]

            f_flagged = aff_display[
                aff_display["Status"].isin(["Zero Conversions", "Low CR"])
            ].sort_values(["Status", "Clicks"], ascending=[False, False])

            f_zero = aff_display[
                aff_display["Status"] == "Zero Conversions"
            ].sort_values("Clicks", ascending=False)

            f_low = aff_display[
                aff_display["Status"] == "Low CR"
            ].sort_values("CR (%)", ascending=True)

            f_healthy = aff_display[
                aff_display["Status"] == "Healthy CR"
            ].sort_values("Clicks", ascending=False)

            format_dict = {
                "Clicks": "{:,.0f}",
                "Pending Conversions": "{:,.0f}",
                "CR (%)": "{:.2f}%"
            }
            if "Active Campaigns" in aff_display.columns:
                format_dict["Active Campaigns"] = "{:,.0f}"

            # Tabs for Affiliate_ID summary
            atab1, atab2, atab3, atab4 = st.tabs([
                "🚨 Highlighted Low CR Summary",
                "🔴 Zero Conversions",
                "🟠 Low CR Only",
                "🟢 Healthy Affiliates"
            ])

            with atab1:
                st.write(
                    f"Flagged Affiliate IDs (🔴 Zero Conversions & 🟠 Low CR): "
                    f"**{len(f_flagged)}**"
                )
                if not f_flagged.empty:
                    styled_flagged = (
                        f_flagged[aff_cols]
                        .style
                        .apply(highlight_affiliate_status, axis=1)
                        .format(format_dict)
                    )
                    st.dataframe(
                        styled_flagged,
                        use_container_width=True,
                        hide_index=True
                    )
                else:
                    st.success("No flagged Affiliate IDs for the current thresholds.")

            with atab2:
                st.write(f"Zero conversion Affiliate IDs: **{len(f_zero)}**")
                if not f_zero.empty:
                    styled_zero = (
                        f_zero[aff_cols]
                        .style
                        .apply(highlight_affiliate_status, axis=1)
                        .format(format_dict)
                    )
                    st.dataframe(
                        styled_zero,
                        use_container_width=True,
                        hide_index=True
                    )
                else:
                    st.info("No Zero Conversion Affiliate IDs found.")

            with atab3:
                st.write(f"Low CR Affiliate IDs: **{len(f_low)}**")
                if not f_low.empty:
                    styled_low = (
                        f_low[aff_cols]
                        .style
                        .apply(highlight_affiliate_status, axis=1)
                        .format(format_dict)
                    )
                    st.dataframe(
                        styled_low,
                        use_container_width=True,
                        hide_index=True
                    )
                else:
                    st.info("No Low CR Affiliate IDs found.")

            with atab4:
                st.write(f"Healthy Affiliate IDs: **{len(f_healthy)}**")
                st.dataframe(
                    f_healthy[aff_cols],
                    use_container_width=True,
                    hide_index=True,
                    column_config={
                        "CR (%)": st.column_config.NumberColumn(
                            "CR (%)",
                            format="%.2f%%"
                        )
                    }
                )

            # Excel download for Affiliate_ID-wise CR
            st.divider()
            st.subheader("📥 Download Affiliate_ID Excel Report")

            aff_excel_data = create_affiliate_excel_report(
                flagged_aff[aff_cols],
                zero_aff[aff_cols],
                low_aff[aff_cols],
                eligible_aff.sort_values("Clicks", ascending=False)[aff_cols]
            )

            st.download_button(
                label="⬇️ Download Affiliate_ID-wise Excel Report",
                data=aff_excel_data,
                file_name="Affiliate_ID_Low_CR_Analysis.xlsx",
                mime=(
                    "application/vnd.openxmlformats-officedocument."
                    "spreadsheetml.sheet"
                ),
                use_container_width=True
            )

            st.caption(
                "Excel contains four sheets with red/amber Low CR highlighting: "
                "Low CR Summary, Zero Conversions, Low CR Affiliates, and All Eligible Affiliates."
            )

        # ==================================================
        # OPTION 3: VERTICAL WISE CR (NEW)
        # ==================================================
        elif analysis_type == "Vertical wise CR":

            prepared_df, rows_removed, rows_kept = process_vertical_data(
                raw_df, cr_threshold
            )

            if prepared_df.empty:
                st.warning(
                    "No data left after keeping only Ecommerce, Travel, "
                    "Utility and Lead Gen India verticals."
                )
                st.stop()

            eligible_v = prepared_df[prepared_df["Eligible"]]
            flagged_v = eligible_v[
                eligible_v["Status"].isin(["Zero Conversions", "Low CR"])
            ]

            # KPI Dashboard
            st.divider()
            st.subheader("🧱 Vertical wise Overview")

            k1, k2, k3, k4, k5 = st.columns(5)
            k1.metric("Rows Removed (other/blank verticals)", f"{rows_removed:,}")
            k2.metric("Rows Kept", f"{rows_kept:,}")
            k3.metric("Campaigns Prepared", f"{len(prepared_df):,}")
            k4.metric("Eligible Campaigns", f"{len(eligible_v):,}")
            k5.metric("Total Flagged", f"{len(flagged_v):,}")

            with st.expander("🧹 View prepared data (after vertical cleanup + Cluster)"):
                st.dataframe(
                    prepared_df[VERTICAL_COLS],
                    use_container_width=True,
                    hide_index=True,
                    column_config={
                        "CR (%)": st.column_config.NumberColumn(
                            "CR (%)", format="%.2f%%"
                        )
                    }
                )

            # Chart: flagged campaigns per Cluster / Vertical
            st.divider()
            st.subheader("📈 Flagged Campaigns by Cluster & Vertical")

            if not flagged_v.empty:
                chart_df = (
                    flagged_v
                    .groupby(["Cluster", "Campaign Vertical", "Status"])
                    .size()
                    .reset_index(name="Campaigns")
                )
                fig_v = px.bar(
                    chart_df,
                    x="Campaign Vertical",
                    y="Campaigns",
                    color="Status",
                    facet_col="Cluster",
                    color_discrete_map={
                        "Zero Conversions": "#e74c3c",
                        "Low CR": "#f39c12"
                    },
                    title="Zero Conversions & Low CR Campaigns"
                )
                st.plotly_chart(fig_v, use_container_width=True)
            else:
                st.info("No flagged campaigns for the current limits.")

            # Filters (apply to both clusters)
            st.divider()
            st.subheader("🔍 Filters")

            vf1, vf2 = st.columns(2)
            vertical_choices = sorted(
                prepared_df["Campaign Vertical"].unique().tolist()
            )

            with vf1:
                selected_verticals = st.multiselect(
                    "Campaign Vertical",
                    options=vertical_choices,
                    default=vertical_choices
                )
            with vf2:
                search_v = st.text_input(
                    "Search Campaign ID or Campaign Name",
                    key="search_vertical"
                )

            view_df = prepared_df[
                prepared_df["Campaign Vertical"].isin(selected_verticals)
            ].copy()

            if search_v.strip():
                s = search_v.strip().lower()
                view_df = view_df[
                    view_df["Campaign"].astype(str)
                    .str.lower().str.contains(s, na=False, regex=False) |
                    view_df["Campaign ID"].astype(str)
                    .str.contains(s, na=False, regex=False)
                ]

            v_format = {
                "Click Limit": "{:,.0f}",
                "Clicks": "{:,.0f}",
                "Pending Conversions": "{:,.0f}",
                "CR (%)": "{:.2f}%"
            }

            # ---- Global first, then India ----
            for cluster in CLUSTERS:

                cdf = view_df[view_df["Cluster"] == cluster]
                c_elig = cdf[cdf["Eligible"]]
                c_zero = c_elig[
                    c_elig["Status"] == "Zero Conversions"
                ].sort_values("Clicks", ascending=False)
                c_low = c_elig[
                    c_elig["Status"] == "Low CR"
                ].sort_values("CR (%)", ascending=True)

                icon = "🌍" if cluster == "Global" else "🇮🇳"
                st.divider()
                st.header(f"{icon} {cluster} Cluster")

                if cluster == "Global":
                    st.caption(
                        "Click limits (clicks greater than): Ecommerce "
                        f"{GLOBAL_LIMITS['Ecommerce']:,} | Travel "
                        f"{GLOBAL_LIMITS['Travel']:,} | Utility "
                        f"{GLOBAL_LIMITS['Utility']:,}"
                    )
                else:
                    st.caption(
                        f"Click limit (clicks greater than): {INDIA_LIMIT:,} "
                        "for Ecommerce, Travel and Lead Gen India"
                    )

                g1, g2, g3, g4 = st.columns(4)
                g1.metric("Campaigns", f"{len(cdf):,}")
                g2.metric("Eligible Campaigns", f"{len(c_elig):,}")
                g3.metric("Zero Conversions", f"{len(c_zero):,}")
                g4.metric("Low CR", f"{len(c_low):,}")

                # Vertical summary table
                if not cdf.empty:
                    summ = (
                        cdf.groupby("Campaign Vertical")
                        .agg(**{
                            "Click Limit": ("Click Limit", "first"),
                            "Campaigns": ("Campaign ID", "count"),
                            "Eligible": ("Eligible", "sum"),
                            "Zero Conversions": (
                                "Status",
                                lambda s: (s == "Zero Conversions").sum()
                            ),
                            "Low CR": (
                                "Status",
                                lambda s: (s == "Low CR").sum()
                            ),
                        })
                        .reset_index()
                    )
                    st.dataframe(
                        summ,
                        use_container_width=True,
                        hide_index=True,
                        column_config={
                            "Click Limit": st.column_config.NumberColumn(
                                "Click Limit (>)", format="%d"
                            )
                        }
                    )

                zt, lt = st.tabs([
                    f"🔴 {cluster} - Zero Conversions ({len(c_zero)})",
                    f"🟠 {cluster} - Low CR ({len(c_low)})"
                ])

                with zt:
                    if not c_zero.empty:
                        st.dataframe(
                            c_zero[VERTICAL_COLS]
                            .style
                            .apply(highlight_affiliate_status, axis=1)
                            .format(v_format),
                            use_container_width=True,
                            hide_index=True
                        )
                    else:
                        st.success(
                            f"No Zero Conversion campaigns in {cluster}."
                        )

                with lt:
                    if not c_low.empty:
                        st.dataframe(
                            c_low[VERTICAL_COLS]
                            .style
                            .apply(highlight_affiliate_status, axis=1)
                            .format(v_format),
                            use_container_width=True,
                            hide_index=True
                        )
                    else:
                        st.success(
                            f"No Low CR campaigns in {cluster}."
                        )

            # Excel download
            st.divider()
            st.subheader("📥 Download Vertical wise Excel Report")

            v_excel = create_vertical_excel_report(prepared_df)

            st.download_button(
                label="⬇️ Download Vertical wise Excel Report",
                data=v_excel,
                file_name="Vertical_wise_CR_Analysis.xlsx",
                mime=(
                    "application/vnd.openxmlformats-officedocument."
                    "spreadsheetml.sheet"
                ),
                use_container_width=True
            )

            st.caption(
                "Excel contains five sheets with red/amber highlighting: "
                "Global - Zero Conversions, Global - Low CR, "
                "India - Zero Conversions, India - Low CR and All Prepared Data."
            )

    except Exception as e:
        st.error(f"Something went wrong: {e}")

else:
    st.session_state["run_analysis"] = False

    st.info(
        "Please upload your campaign CSV or Excel file "
        "to start the analysis."
    )

    st.markdown("""
    ### Available Features

- Choose between **Campaign-wise CR**, **Affiliate_ID-wise CR** and **Vertical wise CR** after file upload
- On-demand execution via **Start Analysis** button
- Automatic CR calculation with adjustable Click and CR thresholds
- Vertical wise CR: auto-cleanup of verticals, Global/India Cluster, vertical-specific click limits
- Highlighted Zero Conversion & Low CR summaries (red & amber color-coding)
- Interactive charts, search, and filters
- Dedicated multi-sheet Excel download for every analysis mode
    """)
