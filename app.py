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
# DATA PROCESSING - AFFILIATE ID WISE (NEW)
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
# EXCEL EXPORT - AFFILIATE ID WISE (NEW, HIGHLIGHTED)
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
                    "Affiliate_ID-wise CR"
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
        # OPTION 2: AFFILIATE_ID-WISE CR (NEW)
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

- Choose between **Campaign-wise CR** and **Affiliate_ID-wise CR** after file upload
- On-demand execution via **Start Analysis** button
- Automatic CR calculation with adjustable Click and CR thresholds
- Highlighted Zero Conversion & Low CR summaries (red & amber color-coding)
- Interactive charts, search, and filters
- Dedicated multi-sheet Excel download for both analysis modes
    """)
