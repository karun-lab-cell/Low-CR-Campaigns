
import streamlit as st
import pandas as pd
import plotly.express as px
from io import BytesIO

# --------------------------------------------------
# PAGE CONFIGURATION
# --------------------------------------------------

st.set_page_config(
    page_title="Campaign Performance Analyzer",
    page_icon="📊",
    layout="wide"
)

st.title("📊 Campaign Performance Analyzer")
st.caption("Identify campaigns receiving high clicks but generating low conversions.")

# --------------------------------------------------
# SIDEBAR SETTINGS
# --------------------------------------------------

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
    "Campaigns with clicks above the threshold "
    "will be checked for low conversion rates."
)

# --------------------------------------------------
# FILE UPLOAD
# --------------------------------------------------

uploaded_file = st.file_uploader(
    "📂 Upload Campaign Data (CSV or Excel)",
    type=["csv", "xlsx", "xls"]
)

# --------------------------------------------------
# DATA PROCESSING FUNCTION
# --------------------------------------------------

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
        st.error(
            f"Missing required columns: {missing_columns}"
        )
        st.stop()

    df = df.copy()

    # Convert numeric columns
    for col in ["Clicks", "Pending Conversions"]:
        df[col] = pd.to_numeric(
            df[col], errors="coerce"
        ).fillna(0)

    # Remove invalid campaign identifiers
    df = df.dropna(
        subset=["Campaign ID", "Campaign"]
    )

    # Aggregate publisher-level data into campaign-level data
    campaign_data = df.groupby(
        ["Campaign ID", "Campaign"],
        as_index=False
    ).agg({
        "Clicks": "sum",
        "Pending Conversions": "sum"
    })

    # Calculate campaign-level CR
    campaign_data["CR (%)"] = (
        campaign_data["Pending Conversions"]
        / campaign_data["Clicks"].replace(0, pd.NA)
    ) * 100

    campaign_data["CR (%)"] = (
        campaign_data["CR (%)"].fillna(0)
    )

    return campaign_data


# --------------------------------------------------
# EXCEL EXPORT FUNCTION
# --------------------------------------------------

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

        # Format Excel sheets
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

    output.seek(0)

    return output.getvalue()


# --------------------------------------------------
# MAIN APPLICATION
# --------------------------------------------------

if uploaded_file is not None:

    try:

        # Read uploaded file
        if uploaded_file.name.endswith(".csv"):
            raw_df = pd.read_csv(uploaded_file)
        else:
            raw_df = pd.read_excel(uploaded_file)

        st.success(
            f"File uploaded successfully! "
            f"{len(raw_df):,} rows loaded."
        )

        # Process campaign data
        campaign_df = process_data(raw_df)

        # Apply click threshold
        eligible_df = campaign_df[
            campaign_df["Clicks"] > click_threshold
        ].copy()

        # Identify zero conversion campaigns
        zero_df = eligible_df[
            eligible_df["Pending Conversions"] == 0
        ].copy()

        # Identify non-zero but low CR campaigns
        low_df = eligible_df[
            (eligible_df["Pending Conversions"] > 0) &
            (eligible_df["CR (%)"] < cr_threshold)
        ].copy()

        # Healthy campaigns
        healthy_df = eligible_df[
            eligible_df["CR (%)"] >= cr_threshold
        ].copy()

        # Combined flagged campaigns
        flagged_df = pd.concat(
            [zero_df, low_df],
            ignore_index=True
        )

        # Sort by clicks, highest first
        zero_df = zero_df.sort_values(
            "Clicks", ascending=False
        )

        low_df = low_df.sort_values(
            "CR (%)", ascending=True
        )

        flagged_df = flagged_df.sort_values(
            "Clicks", ascending=False
        )

        # --------------------------------------------------
        # KPI DASHBOARD
        # --------------------------------------------------

        st.divider()
        st.subheader("📌 Campaign Overview")

        col1, col2, col3, col4 = st.columns(4)

        col1.metric(
            "Total Campaigns",
            f"{len(campaign_df):,}"
        )

        col2.metric(
            "Eligible Campaigns",
            f"{len(eligible_df):,}"
        )

        col3.metric(
            "Zero Conversions",
            f"{len(zero_df):,}"
        )

        col4.metric(
            "Low CR Campaigns",
            f"{len(flagged_df):,}"
        )

        # --------------------------------------------------
        # ADDITIONAL METRICS
        # --------------------------------------------------

        st.divider()
        st.subheader("📊 Performance Summary")

        total_clicks = int(eligible_df["Clicks"].sum())
        total_conversions = int(
            eligible_df["Pending Conversions"].sum()
        )

        overall_cr = (
            total_conversions / total_clicks * 100
            if total_clicks > 0 else 0
        )

        m1, m2, m3 = st.columns(3)

        m1.metric(
            "Total Eligible Clicks",
            f"{total_clicks:,}"
        )

        m2.metric(
            "Total Eligible Conversions",
            f"{total_conversions:,}"
        )

        m3.metric(
            "Overall CR",
            f"{overall_cr:.2f}%"
        )

        # --------------------------------------------------
        # INTERACTIVE CHARTS
        # --------------------------------------------------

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

            st.plotly_chart(
                fig,
                use_container_width=True
            )

        with chart_col2:

            if not flagged_df.empty:

                top_campaigns = (
                    flagged_df.nsmallest(
                        10, "CR (%)"
                    ).copy()
                )

                top_campaigns["Campaign Label"] = (
                    top_campaigns["Campaign"].str.slice(0, 35)
                    + " ("
                    + top_campaigns["Campaign ID"].astype(str)
                    + ")"
                )

                fig = px.bar(
                    top_campaigns.sort_values("CR (%)"),
                    x="CR (%)",
                    y="Campaign Label",
                    orientation="h",
                    color="CR (%)",
                    hover_data=[
                        "Campaign ID",
                        "Clicks",
                        "Pending Conversions"
                    ],
                    title="10 Lowest CR Campaigns"
                )

                st.plotly_chart(
                    fig,
                    use_container_width=True
                )

            else:
                st.info("No low CR campaigns found.")

        # --------------------------------------------------
        # FILTERS
        # --------------------------------------------------

        st.divider()
        st.subheader("🔍 Filter Campaigns")

        filter_col1, filter_col2 = st.columns(2)

        with filter_col1:

            vertical_options = ["All"]

            if "Campaign Vertical" in raw_df.columns:

                vertical_options += sorted(
                    raw_df["Campaign Vertical"]
                    .dropna()
                    .astype(str)
                    .unique()
                    .tolist()
                )

            selected_vertical = st.selectbox(
                "Campaign Vertical",
                vertical_options
            )

        with filter_col2:

            search_campaign = st.text_input(
                "Search Campaign ID or Campaign Name"
            )

        # Build vertical mapping for filtering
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

            display_df = campaign_df.merge(
                vertical_map,
                on=["Campaign ID", "Campaign"],
                how="left"
            )

        else:
            display_df = campaign_df.copy()
            display_df["Campaign Vertical"] = "Not Available"

        # Filter by vertical
        if selected_vertical != "All":

            display_df = display_df[
                display_df["Campaign Vertical"] ==
                selected_vertical
            ]

        # Filter by campaign search
        if search_campaign:

            search_text = search_campaign.strip().lower()

            display_df = display_df[
                display_df["Campaign"].astype(str)
                .str.lower().str.contains(
                    search_text, na=False
                ) |
                display_df["Campaign ID"].astype(str)
                .str.contains(search_text, na=False)
            ]

        # Only eligible campaigns
        display_df = display_df[
            display_df["Clicks"] > click_threshold
        ].copy()

        # Categorize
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

        # --------------------------------------------------
        # TABS
        # --------------------------------------------------

        tab1, tab2, tab3, tab4 = st.tabs([
            "🚨 All Flagged",
            "🔴 Zero Conversions",
            "🟠 Low CR",
            "🟢 Healthy Campaigns"
        ])

        columns_to_show = [
            "Campaign ID",
            "Campaign",
            "Clicks",
            "Pending Conversions",
            "CR (%)"
        ]

        # Apply filters to all tabs
        filtered_zero = display_df[
            display_df["Status"] == "Zero Conversions"
        ]

        filtered_low = display_df[
            display_df["Status"] == "Low CR"
        ]

        filtered_healthy = display_df[
            display_df["Status"] == "Healthy CR"
        ]

        filtered_flagged = display_df[
            display_df["Status"].isin([
                "Zero Conversions",
                "Low CR"
            ])
        ]

        with tab1:

            st.write(
                f"Total flagged campaigns: "
                f"**{len(filtered_flagged)}**"
            )

            st.dataframe(
                filtered_flagged[
                    columns_to_show + ["Status"]
                ],
                use_container_width=True,
                hide_index=True
            )

        with tab2:

            st.write(
                f"Zero conversion campaigns: "
                f"**{len(filtered_zero)}**"
            )

            st.dataframe(
                filtered_zero[columns_to_show],
                use_container_width=True,
                hide_index=True
            )

        with tab3:

            st.write(
                f"Low CR campaigns: **{len(filtered_low)}**"
            )

            st.dataframe(
                filtered_low[columns_to_show],
                use_container_width=True,
                hide_index=True
            )

        with tab4:

            st.write(
                f"Healthy campaigns: "
                f"**{len(filtered_healthy)}**"
            )

            st.dataframe(
                filtered_healthy[columns_to_show],
                use_container_width=True,
                hide_index=True
            )

        # --------------------------------------------------
        # EXCEL DOWNLOAD
        # --------------------------------------------------

        st.divider()
        st.subheader("📥 Download Reports")

        excel_data = create_excel_report(
            zero_df,
            low_df,
            eligible_df.sort_values(
                "Clicks", ascending=False
            )
        )

        st.download_button(
            label="⬇️ Download Complete Excel Report",
            data=excel_data,
            file_name="Campaign_Low_CR_Analysis.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True
        )

        st.caption(
            "Excel report contains Zero Conversions, "
            "Low CR and All Campaigns sheets."
        )

    except Exception as e:

        st.error(f"Something went wrong: {e}")

else:

    st.info(
        "👆 Please upload your campaign CSV or Excel file "
        "to start the analysis."
    )

    st.markdown("""
    ### Features

    - Automatic campaign-level CR calculation
    - Zero conversion campaign identification
    - Low CR campaign identification
    - Interactive dashboard and charts
    - Campaign search and vertical filters
    - Three-sheet Excel export
    """)
