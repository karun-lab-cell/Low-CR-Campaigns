
import streamlit as st
import pandas as pd
import plotly.express as px
import numpy as np
from io import BytesIO

# ==================================================
# PAGE CONFIGURATION
# ==================================================

st.set_page_config(
    page_title="Campaign Performance Analyzer",
    page_icon="📊",
    layout="wide"
)

st.title("📊 Campaign Performance Analyzer")
st.caption(
    "Identify campaigns with high clicks but low or zero conversions."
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
    "Campaigns with clicks greater than the selected "
    "threshold will be analyzed."
)

# ==================================================
# DATA PROCESSING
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
# EXCEL EXPORT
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
# FILE UPLOAD
# ==================================================

uploaded_file = st.file_uploader(
    "📂 Upload Campaign Data",
    type=["csv", "xlsx", "xls"]
)

if uploaded_file is not None:

    try:

        # Read file
        if uploaded_file.name.lower().endswith(".csv"):

            raw_df = pd.read_csv(uploaded_file)

        else:

            raw_df = pd.read_excel(uploaded_file)

        st.success(
            f"File uploaded successfully! "
            f"{len(raw_df):,} rows loaded."
        )

        # Process data
        campaign_df = process_data(raw_df)

        # ==================================================
        # CAMPAIGN CLASSIFICATION
        # ==================================================

        eligible_df = campaign_df[
            campaign_df["Clicks"] > click_threshold
        ].copy()

        # Zero conversions
        zero_df = eligible_df[
            eligible_df["Pending Conversions"] == 0
        ].copy()

        # Low CR campaigns
        low_df = eligible_df[
            (eligible_df["Pending Conversions"] > 0) &
            (eligible_df["CR (%)"] < cr_threshold)
        ].copy()

        # Healthy campaigns
        healthy_df = eligible_df[
            (eligible_df["Pending Conversions"] > 0) &
            (eligible_df["CR (%)"] >= cr_threshold)
        ].copy()

        # Combined flagged campaigns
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

        # ==================================================
        # KPI DASHBOARD
        # ==================================================

        st.divider()
        st.subheader("📌 Campaign Overview")

        c1, c2, c3, c4 = st.columns(4)

        c1.metric(
            "Total Campaigns",
            f"{len(campaign_df):,}"
        )

        c2.metric(
            "Eligible Campaigns",
            f"{len(eligible_df):,}"
        )

        c3.metric(
            "Zero Conversions",
            f"{len(zero_df):,}"
        )

        c4.metric(
            "Total Flagged",
            f"{len(flagged_df):,}"
        )

        # ==================================================
        # PERFORMANCE SUMMARY
        # ==================================================

        st.divider()
        st.subheader("📊 Performance Summary")

        total_clicks = eligible_df["Clicks"].sum()

        total_conversions = (
            eligible_df["Pending Conversions"].sum()
        )

        overall_cr = (
            (total_conversions / total_clicks) * 100
            if total_clicks > 0 else 0
        )

        m1, m2, m3 = st.columns(3)

        m1.metric(
            "Total Eligible Clicks",
            f"{total_clicks:,.0f}"
        )

        m2.metric(
            "Total Conversions",
            f"{total_conversions:,.0f}"
        )

        m3.metric(
            "Overall CR",
            f"{overall_cr:.2f}%"
        )

        # ==================================================
        # CHARTS
        # ==================================================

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

                # Numeric CR sorting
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

                st.plotly_chart(
                    fig,
                    use_container_width=True
                )

            else:

                st.info("No low CR campaigns found.")

        # ==================================================
        # FILTERS
        # ==================================================

        st.divider()
        st.subheader("🔍 Filter Campaigns")

        filter_col1, filter_col2 = st.columns(2)

        # Vertical filter
        if "Campaign Vertical" in raw_df.columns:

            vertical_options = (
                raw_df["Campaign Vertical"]
                .dropna()
                .astype(str)
                .unique()
                .tolist()
            )

            vertical_options = ["All"] + sorted(
                vertical_options
            )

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

        # ==================================================
        # VERTICAL MAPPING
        # ==================================================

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

        # Apply vertical filter
        if selected_vertical != "All":

            display_df = display_df[
                display_df["Campaign Vertical"].apply(
                    lambda x: selected_vertical in str(x).split(", ")
                )
            ]

        # Apply search filter
        if search_campaign.strip():

            search_text = search_campaign.strip().lower()

            display_df = display_df[
                display_df["Campaign"].astype(str)
                .str.lower().str.contains(
                    search_text, na=False
                ) |
                display_df["Campaign ID"].astype(str)
                .str.contains(
                    search_text, na=False
                )
            ]

        # Apply click threshold
        display_df = display_df[
            display_df["Clicks"] > click_threshold
        ].copy()

        # Campaign status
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

        # ==================================================
        # TABS
        # ==================================================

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
                hide_index=True,
                column_config={
                    "CR (%)": st.column_config.NumberColumn(
                        "CR (%)",
                        format="%.2f%%"
                    )
                }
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
                f"Low CR campaigns: "
                f"**{len(filtered_low)}**"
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

        # ==================================================
        # EXCEL DOWNLOAD
        # ==================================================

        st.divider()
        st.subheader("📥 Download Excel Report")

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

    except Exception as e:

        st.error(f"Something went wrong: {e}")

else:

    st.info(
        "Please upload your campaign CSV or Excel file "
        "to start the analysis."
    )

    st.markdown("""
    ### Available Features

    - Automatic campaign-level CR calculation
    - Zero conversion campaign identification
    - Low CR campaign identification
    - Interactive charts
    - Campaign ID and Name search
    - Campaign Vertical filter
    - Adjustable click and CR thresholds
    - Three-sheet Excel download
    """)
