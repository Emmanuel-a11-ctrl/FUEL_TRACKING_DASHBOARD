import sys

"""
Fuel Usage Executive Dashboard
================================
Interactive dashboard for monitoring fleet fuel consumption, costs, and efficiency.
Built with Streamlit and Plotly.

Author: AI Assistant
Date: 2026-07-02
"""

import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import numpy as np
from datetime import datetime, date
import calendar
import io
import base64

# ============================================================================
# PAGE CONFIGURATION
# ============================================================================
st.set_page_config(
    page_title="Fuel Usage Dashboard",
    page_icon="⛽",
    layout="wide",
    initial_sidebar_state="expanded"
)

# ============================================================================
# CUSTOM CSS
# ============================================================================
st.markdown("""
<style>
    .metric-card {
        background: linear-gradient(135deg, #1e3a5f 0%, #2a5298 100%);
        padding: 1.2rem 1.5rem;
        border-radius: 12px;
        color: white;
        box-shadow: 0 4px 12px rgba(0,0,0,0.15);
        margin: 0.25rem 0;
    }
    .metric-card .label {
        font-size: 0.85rem;
        opacity: 0.85;
        font-weight: 400;
        letter-spacing: 0.5px;
    }
    .metric-card .value {
        font-size: 2rem;
        font-weight: 700;
        margin-top: 0.2rem;
    }
    .metric-card .sub {
        font-size: 0.8rem;
        opacity: 0.7;
        margin-top: 0.1rem;
    }
    .metric-card.green {
        background: linear-gradient(135deg, #0d7c3f 0%, #1a9e5a 100%);
    }
    .metric-card.orange {
        background: linear-gradient(135deg, #b85c00 0%, #e87a1a 100%);
    }
    .metric-card.purple {
        background: linear-gradient(135deg, #4a1a6b 0%, #7a3aaa 100%);
    }
    .metric-card.red {
        background: linear-gradient(135deg, #8b1a1a 0%, #c0392b 100%);
    }
    .metric-card.teal {
        background: linear-gradient(135deg, #0d6b6b 0%, #1a9e9e 100%);
    }
    .metric-card.gold {
        background: linear-gradient(135deg, #8a7a0a 0%, #c9b02a 100%);
    }
    .dashboard-title {
        font-size: 2.2rem;
        font-weight: 700;
        color: #1e3a5f;
        margin-bottom: 0.25rem;
    }
    .dashboard-subtitle {
        font-size: 0.95rem;
        color: #666;
        margin-bottom: 1.5rem;
    }
    .section-header {
        font-size: 1.3rem;
        font-weight: 600;
        color: #1e3a5f;
        border-bottom: 3px solid #2a5298;
        padding-bottom: 0.4rem;
        margin: 1.5rem 0 1rem 0;
    }
    .filter-label {
        font-weight: 600;
        color: #1e3a5f;
        font-size: 0.9rem;
    }
    .stDataFrame {
        border-radius: 8px;
        overflow: hidden;
    }
    .footer {
        text-align: center;
        color: #999;
        font-size: 0.8rem;
        margin-top: 2rem;
        padding-top: 1rem;
        border-top: 1px solid #eee;
    }
</style>
""", unsafe_allow_html=True)

# ============================================================================
# DATA LOADING & CACHING
# ============================================================================
@st.cache_data(ttl=3600)
def load_data(file_path):
    """
    Load and clean fuel usage data from the Excel file.
    """
    try:
        # Read the FUEL USAGE-MASTER-LOGBOOK sheet
        # Removed dtype specification for numeric columns to handle mixed types gracefully
        df = pd.read_excel(
            file_path,
            sheet_name="FUEL USAGE-MASTER-LOGBOOK",
            header=0,
            dtype={
                'Date': str,
                'Vehicle Model': str,
                'Plate Number': str,
                'Driver': str,
                'Month': str
            }
        )

        # Drop completely empty rows
        df = df.dropna(how='all')

        # Remove rows where Date is missing or invalid
        df = df[df['Date'].notna()]

        # Clean and parse dates
        def parse_date(date_val):
            if pd.isna(date_val):
                return pd.NaT
            date_str = str(date_val).strip()
            # Try different formats
            formats = [
                '%Y-%m-%d %H:%M:%S',
                '%Y-%m-%d',
                '%d/%m/%Y',
                '%m/%d/%Y',
                '%Y-%m-%d %H:%M:%S',
                '%d-%m-%Y',
                '%Y/%m/%d'
            ]
            for fmt in formats:
                try:
                    return pd.to_datetime(date_str, format=fmt)
                except:
                    continue
            # Try pandas auto-parse
            try:
                return pd.to_datetime(date_str)
            except:
                return pd.NaT

        df['Date'] = df['Date'].apply(parse_date)

        # Remove rows with invalid dates
        df = df[df['Date'].notna()]

        # Convert to datetime.date objects for consistent comparison with st.date_input
        df['Date'] = df['Date'].dt.date

        # Extract Year and Month from Date if missing
        df['Year'] = pd.to_datetime(df['Date']).dt.year
        df['Month'] = pd.to_datetime(df['Date']).dt.month
        df['Month_Name'] = pd.to_datetime(df['Date']).dt.strftime('%b')

        # Clean numeric columns - replace invalid values with NaN
        numeric_cols = [
            'Amount Loaded (RWF)', 'Equivalent petrol liters(L)',
            'Price per liter(RWF/l)', 'Opening Balance (RWF)',
            'Fuel Consumption (RWF)', 'Odometer Readings (Km)',
            'Fuel Usage (RWF/Km)', 'Closing Balance (RWF)'
        ]

        for col in numeric_cols:
            if col in df.columns:
                df[col] = pd.to_numeric(df[col], errors='coerce')

        # Remove rows where all key metrics are NaN
        key_cols = ['Fuel Consumption (RWF)', 'Odometer Readings (Km)',
                    'Amount Loaded (RWF)', 'Closing Balance (RWF)']
        df = df[df[key_cols].notna().any(axis=1)]

        # Drop rows with invalid vehicle model
        df = df[df['Vehicle Model'].notna()]

        # Fill missing drivers with 'Unknown'
        df['Driver'] = df['Driver'].fillna('Unknown')

        # Fill missing plate numbers with 'Unknown'
        df['Plate Number'] = df['Plate Number'].fillna('Unknown')

        # Sort by date
        df = df.sort_values('Date').reset_index(drop=True)

        # Calculate derived metrics
        # Fuel Usage (RWF/Km) - if missing, calculate from consumption and odometer
        mask = df['Fuel Usage (RWF/Km)'].isna() & df['Fuel Consumption (RWF)'].notna() & df['Odometer Readings (Km)'].notna()
        if mask.any():
            df.loc[mask, 'Fuel Usage (RWF/Km)'] = (
                df.loc[mask, 'Fuel Consumption (RWF)'] /
                df.loc[mask, 'Odometer Readings (Km)']
            )

        # Calculate Liters per 100km (if price per liter available)
        mask = df['Equivalent petrol liters(L)'].notna() & df['Odometer Readings (Km)'].notna()
        if mask.any():
            df.loc[mask, 'Liters per 100km'] = (
                df.loc[mask, 'Equivalent petrol liters(L)'] /
                df.loc[mask, 'Odometer Readings (Km)']
            ) * 100

        # Calculate Cost per Km
        mask = df['Fuel Consumption (RWF)'].notna() & df['Odometer Readings (Km)'].notna()
        if mask.any():
            df.loc[mask, 'Cost per Km (RWF)'] = (
                df.loc[mask, 'Fuel Consumption (RWF)'] /
                df.loc[mask, 'Odometer Readings (Km)']
            )

        return df

    except Exception as e:
        print(f"Error loading data: {str(e)}", file=sys.stderr)
        # Comment out or remove st.error if running outside Streamlit context
        # st.error(f"Error loading data: {str(e)}")
        return None


# ============================================================================
# HELPER FUNCTIONS
# ============================================================================
def format_currency(value):
    """Format a number as RWF currency."""
    if pd.isna(value) or value is None:
        return "0"
    return f"{value:,.0f}"

def format_number(value, decimals=0):
    """Format a number with commas."""
    if pd.isna(value) or value is None:
        return "0"
    return f"{value:,.{decimals}f}"

def calculate_metrics(df):
    """Calculate key performance metrics from the filtered dataframe."""
    metrics = {}

    # Total fuel consumption (RWF)
    metrics['total_consumption'] = df['Fuel Consumption (RWF)'].sum()
    metrics['total_consumption_formatted'] = format_currency(metrics['total_consumption'])

    # Total fuel loaded (RWF)
    metrics['total_loaded'] = df['Amount Loaded (RWF)'].sum()
    metrics['total_loaded_formatted'] = format_currency(metrics['total_loaded'])

    # Total liters
    metrics['total_liters'] = df['Equivalent petrol liters(L)'].sum()
    metrics['total_liters_formatted'] = format_number(metrics['total_liters'], 1)

    # Total distance
    metrics['total_distance'] = df['Odometer Readings (Km)'].sum()
    metrics['total_distance_formatted'] = format_number(metrics['total_distance'], 0)

    # Average fuel usage (RWF/Km)
    valid_usage = df[df['Fuel Usage (RWF/Km)'].notna() & (df['Fuel Usage (RWF/Km)'] > 0)]
    if not valid_usage.empty:
        metrics['avg_usage'] = valid_usage['Fuel Usage (RWF/Km)'].mean()
        metrics['avg_usage_formatted'] = format_number(metrics['avg_usage'], 2)
    else:
        metrics['avg_usage'] = 0
        metrics['avg_usage_formatted'] = "0.00"

    # Average liters per 100km
    valid_lpk = df[df['Liters per 100km'].notna() & (df['Liters per 100km'] > 0) & (df['Liters per 100km'] < 100)]
    if not valid_lpk.empty:
        metrics['avg_lpk'] = valid_lpk['Liters per 100km'].mean()
        metrics['avg_lpk_formatted'] = format_number(metrics['avg_lpk'], 1)
    else:
        metrics['avg_lpk'] = 0
        metrics['avg_lpk_formatted'] = "0.0"

    # Number of transactions
    metrics['transaction_count'] = len(df)
    metrics['transaction_count_formatted'] = format_number(metrics['transaction_count'], 0)

    # Number of vehicles
    metrics['vehicle_count'] = df['Plate Number'].nunique()
    metrics['vehicle_count_formatted'] = format_number(metrics['vehicle_count'], 0)

    # Number of drivers
    metrics['driver_count'] = df[df['Driver'] != 'Unknown']['Driver'].nunique()
    metrics['driver_count_formatted'] = format_number(metrics['driver_count'], 0)

    # Date range
    if not df.empty:
        metrics['start_date'] = df['Date'].min().strftime('%d %b %Y')
        metrics['end_date'] = df['Date'].max().strftime('%d %b %Y')
    else:
        metrics['start_date'] = 'N/A'
        metrics['end_date'] = 'N/A'

    # Average cost per km
    valid_cpk = df[df['Cost per Km (RWF)'].notna() & (df['Cost per Km (RWF)'] > 0)]
    if not valid_cpk.empty:
        metrics['avg_cost_per_km'] = valid_cpk['Cost per Km (RWF)'].mean()
        metrics['avg_cost_per_km_formatted'] = format_number(metrics['avg_cost_per_km'], 2)
    else:
        metrics['avg_cost_per_km'] = 0
        metrics['avg_cost_per_km_formatted'] = "0.00"

    # Fuel efficiency (km per liter)
    valid_kmpl = df[(df['Equivalent petrol liters(L)'].notna()) & (df['Equivalent petrol liters(L)'] > 0) &
                    (df['Odometer Readings (Km)'].notna()) & (df['Odometer Readings (Km)'] > 0)]
    if not valid_kmpl.empty:
        kmpl_values = valid_kmpl['Odometer Readings (Km)'] / valid_kmpl['Equivalent petrol liters(L)']
        metrics['avg_kmpl'] = kmpl_values.mean()
        metrics['avg_kmpl_formatted'] = format_number(metrics['avg_kmpl'], 1)
    else:
        metrics['avg_kmpl'] = 0
        metrics['avg_kmpl_formatted'] = "0.0"

    return metrics


def get_filtered_data(df, date_range, vehicles, drivers, months, years):
    """Apply filters to the dataframe."""
    filtered = df.copy()

    if filtered.empty:
        return filtered

    # Date range filter
    if date_range and len(date_range) == 2:
        start_date, end_date = date_range
        filtered = filtered[(filtered['Date'] >= start_date) & (filtered['Date'] <= end_date)]

    # Vehicle filter
    if vehicles and len(vehicles) > 0:
        filtered = filtered[filtered['Plate Number'].isin(vehicles)]

    # Driver filter
    if drivers and len(drivers) > 0:
        filtered = filtered[filtered['Driver'].isin(drivers)]

    # Month filter
    if months and len(months) > 0:
        filtered = filtered[filtered['Month_Name'].isin(months)]

    # Year filter
    if years and len(years) > 0:
        filtered = filtered[filtered['Year'].isin(years)]

    return filtered


# ============================================================================
# MAIN DASHBOARD
# ============================================================================
def main():
    # Title
    st.markdown("""
    <div class="dashboard-title">⛽ Fuel Usage Executive Dashboard</div>
    <div class="dashboard-subtitle">Real-time fleet fuel monitoring & performance analytics</div>
    """, unsafe_allow_html=True)

    # File upload or default path
    default_path = "Fuel usage Tracking and reporting system V2  23 June 2026.xlsx"

    col1, col2 = st.columns([3, 1])
    with col1:
        uploaded_file = st.file_uploader(
            "Upload Excel file (or use default)",
            type=['xlsx', 'xls'],
            label_visibility="collapsed"
        )

    file_path = uploaded_file if uploaded_file is not None else default_path

    # Load data
    with st.spinner("Loading fuel data..."):
        df = load_data(file_path)

    if df is None or df.empty:
        st.error("No data loaded. Please check the file path or upload a valid Excel file.")
        st.info("""
        **Expected file structure:**
        - Sheet name: `FUEL USAGE-MASTER-LOGBOOK`
        - Columns: Date, Vehicle Model, Plate Number, Driver, Amount Loaded (RWF),
          Equivalent petrol liters(L), Price per liter(RWF/l), Opening Balance (RWF),
          Fuel Consumption (RWF), Odometer Readings (Km), Fuel Usage (RWF/Km),
          Closing Balance (RWF), Month, Year
        """
        )
        return

    # Display data summary
    st.success(f"✅ Loaded {len(df):,} fuel transaction records from {df['Date'].min().strftime('%d %b %Y')} to {df['Date'].max().strftime('%d %b %Y')}")

    # =========================================================================
    # SIDEBAR FILTERS
    # =========================================================================
    with st.sidebar:
        st.markdown("## 🔍 Filters")

        # Date range
        min_date = df['Date'].min()
        max_date = df['Date'].max()

        date_range = st.date_input(
            "Date Range",
            value=(min_date, max_date),
            min_value=min_date,
            max_value=max_date,
            key="date_range"
        )

        # Vehicle filter
        vehicle_options = sorted(df['Plate Number'].unique())
        selected_vehicles = st.multiselect(
            "Vehicle (Plate Number)",
            options=vehicle_options,
            default=[],
            key="vehicle_filter",
            placeholder="All vehicles"
        )

        # Driver filter
        driver_options = sorted([d for d in df['Driver'].unique() if d != 'Unknown'])
        selected_drivers = st.multiselect(
            "Driver",
            options=driver_options,
            default=[],
            key="driver_filter",
            placeholder="All drivers"
        )

        # Month filter
        month_order = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun',
                       'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']
        month_options = sorted(df['Month_Name'].unique(), key=lambda x: month_order.index(x) if x in month_order else 99)
        selected_months = st.multiselect(
            "Month",
            options=month_options,
            default=[],
            key="month_filter",
            placeholder="All months"
        )

        # Year filter
        year_options = sorted(df['Year'].unique(), reverse=True)
        selected_years = st.multiselect(
            "Year",
            options=year_options,
            default=[],
            key="year_filter",
            placeholder="All years"
        )

        # Reset filters button
        if st.button("🔄 Reset Filters", use_container_width=True):
            st.session_state.date_range = (min_date, max_date)
            st.session_state.vehicle_filter = []
            st.session_state.driver_filter = []
            st.session_state.month_filter = []
            st.session_state.year_filter = []
            st.rerun()

        st.markdown("---")
        st.markdown("### 📊 Data Summary")
        st.markdown(f"**Records:** {len(df):,}")
        st.markdown(f"**Vehicles:** {df['Plate Number'].nunique()}")
        st.markdown(f"**Drivers:** {df[df['Driver'] != 'Unknown']['Driver'].nunique()}")
        st.markdown(f"**Date Range:** {min_date.strftime('%d %b %Y')} - {max_date.strftime('%d %b %Y')}")

    # =========================================================================
    # APPLY FILTERS
    # =========================================================================
    filtered_df = get_filtered_data(
        df,
        date_range,
        selected_vehicles,
        selected_drivers,
        selected_months,
        selected_years
    )

    if filtered_df.empty:
        st.warning("No data matches the selected filters. Please adjust your filters.")
        return

    # =========================================================================
    # KPI METRICS
    # =========================================================================
    metrics = calculate_metrics(filtered_df)

    st.markdown("### 📈 Key Performance Indicators")

    # Row 1: Top KPIs
    col1, col2, col3, col4 = st.columns(4)

    with col1:
        st.markdown(f"""
        <div class="metric-card">
            <div class="label">⛽ Total Fuel Consumed</div>
            <div class="value">{metrics['total_consumption_formatted']}</div>
            <div class="sub">RWF</div>
        </div>
        """, unsafe_allow_html=True)

    with col2:
        st.markdown(f"""
        <div class="metric-card green">
            <div class="label">📏 Total Distance</div>
            <div class="value">{metrics['total_distance_formatted']}</div>
            <div class="sub">Kilometers</div>
        </div>
        """, unsafe_allow_html=True)

    with col3:
        st.markdown(f"""
        <div class="metric-card orange">
            <div class="label">🛢️ Total Fuel (Liters)</div>
            <div class="value">{metrics['total_liters_formatted']}</div>
            <div class="sub">Petrol Liters</div>
        </div>
        """, unsafe_allow_html=True)

    with col4:
        st.markdown(f"""
        <div class="metric-card purple">
            <div class="label">📋 Transactions</div>
            <div class="value">{metrics['transaction_count_formatted']}</div>
            <div class="sub">{metrics['start_date']} — {metrics['end_date']}</div>
        </div>
        """, unsafe_allow_html=True)

    # Row 2: Efficiency KPIs
    col1, col2, col3, col4 = st.columns(4)

    with col1:
        st.markdown(f"""
        <div class="metric-card teal">
            <div class="label">📊 Avg Fuel Usage</div>
            <div class="value">{metrics['avg_usage_formatted']}</div>
            <div class="sub">RWF / Km</div>
        </div>
        """, unsafe_allow_html=True)

    with col2:
        st.markdown(f"""
        <div class="metric-card gold">
            <div class="label">⛽ Avg Fuel Efficiency</div>
            <div class="value">{metrics['avg_lpk_formatted']}</div>
            <div class="sub">Liters / 100km</div>
        </div>
        """, unsafe_allow_html=True)

    with col3:
        st.markdown(f"""
        <div class="metric-card">
            <div class="label">🏎️ Avg Km per Liter</div>
            <div class="value">{metrics['avg_kmpl_formatted']}</div>
            <div class="sub">Km / Liter</div>
        </div>
        """, unsafe_allow_html=True)

    with col4:
        st.markdown(f"""
        <div class="metric-card red">
            <div class="label">💰 Avg Cost per Km</div>
            <div class="value">{metrics['avg_cost_per_km_formatted']}</div>
            <div class="sub">RWF / Km</div>
        </div>
        """, unsafe_allow_html=True)

    # =========================================================================
    # CHARTS SECTION
    # =========================================================================
    st.markdown("---")
    st.markdown("### 📊 Analytics & Trends")

    # Row: Monthly trends
    col1, col2 = st.columns(2)

    with col1:
        # Monthly fuel consumption trend
        monthly_data = filtered_df.groupby(
            pd.to_datetime(filtered_df['Date']).dt.to_period('M')
        ).agg({
            'Fuel Consumption (RWF)': 'sum',
            'Odometer Readings (Km)': 'sum',
            'Equivalent petrol liters(L)': 'sum'
        }).reset_index()

        monthly_data['Period'] = monthly_data['Date'].astype(str)
        monthly_data['Month_Label'] = monthly_data['Date'].dt.strftime('%b %Y')

        if not monthly_data.empty:
            fig = px.bar(
                monthly_data,
                x='Month_Label',
                y='Fuel Consumption (RWF)',
                title='Monthly Fuel Consumption (RWF)',
                labels={'Fuel Consumption (RWF)': 'Fuel Cost (RWF)', 'Month_Label': 'Month'},
                color_discrete_sequence=['#2a5298'],
                text_auto='.0s'
            )
            fig.update_layout(
                height=380,
                xaxis_tickangle=-45,
                margin=dict(l=20, r=20, t=40, b=20),
                showlegend=False,
                plot_bgcolor='rgba(0,0,0,0)',
            )
            fig.update_traces(textposition='outside')
            st.plotly_chart(fig, use_container_width=True)
        else:
            st.info("No monthly data available")

    with col2:
        # Monthly fuel efficiency trend
        monthly_eff = filtered_df.groupby(
            pd.to_datetime(filtered_df['Date']).dt.to_period('M')
        ).agg({
            'Fuel Consumption (RWF)': 'sum',
            'Odometer Readings (Km)': 'sum',
            'Equivalent petrol liters(L)': 'sum'
        }).reset_index()

        if not monthly_eff.empty and monthly_eff['Odometer Readings (Km)'].sum() > 0:
            monthly_eff['Liters per 100km'] = (
                monthly_eff['Equivalent petrol liters(L)'] /
                monthly_eff['Odometer Readings (Km)']
            ) * 100

            monthly_eff['Month_Label'] = monthly_eff['Date'].dt.strftime('%b %Y')

            fig = px.line(
                monthly_eff,
                x='Month_Label',
                y='Liters per 100km',
                title='Monthly Fuel Efficiency (L/100km)',
                labels={'Liters per 100km': 'Liters / 100km', 'Month_Label': 'Month'},
                color_discrete_sequence=['#0d7c3f'],
                markers=True
            )
            fig.update_layout(
                height=380,
                xaxis_tickangle=-45,
                margin=dict(l=20, r=20, t=40, b=20),
                showlegend=False,
                plot_bgcolor='rgba(0,0,0,0)',
                yaxis=dict(gridcolor='rgba(200,200,200,0.2)')
            )
            fig.add_hline(
                y=monthly_eff['Liters per 100km'].mean(),
                line_dash="dash",
                line_color="red",
                annotation_text=f"Avg: {monthly_eff['Liters per 100km'].mean():.1f} L/100km"
            )
            st.plotly_chart(fig, use_container_width=True)
        else:
            st.info("No efficiency data available")

    # Row: Vehicle and Driver analysis
    col1, col2 = st.columns(2)

    with col1:
        # Vehicle fuel consumption
        vehicle_data = filtered_df.groupby('Plate Number').agg({
            'Fuel Consumption (RWF)': 'sum',
            'Odometer Readings (Km)': 'sum',
            'Equivalent petrol liters(L)': 'sum'
        }).reset_index()

        vehicle_data = vehicle_data.sort_values('Fuel Consumption (RWF)', ascending=False)

        if not vehicle_data.empty:
            # Limit to top 10 for readability
            if len(vehicle_data) > 10:
                top = vehicle_data.head(10)
                other_sum = vehicle_data.iloc[10:]['Fuel Consumption (RWF)'].sum()
                other_data = pd.DataFrame({
                    'Plate Number': ['Others'],
                    'Fuel Consumption (RWF)': [other_sum],
                    'Odometer Readings (Km)': [vehicle_data.iloc[10:]['Odometer Readings (Km)'].sum()],
                    'Equivalent petrol liters(L)': [vehicle_data.iloc[10:]['Equivalent petrol liters(L)'].sum()]
                })
                vehicle_data = pd.concat([top, other_data], ignore_index=True)

            fig = px.pie(
                vehicle_data,
                values='Fuel Consumption (RWF)',
                names='Plate Number',
                title='Fuel Consumption by Vehicle',
                color_discrete_sequence=px.colors.qualitative.Set2,
                hole=0.4
            )
            fig.update_layout(
                height=350,
                margin=dict(l=10, r=10, t=40, b=10),
                showlegend=True,
                legend=dict(orientation='v', yanchor='middle', x=1.05)
            )
            fig.update_traces(textposition='inside', textinfo='percent+label')
            st.plotly_chart(fig, use_container_width=True)
        else:
            st.info("No vehicle data available")

    with col2:
        # Driver fuel consumption
        driver_data = filtered_df[filtered_df['Driver'] != 'Unknown'].groupby('Driver').agg({
            'Fuel Consumption (RWF)': 'sum',
            'Odometer Readings (Km)': 'sum'
        }).reset_index()

        driver_data = driver_data.sort_values('Fuel Consumption (RWF)', ascending=False)

        if not driver_data.empty:
            # Limit to top 10
            if len(driver_data) > 10:
                driver_data = driver_data.head(10)

            fig = px.bar(
                driver_data,
                x='Driver',
                y='Fuel Consumption (RWF)',
                title='Fuel Consumption by Driver',
                labels={'Fuel Consumption (RWF)': 'Fuel Cost (RWF)', 'Driver': 'Driver'},
                color='Fuel Consumption (RWF)',
                color_continuous_scale='Blues',
                text_auto='.0s'
            )
            fig.update_layout(
                height=350,
                xaxis_tickangle=-30,
                margin=dict(l=20, r=20, t=40, b=20),
                showlegend=False,
                plot_bgcolor='rgba(0,0,0,0)',
                yaxis=dict(gridcolor='rgba(200,200,200,0.2)')
            )
            fig.update_traces(textposition='outside')
            st.plotly_chart(fig, use_container_width=True)
        else:
            st.info("No driver data available")

    # =========================================================================
    # ADDITIONAL CHARTS - Row 3
    # =========================================================================
    col1, col2 = st.columns(2)

    with col1:
        # Fuel consumption vs distance scatter
        scatter_data = filtered_df[
            (filtered_df['Fuel Consumption (RWF)'].notna()) &
            (filtered_df['Odometer Readings (Km)'].notna()) &
            (filtered_df['Odometer Readings (Km)'] > 0) &
            (filtered_df['Fuel Consumption (RWF)'] > 0)
        ]

        if not scatter_data.empty:
            fig = px.scatter(
                scatter_data,
                x='Odometer Readings (Km)',
                y='Fuel Consumption (RWF)',
                color='Plate Number',
                title='Fuel Consumption vs Distance',
                labels={'Odometer Readings (Km)': 'Distance (Km)', 'Fuel Consumption (RWF)': 'Fuel Cost (RWF)'},
                hover_data=['Date', 'Driver'],
                trendline='ols',
                trendline_color_override='red',
                opacity=0.7
            )
            fig.update_layout(
                height=350,
                margin=dict(l=20, r=20, t=40, b=20),
                plot_bgcolor='rgba(0,0,0,0)',
                yaxis=dict(gridcolor='rgba(200,200,200,0.2)'),
                xaxis=dict(gridcolor='rgba(200,200,200,0.2)')
            )
            st.plotly_chart(fig, use_container_width=True)
        else:
            st.info("No data for scatter plot")

    with col2:
        # Fuel efficiency by vehicle (L/100km)
        vehicle_eff = filtered_df.groupby('Plate Number').agg({
            'Equivalent petrol liters(L)': 'sum',
            'Odometer Readings (Km)': 'sum'
        }).reset_index()

        vehicle_eff = vehicle_eff[
            (vehicle_eff['Odometer Readings (Km)'] > 0) &
            (vehicle_eff['Equivalent petrol liters(L)'] > 0)
        ]

        if not vehicle_eff.empty:
            vehicle_eff['Liters per 100km'] = (
                vehicle_eff['Equivalent petrol liters(L)'] /
                vehicle_eff['Odometer Readings (Km)']
            ) * 100

            vehicle_eff = vehicle_eff.sort_values('Liters per 100km')

            fig = px.bar(
                vehicle_eff,
                x='Plate Number',
                y='Liters per 100km',
                title='Fuel Efficiency by Vehicle (L/100km)',
                labels={'Liters per 100km': 'Liters / 100km', 'Plate Number': 'Vehicle'},
                color='Liters per 100km',
                color_continuous_scale='RdYlGn_r',
                text_auto='.1f'
            )
            fig.update_layout(
                height=350,
                xaxis_tickangle=-30,
                margin=dict(l=20, r=20, t=40, b=20),
                showlegend=False,
                plot_bgcolor='rgba(0,0,0,0)',
                yaxis=dict(gridcolor='rgba(200,200,200,0.2)')
            )
            fig.update_traces(textposition='outside')
            st.plotly_chart(fig, use_container_width=True)
        else:
            st.info("No efficiency data available")

    # =========================================================================
    # VEHICLE COMPARISON FEATURE
    # =========================================================================
    st.markdown("---")
    st.markdown("### 🆚 Vehicle Comparison")

    vehicle_options_for_comparison = sorted(filtered_df['Plate Number'].unique())

    col_comp1, col_comp2 = st.columns(2)
    with col_comp1:
        selected_vehicle1 = st.selectbox(
            "Select Vehicle 1",
            options=vehicle_options_for_comparison,
            key="vehicle_comparison1"
        )
    with col_comp2:
        selected_vehicle2 = st.selectbox(
            "Select Vehicle 2",
            options=vehicle_options_for_comparison,
            key="vehicle_comparison2"
        )

    if selected_vehicle1 and selected_vehicle2 and selected_vehicle1 != selected_vehicle2:
        # Filter data for selected vehicles
        df_v1 = filtered_df[filtered_df['Plate Number'] == selected_vehicle1]
        df_v2 = filtered_df[filtered_df['Plate Number'] == selected_vehicle2]

        # Calculate metrics for each vehicle
        metrics_v1 = calculate_metrics(df_v1)
        metrics_v2 = calculate_metrics(df_v2)

        comparison_data = pd.DataFrame({
            'Metric': [
                'Total Fuel Consumed (RWF)',
                'Total Distance (Km)',
                'Avg Fuel Usage (RWF/Km)',
                'Avg Fuel Efficiency (L/100km)',
                'Avg Km per Liter',
                'Avg Cost per Km (RWF)'
            ],
            selected_vehicle1: [
                metrics_v1['total_consumption'],
                metrics_v1['total_distance'],
                metrics_v1['avg_usage'],
                metrics_v1['avg_lpk'],
                metrics_v1['avg_kmpl'],
                metrics_v1['avg_cost_per_km']
            ],
            selected_vehicle2: [
                metrics_v2['total_consumption'],
                metrics_v2['total_distance'],
                metrics_v2['avg_usage'],
                metrics_v2['avg_lpk'],
                metrics_v2['avg_kmpl'],
                metrics_v2['avg_cost_per_km']
            ]
        })

        # Create a bar chart for comparison
        fig_comp = go.Figure(
            data=[
                go.Bar(name=selected_vehicle1, x=comparison_data['Metric'], y=comparison_data[selected_vehicle1], marker_color='#2a5298'),
                go.Bar(name=selected_vehicle2, x=comparison_data['Metric'], y=comparison_data[selected_vehicle2], marker_color='#0d7c3f')
            ]
        )
        fig_comp.update_layout(
            barmode='group',
            title='Comparison of Key Fuel Metrics Between Vehicles',
            yaxis_title='Value',
            height=500,
            margin=dict(l=20, r=20, t=50, b=20),
            plot_bgcolor='rgba(0,0,0,0)',
            yaxis=dict(gridcolor='rgba(200,200,200,0.2)')
        )
        st.plotly_chart(fig_comp, use_container_width=True)

    elif selected_vehicle1 == selected_vehicle2:
        st.info("Please select two different vehicles for comparison.")
    else:
        st.info("Select two vehicles from the dropdowns above to compare their fuel consumption.")

    # =========================================================================
    # DATA TABLE
    # =========================================================================
    st.markdown("---")
    st.markdown("### 📋 Detailed Transaction Data")

    # Show data table with scroll
    display_cols = ['Date', 'Vehicle Model', 'Plate Number', 'Driver',
                    'Fuel Consumption (RWF)', 'Odometer Readings (Km)',
                    'Equivalent petrol liters(L)', 'Fuel Usage (RWF/Km)',
                    'Amount Loaded (RWF)', 'Closing Balance (RWF)']

    # Only show columns that exist
    display_cols = [c for c in display_cols if c in filtered_df.columns]

    table_data = filtered_df[display_cols].copy()

    # Format dates
    table_data['Date'] = table_data['Date'].apply(lambda x: x.strftime('%d %b %Y') if pd.notna(x) else '')

    # Format numeric columns
    for col in ['Fuel Consumption (RWF)', 'Odometer Readings (Km)',
                'Equivalent petrol liters(L)', 'Fuel Usage (RWF/Km)',
                'Amount Loaded (RWF)', 'Closing Balance (RWF)']:
        if col in table_data.columns:
            table_data[col] = table_data[col].apply(
                lambda x: f"{x:,.2f}" if pd.notna(x) else ''
            )

    # Display table with pagination
    st.dataframe(
        table_data,
        use_container_width=True,
        height=400,
        column_config={
            "Date": st.column_config.TextColumn("Date"),
            "Vehicle Model": st.column_config.TextColumn("Vehicle Model"),
            "Plate Number": st.column_config.TextColumn("Plate Number"),
            "Driver": st.column_config.TextColumn("Driver"),
        }
    )

    # Download button
    csv = table_data.to_csv(index=False).encode('utf-8')
    b64 = base64.b64encode(csv).decode()
    href = f'<a href="data:file/csv;base64,{b64}" download="fuel_usage_data.csv" style="text-decoration:none;">📥 Download CSV</a>'
    st.markdown(href, unsafe_allow_html=True)

    # =========================================================================
    # FOOTER
    # =========================================================================
    st.markdown("""
    <div class="footer">
        Fuel Usage Executive Dashboard v2.0 | Data from FUEL USAGE-MASTER-LOGBOOK
        <br>Last updated: {now} | All values in RWF (Rwandan Franc)
    </div>
    """.format(now=datetime.now().strftime('%d %b %Y %H:%M')), unsafe_allow_html=True)


# ============================================================================
# ENTRY POINT
# ============================================================================
if __name__ == "__main__":
    main()
