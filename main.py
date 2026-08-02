import os
from datetime import datetime, timedelta
from io import BytesIO
import re
import warnings

# Keep Matplotlib cache in a writable app-local folder for cloud and sandbox compatibility.
os.environ.setdefault("MPLCONFIGDIR", os.path.join(os.getcwd(), ".matplotlib"))

import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import seaborn as sns
import streamlit as st
from plotly.subplots import make_subplots

warnings.filterwarnings('ignore')

WIDTH_STRETCH = "stretch"
WIDTH_CONTENT = "content"
PLOTLY_CHART_CONFIG = {}
DIRECT_DOWNLOAD_FALLBACK_MAX_BYTES = 2 * 1024 * 1024

# Page configuration with enhanced settings
st.set_page_config(
    page_title="Professional Excel Analysis Tool",
    page_icon=":bar_chart:",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Custom CSS for themes and styling with scrollbar
def load_css(theme='light'):
    if theme == 'dark':
        custom_css = """
        <style>
        /* Main container styling */
        .main { 
            background-color: #0E1117; 
            color: white; 
        }
        
        /* Scrollbar styling */
        .main .block-container {
            max-height: 100vh;
            overflow-y: auto;
            padding-bottom: 2rem;
        }
        
        /* Custom scrollbar for webkit browsers */
        .main ::-webkit-scrollbar {
            width: 8px;
        }
        
        .main ::-webkit-scrollbar-track {
            background: #2d2d2d;
            border-radius: 10px;
        }
        
        .main ::-webkit-scrollbar-thumb {
            background: #555;
            border-radius: 10px;
        }
        
        .main ::-webkit-scrollbar-thumb:hover {
            background: #777;
        }
        
        .stButton>button { 
            background-color: #4CAF50; 
            color: white; 
            border-radius: 5px;
        }
        
        .stSelectbox>div>div>select { 
            background-color: #262730; 
            color: white; 
        }
        
        /* Settings panel styling */
        .settings-panel {
            background-color: #262730;
            padding: 1.5rem;
            border-radius: 10px;
            border: 1px solid #444;
            margin-bottom: 1rem;
        }
        
        /* Metric cards */
        .metric-card {
            background-color: #2d2d2d;
            padding: 1rem;
            border-radius: 8px;
            border-left: 4px solid #4CAF50;
            margin: 0.5rem 0;
        }
        </style>
        """
    else:
        custom_css = """
        <style>
        /* Main container styling */
        .main { 
            background-color: #ffffff; 
            color: black; 
        }
        
        /* Scrollbar styling */
        .main .block-container {
            max-height: 100vh;
            overflow-y: auto;
            padding-bottom: 2rem;
        }
        
        /* Custom scrollbar for webkit browsers */
        .main ::-webkit-scrollbar {
            width: 8px;
        }
        
        .main ::-webkit-scrollbar-track {
            background: #f1f1f1;
            border-radius: 10px;
        }
        
        .main ::-webkit-scrollbar-thumb {
            background: #888;
            border-radius: 10px;
        }
        
        .main ::-webkit-scrollbar-thumb:hover {
            background: #555;
        }
        
        .stButton>button { 
            background-color: #008CBA; 
            color: white; 
            border-radius: 5px;
        }
        
        .stSelectbox>div>div>select { 
            background-color: #ffffff; 
            color: black; 
        }
        
        /* Settings panel styling */
        .settings-panel {
            background-color: #f0f2f6;
            padding: 1.5rem;
            border-radius: 10px;
            border: 1px solid #ddd;
            margin-bottom: 1rem;
        }
        
        /* Metric cards */
        .metric-card {
            background-color: #ffffff;
            padding: 1rem;
            border-radius: 8px;
            border-left: 4px solid #008CBA;
            margin: 0.5rem 0;
        }
        </style>
        """
    st.markdown(custom_css, unsafe_allow_html=True)

# Initialize session state for all settings
SESSION_STATE_DEFAULTS = {
    'df_list': [],
    'current_df': None,
    'full_current_df': None,
    'selected_workspace_cols': [],
    'reset_workspace_cols': False,
    'theme': 'light',
    'active_filters': [],
    'time_format': '12-hour',
    'date_format': 'DD/MM/YYYY',
    'group_filter_results': None,
    'show_currency_symbol': False,
    'currency_format': 'auto',
    'decimal_digits': 2,
    'digit_grouping': True,
    'output_folder': os.getcwd(),
    'page_size': 25,
    'currency_display_mode': 'header',
    'export_data_group_analysis': None,
    'export_filename_group_analysis': None,
    'export_data_group_filter': None,
    'export_filename_group_filter': None,
    'multi_common_rows_result': None,
    'multi_common_rows_message': None,
    'compare_result_df': None,
    'compare_result_message': None,
    'merge_result_df': None,
    'lookup_result_df': None,
    'lookup_result_message': None,
    'lookup_result_matched_count': 0,
    'lookup_result_unmatched_count': 0,
    'combine_result_df': None,
    'combine_export_data': None,
    'combine_export_filename': None,
    'string_agg_results': None,
    'export_data_string_agg': None,
    'export_filename_string_agg': None,
}

for state_key, default_value in SESSION_STATE_DEFAULTS.items():
    if state_key not in st.session_state:
        st.session_state[state_key] = default_value

def set_current_df(df):
    st.session_state.full_current_df = df
    st.session_state.current_df = df
    st.session_state.reset_workspace_cols = True

# Developer Information
DEVELOPER_INFO = {
    "name": "Excel Analysis Pro",
    "version": "2.6.0",
    "developer": "Md. Yusuf Ali",
    "contact": "mdyusufcbc@gmail.com | +8801933814200",
    "website": "https://facebook.com/bdyusuf2016",
    "release_date": "2025"
}

def format_dataframe_with_currency(
    df,
    currency_columns=None,
    show_symbol=None,
    format_type=None,
    decimal_digits=None,
    digit_grouping=None,
    display_mode=None
):
    """Format entire dataframe with currency formatting based on user settings"""
    if currency_columns is None:
        currency_columns = []

    if show_symbol is None:
        show_symbol = st.session_state.show_currency_symbol
    if format_type is None:
        format_type = st.session_state.currency_format
    if decimal_digits is None:
        decimal_digits = st.session_state.decimal_digits
    if digit_grouping is None:
        digit_grouping = st.session_state.digit_grouping
    if display_mode is None:
        display_mode = st.session_state.currency_display_mode
    
    display_df = df.copy()
    
    # Identify numeric columns that should be formatted as currency
    numeric_cols = [col for col in display_df.columns if pd.api.types.is_numeric_dtype(display_df[col])]
    cols_to_format = []
    for col in numeric_cols:
        if any(currency_term in col.lower() for currency_term in 
               ['sum', 'total', 'amount', 'balance', 'price', 'cost', 'revenue', 'sales']):
            cols_to_format.append(col)
        elif col in currency_columns:
            cols_to_format.append(col)
    
    if display_mode == 'header':
        # Format with units in headers
        formatted_columns = {}
        for col in cols_to_format:
            # Apply formatting without units in cells
            display_df[col] = display_df[col].apply(
                lambda x: format_bdt_currency(
                    x, 
                    show_symbol,
                    format_type,
                    decimal_digits,
                    digit_grouping,
                    display_mode='header'
                ) if pd.notna(x) else x
            )
            
            # Get max value for determining unit
            max_val = df[col].max() if len(df[col]) > 0 else 0
            
            # Add unit to column header
            suffix = get_currency_header_suffix(format_type, max_val)
            new_col_name = f"{col}{suffix}"
            formatted_columns[col] = new_col_name
        
        # Rename columns with units in headers
        if formatted_columns:
            display_df = display_df.rename(columns=formatted_columns)
    else:
        # Format with units in cells
        for col in cols_to_format:
            display_df[col] = display_df[col].apply(
                lambda x: format_bdt_currency(
                    x, 
                    show_symbol,
                    format_type,
                    decimal_digits,
                    digit_grouping,
                    display_mode='cell'
                )
            )
    
    return display_df

# Enhanced BDT Currency Formatter with header mode support
def format_bdt_currency(value, show_symbol=None, format_type=None, decimal_digits=None, digit_grouping=None, display_mode='cell'):
    """Format numbers as BDT currency with header mode support"""
    try:
        value = float(value)
        
        # Use session state values if not provided
        if show_symbol is None:
            show_symbol = st.session_state.show_currency_symbol
        if format_type is None:
            format_type = st.session_state.currency_format
        if decimal_digits is None:
            decimal_digits = st.session_state.decimal_digits
        if digit_grouping is None:
            digit_grouping = st.session_state.digit_grouping
        
        symbol = "৳ " if show_symbol else ""
        format_str = f".{decimal_digits}f"
        
        if digit_grouping:
            format_spec = f",{format_str}"
        else:
            format_spec = format_str
        
        # Handle different currency formats
        if format_type == 'auto':
            # Auto format (Taka/Lakh/Crore) - Smart conversion
            if value >= 10000000:  # 1 Crore = 10,000,000
                if display_mode == 'header':
                    return f"{value/10000000:{format_spec}}"
                else:
                    return f"{symbol}{value/10000000:{format_spec}} Crore"
            elif value >= 100000:  # 1 Lakh = 100,000
                if display_mode == 'header':
                    return f"{value/100000:{format_spec}}"
                else:
                    return f"{symbol}{value/100000:{format_spec}} Lakh"
            else:  # Taka
                return f"{symbol}{value:{format_spec}}"
        
        elif format_type == 'taka_only':
            # Taka only format - No conversion
            return f"{symbol}{value:{format_spec}}"
        
        elif format_type == 'lakh':
            # Always convert to Lakh
            if display_mode == 'header':
                return f"{value/100000:{format_spec}}"
            else:
                return f"{symbol}{value/100000:{format_spec}} Lakh"
        
        elif format_type == 'crore':
            # Always convert to Crore
            if display_mode == 'header':
                return f"{value/10000000:{format_spec}}"
            else:
                return f"{symbol}{value/10000000:{format_spec}} Crore"
        
        elif format_type == 'international':
            # International format (B for Billion, M for Million)
            if value >= 1000000000:  # 1 Billion
                if display_mode == 'header':
                    return f"{value/1000000000:{format_spec}}"
                else:
                    return f"{symbol}{value/1000000000:{format_spec}} B"
            elif value >= 1000000:  # 1 Million
                if display_mode == 'header':
                    return f"{value/1000000:{format_spec}}"
                else:
                    return f"{symbol}{value/1000000:{format_spec}} M"
            else:
                return f"{symbol}{value:{format_spec}}"
            
    except (ValueError, TypeError):
        return value

# Function to get column header suffix based on currency format
def get_currency_header_suffix(format_type, column_max_value=None):
    """Get the appropriate suffix for column headers based on currency format"""
    if format_type == 'auto':
        if column_max_value and column_max_value >= 10000000:
            return " (Crore)"
        elif column_max_value and column_max_value >= 100000:
            return " (Lakh)"
        else:
            return " (Taka)"
    elif format_type == 'taka_only':
        return " (Taka)"
    elif format_type == 'lakh':
        return " (Lakh)"
    elif format_type == 'crore':
        return " (Crore)"
    elif format_type == 'international':
        if column_max_value and column_max_value >= 1000000000:
            return " (Billion)"
        elif column_max_value and column_max_value >= 1000000:
            return " (Million)"
        else:
            return ""
    return ""

# Enhanced concatenation function
def enhanced_concatenate(df1, df2):
    """Enhanced concatenation with better column handling"""
    try:
        # Find all unique columns
        all_columns = list(set(df1.columns) | set(df2.columns))
        
        # Reindex both dataframes to have all columns
        df1_reindexed = df1.reindex(columns=all_columns)
        df2_reindexed = df2.reindex(columns=all_columns)
        
        # Concatenate
        result = pd.concat([df1_reindexed, df2_reindexed], ignore_index=True, sort=False)
        return result
    except Exception as e:
        st.error(f"Concatenation error: {str(e)}")
        return pd.concat([df1, df2], ignore_index=True, sort=False)

# Enhanced visualization with currency formatting
def create_currency_chart(df, x_col, y_col, chart_type, title=None):
    """Create charts with proper currency formatting"""
    try:
        if chart_type == "Bar Chart":
            fig = px.bar(df, x=x_col, y=y_col, title=title or f"{y_col} by {x_col}")
        elif chart_type == "Line Chart":
            fig = px.line(df, x=x_col, y=y_col, title=title or f"{y_col} by {x_col}")
        elif chart_type == "Scatter Plot":
            fig = px.scatter(df, x=x_col, y=y_col, title=title or f"{y_col} vs {x_col}")
        elif chart_type == "Box Plot":
            fig = px.box(df, x=x_col, y=y_col, title=title or f"Box Plot of {y_col} by {x_col}")
        elif chart_type == "Pie Chart":
            fig = px.pie(df, names=x_col, values=y_col, title=title or f"Distribution of {y_col}")
        
        # Apply enhanced currency formatting to y-axis if it's a numeric column
        if pd.api.types.is_numeric_dtype(df[y_col]):
            # Get current formatting settings
            show_symbol = st.session_state.show_currency_symbol
            format_type = st.session_state.currency_format
            decimal_digits = st.session_state.decimal_digits
            
            # Create custom tick formatting based on currency settings
            if format_type == 'auto':
                # For auto format, we need to determine the scale based on data range
                max_val = df[y_col].max()
                if max_val >= 10000000:  # Crore scale
                    fig.update_layout(
                        yaxis=dict(
                            tickformat=f',.{decimal_digits}f',
                            tickprefix='৳ ' if show_symbol else '',
                            title=f"{y_col} (Crore)"
                        )
                    )
                    # Scale the data for display
                    fig.update_traces(y=[val/10000000 for val in df[y_col]])
                elif max_val >= 100000:  # Lakh scale
                    fig.update_layout(
                        yaxis=dict(
                            tickformat=f',.{decimal_digits}f',
                            tickprefix='৳ ' if show_symbol else '',
                            title=f"{y_col} (Lakh)"
                        )
                    )
                    # Scale the data for display
                    fig.update_traces(y=[val/100000 for val in df[y_col]])
                else:  # Taka scale
                    fig.update_layout(
                        yaxis=dict(
                            tickformat=',' if st.session_state.digit_grouping else '',
                            tickprefix='৳ ' if show_symbol else '',
                            title=f"{y_col} (Taka)"
                        )
                    )
            
            elif format_type == 'taka_only':
                fig.update_layout(
                    yaxis=dict(
                        tickformat=',' if st.session_state.digit_grouping else '',
                        tickprefix='৳ ' if show_symbol else '',
                        title=f"{y_col} (Taka)"
                    )
                )
            
            elif format_type == 'lakh':
                fig.update_layout(
                    yaxis=dict(
                        tickformat=f',.{decimal_digits}f',
                        tickprefix='৳ ' if show_symbol else '',
                        title=f"{y_col} (Lakh)"
                    )
                )
                # Scale the data for lakh
                fig.update_traces(y=[val/100000 for val in df[y_col]])
            
            elif format_type == 'crore':
                fig.update_layout(
                    yaxis=dict(
                        tickformat=f',.{decimal_digits}f',
                        tickprefix='৳ ' if show_symbol else '',
                        title=f"{y_col} (Crore)"
                    )
                )
                # Scale the data for crore
                fig.update_traces(y=[val/10000000 for val in df[y_col]])
            
            elif format_type == 'international':
                max_val = df[y_col].max()
                if max_val >= 1000000000:  # Billion scale
                    fig.update_layout(
                        yaxis=dict(
                            tickformat=f',.{decimal_digits}f',
                            tickprefix='৳ ' if show_symbol else '',
                            title=f"{y_col} (Billion)"
                        )
                    )
                    fig.update_traces(y=[val/1000000000 for val in df[y_col]])
                elif max_val >= 1000000:  # Million scale
                    fig.update_layout(
                        yaxis=dict(
                            tickformat=f',.{decimal_digits}f',
                            tickprefix='৳ ' if show_symbol else '',
                            title=f"{y_col} (Million)"
                        )
                    )
                    fig.update_traces(y=[val/1000000 for val in df[y_col]])
                else:  # Regular scale
                    fig.update_layout(
                        yaxis=dict(
                            tickformat=',' if st.session_state.digit_grouping else '',
                            tickprefix='৳ ' if show_symbol else '',
                            title=f"{y_col}"
                        )
                    )
        
        return fig
    except Exception as e:
        st.error(f"Chart creation error: {str(e)}")
        return None

# Enhanced File Comparison Functions
def enhanced_compare_dataframes(df1, df2, compare_type, compare_columns=None):
    """Enhanced comparison with column-based matching"""
    try:
        if compare_columns is None:
            compare_columns = list(set(df1.columns) & set(df2.columns))
        
        if not compare_columns:
            return pd.DataFrame(), "No common columns found"
        
        # Merge dataframes with indicator
        merged = pd.merge(df1, df2, on=compare_columns, how='outer', indicator=True, suffixes=('_file1', '_file2'))
        
        if compare_type == "matching_rows":
            result = merged[merged['_merge'] == 'both']
            message = f"Found {len(result)} matching rows"
        
        elif compare_type == "not_matching_rows":
            result = merged[merged['_merge'] != 'both']
            message = f"Found {len(result)} non-matching rows"
        
        elif compare_type == "both_rows":
            result = merged
            message = f"Showing all {len(result)} rows from both files"
        
        elif compare_type == "in_file1_only":
            result = merged[merged['_merge'] == 'left_only']
            message = f"Found {len(result)} rows only in first file"
        
        elif compare_type == "in_file2_only":
            result = merged[merged['_merge'] == 'right_only']
            message = f"Found {len(result)} rows only in second file"
        
        elif compare_type == "column_differences":
            # Compare values in common columns
            common_cols = [col for col in compare_columns if col in df1.columns and col in df2.columns]
            differences = []
            
            for col in common_cols:
                if pd.api.types.is_numeric_dtype(df1[col]) and pd.api.types.is_numeric_dtype(df2[col]):
                    diff_mask = df1[col] != df2[col]
                    if diff_mask.any():
                        differences.append(f"{col}: {diff_mask.sum()} differences")
                else:
                    diff_mask = df1[col].astype(str) != df2[col].astype(str)
                    if diff_mask.any():
                        differences.append(f"{col}: {diff_mask.sum()} differences")
            
            result = pd.DataFrame({'Difference_Details': differences})
            message = f"Found differences in {len(differences)} columns"
        
        # Remove the indicator column if it exists
        if '_merge' in result.columns:
            result = result.drop('_merge', axis=1)
        
        return result, message
        
    except Exception as e:
        return pd.DataFrame(), f"Comparison error: {str(e)}"

def normalize_comparison_value(value):
    """Normalize values so matching works better across files with minor type differences."""
    if pd.isna(value):
        return "__MISSING__"

    if isinstance(value, np.generic):
        value = value.item()

    if isinstance(value, (pd.Timestamp, datetime)):
        return value.isoformat()

    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return float(value)

    if isinstance(value, str):
        return value.strip()

    return str(value).strip()

def find_common_rows_across_files(file_list, compare_columns):
    """Find rows that are common across all selected files based on the chosen columns."""
    try:
        if len(file_list) < 2:
            return pd.DataFrame(), "Select at least 2 files"

        if not compare_columns:
            return pd.DataFrame(), "Select at least one common column"

        common_columns = set(compare_columns)
        for file_info in file_list:
            common_columns &= set(file_info['dataframe'].columns)

        missing_columns = [col for col in compare_columns if col not in common_columns]
        if missing_columns:
            return pd.DataFrame(), f"These columns are not available in all selected files: {missing_columns}"

        prepared_frames = []
        for file_info in file_list:
            subset = file_info['dataframe'][compare_columns].copy().drop_duplicates().reset_index(drop=True)
            subset['source_file'] = file_info['name']
            subset['__match_key'] = subset.apply(
                lambda row: tuple(normalize_comparison_value(row[col]) for col in compare_columns),
                axis=1
            )
            prepared_frames.append(subset)

        if not prepared_frames:
            return pd.DataFrame(), "No data found in the selected files"

        combined = pd.concat(prepared_frames, ignore_index=True)
        grouped = combined.groupby('__match_key', sort=False)

        common_rows = grouped[compare_columns].first().reset_index()
        common_rows['source_file_count'] = grouped['source_file'].nunique().values
        common_rows['source_files'] = grouped['source_file'].apply(
            lambda s: ", ".join(sorted(set(s)))
        ).values

        common_rows = common_rows[
            common_rows['source_file_count'] == len(file_list)
        ].drop(columns='__match_key').reset_index(drop=True)

        message = f"Found {len(common_rows)} common rows across {len(file_list)} files"
        return common_rows, message

    except Exception as e:
        return pd.DataFrame(), f"Common row extraction error: {str(e)}"

def enrich_child_with_master_columns(master_df, child_df, master_key, child_key, columns_to_add):
    """Bring selected columns from master into child based on key columns."""
    try:
        if not master_key or not child_key:
            return pd.DataFrame(), "Select both master and child key columns", 0, 0

        if not columns_to_add:
            return pd.DataFrame(), "Select at least one master column to add", 0, 0

        missing_master = [col for col in [master_key] + columns_to_add if col not in master_df.columns]
        missing_child = [col for col in [child_key] if col not in child_df.columns]

        if missing_master:
            return pd.DataFrame(), f"Missing master columns: {missing_master}", 0, 0
        if missing_child:
            return pd.DataFrame(), f"Missing child columns: {missing_child}", 0, 0

        master_lookup = master_df[[master_key] + columns_to_add].copy()
        master_lookup["__lookup_key"] = master_lookup[master_key].apply(normalize_comparison_value)
        master_lookup = master_lookup.drop_duplicates(subset="__lookup_key", keep="first")

        rename_map = {}
        for col in columns_to_add:
            target_name = col if col not in child_df.columns else f"{col}_from_master"
            rename_map[col] = target_name
        master_lookup = master_lookup.rename(columns=rename_map)

        child_result = child_df.copy()
        child_result["__lookup_key"] = child_result[child_key].apply(normalize_comparison_value)

        lookup_columns = ["__lookup_key"] + [rename_map[col] for col in columns_to_add]
        enriched_df = child_result.merge(master_lookup[lookup_columns], on="__lookup_key", how="left")

        matched_mask = enriched_df[[rename_map[col] for col in columns_to_add]].notna().any(axis=1)
        matched_count = int(matched_mask.sum())
        unmatched_count = int((~matched_mask).sum())

        enriched_df = enriched_df.drop(columns="__lookup_key")

        message = f"Added {len(columns_to_add)} column(s) from master to child. Matched {matched_count} row(s), unmatched {unmatched_count} row(s)."
        return enriched_df, message, matched_count, unmatched_count

    except Exception as e:
        return pd.DataFrame(), f"Master-child lookup error: {str(e)}", 0, 0

def render_output_column_selector(df, editor_key):
    """Let users choose output columns and order for preview/export."""
    st.subheader("Output Columns")
    st.caption("Select which columns to keep and set their order for preview and export.")

    output_config_df = pd.DataFrame({
        "column": list(df.columns),
        "include": [True] * len(df.columns),
        "order": list(range(1, len(df.columns) + 1))
    })

    edited_output_config = st.data_editor(
        output_config_df,
        width=WIDTH_STRETCH,
        hide_index=True,
        disabled=["column"],
        column_config={
            "column": st.column_config.TextColumn("Column"),
            "include": st.column_config.CheckboxColumn("Keep"),
            "order": st.column_config.NumberColumn("Order", min_value=1, step=1)
        },
        key=editor_key
    )

    selected_output_columns = edited_output_config[
        edited_output_config["include"]
    ].sort_values(["order", "column"])["column"].tolist()

    if not selected_output_columns:
        return pd.DataFrame(), selected_output_columns

    return df[selected_output_columns].copy(), selected_output_columns

def update_session_state_values(**kwargs):
    """Update one or more session state values together."""
    for key, value in kwargs.items():
        st.session_state[key] = value

def prepare_dataframe_for_streamlit_display(df):
    """Make a safe preview copy for Streamlit when object columns contain mixed Python types."""
    display_df = df.copy()

    for col in display_df.columns:
        series = display_df[col]

        if not pd.api.types.is_object_dtype(series):
            continue

        non_null_values = [value for value in series.dropna().head(100).tolist()]
        value_types = {type(value) for value in non_null_values}

        has_mixed_types = len(value_types) > 1
        has_datetime_objects = any(isinstance(value, (datetime, pd.Timestamp)) for value in non_null_values)

        if has_mixed_types or has_datetime_objects:
            display_df[col] = series.apply(lambda value: "" if pd.isna(value) else str(value))

    return display_df

@st.cache_data(show_spinner=False)
def _build_excel_bytes(df, sheet_name):
    """Build Excel bytes once per unique dataframe/sheet combination."""
    output = BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, sheet_name=sheet_name, index=False)

    output.seek(0)
    return output.getvalue()

@st.cache_data(show_spinner=False)
def _build_group_analysis_excel_bytes(
    results_df,
    group_column_name,
    create_individual_sheets,
    original_df,
    currency_columns,
    currency_format,
    currency_display_mode,
    show_currency_symbol,
    decimal_digits,
    digit_grouping
):
    """Build cached Excel bytes for group analysis exports."""
    output = BytesIO()

    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        results_df.to_excel(writer, sheet_name='Group Analysis Results', index=False)

        formatted_df = format_results_with_header_units(
            results_df,
            results_df.columns[0],
            currency_columns,
            show_currency_symbol,
            currency_format,
            decimal_digits,
            digit_grouping
        )
        formatted_df.to_excel(writer, sheet_name='Formatted Results', index=False)

        if group_column_name in results_df.columns:
            group_summary = results_df[[group_column_name]].copy()
            group_summary['Row_Number'] = range(1, len(group_summary) + 1)
            group_summary = group_summary[[group_column_name, 'Row_Number']]
            group_summary.to_excel(writer, sheet_name='Group by Column', index=False)

        if create_individual_sheets and original_df is not None and group_column_name in original_df.columns:
            unique_groups = results_df[group_column_name].unique()
            for group in unique_groups:
                group_sheet_name = str(group)[:31]
                group_sheet_name = re.sub(r'[\\/*?:\[\]]', '', group_sheet_name)
                if not group_sheet_name:
                    group_sheet_name = f"Group_{group}"

                group_data = original_df[original_df[group_column_name] == group]
                if not group_data.empty:
                    formatted_group_data = format_dataframe_with_currency(
                        group_data,
                        currency_columns,
                        show_currency_symbol,
                        currency_format,
                        decimal_digits,
                        digit_grouping,
                        currency_display_mode
                    )
                    formatted_group_data.to_excel(writer, sheet_name=group_sheet_name, index=False)

        summary_df = pd.DataFrame({
            'Metric': ['Total Groups', 'Analysis Time', 'Currency Format Used', 'Display Mode', 'Currency Symbol'],
            'Value': [
                len(results_df),
                datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                currency_format,
                currency_display_mode,
                '৳' if show_currency_symbol else 'None'
            ]
        })
        summary_df.to_excel(writer, sheet_name='Summary', index=False)

        numeric_cols = [
            col for col in results_df.columns
            if col != group_column_name and pd.api.types.is_numeric_dtype(results_df[col])
        ]
        if numeric_cols:
            numeric_summary_df = pd.DataFrame([
                {
                    'Column': col,
                    'Total': results_df[col].sum(),
                    'Average': results_df[col].mean(),
                    'Maximum': results_df[col].max(),
                    'Minimum': results_df[col].min()
                }
                for col in numeric_cols
            ])
            numeric_summary_df.to_excel(writer, sheet_name='Numeric Summary', index=False)

    output.seek(0)
    return output.getvalue()

@st.cache_data(show_spinner=False)
def _build_group_filter_excel_bytes(
    results,
    group_column,
    create_individual_sheets,
    original_df,
    currency_columns,
    currency_format,
    currency_display_mode,
    show_currency_symbol,
    decimal_digits,
    digit_grouping
):
    """Build cached Excel bytes for group filter exports."""
    output = BytesIO()

    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        results.to_excel(writer, sheet_name='Original Results', index=False)

        formatted_results = format_results_with_header_units(
            results,
            group_column,
            currency_columns,
            show_currency_symbol,
            currency_format,
            decimal_digits,
            digit_grouping
        )
        formatted_results.to_excel(writer, sheet_name='Formatted Results', index=False)

        if group_column in results.columns:
            group_details = results[[group_column]].copy()
            group_details['Sequence'] = range(1, len(group_details) + 1)
            group_details['Export_Time'] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            group_details = group_details[['Sequence', group_column, 'Export_Time']]
            group_details.to_excel(writer, sheet_name='Group by Column', index=False)

        if create_individual_sheets and original_df is not None and group_column in original_df.columns:
            unique_groups = results[group_column].unique()
            for group in unique_groups:
                group_sheet_name = str(group)[:31]
                group_sheet_name = re.sub(r'[\\/*?:\[\]]', '', group_sheet_name)
                if not group_sheet_name:
                    group_sheet_name = f"Group_{group}"

                group_data = original_df[original_df[group_column] == group]
                if not group_data.empty:
                    formatted_group_data = format_dataframe_with_currency(
                        group_data,
                        currency_columns,
                        show_currency_symbol,
                        currency_format,
                        decimal_digits,
                        digit_grouping,
                        currency_display_mode
                    )
                    formatted_group_data.to_excel(writer, sheet_name=group_sheet_name, index=False)

        summary_df = pd.DataFrame({
            'Analysis_Type': ['Group Filter Analysis'],
            'Group_Column': [group_column],
            'Total_Groups': [len(results)],
            'Export_Time': [datetime.now().strftime("%Y-%m-%d %H:%M:%S")],
            'Currency_Format': [currency_format],
            'Currency_Symbol': ['৳' if show_currency_symbol else 'None'],
            'Display_Mode': [currency_display_mode]
        })
        summary_df.to_excel(writer, sheet_name='Analysis Summary', index=False)

    output.seek(0)
    return output.getvalue()

def render_excel_download_controls(export_data, file_name, download_label, download_key):
    """Render Streamlit download button with a lightweight fallback for smaller files only."""
    if not export_data:
        return

    st.download_button(
        label=download_label,
        data=export_data,
        file_name=file_name,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key=download_key
    )

    if len(export_data) <= DIRECT_DOWNLOAD_FALLBACK_MAX_BYTES:
        import base64

        encoded_file = base64.b64encode(export_data).decode("utf-8")
        direct_download_html = f"""
        <a href="data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,{encoded_file}"
           download="{file_name}">
           If the button does not work, click here to download the Excel file directly.
        </a>
        """
        st.markdown(direct_download_html, unsafe_allow_html=True)

def render_dataframe_preview_and_excel_download(
    df,
    sheet_name,
    file_prefix,
    download_label,
    download_key,
    preview_subheader=None,
    download_subheader=None,
    generate_button_label=None,
    generate_button_key=None
):
    """Render dataframe preview and Excel export controls."""
    if preview_subheader:
        st.subheader(preview_subheader)

    preview_df = prepare_dataframe_for_streamlit_display(df.head(st.session_state.page_size))
    st.dataframe(preview_df, width=WIDTH_STRETCH)

    if download_subheader:
        st.subheader(download_subheader)

    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    file_name = f"{file_prefix}_{timestamp}.xlsx"

    if generate_button_label and generate_button_key:
        export_data = None
        if st.button(generate_button_label, key=generate_button_key):
            export_data = export_dataframe_to_excel(df, sheet_name, file_name)
    else:
        export_data = export_dataframe_to_excel(df, sheet_name, file_name)

    if export_data:
        render_excel_download_controls(export_data, file_name, download_label, download_key)
    elif not (generate_button_label and generate_button_key):
        st.error("Failed to generate export file")

def render_plotly_chart(fig, width=WIDTH_STRETCH, config=None):
    """Render Plotly charts through a single config-based wrapper."""
    st.plotly_chart(fig, width=width, config=config or PLOTLY_CHART_CONFIG)

# Advanced Filtering with Multiple Criteria
def advanced_filter_dataframe(df, filters):
    """Apply multiple filter criteria"""
    try:
        if not filters:
            return df
            
        mask = pd.Series([True] * len(df))
        
        for filter_item in filters:
            column = filter_item['column']
            operator = filter_item['operator']
            value = filter_item['value']
            
            if pd.api.types.is_numeric_dtype(df[column]):
                # Numeric operations
                if operator == 'equals':
                    mask &= (df[column] == value)
                elif operator == 'not_equals':
                    mask &= (df[column] != value)
                elif operator == 'greater_than':
                    mask &= (df[column] > value)
                elif operator == 'less_than':
                    mask &= (df[column] < value)
                elif operator == 'greater_equal':
                    mask &= (df[column] >= value)
                elif operator == 'less_equal':
                    mask &= (df[column] <= value)
                elif operator == 'between':
                    mask &= (df[column] >= value[0]) & (df[column] <= value[1])
                elif operator == 'top_n':
                    # Get top N values
                    top_values = df[column].nlargest(value).values
                    mask &= df[column].isin(top_values)
                elif operator == 'bottom_n':
                    # Get bottom N values
                    bottom_values = df[column].nsmallest(value).values
                    mask &= df[column].isin(bottom_values)
            else:
                # String operations
                if operator == 'equals':
                    mask &= (df[column] == value)
                elif operator == 'not_equals':
                    mask &= (df[column] != value)
                elif operator == 'contains':
                    mask &= df[column].astype(str).str.contains(value, case=False, na=False)
                elif operator == 'not_contains':
                    mask &= ~df[column].astype(str).str.contains(value, case=False, na=False)
                elif operator == 'starts_with':
                    mask &= df[column].astype(str).str.startswith(value)
                elif operator == 'ends_with':
                    mask &= df[column].astype(str).str.endswith(value)
                elif operator == 'in_list':
                    mask &= df[column].isin(value)
        
        return df[mask].reset_index(drop=True)
    
    except Exception as e:
        st.error(f"Filter error: {str(e)}")
        return df

# ENHANCED: Group by aggregation function with multiple aggregations and improved currency formatting
def groupby_aggregation(df, group_column, agg_columns, agg_functions):
    """Perform group by aggregation with multiple functions and columns with improved currency formatting"""
    try:
        # Handle single column input
        if isinstance(agg_columns, str):
            agg_columns = [agg_columns]
        
        # Handle single function input
        if isinstance(agg_functions, str):
            agg_functions = [agg_functions]
        
        # Create aggregation dictionary
        agg_dict = {}
        for col in agg_columns:
            agg_dict[col] = agg_functions
        
        # Perform aggregation
        result = df.groupby(group_column).agg(agg_dict)
        
        # Flatten multi-level columns
        result.columns = [f'{col[1]}_{col[0]}' for col in result.columns]
        result = result.reset_index()
        
        # Add count if requested
        if 'count' in agg_functions:
            count_series = df.groupby(group_column).size()
            count_series.name = 'count'
            result = result.merge(count_series, left_on=group_column, right_index=True)
        
        return result
    
    except Exception as e:
        st.error(f"Group by error: {str(e)}")
        return pd.DataFrame()

def create_dynamic_pivot_table(df, row_fields, column_fields, value_fields, aggfunc, fill_value=0, include_totals=True):
    """Create a pivot table from array-style field selections."""
    try:
        if not row_fields and not column_fields:
            return pd.DataFrame(), "Select at least one row or column field"

        selected_fields = set(row_fields + column_fields + value_fields)
        missing_fields = [field for field in selected_fields if field not in df.columns]
        if missing_fields:
            return pd.DataFrame(), f"Missing columns in dataset: {missing_fields}"

        pivot_kwargs = {
            "data": df,
            "index": row_fields if row_fields else None,
            "columns": column_fields if column_fields else None,
            "fill_value": fill_value,
            "margins": include_totals,
            "dropna": False
        }

        if aggfunc == "count":
            pivot_df = pd.pivot_table(
                **pivot_kwargs,
                values=value_fields[0] if value_fields else None,
                aggfunc="count"
            )
        else:
            if not value_fields:
                return pd.DataFrame(), "Select at least one value field for this aggregation"
            pivot_df = pd.pivot_table(
                **pivot_kwargs,
                values=value_fields,
                aggfunc=aggfunc
            )

        if isinstance(pivot_df.columns, pd.MultiIndex):
            pivot_df.columns = [
                " | ".join(str(part) for part in col if str(part) != "")
                for col in pivot_df.columns.to_flat_index()
            ]

        pivot_df = pivot_df.reset_index()
        return pivot_df, f"Pivot table created successfully with {len(pivot_df)} row(s)"

    except Exception as e:
        return pd.DataFrame(), f"Pivot table error: {str(e)}"

def apply_data_cleaning(
    df,
    remove_duplicates=False,
    duplicate_subset=None,
    trim_text=False,
    standardize_columns=False,
    fill_numeric=False,
    numeric_fill_value=0,
    fill_text=False,
    text_fill_value="",
    drop_missing_subset=None
):
    """Apply a set of common data cleaning actions."""
    try:
        cleaned_df = df.copy()
        actions = []

        if standardize_columns:
            cleaned_df.columns = [
                re.sub(r"_+", "_", str(col).strip().lower().replace(" ", "_"))
                for col in cleaned_df.columns
            ]
            actions.append("standardized column names")

        if trim_text:
            text_columns = cleaned_df.select_dtypes(include=["object", "string"]).columns
            for col in text_columns:
                cleaned_df[col] = cleaned_df[col].apply(lambda x: x.strip() if isinstance(x, str) else x)
            actions.append("trimmed text values")

        if fill_numeric:
            numeric_cols = cleaned_df.select_dtypes(include=np.number).columns
            if len(numeric_cols) > 0:
                cleaned_df[numeric_cols] = cleaned_df[numeric_cols].fillna(numeric_fill_value)
                actions.append(f"filled numeric nulls with {numeric_fill_value}")

        if fill_text:
            text_columns = cleaned_df.select_dtypes(include=["object", "string"]).columns
            if len(text_columns) > 0:
                cleaned_df[text_columns] = cleaned_df[text_columns].fillna(text_fill_value)
                actions.append(f"filled text nulls with '{text_fill_value}'")

        if drop_missing_subset:
            before_rows = len(cleaned_df)
            cleaned_df = cleaned_df.dropna(subset=drop_missing_subset)
            actions.append(f"dropped {before_rows - len(cleaned_df)} row(s) with missing values in selected columns")

        if remove_duplicates:
            before_rows = len(cleaned_df)
            subset_cols = duplicate_subset if duplicate_subset else None
            cleaned_df = cleaned_df.drop_duplicates(subset=subset_cols)
            actions.append(f"removed {before_rows - len(cleaned_df)} duplicate row(s)")

        message = "Applied cleaning: " + ", ".join(actions) if actions else "No cleaning changes were selected"
        return cleaned_df.reset_index(drop=True), message

    except Exception as e:
        return pd.DataFrame(), f"Data cleaning error: {str(e)}"

def create_enrichment_feature(df, mode, **kwargs):
    """Create common enrichment columns on top of the current dataset."""
    try:
        enriched_df = df.copy()

        if mode == "concat_columns":
            source_columns = kwargs.get("source_columns", [])
            new_column_name = kwargs.get("new_column_name", "combined_column")
            separator = kwargs.get("separator", " ")

            if not source_columns:
                return pd.DataFrame(), "Select at least one source column"

            enriched_df[new_column_name] = enriched_df[source_columns].fillna("").astype(str).agg(separator.join, axis=1).str.strip()
            return enriched_df, f"Created '{new_column_name}' from {len(source_columns)} columns"

        if mode == "numeric_band":
            source_column = kwargs.get("source_column")
            new_column_name = kwargs.get("new_column_name", "range_band")
            bins = kwargs.get("bins", [])

            if source_column not in enriched_df.columns:
                return pd.DataFrame(), "Select a valid numeric source column"
            if len(bins) < 2:
                return pd.DataFrame(), "Provide at least two numeric band edges"
            if bins != sorted(bins):
                return pd.DataFrame(), "Band edges must be in ascending order"

            labels = [f"{bins[i]} to {bins[i + 1]}" for i in range(len(bins) - 1)]
            enriched_df[new_column_name] = pd.cut(
                enriched_df[source_column],
                bins=bins,
                labels=labels,
                include_lowest=True
            )
            return enriched_df, f"Created '{new_column_name}' band column from '{source_column}'"

        if mode == "date_parts":
            source_column = kwargs.get("source_column")
            prefix = kwargs.get("prefix", "date")

            if source_column not in enriched_df.columns:
                return pd.DataFrame(), "Select a valid date source column"

            date_series = pd.to_datetime(enriched_df[source_column], errors="coerce")
            enriched_df[f"{prefix}_year"] = date_series.dt.year
            enriched_df[f"{prefix}_month"] = date_series.dt.month
            enriched_df[f"{prefix}_month_name"] = date_series.dt.month_name()
            enriched_df[f"{prefix}_day"] = date_series.dt.day
            return enriched_df, f"Extracted date parts from '{source_column}'"

        return pd.DataFrame(), "Unsupported enrichment mode"

    except Exception as e:
        return pd.DataFrame(), f"Data enrichment error: {str(e)}"

def apply_advanced_operation(df, mode, **kwargs):
    """Apply advanced row-level operations such as ranking or cumulative sums."""
    try:
        result_df = df.copy()

        if mode == "ranking":
            rank_column = kwargs.get("rank_column")
            rank_order = kwargs.get("rank_order", "descending")
            new_column_name = kwargs.get("new_column_name", "rank")
            group_column = kwargs.get("group_column")

            if rank_column not in result_df.columns:
                return pd.DataFrame(), "Select a valid column for ranking"

            ascending = rank_order == "ascending"
            if group_column and group_column in result_df.columns:
                result_df[new_column_name] = result_df.groupby(group_column)[rank_column].rank(
                    method="dense",
                    ascending=ascending
                )
            else:
                result_df[new_column_name] = result_df[rank_column].rank(
                    method="dense",
                    ascending=ascending
                )
            return result_df, f"Added ranking column '{new_column_name}'"

        if mode == "cumulative_sum":
            source_column = kwargs.get("source_column")
            new_column_name = kwargs.get("new_column_name", "cumulative_sum")
            sort_by = kwargs.get("sort_by")
            group_column = kwargs.get("group_column")

            if source_column not in result_df.columns:
                return pd.DataFrame(), "Select a valid numeric column for cumulative sum"

            if sort_by and sort_by in result_df.columns:
                result_df = result_df.sort_values(by=sort_by).reset_index(drop=True)

            if group_column and group_column in result_df.columns:
                result_df[new_column_name] = result_df.groupby(group_column)[source_column].cumsum()
            else:
                result_df[new_column_name] = result_df[source_column].cumsum()
            return result_df, f"Added cumulative sum column '{new_column_name}'"

        if mode == "top_bottom_n":
            source_column = kwargs.get("source_column")
            n_value = kwargs.get("n_value", 10)
            direction = kwargs.get("direction", "top")

            if source_column not in result_df.columns:
                return pd.DataFrame(), "Select a valid column for top/bottom filtering"

            if direction == "top":
                result_df = result_df.nlargest(n_value, source_column)
            else:
                result_df = result_df.nsmallest(n_value, source_column)
            return result_df.reset_index(drop=True), f"Filtered {direction} {n_value} rows by '{source_column}'"

        return pd.DataFrame(), "Unsupported advanced operation"

    except Exception as e:
        return pd.DataFrame(), f"Advanced operation error: {str(e)}"

def generate_data_quality_report(df):
    """Generate summary tables for data quality review."""
    try:
        overview_df = pd.DataFrame([
            {"Metric": "Rows", "Value": len(df)},
            {"Metric": "Columns", "Value": len(df.columns)},
            {"Metric": "Duplicate Rows", "Value": int(df.duplicated().sum())},
            {"Metric": "Total Missing Cells", "Value": int(df.isna().sum().sum())},
            {"Metric": "Numeric Columns", "Value": int(len(df.select_dtypes(include=np.number).columns))},
            {"Metric": "Text Columns", "Value": int(len(df.select_dtypes(include=["object", "string"]).columns))}
        ])

        column_quality_df = pd.DataFrame({
            "column": df.columns,
            "dtype": [str(dtype) for dtype in df.dtypes],
            "missing_count": df.isna().sum().values,
            "missing_pct": ((df.isna().sum() / len(df)) * 100).round(2).values if len(df) > 0 else [0] * len(df.columns),
            "unique_count": df.nunique(dropna=False).values,
            "sample_value": [df[col].dropna().iloc[0] if not df[col].dropna().empty else None for col in df.columns]
        })

        numeric_columns = df.select_dtypes(include=np.number).columns
        if len(numeric_columns) > 0:
            numeric_summary_df = df[numeric_columns].describe().transpose().reset_index().rename(columns={"index": "column"})
        else:
            numeric_summary_df = pd.DataFrame()

        return overview_df, column_quality_df, numeric_summary_df

    except Exception as e:
        st.error(f"Data quality report error: {str(e)}")
        return pd.DataFrame(), pd.DataFrame(), pd.DataFrame()

# Function to format results with currency units in headers
def format_results_with_header_units(
    results_df,
    group_column,
    currency_columns=None,
    show_symbol=None,
    format_type=None,
    decimal_digits=None,
    digit_grouping=None
):
    """Format results with currency units in column headers instead of cells"""
    if currency_columns is None:
        currency_columns = []

    if show_symbol is None:
        show_symbol = st.session_state.show_currency_symbol
    if format_type is None:
        format_type = st.session_state.currency_format
    if decimal_digits is None:
        decimal_digits = st.session_state.decimal_digits
    if digit_grouping is None:
        digit_grouping = st.session_state.digit_grouping
    
    display_df = results_df.copy()
    formatted_columns = {}
    
    for col in results_df.columns:
        if col != group_column and pd.api.types.is_numeric_dtype(results_df[col]):
            # Check if this column should be formatted as currency
            should_format = any(currency_term in col.lower() for currency_term in 
                              ['sum', 'total', 'amount', 'balance', 'price', 'cost', 'revenue', 'sales'])
            
            if should_format or col in currency_columns:
                # Apply formatting without units in cells
                display_df[col] = results_df[col].apply(
                    lambda x: format_bdt_currency(
                        x, 
                        show_symbol,
                        format_type,
                        decimal_digits,
                        digit_grouping,
                        display_mode='header'
                    ) if pd.notna(x) else x
                )
                
                # Get max value for determining unit
                max_val = results_df[col].max() if len(results_df[col]) > 0 else 0
                
                # Add unit to column header
                suffix = get_currency_header_suffix(format_type, max_val)
                new_col_name = f"{col}{suffix}"
                formatted_columns[col] = new_col_name
    
    # Rename columns with units in headers
    if formatted_columns:
        display_df = display_df.rename(columns=formatted_columns)
    
    return display_df

# Combine Excel files function
def combine_excel_files(file_list):
    """Combine multiple Excel files into one dataframe"""
    try:
        combined_frames = []
        
        for file_info in file_list:
            df = file_info['dataframe'].copy()
            # Add source file name
            df['source_file'] = file_info['name']
            combined_frames.append(df)

        if not combined_frames:
            return pd.DataFrame()

        combined_df = pd.concat(combined_frames, ignore_index=True, sort=False)
        
        return combined_df
    except Exception as e:
        st.error(f"Combine files error: {str(e)}")
        return pd.DataFrame()

def get_group_analysis_dataframe(source_mode, selected_files=None):
    """Build the dataframe used in group analysis."""
    try:
        if source_mode == "Selected files":
            file_list = [f for f in st.session_state.df_list if f['name'] in (selected_files or [])]
            return combine_excel_files(file_list)
        if st.session_state.current_df is not None:
            return st.session_state.current_df.copy()
        return pd.DataFrame()
    except Exception as e:
        st.error(f"Group analysis data preparation error: {str(e)}")
        return pd.DataFrame()

# Group by Filter Function with enhanced currency formatting
def group_by_filter_analysis(df, group_column, filter_column, filter_operator, filter_value, agg_column, agg_function, group_ranges=None):
    """Perform group by with filtering and aggregation with currency formatting"""
    try:
        # First apply filter on the filter_column
        temp_df = df.copy()
        
        if filter_operator == 'top_n':
            # Get top N groups by aggregation
            group_agg = temp_df.groupby(group_column)[agg_column].agg(agg_function)
            top_groups = group_agg.nlargest(filter_value).index
            temp_df = temp_df[temp_df[group_column].isin(top_groups)]
        
        elif filter_operator == 'bottom_n':
            # Get bottom N groups by aggregation
            group_agg = temp_df.groupby(group_column)[agg_column].agg(agg_function)
            bottom_groups = group_agg.nsmallest(filter_value).index
            temp_df = temp_df[temp_df[group_column].isin(bottom_groups)]
        
        elif filter_operator == 'between' and group_ranges:
            # Apply range grouping on aggregation column
            bins = []
            labels = []
            
            for i, range_val in enumerate(group_ranges):
                if i == 0:
                    bins.append(range_val[0])
                bins.append(range_val[1])
                labels.append(f"{range_val[0]}-{range_val[1]}")
            
            temp_df['range_group'] = pd.cut(temp_df[agg_column], bins=bins, labels=labels, include_lowest=True)
            group_column = 'range_group'
        
        else:
            # Apply regular filter on filter_column
            filter_mask = pd.Series([True] * len(temp_df))
            
            if pd.api.types.is_numeric_dtype(temp_df[filter_column]):
                if filter_operator == 'equals':
                    filter_mask &= (temp_df[filter_column] == filter_value)
                elif filter_operator == 'not_equals':
                    filter_mask &= (temp_df[filter_column] != filter_value)
                elif filter_operator == 'greater_than':
                    filter_mask &= (temp_df[filter_column] > filter_value)
                elif filter_operator == 'less_than':
                    filter_mask &= (temp_df[filter_column] < filter_value)
                elif filter_operator == 'greater_equal':
                    filter_mask &= (temp_df[filter_column] >= filter_value)
                elif filter_operator == 'less_equal':
                    filter_mask &= (temp_df[filter_column] <= filter_value)
                elif filter_operator == 'between':
                    filter_mask &= (temp_df[filter_column] >= filter_value[0]) & (temp_df[filter_column] <= filter_value[1])
            else:
                if filter_operator == 'equals':
                    filter_mask &= (temp_df[filter_column] == filter_value)
                elif filter_operator == 'not_equals':
                    filter_mask &= (temp_df[filter_column] != filter_value)
                elif filter_operator == 'contains':
                    filter_mask &= temp_df[filter_column].astype(str).str.contains(filter_value, case=False, na=False)
                elif filter_operator == 'not_contains':
                    filter_mask &= ~temp_df[filter_column].astype(str).str.contains(filter_value, case=False, na=False)
                elif filter_operator == 'starts_with':
                    filter_mask &= temp_df[filter_column].astype(str).str.startswith(filter_value)
                elif filter_operator == 'ends_with':
                    filter_mask &= temp_df[filter_column].astype(str).str.endswith(filter_value)
                elif filter_operator == 'in_list':
                    filter_mask &= temp_df[filter_column].isin(filter_value)
            
            temp_df = temp_df[filter_mask]
        
        # Now perform group by aggregation
        if agg_function == 'count':
            result = temp_df.groupby(group_column).size().reset_index(name='count')
        else:
            result = temp_df.groupby(group_column)[agg_column].agg(agg_function).reset_index()
            result.columns = [group_column, agg_function]
        
        return result
    
    except Exception as e:
        st.error(f"Group filter analysis error: {str(e)}")
        return pd.DataFrame()

# Group by String Aggregation Function
def group_by_string_aggregation(
    df, 
    group_column, 
    filter_column, 
    filter_operator, 
    filter_value, 
    target_columns, 
    delimiter=", ", 
    deduplicate=True, 
    sort_values=True, 
    clean_empty=True, 
    agg_mode="Separate Columns", 
    prefixes=None, 
    suffixes=None, 
    combine_sequence="Row-by-Row",
    enable_nested=False,
    nested_value_col=None,
    nested_group_col=None,
    nested_val_prefix="",
    nested_val_suffix="",
    nested_grp_prefix="",
    nested_grp_suffix=""
):
    """Perform group by with optional filtering and string aggregation (concatenation) on multiple columns"""
    try:
        temp_df = df.copy()
        
        def format_value_with_date_check(x):
            if pd.isna(x):
                return ""
            
            # Try to convert string representations of date/datetime
            val_as_dt = x
            if isinstance(x, str) and len(x.strip()) >= 8:
                try:
                    parsed_val = pd.to_datetime(x)
                    if not isinstance(parsed_val, str):
                        val_as_dt = parsed_val
                except:
                    pass
            
            if isinstance(val_as_dt, (datetime, pd.Timestamp)) or hasattr(val_as_dt, 'strftime'):
                delim = "-" if "-" in str(x) or st.session_state.date_format == "YYYY-MM-DD" else "/"
                if st.session_state.date_format == "DD/MM/YYYY":
                    return val_as_dt.strftime(f"%d{delim}%m{delim}%Y")
                elif st.session_state.date_format == "MM/DD/YYYY":
                    return val_as_dt.strftime(f"%m{delim}%d{delim}%Y")
                else:
                    return val_as_dt.strftime("%Y-%m-%d")
            return str(x)
            
        def process_series(series):
            return series.apply(format_value_with_date_check)
        
        # Apply filter on the filter_column if operator is not "No Filter"
        if filter_operator != "No Filter":
            filter_mask = pd.Series([True] * len(temp_df))
            
            if pd.api.types.is_numeric_dtype(temp_df[filter_column]) and filter_operator in ['equals', 'not_equals', 'greater_than', 'less_than', 'greater_equal', 'less_equal', 'between']:
                if filter_operator == 'equals':
                    filter_mask &= (temp_df[filter_column] == filter_value)
                elif filter_operator == 'not_equals':
                    filter_mask &= (temp_df[filter_column] != filter_value)
                elif filter_operator == 'greater_than':
                    filter_mask &= (temp_df[filter_column] > filter_value)
                elif filter_operator == 'less_than':
                    filter_mask &= (temp_df[filter_column] < filter_value)
                elif filter_operator == 'greater_equal':
                    filter_mask &= (temp_df[filter_column] >= filter_value)
                elif filter_operator == 'less_equal':
                    filter_mask &= (temp_df[filter_column] <= filter_value)
                elif filter_operator == 'between':
                    filter_mask &= (temp_df[filter_column] >= filter_value[0]) & (temp_df[filter_column] <= filter_value[1])
            else:
                if filter_operator == 'equals':
                    filter_mask &= (temp_df[filter_column] == filter_value)
                elif filter_operator == 'not_equals':
                    filter_mask &= (temp_df[filter_column] != filter_value)
                elif filter_operator == 'contains':
                    filter_mask &= temp_df[filter_column].astype(str).str.contains(filter_value, case=False, na=False)
                elif filter_operator == 'not_contains':
                    filter_mask &= ~temp_df[filter_column].astype(str).str.contains(filter_value, case=False, na=False)
                elif filter_operator == 'starts_with':
                    filter_mask &= temp_df[filter_column].astype(str).str.startswith(filter_value)
                elif filter_operator == 'ends_with':
                    filter_mask &= temp_df[filter_column].astype(str).str.endswith(filter_value)
                elif filter_operator == 'in_list':
                    filter_mask &= temp_df[filter_column].isin(filter_value)
            
            temp_df = temp_df[filter_mask]
        
        if temp_df.empty:
            return pd.DataFrame()
            
        # Support single string as well by wrapping it
        if isinstance(target_columns, str):
            target_columns = [target_columns]
            
        if prefixes is None:
            prefixes = {}
        if suffixes is None:
            suffixes = {}
            
        if agg_mode == "Single Combined List":
            if enable_nested and nested_value_col and nested_group_col:
                def combine_nested_values(group_df):
                    sub_lists = []
                    unique_dates = group_df[nested_group_col].dropna()
                    if deduplicate:
                        unique_dates = list(dict.fromkeys(unique_dates))
                    else:
                        unique_dates = unique_dates.tolist()
                        
                    for date_val in unique_dates:
                        date_rows = group_df[group_df[nested_group_col] == date_val]
                        
                        vals_series = process_series(date_rows[nested_value_col])
                        vals = vals_series[vals_series != ""]
                        
                        if clean_empty:
                            vals = vals.str.strip()
                            vals = vals[vals != ""]
                        if deduplicate:
                            vals = pd.Series(vals.unique())
                        if sort_values:
                            vals = vals.sort_values()
                            
                        formatted_vals = [f"{nested_val_prefix}{v}{nested_val_suffix}" for v in vals]
                        
                        formatted_grp_series = process_series(pd.Series([date_val]))
                        formatted_grp_val = formatted_grp_series.iloc[0]
                        formatted_grp = f"{nested_grp_prefix}{formatted_grp_val}{nested_grp_suffix}"
                        
                        combined_sub = formatted_vals + [formatted_grp]
                        sub_lists.extend(combined_sub)
                        
                    return delimiter.join(sub_lists)
                    
                result = temp_df.groupby(group_column).apply(combine_nested_values).reset_index(name="Combined_List")
                return result
            else:
                # For each target column, apply prefix and suffix to the non-null values
                temp_df_cols = temp_df[[group_column] + target_columns].copy()
                for col in target_columns:
                    prefix = prefixes.get(col, "")
                    suffix = suffixes.get(col, "")
                    formatted_col = process_series(temp_df_cols[col])
                    temp_df_cols[col] = formatted_col.apply(
                        lambda x: f"{prefix}{str(x).strip()}{suffix}" if x != "" else np.nan
                    )
                
                def combine_group_values(group_df):
                    all_vals = []
                    if combine_sequence == "Row-by-Row":
                        for _, row in group_df.iterrows():
                            for col in target_columns:
                                val = row[col]
                                if pd.notna(val):
                                    all_vals.append(str(val))
                    else:  # Column-by-Column
                        for col in target_columns:
                            vals = group_df[col].dropna()
                            all_vals.extend(vals.tolist())
                    
                    # Clean and process
                    if clean_empty:
                        all_vals = [v for v in all_vals if v.strip() != ""]
                    if deduplicate:
                        all_vals = list(dict.fromkeys(all_vals))
                    if sort_values:
                        all_vals = sorted(all_vals)
                    return delimiter.join(all_vals)
                    
                result = temp_df_cols.groupby(group_column).apply(combine_group_values).reset_index(name="Combined_List")
                return result
            
        else:  # Separate Columns mode
            # Define aggregator function
            def agg_strings(series):
                formatted_series = process_series(series)
                vals = formatted_series[formatted_series != ""]
                if clean_empty:
                    vals = vals.str.strip()
                    vals = vals[vals != ""]
                if deduplicate:
                    vals = pd.Series(vals.unique())
                if sort_values:
                    vals = vals.sort_values()
                return delimiter.join(vals)
                
            agg_dict = {col: agg_strings for col in target_columns}
            result = temp_df.groupby(group_column).agg(agg_dict).reset_index()
            
            # Rename columns to reflect aggregation
            rename_dict = {col: f"Concatenated_{col}" for col in target_columns}
            result = result.rename(columns=rename_dict)
            return result
        
    except Exception as e:
        st.error(f"Group string aggregation error: {str(e)}")
        return pd.DataFrame()

# Build Excel bytes for string aggregation export
def _build_string_agg_excel_bytes(results, group_column, target_columns, create_individual_sheets, original_df):
    """Build cached Excel bytes for string aggregation exports."""
    try:
        output = BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            results.to_excel(writer, sheet_name='Aggregation Results', index=False)
            
            if group_column in results.columns:
                group_details = results[[group_column]].copy()
                group_details['Sequence'] = range(1, len(group_details) + 1)
                group_details['Export_Time'] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                group_details = group_details[['Sequence', group_column, 'Export_Time']]
                group_details.to_excel(writer, sheet_name='Group by Column', index=False)
                
            if create_individual_sheets and original_df is not None and group_column in original_df.columns:
                unique_groups = results[group_column].unique()
                for group in unique_groups:
                    group_sheet_name = str(group)[:31]
                    group_sheet_name = re.sub(r'[\\/*?:\[\]]', '', group_sheet_name)
                    if not group_sheet_name:
                        group_sheet_name = f"Group_{group}"
                        
                    group_data = original_df[original_df[group_column] == group]
                    if not group_data.empty:
                        group_data.to_excel(writer, sheet_name=group_sheet_name, index=False)
                        
            # Format target columns for display
            target_cols_str = ", ".join(target_columns) if isinstance(target_columns, list) else target_columns
            summary_df = pd.DataFrame({
                'Analysis_Type': ['Group By String Aggregation'],
                'Group_Column': [group_column],
                'Target_Columns': [target_cols_str],
                'Total_Groups': [len(results)],
                'Export_Time': [datetime.now().strftime("%Y-%m-%d %H:%M:%S")]
            })
            summary_df.to_excel(writer, sheet_name='Analysis Summary', index=False)
            
        output.seek(0)
        return output.getvalue()
    except Exception as e:
        st.error(f"Excel build error: {str(e)}")
        return None

# FIXED: Enhanced export function for any dataframe
def export_dataframe_to_excel(df, sheet_name="Data", file_name="export.xlsx"):
    """Export any dataframe to Excel format - FIXED VERSION"""
    try:
        if df.empty:
            st.error("Cannot export empty dataframe")
            return None

        return _build_excel_bytes(df, sheet_name)

    except Exception as e:
        st.error(f"Export error: {str(e)}")
        import traceback
        st.error(f"Detailed error: {traceback.format_exc()}")
        return None

# FIXED: Enhanced Export Group Analysis Results
def export_group_analysis_results(results_df, group_column_name="Group", analysis_name="group_analysis", create_individual_sheets=False, original_df=None, currency_columns=None):
    """Export group analysis results to Excel with currency formatting and Group by Column sheet - FIXED VERSION"""
    try:
        if results_df.empty:
            st.error("Cannot export empty dataframe")
            return None

        return _build_group_analysis_excel_bytes(
            results_df,
            group_column_name,
            create_individual_sheets,
            original_df,
            tuple(currency_columns or ()),
            st.session_state.currency_format,
            st.session_state.currency_display_mode,
            st.session_state.show_currency_symbol,
            st.session_state.decimal_digits,
            st.session_state.digit_grouping
        )

    except Exception as e:
        st.error(f"Export error: {str(e)}")
        import traceback
        st.error(f"Detailed error: {traceback.format_exc()}")
        return None

# FIXED: Enhanced export for Group Filter with multiple sheets
def export_group_filter_enhanced(results, group_column, analysis_name="group_filter", create_individual_sheets=False, original_df=None, currency_columns=None):
    """Enhanced export for group filter results with multiple sheets - FIXED VERSION"""
    try:
        if results.empty:
            st.error("Cannot export empty results")
            return None

        return _build_group_filter_excel_bytes(
            results,
            group_column,
            create_individual_sheets,
            original_df,
            tuple(currency_columns or ()),
            st.session_state.currency_format,
            st.session_state.currency_display_mode,
            st.session_state.show_currency_symbol,
            st.session_state.decimal_digits,
            st.session_state.digit_grouping
        )

    except Exception as e:
        st.error(f"Export error: {str(e)}")
        import traceback
        st.error(f"Detailed error: {traceback.format_exc()}")
        return None
# Main Application
def main():
    # Load CSS based on theme
    load_css(st.session_state.theme)

    # Sidebar Global Column Selector
    if st.session_state.full_current_df is not None:
        all_cols = list(st.session_state.full_current_df.columns)
        
        # If reset is flagged or selected list is empty/invalid, reset to all
        if st.session_state.reset_workspace_cols or not st.session_state.selected_workspace_cols or any(col not in all_cols for col in st.session_state.selected_workspace_cols):
            st.session_state.selected_workspace_cols = all_cols
            st.session_state.reset_workspace_cols = False
            
        with st.sidebar:
            st.markdown("### 🎛️ Workspace Columns")
            st.caption("Select columns of the active file to keep in your workspace. Unchecked columns will be filtered out globally across all tabs.")
            
            # Select all/none helper buttons
            col_sel_all, col_sel_none = st.columns(2)
            with col_sel_all:
                if st.button("Select All", key="workspace_col_all"):
                    st.session_state.selected_workspace_cols = all_cols
                    st.rerun()
            with col_sel_none:
                if st.button("Clear All", key="workspace_col_none"):
                    st.session_state.selected_workspace_cols = [all_cols[0]] if all_cols else []
                    st.rerun()
                    
            selected_cols = st.multiselect(
                "Keep Columns",
                options=all_cols,
                default=st.session_state.selected_workspace_cols,
                key="workspace_columns_selection"
            )
            
            # Update selection in state
            st.session_state.selected_workspace_cols = selected_cols
            
            # Apply column selection
            if selected_cols:
                st.session_state.current_df = st.session_state.full_current_df[selected_cols]
            else:
                st.session_state.current_df = st.session_state.full_current_df.copy()
                st.warning("⚠️ Select at least one column. Showing all by default.")

    # Format current time based on selection
    if st.session_state.time_format == "12-hour":
        current_time = datetime.now().strftime("%Y-%m-%d %I:%M:%S %p")
    else:
        current_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    
    # Format date based on selection
    if st.session_state.date_format == "DD/MM/YYYY":
        current_date = datetime.now().strftime("%d/%m/%Y")
    elif st.session_state.date_format == "MM/DD/YYYY":
        current_date = datetime.now().strftime("%m/%d/%Y")
    else:
        current_date = datetime.now().strftime("%Y-%m-%d")
    
    # Main Header
    col1, col2, col3 = st.columns([0.25, 2.5, 0.25])
    with col2:
        st.title("📊 Professional Excel Analysis Tool")
        st.markdown(f"**Current Time**: {current_time} | **Date**: {current_date}")
        currency_format_display = {
            "auto": "Auto",
            "taka_only": "Taka Only", 
            "lakh": "Lakh",
            "crore": "Crore",
            "international": "International"
        }.get(st.session_state.currency_format, "Unknown")
        display_mode_display = "Header" if st.session_state.currency_display_mode == "header" else "Cell"
        time_format_display = "12-hour" if st.session_state.time_format == "12-hour" else "24-hour"
        st.caption(f"Theme: {st.session_state.theme.title()} | Time Format: {time_format_display} | Currency: {'৳' if st.session_state.show_currency_symbol else 'No Symbol'} | Format: {currency_format_display} | Display: {display_mode_display}")
        with st.expander("About This App", expanded=False):
            st.markdown(
                """
                Advance Excel Analysis is a browser-based data utility built with Streamlit.
                Upload Excel or CSV files, inspect records, compare datasets, clean data,
                apply filters, generate summaries, create charts, and export results without writing code.
                """
            )
            st.markdown(
                """
                **Best for:** business reporting, spreadsheet review, data cleaning,
                mismatch checking, and quick file-based analysis.
                """
            )
    # Main Tabs
    tab1, tab2, tab3, tab4, tab5, tab6, tab7, tab8, tab9, tab10, tab11, tab12, tab13 = st.tabs([
        "📁 File Management", 
        "🔍 Advanced Filter", 
        "🔄 Compare Files", 
        "🔄 Merge Files",
        "📂 Combine Files",
        "💰 BDT Format", 
        "📊 Visualization",
        "📈 Group Analysis",
        "🎯 Group by Filter",
        "🔗 String Aggregation",
        "⚙️ Data Processing",
        "🛠️ App Settings",
        "💾 Export Data"
    ])
    
    # Tab 1: File Management
    with tab1:
        st.header("📁 File Management")
        
        col1, col2 = st.columns(2)
        
        with col1:
            uploaded_files = st.file_uploader(
                "Upload Excel/CSV Files", 
                type=['xlsx', 'xls', 'csv'],
                accept_multiple_files=True,
                help="You can upload multiple files"
            )
            
            if uploaded_files:
                for uploaded_file in uploaded_files:
                    try:
                        if uploaded_file.name.endswith('.csv'):
                            # CSV files are loaded directly
                            if not any(f['name'] == uploaded_file.name for f in st.session_state.df_list):
                                uploaded_file.seek(0)
                                df = pd.read_csv(uploaded_file)
                                file_info = {
                                    'name': uploaded_file.name,
                                    'dataframe': df,
                                    'upload_time': datetime.now()
                                }
                                st.session_state.df_list.append(file_info)
                                st.success(f"✅ {uploaded_file.name} loaded successfully!")
                                set_current_df(df)
                        else:
                            # Excel files: inspect sheet names first
                            uploaded_file.seek(0)
                            xl = pd.ExcelFile(uploaded_file)
                            sheets = xl.sheet_names
                            
                            if len(sheets) == 1:
                                # Only one sheet: load it automatically
                                sheet_name = sheets[0]
                                if not any(f['name'] == uploaded_file.name for f in st.session_state.df_list):
                                    df = xl.parse(sheet_name)
                                    file_info = {
                                        'name': uploaded_file.name,
                                        'dataframe': df,
                                        'upload_time': datetime.now()
                                    }
                                    st.session_state.df_list.append(file_info)
                                    st.success(f"✅ {uploaded_file.name} loaded successfully!")
                                    set_current_df(df)
                            else:
                                # Multiple sheets: let user select which sheet to load
                                st.info(f"📂 **{uploaded_file.name}** contains {len(sheets)} sheets.")
                                
                                # Show which sheets are already loaded from this file
                                loaded_sheets = []
                                for f in st.session_state.df_list:
                                    if f['name'].startswith(uploaded_file.name + " (") and f['name'].endswith(")"):
                                        sh_name = f['name'][len(uploaded_file.name) + 2 : -1]
                                        loaded_sheets.append(sh_name)
                                
                                if loaded_sheets:
                                    st.caption(f"Currently loaded: {', '.join(loaded_sheets)}")
                                
                                col_sel, col_btn = st.columns([2, 1], vertical_alignment="bottom")
                                with col_sel:
                                    selected_sheet = st.selectbox(
                                        "Select Sheet",
                                        sheets,
                                        key=f"sheet_select_{uploaded_file.name}"
                                    )
                                with col_btn:
                                    load_btn = st.button(
                                        "Load Sheet",
                                        key=f"load_sheet_{uploaded_file.name}_{selected_sheet}"
                                    )
                                
                                if load_btn:
                                    full_name = f"{uploaded_file.name} ({selected_sheet})"
                                    if any(f['name'] == full_name for f in st.session_state.df_list):
                                        st.warning(f"⚠️ {full_name} is already loaded!")
                                    else:
                                        with st.spinner(f"Loading {selected_sheet}..."):
                                            df = xl.parse(selected_sheet)
                                            file_info = {
                                                'name': full_name,
                                                'dataframe': df,
                                                'upload_time': datetime.now()
                                            }
                                            st.session_state.df_list.append(file_info)
                                            st.success(f"✅ {full_name} loaded successfully!")
                                            set_current_df(df)
                                            st.rerun()
                    except Exception as e:
                        st.error(f"Error loading {uploaded_file.name}: {str(e)}")
        
        with col2:
            st.subheader("Loaded Files")
            if st.session_state.df_list:
                for i, file_info in enumerate(st.session_state.df_list):
                    col_a, col_b, col_c = st.columns([3, 1, 1])
                    with col_a:
                        st.write(f"**{file_info['name']}** ({file_info['dataframe'].shape[0]} rows × {file_info['dataframe'].shape[1]} columns)")
                    with col_b:
                        if st.button("📊 View", key=f"view_{i}"):
                            set_current_df(file_info['dataframe'])
                            st.success(f"✅ Now viewing: {file_info['name']}")
                    with col_c:
                        if st.button("🗑️ Remove", key=f"remove_{i}"):
                            st.session_state.df_list.pop(i)
                            st.success("File removed successfully!")
                
                # Show current file info
                if st.session_state.current_df is not None:
                    current_file_name = next((f['name'] for f in st.session_state.df_list 
                                            if f['dataframe'].equals(st.session_state.current_df)), "Unknown")
                    st.info(f"**Currently Viewing:** {current_file_name}")
            else:
                st.info("No files loaded yet")

    # Tab 2: Advanced Filter - ADDED Excel Download
    with tab2:
        st.header("🔍 Advanced Filtering")
        
        has_current_dataset = st.session_state.current_df is not None
        has_loaded_files = len(st.session_state.df_list) > 0
        has_multiple_files = len(st.session_state.df_list) >= 2

        if has_current_dataset or has_loaded_files:
            filter_source_options = []
            if has_current_dataset:
                filter_source_options.append("Current dataset")
            if has_loaded_files:
                filter_source_options.append("Single file")
            if has_multiple_files:
                filter_source_options.append("Selected files")

            filter_source_mode = st.radio(
                "Filter data source",
                filter_source_options,
                horizontal=True,
                key="filter_source_mode"
            )

            if filter_source_mode == "Current dataset":
                df = st.session_state.current_df.copy()
            elif filter_source_mode == "Single file":
                selected_file = st.selectbox(
                    "Select file to filter",
                    [f['name'] for f in st.session_state.df_list],
                    key="filter_file_select"
                )
                df = next(f['dataframe'] for f in st.session_state.df_list if f['name'] == selected_file).copy()
            else:
                selected_filter_files = st.multiselect(
                    "Select two or more files to filter together",
                    [f['name'] for f in st.session_state.df_list],
                    default=[f['name'] for f in st.session_state.df_list[:2]],
                    key="filter_selected_files"
                )

                if len(selected_filter_files) < 2:
                    st.warning("Please select at least 2 files for multi-file filtering")
                    df = pd.DataFrame()
                else:
                    df = get_group_analysis_dataframe("Selected files", selected_filter_files)
                    if not df.empty:
                        st.success(
                            f"Combined {len(selected_filter_files)} files for filtering: "
                            f"{df.shape[0]} rows x {df.shape[1]} columns"
                        )
                        st.caption("Tip: You can filter by `source_file` to keep only specific files.")

            if not df.empty:
                st.subheader("Filter Criteria")
            
            col1, col2, col3, col4 = st.columns([2, 2, 2, 1])
            
            with col1:
                filter_column = st.selectbox("Column", df.columns, key="filter_col")
            with col2:
                operator = st.selectbox("Operator", 
                    ["equals", "not_equals", "greater_than", "less_than", 
                     "greater_equal", "less_equal", "contains", "not_contains",
                     "starts_with", "ends_with", "between", "in_list", "top_n", "bottom_n"], key="operator")
            with col3:
                if operator in ["greater_than", "less_than", "greater_equal", "less_equal", "top_n", "bottom_n"]:
                    if pd.api.types.is_numeric_dtype(df[filter_column]):
                        if operator in ["top_n", "bottom_n"]:
                            filter_value = st.number_input("N Value", min_value=1, max_value=100, value=10, key="n_value")
                        else:
                            filter_value = st.number_input("Value", value=0.0, key="filter_value_num")
                    else:
                        st.warning("This operator requires numeric column")
                        filter_value = None
                
                elif operator in ["equals", "not_equals", "contains", "not_contains", "starts_with", "ends_with"]:
                    filter_value = st.text_input("Value", key="filter_value_text")
                
                elif operator == "between":
                    if pd.api.types.is_numeric_dtype(df[filter_column]):
                        col_a, col_b = st.columns(2)
                        with col_a:
                            min_val = st.number_input("Min", value=float(df[filter_column].min()), key="min_val")
                        with col_b:
                            max_val = st.number_input("Max", value=float(df[filter_column].max()), key="max_val")
                        filter_value = [min_val, max_val]
                    else:
                        st.warning("Between operator requires numeric column")
                        filter_value = None
                
                elif operator == "in_list":
                    unique_vals = df[filter_column].dropna().unique().tolist()
                    filter_value = st.multiselect("Select values", unique_vals, key="multiselect")
            
            with col4:
                st.write("")  # Spacing
                st.write("")  # Spacing
                if st.button("➕ Add Filter", key="add_filter") and filter_value is not None:
                    new_filter = {
                        'column': filter_column,
                        'operator': operator,
                        'value': filter_value
                    }
                    st.session_state.active_filters.append(new_filter)
                    st.success("Filter added!")
            
            # Show active filters
            if st.session_state.active_filters:
                st.subheader("Active Filters")
                
                for i, filter_item in enumerate(st.session_state.active_filters):
                    col_a, col_b, col_c = st.columns([3, 1, 1])
                    with col_a:
                        st.write(f"**{i+1}. {filter_item['column']}** {filter_item['operator']} **{filter_item['value']}**")
                    with col_b:
                        if st.button("Remove", key=f"remove_filter_{i}"):
                            st.session_state.active_filters.pop(i)
                            st.rerun()
                
                col1, col2 = st.columns(2)
                with col1:
                    if st.button("Apply All Filters", type="primary"):
                        filtered_df = advanced_filter_dataframe(df, st.session_state.active_filters)
                        set_current_df(filtered_df)
                        st.success(f"✅ Filters applied! Result: {len(filtered_df)} rows")
                
                with col2:
                    if st.button("Clear All Filters"):
                        st.session_state.active_filters = []
                        set_current_df(df)
                        st.success("All filters cleared!")
                
                # Show filtered data with download option
                if st.session_state.current_df is not None and len(st.session_state.current_df) != len(df):
                    st.subheader("Filtered Data Preview")
                    st.dataframe(st.session_state.current_df.head(st.session_state.page_size), width=WIDTH_STRETCH)
                    st.info(f"Showing {len(st.session_state.current_df)} of {len(df)} rows ({len(st.session_state.current_df)/len(df)*100:.1f}%)")
                    
                    # ADDED: Excel Download for Advanced Filter
                    st.subheader("📥 Download Filtered Data")
                    if st.button("Export Filtered Data to Excel", key="export_filtered_data"):
                        export_data = export_dataframe_to_excel(
                            st.session_state.current_df, 
                            "Filtered_Data",
                            f"filtered_data_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
                        )
                        
                        if export_data:
                            st.download_button(
                                label="📥 Download Excel File",
                                data=export_data,
                                file_name=f"filtered_data_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                key="download_filtered_excel"
                            )
        else:
            st.info("Please upload files first in File Management tab")
    
    # Tab 3: Enhanced Compare Files - ADDED Excel Download
    with tab3:
        st.header("🔄 Enhanced File Comparison")
        
        if len(st.session_state.df_list) >= 2:
            compare_subtab1, compare_subtab2 = st.tabs([
                "🔍 Common Rows",
                "⚖️ Two-File Compare"
            ])

            with compare_subtab1:
                st.subheader("Common Rows Across Multiple Files")
                st.caption("Select multiple files and matching columns to find rows that exist in every selected file.")

                multi_common_files = st.multiselect(
                    "Select files for common row analysis",
                    [f['name'] for f in st.session_state.df_list],
                    default=[f['name'] for f in st.session_state.df_list[:2]],
                    key="multi_common_files"
                )

                if len(multi_common_files) >= 2:
                    selected_common_file_info = [
                        f for f in st.session_state.df_list if f['name'] in multi_common_files
                    ]

                    multi_common_columns = sorted(
                        set.intersection(*[set(f['dataframe'].columns) for f in selected_common_file_info])
                    ) if selected_common_file_info else []

                    if multi_common_columns:
                        selected_multi_common_columns = st.multiselect(
                            "Select common columns for row matching",
                            multi_common_columns,
                            default=multi_common_columns[:min(3, len(multi_common_columns))],
                            key="multi_common_columns"
                        )

                        if st.button("Find Common Rows Across Files", key="find_multi_common_rows"):
                            common_rows_df, common_rows_message = find_common_rows_across_files(
                                selected_common_file_info,
                                selected_multi_common_columns
                            )

                            if not common_rows_df.empty:
                                set_current_df(common_rows_df)
                                update_session_state_values(
                                    multi_common_rows_result=common_rows_df,
                                    multi_common_rows_message=common_rows_message
                                )
                            else:
                                update_session_state_values(
                                    multi_common_rows_result=None,
                                    multi_common_rows_message=None
                                )
                                st.warning(common_rows_message)

                        if st.session_state.multi_common_rows_result is not None:
                            common_rows_df = st.session_state.multi_common_rows_result.copy()
                            st.success(st.session_state.multi_common_rows_message)

                            metric_col1, metric_col2, metric_col3 = st.columns(3)
                            with metric_col1:
                                st.metric("Selected Files", len(selected_common_file_info))
                            with metric_col2:
                                st.metric("Match Columns", len(selected_multi_common_columns))
                            with metric_col3:
                                st.metric("Common Rows", len(common_rows_df))

                            common_rows_df, selected_output_columns = render_output_column_selector(
                                common_rows_df,
                                "multi_common_output_editor"
                            )

                            if selected_output_columns:
                                render_dataframe_preview_and_excel_download(
                                    common_rows_df,
                                    "Common_Rows",
                                    "common_rows",
                                    "Download Common Rows (Excel)",
                                    "download_multi_common_rows_excel"
                                )
                            else:
                                st.warning("Select at least one output column.")
                    else:
                        st.warning("No shared columns were found across the selected files.")
                else:
                    st.info("Select at least 2 files to find common rows across multiple files.")

            with compare_subtab2:
                st.subheader("Two-File Comparison")

                col1, col2 = st.columns(2)
                
                with col1:
                    file1 = st.selectbox("Select first file", 
                                       [f['name'] for f in st.session_state.df_list], key="compare_file1")
                    df1 = next(f['dataframe'] for f in st.session_state.df_list if f['name'] == file1)
                    st.write(f"**Shape:** {df1.shape}")
                    st.write(f"**Columns:** {list(df1.columns)}")
                    selected_columns_file1 = st.multiselect(
                        "Select columns from first file",
                        list(df1.columns),
                        default=list(df1.columns)[:min(3, len(df1.columns))],
                        key="compare_columns_file1"
                    )
                
                with col2:
                    file2 = st.selectbox("Select second file", 
                                       [f['name'] for f in st.session_state.df_list], key="compare_file2")
                    df2 = next(f['dataframe'] for f in st.session_state.df_list if f['name'] == file2)
                    st.write(f"**Shape:** {df2.shape}")
                    st.write(f"**Columns:** {list(df2.columns)}")
                    selected_columns_file2 = st.multiselect(
                        "Select columns from second file",
                        list(df2.columns),
                        default=list(df2.columns)[:min(3, len(df2.columns))],
                        key="compare_columns_file2"
                    )
            
                st.subheader("Comparison Settings")
                if selected_columns_file1 and selected_columns_file2:
                    compare_columns = list(set(selected_columns_file1) & set(selected_columns_file2))
                else:
                    compare_columns = []
                
                compare_type = st.selectbox(
                    "Comparison Type",
                    [
                        "matching_rows",
                        "not_matching_rows",
                        "both_rows",
                        "in_file1_only",
                        "in_file2_only",
                        "column_differences",
                        "missing_in_file1",
                        "missing_in_file2"
                    ],
                    format_func=lambda x: {
                        "matching_rows": "Matching Rows",
                        "not_matching_rows": "Not Matching Rows",
                        "both_rows": "All Rows (Both Files)",
                        "in_file1_only": "Rows Only in First File",
                        "in_file2_only": "Rows Only in Second File",
                        "column_differences": "Column Value Differences",
                        "missing_in_file1": "Missing in File 1",
                        "missing_in_file2": "Missing in File 2"
                    }[x],
                    key="compare_type"
                )
                
                if st.button("Compare Files", key="compare_btn"):
                    if not compare_columns and compare_type != "column_differences":
                        st.warning("Please select at least one common column for comparison.")
                    else:
                        if compare_type == "missing_in_file1":
                            result = df2.merge(df1, on=compare_columns, how='left', indicator=True)
                            missing = result[result['_merge'] == 'left_only']
                            missing_display = missing.drop(columns=['_merge']) if '_merge' in missing.columns else missing
                            update_session_state_values(
                                compare_result_df=None,
                                compare_result_message=None
                            )
                            st.write(f"Rows missing in File 1: {len(missing_display)}")
                            st.dataframe(missing_display, width=WIDTH_STRETCH)
                            excel_bytes = export_dataframe_to_excel(missing_display, sheet_name='Missing_in_File1', file_name=f"missing_in_file1_{file2}.xlsx")
                            if excel_bytes:
                                render_excel_download_controls(
                                    excel_bytes,
                                    f"missing_in_file1_{file2}.xlsx",
                                    "Download Missing in File 1 (Excel)",
                                    "download_missing_in_file1_excel"
                                )
                        elif compare_type == "missing_in_file2":
                            result = df1.merge(df2, on=compare_columns, how='left', indicator=True)
                            missing = result[result['_merge'] == 'left_only']
                            missing_display = missing.drop(columns=['_merge']) if '_merge' in missing.columns else missing
                            update_session_state_values(
                                compare_result_df=None,
                                compare_result_message=None
                            )
                            st.write(f"Rows missing in File 2: {len(missing_display)}")
                            st.dataframe(missing_display, width=WIDTH_STRETCH)
                            excel_bytes = export_dataframe_to_excel(missing_display, sheet_name='Missing_in_File2', file_name=f"missing_in_file2_{file1}.xlsx")
                            if excel_bytes:
                                render_excel_download_controls(
                                    excel_bytes,
                                    f"missing_in_file2_{file1}.xlsx",
                                    "Download Missing in File 2 (Excel)",
                                    "download_missing_in_file2_excel"
                                )
                        else:
                            result_df, message = enhanced_compare_dataframes(
                                df1, df2, compare_type, compare_columns
                            )
                            
                            if not result_df.empty:
                                set_current_df(result_df)
                                update_session_state_values(
                                    compare_result_df=result_df,
                                    compare_result_message=message
                                )
                            else:
                                update_session_state_values(
                                    compare_result_df=None,
                                    compare_result_message=None
                                )
                        
                        if st.session_state.compare_result_df is not None:
                            result_df = st.session_state.compare_result_df.copy()
                            
                            st.subheader("Comparison Results")
                            st.success(st.session_state.compare_result_message)
                            
                            col1, col2, col3, col4 = st.columns(4)
                            with col1:
                                st.metric("File 1 Rows", df1.shape[0])
                            with col2:
                                st.metric("File 2 Rows", df2.shape[0])
                            with col3:
                                st.metric("Result Rows", result_df.shape[0])
                            with col4:
                                st.metric("Common Columns", len(compare_columns))

                            result_df, selected_compare_output_columns = render_output_column_selector(
                                result_df,
                                "compare_output_editor"
                            )

                            if selected_compare_output_columns:
                                render_dataframe_preview_and_excel_download(
                                    result_df,
                                    "Comparison_Results",
                                    "comparison_results",
                                    "📥 Download Excel File",
                                    "download_compare_excel",
                                    download_subheader="📥 Download Comparison Results",
                                    generate_button_label="Export Comparison Results to Excel",
                                    generate_button_key="export_compare_results"
                                )
                            else:
                                st.warning("Select at least one output column.")
                            
                            with st.expander("Common Columns Details"):
                                st.write("**Common Columns:**", compare_columns)
        else:
            st.warning("Need at least 2 files for comparison")

    # Tab 4: Merge Files - ADDED Excel Download
    with tab4:
        st.header("🔄 File Merging")
        if len(st.session_state.df_list) >= 2:
            merge_subtab1, merge_subtab2 = st.tabs([
                "🧩 Master-Child Lookup",
                "🔗 Standard Merge"
            ])

            with merge_subtab1:
                st.subheader("Master to Child Column Lookup")
                st.caption("Use a key column from the child file to bring specific columns from the master file into the child file.")

                lookup_col1, lookup_col2 = st.columns(2)

                with lookup_col1:
                    master_file = st.selectbox(
                        "Master file",
                        [f['name'] for f in st.session_state.df_list],
                        key="lookup_master_file"
                    )
                    master_df = next(f['dataframe'] for f in st.session_state.df_list if f['name'] == master_file)
                    master_key_column = st.selectbox(
                        "Master key column",
                        list(master_df.columns),
                        key="lookup_master_key"
                    )

                with lookup_col2:
                    child_file = st.selectbox(
                        "Child file",
                        [f['name'] for f in st.session_state.df_list],
                        key="lookup_child_file"
                    )
                    child_df_lookup = next(f['dataframe'] for f in st.session_state.df_list if f['name'] == child_file)
                    child_key_column = st.selectbox(
                        "Child key column",
                        list(child_df_lookup.columns),
                        key="lookup_child_key"
                    )

                available_master_columns = [col for col in master_df.columns if col != master_key_column]
                columns_from_master = st.multiselect(
                    "Master columns to add into child file",
                    available_master_columns,
                    default=available_master_columns[:min(3, len(available_master_columns))],
                    key="lookup_master_columns"
                )

                if st.button("Add Master Columns to Child File", key="lookup_enrich_btn", type="primary"):
                    if master_file == child_file:
                        update_session_state_values(
                            lookup_result_df=None,
                            lookup_result_message=None,
                            lookup_result_matched_count=0,
                            lookup_result_unmatched_count=0
                        )
                        st.warning("Please select different files for master and child.")
                    else:
                        enriched_child_df, lookup_message, matched_count, unmatched_count = enrich_child_with_master_columns(
                            master_df,
                            child_df_lookup,
                            master_key_column,
                            child_key_column,
                            columns_from_master
                        )

                        if not enriched_child_df.empty:
                            set_current_df(enriched_child_df)
                            update_session_state_values(
                                lookup_result_df=enriched_child_df,
                                lookup_result_message=lookup_message,
                                lookup_result_matched_count=matched_count,
                                lookup_result_unmatched_count=unmatched_count
                            )
                        else:
                            update_session_state_values(
                                lookup_result_df=None,
                                lookup_result_message=None,
                                lookup_result_matched_count=0,
                                lookup_result_unmatched_count=0
                            )
                            st.warning(lookup_message)

                if st.session_state.lookup_result_df is not None:
                    enriched_child_df = st.session_state.lookup_result_df.copy()
                    st.success(st.session_state.lookup_result_message)

                    lookup_metric1, lookup_metric2, lookup_metric3 = st.columns(3)
                    with lookup_metric1:
                        st.metric("Child Rows", len(enriched_child_df))
                    with lookup_metric2:
                        st.metric("Matched Rows", st.session_state.lookup_result_matched_count)
                    with lookup_metric3:
                        st.metric("Unmatched Rows", st.session_state.lookup_result_unmatched_count)

                    enriched_child_df, selected_lookup_output_columns = render_output_column_selector(
                        enriched_child_df,
                        "lookup_output_editor"
                    )

                    if selected_lookup_output_columns:
                        render_dataframe_preview_and_excel_download(
                            enriched_child_df,
                            "Child_With_Master_Columns",
                            "child_with_master_columns",
                            "Download Enriched Child File (Excel)",
                            "download_lookup_excel"
                        )
                    else:
                        st.warning("Select at least one output column.")

            with merge_subtab2:
                st.subheader("Standard File Merge")

                col1, col2 = st.columns(2)
                
                with col1:
                    merge_file1 = st.selectbox("First file to merge", 
                                            [f['name'] for f in st.session_state.df_list], key="merge1")
                    df1_merge = next(f['dataframe'] for f in st.session_state.df_list if f['name'] == merge_file1)
                    st.write(f"**Shape:** {df1_merge.shape}")
                    st.write(f"**Rows:** {len(df1_merge)}")
                    st.write(f"**Columns:** {list(df1_merge.columns)}")
                
                with col2:
                    merge_file2 = st.selectbox("Second file to merge", 
                                            [f['name'] for f in st.session_state.df_list], key="merge2")
                    df2_merge = next(f['dataframe'] for f in st.session_state.df_list if f['name'] == merge_file2)
                    st.write(f"**Shape:** {df2_merge.shape}")
                    st.write(f"**Rows:** {len(df2_merge)}")
                    st.write(f"**Columns:** {list(df2_merge.columns)}")
                
                st.subheader("Merge Settings")
                merge_type = st.selectbox(
                    "Merge type",
                    ["inner", "outer", "left", "right", "concatenate"],
                    key="merge_type",
                    help="concatenate: সব রো যোগ করবে, অন্যান্য: common columns অনুযায়ী merge করবে"
                )
                
                if merge_type != "concatenate":
                    common_columns = list(set(df1_merge.columns) & set(df2_merge.columns))
                    if common_columns:
                        merge_on = st.multiselect("Merge on columns", common_columns, default=common_columns[:1], key="merge_on")
                        st.info(f"Common columns: {common_columns}")
                    else:
                        st.warning("No common columns found for merging")
                        merge_on = []
                else:
                    merge_on = []
                    st.info("Concatenate selected: সমস্ত রো একসাথে যোগ হবে")
                
                if st.button("Merge Files", key="merge_btn", type="primary"):
                    try:
                        if merge_type == "concatenate":
                            merged_df = enhanced_concatenate(df1_merge, df2_merge)
                            st.success(f"✅ Files concatenated successfully! Total rows: {len(merged_df)}")
                        else:
                            if merge_on:
                                merged_df = pd.merge(df1_merge, df2_merge, 
                                                on=merge_on, 
                                                how=merge_type,
                                                suffixes=('_file1', '_file2'))
                                st.success(f"✅ Files merged using {merge_type} join on {merge_on}")
                            else:
                                st.error("Please select columns to merge on")
                                merged_df = pd.DataFrame()
                        
                        if not merged_df.empty:
                            set_current_df(merged_df)
                            update_session_state_values(merge_result_df=merged_df)
                        else:
                            update_session_state_values(merge_result_df=None)
                    
                    except Exception as e:
                        update_session_state_values(merge_result_df=None)
                        st.error(f"Merge error: {str(e)}")
                        st.info("Tip: Ensure both files have compatible data types in common columns")

                if st.session_state.merge_result_df is not None:
                    merged_df = st.session_state.merge_result_df.copy()
                    st.success(f"Merge successful! Result: {merged_df.shape[0]} rows × {merged_df.shape[1]} columns")
                    
                    col1, col2, col3, col4 = st.columns(4)
                    with col1:
                        st.metric("File 1 Rows", len(df1_merge))
                    with col2:
                        st.metric("File 2 Rows", len(df2_merge))
                    with col3:
                        st.metric("Merged Rows", len(merged_df))
                    with col4:
                        st.metric("Merged Columns", len(merged_df.columns))

                    merged_df, selected_merge_output_columns = render_output_column_selector(
                        merged_df,
                        "merge_output_editor"
                    )

                    if selected_merge_output_columns:
                        render_dataframe_preview_and_excel_download(
                            merged_df,
                            "Merged_Data",
                            "merged_data",
                            "📥 Download Excel File",
                            "download_merged_excel",
                            preview_subheader="Merged Data Preview",
                            download_subheader="📥 Download Merged Data"
                        )
                    else:
                        st.warning("Select at least one output column.")
                    
                    with st.expander("Column Mapping Information"):
                        st.write("**Original File 1 Columns:**", list(df1_merge.columns))
                        st.write("**Original File 2 Columns:**", list(df2_merge.columns))
                        st.write("**Merged Columns:**", list(merged_df.columns))
                        
                        if merge_type != "concatenate":
                            common_cols = set(df1_merge.columns) & set(df2_merge.columns)
                            if common_cols:
                                st.write("**Common Columns (used for merge):**", list(common_cols))
                            unique_cols = (set(df1_merge.columns) | set(df2_merge.columns)) - common_cols
                            if unique_cols:
                                st.write("**Unique Columns:**", list(unique_cols))
        else:
            st.warning("Need at least 2 files for merging")

    # Tab 5: Combine Files - FIXED Download Button
    with tab5:
        st.header("📂 Combine Multiple Files")
        
        if len(st.session_state.df_list) >= 2:
            st.info("Combine multiple Excel files with the same format into one dataset")
            
            # File selection for combining
            selected_files = st.multiselect(
                "Select files to combine",
                [f['name'] for f in st.session_state.df_list],
                default=[f['name'] for f in st.session_state.df_list[:2]],
                key="combine_files"
            )
            
            if selected_files:
                # Show file previews
                st.subheader("Selected Files Preview")
                cols = st.columns(len(selected_files))
                for i, filename in enumerate(selected_files):
                    with cols[i]:
                        df = next(f['dataframe'] for f in st.session_state.df_list if f['name'] == filename)
                        st.write(f"**{filename}**")
                        st.write(f"Rows: {df.shape[0]}")
                        st.write(f"Columns: {df.shape[1]}")
                
                if st.button("Combine Selected Files", key="combine_btn"):
                    file_list = [f for f in st.session_state.df_list if f['name'] in selected_files]
                    combined_df = combine_excel_files(file_list)
                    
                    if not combined_df.empty:
                        set_current_df(combined_df)
                        update_session_state_values(
                            combine_result_df=combined_df,
                            combine_export_data=None,
                            combine_export_filename=None
                        )
                    else:
                        update_session_state_values(
                            combine_result_df=None,
                            combine_export_data=None,
                            combine_export_filename=None
                        )
                        st.error("Failed to combine files")

                if st.session_state.combine_result_df is not None:
                    combined_df = st.session_state.combine_result_df.copy()
                    st.success(f"✅ {len(selected_files)} files combined successfully!")
                    st.write(f"**Combined Dataset:** {combined_df.shape[0]} rows × {combined_df.shape[1]} columns")

                    combined_df, selected_combine_output_columns = render_output_column_selector(
                        combined_df,
                        "combine_output_editor"
                    )

                    if selected_combine_output_columns:
                        combined_preview_df = prepare_dataframe_for_streamlit_display(
                            combined_df.head(st.session_state.page_size)
                        )
                        st.dataframe(combined_preview_df, width=WIDTH_STRETCH)
                        st.subheader("📥 Download Combined Data")

                        if st.button("Generate Combined Excel File", key="generate_combined_excel"):
                            timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
                            export_file_name = f"combined_data_{timestamp}.xlsx"
                            export_data = export_dataframe_to_excel(
                                combined_df,
                                sheet_name="Combined_Data",
                                file_name=export_file_name
                            )

                            if export_data:
                                update_session_state_values(
                                    combine_export_data=export_data,
                                    combine_export_filename=export_file_name
                                )

                        if st.session_state.combine_export_data:
                            st.success("✅ Combined Excel file generated successfully.")
                            render_excel_download_controls(
                                st.session_state.combine_export_data,
                                st.session_state.combine_export_filename or "combined_data.xlsx",
                                "📥 Download Excel File",
                                "download_combined_excel"
                            )
                    else:
                        update_session_state_values(
                            combine_export_data=None,
                            combine_export_filename=None
                        )
                        st.warning("Select at least one output column.")
            else:
                st.warning("Please select at least 2 files to combine")
        else:
            st.warning("Need at least 2 files to combine")

    # Tab 6: BDT Format - Fixed version with separate key
    with tab6:
        st.header("💰 BDT Currency Formatting")
        
        if st.session_state.current_df is not None:
            df = st.session_state.current_df
            
            st.subheader("Currency Format Selection")
            numeric_columns = df.select_dtypes(include=[np.number]).columns.tolist()
            
            if numeric_columns:
                col1, col2 = st.columns(2)
                
                with col1:
                    currency_column = st.selectbox("Select column for currency format", numeric_columns, key="bdt_col")
                    format_type = st.selectbox("Format type", 
                        ["Auto (Taka/Lakh/Crore)", "Taka only", "Lakh", "Crore", "International (B/M)"], 
                        key="format_type"
                    )
                    format_type_map = {
                        "Auto (Taka/Lakh/Crore)": "auto",
                        "Taka only": "taka_only",
                        "Lakh": "lakh",
                        "Crore": "crore",
                        "International (B/M)": "international"
                    }
                    selected_format = format_type_map[format_type]
                    
                    # Show Currency Symbol Checkbox - FIXED VERSION
                    show_symbol_bdt = st.checkbox(
                        "Show Currency Symbol (৳)",
                        value=st.session_state.show_currency_symbol,
                        key="show_symbol_bdt_unique",  # Changed to unique key
                        help="Toggle currency symbol display in formatted values"
                    )
                    # Update session state only when checkbox changes
                    if show_symbol_bdt != st.session_state.show_currency_symbol:
                        st.session_state.show_currency_symbol = show_symbol_bdt
                        st.rerun()  # Force rerun to update state
                
                with col2:
                    new_column_name = st.text_input("New column name", value=f"{currency_column}_BDT", key="bdt_new_col")
                    display_mode = st.radio(
                        "Display Mode",
                        ["Header (Units in column headers)", "Cell (Units in each cell)"],
                        key="bdt_display_mode",
                        help="Header: Units shown in column headers. Cell: Units shown in each cell."
                    )
                    display_mode_value = "header" if "Header" in display_mode else "cell"
                    
                    # Additional formatting options
                    st.subheader("Additional Formatting")
                    decimal_digits_bdt = st.slider(
                        "Decimal Digits", 
                        min_value=0, 
                        max_value=6, 
                        value=st.session_state.decimal_digits,
                        key="decimal_digits_bdt_unique"  # Unique key
                    )
                    # Update session state only when slider changes
                    if decimal_digits_bdt != st.session_state.decimal_digits:
                        st.session_state.decimal_digits = decimal_digits_bdt
                        st.rerun()
                    
                    digit_grouping_bdt = st.checkbox(
                        "Digit Grouping (Comma Separated)",
                        value=st.session_state.digit_grouping,
                        key="digit_grouping_bdt_unique"  # Unique key
                    )
                    # Update session state only when checkbox changes
                    if digit_grouping_bdt != st.session_state.digit_grouping:
                        st.session_state.digit_grouping = digit_grouping_bdt
                        st.rerun()
                
                # Preview
                st.subheader("Format Preview")
                preview_data = df[[currency_column]].head(10).copy()
                
                if display_mode_value == "header":
                    # Show with units in header
                    max_val = preview_data[currency_column].max()
                    suffix = get_currency_header_suffix(selected_format, max_val)
                    preview_data.rename(columns={currency_column: f"{currency_column}{suffix}"}, inplace=True)
                    preview_data[f"{currency_column}{suffix}"] = preview_data[f"{currency_column}{suffix}"].apply(
                        lambda x: format_bdt_currency(
                            x, 
                            format_type=selected_format,
                            display_mode='header'
                        ) if pd.notna(x) else x
                    )
                else:
                    # Show with units in cells
                    preview_data['Formatted'] = preview_data[currency_column].apply(
                        lambda x: format_bdt_currency(
                            x, 
                            show_symbol=st.session_state.show_currency_symbol,
                            format_type=selected_format, 
                            decimal_digits=st.session_state.decimal_digits,
                            digit_grouping=st.session_state.digit_grouping,
                            display_mode='cell'
                        )
                    )
                
                st.dataframe(preview_data, width=WIDTH_STRETCH)
                
                # Show current symbol status
                symbol_status = "Enabled" if st.session_state.show_currency_symbol else "Disabled"
                st.info(f"**Current Currency Symbol:** {symbol_status}")
                
                # Apply formatting
                if st.button("Apply BDT Format", key="apply_bdt_unique"):
                    if display_mode_value == "header":
                        # Apply formatting without units in cells
                        df[new_column_name] = df[currency_column].apply(
                            lambda x: format_bdt_currency(
                                x, 
                                format_type=selected_format,
                                display_mode='header'
                            ) if pd.notna(x) else x
                        )
                    else:
                        # Apply formatting with units in cells
                        df[new_column_name] = df[currency_column].apply(
                            lambda x: format_bdt_currency(
                                x, 
                                show_symbol=st.session_state.show_currency_symbol,
                                format_type=selected_format, 
                                decimal_digits=st.session_state.decimal_digits,
                                digit_grouping=st.session_state.digit_grouping,
                                display_mode='cell'
                            )
                        )
                    
                    set_current_df(df)
                    st.success("BDT format applied successfully!")
                    st.rerun()
            else:
                st.warning("No numeric columns found for currency formatting")
        else:
            st.info("Please load data first")

    # Tab 7: Enhanced Visualization
    with tab7:
        st.header("📊 Enhanced Visualization")
        
        if st.session_state.current_df is not None:
            df = st.session_state.current_df
            
            # Visualization settings
            col1, col2 = st.columns(2)
            
            with col1:
                chart_type = st.selectbox("Chart Type", 
                    ["Bar Chart", "Line Chart", "Scatter Plot", "Histogram", "Box Plot", "Pie Chart"], 
                    key="chart_type_enhanced"
                )
                
                # Currency formatting options for charts
                st.subheader("Chart Formatting")
                apply_currency_format = st.checkbox(
                    "Apply Currency Formatting to Charts",
                    value=True,
                    help="Apply currency symbol and lakh/crore formatting to chart axes",
                    key="apply_currency_chart"
                )
                
                chart_title = st.text_input(
                    "Custom Chart Title",
                    placeholder="Enter custom title for chart...",
                    key="chart_title_custom"
                )
            
            with col2:
                numeric_cols = df.select_dtypes(include=np.number).columns
                categorical_cols = df.select_dtypes(include=['object', 'category']).columns
                
                if chart_type in ["Bar Chart", "Line Chart", "Scatter Plot", "Box Plot"]:
                    x_col = st.selectbox("X-axis", df.columns, key="x_axis_enhanced")
                    if len(numeric_cols) > 0:
                        y_col = st.selectbox("Y-axis", numeric_cols, key="y_axis_enhanced")
                    else:
                        st.warning("No numeric columns for Y-axis")
                        y_col = None
                
                elif chart_type == "Histogram":
                    if len(numeric_cols) > 0:
                        hist_col = st.selectbox("Select column", numeric_cols, key="hist_col_enhanced")
                    else:
                        st.warning("No numeric columns for histogram")
                        hist_col = None
                
                elif chart_type == "Pie Chart":
                    if len(categorical_cols) > 0:
                        pie_col = st.selectbox("Category Column", categorical_cols, key="pie_col_enhanced")
                        if len(numeric_cols) > 0:
                            value_col = st.selectbox("Value Column", numeric_cols, key="value_col_enhanced")
                        else:
                            st.warning("No numeric columns for values")
                            value_col = None
                    else:
                        st.warning("No categorical columns for pie chart")
                        pie_col = None
            
            # Generate chart
            if st.button("Generate Chart", key="generate_chart_enhanced"):
                try:
                    if chart_type in ["Bar Chart", "Line Chart", "Scatter Plot", "Box Plot"] and y_col:
                        if apply_currency_format:
                            fig = create_currency_chart(df, x_col, y_col, chart_type, chart_title)
                        else:
                            # Create chart without currency formatting
                            if chart_type == "Bar Chart":
                                fig = px.bar(df, x=x_col, y=y_col, title=chart_title or f"{y_col} by {x_col}")
                            elif chart_type == "Line Chart":
                                fig = px.line(df, x=x_col, y=y_col, title=chart_title or f"{y_col} by {x_col}")
                            elif chart_type == "Scatter Plot":
                                fig = px.scatter(df, x=x_col, y=y_col, title=chart_title or f"{y_col} vs {x_col}")
                            elif chart_type == "Box Plot":
                                fig = px.box(df, x=x_col, y=y_col, title=chart_title or f"Box Plot of {y_col} by {x_col}")
                        
                        if fig:
                            render_plotly_chart(fig)
                            
                            # Show data summary with proper formatting
                            st.subheader("Data Summary")
                            col1, col2, col3, col4 = st.columns(4)
                            with col1:
                                st.metric("Total Points", len(df))
                            with col2:
                                avg_val = df[y_col].mean()
                                if apply_currency_format:
                                    formatted_avg = format_bdt_currency(avg_val, display_mode='header')
                                else:
                                    formatted_avg = f"{avg_val:.{st.session_state.decimal_digits}f}"
                                st.metric(f"Avg {y_col}", formatted_avg)
                            with col3:
                                max_val = df[y_col].max()
                                if apply_currency_format:
                                    formatted_max = format_bdt_currency(max_val, display_mode='header')
                                else:
                                    formatted_max = f"{max_val:.{st.session_state.decimal_digits}f}"
                                st.metric(f"Max {y_col}", formatted_max)
                            with col4:
                                min_val = df[y_col].min()
                                if apply_currency_format:
                                    formatted_min = format_bdt_currency(min_val, display_mode='header')
                                else:
                                    formatted_min = f"{min_val:.{st.session_state.decimal_digits}f}"
                                st.metric(f"Min {y_col}", formatted_min)
                    
                    elif chart_type == "Histogram" and hist_col:
                        fig = px.histogram(df, x=hist_col, title=chart_title or f"Distribution of {hist_col}")
                        if apply_currency_format and pd.api.types.is_numeric_dtype(df[hist_col]):
                            # Apply similar formatting to histogram
                            max_val = df[hist_col].max()
                            format_type = st.session_state.currency_format
                            
                            if format_type == 'auto':
                                if max_val >= 10000000:
                                    fig.update_traces(x=[val/10000000 for val in df[hist_col]])
                                    fig.update_layout(
                                        xaxis=dict(
                                            tickformat=f',.{st.session_state.decimal_digits}f',
                                            tickprefix='৳ ' if st.session_state.show_currency_symbol else '',
                                            title=f"{hist_col} (Crore)"
                                        )
                                    )
                                elif max_val >= 100000:
                                    fig.update_traces(x=[val/100000 for val in df[hist_col]])
                                    fig.update_layout(
                                        xaxis=dict(
                                            tickformat=f',.{st.session_state.decimal_digits}f',
                                            tickprefix='৳ ' if st.session_state.show_currency_symbol else '',
                                            title=f"{hist_col} (Lakh)"
                                        )
                                    )
                                else:
                                    fig.update_layout(
                                        xaxis=dict(
                                            tickformat=',' if st.session_state.digit_grouping else '',
                                            tickprefix='৳ ' if st.session_state.show_currency_symbol else '',
                                            title=f"{hist_col} (Taka)"
                                        )
                                    )
                        render_plotly_chart(fig)
                    
                    elif chart_type == "Pie Chart" and pie_col and value_col:
                        # Aggregate data for pie chart
                        pie_data = df.groupby(pie_col)[value_col].sum().reset_index()
                        fig = px.pie(pie_data, names=pie_col, values=value_col, 
                                   title=chart_title or f"Distribution of {value_col} by {pie_col}")
                        
                        # Show formatted values in tooltip if currency formatting is enabled
                        if apply_currency_format:
                            pie_data['formatted'] = pie_data[value_col].apply(
                                lambda x: format_bdt_currency(x, display_mode='header')
                            )
                            # Update hovertemplate to show formatted values
                            fig.update_traces(
                                hovertemplate='<b>%{label}</b><br>' +
                                            f'{value_col}: %{{customdata}}<br>' +
                                            'Percentage: %{percent}',
                                customdata=pie_data['formatted']
                            )
                        
                        render_plotly_chart(fig)
                        
                        # Show formatted values in table
                        st.subheader("Formatted Values")
                        if apply_currency_format:
                            max_val = pie_data[value_col].max()
                            suffix = get_currency_header_suffix(st.session_state.currency_format, max_val)
                            pie_data.rename(columns={value_col: f"{value_col}{suffix}"}, inplace=True)
                            pie_data[f"{value_col}{suffix}"] = pie_data[f"{value_col}{suffix}"].apply(
                                lambda x: format_bdt_currency(x, display_mode='header')
                            )
                        else:
                            pie_data['formatted'] = pie_data[value_col].apply(lambda x: f"{x:,.{st.session_state.decimal_digits}f}")
                        
                        st.dataframe(pie_data, width=WIDTH_STRETCH)
                
                except Exception as e:
                    st.error(f"Chart generation error: {str(e)}")
        else:
            st.info("Please load data first in File Management tab")

    # Tab 8: FIXED Group Analysis with Working Export
    with tab8:
        st.header("📈 Advanced Group Analysis")
        
        has_current_dataset = st.session_state.current_df is not None
        has_loaded_files = len(st.session_state.df_list) > 0
        has_multiple_files = len(st.session_state.df_list) >= 2

        if has_current_dataset or has_multiple_files:
            source_options = []
            if has_current_dataset:
                source_options.append("Current dataset")
            if has_multiple_files:
                source_options.append("Selected files")

            source_mode = st.radio(
                "Analysis data source",
                source_options,
                horizontal=True,
                key="group_analysis_source_mode"
            )

            selected_group_files = []
            if source_mode == "Selected files":
                selected_group_files = st.multiselect(
                    "Select two or more files for group analysis",
                    [f['name'] for f in st.session_state.df_list],
                    default=[f['name'] for f in st.session_state.df_list[:2]],
                    key="group_analysis_files"
                )

                if len(selected_group_files) < 2:
                    st.warning("Please select at least 2 files for combined group analysis")
                    df = pd.DataFrame()
                else:
                    df = get_group_analysis_dataframe(source_mode, selected_group_files)
                    if not df.empty:
                        st.success(
                            f"Combined {len(selected_group_files)} files for analysis: "
                            f"{df.shape[0]} rows x {df.shape[1]} columns"
                        )
                        st.caption("Tip: Group by `source_file` to compare one file against another.")
            else:
                df = get_group_analysis_dataframe(source_mode)

            if not df.empty:
                st.info("Group by one column and analyze multiple columns with various aggregations")
                
                col1, col2, col3 = st.columns(3)
                
                with col1:
                    group_column = st.selectbox("Group by Column", df.columns, key="group_col_analysis")
                
                with col2:
                    # Allow multiple columns for aggregation
                    agg_columns = st.multiselect(
                        "Analyze Columns", 
                        df.select_dtypes(include=np.number).columns,
                        key="agg_cols_analysis"
                    )
                
                with col3:
                    # Allow multiple aggregation functions
                    agg_functions = st.multiselect(
                        "Aggregation Functions", 
                        ["count", "sum", "mean", "median", "min", "max", "std"],
                        default=["sum", "count"],
                        key="agg_funcs_analysis"
                    )
                
                # Currency formatting options for group analysis
                st.subheader("Currency Formatting Options")
                col_format1, col_format2 = st.columns(2)
                
                with col_format1:
                    apply_currency_format = st.checkbox(
                        "Apply Currency Formatting to Results",
                        value=True,
                        help="Apply BDT currency formatting to numeric results",
                        key="apply_currency_group_analysis"
                    )
                
                with col_format2:
                    if apply_currency_format:
                        format_columns = st.multiselect(
                            "Select columns to format as currency",
                            agg_columns if agg_columns else [],
                            default=agg_columns,
                            help="Select which numeric columns should be formatted as currency",
                            key="currency_cols_group_analysis"
                        )
                    else:
                        format_columns = []
                
                # Export Options
                st.subheader("Export Options")
                create_individual_sheets = st.checkbox(
                    "Create Individual Sheets for Each Group",
                    value=False,
                    help="Create separate Excel sheets for each group value",
                    key="individual_sheets_group_analysis"
                )
        
            if not df.empty and st.button("Perform Group Analysis", key="group_analysis_btn_main"):
                if not agg_columns:
                    st.warning("Please select at least one column to analyze")
                elif not agg_functions:
                    st.warning("Please select at least one aggregation function")
                else:
                    result = groupby_aggregation(df, group_column, agg_columns, agg_functions)
                    
                    if not result.empty:
                        st.session_state.group_analysis_results = result
                        
                        st.subheader("Group Analysis Results")
                        
                        # Display results based on currency display mode
                        result_df = result
                        result_currency_columns = [
                            col for col in result_df.columns
                            if any(col.endswith(f"_{base_col}") for base_col in format_columns)
                        ]
                        
                        if apply_currency_format and result_currency_columns:
                            if st.session_state.currency_display_mode == 'header':
                                # Format with units in headers
                                display_df = format_results_with_header_units(
                                    result_df,
                                    group_column,
                                    result_currency_columns
                                )
                                st.dataframe(display_df, width=WIDTH_STRETCH)
                            else:
                                # Format with units in cells (traditional way)
                                display_df = result_df.copy()
                                for col in result_currency_columns:
                                    if col in display_df.columns:
                                        display_df[f"{col}_formatted"] = display_df[col].apply(
                                            lambda x: format_bdt_currency(x, display_mode='cell')
                                        )
                                # Show both original and formatted columns
                                display_columns = [group_column]
                                for col in display_df.columns:
                                    if col != group_column:
                                        if col.endswith('_formatted'):
                                            display_columns.append(col)
                                        elif not any(c.endswith('_formatted') for c in display_df.columns if c.startswith(col)):
                                            display_columns.append(col)
                                st.dataframe(display_df[display_columns], width=WIDTH_STRETCH)
                        else:
                            # Show raw results without formatting
                            st.dataframe(result_df, width=WIDTH_STRETCH)
                        
                        # FIXED: Export functionality for Group Analysis
                        st.subheader("💾 Export Results")
                        
                        # Generate export data immediately when analysis is done
                        with st.spinner("Generating Excel file..."):
                            export_data = export_group_analysis_results(
                                result_df, 
                                group_column,
                                f"group_analysis_{datetime.now().strftime('%Y%m%d_%H%M%S')}",
                                create_individual_sheets,
                                df  # Pass original dataframe for individual sheets
                            )
                            
                            if export_data:
                                st.session_state.export_data_group_analysis = export_data
                                st.session_state.export_filename_group_analysis = f"group_analysis_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
                                st.success("✅ Excel file generated successfully! Click the download button below.")
                            else:
                                st.error("❌ Failed to generate export file")
                        
                        # Show download button if export data exists
                        if st.session_state.export_data_group_analysis:
                            st.download_button(
                                label="📥 Download Group Analysis Excel",
                                data=st.session_state.export_data_group_analysis,
                                file_name=st.session_state.export_filename_group_analysis,
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                key="download_group_analysis_fixed"
                            )
                        
                        # Show current currency settings
                        st.info(f"""
                        **Current Currency Settings:**
                        - Format: {st.session_state.currency_format}
                        - Display: {'Header' if st.session_state.currency_display_mode == 'header' else 'Cell'}
                        - Symbol: {'৳' if st.session_state.show_currency_symbol else 'None'}
                        - Decimals: {st.session_state.decimal_digits}
                        - Grouping: {'Enabled' if st.session_state.digit_grouping else 'Disabled'}
                        """)
                    else:
                        st.warning("No results found for the selected group analysis")
        elif has_loaded_files:
            st.info("Please choose a file from File Management to use it as the current dataset.")
        else:
            st.info("Please load data first")

    # Tab 9: FIXED Group by Filter with Working Export
    with tab9:
        st.header("🎯 Group by Filter Analysis")
        
        if st.session_state.current_df is not None:
            df = st.session_state.current_df
            
            st.info("""
            **Group by Filter Feature**: 
            - Group by one column (e.g., Circle)
            - Apply filter criteria on another column  
            - Aggregate on a numeric column (e.g., Closing Balance)
            - Support for range grouping and all logical operators
            """)
            
            # Configuration with UNIQUE KEYS
            col1, col2 = st.columns(2)
            
            with col1:
                st.subheader("Group Configuration")
                
                group_column = st.selectbox(
                    "Group by Column",
                    df.columns,
                    help="Select column to group data by (e.g., Circle, Division)",
                    key="group_filter_col_main"
                )
                
                agg_column = st.selectbox(
                    "Aggregation Column",
                    df.select_dtypes(include=np.number).columns,
                    help="Select numeric column for aggregation (e.g., Closing Balance)",
                    key="agg_filter_col_main"
                )
                
                agg_function = st.selectbox(
                    "Aggregation Function",
                    ["count", "sum", "mean", "median", "min", "max", "std"],
                    key="agg_filter_func_main"
                )
            
            with col2:
                st.subheader("Filter Configuration")
                
                filter_column = st.selectbox(
                    "Filter Column",
                    df.columns,
                    help="Select column to apply filter criteria",
                    key="filter_col_group_main"
                )
                
                filter_operator = st.selectbox(
                    "Filter Operator",
                    ["equals", "not_equals", "greater_than", "less_than", 
                     "greater_equal", "less_equal", "contains", "not_contains",
                     "starts_with", "ends_with", "between", "in_list", "top_n", "bottom_n"],
                    key="filter_operator_group_main"
                )
                
                # Filter value input based on operator - FIXED with proper state management
                filter_value = None
                
                if filter_operator in ["greater_than", "less_than", "greater_equal", "less_equal"]:
                    if pd.api.types.is_numeric_dtype(df[filter_column]):
                        filter_value = st.number_input("Filter Value", value=0.0, key="filter_value_group_main")
                    else:
                        st.warning("This operator requires numeric column")
                
                elif filter_operator in ["equals", "not_equals", "contains", "not_contains", "starts_with", "ends_with"]:
                    filter_value = st.text_input("Filter Value", key="filter_text_group_main")
                
                elif filter_operator in ["top_n", "bottom_n"]:
                    filter_value = st.number_input("N Value", min_value=1, max_value=100, value=10, key="n_value_group_main")
                
                elif filter_operator == "between":
                    if pd.api.types.is_numeric_dtype(df[filter_column]):
                        col_a, col_b = st.columns(2)
                        with col_a:
                            min_val = st.number_input("Min Value", value=float(df[filter_column].min()), key="min_val_group_main")
                        with col_b:
                            max_val = st.number_input("Max Value", value=float(df[filter_column].max()), key="max_val_group_main")
                        filter_value = [min_val, max_val]
                    else:
                        st.warning("Between operator requires numeric column")
                
                elif filter_operator == "in_list":
                    unique_vals = df[filter_column].unique()
                    filter_value = st.multiselect("Select Values", unique_vals, key="multiselect_group_main")
            
            # Range Grouping Section
            st.subheader("Range Grouping (Optional)")
            enable_range_grouping = st.checkbox(
                "Enable Range Grouping on Aggregation Column",
                False,
                help="Create custom ranges for the aggregation column",
                key="enable_range_main"
            )
            
            group_ranges = None
            if enable_range_grouping:
                st.write("Define ranges for aggregation column (e.g., 0-1000, 1000-5000, etc.)")
                
                num_ranges = st.number_input("Number of Ranges", min_value=1, max_value=10, value=3, key="num_ranges_main")
                group_ranges = []
                
                for i in range(num_ranges):
                    col_a, col_b = st.columns(2)
                    with col_a:
                        range_min = st.number_input(f"Range {i+1} Min", value=float(i * 1000), key=f"range_min_main_{i}")
                    with col_b:
                        range_max = st.number_input(f"Range {i+1} Max", value=float((i + 1) * 1000), key=f"range_max_main_{i}")
                    group_ranges.append([range_min, range_max])
            
            # Currency Formatting Options
            st.subheader("Currency Formatting")
            apply_currency_format_filter = st.checkbox(
                "Apply Currency Formatting to Results",
                value=True,
                help="Apply BDT currency formatting to results",
                key="apply_currency_filter_main"
            )
            
            # Export Options
            st.subheader("Export Options")
            create_individual_sheets_filter = st.checkbox(
                "Create Individual Sheets for Each Group",
                value=False,
                help="Create separate Excel sheets for each group value",
                key="individual_sheets_filter_main"
            )
            
            # Execute Analysis
            if st.button("🚀 Run Group Filter Analysis", type="primary", key="run_group_filter_main"):
                if filter_value is not None:
                    with st.spinner("Performing group filter analysis..."):
                        results = group_by_filter_analysis(
                            df=df,
                            group_column=group_column,
                            filter_column=filter_column,
                            filter_operator=filter_operator,
                            filter_value=filter_value,
                            agg_column=agg_column,
                            agg_function=agg_function,
                            group_ranges=group_ranges if enable_range_grouping else None
                        )
                        
                        if not results.empty:
                            st.session_state.group_filter_results = results
                            
                            st.subheader("📊 Group Filter Results")
                            
                            # Display results with enhanced formatting
                            if apply_currency_format_filter:
                                if st.session_state.currency_display_mode == 'header':
                                    # Format with units in headers
                                    display_results = format_results_with_header_units(results, group_column)
                                    st.dataframe(display_results, width=WIDTH_STRETCH)
                                else:
                                    # Format with units in cells
                                    display_results = results.copy()
                                    if agg_function != 'count':
                                        display_results['formatted'] = display_results[agg_function].apply(
                                            lambda x: format_bdt_currency(x, display_mode='cell')
                                        )
                                    st.dataframe(display_results, width=WIDTH_STRETCH)
                            else:
                                st.dataframe(results, width=WIDTH_STRETCH)
                            
                            # FIXED: Export options for Group Filter
                            st.subheader("💾 Export Results")
                            
                            # Generate export data immediately when analysis is done
                            with st.spinner("Generating Excel file..."):
                                export_data = export_group_filter_enhanced(
                                    results,
                                    group_column,
                                    f"group_filter_analysis_{datetime.now().strftime('%Y%m%d_%H%M%S')}",
                                    create_individual_sheets_filter,
                                    df  # Pass original dataframe for individual sheets
                                )
                                
                                if export_data:
                                    st.session_state.export_data_group_filter = export_data
                                    st.session_state.export_filename_group_filter = f"group_filter_analysis_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
                                    st.success("✅ Excel file generated successfully! Click the download button below.")
                                else:
                                    st.error("❌ Failed to generate export file")
                            
                            # Show download button if export data exists
                            if st.session_state.export_data_group_filter:
                                st.download_button(
                                    label="📥 Download Group Filter Excel",
                                    data=st.session_state.export_data_group_filter,
                                    file_name=st.session_state.export_filename_group_filter,
                                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                    key="download_group_filter_fixed"
                                )
                        else:
                            st.warning("No results found for the specified criteria")
                else:
                    st.warning("Please provide a valid filter value")
        else:
            st.info("Please load data first")

    # Tab 10: String Aggregation
    with tab10:
        st.header("🔗 Group By & String Aggregation")
        
        if st.session_state.current_df is not None:
            df = st.session_state.current_df
            
            st.info("""
            **Group By + String Aggregation Feature**: 
            - Group by one column (e.g., Department, Category)
            - Apply filter criteria on another column (optional)
            - Concatenate data from another column using a custom delimiter (e.g., Name, ID)
            """)
            
            col1, col2 = st.columns(2)
            
            with col1:
                st.subheader("Group & Target Configuration")
                
                group_column = st.selectbox(
                    "Group by Column",
                    df.columns,
                    help="Select column to group data by",
                    key="string_agg_group_col"
                )
                
                target_columns = st.multiselect(
                    "Target Columns to Aggregate",
                    df.columns,
                    default=[df.columns[0]] if len(df.columns) > 0 else [],
                    help="Select one or more columns whose values will be joined together",
                    key="string_agg_target_cols"
                )
                
                delimiter = st.text_input(
                    "Delimiter / Separator",
                    value=", ",
                    help="Characters used to separate the values (e.g., ', ', '; ', '|', '\\n')",
                    key="string_agg_delimiter"
                )
                
                agg_mode = st.radio(
                    "Aggregation Mode",
                    ["Separate Columns", "Single Combined List"],
                    help="Separate Columns aggregates each target column individually. Single Combined List merges them into a single list.",
                    key="string_agg_mode"
                )
                
                prefixes = {}
                suffixes = {}
                combine_sequence = "Row-by-Row"
                enable_nested_agg = False
                nested_value_col = None
                nested_group_col = None
                nested_val_prefix = ""
                nested_val_suffix = ""
                nested_grp_prefix = ""
                nested_grp_suffix = ""
                
                if agg_mode == "Separate Columns":
                    output_prefix = st.text_input(
                        "Aggregated Column Output Name Prefix",
                        value="List_of_",
                        help="Prefix for the resulting aggregated string columns (e.g., 'List_of_')",
                        key="string_agg_output_prefix"
                    )
                else:  # Single Combined List
                    custom_output_name = st.text_input(
                        "Combined Column Output Name",
                        value="Combined_List",
                        help="Name for the resulting aggregated string column",
                        key="string_agg_output_name_single"
                    )
                    
                    enable_nested_agg = st.checkbox(
                        "Group Values by a Secondary Column (Nested Aggregation)",
                        value=False,
                        help="Groups primary values by a secondary column (e.g. lists Reg Nos grouped by Date, showing date at the end of each date's Reg Nos)",
                        key="string_agg_enable_nested"
                    )
                    
                    if enable_nested_agg:
                        nested_val_col1, nested_val_col2 = st.columns(2)
                        with nested_val_col1:
                            nested_value_col = st.selectbox(
                                "Primary Value Column (e.g., Reg No)",
                                df.columns,
                                index=0 if len(df.columns) > 0 else None,
                                key="string_agg_nested_val_col"
                            )
                            nested_val_prefix = st.text_input(
                                "Primary Value Prefix",
                                value="C-",
                                key="string_agg_nested_val_prefix"
                            )
                            nested_val_suffix = st.text_input(
                                "Primary Value Suffix",
                                value="",
                                key="string_agg_nested_val_suffix"
                            )
                        with nested_val_col2:
                            nested_group_col = st.selectbox(
                                "Secondary Group Column (e.g., Date)",
                                df.columns,
                                index=1 if len(df.columns) > 1 else 0,
                                key="string_agg_nested_grp_col"
                            )
                            nested_grp_prefix = st.text_input(
                                "Secondary Value Prefix",
                                value="dt-",
                                key="string_agg_nested_grp_prefix"
                            )
                            nested_grp_suffix = st.text_input(
                                "Secondary Value Suffix",
                                value="",
                                key="string_agg_nested_grp_suffix"
                            )
                    else:
                        combine_sequence = st.selectbox(
                            "Combine Values Sequence",
                            ["Row-by-Row", "Column-by-Column"],
                            help="Row-by-Row keeps values from the same row together. Column-by-Column aggregates column-wise.",
                            key="string_agg_combine_sequence"
                        )
                        
                        st.markdown("**Configure Column Formatting (Optional)**")
                        for col in target_columns:
                            st.caption(f"Formatting for: **{col}**")
                            p_col1, p_col2 = st.columns(2)
                            with p_col1:
                                prefixes[col] = st.text_input(f"Prefix for '{col}'", value="", key=f"prefix_{col}")
                            with p_col2:
                                suffixes[col] = st.text_input(f"Suffix for '{col}'", value="", key=f"suffix_{col}")
                
                col_opts1, col_opts2 = st.columns(2)
                with col_opts1:
                    deduplicate = st.checkbox("Unique Values Only", value=True, help="Remove duplicate strings before joining", key="string_agg_dedup")
                with col_opts2:
                    sort_values = st.checkbox("Sort Alphabetically", value=True, help="Sort strings before joining", key="string_agg_sort")
                    
            with col2:
                st.subheader("Filter Configuration")
                
                filter_column = st.selectbox(
                    "Filter Column",
                    df.columns,
                    help="Select column to apply filter criteria",
                    key="string_agg_filter_col"
                )
                
                filter_operator = st.selectbox(
                    "Filter Operator",
                    ["No Filter", "equals", "not_equals", "greater_than", "less_than", 
                     "greater_equal", "less_equal", "contains", "not_contains",
                     "starts_with", "ends_with", "between", "in_list"],
                    key="string_agg_filter_operator"
                )
                
                filter_value = None
                
                if filter_operator in ["greater_than", "less_than", "greater_equal", "less_equal"]:
                    if pd.api.types.is_numeric_dtype(df[filter_column]):
                        filter_value = st.number_input("Filter Value", value=0.0, key="string_agg_filter_num_val")
                    else:
                        st.warning("This operator requires a numeric column")
                
                elif filter_operator in ["equals", "not_equals", "contains", "not_contains", "starts_with", "ends_with"]:
                    filter_value = st.text_input("Filter Value", key="string_agg_filter_text_val")
                
                elif filter_operator == "between":
                    if pd.api.types.is_numeric_dtype(df[filter_column]):
                        col_a, col_b = st.columns(2)
                        with col_a:
                            min_val = st.number_input("Min Value", value=float(df[filter_column].min()), key="string_agg_min_val")
                        with col_b:
                            max_val = st.number_input("Max Value", value=float(df[filter_column].max()), key="string_agg_max_val")
                        filter_value = [min_val, max_val]
                    else:
                        st.warning("Between operator requires a numeric column")
                
                elif filter_operator == "in_list":
                    unique_vals = df[filter_column].dropna().unique()
                    filter_value = st.multiselect("Select Values", unique_vals, key="string_agg_multiselect")

            st.subheader("Export Options")
            create_individual_sheets_string_agg = st.checkbox(
                "Create Individual Sheets for Each Group",
                value=False,
                help="Create separate Excel sheets for each group value containing its original filtered rows",
                key="individual_sheets_string_agg"
            )

            if st.button("🚀 Run String Aggregation", type="primary", key="run_string_agg_btn"):
                if not enable_nested_agg and not target_columns:
                    st.warning("Please select at least one Target Column to Aggregate")
                else:
                    # Normalize delimiter for newlines or tab
                    norm_delimiter = delimiter
                    if delimiter == "\\n":
                        norm_delimiter = "\n"
                    elif delimiter == "\\t":
                        norm_delimiter = "\t"

                    with st.spinner("Performing string aggregation..."):
                        results = group_by_string_aggregation(
                            df=df,
                            group_column=group_column,
                            filter_column=filter_column,
                            filter_operator=filter_operator,
                            filter_value=filter_value,
                            target_columns=target_columns,
                            delimiter=norm_delimiter,
                            deduplicate=deduplicate,
                            sort_values=sort_values,
                            clean_empty=True,
                            agg_mode=agg_mode,
                            prefixes=prefixes,
                            suffixes=suffixes,
                            combine_sequence=combine_sequence,
                            enable_nested=enable_nested_agg,
                            nested_value_col=nested_value_col,
                            nested_group_col=nested_group_col,
                            nested_val_prefix=nested_val_prefix,
                            nested_val_suffix=nested_val_suffix,
                            nested_grp_prefix=nested_grp_prefix,
                            nested_grp_suffix=nested_grp_suffix
                        )
                        
                        if not results.empty:
                            if agg_mode == "Single Combined List":
                                results = results.rename(columns={"Combined_List": custom_output_name})
                            else:
                                # Rename columns to custom output names
                                rename_map = {f"Concatenated_{col}": f"{output_prefix}{col}" for col in target_columns}
                                results = results.rename(columns=rename_map)
                            st.session_state.string_agg_results = results
                            
                            st.subheader("📊 String Aggregation Results")
                            st.dataframe(results, width=WIDTH_STRETCH)
                            
                            st.subheader("💾 Export Results")
                            with st.spinner("Generating Excel file..."):
                                export_data = _build_string_agg_excel_bytes(
                                    results,
                                    group_column,
                                    [nested_value_col, nested_group_col] if enable_nested_agg else target_columns,
                                    create_individual_sheets_string_agg,
                                    df
                                )
                                if export_data:
                                    st.session_state.export_data_string_agg = export_data
                                    st.session_state.export_filename_string_agg = f"string_aggregation_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
                                    st.success("✅ Excel file generated successfully! Click the download button below.")
                                else:
                                    st.error("❌ Failed to generate export file")
                                    
                            if st.session_state.export_data_string_agg:
                                st.download_button(
                                    label="📥 Download String Aggregation Excel",
                                    data=st.session_state.export_data_string_agg,
                                    file_name=st.session_state.export_filename_string_agg,
                                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                    key="download_string_agg_btn"
                                )
                        else:
                            st.warning("No results found for the specified criteria or error occurred during processing.")
        else:
            st.info("📁 Please load data first in the File Management tab")

    # Tab 11: Data Processing
    with tab11:
        st.header("⚙️ Data Processing")
        
        if st.session_state.current_df is not None:
            df = st.session_state.current_df
            
            st.info("""
            **Data Processing Features:**
            - Clean and preprocess your data
            - Handle missing values and duplicates
            - Transform and enrich datasets
            - Perform advanced data operations
            """)
            
            # Create tabs for different processing categories
            proc_tab1, proc_tab2, proc_tab3, proc_tab4, proc_tab5 = st.tabs([
                "🧹 Data Cleaning",
                "🔄 Data Transformation", 
                "📊 Data Enrichment",
                "🔧 Advanced Operations",
                "📈 Data Quality Report"
            ])
            
            with proc_tab1:
                st.subheader("🧹 Data Cleaning")
                cleaning_col1, cleaning_col2 = st.columns(2)

                with cleaning_col1:
                    remove_duplicates = st.checkbox("Remove duplicate rows", key="clean_remove_duplicates")
                    duplicate_subset = st.multiselect(
                        "Duplicate check columns",
                        list(df.columns),
                        key="clean_duplicate_subset",
                        help="Leave empty to check across all columns"
                    )
                    trim_text = st.checkbox("Trim spaces from text columns", value=True, key="clean_trim_text")
                    standardize_columns = st.checkbox("Standardize column names", key="clean_standardize_columns")

                with cleaning_col2:
                    fill_numeric = st.checkbox("Fill missing numeric values", key="clean_fill_numeric")
                    numeric_fill_value = st.number_input("Numeric fill value", value=0.0, key="clean_numeric_fill_value")
                    fill_text = st.checkbox("Fill missing text values", key="clean_fill_text")
                    text_fill_value = st.text_input("Text fill value", value="", key="clean_text_fill_value")
                    drop_missing_subset = st.multiselect(
                        "Drop rows with missing values in columns",
                        list(df.columns),
                        key="clean_drop_missing_subset"
                    )

                if st.button("Apply Data Cleaning", key="apply_data_cleaning_btn", type="primary"):
                    cleaned_df, cleaning_message = apply_data_cleaning(
                        df,
                        remove_duplicates=remove_duplicates,
                        duplicate_subset=duplicate_subset,
                        trim_text=trim_text,
                        standardize_columns=standardize_columns,
                        fill_numeric=fill_numeric,
                        numeric_fill_value=numeric_fill_value,
                        fill_text=fill_text,
                        text_fill_value=text_fill_value,
                        drop_missing_subset=drop_missing_subset
                    )

                    if not cleaned_df.empty:
                        set_current_df(cleaned_df)
                        st.success(cleaning_message)
                        st.dataframe(cleaned_df.head(st.session_state.page_size), width=WIDTH_STRETCH)

                        cleaning_export_data = export_dataframe_to_excel(
                            cleaned_df,
                            "Cleaned_Data",
                            f"cleaned_data_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
                        )

                        if cleaning_export_data:
                            render_excel_download_controls(
                                cleaning_export_data,
                                f"cleaned_data_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
                                "Download Cleaned Data (Excel)",
                                "download_cleaned_data_excel"
                            )
                    else:
                        st.warning(cleaning_message)
            
            with proc_tab2:
                st.subheader("🔄 Data Transformation")
                st.markdown("**Array-Based Pivot Table Builder**")
                st.caption("Create a pivot table using row, column, and value arrays from the current dataset.")

                pivot_col1, pivot_col2 = st.columns(2)

                with pivot_col1:
                    pivot_rows = st.multiselect(
                        "Rows Array",
                        list(df.columns),
                        key="pivot_rows_array"
                    )
                    pivot_columns = st.multiselect(
                        "Columns Array",
                        list(df.columns),
                        key="pivot_columns_array"
                    )

                with pivot_col2:
                    pivot_values = st.multiselect(
                        "Values Array",
                        list(df.columns),
                        key="pivot_values_array"
                    )
                    pivot_aggfunc = st.selectbox(
                        "Aggregation Function",
                        ["sum", "count", "mean", "min", "max", "median"],
                        key="pivot_aggfunc"
                    )

                pivot_fill_value = st.number_input(
                    "Fill empty pivot cells with",
                    value=0.0,
                    key="pivot_fill_value"
                )
                pivot_include_totals = st.checkbox(
                    "Include grand totals",
                    value=True,
                    key="pivot_include_totals"
                )

                with st.expander("Current Pivot Arrays"):
                    st.code(
                        f"rows = {pivot_rows}\ncolumns = {pivot_columns}\nvalues = {pivot_values}",
                        language="python"
                    )

                if st.button("Create Pivot Table", key="create_pivot_table_btn", type="primary"):
                    pivot_result, pivot_message = create_dynamic_pivot_table(
                        df,
                        pivot_rows,
                        pivot_columns,
                        pivot_values,
                        pivot_aggfunc,
                        fill_value=pivot_fill_value,
                        include_totals=pivot_include_totals
                    )

                    if not pivot_result.empty:
                        set_current_df(pivot_result)
                        st.success(pivot_message)
                        st.dataframe(
                            pivot_result.head(st.session_state.page_size),
                            width=WIDTH_STRETCH
                        )

                        pivot_export_data = export_dataframe_to_excel(
                            pivot_result,
                            "Pivot_Table",
                            f"pivot_table_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
                        )

                        if pivot_export_data:
                            render_excel_download_controls(
                                pivot_export_data,
                                f"pivot_table_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
                                "Download Pivot Table (Excel)",
                                "download_pivot_table_excel"
                            )
                    else:
                        st.warning(pivot_message)
            
            with proc_tab3:
                st.subheader("📊 Data Enrichment")
                enrichment_mode = st.selectbox(
                    "Enrichment Mode",
                    ["concat_columns", "numeric_band", "date_parts"],
                    format_func=lambda x: {
                        "concat_columns": "Create Combined Text Column",
                        "numeric_band": "Create Numeric Range/Band Column",
                        "date_parts": "Extract Date Parts"
                    }[x],
                    key="enrichment_mode"
                )

                if enrichment_mode == "concat_columns":
                    source_columns = st.multiselect(
                        "Source columns",
                        list(df.columns),
                        key="enrichment_concat_columns"
                    )
                    new_column_name = st.text_input("New column name", value="combined_text", key="enrichment_concat_name")
                    separator = st.text_input("Separator", value=" ", key="enrichment_concat_separator")
                    enrichment_kwargs = {
                        "source_columns": source_columns,
                        "new_column_name": new_column_name,
                        "separator": separator
                    }
                elif enrichment_mode == "numeric_band":
                    numeric_columns = list(df.select_dtypes(include=np.number).columns)
                    if not numeric_columns:
                        st.warning("No numeric columns available for range/band enrichment.")
                        enrichment_kwargs = {"source_column": None, "new_column_name": "range_band", "bins": []}
                    else:
                        source_column = st.selectbox("Numeric source column", numeric_columns, key="enrichment_band_column")
                        new_column_name = st.text_input("New band column name", value="range_band", key="enrichment_band_name")
                        bins_text = st.text_input("Band edges array", value="0,1000,5000,10000", key="enrichment_band_edges")
                        try:
                            bins = [float(item.strip()) for item in bins_text.split(",") if item.strip() != ""]
                        except ValueError:
                            bins = []
                        enrichment_kwargs = {
                            "source_column": source_column,
                            "new_column_name": new_column_name,
                            "bins": bins
                        }
                else:
                    source_column = st.selectbox("Date source column", list(df.columns), key="enrichment_date_column")
                    prefix = st.text_input("Date prefix", value="date", key="enrichment_date_prefix")
                    enrichment_kwargs = {
                        "source_column": source_column,
                        "prefix": prefix
                    }

                if st.button("Apply Enrichment", key="apply_data_enrichment_btn", type="primary"):
                    enriched_df, enrichment_message = create_enrichment_feature(
                        df,
                        enrichment_mode,
                        **enrichment_kwargs
                    )

                    if not enriched_df.empty:
                        set_current_df(enriched_df)
                        st.success(enrichment_message)
                        st.dataframe(enriched_df.head(st.session_state.page_size), width=WIDTH_STRETCH)

                        enrichment_export_data = export_dataframe_to_excel(
                            enriched_df,
                            "Enriched_Data",
                            f"enriched_data_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
                        )

                        if enrichment_export_data:
                            render_excel_download_controls(
                                enrichment_export_data,
                                f"enriched_data_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
                                "Download Enriched Data (Excel)",
                                "download_enriched_data_excel"
                            )
                    else:
                        st.warning(enrichment_message)
            
            with proc_tab4:
                st.subheader("🔧 Advanced Operations")
                advanced_mode = st.selectbox(
                    "Advanced Operation",
                    ["ranking", "cumulative_sum", "top_bottom_n"],
                    format_func=lambda x: {
                        "ranking": "Add Ranking Column",
                        "cumulative_sum": "Add Cumulative Sum Column",
                        "top_bottom_n": "Filter Top/Bottom N Rows"
                    }[x],
                    key="advanced_operation_mode"
                )

                if advanced_mode == "ranking":
                    numeric_columns = list(df.select_dtypes(include=np.number).columns)
                    if not numeric_columns:
                        st.warning("No numeric columns available for ranking.")
                        advanced_kwargs = {"rank_column": None, "rank_order": "descending", "group_column": None, "new_column_name": "rank"}
                    else:
                        rank_column = st.selectbox("Rank based on", numeric_columns, key="advanced_rank_column")
                        rank_order = st.selectbox("Rank order", ["descending", "ascending"], key="advanced_rank_order")
                        group_column = st.selectbox("Optional group column", [""] + list(df.columns), key="advanced_rank_group")
                        new_column_name = st.text_input("New ranking column name", value="rank", key="advanced_rank_name")
                        advanced_kwargs = {
                            "rank_column": rank_column,
                            "rank_order": rank_order,
                            "group_column": group_column if group_column else None,
                            "new_column_name": new_column_name
                        }
                elif advanced_mode == "cumulative_sum":
                    numeric_columns = list(df.select_dtypes(include=np.number).columns)
                    if not numeric_columns:
                        st.warning("No numeric columns available for cumulative sum.")
                        advanced_kwargs = {"source_column": None, "sort_by": None, "group_column": None, "new_column_name": "cumulative_sum"}
                    else:
                        source_column = st.selectbox("Cumulative sum source column", numeric_columns, key="advanced_cumsum_column")
                        sort_by = st.selectbox("Sort by before cumsum", [""] + list(df.columns), key="advanced_cumsum_sort")
                        group_column = st.selectbox("Optional group column", [""] + list(df.columns), key="advanced_cumsum_group")
                        new_column_name = st.text_input("New cumulative column name", value="cumulative_sum", key="advanced_cumsum_name")
                        advanced_kwargs = {
                            "source_column": source_column,
                            "sort_by": sort_by if sort_by else None,
                            "group_column": group_column if group_column else None,
                            "new_column_name": new_column_name
                        }
                else:
                    numeric_columns = list(df.select_dtypes(include=np.number).columns)
                    if not numeric_columns:
                        st.warning("No numeric columns available for top/bottom filtering.")
                        advanced_kwargs = {"source_column": None, "n_value": 10, "direction": "top"}
                    else:
                        source_column = st.selectbox("Numeric column", numeric_columns, key="advanced_topbottom_column")
                        n_value = st.number_input("N rows", min_value=1, max_value=max(1, len(df)), value=min(10, max(1, len(df))), key="advanced_topbottom_n")
                        direction = st.selectbox("Direction", ["top", "bottom"], key="advanced_topbottom_direction")
                        advanced_kwargs = {
                            "source_column": source_column,
                            "n_value": int(n_value),
                            "direction": direction
                        }

                if st.button("Run Advanced Operation", key="run_advanced_operation_btn", type="primary"):
                    advanced_df, advanced_message = apply_advanced_operation(
                        df,
                        advanced_mode,
                        **advanced_kwargs
                    )

                    if not advanced_df.empty:
                        set_current_df(advanced_df)
                        st.success(advanced_message)
                        st.dataframe(advanced_df.head(st.session_state.page_size), width=WIDTH_STRETCH)

                        advanced_export_data = export_dataframe_to_excel(
                            advanced_df,
                            "Advanced_Operation",
                            f"advanced_operation_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
                        )

                        if advanced_export_data:
                            render_excel_download_controls(
                                advanced_export_data,
                                f"advanced_operation_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
                                "Download Advanced Result (Excel)",
                                "download_advanced_operation_excel"
                            )
                    else:
                        st.warning(advanced_message)
            
            with proc_tab5:
                st.subheader("📈 Data Quality Report")
                overview_df, column_quality_df, numeric_summary_df = generate_data_quality_report(df)

                if not overview_df.empty:
                    metric_map = {row["Metric"]: row["Value"] for _, row in overview_df.iterrows()}
                    metric_col1, metric_col2, metric_col3, metric_col4 = st.columns(4)
                    with metric_col1:
                        st.metric("Rows", metric_map.get("Rows", 0))
                    with metric_col2:
                        st.metric("Columns", metric_map.get("Columns", 0))
                    with metric_col3:
                        st.metric("Duplicate Rows", metric_map.get("Duplicate Rows", 0))
                    with metric_col4:
                        st.metric("Missing Cells", metric_map.get("Total Missing Cells", 0))

                    st.markdown("**Overview**")
                    st.dataframe(overview_df, width=WIDTH_STRETCH)

                    st.markdown("**Column Quality**")
                    st.dataframe(column_quality_df, width=WIDTH_STRETCH)

                    if not numeric_summary_df.empty:
                        st.markdown("**Numeric Summary**")
                        st.dataframe(numeric_summary_df, width=WIDTH_STRETCH)

                    quality_export_data = export_dataframe_to_excel(
                        column_quality_df,
                        "Data_Quality_Report",
                        f"data_quality_report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
                    )

                    if quality_export_data:
                        render_excel_download_controls(
                            quality_export_data,
                            f"data_quality_report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
                            "Download Column Quality Report (Excel)",
                            "download_data_quality_excel"
                        )
        
        else:
            st.info("📁 Please load data first in the File Management tab")

    # Tab 12: App Settings - Fixed version with proper state management
    with tab12:
        st.header("🛠️ Application Settings")
        st.info("Configure all application settings in one place")
        
        col1, col2 = st.columns(2)
        
        with col1:
            # Theme & Display Settings
            st.markdown('<div class="settings-panel">', unsafe_allow_html=True)
            st.subheader("🎨 Theme & Display")
            
            # Theme selection with immediate update
            theme = st.selectbox("Theme", ["light", "dark"], 
                            index=0 if st.session_state.theme == "light" else 1,
                            key="theme_setting_unique")
            if theme != st.session_state.theme:
                st.session_state.theme = theme
                st.rerun()
            
            # Page size with immediate update
            page_size = st.slider("Page Size (rows)", 10, 100, st.session_state.page_size, key="page_size_setting_unique")
            if page_size != st.session_state.page_size:
                st.session_state.page_size = page_size
                st.rerun()
            
            st.markdown('</div>', unsafe_allow_html=True)
            
            # Date & Time Settings
            st.markdown('<div class="settings-panel">', unsafe_allow_html=True)
            st.subheader("📅 Date & Time Settings")
            
            # Time format with immediate update
            time_format = st.radio(
                "Time Format",
                ["12-hour", "24-hour"],
                index=0 if st.session_state.time_format == "12-hour" else 1,
                key="time_format_setting_unique"
            )
            if time_format != st.session_state.time_format:
                st.session_state.time_format = time_format
                st.rerun()
            
            # Date format with immediate update
            date_format = st.radio(
                "Date Format",
                ["DD/MM/YYYY", "MM/DD/YYYY", "YYYY-MM-DD"],
                index=["DD/MM/YYYY", "MM/DD/YYYY", "YYYY-MM-DD"].index(st.session_state.date_format),
                key="date_format_setting_unique"
            )
            if date_format != st.session_state.date_format:
                st.session_state.date_format = date_format
                st.rerun()
            
            st.markdown('</div>', unsafe_allow_html=True)
        
        with col2:
            # Currency Format Settings
            st.markdown('<div class="settings-panel">', unsafe_allow_html=True)
            st.subheader("💰 Currency Format Settings")
            
            # Show Currency Symbol Checkbox with immediate update
            show_currency = st.checkbox(
                "Show Currency Symbol (৳)",
                value=st.session_state.show_currency_symbol,
                key="currency_symbol_setting_unique"
            )
            if show_currency != st.session_state.show_currency_symbol:
                st.session_state.show_currency_symbol = show_currency
                st.rerun()
            
            # Currency Format Type with immediate update
            currency_format = st.selectbox(
                "Currency Format Type",
                ["auto", "taka_only", "lakh", "crore", "international"],
                format_func=lambda x: {
                    "auto": "Auto (Taka/Lakh/Crore)",
                    "taka_only": "Taka Only", 
                    "lakh": "Lakh Format",
                    "crore": "Crore Format",
                    "international": "International (Billion/Million)"
                }[x],
                index=["auto", "taka_only", "lakh", "crore", "international"].index(st.session_state.currency_format),
                key="currency_format_setting_unique"
            )
            if currency_format != st.session_state.currency_format:
                st.session_state.currency_format = currency_format
                st.rerun()
            
            # Currency Display Mode with immediate update
            currency_display_mode = st.radio(
                "Currency Display Mode",
                ["header", "cell"],
                format_func=lambda x: "Header (Units in column headers)" if x == "header" else "Cell (Units in each cell)",
                index=0 if st.session_state.currency_display_mode == "header" else 1,
                key="currency_display_setting_unique",
                help="Choose how currency units are displayed in results"
            )
            if currency_display_mode != st.session_state.currency_display_mode:
                st.session_state.currency_display_mode = currency_display_mode
                st.rerun()
            
            # Decimal Digits with immediate update
            decimal_digits = st.slider(
                "Decimal Digits",
                min_value=0,
                max_value=6,
                value=st.session_state.decimal_digits,
                key="decimal_digits_setting_unique"
            )
            if decimal_digits != st.session_state.decimal_digits:
                st.session_state.decimal_digits = decimal_digits
                st.rerun()
            
            # Digit Grouping with immediate update
            digit_grouping = st.checkbox(
                "Digit Grouping (Comma Separated)",
                value=st.session_state.digit_grouping,
                key="digit_grouping_setting_unique"
            )
            if digit_grouping != st.session_state.digit_grouping:
                st.session_state.digit_grouping = digit_grouping
                st.rerun()
            
            st.markdown('</div>', unsafe_allow_html=True)

    # Tab 13: Export Data
    with tab13:
        st.header("💾 Export Data")
        
        if st.session_state.current_df is not None:
            df = st.session_state.current_df
            
            # Let user select columns to keep and order them
            col_select, col_opts = st.columns([1.5, 1])
            with col_select:
                df_to_export, selected_cols = render_output_column_selector(df, "export_columns_selector_main")
                if not selected_cols:
                    st.warning("⚠️ Please select at least one column to export.")
                    df_to_export = df.copy()
            
            with col_opts:
                st.subheader("Export Formats & File Settings")
                
                # Export format selection
                export_format = st.radio(
                    "Select Export Format",
                    ["Excel (.xlsx)", "CSV (.csv)", "JSON"],
                    key="export_format_main",
                    help="Choose the format for exporting your data"
                )
                
                # File naming
                custom_filename = st.text_input(
                    "File Name",
                    value=f"excel_analysis_export_{datetime.now().strftime('%Y%m%d_%H%M%S')}",
                    help="Name for the exported file (without extension)",
                    key="export_filename_main"
                )
            
            st.markdown("---")
            
            # Show summary and preview on the exported dataframe
            col_preview = st.container()
            with col_preview:
                st.subheader("Export Preview & Summary")
                
                # Data summary
                st.markdown('<div class="metric-card">', unsafe_allow_html=True)
                st.write("**Data Summary**")
                col_a, col_b, col_c = st.columns(3)
                with col_a:
                    st.metric("Total Rows", df_to_export.shape[0])
                with col_b:
                    st.metric("Total Columns", df_to_export.shape[1])
                with col_c:
                    st.metric("File Size", f"{df_to_export.memory_usage(deep=True).sum() / 1024**2:.2f} MB")
                st.markdown('</div>', unsafe_allow_html=True)
                
                # Data preview
                st.subheader("Data Preview")
                preview_rows = st.slider("Preview Rows", 5, 50, 10, key="preview_slider")
                st.dataframe(df_to_export.head(preview_rows), width=WIDTH_STRETCH)
                
                # Generate and download section
                st.subheader("Generate Export")
                
                if st.button("🔄 Generate Export File", type="primary", key="generate_export_main"):
                    with st.spinner("Preparing export file..."):
                        try:
                            if export_format == "Excel (.xlsx)":
                                export_data = export_dataframe_to_excel(
                                    df_to_export,
                                    "Data",
                                    f"{custom_filename}.xlsx"
                                )
                                mime_type = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                                file_ext = "xlsx"
                            
                            elif export_format == "CSV (.csv)":
                                export_data = df_to_export.to_csv(index=False)
                                mime_type = "text/csv"
                                file_ext = "csv"
                            
                            else:  # JSON format
                                export_data = df_to_export.to_json(orient='records', indent=2)
                                mime_type = "application/json"
                                file_ext = "json"
                            
                            st.success("✅ Export file ready!")
                            
                            # Download button
                            st.download_button(
                                label=f"📥 Download {export_format}",
                                data=export_data,
                                file_name=f"{custom_filename}.{file_ext}",
                                mime=mime_type,
                                key="main_download_button"
                            )
                        
                        except Exception as e:
                            st.error(f"Export error: {str(e)}")
        
        else:
            st.info("📁 Please load data first in the File Management tab")
    
    # Footer with developer information
    st.markdown("---")
    col1, col2, col3 = st.columns([1, 2, 1])
    with col2:
        st.markdown(f"""
        <div style='text-align: center;'>
            <p><strong>{DEVELOPER_INFO['name']} v{DEVELOPER_INFO['version']}</strong></p>
            <p>Developed by {DEVELOPER_INFO['developer']} | {DEVELOPER_INFO['contact']}</p>
            <p>© {DEVELOPER_INFO['release_date']} - All rights reserved</p>
        </div>
        """, unsafe_allow_html=True)

if __name__ == "__main__":
    main()
