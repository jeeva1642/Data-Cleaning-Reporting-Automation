import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
import plotly.graph_objects as go
import os
import io
import datetime
from cleaner import DataCleaner
from reporter import ReportGenerator
from generate_sample_data import create_messy_data

# Page Configuration for premium look
st.set_page_config(
    page_title="AutoClean & Report - Data Automation",
    page_icon="✨",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Custom Premium CSS Styling
st.markdown("""
<style>
    /* Styling headers and cards */
    .main-header {
        font-size: 2.2rem;
        font-weight: 700;
        background: linear-gradient(135deg, #4f46e5, #9333ea);
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
        margin-bottom: 0.2rem;
    }
    .sub-header {
        color: #6b7280;
        font-size: 1rem;
        margin-bottom: 1.5rem;
    }
    .kpi-card {
        background-color: #f8fafc;
        border: 1px solid #e2e8f0;
        padding: 1.25rem;
        border-radius: 12px;
        box-shadow: 0 1px 3px rgba(0,0,0,0.05);
        text-align: center;
        margin-bottom: 1rem;
    }
    .dark .kpi-card {
        background-color: #1e293b;
        border-color: #334155;
    }
    .kpi-num {
        font-size: 2rem;
        font-weight: 700;
        color: #4f46e5;
        margin: 0.2rem 0;
    }
    .kpi-label {
        font-size: 0.85rem;
        color: #64748b;
        font-weight: 500;
        text-transform: uppercase;
        letter-spacing: 0.05em;
    }
    /* Zebra striping and neat borders for tables */
    div[data-testid="stTable"] table {
        border-collapse: collapse;
        width: 100%;
    }
    div[data-testid="stTable"] th {
        background-color: #4f46e5 !important;
        color: white !important;
        font-weight: bold;
    }
    /* Buttons */
    div.stButton > button:first-child {
        background-color: #4f46e5;
        color: white;
        border-radius: 8px;
        border: none;
        padding: 0.5rem 1.5rem;
        font-weight: 500;
        transition: all 0.2s ease;
    }
    div.stButton > button:first-child:hover {
        background-color: #4338ca;
        box-shadow: 0 4px 6px -1px rgba(79, 70, 229, 0.2);
    }
</style>
""", unsafe_allow_html=True)

# Helper function to generate clean cache/session states
def init_session():
    if 'cleaner' not in st.session_state:
        st.session_state.cleaner = DataCleaner()
    if 'data_loaded' not in st.session_state:
        st.session_state.data_loaded = False
    if 'cleaned' not in st.session_state:
        st.session_state.cleaned = False
    if 'file_name' not in st.session_state:
        st.session_state.file_name = ""

init_session()

# Header Row
st.markdown("<h1 class='main-header'>Data Cleaning & Reporting Automation</h1>", unsafe_allow_html=True)
st.markdown("<p class='sub-header'>Upload a CSV or Excel dataset to profile errors, clean issues interactively, and export polished summary dashboards.</p>", unsafe_allow_html=True)

# ----------------- SIDEBAR -----------------
with st.sidebar:
    st.markdown("### 📥 1. Load Dataset")
    uploaded_file = st.file_uploader("Upload CSV or Excel File", type=["csv", "xlsx", "xls"])
    
    st.markdown("---")
    st.markdown("### 🧪 Demo Sandbox")
    load_sample = st.button("Load Messy Sample Data")
    
    if load_sample:
        csv_file = "messy_sales_data.csv"
        if not os.path.exists(csv_file):
            with st.spinner("Generating sample data..."):
                create_messy_data(csv_file)
        
        st.session_state.cleaner = DataCleaner()
        st.session_state.cleaner.load_data(csv_file, file_name="messy_sales_data.csv")
        st.session_state.data_loaded = True
        st.session_state.cleaned = False
        st.session_state.file_name = "messy_sales_data.csv"
        st.success("Loaded messy sample dataset successfully!")
        st.rerun()

    if uploaded_file is not None:
        # Load the uploaded file only if it is different or not yet loaded
        if st.session_state.file_name != uploaded_file.name:
            # We copy bytes to BytesIO so we can read it multiple times if needed
            bytes_data = uploaded_file.getvalue()
            file_buffer = io.BytesIO(bytes_data)
            
            st.session_state.cleaner = DataCleaner()
            st.session_state.cleaner.load_data(file_buffer, file_name=uploaded_file.name)
            st.session_state.data_loaded = True
            st.session_state.cleaned = False
            st.session_state.file_name = uploaded_file.name
            st.success(f"Successfully loaded '{uploaded_file.name}'!")
            st.rerun()

    st.markdown("---")
    if st.session_state.data_loaded:
        st.markdown("### ⚙️ Quick Clean Defaults")
        if st.button("🚀 Run 1-Click Auto-Clean"):
            cleaner = st.session_state.cleaner
            
            # Step 1: Remove duplicates
            cleaner.remove_duplicates(keep="first")
            
            # Step 2: Auto-detect and clean columns
            profile = cleaner.profile_data()
            for col_info in profile["columns"]:
                col = col_info["name"]
                dtype = col_info["dtype"]
                
                # Check for currency symbols or percentages in string columns
                if dtype == "object" and col != "CustomerName":
                    # Sample values to check currency formatting
                    sample_str = "".join(str(cleaner.df[col].dropna().head(5).tolist()))
                    if "$" in sample_str or "%" in sample_str or any(char.isdigit() for char in sample_str) and "/" not in sample_str and "-" not in sample_str:
                        cleaner.clean_numeric(col)
                
                # Check for dates in string columns
                if dtype == "object" and ("date" in col.lower() or "dt" in col.lower() or "time" in col.lower()):
                    cleaner.parse_dates(col)
                    cleaner.impute_missing(col, strategy="ffill")
                    cleaner.impute_missing(col, strategy="bfill")
                    
                # Standardize Text strings
                if dtype == "object" and col not in ["TransactionID"]:
                    cleaner.standardize_text(col, method="trim_title" if "Name" in col or "Category" in col else "trim_upper")
            
            # Step 3: Handle remaining nulls with logical defaults
            profile_mid = cleaner.profile_data()
            for col_info in profile_mid["columns"]:
                col = col_info["name"]
                null_count = col_info["null_count"]
                if null_count > 0:
                    # Numeric -> Median, Categorical/object -> Mode
                    if pd.api.types.is_numeric_dtype(cleaner.df[col]):
                        cleaner.impute_missing(col, strategy="median")
                    else:
                        cleaner.impute_missing(col, strategy="mode")
            
            # Step 4: Handle Outliers (drop extreme values in SaleAmount if present)
            if "SaleAmount" in cleaner.df.columns:
                cleaner.filter_outliers("SaleAmount", threshold=1.5, action="drop")
                
            st.session_state.cleaned = True
            st.success("Auto-cleaning complete!")
            st.rerun()

# ----------------- MAIN UI -----------------

if not st.session_state.data_loaded:
    # Landing View
    st.info("👈 Please upload a file in the sidebar or click 'Load Messy Sample Data' to begin.")
    
    col1, col2, col3 = st.columns(3)
    with col1:
        st.markdown("#### 🔍 1. Profiling")
        st.write("Detect inconsistencies, duplicate rows, incorrect datatypes, and missing fields automatically on file load.")
    with col2:
        st.markdown("#### 🛠️ 2. Smart Cleaning")
        st.write("Apply targeted strategies: Mean/Median/Mode imputation, standard text transformations, date normalization, and outlier removal.")
    with col3:
        st.markdown("#### 📊 3. Pro Reports")
        st.write("Export styled Excel Dashboard Workbooks with KPI summaries and downloadable interactive HTML files.")
else:
    cleaner = st.session_state.cleaner
    df_raw = cleaner.df_raw
    df_current = cleaner.df
    
    # 1. Performance Indicator Cards (Top Banner)
    st.markdown("### 📈 Data Health Metrics")
    kpi_col1, kpi_col2, kpi_col3, kpi_col4 = st.columns(4)
    
    with kpi_col1:
        st.markdown(f"""
        <div class="kpi-card">
            <div class="kpi-label">Original Shape</div>
            <div class="kpi-num">{df_raw.shape[0]} × {df_raw.shape[1]}</div>
            <div class="kpi-label" style="font-size:0.75rem;">Rows × Columns</div>
        </div>
        """, unsafe_allow_html=True)
        
    with kpi_col2:
        st.markdown(f"""
        <div class="kpi-card">
            <div class="kpi-label">Current Shape</div>
            <div class="kpi-num">{df_current.shape[0]} × {df_current.shape[1]}</div>
            <div class="kpi-label" style="font-size:0.75rem;">Retained Records</div>
        </div>
        """, unsafe_allow_html=True)
        
    with kpi_col3:
        missing_count = df_current.isnull().sum().sum()
        status_color = "green" if missing_count == 0 else "orange"
        st.markdown(f"""
        <div class="kpi-card">
            <div class="kpi-label">Missing Values</div>
            <div class="kpi-num" style="color: {status_color};">{missing_count}</div>
            <div class="kpi-label" style="font-size:0.75rem;">Unimputed fields</div>
        </div>
        """, unsafe_allow_html=True)
        
    with kpi_col4:
        dupe_count = df_current.duplicated().sum()
        dupe_color = "green" if dupe_count == 0 else "red"
        st.markdown(f"""
        <div class="kpi-card">
            <div class="kpi-label">Duplicate Rows</div>
            <div class="kpi-num" style="color: {dupe_color};">{dupe_count}</div>
            <div class="kpi-label" style="font-size:0.75rem;">Exact row matches</div>
        </div>
        """, unsafe_allow_html=True)

    # Core Navigation Tabs
    tab_profile, tab_clean, tab_visuals, tab_export = st.tabs([
        "🔍 Data Profiler", 
        "🛠️ Interactive Cleaning Console", 
        "📊 Visual Quality Analytics", 
        "💾 Export Reports"
    ])

    # ----------------- TAB 1: DATA PROFILER -----------------
    with tab_profile:
        st.subheader("Data Profiles Comparison")
        
        col_prof1, col_prof2 = st.columns(2)
        
        with col_prof1:
            st.markdown("#### 🔴 Raw Data Summary (Original)")
            profile_orig = cleaner.profile_data(dataframe=df_raw)
            
            # Format as DataFrame for clean viewing
            orig_summary_data = []
            for col_i in profile_orig["columns"]:
                orig_summary_data.append({
                    "Column Name": col_i["name"],
                    "Data Type": col_i["dtype"],
                    "Nulls": f"{col_i['null_count']} ({col_i['null_pct']:.1f}%)",
                    "Unique Vals": col_i["unique_count"],
                    "Sample Values": str(col_i["sample_values"])
                })
            st.dataframe(pd.DataFrame(orig_summary_data), use_container_width=True)
            
        with col_prof2:
            st.markdown("#### 🟢 Active Data Summary (Current)")
            profile_curr = cleaner.profile_data(dataframe=df_current)
            
            curr_summary_data = []
            for col_i in profile_curr["columns"]:
                curr_summary_data.append({
                    "Column Name": col_i["name"],
                    "Data Type": col_i["dtype"],
                    "Nulls": f"{col_i['null_count']} ({col_i['null_pct']:.1f}%)",
                    "Unique Vals": col_i["unique_count"],
                    "Sample Values": str(col_i["sample_values"])
                })
            st.dataframe(pd.DataFrame(curr_summary_data), use_container_width=True)

        st.markdown("---")
        st.markdown("#### 📋 Data Preview (First 15 Rows)")
        st.dataframe(df_current.head(15), use_container_width=True)

    # ----------------- TAB 2: CLEANING CONSOLE -----------------
    with tab_clean:
        st.subheader("Targeted Cleaning Tools")
        st.write("Configure and execute individual cleaning algorithms step-by-step.")
        
        col_c1, col_c2 = st.columns([1, 2])
        
        with col_c1:
            st.markdown("### ⚙️ Select Action")
            action = st.selectbox("Operation Type", [
                "Remove Duplicates",
                "Clean Numeric Format",
                "Standardize Text Case",
                "Parse/Standardize Dates",
                "Impute Missing Values",
                "Filter Outliers"
            ])
            
            # Context-specific arguments based on selection
            if action == "Remove Duplicates":
                subset_cols = st.multiselect("Check duplicates based on (subset columns)", df_current.columns.tolist(), default=None)
                keep_val = st.radio("Keep instance", ["first", "last", False], format_func=lambda x: f"Keep {x}" if x else "Drop all duplicates")
                
                if st.button("Apply Deduplication"):
                    with st.spinner("Removing duplicates..."):
                        removed = cleaner.remove_duplicates(subset=subset_cols if subset_cols else None, keep=keep_val)
                        st.session_state.cleaned = True
                        st.success(f"Removed {removed} duplicate rows!")
                        st.rerun()
                        
            elif action == "Clean Numeric Format":
                num_col = st.selectbox("Select column to clean and cast to numeric", df_current.columns.tolist())
                if st.button("Convert to Numeric"):
                    with st.spinner("Parsing floats..."):
                        converted = cleaner.clean_numeric(num_col)
                        st.session_state.cleaned = True
                        st.success(f"Standardized {converted} numeric entries in '{num_col}'!")
                        st.rerun()
                        
            elif action == "Standardize Text Case":
                text_col = st.selectbox("Select Text column", [c for c in df_current.columns if df_current[c].dtype == 'object'])
                method_val = st.selectbox("Case standard", [
                    ("trim_title", "Trim Spaces & Title Case (e.g. John Doe)"),
                    ("trim_lower", "Trim Spaces & Lower Case (e.g. john doe)"),
                    ("trim_upper", "Trim Spaces & Upper Case (e.g. JOHN DOE)"),
                    ("remove_special", "Remove Special Characters & Clean spaces")
                ], format_func=lambda x: x[1])
                
                if st.button("Apply Formatting"):
                    with st.spinner("Formatting strings..."):
                        modified = cleaner.standardize_text(text_col, method=method_val[0])
                        st.session_state.cleaned = True
                        st.success(f"Formatted {modified} cells in column '{text_col}'!")
                        st.rerun()
                        
            elif action == "Parse/Standardize Dates":
                date_col = st.selectbox("Select Date column to parse", df_current.columns.tolist())
                if st.button("Convert to Standard Date"):
                    with st.spinner("Parsing dates..."):
                        parsed = cleaner.parse_dates(date_col)
                        st.session_state.cleaned = True
                        st.success(f"Parsed {parsed} date entries successfully in '{date_col}'!")
                        st.rerun()
                        
            elif action == "Impute Missing Values":
                cols_with_null = [c["name"] for c in profile_curr["columns"] if c["null_count"] > 0]
                if not cols_with_null:
                    st.info("No missing values detected in the active dataset!")
                else:
                    null_col = st.selectbox("Select column to impute", cols_with_null)
                    # Detect dtype to filter sensible strategies
                    is_num = pd.api.types.is_numeric_dtype(df_current[null_col])
                    
                    strategies = ["mode", "constant", "drop_rows", "ffill", "bfill"]
                    if is_num:
                        strategies = ["mean", "median"] + strategies
                        
                    strategy_val = st.selectbox("Imputation strategy", strategies)
                    
                    const_input = None
                    if strategy_val == "constant":
                        const_input = st.text_input("Impute Fill Value", value="Unknown")
                        
                    if st.button("Impute Nulls"):
                        with st.spinner("Filling nulls..."):
                            filled = cleaner.impute_missing(null_col, strategy=strategy_val, fill_value=const_input)
                            st.session_state.cleaned = True
                            st.success(f"Resolved {filled} missing fields in '{null_col}'!")
                            st.rerun()
                            
            elif action == "Filter Outliers":
                num_cols = [c for c in df_current.columns if pd.api.types.is_numeric_dtype(df_current[c])]
                if not num_cols:
                    st.info("No numeric columns available to check for outliers!")
                else:
                    outlier_col = st.selectbox("Select numerical column", num_cols)
                    threshold_val = st.slider("IQR threshold", min_value=1.0, max_value=3.0, value=1.5, step=0.1)
                    outlier_action = st.radio("Action on outliers", ["drop", "clip", "flag"])
                    
                    if st.button("Process Outliers"):
                        with st.spinner("Finding outliers..."):
                            res = cleaner.filter_outliers(outlier_col, threshold=threshold_val, action=outlier_action)
                            st.session_state.cleaned = True
                            st.success(f"Successfully processed {res} outlier rows in '{outlier_col}'!")
                            st.rerun()
        
        with col_c2:
            st.markdown("### 📋 Cleaning Audit Log")
            log_data = cleaner.get_audit_log()
            if not log_data or len(log_data) <= 1:
                st.info("No cleaning operations applied yet. Use the sidebar quick cleaner or the cleaning toolbox to begin!")
            else:
                st.table(pd.DataFrame(log_data))
                
                if st.button("🔄 Reset to Original State"):
                    st.session_state.cleaner = DataCleaner()
                    st.session_state.cleaner.load_data(st.session_state.cleaner.file_name if hasattr(st.session_state.cleaner, 'file_name') and st.session_state.cleaner.file_name else "messy_sales_data.csv")
                    # If it was uploaded buffer, we reload using standard file names
                    if uploaded_file:
                        file_buffer = io.BytesIO(uploaded_file.getvalue())
                        st.session_state.cleaner.load_data(file_buffer, file_name=uploaded_file.name)
                    else:
                        st.session_state.cleaner.load_data("messy_sales_data.csv", file_name="messy_sales_data.csv")
                    st.session_state.cleaned = False
                    st.success("Dataset successfully reset to raw state!")
                    st.rerun()

    # ----------------- TAB 3: VISUAL QUALITY ANALYTICS -----------------
    with tab_visuals:
        st.subheader("Data Visualizations & Diagnostics")
        
        # Check if we have numerical columns
        num_cols = [c for c in df_current.columns if pd.api.types.is_numeric_dtype(df_current[c])]
        cat_cols = [c for c in df_current.columns if df_current[c].dtype == 'object' or isinstance(df_current[c].dtype, pd.CategoricalDtype)]
        
        v_col1, v_col2 = st.columns(2)
        
        with v_col1:
            st.markdown("#### 📦 Distribution analysis")
            if num_cols:
                dist_col = st.selectbox("Choose column to plot distribution", num_cols)
                fig_dist = px.histogram(df_current, x=dist_col, marginal="box", 
                                       title=f"Histogram and Boxplot for {dist_col}",
                                       color_discrete_sequence=['#4f46e5'])
                fig_dist.update_layout(template="plotly_white")
                st.plotly_chart(fig_dist, use_container_width=True)
            else:
                st.info("No numeric columns to plot distributions.")
                
        with v_col2:
            st.markdown("#### 🏷️ Categorical Value Distribution")
            if cat_cols:
                cat_col = st.selectbox("Choose column to plot categories", cat_cols)
                # Group and count values
                cat_counts = df_current[cat_col].value_counts().reset_index()
                cat_counts.columns = [cat_col, "Count"]
                fig_cat = px.bar(cat_counts, x=cat_col, y="Count", 
                                 title=f"Categorical Value Counts for {cat_col}",
                                 color_discrete_sequence=['#9333ea'])
                fig_cat.update_layout(template="plotly_white")
                st.plotly_chart(fig_cat, use_container_width=True)
            else:
                st.info("No categorical columns to plot distributions.")
                
        st.markdown("---")
        
        v_col3, v_col4 = st.columns(2)
        
        with v_col3:
            st.markdown("#### 🔗 Correlation Matrix Heatmap")
            if len(num_cols) >= 2:
                corr = df_current[num_cols].corr()
                fig_corr = px.imshow(corr, text_auto=True, color_continuous_scale="RdBu_r",
                                    title="Correlation Matrix Heatmap")
                st.plotly_chart(fig_corr, use_container_width=True)
            else:
                st.info("Need at least 2 numeric columns for a correlation heatmap.")
                
        with v_col4:
            st.markdown("#### 📊 Missing Values Heatmap")
            # Create binary matrix of missing data (1 for missing, 0 for present)
            missing_matrix = df_current.isnull().astype(int)
            if missing_matrix.sum().sum() > 0:
                fig_miss = px.imshow(missing_matrix, color_continuous_scale=["#f8fafc", "#ef4444"],
                                    title="Missing Values Heatmap (Red indicates Missing)",
                                    labels=dict(x="Columns", y="Row Index", color="Is Null"))
                fig_miss.update_layout(coloraxis_showscale=False)
                st.plotly_chart(fig_miss, use_container_width=True)
            else:
                st.success("🎉 Excellent! No missing values remaining in your dataset.")

    # ----------------- TAB 4: AUTOMATION REPORT & EXPORT -----------------
    with tab_export:
        st.subheader("Generate & Download Reports")
        st.write("Examine automated reporting efficiency and download cleaned outputs.")
        
        # Calculate time saved details
        eff = cleaner.get_efficiency_metrics()
        
        col_e1, col_e2 = st.columns([1, 1])
        
        with col_e1:
            st.markdown("#### ⚡ Pipeline Efficiency Analytics")
            
            st.markdown(f"""
            * **Automated Data Operations:** `{eff['steps_automated']}` steps
            * **Estimated Manual Labor Time:** `{eff['time_saved_mins']} minutes` (based on cell editing & formatting checks)
            * **Execution Speed:** `{eff['est_auto_time_sec']:.2f} seconds`
            * **Pipeline Speed Boost:** `{eff['efficiency_ratio']}x Faster`
            """)
            
            # Circular Gauge Chart of Efficiency ratio
            fig_gauge = go.Figure(go.Indicator(
                mode = "gauge+number",
                value = eff['efficiency_ratio'],
                domain = {'x': [0, 1], 'y': [0, 1]},
                title = {'text': "Automation Speed Boost Ratio", 'font': {'size': 16}},
                gauge = {
                    'axis': {'range': [None, max(200, eff['efficiency_ratio'])], 'tickwidth': 1, 'tickcolor': "darkblue"},
                    'bar': {'color': "#4f46e5"},
                    'bgcolor': "white",
                    'borderwidth': 2,
                    'bordercolor': "gray",
                    'steps': [
                        {'range': [0, 50], 'color': '#f3f4f6'},
                        {'range': [50, 100], 'color': '#e8eef5'},
                        {'range': [100, max(200, eff['efficiency_ratio'])], 'color': '#e2f0d9'}
                    ],
                }
            ))
            fig_gauge.update_layout(height=250, margin=dict(t=50, b=0, l=30, r=30))
            st.plotly_chart(fig_gauge, use_container_width=True)
            
        with col_e2:
            st.markdown("#### 💾 Export Clean Outputs")
            st.write("Generate and download files directly to your machine:")
            
            # Generate memory buffers for download
            
            # 1. CSV Download
            csv_buffer = io.StringIO()
            df_current.to_csv(csv_buffer, index=False)
            csv_data = csv_buffer.getvalue()
            st.download_button(
                label="📥 Download Clean Data (CSV)",
                data=csv_data,
                file_name=f"cleaned_{st.session_state.file_name.replace('.xlsx', '.csv').replace('.xls', '.csv')}",
                mime="text/csv",
                use_container_width=True
            )
            
            # 2. Excel Dashboard Workbook Download
            excel_path_temp = "scratch/temp_report.xlsx"
            os.makedirs("scratch", exist_ok=True)
            ReportGenerator.generate_excel_report(cleaner, excel_path_temp)
            with open(excel_path_temp, "rb") as f:
                excel_bytes = f.read()
            st.download_button(
                label="📊 Download Styled Excel Report (xlsx)",
                data=excel_bytes,
                file_name=f"report_{st.session_state.file_name.replace('.csv', '.xlsx')}",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )
            
            # 3. HTML Quality Audit Report Download
            html_path_temp = "scratch/temp_report.html"
            ReportGenerator.generate_html_report(cleaner, html_path_temp)
            with open(html_path_temp, "r", encoding="utf-8") as f:
                html_bytes = f.read()
            st.download_button(
                label="🌐 Download HTML Executive Report (HTML)",
                data=html_bytes,
                file_name=f"quality_report_{st.session_state.file_name.replace('.csv', '.html').replace('.xlsx', '.html')}",
                mime="text/html",
                use_container_width=True
            )
            
            # Clean up temporary scratch files
            try:
                if os.path.exists(excel_path_temp):
                    os.remove(excel_path_temp)
                if os.path.exists(html_path_temp):
                    os.remove(html_path_temp)
            except Exception:
                pass
            
            st.success("All file exporters ready for download!")
