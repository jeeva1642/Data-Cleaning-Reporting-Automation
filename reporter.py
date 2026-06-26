import os
import jinja2
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

class ReportGenerator:
    """
    A class to generate automated Excel and HTML reports for clean data workflows.
    """
    
    @staticmethod
    def generate_excel_report(cleaner, output_path):
        """
        Creates an Excel report containing:
        - Sheet 1: 'Summary Dashboard' (KPIs, Cleaning Logs, Data Profile)
        - Sheet 2: 'Cleaned Data' (Styled raw data)
        """
        wb = Workbook()
        # Remove default sheet
        default_sheet = wb.active
        wb.remove(default_sheet)
        
        # Styles definition
        font_family = "Segoe UI"
        
        # Fills
        navy_fill = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
        light_blue_fill = PatternFill(start_color="E8EEF5", end_color="E8EEF5", fill_type="solid")
        zebra_fill = PatternFill(start_color="F7F9FC", end_color="F7F9FC", fill_type="solid")
        white_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
        accent_fill = PatternFill(start_color="4A90E2", end_color="4A90E2", fill_type="solid")
        
        # Fonts
        title_font = Font(name=font_family, size=16, bold=True, color="FFFFFF")
        section_font = Font(name=font_family, size=13, bold=True, color="1B365D")
        header_font = Font(name=font_family, size=11, bold=True, color="FFFFFF")
        kpi_num_font = Font(name=font_family, size=20, bold=True, color="1B365D")
        kpi_label_font = Font(name=font_family, size=9, bold=False, color="555555")
        bold_font = Font(name=font_family, size=11, bold=True)
        regular_font = Font(name=font_family, size=11)
        italic_font = Font(name=font_family, size=9, italic=True, color="777777")
        
        # Borders
        thin_border_side = Side(border_style="thin", color="D3D3D3")
        thin_border = Border(left=thin_border_side, right=thin_border_side, top=thin_border_side, bottom=thin_border_side)
        double_bottom_border = Border(bottom=Side(border_style="double", color="1B365D"), top=Side(border_style="thin", color="D3D3D3"))
        
        # Alignments
        center_align = Alignment(horizontal="center", vertical="center")
        left_align = Alignment(horizontal="left", vertical="center")
        right_align = Alignment(horizontal="right", vertical="center")
        wrap_left_align = Alignment(horizontal="left", vertical="center", wrap_text=True)

        # ----------------------------------------------------
        # SHEET 1: SUMMARY DASHBOARD
        # ----------------------------------------------------
        ws_dash = wb.create_sheet(title="Summary Dashboard")
        ws_dash.views.sheetView[0].showGridLines = True
        
        # Title Banner
        ws_dash.merge_cells("A1:G2")
        title_cell = ws_dash["A1"]
        title_cell.value = "  DATA CLEANING & REPORTING AUTOMATION DASHBOARD"
        title_cell.font = title_font
        title_cell.fill = navy_fill
        title_cell.alignment = Alignment(horizontal="left", vertical="center")
        
        # Efficiency and Summary Data
        eff = cleaner.get_efficiency_metrics()
        df_before = cleaner.df_raw
        df_after = cleaner.df
        
        # KPI Card 1: Rows Processed
        ws_dash.merge_cells("B4:C4")
        ws_dash.merge_cells("B5:C5")
        ws_dash["B4"].value = "INITIAL ROWS"
        ws_dash["B4"].font = kpi_label_font
        ws_dash["B4"].alignment = center_align
        ws_dash["B4"].fill = light_blue_fill
        ws_dash["B5"].value = df_before.shape[0]
        ws_dash["B5"].font = kpi_num_font
        ws_dash["B5"].alignment = center_align
        ws_dash["B5"].fill = light_blue_fill
        for row in range(4, 6):
            for col in range(2, 4):
                ws_dash.cell(row=row, column=col).border = thin_border
                
        # KPI Card 2: Rows After Cleaning
        ws_dash.merge_cells("E4:F4")
        ws_dash.merge_cells("E5:F5")
        ws_dash["E4"].value = "CLEANED ROWS"
        ws_dash["E4"].font = kpi_label_font
        ws_dash["E4"].alignment = center_align
        ws_dash["E4"].fill = light_blue_fill
        ws_dash["E5"].value = df_after.shape[0]
        ws_dash["E5"].font = kpi_num_font
        ws_dash["E5"].alignment = center_align
        ws_dash["E5"].fill = light_blue_fill
        for row in range(4, 6):
            for col in range(5, 7):
                ws_dash.cell(row=row, column=col).border = thin_border
                
        # KPI Card 3: Time Saved (Mins)
        ws_dash.merge_cells("H4:I4")
        ws_dash.merge_cells("H5:I5")
        ws_dash["H4"].value = "EST. TIME SAVED (MINS)"
        ws_dash["H4"].font = kpi_label_font
        ws_dash["H4"].alignment = center_align
        ws_dash["H4"].fill = light_blue_fill
        ws_dash["H5"].value = f"{eff['time_saved_mins']}"
        ws_dash["H5"].font = kpi_num_font
        ws_dash["H5"].alignment = center_align
        ws_dash["H5"].fill = light_blue_fill
        for row in range(4, 6):
            for col in range(8, 10):
                ws_dash.cell(row=row, column=col).border = thin_border

        # Section 1: Column Schema Changes
        ws_dash["A7"] = "DATA QUALITY PROFILE (AFTER CLEANING)"
        ws_dash["A7"].font = section_font
        
        profile_headers = ["Column Name", "Data Type", "Null Count", "Null %", "Unique Count", "Status"]
        for c_idx, h_text in enumerate(profile_headers, start=1):
            cell = ws_dash.cell(row=8, column=c_idx, value=h_text)
            cell.font = header_font
            cell.fill = navy_fill
            cell.alignment = center_align
            cell.border = thin_border
            
        profile = cleaner.profile_data()
        curr_row = 9
        for col_info in profile["columns"]:
            ws_dash.cell(row=curr_row, column=1, value=col_info["name"]).font = bold_font
            ws_dash.cell(row=curr_row, column=2, value=col_info["dtype"]).font = regular_font
            ws_dash.cell(row=curr_row, column=3, value=col_info["null_count"]).font = regular_font
            
            pct_cell = ws_dash.cell(row=curr_row, column=4, value=col_info["null_pct"]/100)
            pct_cell.font = regular_font
            pct_cell.number_format = '0.0%'
            
            ws_dash.cell(row=curr_row, column=5, value=col_info["unique_count"]).font = regular_font
            
            status_text = "Clean" if col_info["null_count"] == 0 else "Contains Nulls"
            status_cell = ws_dash.cell(row=curr_row, column=6, value=status_text)
            status_cell.font = bold_font
            status_cell.alignment = center_align
            if status_text == "Clean":
                status_cell.fill = PatternFill(start_color="E2F0D9", end_color="E2F0D9", fill_type="solid") # soft green
            else:
                status_cell.fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid") # soft yellow
                
            for col in range(1, 7):
                ws_dash.cell(row=curr_row, column=col).border = thin_border
            curr_row += 1
            
        # Section 2: Audit Trail
        curr_row += 2
        ws_dash.cell(row=curr_row, column=1, value="AUTOMATED CLEANING AUDIT LOG").font = section_font
        
        curr_row += 1
        audit_headers = ["Step", "Operation", "Target Column", "Audit Action Details", "Records Affected"]
        for c_idx, h_text in enumerate(audit_headers, start=1):
            cell = ws_dash.cell(row=curr_row, column=c_idx, value=h_text)
            cell.font = header_font
            cell.fill = navy_fill
            cell.alignment = center_align
            cell.border = thin_border
            
        curr_row += 1
        for step in cleaner.get_audit_log():
            ws_dash.cell(row=curr_row, column=1, value=step["step"]).alignment = center_align
            ws_dash.cell(row=curr_row, column=2, value=step["operation"]).font = bold_font
            ws_dash.cell(row=curr_row, column=3, value=step["column"]).font = regular_font
            ws_dash.cell(row=curr_row, column=4, value=step["details"]).alignment = left_align
            ws_dash.cell(row=curr_row, column=5, value=step["rows_affected"]).alignment = right_align
            
            # Formatting
            ws_dash.cell(row=curr_row, column=1).font = regular_font
            ws_dash.cell(row=curr_row, column=4).font = regular_font
            ws_dash.cell(row=curr_row, column=5).font = regular_font
            
            for col in range(1, 6):
                ws_dash.cell(row=curr_row, column=col).border = thin_border
            curr_row += 1
            
        # Auto-adjust column widths for Dashboard
        for col in ws_dash.columns:
            max_len = 0
            for cell in col:
                # Handle merged cells length calculation safety
                val_str = str(cell.value or '')
                if cell.coordinate in ws_dash.merged_cells:
                    continue
                if len(val_str) > max_len:
                    max_len = len(val_str)
            col_letter = get_column_letter(col[0].column)
            ws_dash.column_dimensions[col_letter].width = max(max_len + 3, 11)

        # ----------------------------------------------------
        # SHEET 2: CLEANED DATA
        # ----------------------------------------------------
        ws_data = wb.create_sheet(title="Cleaned Data")
        ws_data.views.sheetView[0].showGridLines = True
        
        # Write headers
        headers = df_after.columns.tolist()
        for col_idx, header in enumerate(headers, start=1):
            cell = ws_data.cell(row=1, column=col_idx, value=header)
            cell.font = header_font
            cell.fill = navy_fill
            cell.alignment = center_align
            cell.border = thin_border
            
        # Write data rows
        for r_idx, row_data in enumerate(df_after.values, start=2):
            is_zebra = (r_idx % 2 == 0)
            row_fill = zebra_fill if is_zebra else white_fill
            
            for c_idx, val in enumerate(row_data, start=1):
                cell = ws_data.cell(row=r_idx, column=c_idx)
                
                # Check for dates
                if isinstance(val, pd.Timestamp):
                    cell.value = val.strftime('%Y-%m-%d')
                    cell.number_format = 'yyyy-mm-dd'
                    cell.alignment = center_align
                # Check for numeric floats
                elif isinstance(val, float):
                    if pd.isna(val):
                        cell.value = ""
                    else:
                        cell.value = val
                        cell.number_format = '#,##0.00'
                        cell.alignment = right_align
                # Check for ints
                elif isinstance(val, int) or (isinstance(val, float) and val.is_integer()):
                    if pd.isna(val):
                        cell.value = ""
                    else:
                        cell.value = int(val)
                        cell.number_format = '#,##0'
                        cell.alignment = right_align
                else:
                    cell.value = "" if pd.isna(val) else str(val)
                    cell.alignment = left_align
                    
                cell.font = regular_font
                cell.fill = row_fill
                cell.border = thin_border

        # Auto-adjust column widths for Cleaned Data
        for col in ws_data.columns:
            max_len = max(len(str(cell.value or '')) for cell in col)
            col_letter = get_column_letter(col[0].column)
            ws_data.column_dimensions[col_letter].width = max(max_len + 4, 12)
            
        # Save workbook
        os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
        wb.save(output_path)
        print(f"Excel report successfully written to '{output_path}'.")
        
    @staticmethod
    def generate_html_report(cleaner, output_path):
        """
        Generates a beautiful HTML report containing charts and data cleaning KPI summaries.
        """
        df_before = cleaner.df_raw
        df_after = cleaner.df
        eff = cleaner.get_efficiency_metrics()
        
        # Calculate stats for the chart
        cols_before = list(df_before.columns)
        nulls_before = df_before.isnull().sum().to_dict()
        nulls_after = df_after.isnull().sum().to_dict()
        
        # Ensure we align columns correctly
        cols_chart = list(set(cols_before).union(set(df_after.columns)))
        chart_nulls_before = [int(nulls_before.get(c, 0)) for c in cols_chart]
        chart_nulls_after = [int(nulls_after.get(c, 0)) for c in cols_chart]
        
        # HTML template definition
        html_template = """
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Data Cleaning & Quality Audit Report</title>
    <!-- Google Fonts -->
    <link href="https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700&display=swap" rel="stylesheet">
    <!-- Chart.js CDN -->
    <script src="https://cdn.jsdelivr.net/npm/chart.js"></script>
    <style>
        :root {
            --bg-color: #0b0f19;
            --card-bg: #161b26;
            --text-main: #f3f4f6;
            --text-muted: #9ca3af;
            --primary: #4f46e5;
            --primary-hover: #6366f1;
            --success: #10b981;
            --warning: #f59e0b;
            --danger: #ef4444;
            --border-color: #2d3748;
        }
        
        * {
            margin: 0;
            padding: 0;
            box-sizing: border-box;
        }

        body {
            font-family: 'Inter', sans-serif;
            background-color: var(--bg-color);
            color: var(--text-main);
            line-height: 1.5;
            padding: 2rem;
        }

        .container {
            max-width: 1200px;
            margin: 0 auto;
        }

        header {
            display: flex;
            justify-content: space-between;
            align-items: center;
            margin-bottom: 2rem;
            padding-bottom: 1.5rem;
            border-bottom: 1px solid var(--border-color);
        }

        .title-area h1 {
            font-size: 1.8rem;
            font-weight: 700;
            background: linear-gradient(to right, #818cf8, #c084fc);
            -webkit-background-clip: text;
            -webkit-text-fill-color: transparent;
        }

        .title-area p {
            color: var(--text-muted);
            font-size: 0.95rem;
            margin-top: 0.25rem;
        }

        .btn-print {
            background-color: var(--primary);
            color: white;
            border: none;
            padding: 0.6rem 1.2rem;
            font-weight: 500;
            border-radius: 6px;
            cursor: pointer;
            transition: all 0.2s ease;
        }

        .btn-print:hover {
            background-color: var(--primary-hover);
        }

        /* KPI Dashboard Grid */
        .kpi-grid {
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(220px, 1fr));
            gap: 1.5rem;
            margin-bottom: 2rem;
        }

        .kpi-card {
            background-color: var(--card-bg);
            border: 1px solid var(--border-color);
            border-radius: 12px;
            padding: 1.5rem;
            display: flex;
            flex-direction: column;
            box-shadow: 0 4px 6px -1px rgba(0, 0, 0, 0.1), 0 2px 4px -1px rgba(0, 0, 0, 0.06);
        }

        .kpi-title {
            font-size: 0.85rem;
            font-weight: 600;
            color: var(--text-muted);
            text-transform: uppercase;
            letter-spacing: 0.05em;
            margin-bottom: 0.5rem;
        }

        .kpi-value {
            font-size: 2rem;
            font-weight: 700;
            color: var(--text-main);
        }

        .kpi-sub {
            font-size: 0.8rem;
            color: var(--text-muted);
            margin-top: 0.5rem;
        }

        .text-success { color: var(--success) !important; }
        .text-warning { color: var(--warning) !important; }

        /* Report Grid Layout */
        .report-grid {
            display: grid;
            grid-template-columns: 1fr;
            gap: 2rem;
            margin-bottom: 2rem;
        }

        @media (min-width: 900px) {
            .report-grid {
                grid-template-columns: 3fr 2fr;
            }
        }

        .card {
            background-color: var(--card-bg);
            border: 1px solid var(--border-color);
            border-radius: 12px;
            padding: 1.5rem;
            box-shadow: 0 4px 6px -1px rgba(0, 0, 0, 0.1);
        }

        .card h2 {
            font-size: 1.2rem;
            font-weight: 600;
            margin-bottom: 1.25rem;
            color: var(--text-main);
            border-left: 4px solid var(--primary);
            padding-left: 0.75rem;
        }

        /* Charts styling */
        .chart-container {
            position: relative;
            height: 300px;
            width: 100%;
        }

        /* Table styling */
        .table-responsive {
            width: 100%;
            overflow-x: auto;
        }

        table {
            width: 100%;
            border-collapse: collapse;
            text-align: left;
            font-size: 0.9rem;
        }

        th {
            background-color: rgba(255, 255, 255, 0.03);
            color: var(--text-main);
            font-weight: 600;
            padding: 0.75rem 1rem;
            border-bottom: 2px solid var(--border-color);
        }

        td {
            padding: 0.75rem 1rem;
            border-bottom: 1px solid var(--border-color);
            color: var(--text-muted);
        }

        tr:hover td {
            color: var(--text-main);
            background-color: rgba(255, 255, 255, 0.01);
        }

        .badge {
            display: inline-block;
            padding: 0.25rem 0.6rem;
            border-radius: 9999px;
            font-size: 0.75rem;
            font-weight: 600;
        }

        .badge-success {
            background-color: rgba(16, 185, 129, 0.15);
            color: var(--success);
        }

        .badge-warning {
            background-color: rgba(245, 158, 11, 0.15);
            color: var(--warning);
        }

        .badge-info {
            background-color: rgba(79, 70, 229, 0.15);
            color: #818cf8;
        }

        /* Log step formatting */
        .step-num {
            font-family: monospace;
            background-color: rgba(255, 255, 255, 0.08);
            padding: 0.1rem 0.4rem;
            border-radius: 4px;
        }

        /* Print formatting */
        @media print {
            body {
                background-color: white;
                color: black;
                padding: 1rem;
            }
            .btn-print, header p {
                display: none;
            }
            .kpi-card, .card {
                border: 1px solid #ddd;
                background-color: white;
                color: black;
                box-shadow: none;
            }
            th {
                background-color: #f5f5f5;
                color: black;
                border-bottom: 2px solid #ddd;
            }
            td {
                color: #333;
                border-bottom: 1px solid #ddd;
            }
            .badge-success { background: #e6f7ed; color: #10b981; }
            .badge-warning { background: #fffbeb; color: #d97706; }
            .badge-info { background: #eef2ff; color: #4f46e5; }
            :root {
                --text-main: #111;
                --text-muted: #444;
            }
        }
    </style>
</head>
<body>
    <div class="container">
        <header>
            <div class="title-area">
                <h1>Data Cleaning & Quality Audit Report</h1>
                <p>Generated automatically on <strong>{{ current_time }}</strong> | File: <strong>{{ file_name }}</strong></p>
            </div>
            <button class="btn-print" onclick="window.print()">Print / Export PDF</button>
        </header>

        <!-- KPI dashboard cards -->
        <div class="kpi-grid">
            <div class="kpi-card">
                <span class="kpi-title">Initial Records</span>
                <span class="kpi-value">{{ initial_rows }}</span>
                <span class="kpi-sub">Original dataset rows</span>
            </div>
            <div class="kpi-card">
                <span class="kpi-title">Cleaned Records</span>
                <span class="kpi-value text-success">{{ cleaned_rows }}</span>
                <span class="kpi-sub">Rows retained after filters</span>
            </div>
            <div class="kpi-card">
                <span class="kpi-title">Data Quality Gain</span>
                <span class="kpi-value text-warning">+{{ quality_gain }}%</span>
                <span class="kpi-sub">Decrease in missing values</span>
            </div>
            <div class="kpi-card">
                <span class="kpi-title">Automation Time Saved</span>
                <span class="kpi-value text-success">{{ time_saved }}m</span>
                <span class="kpi-sub">Est. manual work saved</span>
            </div>
        </div>

        <!-- Charts and Metrics grid -->
        <div class="report-grid">
            <!-- Left Side: Audit trail -->
            <div class="card">
                <h2>Automated Cleaning History (Audit Log)</h2>
                <div class="table-responsive">
                    <table>
                        <thead>
                            <tr>
                                <th style="width: 8%">Step</th>
                                <th style="width: 25%">Operation</th>
                                <th style="width: 22%">Column</th>
                                <th style="width: 35%">Audit Action Details</th>
                                <th style="width: 10%">Affected</th>
                            </tr>
                        </thead>
                        <tbody>
                            {% for log in audit_log %}
                            <tr>
                                <td><span class="step-num">{{ log.step }}</span></td>
                                <td><span class="badge badge-info">{{ log.operation }}</span></td>
                                <td><strong>{{ log.column }}</strong></td>
                                <td>{{ log.details }}</td>
                                <td style="text-align: right;">{{ log.rows_affected }}</td>
                            </tr>
                            {% endfor %}
                        </tbody>
                    </table>
                </div>
            </div>

            <!-- Right Side: Quality Chart & Data Profile -->
            <div class="card">
                <h2>Null Value Distribution (Before vs After)</h2>
                <div class="chart-container">
                    <canvas id="qualityChart"></canvas>
                </div>
                
                <h2 style="margin-top: 2rem;">Data Efficiency Stats</h2>
                <div class="table-responsive">
                    <table>
                        <tr>
                            <td>Manual Process Est.</td>
                            <td style="text-align: right;"><strong>{{ manual_time_sec }} seconds</strong></td>
                        </tr>
                        <tr>
                            <td>Automated Pipeline</td>
                            <td style="text-align: right;" class="text-success"><strong>{{ auto_time_sec }} seconds</strong></td>
                        </tr>
                        <tr>
                            <td>Efficiency Ratio</td>
                            <td style="text-align: right;" class="text-warning"><strong>{{ efficiency_ratio }}x Faster</strong></td>
                        </tr>
                    </table>
                </div>
            </div>
        </div>

        <!-- Cleaned Data Sample Preview -->
        <div class="card">
            <h2>Cleaned Data Preview (First 10 Rows)</h2>
            <div class="table-responsive">
                <table>
                    <thead>
                        <tr>
                            {% for col in cleaned_headers %}
                            <th>{{ col }}</th>
                            {% endfor %}
                        </tr>
                    </thead>
                    <tbody>
                        {% for row in preview_rows %}
                        <tr>
                            {% for val in row %}
                            <td>{{ val }}</td>
                            {% endfor %}
                        </tr>
                        {% endfor %}
                    </tbody>
                </table>
            </div>
        </div>
    </div>

    <!-- Chart Configuration Script -->
    <script>
        const ctx = document.getElementById('qualityChart').getContext('2d');
        const qualityChart = new Chart(ctx, {
            type: 'bar',
            data: {
                labels: {{ cols_chart|tojson }},
                datasets: [
                    {
                        label: 'Missing Values Before',
                        data: {{ chart_nulls_before|tojson }},
                        backgroundColor: 'rgba(239, 68, 68, 0.65)',
                        borderColor: 'rgb(239, 68, 68)',
                        borderWidth: 1
                    },
                    {
                        label: 'Missing Values After',
                        data: {{ chart_nulls_after|tojson }},
                        backgroundColor: 'rgba(16, 185, 129, 0.65)',
                        borderColor: 'rgb(16, 185, 129)',
                        borderWidth: 1
                    }
                ]
            },
            options: {
                responsive: true,
                maintainAspectRatio: false,
                plugins: {
                    legend: {
                        labels: {
                            color: '#9ca3af'
                        }
                    }
                },
                scales: {
                    x: {
                        grid: {
                            color: '#2d3748'
                        },
                        ticks: {
                            color: '#9ca3af'
                        }
                    },
                    y: {
                        beginAtZero: true,
                        grid: {
                            color: '#2d3748'
                        },
                        ticks: {
                            color: '#9ca3af',
                            precision: 0
                        }
                    }
                }
            }
        });
    </script>
</body>
</html>
"""
        # Data Quality calculations
        null_total_before = df_before.isnull().sum().sum()
        null_total_after = df_after.isnull().sum().sum()
        
        # Safety for zero division
        if null_total_before > 0:
            quality_gain = round((1 - (null_total_after / null_total_before)) * 100)
        else:
            quality_gain = 0
            
        import datetime
        current_time_str = datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        
        # Prepare sample data preview
        cleaned_headers = df_after.columns.tolist()
        # Take first 10 rows, convert timestamps/floats to string for rendering
        preview_df = df_after.head(10).copy()
        for c in preview_df.columns:
            if pd.api.types.is_datetime64_any_dtype(preview_df[c]):
                preview_df[c] = preview_df[c].dt.strftime('%Y-%m-%d')
            else:
                # Limit float decimals
                preview_df[c] = preview_df[c].apply(lambda x: f"{x:.2f}" if isinstance(x, float) and not pd.isna(x) else x)
        
        preview_rows = preview_df.fillna("").values.tolist()
        
        # Render Jinja Template
        template = jinja2.Template(html_template)
        html_rendered = template.render(
            current_time=current_time_str,
            file_name=cleaner.file_name,
            initial_rows=df_before.shape[0],
            cleaned_rows=df_after.shape[0],
            quality_gain=quality_gain,
            time_saved=eff["time_saved_mins"],
            audit_log=cleaner.get_audit_log(),
            cols_chart=cols_chart,
            chart_nulls_before=chart_nulls_before,
            chart_nulls_after=chart_nulls_after,
            manual_time_sec=eff["est_manual_time_sec"],
            auto_time_sec=round(eff["est_auto_time_sec"], 2),
            efficiency_ratio=eff["efficiency_ratio"],
            cleaned_headers=cleaned_headers,
            preview_rows=preview_rows
        )
        
        os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
        with open(output_path, 'w', encoding='utf-8') as f:
            f.write(html_rendered)
            
        print(f"HTML report successfully written to '{output_path}'.")
