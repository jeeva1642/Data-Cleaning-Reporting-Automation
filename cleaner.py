import pandas as pd
import numpy as np
import re

class DataCleaner:
    """
    A class for profiling, cleaning, and auditing data transformations on CSV or Excel files.
    """
    def __init__(self):
        self.df_raw = None
        self.df = None
        self.audit_log = []
        self.file_name = ""
        
    def load_data(self, file_path_or_buffer, file_name="Dataset"):
        """
        Loads data from CSV or Excel file.
        """
        self.file_name = file_name
        # Check file type based on extension or signature
        if str(file_name).endswith(('.xlsx', '.xls')):
            self.df_raw = pd.read_excel(file_path_or_buffer)
        else:
            self.df_raw = pd.read_csv(file_path_or_buffer)
            
        self.df = self.df_raw.copy()
        self.audit_log = []
        self._log_action("Load", "All Columns", f"Loaded dataset with {self.df.shape[0]} rows and {self.df.shape[1]} columns.")
        
    def _log_action(self, step, column, details, rows_affected=0):
        """
        Internal method to log actions.
        """
        self.audit_log.append({
            "step": len(self.audit_log) + 1,
            "operation": step,
            "column": column,
            "details": details,
            "rows_affected": rows_affected
        })

    def profile_data(self, dataframe=None):
        """
        Performs data profiling and returns summary metrics.
        """
        target_df = self.df if dataframe is None else dataframe
        if target_df is None:
            return {}
            
        profile = {
            "shape": target_df.shape,
            "duplicate_rows": int(target_df.duplicated().sum()),
            "total_nulls": int(target_df.isnull().sum().sum()),
            "columns": []
        }
        
        for col in target_df.columns:
            null_count = int(target_df[col].isnull().sum())
            null_pct = float(null_count / len(target_df)) * 100
            dtype = str(target_df[col].dtype)
            unique_count = int(target_df[col].nunique())
            
            col_info = {
                "name": col,
                "dtype": dtype,
                "null_count": null_count,
                "null_pct": null_pct,
                "unique_count": unique_count,
                "sample_values": target_df[col].dropna().head(3).tolist()
            }
            profile["columns"].append(col_info)
            
        return profile

    def remove_duplicates(self, subset=None, keep='first'):
        """
        Removes duplicate rows.
        """
        if self.df is None:
            return
            
        before_rows = len(self.df)
        self.df = self.df.drop_duplicates(subset=subset, keep=keep)
        after_rows = len(self.df)
        removed = before_rows - after_rows
        
        subset_str = "all columns" if subset is None else f"subset: {subset}"
        self._log_action(
            "Remove Duplicates", 
            "All Columns" if subset is None else str(subset), 
            f"Removed {removed} duplicate rows (keeping '{keep}' instance) using {subset_str}.",
            rows_affected=removed
        )
        return removed

    def impute_missing(self, column, strategy='mean', fill_value=None):
        """
        Imputes missing values in a column using various strategies:
        'mean', 'median', 'mode', 'constant', 'drop_rows', 'ffill', 'bfill'
        """
        if self.df is None or column not in self.df.columns:
            return 0
            
        null_count = int(self.df[column].isnull().sum())
        if null_count == 0:
            return 0
            
        if strategy == 'mean':
            val = self.df[column].mean()
            self.df[column] = self.df[column].fillna(val)
            detail_msg = f"Imputed {null_count} nulls with mean value: {val:.2f}"
        elif strategy == 'median':
            val = self.df[column].median()
            self.df[column] = self.df[column].fillna(val)
            detail_msg = f"Imputed {null_count} nulls with median value: {val:.2f}"
        elif strategy == 'mode':
            mode_series = self.df[column].mode()
            val = mode_series[0] if not mode_series.empty else None
            self.df[column] = self.df[column].fillna(val)
            detail_msg = f"Imputed {null_count} nulls with mode value: {val}"
        elif strategy == 'constant':
            self.df[column] = self.df[column].fillna(fill_value)
            detail_msg = f"Imputed {null_count} nulls with constant value: {fill_value}"
        elif strategy == 'ffill':
            self.df[column] = self.df[column].ffill()
            detail_msg = f"Filled {null_count} nulls using forward fill"
        elif strategy == 'bfill':
            self.df[column] = self.df[column].bfill()
            detail_msg = f"Filled {null_count} nulls using backward fill"
        elif strategy == 'drop_rows':
            before_len = len(self.df)
            self.df = self.df.dropna(subset=[column])
            after_len = len(self.df)
            null_count = before_len - after_len
            detail_msg = f"Dropped {null_count} rows containing missing values in this column"
        else:
            raise ValueError(f"Unknown imputation strategy: {strategy}")
            
        self._log_action("Impute Missing", column, detail_msg, rows_affected=null_count)
        return null_count

    def standardize_text(self, column, method='trim_lower'):
        """
        Cleans and standardizes text strings:
        'trim', 'lower', 'upper', 'title', 'trim_lower', 'remove_special'
        """
        if self.df is None or column not in self.df.columns:
            return 0
            
        series = self.df[column].astype(str)
        # Check if nulls exist (exclude them from conversion or restore later)
        null_mask = self.df[column].isnull()
        
        before_series = series.copy()
        
        if 'trim' in method:
            series = series.str.strip()
        if 'lower' in method:
            series = series.str.lower()
        if 'upper' in method:
            series = series.str.upper()
        if 'title' in method:
            series = series.str.title()
        if method == 'remove_special':
            # Keep alphanumeric and spaces only
            series = series.apply(lambda x: re.sub(r'[^a-zA-Z0-9\s]', '', x))
            series = series.str.strip()
            
        # Re-apply nulls
        self.df[column] = series
        self.df.loc[null_mask, column] = np.nan
        
        # Calculate how many values were actually changed
        modified_mask = (before_series != series) & (~null_mask)
        modified_count = int(modified_mask.sum())
        
        self._log_action("Standardize Text", column, f"Standardized using method '{method}'.", rows_affected=modified_count)
        return modified_count

    def clean_numeric(self, column):
        """
        Cleans numeric values represented as strings (stripping currency signs, commas, spaces).
        """
        if self.df is None or column not in self.df.columns:
            return 0
            
        # Check before state
        before_col = self.df[column].copy()
        
        def parser(val):
            if pd.isna(val):
                return np.nan
            # If it's already numeric, return it
            if isinstance(val, (int, float)):
                return float(val)
            s = str(val).strip()
            # Remove currency signs ($ € £), commas, percentage signs
            s = re.sub(r'[\$\,\€\£\%\s]', '', s)
            try:
                return float(s)
            except ValueError:
                return np.nan
                
        self.df[column] = self.df[column].apply(parser)
        
        # Count failures or conversions
        changed_mask = (before_col.astype(str) != self.df[column].astype(str)) & (self.df[column].notnull())
        converted_count = int(changed_mask.sum())
        
        self._log_action("Clean Numeric Data", column, "Stripped currency symbols, formatting commas, and cast to Float.", rows_affected=converted_count)
        return converted_count

    def parse_dates(self, column):
        """
        Parses inconsistent date representations in a column into standard YYYY-MM-DD.
        """
        if self.df is None or column not in self.df.columns:
            return 0
            
        before_col = self.df[column].copy()
        
        # Standardize using pandas to_datetime with format='mixed'
        self.df[column] = pd.to_datetime(self.df[column], errors='coerce', format='mixed')
        
        # Count successful conversions
        success_count = int((before_col.notnull() & self.df[column].notnull()).sum())
        nullified_count = int((before_col.notnull() & self.df[column].isnull()).sum())
        
        detail = f"Standardized dates. Successfully parsed {success_count} fields."
        if nullified_count > 0:
            detail += f" Coerced {nullified_count} unparseable fields to NaT (null)."
            
        self._log_action("Standardize Dates", column, detail, rows_affected=success_count)
        return success_count

    def filter_outliers(self, column, threshold=1.5, action='drop'):
        """
        Detects outliers in a numerical column using the IQR method.
        action options: 'drop' (removes rows), 'clip' (clips to bounds), 'flag' (keeps rows, but does not alter - only log)
        """
        if self.df is None or column not in self.df.columns:
            return 0
            
        # Ensure column is numeric
        if not pd.api.types.is_numeric_dtype(self.df[column]):
            # Try cleaning first
            self.clean_numeric(column)
            
        series = self.df[column].dropna()
        if len(series) < 4:
            return 0 # Not enough data to calculate IQR
            
        q1 = series.quantile(0.25)
        q3 = series.quantile(0.75)
        iqr = q3 - q1
        lower_bound = q1 - threshold * iqr
        upper_bound = q3 + threshold * iqr
        
        outliers_mask = (self.df[column] < lower_bound) | (self.df[column] > upper_bound)
        outliers_count = int(outliers_mask.sum())
        
        if outliers_count == 0:
            self._log_action("Filter Outliers", column, f"No outliers detected in column (threshold={threshold}).", rows_affected=0)
            return 0
            
        if action == 'drop':
            self.df = self.df[~outliers_mask]
            detail_msg = f"Dropped {outliers_count} outlier rows outside [{lower_bound:.2f}, {upper_bound:.2f}] (IQR threshold={threshold})."
        elif action == 'clip':
            self.df[column] = self.df[column].clip(lower=lower_bound, upper=upper_bound)
            detail_msg = f"Clipped {outliers_count} outlier values to IQR limits [{lower_bound:.2f}, {upper_bound:.2f}]."
        else: # flag
            detail_msg = f"Flagged {outliers_count} outliers outside bounds [{lower_bound:.2f}, {upper_bound:.2f}], no action taken."
            
        self._log_action("Filter Outliers", column, detail_msg, rows_affected=outliers_count)
        return outliers_count

    def get_audit_log(self):
        """
        Returns audit log list of dictionaries.
        """
        return self.audit_log

    def get_efficiency_metrics(self):
        """
        Estimates automation efficiency and time saved based on operations performed.
        """
        # Manual time estimate per operation in seconds
        time_estimates = {
            "Load": 15,
            "Remove Duplicates": 120,
            "Impute Missing": 180,
            "Standardize Text": 240,
            "Clean Numeric Data": 300,
            "Standardize Dates": 300,
            "Filter Outliers": 240
        }
        
        total_manual_time = 0
        steps_executed = 0
        
        for log in self.audit_log:
            op = log["operation"]
            if op in time_estimates:
                total_manual_time += time_estimates[op]
                # Scale manual time slightly based on rows affected for repetitive edits
                if log["rows_affected"] > 0:
                    total_manual_time += min(log["rows_affected"] * 0.5, 600) # Cap extra time at 10 mins per step
                steps_executed += 1
                
        # Automation time is negligible (say, 0.5 seconds per step plus a 1-second overhead)
        auto_time = 1.0 + (steps_executed * 0.1)
        time_saved_sec = max(0, total_manual_time - auto_time)
        
        return {
            "steps_automated": steps_executed,
            "est_manual_time_sec": total_manual_time,
            "est_auto_time_sec": auto_time,
            "time_saved_mins": round(time_saved_sec / 60, 2),
            "efficiency_ratio": round(total_manual_time / max(0.1, auto_time), 1)
        }
