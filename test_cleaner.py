import os
import pandas as pd
from cleaner import DataCleaner
from reporter import ReportGenerator

def test_pipeline():
    print("=== STARTING PIPELINE TEST ===")
    
    # 1. Initialize cleaner
    cleaner = DataCleaner()
    
    # Check that sample dataset exists
    csv_file = "messy_sales_data.csv"
    if not os.path.exists(csv_file):
        raise FileNotFoundError(f"Missing test file: {csv_file}. Please run generate_sample_data.py first.")
        
    # 2. Load data
    cleaner.load_data(csv_file, file_name="messy_sales_data.csv")
    print(f"Loaded shape: {cleaner.df.shape}")
    
    # Profile before cleaning
    profile_before = cleaner.profile_data()
    print(f"Initial Duplicates: {profile_before['duplicate_rows']}")
    print(f"Initial Nulls: {profile_before['total_nulls']}")
    
    # 3. Apply cleaning steps
    # A. Remove duplicate rows based on TransactionID (keeping first)
    removed_dupes = cleaner.remove_duplicates(subset=["TransactionID"], keep="first")
    print(f"Removed {removed_dupes} duplicates.")
    
    # B. Standardize Text casing & spaces
    cleaner.standardize_text("CustomerName", method="trim_title")
    cleaner.standardize_text("Category", method="trim_title")
    cleaner.standardize_text("Country", method="trim_upper")
    
    # C. Handle missing customer names with Constant
    cleaner.impute_missing("CustomerName", strategy="constant", fill_value="Walk-in Customer")
    
    # D. Clean Numeric columns (e.g., currency symbols to float)
    cleaner.clean_numeric("SaleAmount")
    
    # E. Impute missing sale amounts with Median
    cleaner.impute_missing("SaleAmount", strategy="median")
    
    # F. Standardize Dates
    cleaner.parse_dates("TransactionDate")
    cleaner.impute_missing("TransactionDate", strategy="ffill") # fill missing dates
    cleaner.impute_missing("TransactionDate", strategy="bfill") # handle leading missing dates if any
    
    # G. Quantities (handle invalid values and missing values)
    # Convert negative quantity to absolute (let's do that manually or through custom cleaning)
    if "Quantity" in cleaner.df.columns:
        # Resolve negative quantities
        neg_mask = cleaner.df["Quantity"] < 0
        if neg_mask.sum() > 0:
            cleaner.df.loc[neg_mask, "Quantity"] = cleaner.df.loc[neg_mask, "Quantity"].abs()
            cleaner._log_action("Fix Quantity Signs", "Quantity", f"Converted {neg_mask.sum()} negative quantities to positive.", rows_affected=int(neg_mask.sum()))
            
        cleaner.impute_missing("Quantity", strategy="mode")
        
    # H. Impute missing Country with Mode
    cleaner.impute_missing("Country", strategy="mode")
    
    # I. Filter Outliers in SaleAmount (drop extreme outliers)
    outliers_removed = cleaner.filter_outliers("SaleAmount", threshold=1.5, action="drop")
    print(f"Removed {outliers_removed} outliers.")
    
    # Profile after cleaning
    profile_after = cleaner.profile_data()
    print("\n=== CLEANING RESULTS ===")
    print(f"Cleaned shape: {cleaner.df.shape}")
    print(f"Remaining Duplicates: {profile_after['duplicate_rows']}")
    print(f"Remaining Nulls: {profile_after['total_nulls']}")
    
    # Assertions
    assert profile_after['duplicate_rows'] == 0, "Duplicates remain!"
    assert profile_after['total_nulls'] == 0, f"Nulls remain! {profile_after['total_nulls']} nulls found."
    print("Assertions passed: Duplicates = 0, Nulls = 0.")
    
    # 4. Generate Reports
    excel_path = "reports/cleaned_sales_report.xlsx"
    html_path = "reports/cleaned_sales_report.html"
    
    print("\nGenerating Excel report...")
    ReportGenerator.generate_excel_report(cleaner, excel_path)
    
    print("Generating HTML report...")
    ReportGenerator.generate_html_report(cleaner, html_path)
    
    # Check if files exist
    assert os.path.exists(excel_path), "Excel report file was not created!"
    assert os.path.exists(html_path), "HTML report file was not created!"
    
    # Show efficiency
    eff = cleaner.get_efficiency_metrics()
    print("\n=== PIPELINE EFFICIENCY METRICS ===")
    print(f"Steps Automated: {eff['steps_automated']}")
    print(f"Estimated Manual Time: {eff['time_saved_mins']} minutes")
    print(f"Automated Pipeline Time: {eff['est_auto_time_sec']:.2f} seconds")
    print(f"Speed Improvement: {eff['efficiency_ratio']}x Faster")
    print("=== PIPELINE TEST PASSED SUCCESSFULLY ===")

if __name__ == "__main__":
    test_pipeline()
