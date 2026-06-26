import pandas as pd
import numpy as np
import os

def create_messy_data(filename="messy_sales_data.csv"):
    np.random.seed(42)
    rows = 100
    
    # 1. Transaction IDs (with duplicates)
    tx_ids = [f"TX{1000 + i}" for i in range(rows - 10)]
    # Repeat some IDs to create duplicate rows
    tx_ids = tx_ids + tx_ids[:10]
    
    # 2. Customer names (with leading/trailing spaces, mixed case, and nulls)
    names = [
        "John Doe", "jane smith ", " ALBERT EINSTEIN", "marie curie", 
        "ada lovelace", "Nikola Tesla", "Isaac Newton", "Galileo Galilei",
        "Charles Darwin", "Richard Feynman"
    ]
    customer_names = np.random.choice(names, size=rows)
    # Inject some casing variations and whitespaces
    customer_names = [
        name.lower() if i % 4 == 0 else (name.upper() if i % 4 == 1 else name) 
        for i, name in enumerate(customer_names)
    ]
    # Inject some nulls
    customer_names = [np.nan if i % 15 == 0 else name for i, name in enumerate(customer_names)]
    
    # 3. Product category (with typos and inconsistencies)
    categories = ["Electronics", "Clothing", "Home & Kitchen", "Books", "Sports"]
    prod_categories = np.random.choice(categories, size=rows)
    # Make some lowercase, uppercase, or abbreviated
    prod_categories = [
        cat.lower() if i % 5 == 0 else (cat.upper() if i % 5 == 1 else (cat + "   " if i % 5 == 2 else cat))
        for i, cat in enumerate(prod_categories)
    ]
    
    # 4. Sale amount (as strings with currency signs, commas, and nulls)
    base_amounts = np.random.uniform(10.0, 1500.0, size=rows)
    sale_amounts = []
    for i, amt in enumerate(base_amounts):
        if i % 12 == 0:
            sale_amounts.append(np.nan)
        elif i == 42: # Inject outlier
            sale_amounts.append("$25,000.00")
        elif i % 3 == 0:
            sale_amounts.append(f"${amt:,.2f}")
        elif i % 3 == 1:
            sale_amounts.append(f"{amt:.2f}")
        else:
            sale_amounts.append(f"$ {amt:.1f}")
            
    # 5. Transaction dates (inconsistent formats and nulls)
    date_options = [
        "2026-05-01", "05/12/2026", "2026.06.15", "10-Jul-2026", 
        "2026/08/20", "25-09-2026", "Oct 05, 2026"
    ]
    dates = []
    for i in range(rows):
        if i % 14 == 0:
            dates.append(np.nan)
        else:
            # Pick a format
            fmt = date_options[i % len(date_options)]
            # Add some slight offset
            dates.append(fmt)
            
    # 6. Quantity (floats instead of ints, negative numbers, nulls)
    quantities = []
    for i in range(rows):
        if i % 18 == 0:
            quantities.append(np.nan)
        elif i == 7:
            quantities.append(-5.0) # Invalid negative quantity
        elif i % 4 == 0:
            quantities.append(float(np.random.randint(1, 10)))
        else:
            quantities.append(np.random.randint(1, 10))
            
    # 7. Country (whitespaces, abbreviations, and nulls)
    countries = ["United States", "Canada", "United Kingdom", "Germany", "France"]
    country_vals = []
    for i in range(rows):
        if i % 20 == 0:
            country_vals.append(np.nan)
        else:
            c = countries[i % len(countries)]
            if i % 5 == 0:
                c = c.upper() + "  "
            elif i % 5 == 1:
                c = " " + c.lower()
            elif i % 5 == 2:
                c = "USA" if c == "United States" else ("UK" if c == "United Kingdom" else c)
            country_vals.append(c)

    # Compile DataFrame
    df = pd.DataFrame({
        "TransactionID": tx_ids,
        "CustomerName": customer_names,
        "Category": prod_categories,
        "SaleAmount": sale_amounts,
        "TransactionDate": dates,
        "Quantity": quantities,
        "Country": country_vals
    })
    
    # Save to CSV
    df.to_csv(filename, index=False)
    print(f"Sample messy dataset successfully generated and saved to '{filename}'. Shape: {df.shape}")

if __name__ == "__main__":
    create_messy_data()
