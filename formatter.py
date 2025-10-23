import pandas as pd
import numpy as np

# Define the input and output filenames
# 1. CORRECTED FILENAME:
INPUT_FILE = 'Mechnical-CPD.xlsx' 
OUTPUT_FILE = 'Monthly_Cost_Summary_2025_CPD.xlsx' 

def get_category(description):
    """Categorizes an item based on keywords in its description."""
    if not isinstance(description, str):
        return 'Uncategorized'
        
    desc_lower = description.lower()
    
    # Your specified logic
    if 'grease' in desc_lower or 'oil' in desc_lower:
        return 'Grease & Oil'
    if 'bearing' in desc_lower or 'belt' in desc_lower:
        return 'Bearings & belts'
    if 'pump' in desc_lower:
        return 'Pumps'
    if 'gearbox' in desc_lower or 'chain' in desc_lower or 'conveyor' in desc_lower:
        return 'Gearbox chains, conveyors, chuks, belts'
    if 'cylinder' in desc_lower:
        return 'Cylinders (pneumatic & double acting)'
    if 'regulator' in desc_lower or 'manifold' in desc_lower or 'valve' in desc_lower:
        return 'Regulators, manifold, jam follower, valves, pipes pusher e.g.'
    if 'fabrication' in desc_lower:
        return 'Fabrication work from workshop'
    if 'mechanical' in desc_lower:
        return 'General Mechanical'
    return 'Uncategorized'

print(f"--- Running Final Summary Generation ---")
print(f"Reading {INPUT_FILE}...")

# --- 1. Load the Data ---
try:
    # 2. CORRECTED FUNCTION:
    df = pd.read_excel(INPUT_FILE) 
except FileNotFoundError:
    print(f"--- ERROR: File not found: '{INPUT_FILE}' ---")
    exit()
except Exception as e:
    print(f"An error occurred reading the Excel file: {e}")
    exit()

# --- 2. Clean and Prepare Data ---
try:
    df['Posting Date'] = pd.to_datetime(df['Posting Date'])
except Exception as e:
    print(f"Error converting 'Posting Date' column. Make sure it exists and is formatted correctly.")
    exit()
    
df['Month-Year'] = df['Posting Date'].dt.to_period('M')

if 'Val.in rep.cur.' not in df.columns:
    print("--- ERROR ---")
    print("Could not find the 'Val.in rep.cur.' column.")
    print("Please check the exact column name in your Excel file.")
    exit()

if df['Val.in rep.cur.'].dtype == 'object':
    df['Val.in rep.cur.'] = df['Val.in rep.cur.'].astype(str).str.replace(',', '')

df['Value'] = pd.to_numeric(df['Val.in rep.cur.'], errors='coerce').fillna(0)
print("Data cleaning and preparation complete.")

# --- 3. Apply Grouping Logic ---
df['Category'] = df['Material Description'].apply(get_category)
df.loc[df['Category'] == 'Uncategorized', 'Category'] = df['Cost element descr.'].apply(get_category)
print("Categorization complete.")

# --- 4. Group and Aggregate Data ---
print("Grouping and aggregating data...")
df_summary = df.groupby(['Category', 'Month-Year'])['Value'].sum().reset_index()

# --- 5. Pivot Data to Match Target Format ---
print("Pivoting data...")
df_pivot = df_summary.pivot_table(index='Category', columns='Month-Year', values='Value', aggfunc='sum').fillna(0)
df_pivot['Total (Jan-May 2025)'] = df_pivot.sum(axis=1)
df_pivot = df_pivot.sort_values(by='Total (Jan-May 2025)', ascending=False)
df_pivot.loc['Sub-Total, Rs.'] = df_pivot.sum()

# --- 6. Save to New Excel File ---
try:
    # Use float_format to preserve precision in Excel
    df_pivot.to_excel(OUTPUT_FILE, float_format="%.2f")
    print(f"\n--- SUCCESS! ---")
    print(f"Successfully created '{OUTPUT_FILE}' with precise values.")
    print("\n--- Summary (Jan-25 to May-25) ---")
    print(df_pivot.to_markdown(floatfmt=",.2f"))

except PermissionError:
    print(f"\n--- ERROR ---")
    print(f"Could not save '{OUTPUT_FILE}'. Please close it if it's open.")
except Exception as e:
    print(f"\nAn error occurred while saving: {e}")