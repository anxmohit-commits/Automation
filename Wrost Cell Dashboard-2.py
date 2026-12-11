import pandas as pd
import os
import calendar
import glob
import re  # <-- Added for date extraction
from datetime import datetime, timedelta
 
# --- 1. CONFIGURATION (D-DRIVE PATHS) ---
input_folder = r"D:\Automation -2\Worst Cells (Outage greater than 24hrs in MTD)\INPUT"
old_master_folder = r"D:\Automation -2\Worst Cells (Outage greater than 24hrs in MTD)\OUTPUT"
output_folder = r"D:\Automation -2\Worst Cells (Outage greater than 24hrs in MTD)\OUTPUT"
 
# --- 2. DYNAMIC INPUT READING (Latest by System Date Modified) ---
print(f"📖 Searching for latest Input File in: {input_folder}")
input_files = glob.glob(os.path.join(input_folder, "*.xlsx"))
if not input_files:
    print(f"❌ Error: No .xlsx input file found in {input_folder}")
    exit()
 
latest_input = max(input_files, key=os.path.getmtime)
input_file_name = os.path.basename(latest_input)
print(f"✅ Using Input File: {input_file_name}")
 
# --- 3. DYNAMIC DATE EXTRACTION FROM INPUT FILE ---
# Yeh line file name me se date (e.g. 19-Jul-2026) extract karegi
date_match = re.search(r'\d{1,2}-[A-Za-z]{3}-\d{4}', input_file_name)
 
if date_match:
    date_str = date_match.group(0)
else:
    # Fallback agar file name me date na mile
    yesterday = datetime.now() - timedelta(days=1)
    date_str = yesterday.strftime("%d-%b-%Y")
 
# Output Filename Base
base_file_name = f"Worst Cells (Outage greater than 24hrs in MTD) - {date_str}"
print(f"🚀 Starting Automation for Date: {date_str}...")
 
try:
    df_new = pd.read_excel(latest_input, sheet_name='Date_Wise_Summary')
    if 'MTD' in df_new.columns:
        df_new = df_new.drop(columns=['MTD'])
except Exception as e:
    print(f"❌ Error reading Input File: {e}")
    exit()
 
# --- 4. DYNAMIC MASTER READING (Latest by System Date Modified) ---
print(f"📖 Searching for latest Master in: {old_master_folder}")
df_old = pd.DataFrame()
master_files = [f for f in glob.glob(os.path.join(old_master_folder, "*.*")) if f.lower().endswith(('.xlsx', '.csv'))]
 
if master_files:
    latest_master = max(master_files, key=os.path.getmtime)
    print(f"📄 Latest Master Found: {os.path.basename(latest_master)}")
   
    try:
        if latest_master.lower().endswith('.csv'):
            df_old = pd.read_csv(latest_master, low_memory=False)
        else:
            df_old = pd.read_excel(latest_master, sheet_name='Date_Wise_Summary')
       
        if not df_old.empty:
            to_drop = [c for c in ['MTD', 'Is Cell down >24 hour previous day', 'Extrapolated CMO IF >24 hour'] if c in df_old.columns]
            df_old = df_old.drop(columns=to_drop)
    except Exception as e:
        print(f"⚠️ Error reading master: {e}")
else:
    print("⚠️ No previous master found. Starting fresh.")
 
# --- 5. PROCESSING & MERGING ---
print("⚙️ Processing calculations...")
if df_old.empty:
    df_merged = df_new
else:
    df_merged = pd.merge(df_old, df_new, on=['Circle', 'Technology','Physical ID', 'Cell Name'], how='outer')
 
date_cols = [c for c in df_merged.columns if c not in ['Circle', 'Technology', 'Physical ID', 'Cell Name']]
df_merged[date_cols] = df_merged[date_cols].fillna(0)
 
# Calculations
df_merged['MTD'] = df_merged[date_cols].sum(axis=1).apply(lambda x: ">24hr." if x >= 1440 else "")
df_merged['Is Cell down >24 hour previous day'] = df_merged[date_cols[-1]].apply(lambda x: "Yes" if x > 1435 else "No")
 
now = datetime.now()
days_in_current_month = calendar.monthrange(now.year, now.month)[1]
df_merged['Extrapolated CMO IF >24 hour'] = (df_merged[date_cols].mean(axis=1) * days_in_current_month).apply(lambda x: "Yes" if x > 1440 else "No")
 
# Column Sequence
cols = list(df_merged.columns)
for i, col_name in enumerate(['MTD', 'Is Cell down >24 hour previous day', 'Extrapolated CMO IF >24 hour']):
    cols.insert(3 + i, cols.pop(cols.index(col_name)))
df_merged = df_merged[cols]
 
# --- 6. SMART SAVING (10 Lakh Row Logic) ---
row_count = len(df_merged)
print(f"📊 Total Rows: {row_count}")
 
if row_count > 1000000:
    final_path = os.path.join(output_folder, f"{base_file_name}.csv")
    df_merged.to_csv(final_path, index=False, encoding='utf-8-sig')
    print(f"⚠️ Row limit exceeded. Saved as CSV.")
else:
    final_path = os.path.join(output_folder, f"{base_file_name}.xlsx")
    with pd.ExcelWriter(final_path, engine='xlsxwriter') as writer:
        df_merged.to_excel(writer, sheet_name='Date_Wise_Summary', index=False)
        workbook  = writer.book
        worksheet = writer.sheets['Date_Wise_Summary']
        header_fmt = workbook.add_format({'bold': True, 'bg_color': '#FFFF00', 'border': 1, 'align': 'center'})
        for col_num, value in enumerate(df_merged.columns.values):
            worksheet.write(0, col_num, value, header_fmt)
            worksheet.set_column(col_num, col_num, 18)
 
print("-" * 60)
print(f"✅ Success! Report Saved as:\n📍 {os.path.basename(final_path)}")
print(f"📂 Location: {output_folder}")
print("-" * 60)
