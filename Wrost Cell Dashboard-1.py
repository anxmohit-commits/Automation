import pandas as pd
import os
import glob
import logging
import time
from datetime import datetime, timedelta
 
# --- STEP-BY-STEP ICONS & HEADER ---
def show_header():
    os.system('cls' if os.name == 'nt' else 'clear')
    header = """
    ╔══════════════════════════════════════════════════╗
    ║        ⚡ NGOR NETWORK AUTOMATION SYSTEM v2      ║
    ║        🌐 Status: [ ACTIVE ]                     ║
    ╚══════════════════════════════════════════════════╝
    """
    print(header)
 
def print_step(icon, message):
    print(f" {icon} {message}...", end="", flush=True)
    time.sleep(0.4)
    print("  ✅ [DONE]")
 
# --- PATH CONFIGURATION ---
INPUT_FOLDER = r"D:\Automation\One_Outage\Output\Daily_Combined_Dump"
OUTPUT_FOLDER = r"D:\Automation -2\Worst Cells (Outage greater than 24hrs in MTD)\INPUT"
LOG_DIR = r"D:\Automation -2\Worst Cells (Outage greater than 24hrs in MTD)\Auto"
 
# Ensure directories exist
for folder in [LOG_DIR, OUTPUT_FOLDER]:
    if not os.path.exists(folder):
        os.makedirs(folder)
 
# Setup Logging
log_file = os.path.join(LOG_DIR, f"Execution_{datetime.now().strftime('%Y-%m-%d')}.txt")
logging.basicConfig(filename=log_file, level=logging.INFO, format='%(asctime)s - %(message)s')
 
try:
    show_header()
    logging.info("Automation process triggered.")
 
 # STEP 1: SCANNING
    print_step("🔍", "Scanning for latest 'Date Modified' file")
    files = glob.glob(os.path.join(INPUT_FOLDER, "*.xlsx"))
    if not files:
        logging.error("Input folder is empty.")
        raise FileNotFoundError("❌ Error: No files found in Input folder!")
   
    latest_file = max(files, key=os.path.getmtime)
    print(f"    📂 Source: {os.path.basename(latest_file)}")
 
    # STEP 2: DATE CALCULATION (Naya Dynamic Logic)
    print_step("📅", "Calculating date from input file name")
    
    import re
    file_name = os.path.basename(latest_file)
    date_match = re.search(r'\d{2}-\d{2}-\d{4}', file_name)
    
    if date_match:
        date_obj = datetime.strptime(date_match.group(0), "%d-%m-%Y")
        formatted_date = date_obj.strftime("%d-%b-%Y")
    else:
        formatted_date = (datetime.now() - timedelta(days=1)).strftime("%d-%b-%Y")
        
    output_filename = f"Cell_Outage_Report_{formatted_date}.xlsx"
    output_path = os.path.join(OUTPUT_FOLDER, output_filename)
    # yesterday = datetime.now() - timedelta(days=1)
    # formatted_date = yesterday.strftime("%d-%b-%Y")
    output_filename = f"Cell_Outage_Report_{formatted_date}.xlsx"
    output_path = os.path.join(OUTPUT_FOLDER, output_filename)
 
    # STEP 3: LOADING
    print_step("⚙️ ", "Loading Excel data into memory")
    df = pd.read_excel(latest_file)
 
    # STEP 4: CLEANING
    print_step("🧹", "Cleaning headers and filtering Outage >= 60")
    df.columns = df.columns.str.strip()
    target_col = 'Duration of Cell Outage Minutes'
    df[target_col] = pd.to_numeric(df[target_col], errors='coerce').fillna(0)
    df_high = df[df[target_col] >= 60].copy()
 
    # Tech columns configuration
    tech_columns = [
        ('Cell ID - 2G', '2G'), ('Cell ID - 4G TDD', '4G TDD'),
        ('Cell ID - 4G FDD', '4G FDD'), ('Cell ID - 5G', '5G')
    ]
 
    # STEP 5: DATA MAPPING
    print_step("🔗", "Mapping technology sites and Cell IDs")
    final_rows = []
    for index, row in df_high.iterrows():
        for col_name, tech_label in tech_columns:
            if col_name in df.columns and pd.notna(row[col_name]):
                sites = str(row[col_name]).split(',')
                for site in sites:
                    site = site.strip()
                    if site:
                        final_rows.append({
                            'Circle': row['Circle'],
                            'Date': row['Date'],
                            'Physical ID': row.get('Physical ID', None), # Physical ID column added here
                            'Technology': tech_label,
                            'Cell Name': site,
                            'Duration of Cell Outage Minutes': row[target_col]
                        })
 
    df_filtered_cases = pd.DataFrame(final_rows)
 
    # STEP 6: SUMMARY
    print_step("📊", "Generating summary and date headers")
    if not df_filtered_cases.empty:
        sample_date = pd.to_datetime(df_filtered_cases['Date'].iloc[0])
        date_header = sample_date.strftime('%d-%b-%Y').lstrip('0')
        # Added 'Physical ID' in groupby to include it in summary sheet safely
        df_unique_summary = df_filtered_cases.groupby(['Circle', 'Physical ID', 'Technology', 'Cell Name'], as_index=False).agg({
            'Duration of Cell Outage Minutes': 'sum'
        })
        df_unique_summary = df_unique_summary.rename(columns={'Duration of Cell Outage Minutes': date_header})
    else:
        df_unique_summary = pd.DataFrame()
 
    # STEP 7: EXPORT
    print_step("💾", "Exporting final report to Output folder")
    with pd.ExcelWriter(output_path) as writer:
        df_filtered_cases.to_excel(writer, sheet_name='Filtered_Cases', index=False)
        if not df_unique_summary.empty:
            df_unique_summary.to_excel(writer, sheet_name='Date_Wise_Summary', index=False)
 
    print("\n" + "═"*52)
    print(f" 🎉 SUCCESS: {output_filename} generated!")
    print("═"*52)
    logging.info(f"Successfully processed {output_filename}")
   
    print("\nClosing window in 2 seconds...")
    time.sleep(2)
 
except Exception as e:
    print(f"\n 🛑 [CRITICAL ERROR]: {str(e)}")
    logging.error(f"Error: {str(e)}", exc_info=True)
    print("\nError occurred. Window close in 2 seconds...")
    time.sleep(2)
