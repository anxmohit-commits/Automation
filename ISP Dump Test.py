import pandas as pd
import os
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Border, Side, Alignment, Font

def run_perfect_automation():
    # 1. FIXED HEADERS SETUP (Total 28)
    output_headers = [
        'Circle', 'Type', 'Domain', 'TT Number', 'Status', 
        'created_date', 'actual_incident_time', 'reported_date', 'Modification Date', 
        'Area', 'City', 'op_categorization_tier1', 'op_categorization_tier2', 
        'op_categorization_tier3', 'assigned_group', 'category', 'pmtschedule', 
        'Site Name', 'Node Name', 'Discription', 'pending_with', 
        'pending_with_role', 'Remedy Status', 'resolution_category_tier1', 
        'aw_resolution_categorization_tier_3', 'Short discription', 'RCA', 'Resolved By'
    ]

    # 2. PATHS
    output_folder = r"C:\Users\A1WVIGIY\OneDrive - Airtelworld\Automation\Daily ISP Report"
    today_date = datetime.now().strftime("%d-%B")
    file_name = f'ISP TT Dump from {today_date} onwards.xlsx'
    output_path = os.path.join(output_folder, file_name)

    input_file_1 = r"D:\Automation -2\Kailash Gupta\Input\MTD_TNG_TT_Dump_Dump.csv"
    input_file_2 = r"D:\Automation -2\Kailash Gupta\Input\EOD_TT_Dump_Dump.csv"
    input_source_shared = r"D:\Automation -2\Kailash Gupta\Input\Automated_Daily_Open_Manual_Tasks_Report_Network_Ticket_Management_Dump.csv"
       
    if not os.path.exists(output_folder):
        os.makedirs(output_folder)

    all_dataframes = []

    # --- 3. PROCESSING INPUT FILE 1 ---
    if os.path.exists(input_file_1):
        df1_raw = pd.read_csv(input_file_1, low_memory=False, on_bad_lines='skip')
        df1_raw.columns = df1_raw.columns.str.strip()
        mask = (df1_raw['op_categorization_tier2'].astype(str).str.strip() == 'Hardware') | \
               (df1_raw['op_categorization_tier2'].astype(str).str.contains('CRC/ERROR', case=False, na=False))
        df1_f = df1_raw[mask].copy()
        if not df1_f.empty:
            df1_m = pd.DataFrame(columns=output_headers)
            map1 = {'Circle': 'circle', 'created_date': 'created_date', 'actual_incident_time': 'actual_incident_time',
                    'reported_date': 'reported_date', 'Area': 'area','assigned_group':'assigned_group', 'City': 'nmtlocation', 'Discription': 'summary',
                    'TT Number': 'tt_number', 'Status': 'status', 'op_categorization_tier1': 'op_categorization_tier1',
                    'op_categorization_tier2': 'op_categorization_tier2', 'op_categorization_tier3': 'op_categorization_tier3','pending_with_role': 'pending_with_role',
                    'pending_with': 'pending_with','Remedy Status' :'remedy_status','resolution_category_tier1':'resolution_category_tier1',
                    'aw_resolution_categorization_tier_3':'aw_resolution_categorization_tier_3'}
            for out, inp in map1.items():
                if inp in df1_f.columns: df1_m[out] = df1_f[inp]
            df1_m['Type'], df1_m['Domain'] = 'Corrective', 'TX TT'
            all_dataframes.append(df1_m)

    # --- 4. PROCESSING INPUT FILE 2 ---
    if os.path.exists(input_file_2):
        df2_raw = pd.read_csv(input_file_2, low_memory=False, on_bad_lines='skip')
        df2_raw.columns = df2_raw.columns.str.strip()

        df2_t1 = df2_raw[df2_raw['op_categorization_tier1'].astype(str).str.strip().isin(["Equipment Access", "Intercity"])]
        df2_f = df2_t1[df2_t1['op_categorization_tier2'].astype(str).str.strip().isin(["CEN Correlated", "FTTH MSAN", "MSAN","Intercity"])].copy()
        
        if not df2_f.empty:
            df2_m = pd.DataFrame(columns=output_headers)
            map2 = {'Circle': 'circle', 'TT Number': 'order_id', 'Status': 'status', 'created_date': 'created_date',
                    'actual_incident_time': 'actual_incident_time', 'Node Name': 'switch_location', 'Discription': 'summary',
                    'Area': 'zone', 'City': 'city','assigned_group': 'assigned_group',
                    'pending_with': 'pending_with','Remedy Status' :'remedy_status',
                    'resolution_category_tier1':'resolution_category_tier1','aw_resolution_categorization_tier_3':'aw_resolution_categorization_tier_3',
                    'pending_with_role': 'pending_with_role','op_categorization_tier1':'op_categorization_tier1','op_categorization_tier2':'op_categorization_tier2','op_categorization_tier3':'op_categorization_tier3'}
            for out, inp in map2.items():
                if inp in df2_f.columns: df2_m[out] = df2_f[inp]
            df2_m['Type'], df2_m['Domain'] = 'Corrective', 'FTTH/BB TT(OLT)'
            all_dataframes.append(df2_m)

    # --- SHARED SOURCE FOR FILE 3 ---
    if os.path.exists(input_source_shared):
        df_shared = pd.read_csv(input_source_shared, low_memory=False, on_bad_lines='skip')
        df_shared.columns = df_shared.columns.str.strip()

        # --- 5. INPUT FILE 3 (Blank Chhod Kar Baaki Saara PM Schedule Data) ---
        pm_series = df_shared['pmtschedule'].astype(str).str.strip()
        df3_f = df_shared[df_shared['pmtschedule'].notna() & (~pm_series.isin(['', 'nan', 'None']))].copy()
        
        if not df3_f.empty:
            df3_m = pd.DataFrame(columns=output_headers)
            map3 = {
                'Circle': 'circle', 'TT Number': 'order_id', 'Status': 'status', 'created_date': 'order_created_date',
                'reported_date': 'order_created_date', 'Modification Date': 'order_modified_date', 'Area': 'area', 
                'City': 'nmtlocation', 'op_categorization_tier1': 'op_categorization_tier1', 'op_categorization_tier2': 'op_categorization_tier2',
                'op_categorization_tier3': 'op_categorization_tier3', 'assigned_group': 'assigned_group',
                'Site Name': 'sitem6code', 'Node Name': 'nename', 'Discription': 'summary', 'pmtschedule': 'pmtschedule',
                'pending_with': 'pending_with', 'pending_with_role': 'pending_with_role'
            }
            for out, inp in map3.items():
                if inp in df3_f.columns: df3_m[out] = df3_f[inp]
            df3_m['Type'], df3_m['Domain'] = 'PM', 'TX'
            all_dataframes.append(df3_m)

    # --- 7. COMBINE, SAVE & FORMAT ---
    if all_dataframes:
        df_final = pd.concat(all_dataframes, ignore_index=True)
        writer = pd.ExcelWriter(output_path, engine='openpyxl')
        df_final.to_excel(writer, index=False, sheet_name='Sheet1')
        ws = writer.sheets['Sheet1']
        maroon_fill = PatternFill(start_color="800000", end_color="800000", fill_type="solid")
        green_fill = PatternFill(start_color="008000", end_color="008000", fill_type="solid")
        white_font = Font(color="FFFFFF", bold=True)
        thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), 
                             top=Side(style='thin'), bottom=Side(style='thin'))

        special_cols = ['Short discription', 'RCA', 'Resolved By']

        for col_num, cell in enumerate(ws[1], 1):
            cell.border = thin_border
            cell.alignment = Alignment(horizontal="center", vertical="center")
            if cell.value in special_cols:
                cell.fill = green_fill
            else:
                cell.fill = maroon_fill
            cell.font = white_font

        for row in ws.iter_rows(min_row=2, max_row=ws.max_row, max_col=len(output_headers)):
            for cell in row:
                cell.border = thin_border

        writer.close()
        print(f"SUCCESS: Total Rows Processed: {len(df_final)}")
    else:
        print("No matching data found.")

if __name__ == "__main__":
    run_perfect_automation()
