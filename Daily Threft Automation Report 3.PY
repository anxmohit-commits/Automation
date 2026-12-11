import os
import glob
import pandas as pd
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from datetime import datetime
import win32com.client as win32  # Required for Outlook email automation
# 1. 📂 PATHS & CONFIGURATION SETUP
input_folder = r"D:\Theft\Backup"
output_dir = r"D:\Theft\Daily Threft Backup"
output_file_path = os.path.join(output_dir, "Daily Hardware wise theft Report.xlsx")
mail_config_path = r"D:\Theft\Contacts.xlsx"
os.makedirs(output_dir, exist_ok=True)
print("Scanning for the latest modified daily report in backup folder...")
excel_files = glob.glob(os.path.join(input_folder, "*.xlsx"))
if not excel_files:
    print(f"Error: No Excel (.xlsx) files found inside {input_folder}!")
    exit()
backup_file_path = max(excel_files, key=os.path.getmtime)
print(f"Successfully Picked Latest Backup File: {os.path.basename(backup_file_path)}")
try:
    df_input = pd.read_excel(backup_file_path)
except Exception as e:
    print(f"Error reading raw input file: {e}")
    exit()
def get_exact_column_name(df, target_name):
    for col in df.columns:
        if str(col).strip() == target_name:
            return col
    return None
 
date_col_name = get_exact_column_name(df_input, 'Date of Incident')
if not date_col_name:
    print("Error: 'Date of Incident' column nahi mila!")
    exit()
 
# Backup file ki sabse latest date nikalna
df_input[date_col_name] = pd.to_datetime(df_input[date_col_name], errors='coerce')
latest_date_obj = df_input[date_col_name].max()
latest_date_str = latest_date_obj.strftime('%d-%b-%y')
 
current_month_str = latest_date_obj.strftime('%b-%y') + " Theft"  # e.g., 'Jul-26 Theft'
today_str = datetime.now().strftime('%d-%b-%y')
file_exists = os.path.exists(output_file_path)
 
# ==================== 📥 RETAIN EXISTING OUTPUT DATA (ANTI-ERASE) ====================
existing_data_dict = {}
existing_headers = []
 
if file_exists:
    print("👉 NEXT DAY MODE: Loading existing output report to protect old data...")
    wb_load = openpyxl.load_workbook(output_file_path)
    if "Theft Summary Report" in wb_load.sheetnames:
        ws_load = wb_load["Theft Summary Report"]
        existing_headers = [ws_load.cell(row=1, column=c).value for c in range(1, ws_load.max_column + 1)]
        # Check if today's date already exists
        if latest_date_str in existing_headers:
            print(f"⚠️ Warning: Latest Date '{latest_date_str}' pehle se hi output file me hai. Resetting execution.")
            wb_load.close()
            exit()
        # Load all existing rows data into memory so it never gets deleted
        for r in range(2, ws_load.max_row + 1):
            c_val = str(ws_load.cell(row=r, column=1).value).strip().upper()
            h_val = str(ws_load.cell(row=r, column=2).value).strip()
            t_val = str(ws_load.cell(row=r, column=3).value).strip()
            key = (c_val, h_val, t_val)
            existing_data_dict[key] = {}
            # Map all existing columns (Historical months + previous daily dates)
            for col_idx, h_name in enumerate(existing_headers, start=1):
                if h_name and col_idx > 3 and "Grand Total" not in str(h_name):
                    existing_data_dict[key][h_name] = ws_load.cell(row=r, column=col_idx).value or 0
    wb_load.close()
 
# ==================== 📊 PROCESS LATEST INPUT DATA = "ONLY" LATEST DATE ====================
df_latest_day = df_input[df_input[date_col_name] == latest_date_obj]
latest_day_rows = []
 
bbu_pairs = [('BBU Model 1', 'BBU Item Price 1'), ('BBU Model 2', 'BBU Item Price 2'), ('BBU Model 3', 'BBU Item Price 3')]
rru_pairs = [('RRU Model 1', 'RRU Item Price 1'), ('RRU Model 2', 'RRU Item Price 2'), ('RRU Model 3', 'RRU Item Price 3')]
 
for idx, row in df_latest_day.iterrows():
    circle_col = get_exact_column_name(df_latest_day, 'Circle')
    circle_val = str(row[circle_col]).strip().upper() if circle_col else "UNKNOWN"
 
    for m_col, p_col in bbu_pairs + rru_pairs:
        act_m = get_exact_column_name(df_latest_day, m_col)
        act_p = get_exact_column_name(df_latest_day, p_col)
        if act_m and pd.notnull(row[act_m]):
            m_name = str(row[act_m]).strip()
            if m_name != "" and m_name.upper() not in ['NAN', 'UNAVAILABLE']:
                p_val = 0
                if act_p and pd.notnull(row[act_p]):
                    try: p_val = int(float(row[act_p]))
                    except: p_val = 0
                latest_day_rows.append({
                    'Circle': circle_val, 'Hardware Name': m_name, 'Hardware Type': 'BBU' if 'BBU' in m_col else 'RRU',
                    'Price': p_val
                })
 
df_latest_pivot = pd.DataFrame()
if latest_day_rows:
    df_latest_pivot = pd.DataFrame(latest_day_rows).groupby(['Circle', 'Hardware Name', 'Hardware Type']).agg({'Price': 'sum', 'Circle': 'count'}).rename(columns={'Circle': 'Count'}).reset_index()
 
# ==================== 🏛️ RE-BUILD HEADERS & ALIGN COLS ====================
# Purane saare headers ko preserve rakha hai
base_headers = ['Circle', 'Hardware Name', 'Hardware Type']
old_data_headers = [h for h in existing_headers if h and h not in base_headers and "Grand Total" not in str(h) and h != latest_date_str and f"{latest_date_str} Price" != h]
 
# Agar first time chal rha hai, toh fresh current month text bna lo
if not old_data_headers:
    old_data_headers = [current_month_str, f"{current_month_str} Price"]
 
# Nayi date ko right side me list me append kiya
if latest_date_str not in old_data_headers:
    old_data_headers.extend([latest_date_str, f"{latest_date_str} Price"])
 
fresh_headers = base_headers + old_data_headers
 
# Create Fresh Sheets
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Theft Summary Report"
 
# Write headers
for c_idx, h_text in enumerate(fresh_headers, start=1):
    ws.cell(row=1, column=c_idx, value=h_text)
 
# Master list of keys (Purana unique combinations + Aaj ka unique combination)
master_keys = set(existing_data_dict.keys())
if not df_latest_pivot.empty:
    for _, r in df_latest_pivot.iterrows():
        master_keys.add((r['Circle'], r['Hardware Name'], r['Hardware Type']))
master_keys = sorted(list(master_keys))
 
# Populate Data Rows
for r_idx, (u_circle, u_name, u_type) in enumerate(master_keys, start=2):
    ws.cell(row=r_idx, column=1, value=u_circle)
    ws.cell(row=r_idx, column=2, value=u_name)
    ws.cell(row=r_idx, column=3, value=u_type)
    # Fill zeros
    for c in range(4, len(fresh_headers) + 1):
        ws.cell(row=r_idx, column=c, value=0)
    # Put back old saved data (May, June etc.)
    key = (u_circle, u_name, u_type)
    if key in existing_data_dict:
        for h_name, val in existing_data_dict[key].items():
            if h_name in fresh_headers:
                ws.cell(row=r_idx, column=fresh_headers.index(h_name)+1, value=val)
    # Add today's new date data
    if not df_latest_pivot.empty:
        match = df_latest_pivot[(df_latest_pivot['Circle']==u_circle) & (df_latest_pivot['Hardware Name']==u_name) & (df_latest_pivot['Hardware Type']==u_type)]
        if not match.empty:
            ws.cell(row=r_idx, column=fresh_headers.index(latest_date_str)+1, value=int(match['Count'].iloc[0]))
            ws.cell(row=r_idx, column=fresh_headers.index(f"{latest_date_str} Price")+1, value=int(match['Price'].iloc[0]))
 
# ==================== 🎨 GRID STYLING AND FORMULA GENERATION ENGINE ====================
current_month_col_idx = fresh_headers.index(current_month_str) + 1 if current_month_str in fresh_headers else 4
 
gt_col_idx = len(fresh_headers) + 1
gt_price_col_idx = len(fresh_headers) + 2
ws.cell(row=1, column=gt_col_idx, value='Grand Total')
ws.cell(row=1, column=gt_price_col_idx, value='Grand Total Price')
fill_blue_header = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
fill_red_header = PatternFill(start_color="C00000", end_color="C00000", fill_type="solid")
font_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
font_data = Font(name="Calibri", size=11)
font_bold = Font(name="Calibri", size=11, bold=True)
thin_border = Border(left=Side(style='thin', color='D9D9D9'), right=Side(style='thin', color='D9D9D9'), top=Side(style='thin', color='D9D9D9'), bottom=Side(style='thin', color='D9D9D9'))
ws.row_dimensions[1].height = 26
 
for col in range(1, gt_price_col_idx + 1):
    cell = ws.cell(row=1, column=col)
    cell.font = font_header
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = thin_border
    if "Price" in str(cell.value): cell.fill = fill_red_header
    else: cell.fill = fill_blue_header
for r in range(2, ws.max_row + 1):
    ws.row_dimensions[r].height = 18
    ws.cell(row=r, column=1).alignment = Alignment(horizontal="left")
    ws.cell(row=r, column=2).alignment = Alignment(horizontal="left")
    ws.cell(row=r, column=3).alignment = Alignment(horizontal="left")
    # Current month daily blocks sum dynamic formula generator
    start_daily_idx = current_month_col_idx + 2
    end_daily_idx = gt_col_idx - 1
    count_formula_parts = []
    price_formula_parts = []
    for c_idx in range(start_daily_idx, end_daily_idx + 1, 2):
        if c_idx <= end_daily_idx:
            count_formula_parts.append(f"{get_column_letter(c_idx)}{r}")
        if (c_idx+1) <= end_daily_idx:
            price_formula_parts.append(f"{get_column_letter(c_idx+1)}{r}")
    month_count_formula = f"={'+'.join(count_formula_parts)}" if count_formula_parts else 0
    month_price_formula = f"={'+'.join(price_formula_parts)}" if price_formula_parts else 0
    m_count_cell = ws.cell(row=r, column=current_month_col_idx, value=month_count_formula)
    m_count_cell.font = font_bold
    m_count_cell.alignment = Alignment(horizontal="right")
    m_count_cell.number_format = '#,##0'
    m_price_cell = ws.cell(row=r, column=current_month_col_idx + 1, value=month_price_formula)
    m_price_cell.font = font_bold
    m_price_cell.alignment = Alignment(horizontal="right")
    m_price_cell.number_format = '#,##0'
    for c in range(4, gt_col_idx):
        cell = ws.cell(row=r, column=c)
        if cell.value is None or str(cell.value).strip() == "": cell.value = 0
        cell.alignment = Alignment(horizontal="right")
        cell.number_format = '#,##0'
        if not str(cell.value).startswith('='): cell.value = int(cell.value)
    gt_count_cols = []
    gt_price_cols = []
    for idx, h_name in enumerate(fresh_headers):
        if idx >= 3 and "Theft" in str(h_name):
            if "Price" in str(h_name): gt_price_cols.append(get_column_letter(idx + 1) + str(r))
            else: gt_count_cols.append(get_column_letter(idx + 1) + str(r))
    gt_count_formula = f"=SUM(D{r})" if not gt_count_cols else f"={'+'.join(gt_count_cols)}"
    gt_price_formula = f"=SUM(E{r})" if not gt_price_cols else f"={'+'.join(gt_price_cols)}"
    gt_cell = ws.cell(row=r, column=gt_col_idx, value=gt_count_formula)
    gt_cell.font = font_bold
    gt_cell.alignment = Alignment(horizontal="right")
    gt_cell.number_format = '#,##0'
    gt_p_cell = ws.cell(row=r, column=gt_price_col_idx, value=gt_price_formula)
    gt_p_cell.font = font_bold
    gt_p_cell.alignment = Alignment(horizontal="right")
    gt_p_cell.number_format = '#,##0'
    for col in range(1, gt_price_col_idx + 1):
        ws.cell(row=r, column=col).border = thin_border
        if col < 4: ws.cell(row=r, column=col).font = font_data
for col in ws.columns:
    max_len = max(len(str(cell.value or '')) for cell in col)
    col_letter = get_column_letter(col[0].column)
    ws.column_dimensions[col_letter].width = max(max_len + 4, 14)
ws.views.sheetView[0].showGridLines = True
ws.freeze_panes = "E2"
wb.save(output_file_path)
print(f"🎯 Success! Data appended without erasing history. File saved at: {output_file_path}")
# 6. ✉️ AUTOMATED OUTLOOK EMAIL TRANSMISSION SYSTEM
print("Initializing Automated Outlook Mail Delivery Core Engine...")
if not os.path.exists(mail_config_path):
    print(f"Error: {mail_config_path} missing!")
    exit()
try:
    df_mail = pd.read_excel(mail_config_path)
    to_recipients = str(df_mail['to'].iloc[0]).strip() if 'to' in df_mail.columns and pd.notnull(df_mail['to'].iloc[0]) else ""
    cc_recipients = str(df_mail['cc'].iloc[0]).strip() if 'cc' in df_mail.columns and pd.notnull(df_mail['cc'].iloc[0]) else ""
except Exception as mail_excel_err:
    print(f"Error extracting mailing context parameters: {mail_excel_err}")
    exit()
try:
    outlook = win32.Dispatch('outlook.application')
    mail = outlook.CreateItem(0)
    mail.SentOnBehalfOfName = "IN_D_Engineering_NIfi_Reports@airtel.com"
    mail.To = to_recipients
    if cc_recipients: mail.CC = cc_recipients
    mail.Subject = f"Daily Hardware wise theft Report - {today_str}"
    mail.HTMLBody = f"""
<html>
<body style="font-family: Calibri, sans-serif; font-size: 11pt;">
<p>Dear All,</p>
<p>Please Find the attachment of Daily Hardware wise theft Report (with Count and Highlighted Price columns).</p>
<br>
<p style="color: red; font-weight: bold;">Note:- This is an auto-generated mail.</p>
<br>
<p>Regards,<br><strong>Central FSO Automation Team</strong></p>
</body>
</html>
    """
    if os.path.exists(output_file_path): mail.Attachments.Add(output_file_path)
    mail.Send()
    print("✨ Outbound distribution successfully executed via 'IN_D_Engineering_NIfi_Reports@airtel.com'.")
except Exception as outlook_err:
    print(f"Critical Transmission Failure: {outlook_err}")
 
