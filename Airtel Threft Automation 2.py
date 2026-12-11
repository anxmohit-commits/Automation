import win32timezone
import pandas as pd
import os
import glob
import win32com.client 
from datetime import datetime
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.utils import get_column_letter
 
# Paths Configuration
input_folder = r"D:\Theft\Backup"
output_folder = r"D:\Theft\Dashboard"
contact_file = r"D:\Theft\Contacts.xlsx" # 'To' aur 'cc' columns wali file
output_filename = "Threft_Reporting_BBU_RRU_Dashboard.xlsx"
FIXED_WIDTH = 22
from_email = "IN_D_Engineering_NIfi_Reports@airtel.com"
 
def get_latest_file(folder_path):
    files = glob.glob(os.path.join(folder_path, "*.xlsx"))
    return max(files, key=os.path.getmtime) if files else None
 
# ==================== Reusable Mail Function (Aapka Logic) ====================
def send_email(recipient_file, subject, attachment_file):
    try:
        # Outlook Initialize
        import win32com.client
        outlook = win32com.client.Dispatch("Outlook.Application")
        # Recipient handle
        receipient_df = pd.read_excel(recipient_file)
        to_list = ";".join(receipient_df["to"].dropna().astype(str).tolist())
        cc_list = ";".join(receipient_df["cc"].dropna().astype(str).tolist())
 
        mail = outlook.CreateItem(0)
        mail.To = to_list
        mail.CC = cc_list
        mail.Subject = subject
        mail.SentOnBehalfOfName = from_email
        # HTML Body (Bold aur Red format)
        mail.HTMLBody = f"""
<html><body>
<p>Dear All,</p>
<p>Kindly find the Attachment of Daily Threft_Reporting_BBU_RRU_Dashboard.</p>
<p><b style="color:red;">This is an auto-generated mail.</b></p><br>
<p>Regards,<br><b>Central FSO Automation Team</b></p>
</body></html>
        """
 
        # Account Matching Logic (Aapka logic)
        matched_account = None
        for account in outlook.Session.Accounts:
            if account.SmtpAddress.lower() == from_email.lower():
                matched_account = account
                break
 
        if matched_account:
            mail._oleobj_.Invoke(*(64209, 0, 8, 0, matched_account))
 
        if os.path.exists(attachment_file):
            mail.Attachments.Add(attachment_file)
        mail.Send()
        print(f"📧 Email sent successfully to: {to_list}")
 
    except Exception as e:
        print(f"❌ Error sending email: {e}")
 
# ==================== Dashboard Logic (Bina Ched-chad) ====================
def create_circle_pivot_sheets():
    try:
        print("\n🚀 INITIALIZING: Theft Dashboard Generation (Exact Hardware Count Basis)...")
        input_dashboard = get_latest_file(input_folder)
        if not input_dashboard: 
            print("❌ No input file found!")
            return
 
        output_path = os.path.join(output_folder, output_filename)
        df = pd.read_excel(input_dashboard)
        
        if df.empty:
            print("⚠️ Warning: Input file is empty.")
            return

        # ==================== ROLLING SAFETY LAYER ====================
        required_cols = [
            'BBU Model 1', 'BBU Model 2', 'BBU Model 3', 
            'RRU Model 1', 'RRU Model 2', 'RRU Model 3', 
            'Circle', 'Date of Incident', 'Site ID'
        ]
        for col in required_cols:
            if col not in df.columns:
                df[col] = None

        # Date format ko properly parse aur clean karna
        df['Date of Incident'] = pd.to_datetime(df['Date of Incident'], errors='coerce').dt.date
        # ==============================================================

        # ==================== NEW BBU MODEL COUNTING LOGIC ====================
        bbu_cols = ['BBU Model 1', 'BBU Model 2', 'BBU Model 3']
        
        def count_valid_bbu_models(row):
            count = 0
            for col in bbu_cols:
                val = str(row[col]).strip().upper()
                if pd.notna(row[col]) and val != '' and val != 'UNAVAILABLE' and val != 'NAN':
                    count += 1
            return count

        df['Calculated_BBU_Count'] = df.apply(count_valid_bbu_models, axis=1)
        # =====================================================================

        # ==================== NEW RRU MODEL COUNTING LOGIC ====================
        rru_cols = ['RRU Model 1', 'RRU Model 2', 'RRU Model 3']
        
        def count_valid_rru_models(row):
            count = 0
            for col in rru_cols:
                val = str(row[col]).strip().upper()
                if pd.notna(row[col]) and val != '' and val != 'UNAVAILABLE' and val != 'NAN':
                    count += 1
            return count

        df['Calculated_RRU_Count'] = df.apply(count_valid_rru_models, axis=1)
        # =====================================================================

        with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
            unique_circles = df["Circle"].dropna().unique()
            
            if len(unique_circles) == 0:
                pd.DataFrame([["No valid Circles found"]], columns=["Status"]).to_excel(writer, sheet_name="Summary", index=False)
            
            for circle in unique_circles:
                circle_df = df[df["Circle"] == circle].copy()
                if circle_df.empty:
                    continue
                
                # Main Summary Pivot Base (Daily Wise)
                pivot_base = pd.pivot_table(
                    circle_df, 
                    index=['Circle', 'Date of Incident'], 
                    values=['Site ID', 'Calculated_BBU_Count', 'Calculated_RRU_Count'], 
                    aggfunc={'Site ID': 'count', 'Calculated_BBU_Count': 'sum', 'Calculated_RRU_Count': 'sum'}
                ).rename(columns={'Site ID': 'Unique Site', 'Calculated_BBU_Count': 'BBU', 'Calculated_RRU_Count': 'RRU'})
 
                # --- DETAILED HARDWARE-WISE COUNTING LAYER ---
                # BBU Specific Models Breakdown (Melting for exact sum)
                bbu_melted = circle_df.melt(id_vars=['Circle', 'Date of Incident'], value_vars=bbu_cols, value_name='BBU_Model').dropna()
                bbu_melted['BBU_Model'] = bbu_melted['BBU_Model'].astype(str).str.strip()
                # Exclude unavailable items
                bbu_melted = bbu_melted[~bbu_melted['BBU_Model'].str.upper().isin(['', 'UNAVAILABLE', 'NAN'])]
                
                if not bbu_melted.empty:
                    pivot_bbu_models = pd.pivot_table(bbu_melted, index=['Circle', 'Date of Incident'], columns='BBU_Model', aggfunc='size', fill_value=0)
                    pivot_bbu_models.columns = [f"{col} (BBU)" for col in pivot_bbu_models.columns]
                else:
                    pivot_bbu_models = pd.DataFrame(index=pivot_base.index)

                # RRU Specific Models Breakdown (Melting for exact sum)
                rru_melted = circle_df.melt(id_vars=['Circle', 'Date of Incident'], value_vars=rru_cols, value_name='RRU_Model').dropna()
                rru_melted['RRU_Model'] = rru_melted['RRU_Model'].astype(str).str.strip()
                # Exclude unavailable items
                rru_melted = rru_melted[~rru_melted['RRU_Model'].str.upper().isin(['', 'UNAVAILABLE', 'NAN'])]
                
                if not rru_melted.empty:
                    pivot_rru_models = pd.pivot_table(rru_melted, index=['Circle', 'Date of Incident'], columns='RU_Model' if 'RU_Model' in rru_melted.columns else 'RRU_Model', aggfunc='size', fill_value=0)
                    pivot_rru_models.columns = [f"{col} (RRU)" for col in pivot_rru_models.columns]
                else:
                    pivot_rru_models = pd.DataFrame(index=pivot_base.index)
                # ----------------------------------------------
 
                # Tables Merge (Concat)
                pivot_table = pd.concat([pivot_base[['Unique Site', 'BBU', 'RRU']], pivot_bbu_models, pivot_rru_models], axis=1).fillna(0)
                
                # Grand Total Row (Puri sheet ka end total)
                final_df = pd.concat([pivot_table, pd.DataFrame(pivot_table.sum()).T.set_index(pd.MultiIndex.from_tuples([('Grand Total', '')]))])
                
                # Sheet name 31 character limit fix
                sheet_name = f'Dashboard_{circle}'[:31]
                final_df.to_excel(writer, sheet_name=sheet_name)
                
                # Formatting Theme (Maroon & Yellow)
                ws = writer.sheets[sheet_name]
                last_row = ws.max_row
                ws.conditional_formatting.add(f"C2:C{last_row-1}", ColorScaleRule(start_type='min', start_color='63BE7B', mid_type='percentile', mid_value=50, mid_color='FFEB84', end_type='max', end_color='F8696B'))
 
                for col in ws.columns:
                    col_letter = get_column_letter(col[0].column)
                    ws.column_dimensions[col_letter].width = FIXED_WIDTH
                    for cell in col:
                        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                        cell.border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
                        if cell.row == 1 or cell.row == last_row:
                            cell.fill = PatternFill(start_color="800000", end_color="800000", fill_type="solid")
                            cell.font = Font(color="FFFFFF", bold=True)
                        elif cell.column == 1:
                            cell.fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
                        elif cell.column == 2 and 1 < cell.row < last_row:
                            cell.number_format = 'DD/MM/YYYY'
 
        print(f"✅ Daily Rolling Dashboard Generated successfully with accurate hardware item counts!")
        
        # Email trigger call
        report_date = datetime.now().strftime('%d-%b-%y')
        subject = f"Daily Threft_Reporting_BBU_RRU_Dashboard_{report_date}"
        send_email(contact_file, subject, output_path)
 
    except Exception as e:
        print(f"❌ Critical Error: {str(e)}")
if __name__ == "__main__":
    create_circle_pivot_sheets()
