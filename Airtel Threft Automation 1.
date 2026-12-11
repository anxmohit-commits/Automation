import win32com.client
import os
import pandas as pd
import glob
from datetime import datetime
import time
 
# ======================= Settings ==============================================================>
INPUT_FOLDER = r"D:\Theft\Input"
OUTPUT_FOLDER = r"D:\Theft\Backup"
 
# ======================= Outlook Folder & Subject Settings =====================================>
TARGET_SUBJECT = "FW: Theft Reporting Daily Report - Last 0 to 90 Days"
 
# ============================== Target Circles ==================================================>
ALLOWED_CIRCLES = ["AP","AS","BR","DL","GJ","HP","HR","JK","KK","KL","KO","MH","MP","MU","NE","OR","PB","RJ","TN","UE","UW","WB",]
 
# ========================= Model Lists (BBU and RRU) ============================================>
TARGET_BBU_MODELS = [

]
 
TARGET_RRU_MODELS = [
  "Radio 8863 B40", "Radio 4418 B40T",  "WD5MWRUE610",  "AZNA", "WD5MERUAC30","FXED", "FHDI", "Radio 2219 B3",    "Radio 4428 B1",    
  "Radio 4412 B40", "Radio 8863 B78AA", "RRUS 12 B1",   "Radio 2219 B1",    "ARGA", "AHEC", "Radio 2219 B0A",   "RRU 8863(4G_2C_1S @ 2300 MHz)_E4HHN0526",  
  "R8984E S2300",   "FXJB", "AAU 3219(5G @ 3500 MHz)_ERHRRUHH7",    "RRUS 02 B0",   "Radio 4471HP B1",  "Radio 2219 B5A",   "FXEF", "Radio 6626 66B1 66B3 C",
  "RRU 8863(4G_2C_2S @ 2300 MHz)_ERHRRUHY5",    "AQQF", "AREA", "RRU 8863(4G_1C @ 2300 MHz)",   "Radio 2219 B5",    "FRGP", "R8862 S9000(A6A)", "RRU 8863(4G_2C_1S @ 2300 MHz)_ERHRRUHY5",  
  "WD5MIRUB610",    "WD5MERUAG300", "WD5MIRUDC10",  "AEQW", "AHEGH",    "WD5MERUAC301", "RRUS 14 B3",   "RRU 4418(4G_1C @ 2300 MHz)_E4PHN0365", "ARCA", "RRU 2271(2G or 4G_1C @ 900 MHz)",  
  "WD5MKSRA18", "FXDJ", "RRUS 02 B0A",  "AHGA", "FRGT", "ARDB", "RT4436-40A",   "AIR 3255 B78AA",   "RF4455-03A",   "R8872A S1800(A8A)",    "WD5MPRUD88S",  "WD5MJRUD830C",
  "RRU4418 (4G_1C Stand Alone @ 2300 Mhz)", "WD5MIRULC10C", "RRUS 12 B3", "Rdio 8873HP B40"
]
 
def download_attachment_from_outlook():
    """Download the latest outlook mail Outlook"""
    try:
        if not os.path.exists(INPUT_FOLDER):
            os.makedirs(INPUT_FOLDER)
 
        print(f"\n--- 📧 Outlook Downloader: Checking Inbox ---")
        outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
        inbox = outlook.GetDefaultFolder(6).Folders("Required to Work")
       
        messages = inbox.Items
        messages.Sort("[ReceivedTime]", True)
 
        count = 0
        for message in messages:
            count += 1
            if count > 100: break
           
            if TARGET_SUBJECT.lower() in message.Subject.lower():
                if message.Attachments.Count > 0:
                    print(f"✅ Latest Mail Found: {message.Subject}")
                    for attachment in message.Attachments:
                        if attachment.FileName.lower().endswith(('.xlsx', '.xls', '.csv')):
                            file_path = os.path.join(INPUT_FOLDER, attachment.FileName)
                            print(f"📥 Downloading: {attachment.FileName}...")
                           
                            start_t = time.time()
                            attachment.SaveAsFile(file_path)
                            print(f"💾 Saved in {round(time.time() - start_t, 2)}s.")
                            return True
       
        print("⚠️ Alert: Target subject wali koi mail Inbox mein nahi mili.")
        return False
    except Exception as e:
        print(f"🚨 Outlook Error: {e}")
        return False
 
def get_latest_file(folder):
    """Finds the most recently modified CSV or Excel file in the folder."""
    files = glob.glob(os.path.join(folder, "*.csv")) + \
            glob.glob(os.path.join(folder, "*.xlsx")) + \
            glob.glob(os.path.join(folder, "*.xls"))
    if not files:
        return None
    latest_file = max(files, key=os.path.getmtime)
    return latest_file
 
def process_file():
    download_success = download_attachment_from_outlook()
   
    if not download_success:
        print("🛑 Download nahi hua, purani files check kar raha hoon...")
 
    try:
        print("\n🚀 Starting Theft Dashboard Process...")
        if not os.path.exists(OUTPUT_FOLDER):
            os.makedirs(OUTPUT_FOLDER)
            print(f"📁 Created backup folder: {OUTPUT_FOLDER}")
 
        current_date = datetime.now().strftime("%d-%b-%Y")
        output_file_name = f"Threft_Reporting_BBU_RRU_Backup_{current_date}.xlsx"
        output_path = os.path.join(OUTPUT_FOLDER, output_file_name)
 
        print("🔍 Searching for the latest input file...")
        path = get_latest_file(INPUT_FOLDER)
        if path is None:
            print("❌ Error: No CSV or Excel files found in the input folder.")
            return
 
        print(f"📄 Found Latest File: {os.path.basename(path)}")
        print("📥 Loading data...")
 
        if path.endswith('.csv'):
            df = pd.read_csv(path, encoding='latin1')
        else:
            df = pd.read_excel(path)
 
        df.columns = df.columns.str.strip()
        col_map = {c.lower(): c for c in df.columns}
 
        cols_needed = ["Theft ID","Circle","Site ID","Date of Incident","BBU Theft","BBU Model 1","BBU Model 2","BBU Model 3","RRU Theft","RRU Model 1","RRU Model 2","RRU Model 3","BBU Item Price 1","BBU Item Price 2","BBU Item Price 3","RRU Item Price 1","RRU Item Price 2","RRU Item Price 3"]
        valid_cols = {c: col_map[c.lower()] for c in cols_needed if c.lower() in col_map}
        df_final = df[list(valid_cols.values())].copy()
        df_final.rename(columns={v: k for k, v in valid_cols.items()}, inplace=True)
 
        print("⚡ Applying filters and cleaning data...")
 
        # 1. Circle Filter
        df_final = df_final[df_final["Circle"].astype(str).str.strip().str.upper().isin(ALLOWED_CIRCLES)]
 
        # 2. Robust Regex Pattern Building
        bbu_pattern = '|'.join([m.replace('(', r'\(').replace(')', r'\)') for m in TARGET_BBU_MODELS])
        rru_pattern = '|'.join([m.replace('(', r'\(').replace(')', r'\)') for m in TARGET_RRU_MODELS])
       
        # 🌟 LOGIC FIX: Ab yeh Model 1, Model 2, aur Model 3 teeno columns scan karega
        mask_bbu = (
            df_final["BBU Model 1"].astype(str).str.contains(bbu_pattern, case=False, na=False) |
            df_final["BBU Model 2"].astype(str).str.contains(bbu_pattern, case=False, na=False) |
            df_final["BBU Model 3"].astype(str).str.contains(bbu_pattern, case=False, na=False)
        )
       
        mask_rru = (
            df_final["RRU Model 1"].astype(str).str.contains(rru_pattern, case=False, na=False) |
            df_final["RRU Model 2"].astype(str).str.contains(rru_pattern, case=False, na=False) |
            df_final["RRU Model 3"].astype(str).str.contains(rru_pattern, case=False, na=False)
        )
       
        # Dono me se kisi me bhi match milega toh row pick ho jayegi
        df_final = df_final[mask_bbu | mask_rru].copy()
 
        df_final = df_final.drop_duplicates()
 
        if df_final.empty:
            print("⚠️ Alert: No data found matching the given criteria.")
            return
 
        print(f"💾 Saving processed data to: {output_file_name}")
        with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
            df_final.to_excel(writer, sheet_name='Detailed Filtered Data', index=False)
 
        print("-" * 50)
        print(f"✅ Process Completed Successfully!")
        print(f"📊 Total Filtered Rows Matching Target List: {len(df_final)}")
        print(f"📍 Location: {OUTPUT_FOLDER}")
        print("-" * 50)
 
    except Exception as e:
        print(f"🚨 Unexpected Error Occurred: {e}")
 
if __name__ == "__main__":
    process_file()
 
 
