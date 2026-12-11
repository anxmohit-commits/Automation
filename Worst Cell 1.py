import pandas as pd
import os
import glob
import re
from concurrent.futures import ThreadPoolExecutor

# ================= PATHS =================
downloads_folder = r"D:\Automation -2\Worst Cells (Outage greater than 24hrs in MTD)\OUTPUT"
map_folder = r"D:\Automation\One_Outage\Output\olympiad Backup\SDB Dump"
correction_file = r"D:\Automation\One_Outage\Output\olympiad Backup\Cluster Name Correction 1.xlsx"
#count_data_path = r"C:\Users\b0335496\Downloads\Cell Count\Final_Circle_Count.xlsx"



print("=" * 100)
print("STEP 1 : SEARCHING LATEST WORST CELLS FILE")
print("=" * 100)



# ================= LATEST FILE =================
list_of_files = (
    glob.glob(os.path.join(downloads_folder, "Worst Cells*.csv")) +
    glob.glob(os.path.join(downloads_folder, "Worst Cells*.xlsx")) +
    glob.glob(os.path.join(downloads_folder, "Worst Cells*.xls"))
)
if not list_of_files:
    raise Exception("❌ No Worst Cells file found.")



main_file = max(list_of_files, key=os.path.getmtime)



print(f"✅ Latest file detected : {os.path.basename(main_file)}")



# ================= OUTPUT PATH =================
#output_file_name = os.path.basename(main_file).replace(".csv", ".xlsx")
#output_path = os.path.join(map_folder, output_file_name)
#output_file_name = os.path.splitext(os.path.basename(main_file))[0] + ".xlsx"
base_name = os.path.splitext(os.path.basename(main_file))[0]

# Last me aane wali date (01-Jul-2026) ko pakdo
match = re.search(r'(\d{2}-[A-Za-z]{3}-\d{4})$', base_name)

if match:
    old_date = match.group(1)  # 01-Jul-2026

    # ddmmyyyy format me convert
    new_date = pd.to_datetime(old_date, format="%d-%b-%Y").strftime("%d%m%Y")

    base_name = base_name.replace(old_date, new_date)

output_file_name = base_name + ".xlsx"
output_path = os.path.join(r"D:\Automation\One_Outage\Output\olympiad Backup\Worst Cell\Worst Cell Backup",output_file_name)

os.makedirs(
    os.path.dirname(output_path),
    exist_ok=True
)

print(f"✅ Output path : {output_path}")



print("\n" + "=" * 100)
print("STEP 2 : READING MAIN FILE")
print("=" * 100)



# ================= READ MAIN FILE =================
#df = pd.read_csv(main_file, low_memory=False)

if main_file.lower().endswith(".csv"):
    df = pd.read_csv(main_file, low_memory=False)
else:
    df = pd.read_excel(main_file)



print(f"✅ Total Rows Before Filter : {len(df):,}")



df = df[df["Extrapolated CMO IF >24 hour"].astype(str).str.strip() == "Yes"].copy()



print(f"✅ Rows After >24hr Filter : {len(df):,}")



df["Physical ID"] = (
    df["Physical ID"]
    .fillna("")
    .astype(str)
    .str.strip()
)



print("\n" + "=" * 100)
print("STEP 3 : READING ALL MAPPING FILES (FAST MODE)")
print("=" * 100)



# ================= READ ALL MAPPING FILES =================
all_files = glob.glob(os.path.join(map_folder, "*.*"))



mapping_files = [
    f for f in all_files
    if os.path.basename(f) != os.path.basename(main_file)
]



print(f"✅ Total Mapping Files Found : {len(mapping_files)}")




def read_mapping_file(file):



    try:



        print(f"📂 Reading : {os.path.basename(file)}")



        if file.lower().endswith(".csv"):



            temp_df = pd.read_csv(
                file,
                usecols=["PHYSICAL_SITE_ID", "CLUSTER_NAME"],
                dtype=str,
                low_memory=False
            )



        elif file.lower().endswith((".xlsx", ".xls")):



            temp_df = pd.read_excel(
                file,
                usecols=["PHYSICAL_SITE_ID", "CLUSTER_NAME"],
                dtype=str
            )



        else:
            return None



        print(
            f"✅ Loaded : {os.path.basename(file)} "
            f"({len(temp_df):,} rows)"
        )



        return temp_df



    except Exception as e:



        print(f"❌ Skipped : {os.path.basename(file)}")
        print(e)



        return None




with ThreadPoolExecutor(max_workers=8) as executor:



    map_df_list = list(
        executor.map(
            read_mapping_file,
            mapping_files
        )
    )



map_df_list = [
    x for x in map_df_list
    if x is not None
]



print(f"\n✅ Successfully Loaded Files : {len(map_df_list)}")



print("\n" + "=" * 100)
print("STEP 4 : COMBINING ALL MAPPING FILES")
print("=" * 100)



map_df = pd.concat(
    map_df_list,
    ignore_index=True
)



print(f"✅ Total Mapping Records : {len(map_df):,}")



print("\n" + "=" * 100)
print("STEP 5 : PREPARING MAPPING DATA")
print("=" * 100)



map_df["PHYSICAL_SITE_ID"] = (
    map_df["PHYSICAL_SITE_ID"]
    .fillna("")
    .astype(str)
    .str.strip()
)



map_df["CLUSTER_NAME"] = (
    map_df["CLUSTER_NAME"]
    .fillna("Unknown")
)



print("✅ Mapping Columns Cleaned")



print("\n" + "=" * 100)
print("STEP 6 : BUILDING SMART MAPPING")
print("=" * 100)



smart_mapping = {}



for idx, (k, v) in enumerate(
    zip(
        map_df["PHYSICAL_SITE_ID"],
        map_df["CLUSTER_NAME"]
    ),
    start=1
):



    if idx % 100000 == 0:
        print(f"Processed Mapping Records : {idx:,}")



    if not k:
        continue



    for i in range(12, 7, -1):



        prefix = k[:i]



        if prefix not in smart_mapping:
            smart_mapping[prefix] = v



print(f"✅ Smart Mapping Keys : {len(smart_mapping):,}")



print("\n" + "=" * 100)
print("STEP 7 : ADDING CLUSTER COLUMNS")
print("=" * 100)



idx = df.columns.get_loc("MTD")



if "Cluster_Name" not in df.columns:
    df.insert(idx + 1, "Cluster_Name", "")



if "Correct_Cluster_Name" not in df.columns:
    df.insert(idx + 2, "Correct_Cluster_Name", "")



print("✅ Columns Added")



print("\n" + "=" * 100)
print("STEP 8 : APPLYING SMART MAPPING")
print("=" * 100)




def get_cluster(x):



    x = str(x).strip()



    for i in range(12, 7, -1):



        prefix = x[:i]



        if prefix in smart_mapping:
            return smart_mapping[prefix]



    return ""




df["Cluster_Name"] = df["Physical ID"].apply(get_cluster)



mapped_count = (
    df["Cluster_Name"]
    .astype(str)
    .str.strip()
    .ne("")
    .sum()
)

df["Cluster_Name"] = df["Physical ID"].apply(get_cluster)

# Mapping ke baad lowercase
df["Cluster_Name"] = (
    df["Cluster_Name"]
    .fillna("")
    .astype(str)
    .str.strip()
    .str.lower()
)



print(f"✅ Mapped Rows   : {mapped_count:,}")
print(f"✅ Unmapped Rows : {len(df)-mapped_count:,}")



print("\n" + "=" * 100)
print("STEP 9 : APPLYING CLUSTER CORRECTION")
print("=" * 100)



if os.path.exists(correction_file):



    correction_df = pd.read_excel(correction_file)



    print(f"✅ Correction Records : {len(correction_df):,}")



    correction_dict = dict(
        zip(
            correction_df["Cluster Name"].astype(str).str.strip(),
            correction_df["Correct Cluster Name"]
        )
    )



    df["Correct_Cluster_Name"] = (
        df["Cluster_Name"]
        .astype(str)
        .str.strip()
        .map(correction_dict)
    )



    corrected_count = (
        df["Correct_Cluster_Name"]
        .notna()
        .sum()
    )



    print(f"✅ Corrected Records : {corrected_count:,}")



else:



    print("❌ Correction File Not Found")

print("\n" + "=" * 100)
print("STEP 10 : SAVING OUTPUT")
print("=" * 100)

with pd.ExcelWriter(output_path, engine="openpyxl") as writer:

    df.to_excel(
        writer,
        sheet_name="Worst Cell",
        index=False
    )

print("✅ Worst Cell Sheet Saved")

print("\n" + "=" * 100)
print("✅ PROCESS COMPLETED SUCCESSFULLY")
print("=" * 100)
print(f"✅ Output File : {output_path}")
print(f"✅ Final Rows  : {len(df):,}")
print("=" * 100)

