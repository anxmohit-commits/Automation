import os  # Used to handle folder paths and combine file names

import glob  # Used to search and list files inside a folder matching a pattern

from datetime import datetime  # Used for date conversions

import pandas as pd  # Used to read, filter, merge, and process Excel/CSV files

import re  # Used for advanced text cleaning



# Step 1: Define the exact folder paths

SOURCE_DIR = r"D:\Automation\One_Outage\Output\Daily_Combined_Dump"

MASTER_DEST_DIR = r"D:\Automation\One_Outage\Output\olympiad Backup\SDI\Output"

REPEAT_DEST_DIR = r"D:\Automation\One_Outage\Output\olympiad Backup\SDI\Dashboard"  # Path for Summary report

BACKUP_DEST_DIR = r"D:\Automation\One_Outage\Output\olympiad Backup\SDI\Backup"     # Path for Repeat Sites backup

SDB_DUMP_DIR = r"D:\Automation\One_Outage\Output\olympiad Backup\SDB Dump"  # Path for SDB lookup files

CLUSTER_CORRECTION_PATH = r"D:\Automation\One_Outage\Output\olympiad Backup\Cluster Name Correction.xlsx"  # Correction File Path

CLUSTER_COUNT_REPORT_DIR = r"D:\Automation\One_Outage\Output\olympiad Backup\SDI\Cluster Count Report"  # Cluster Count Report Path



def clean_string(text):

    """Helper function to clean cluster names for foolproof matching"""

    if pd.isna(text):

        return ""

    text = str(text).strip().lower()

    text = re.sub(r'[^a-z0-9/]', '', text)

    return text



try:

    # Ensure directories exist

    os.makedirs(BACKUP_DEST_DIR, exist_ok=True)

    os.makedirs(REPEAT_DEST_DIR, exist_ok=True)



    # Step 2: Find all source files (Excel/CSV) starting with 'NGOR_Dashboard_Dump'

    search_pattern_xlsx = os.path.join(SOURCE_DIR, "NGOR_Dashboard_Dump*.xlsx")

    search_pattern_csv = os.path.join(SOURCE_DIR, "NGOR_Dashboard_Dump*.csv")

    all_source_files = glob.glob(search_pattern_xlsx) + glob.glob(search_pattern_csv)



    if not all_source_files:

        print(f"❌ Error: No source files found in {SOURCE_DIR}")

        exit()



    # Step 3: Get the LATEST source file based on system modified time

    latest_source_path = max(all_source_files, key=os.path.getmtime)

    latest_source_name = os.path.basename(latest_source_path)

    print(f"📂 Found the latest source file to process: {latest_source_name}")



    # Step 4: Read the latest source file

    if latest_source_path.endswith('.xlsx'):

        df_new_dump = pd.read_excel(latest_source_path)

    else:

        df_new_dump = pd.read_csv(latest_source_path)



    # Step 5: Filter rows where the outage duration is less than or equal to 10 minutes

    duration_col = "Duration of Cell Outage Minutes"

   

    if duration_col not in df_new_dump.columns:

        print(f"❌ Error: Column '{duration_col}' not found in the source file.")

        exit()

       

    df_filtered = df_new_dump[df_new_dump[duration_col] <= 10].copy()



    # 🚨 NIGHT WINDOW EXCLUSION LOGIC (Only Start Time 12 AM to 06 AM Check) 🚨

    if not df_filtered.empty:

        start_time_col = "Start Time (HHMM)"

       

        if start_time_col in df_filtered.columns:

            start_clean = df_filtered[start_time_col].astype(str).str.strip()

           

            def parse_time_series(series):

                clean_series = series.str.split('.').str[0].str.strip()

                mask_numeric = clean_series.str.match(r'^\d{3,4}$')

                clean_series = clean_series.where(~mask_numeric, clean_series.str.zfill(4).str[:2] + ":" + clean_series.str.zfill(4).str[2:])

                return pd.to_timedelta(clean_series, errors='coerce')



            start_series = parse_time_series(start_clean)

           

            zero_am_limit = pd.to_timedelta('00:00:00')

            six_am_limit = pd.to_timedelta('06:00:00')

           

            is_start_night = (start_series >= zero_am_limit) & (start_series <= six_am_limit)

            df_filtered = df_filtered[~is_start_night].copy()

        else:

            print(f"⚠️ Warning: '{start_time_col}' column not found. Skipping night window exclusion.")



    if df_filtered.empty:

        print("⚠️ No records found with duration <= 10 minutes (outside of 12 AM - 6 AM start window) in the latest dump.")

        exit()



    # Step 6: Extract and format the date from the 'Date' column

    raw_date = df_filtered["Date"].iloc[0]

    parsed_date = pd.to_datetime(raw_date)

    new_date_header = parsed_date.strftime("%d-%B-%y")

    date_ddmmyyyy = parsed_date.strftime("%d%m%Y")  # Format: DDMMYYYY (e.g. 23072026)

   

    formatted_date_val = f"{parsed_date.day}/{parsed_date.month}/{parsed_date.year}"



    # Step 7: Group by Circle and Physical ID to get the count for this latest day

    df_new_counts = df_filtered.groupby(["Circle", "Physical ID"]).size().reset_index(name=new_date_header)



    # Step 8: Check if a previous master report already exists in the Output folder

    master_files_pattern = os.path.join(MASTER_DEST_DIR, "Daily_NGOR_SDI_Backup-*.xlsx")

    existing_master_files = glob.glob(master_files_pattern)



    if existing_master_files:

        latest_master_path = max(existing_master_files, key=os.path.getmtime)

        print(f"📖 Reading previous report for mapping: {os.path.basename(latest_master_path)}")

        df_master = pd.read_excel(latest_master_path)



        if new_date_header in df_master.columns:

            df_master = df_master.drop(columns=[new_date_header])



        final_df = pd.merge(df_master, df_new_counts, on=["Circle", "Physical ID"], how="outer")

    else:

        print("🆕 First Day Setup: Creating a fresh master file.")

        final_df = df_new_counts



    final_df = final_df.fillna(0)



    # Step 10: Identify existing daily date columns

    date_columns = [col for col in final_df.columns if col not in ["Circle", "Physical ID"] and not col.startswith("WK")]



    # --- THE STRICT TRIGGER RULE (8th Day Check & Reset) ---

    if len(date_columns) > 7:

        print("🔄 Calculating Countif (>0) for past 7 days and replacing the WK column...")

        week_dates_to_sum = date_columns[:7]

       

        start_dt = pd.to_datetime(week_dates_to_sum[0])

        end_dt = pd.to_datetime(week_dates_to_sum[-1])

        new_wk_header = f"WK({start_dt.strftime('%d\'%b')}-{end_dt.strftime('%d\'%b')})"

       

        final_df[new_wk_header] = (final_df[week_dates_to_sum] > 0).sum(axis=1)

       

        old_wk_cols = [col for col in final_df.columns if col.startswith("WK") and col != new_wk_header]

        final_df = final_df.drop(columns=old_wk_cols)

        final_df = final_df.drop(columns=week_dates_to_sum)

       

        remaining_dates = date_columns[7:]

        cols_order = ["Circle", "Physical ID", new_wk_header] + remaining_dates

        final_df = final_df[cols_order]

        date_columns = remaining_dates



    # Step 11: Clean up rows

    wk_columns = [col for col in final_df.columns if col.startswith("WK")]

    all_numeric_cols = wk_columns + date_columns

   

    if all_numeric_cols:

        final_df = final_df[final_df[all_numeric_cols].sum(axis=1) > 0]



    # Step 12: Convert numeric columns to clean integers

    for col in final_df.columns:

        if col not in ["Circle", "Physical ID"]:

            final_df[col] = final_df[col].astype(int)



    # Step 13: Save the Master History Dataframe

    # Step 13: Save the Master History Dataframe

    output_file_name = f"Daily_NGOR_SDI_Backup-{date_ddmmyyyy}.xlsx"

    master_final_path = os.path.join(MASTER_DEST_DIR, output_file_name)

    final_df.to_excel(master_final_path, index=False)

    print(f"✅ Success! Master History Backup saved at: {master_final_path}")





    # ===============================================================================================================

    # 🚨 STAGE 2 & 3: REPEAT OUTAGE MAPPING 🚨

    # ===============================================================================================================

    print("⏳ Starting Stage 2 & 3: Repeat Report Processing and Corrections...")



    # Filter repeat condition (Even if empty on Day 1/Day 8, flow continues)

    if len(date_columns) < 2:

        print("ℹ️ Single Daily Date detected (Day 1/Day 8 after WK reset). Proceeding to build Summary with 0/blank count.")

        repeat_df = pd.DataFrame(columns=final_df.columns)

    else:

        daily_active_days = (final_df[date_columns] > 0).astype(int).sum(axis=1)

        has_daily_repeat = daily_active_days >= 2

       

        if wk_columns:

            active_wk_col = wk_columns[0]

            has_wk_condition = final_df[active_wk_col] >= 2

        else:

            has_wk_condition = True

           

        repeat_condition = has_daily_repeat & has_wk_condition

        repeat_df = final_df[repeat_condition].copy()



    history_cols = [col for col in final_df.columns if col not in ["Circle", "Physical ID"]]

    standard_cols = ["Circle", "Physical ID", "Cluster_Name", "Correct_Cluster_Name", "Unique_MS2", "RBS_TYPE"]

    all_repeat_cols = standard_cols + history_cols



    if repeat_df.empty:

        print("ℹ️ No repeat records found for today. Creating blank Repeat Sites backup.")

        repeat_output_df = pd.DataFrame(columns=all_repeat_cols)

    else:

        repeat_output_df = repeat_df.drop_duplicates(subset=["Physical ID"]).copy()

        repeat_output_df["Cluster_Name"] = None

        repeat_output_df["Correct_Cluster_Name"] = ""  

        repeat_output_df["Unique_MS2"] = None          

        repeat_output_df["RBS_TYPE"] = None            

       

        sdb_pattern_xlsx = os.path.join(SDB_DUMP_DIR, "*.xlsx")

        sdb_pattern_csv = os.path.join(SDB_DUMP_DIR, "*.csv")

        all_sdb_files = glob.glob(sdb_pattern_xlsx) + glob.glob(sdb_pattern_csv)

       

        if all_sdb_files:

            print(f"📂 Loading SDB Dump files for Advanced VLOOKUP from: {SDB_DUMP_DIR}")

            sdb_list = []

            for f in all_sdb_files:

                try:

                    temp_df = pd.read_excel(f) if f.endswith('.xlsx') else pd.read_csv(f)

                    for c in temp_df.columns:

                        temp_df[c] = temp_df[c].astype(str).str.strip()

                    sdb_list.append(temp_df)

                except Exception as e:

                    print(f"⚠️ Could not read SDB file {os.path.basename(f)}: {e}")

           

            if sdb_list:

                df_sdb_master = pd.concat(sdb_list, ignore_index=True)

                repeat_output_df["Physical ID"] = repeat_output_df["Physical ID"].astype(str).str.strip()

               

                lookup_exact_cl = df_sdb_master.set_index("PHYSICAL_SITE_ID")["CLUSTER_NAME"].to_dict()

                repeat_output_df["Cluster_Name"] = repeat_output_df["Physical ID"].map(lookup_exact_cl)

               

                for length in range(12, 7, -1):

                    blank_mask = repeat_output_df["Cluster_Name"].isna() | (repeat_output_df["Cluster_Name"] == "nan") | (repeat_output_df["Cluster_Name"] == "")

                    if not blank_mask.any():

                        break

                    df_sdb_master["sliced_key"] = df_sdb_master["PHYSICAL_SITE_ID"].str[:length]

                    lookup_sliced_cl = df_sdb_master.drop_duplicates(subset=["sliced_key"]).set_index("sliced_key")["CLUSTER_NAME"].to_dict()

                    repeat_output_df.loc[blank_mask, "Cluster_Name"] = repeat_output_df.loc[blank_mask, "Physical ID"].str[:length].map(lookup_sliced_cl)

               

                fallback_cols = ["SITE_ID_2G", "CELL_ID_2G", "SITE_STATUS_3G", "CELL_ID_4G", "Cell_ID_4G1", "NEW_SITE_ID_4G", "NR_Site_ID", "Cell_Name_5G"]

                for col in fallback_cols:

                    blank_mask = repeat_output_df["Cluster_Name"].isna() | (repeat_output_df["Cluster_Name"] == "nan") | (repeat_output_df["Cluster_Name"] == "")

                    if not blank_mask.any() or col not in df_sdb_master.columns:

                        break

                    lookup_alt_cl = df_sdb_master.drop_duplicates(subset=[col]).set_index(col)["CLUSTER_NAME"].to_dict()

                    repeat_output_df.loc[blank_mask, "Cluster_Name"] = repeat_output_df.loc[blank_mask, "Physical ID"].map(lookup_alt_cl)



                if "MS1_MS2" in df_sdb_master.columns and "RBS_TYPE" in df_sdb_master.columns:

                    ms2_mask = df_sdb_master["MS1_MS2"].str.upper() == "MS2"

                    exclude_rbs = ["AOR", "ISC", "OSC"]

                    rbs_mask = ~df_sdb_master["RBS_TYPE"].str.upper().isin(exclude_rbs)

                    df_sdb_filtered = df_sdb_master[ms2_mask & rbs_mask].copy()

                   

                    if not df_sdb_filtered.empty:

                        lookup_exact_ms2 = df_sdb_filtered.set_index("PHYSICAL_SITE_ID")["MS1_MS2"].to_dict()

                        repeat_output_df["Unique_MS2"] = repeat_output_df["Physical ID"].map(lookup_exact_ms2)

                       

                        for length in range(12, 7, -1):

                            blank_mask = repeat_output_df["Unique_MS2"].isna() | (repeat_output_df["Unique_MS2"] == "nan") | (repeat_output_df["Unique_MS2"] == "")

                            if not blank_mask.any(): break

                            df_sdb_filtered["sliced_key"] = df_sdb_filtered["PHYSICAL_SITE_ID"].str[:length]

                            lookup_sliced_ms2 = df_sdb_filtered.drop_duplicates(subset=["sliced_key"]).set_index("sliced_key")["MS1_MS2"].to_dict()

                            repeat_output_df.loc[blank_mask, "Unique_MS2"] = repeat_output_df.loc[blank_mask, "Physical ID"].str[:length].map(lookup_sliced_ms2)

                           

                        for col in fallback_cols:

                            blank_mask = repeat_output_df["Unique_MS2"].isna() | (repeat_output_df["Unique_MS2"] == "nan") | (repeat_output_df["Unique_MS2"] == "")

                            if not blank_mask.any() or col not in df_sdb_filtered.columns: break

                            lookup_alt_ms2 = df_sdb_filtered.drop_duplicates(subset=[col]).set_index(col)["MS1_MS2"].to_dict()

                            repeat_output_df.loc[blank_mask, "Unique_MS2"] = repeat_output_df.loc[blank_mask, "Physical ID"].map(lookup_alt_ms2)



                        lookup_exact_rbs = df_sdb_filtered.set_index("PHYSICAL_SITE_ID")["RBS_TYPE"].to_dict()

                        repeat_output_df["RBS_TYPE"] = repeat_output_df["Physical ID"].map(lookup_exact_rbs)

                       

                        for length in range(12, 7, -1):

                            blank_mask = repeat_output_df["RBS_TYPE"].isna() | (repeat_output_df["RBS_TYPE"] == "nan") | (repeat_output_df["RBS_TYPE"] == "")

                            if not blank_mask.any(): break

                            df_sdb_filtered["sliced_key"] = df_sdb_filtered["PHYSICAL_SITE_ID"].str[:length]

                            lookup_sliced_rbs = df_sdb_filtered.drop_duplicates(subset=["sliced_key"]).set_index("sliced_key")["RBS_TYPE"].to_dict()

                            repeat_output_df.loc[blank_mask, "RBS_TYPE"] = repeat_output_df.loc[blank_mask, "Physical ID"].str[:length].map(lookup_sliced_rbs)

                           

                        for col in fallback_cols:

                            blank_mask = repeat_output_df["RBS_TYPE"].isna() | (repeat_output_df["RBS_TYPE"] == "nan") | (repeat_output_df["RBS_TYPE"] == "")

                            if not blank_mask.any() or col not in df_sdb_filtered.columns: break

                            lookup_alt_rbs = df_sdb_filtered.drop_duplicates(subset=[col]).set_index(col)["RBS_TYPE"].to_dict()

                            repeat_output_df.loc[blank_mask, "RBS_TYPE"] = repeat_output_df.loc[blank_mask, "Physical ID"].map(lookup_alt_rbs)

        else:

            print(f"⚠️ No SDB Dump files found in {SDB_DUMP_DIR}.")



        repeat_output_df["Cluster_Name"] = repeat_output_df["Cluster_Name"].fillna("").replace("nan", "").astype(str).str.strip()

       

        for col in ["Unique_MS2", "RBS_TYPE"]:

            repeat_output_df[col] = repeat_output_df[col].fillna("").replace("nan", "").astype(str).str.strip()

       

        repeat_output_df = repeat_output_df.drop_duplicates(subset=["Physical ID"], keep="first").copy()



        # STAGE 3: CLUSTER NAME CORRECTION

        if os.path.exists(CLUSTER_CORRECTION_PATH):

            print(f"📖 Reading Correction file from: {CLUSTER_CORRECTION_PATH}")

            try:

                df_correction = pd.read_excel(CLUSTER_CORRECTION_PATH)

                df_correction["CL1_Clean"] = df_correction["CL1"].apply(clean_string)

                df_correction["CL2"] = df_correction["CL2"].astype(str).str.strip()

                correction_lookup = df_correction.drop_duplicates(subset=["CL1_Clean"]).set_index("CL1_Clean")["CL2"].to_dict()

               

                repeat_output_df["Cluster_Clean"] = repeat_output_df["Cluster_Name"].apply(clean_string)

                repeat_output_df["Correct_Cluster_Name"] = repeat_output_df["Cluster_Clean"].map(correction_lookup)

                repeat_output_df = repeat_output_df.drop(columns=["Cluster_Clean"])

            except Exception as ex_corr:

                print(f"⚠️ Error processing Cluster Name Correction file: {ex_corr}")

        else:

            print(f"⚠️ Correction file not found at {CLUSTER_CORRECTION_PATH}. Mapping skipped.")

           

        repeat_output_df["Correct_Cluster_Name"] = repeat_output_df["Correct_Cluster_Name"].fillna("").replace("nan", "").astype(str).str.strip()

       

        repeat_output_df["Cluster_Name"] = repeat_output_df["Cluster_Name"].str.lower()

        repeat_output_df["Correct_Cluster_Name"] = repeat_output_df["Correct_Cluster_Name"].str.lower()

       

        # Set final column order: Details first, then history columns

        repeat_output_df = repeat_output_df[all_repeat_cols]



    # SUMMARY SHEET PIVOT & VLOOKUP LOGIC (Always runs)

    print("⏳ Fetching latest Cluster Count Report for Summary Sheet...")

    df_summary = pd.DataFrame()

   

    count_pattern_xlsx = os.path.join(CLUSTER_COUNT_REPORT_DIR, "*.xlsx")

    count_pattern_csv = os.path.join(CLUSTER_COUNT_REPORT_DIR, "*.csv")

    all_count_files = glob.glob(count_pattern_xlsx) + glob.glob(count_pattern_csv)

   

    if all_count_files:

        latest_count_file = max(all_count_files, key=os.path.getmtime)

        print(f"📂 Found latest Cluster Count file: {os.path.basename(latest_count_file)}")

       

        df_raw_count = pd.read_excel(latest_count_file) if latest_count_file.endswith('.xlsx') else pd.read_csv(latest_count_file)

       

        req_cols = ["CIRCLE", "Cluster_Name1", "Total Site count"]

       

        if all(col in df_raw_count.columns for col in req_cols):

            df_summary = df_raw_count[req_cols].copy()

           

            if os.path.exists(CLUSTER_CORRECTION_PATH):

                df_corr_file = pd.read_excel(CLUSTER_CORRECTION_PATH)

                df_corr_file["CL1_Clean"] = df_corr_file["CL1"].apply(clean_string)

                df_corr_file["CL2"] = df_corr_file["CL2"].astype(str).str.strip()

               

                if "CL3" in df_corr_file.columns:

                    df_corr_file["CL3"] = df_corr_file["CL3"].astype(str).str.strip()

                    summary_cl3_lookup = df_corr_file.drop_duplicates(subset=["CL1_Clean"]).set_index("CL1_Clean")["CL3"].to_dict()

                else:

                    summary_cl3_lookup = {}

                    print("⚠️ Warning: CL3 column missing in Cluster Name Correction.xlsx")



                summary_correction_lookup = df_corr_file.drop_duplicates(subset=["CL1_Clean"]).set_index("CL1_Clean")["CL2"].to_dict()

               

                df_summary["Cluster_Name1_Clean"] = df_summary["Cluster_Name1"].apply(clean_string)

                df_summary["Cluster"] = df_summary["Cluster_Name1_Clean"].map(summary_correction_lookup)

                df_summary["Correct_Cluster_Name"] = df_summary["Cluster_Name1_Clean"].map(summary_cl3_lookup)

                df_summary = df_summary.drop(columns=["Cluster_Name1_Clean"])

            else:

                print("⚠️ Warning: Correction file missing during Summary Mapping. Setting blank.")

                df_summary["Cluster"] = ""

                df_summary["Correct_Cluster_Name"] = ""



            df_summary["Cluster"] = df_summary["Cluster"].fillna("").replace("nan", "").astype(str).str.strip()

            df_summary["Correct_Cluster_Name"] = df_summary["Correct_Cluster_Name"].fillna("").replace("nan", "").astype(str).str.strip()



            # MS2 ONLY COUNT PIVOT LOGIC

            cluster_ms2_pivot_count = {}

            if not repeat_output_df.empty:

                ms2_clean_series = repeat_output_df["Unique_MS2"].astype(str).str.strip().str.lower()

                valid_ms2_mask = (

                    (repeat_output_df["Unique_MS2"].notna()) &

                    (ms2_clean_series != "") &

                    (ms2_clean_series != "nan")

                )

               

                valid_ms2_df = repeat_output_df[valid_ms2_mask].drop_duplicates(subset=["Physical ID"]).copy()

                valid_ms2_df["Cluster_Name_Clean"] = valid_ms2_df["Cluster_Name"].apply(clean_string)

               

                for cluster_nm, grp in valid_ms2_df.groupby("Cluster_Name_Clean"):

                    c_clean = str(cluster_nm).strip().lower()

                    cluster_ms2_pivot_count[c_clean] = len(grp)



            total_repeat_site_counts_list = []

           

            for index, row in df_summary.iterrows():

                target_cluster_name = str(row["Cluster_Name1"]).strip()

                clean_full_name = clean_string(target_cluster_name)

               

                if clean_full_name in cluster_ms2_pivot_count:

                    total_sum_count = cluster_ms2_pivot_count[clean_full_name]

                else:

                    if "/" in target_cluster_name:

                        parts = [cp.strip() for cp in target_cluster_name.split("/") if cp.strip()]

                    else:

                        parts = [target_cluster_name]

                       

                    total_sum_count = 0

                    for part in parts:

                        clean_part = clean_string(part)

                        total_sum_count += cluster_ms2_pivot_count.get(clean_part, 0)

                   

                total_repeat_site_counts_list.append(total_sum_count)

               

            df_summary["Total Repeat Sites count"] = total_repeat_site_counts_list

            df_summary["Total Repeat Sites count"] = df_summary["Total Repeat Sites count"].fillna(0).astype(int)

           

            df_summary["Total Site count"] = pd.to_numeric(df_summary["Total Site count"], errors='coerce').fillna(0)

            df_summary["%"] = df_summary.apply(

                lambda r: (r["Total Repeat Sites count"] / r["Total Site count"] * 100) if r["Total Site count"] > 0 else 0,

                axis=1

            ).round(2)



            df_summary["Date"] = formatted_date_val

           

            final_summary_cols = ["CIRCLE", "Cluster_Name1", "Total Site count", "Cluster", "Total Repeat Sites count", "%", "Date", "Correct_Cluster_Name"]

            for col in final_summary_cols:

                if col not in df_summary.columns:

                    df_summary[col] = ""

            df_summary = df_summary[final_summary_cols]

           

        else:

            print("⚠️ Required columns missing in the latest Cluster Count report.")

    else:

        print(f"⚠️ No files found inside {CLUSTER_COUNT_REPORT_DIR}")



    # ===============================================================================================================

    # FILE SAVING LOGIC

    # ===============================================================================================================

   

    # 1. Save 'Repeat sites' sheet to Backup folder: SDI_NWO_Backup_DDMMYYYY.xlsx

    backup_file_name = f"SDI_NWO_Backup_{date_ddmmyyyy}.xlsx"

    backup_final_path = os.path.join(BACKUP_DEST_DIR, backup_file_name)

    repeat_output_df.to_excel(backup_final_path, sheet_name="Repeat sites", index=False)

    print(f"✅ Success! Repeat sites backup saved at: {backup_final_path}")



    # 2. Save 'Summary' sheet to Dashboard folder: SDI_NWO_DDMMYYYY.xlsx

    dashboard_file_name = f"SDI_NWO_{date_ddmmyyyy}.xlsx"

    dashboard_final_path = os.path.join(REPEAT_DEST_DIR, dashboard_file_name)

   

    if not df_summary.empty:

        df_summary.to_excel(dashboard_final_path, sheet_name="Summary", index=False)

    else:

        empty_summary = pd.DataFrame(columns=["CIRCLE", "Cluster_Name1", "Total Site count", "Cluster", "Total Repeat Sites count", "%", "Date", "Correct_Cluster_Name"])

        empty_summary.to_excel(dashboard_final_path, sheet_name="Summary", index=False)

       

    print(f"✅ Success! Summary report saved at: {dashboard_final_path}")



except Exception as error_message:

    print(f"⚠️ An error occurred during execution: {error_message}") 
