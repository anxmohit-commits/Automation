import os  # Importing os module for operating system dependent functionality like paths
import glob  # Importing glob module for pattern matching file paths
import re  # Importing re module for regular expressions used in date extraction
import pandas as pd  # Importing pandas for data manipulation and analysis using DataFrames

# ==============================================================================
# STEP 1: READ LATEST DAILY REPORT (SYSTEM MODIFIED) & DYNAMIC DATE NAMING
# ==============================================================================

# 1. Folder Paths Configuration
source_dir = r"D:\Automation\One_Outage\Output\Daily_Combined_Dump"  # Directory path where raw daily reports are stored
final_output_dir = r"D:\Automation\One_Outage\Output\olympiad Backup\Site wise CMO\Output"  # Directory path for output dashboards

# Ensure the final output directory exists upfront
if not os.path.exists(final_output_dir):  # Checking if the target output directory does not exist
    os.makedirs(final_output_dir)  # Creating the directory recursively if it is missing

# ------------------------------------------------------------------------------
START_DATE = None  # Start date variable for historical data range backfilling (e.g., "25-06-2026")
END_DATE = None   # End date variable for historical data range backfilling (e.g., "30-06-2026")
# ------------------------------------------------------------------------------

# 2. FILE SELECTION LOGIC
files_to_process = []  # Initializing an empty list to store file paths that need processing

if START_DATE is not None and END_DATE is not None:  # Checking if both start and end dates are provided for backfill mode
    print(f"--- Range Backfill Mode Active! Processing from {START_DATE} to {END_DATE} ---")  # Logging backfill mode activation
    start_dt = pd.to_datetime(START_DATE, format='%d-%m-%Y')  # Converting start date string into a pandas datetime object
    end_dt = pd.to_datetime(END_DATE, format='%d-%m-%Y')  # Converting end date string into a pandas datetime object
    date_range = pd.date_range(start=start_dt, end=end_dt)  # Generating a continuous range of dates between start and end
    
    for single_date in date_range:  # Looping through each individual date in the generated date range
        formatted_date_str = single_date.strftime('%d-%m-%Y')  # Formatting the current date loop object into DD-MM-YYYY string
        specific_file_name = f"NGOR_Dashboard_Dump_{formatted_date_str}.xlsx"  # Generating the expected source filename for this date
        input_file_path = os.path.join(source_dir, specific_file_name)  # Creating full absolute path for the specific file
        
        if os.path.exists(input_file_path):  # Checking if the constructed file path actually exists on the disk
            files_to_process.append(input_file_path)  # Adding the valid existing file path to the processing list
        else:  # Executed if the file for the specific date is missing
            print(f"Warning: File missing for date {formatted_date_str}, skipping.")  # Printing a warning message for the missing file
            
else:  # Executed if start_date and end_date are None, falling back to normal daily mode
    print("--- Normal Daily Mode Active (Latest System Modified File) ---")  # Logging normal daily execution mode
    excel_files = glob.glob(os.path.join(source_dir, "*.xlsx"))  # Retrieving all Excel files (.xlsx) from the source directory
    if not excel_files:  # Checking if no excel files were found in the source directory
        raise FileNotFoundError(f"Source path par koi Excel (.xlsx) file nahi mili: {source_dir}")  # Raising error if source folder is empty
    
    input_file_path = max(excel_files, key=os.path.getmtime)  # Finding the freshest file using the latest system modification time
    print(f"System Modified Date ke mutabik sabse FRESH file mila: '{os.path.basename(input_file_path)}'")  # Logging the selected file name
    files_to_process.append(input_file_path)  # Adding the single latest file path to the processing list


# 3. SEQUENTIAL PROCESSING LOOP
for file_path in files_to_process:  # Iterating through all verified files collected for processing
    current_file_name = os.path.basename(file_path)  # Extracting only the filename from the complete file path
    print(f"\nProcessing File: {current_file_name}")  # Logging the filename that is currently being processed
    
    # DYNAMIC DATE EXTRACTION FROM SOURCE FILE NAME
    date_match = re.search(r'\d{2}-\d{2}-\d{4}', current_file_name)  # Searching for a DD-MM-YYYY pattern inside the filename
    if date_match:  # Checking if a valid date pattern was found by regex
        file_date_str = date_match.group(0)  # Extracting the exact matched date string group
    else:  # Executed if no date pattern is found in the filename
        file_date_str = pd.Timestamp.now().strftime('%d-%m-%Y')  # Falling back to the current system date as string
        print(f"Warning: Filename me date nahi mili, current date use ho rahi hai: {file_date_str}")  # Logging fallback warning
    
    # --- DYNAMIC DATE, MONTH & YEAR FORMATTING (e.g., 26-June-2026) ---
    try:  # Using try block to catch potential datetime formatting exceptions
        date_month_year_str = pd.to_datetime(file_date_str, format='%d-%m-%Y').strftime('%d-%B-%Y')  # Converting date into DD-Month-YYYY format
    except Exception:  # Fallback handler in case parsing fails
        date_month_year_str = pd.Timestamp.now().strftime('%d-%B-%Y')  # Assigning current date in DD-Month-YYYY format as fallback
    
    # Dashboard path keeps your dynamic date mapping format
    #dashboard_file_path = os.path.join(final_output_dir, f"Daily_Ngor_cmo_Backup_{file_date_str}.csv")  # Generating final dashboard CSV path
    # Format date as DDMMYYYY for file naming (e.g., 26062026)
    
    date_ddmmyyyy = file_date_str.replace("-", "")
    dashboard_file_path = os.path.join(final_output_dir, f"Daily_Ngor_cmo_Backup_{date_ddmmyyyy}.csv")  # Generating final dashboard CSV path
    
    print(f"Target Output File Path: {dashboard_file_path}")  # Printing the final dashboard output path for user tracking
    
    try:  # Using try block to catch exceptions during file read operations
        df_raw = pd.read_excel(file_path, sheet_name="One_Outage", dtype=str)  # Reading the specific sheet from Excel file as string data
    except Exception as e:  # Catching any exception during reading (like missing sheet or corrupt file)
        print(f"Error reading {current_file_name}: {e}. Skipping.")  # Printing failure details
        continue  # Skipping the rest of this loop iteration and moving to the next file
    
    required_columns = [  # Defining the mandatory columns required from the raw sheet for tracking
        "Circle", 
        "Date", 
        "Physical ID", 
        "Colo Site ID ( For Future Ref)", 
        "Total Duration of Outage (Minutes) - All Tech"
    ]
    
    missing_cols = [col for col in required_columns if col not in df_raw.columns]  # Finding which required columns are absent in data
    if missing_cols:  # Checking if there are any missing columns in the file
        print(f"Error: Required columns {missing_cols} missing in {current_file_name}. Skipping.")  # Printing validation error
        continue  # Skipping this file since it lacks necessary structural data

    df_extracted = df_raw[required_columns].copy()  # Creating a deep copy of the DataFrame with only the required columns

    # Outage Minutes to numeric
    df_extracted["Total Duration of Outage (Minutes) - All Tech"] = pd.to_numeric(  # Converting string minutes data into float or integer types
        df_extracted["Total Duration of Outage (Minutes) - All Tech"], errors='coerce'  # Coercing invalid non-numeric texts into NaN values
    ).fillna(0)  # Replacing all NaN cell entries with 0 values

    # Date string format standardisation "DD-Month-YY"
    df_extracted["Date"] = pd.to_datetime(df_extracted["Date"], errors='coerce', format='mixed').dt.strftime('%d-%B-%y')  # Parsing and formatting dates
    df_extracted = df_extracted.dropna(subset=["Date"])  # Dropping rows where the Date column could not be parsed and resulted in NaN

    # Pivot today's data
    df_pivot = df_extracted.pivot_table(  # Reshaping data into cross-tabulation table format
        index=["Circle", "Physical ID"],  # Grouping rows based on unique combination of Circle and Physical ID
        columns="Date",  # Making unique dates from file as columns headers
        values="Total Duration of Outage (Minutes) - All Tech",  # Aggregating values from outage minutes column
        aggfunc="sum"  # Summing up duplicate logs for same site on same date
    ).reset_index()  # Converting indices back to columns for flat table representation

    df_pivot.columns.name = None  # Removing the index metadata name from column axis
    df_today_final = df_pivot.drop_duplicates(subset=["Circle", "Physical ID"])  # Safely ensuring no duplicate rows remain for the base keys


    # 4. HISTORICAL MERGE (WITH DATE-SPECIFIC MASTER DASHBOARD)
    if os.path.exists(dashboard_file_path):  # Checking if an existing historical dashboard file already exists for this track
        df_history = pd.read_csv(dashboard_file_path, dtype=str)  # Reading current historical data as string to prevent formatting corruption
        
        df_merged = pd.merge(df_history, df_today_final, on=["Circle", "Physical ID"], how="outer")  # Outer joining old history with new data
        df_merged = df_merged.fillna("0")  # Filling non-matching entries across dates with string "0"
        
        static_cols = ["Circle", "Physical ID"]  # Declaring columns that represent identifiers and should remain static on left side
        date_cols = [col for col in df_merged.columns if col not in static_cols]  # Filtering out all non-static columns to extract date headers
        
        # Chronological Sort
        actual_dates = pd.to_datetime(date_cols, format='%d-%B-%y', errors='coerce')  # Temporarily converting headers to dates for sorting
        date_mapping = sorted(zip(actual_dates, date_cols), key=lambda x: x[0])  # Sorting date headers chronologically from past to present
        sorted_date_cols = [str_col for real_date, str_col in date_mapping if pd.notna(real_date)]  # Re-extracting sorted string header names
        
        final_columns_order = static_cols + sorted_date_cols  # Joining the static headers with chronologically sorted date headers
        df_final_output = df_merged[final_columns_order]  # Re-ordering DataFrame layout to align with chronological columns
        df_final_output[sorted_date_cols] = df_final_output[sorted_date_cols].apply(pd.to_numeric, errors='coerce').fillna(0)  # Enforcing numeric types
    else:  # Executed if no historical dashboard existed previously for this tracking configuration
        print(f"Initializing new master file for date: {file_date_str}")  # Logging creation of a brand new master tracker file
        df_final_output = df_today_final  # Directly setting current processed data as final output dataset

    # 5. SAVE PROGRESS (Dynamic Date-Stamped File Name)
    df_final_output.to_csv(dashboard_file_path, index=False)  # Saving data to dashboard CSV path without index columns
    print(f"Successfully saved dynamic report: {os.path.basename(dashboard_file_path)}")  # Logging successful save event


    # ==============================================================================
    # STEP 3: ADVANCED CASCADING CLUSTER MAPPING FROM SDB DUMP
    # ==============================================================================
    sdb_dump_dir = r"D:\Automation\One_Outage\Output\olympiad Backup\SDB Dump"  # Directory where configuration files are located

    if os.path.exists(dashboard_file_path):  # Checking if dashboard file is available for processing configuration parameters
        print(f"\n--- Executing Step 3: Advanced Mapping for {file_date_str} ---")  # Logging Step 3 initialization
        
        sdb_files = glob.glob(os.path.join(sdb_dump_dir, "*.csv"))  # Collecting all inventory CSV configuration files
        if not sdb_files:  # Handling edge case where inventory folder has no files
            print(f"Warning: SDB Dump path par koi CSV nahi mili: {sdb_dump_dir}")  # Logging warning about empty folder
        else:  # Executed if configuration inventory data is found
            sdb_list = []  # Creating temporary list to store separate inventory dataframes
            for file in sdb_files:  # Iterating through individual inventory CSV files found
                try:  # Protection block against individual corrupt files
                    cols_to_read = [  # Specifying target subset of columns to load to save memory overhead
                        "PHYSICAL_SITE_ID", "CLUSTER_NAME", "CELL_ID_2G", "CELL_ID_4G", 
                        "Cell_ID_4G1", "Cell_Name_5G", "SITE_ID_2G", "SITE_ID_4G", 
                        "NR_Site_ID", "NEW_SITE_ID_4G", "Site_Name_5G",
                        "MS1_MS2", "RBS_TYPE"
                    ]
                    df_sdb_single = pd.read_csv(file, dtype=str, usecols=lambda c: c in cols_to_read)  # Loading specified columns as strings
                    sdb_list.append(df_sdb_single)  # Appending valid dataframe to consolidation list
                except Exception as e:  # Catching any individual parsing errors
                    print(f"File read error {os.path.basename(file)}: {e}")  # Logging individual inventory file errors
            
            df_sdb = pd.concat(sdb_list, ignore_index=True).drop_duplicates()  # Concatenating list into a master lookup dataset and dropping duplicate entries
            
            if "MS1_MS2" in df_sdb.columns:  # Validating if column exists before operations
                df_sdb["MS1_MS2"] = df_sdb["MS1_MS2"].fillna("").astype(str).str.strip()  # Cleansing spaces and replacing null values
            if "RBS_TYPE" in df_sdb.columns:  # Validating column presence
                df_sdb["RBS_TYPE"] = df_sdb["RBS_TYPE"].fillna("").astype(str).str.strip()  # Standardizing text by removing whitespace and filling nulls
            if "CLUSTER_NAME" in df_sdb.columns:  # Validating column presence
                df_sdb["CLUSTER_NAME"] = df_sdb["CLUSTER_NAME"].fillna("").astype(str).str.strip()  # Removing outer spaces from configuration cluster names

            df_report = pd.read_csv(dashboard_file_path, dtype=str)  # Loading the newly generated report dashboard for field mappings
            
            required_static = ["Circle", "Cluster_Name", "Correct_Cluster_Name", "Unique_MS2", "RBS_TYPE", "Physical ID"]  # Expected layout framework keys
            for col in required_static:  # Looping through layout keys
                if col not in df_report.columns:  # Checking if a specific structure key is completely missing
                    df_report[col] = ""  # Initializing blank columns for missing structure blocks to preserve data layout

            df_report["Cluster_Name"] = df_report["Cluster_Name"].fillna("").astype(str).str.strip().str.lower()  # Standardizing targets to lowercase
            df_report["Unique_MS2"] = df_report["Unique_MS2"].fillna("").astype(str).str.strip()  # Cleansing targets from trailing whitespaces
            df_report["RBS_TYPE"] = df_report["RBS_TYPE"].fillna("").astype(str).str.strip()  # Formatting targeting elements uniformly
            df_report["Physical ID"] = df_report["Physical ID"].fillna("").astype(str).str.strip()  # Aligning lookup identifiers for exact match operations

            map_cluster = dict(zip(df_sdb["PHYSICAL_SITE_ID"], df_sdb["CLUSTER_NAME"]))  # Building map dictionary for Site ID to Cluster Name
            
            df_ms2_filtered = df_sdb[df_sdb["MS1_MS2"].str.upper() == "MS2"]  # Subsetting source inventory data strictly to MS2 type rows
            map_ms2 = dict(zip(df_ms2_filtered["PHYSICAL_SITE_ID"], df_ms2_filtered["MS1_MS2"]))  # Creating dictionary map for MS2 flags
            
            excluded_rbs = ["AOR", "ISC", "OSC"]  # Exclusion list criteria for network equipment types
            df_rbs_filtered = df_sdb[~df_sdb["RBS_TYPE"].str.upper().isin(excluded_rbs)]  # Filtering out any rows matching the exclusions
            map_rbs = dict(zip(df_rbs_filtered["PHYSICAL_SITE_ID"], df_rbs_filtered["RBS_TYPE"]))  # Building map dictionary for valid equipment types

            for idx, row in df_report.iterrows():  # Iterating row by row to execute primary exact-match mappings
                pid = row["Physical ID"]  # Storing the unique target Physical ID identifier
                if row["Cluster_Name"] in ["", "0", "nan"] and pid in map_cluster:  # Checking if mapping field is missing and exists in lookup dict
                    df_report.at[idx, "Cluster_Name"] = str(map_cluster[pid]).lower()  # Setting lowercased cluster value at precise location
                if df_report.at[idx, "Unique_MS2"] in ["", "0", "nan"] and pid in map_ms2:  # Validating empty target flag and presence in dictionary
                    df_report.at[idx, "Unique_MS2"] = map_ms2[pid]  # Assigning flag mapping directly at row coordinate
                if df_report.at[idx, "RBS_TYPE"] in ["", "0", "nan"] and pid in map_rbs:  # Checking blank space and lookup availability
                    df_report.at[idx, "RBS_TYPE"] = map_rbs[pid]  # Injecting asset equipment parameter value into row data

            for length in [12, 11, 10, 9, 8]:  # Cascading length loops to resolve wildcards or partial matches dynamically
                map_c_sliced = {str(k)[:length]: v for k, v in map_cluster.items() if len(str(k)) >= length}  # Creating sliced lookup dictionary for Cluster
                map_m_sliced = {str(k)[:length]: v for k, v in map_ms2.items() if len(str(k)) >= length}  # Creating sliced dictionary for MS2 flags
                map_r_sliced = {str(k)[:length]: v for k, v in map_rbs.items() if len(str(k)) >= length}  # Creating sliced lookup map for equipment codes
                
                for idx, row in df_report.iterrows():  # Executing fallback loop for unmatched records using sliced characters
                    pid_slice = str(row["Physical ID"])[:length]  # Slicing target asset identifier string to match current loop length
                    if df_report.at[idx, "Cluster_Name"] in ["", "0", "nan"] and pid_slice in map_c_sliced:  # Validating missing states
                        df_report.at[idx, "Cluster_Name"] = str(map_c_sliced[pid_slice]).lower()  # Mapping partial matching key details
                    if df_report.at[idx, "Unique_MS2"] in ["", "0", "nan"] and pid_slice in map_m_sliced:  # Checking if still unresolved
                        df_report.at[idx, "Unique_MS2"] = map_m_sliced[pid_slice]  # Resolving flag via sliced map configurations
                    if df_report.at[idx, "RBS_TYPE"] in ["", "0", "nan"] and pid_slice in map_r_sliced:  # Final checks for equipment field
                        df_report.at[idx, "RBS_TYPE"] = map_r_sliced[pid_slice]  # Mapping equipment information with partial match logic

            df_report["Cluster_Name"] = df_report["Cluster_Name"].replace(["nan", "0"], "").str.lower()  # Cleaning garbage artifacts from clusters
            df_report["Unique_MS2"] = df_report["Unique_MS2"].replace(["nan", "0"], "")  # Stripping string nulls out from configuration flags
            df_report["RBS_TYPE"] = df_report["RBS_TYPE"].replace(["nan", "0"], "")  # Final scrubbing for equipment identity metrics
            
            dynamic_date_headers = [col for col in df_report.columns if col not in required_static]  # Splitting raw chronological track columns
            desired_column_layout = required_static + dynamic_date_headers  # Structuring columns with operational layouts on the leftside
            
            df_final_ordered_report = df_report[desired_column_layout]  # Enforcing the fixed standard framework layout over data columns
            df_final_ordered_report.to_csv(dashboard_file_path, index=False)  # Saving progressive changes safely back onto the specific dashboard
            print("Step 3 Completed successfully!")  # Outputting step status logs


    # ==============================================================================
    # STEP 4: CLUSTER NAME CORRECTION
    # ==============================================================================
    correction_file_path = r"D:\Automation\One_Outage\Output\olympiad Backup\Cluster Name Correction.xlsx"  # Path to translation dictionary rules file

    if os.path.exists(dashboard_file_path) and os.path.exists(correction_file_path):  # Verifying availability of working data and rule dictionary
        print(f"--- Executing Step 4: Applying Cluster Name Correction for {file_date_str} ---")  # Logging Step 4 tracking initialization
        
        df_correction = pd.read_excel(correction_file_path, dtype=str)  # Loading translation metrics sheet as plain strings
        
        if "CL1" in df_correction.columns and "CL2" in df_correction.columns:  # Making sure conversion parameters keys are in layout
            df_correction["CL1"] = df_correction["CL1"].fillna("").astype(str).str.strip().str.lower()  # Normalizing input translation trigger rules
            df_correction["CL2"] = df_correction["CL2"].fillna("").astype(str).str.strip()  # Cleaning target corrected outputs strings
            
            correction_map = dict(zip(df_correction["CL1"], df_correction["CL2"]))  # Transforming into an actionable translation mapping dictionary
            df_report = pd.read_csv(dashboard_file_path, dtype=str)  # Reading current working data for spelling adjustments
            df_report["Cluster_Name"] = df_report["Cluster_Name"].fillna("").astype(str).str.strip().str.lower()  # Standardizing incoming clusters
            
            for idx, row in df_report.iterrows():  # Iterating rows to translate custom exceptions
                c_name = row["Cluster_Name"]  # Reading row input cluster value
                if c_name in correction_map and correction_map[c_name] not in ["", "nan", "0"]:  # Validating translation match and rules safety
                    df_report.at[idx, "Correct_Cluster_Name"] = correction_map[c_name]  # Aligning correction mapping into target metadata column
            
            df_report["Correct_Cluster_Name"] = df_report["Correct_Cluster_Name"].replace(["nan", "0"], "")  # Stripping null characters
            
            fixed_static_keys = ["Circle", "Cluster_Name", "Correct_Cluster_Name", "Unique_MS2", "RBS_TYPE", "Physical ID"]  # Framework keys layout
            dynamic_date_headers = [col for col in df_report.columns if col not in fixed_static_keys]  # Isorating date timelines columns tracking records
            desired_column_layout = fixed_static_keys + dynamic_date_headers  # Defining full schema order sequence layout
            
            df_final_corrected_report = df_report[desired_column_layout]  # Rearranging matrix with corrected schema sequence maps
            df_final_corrected_report.to_csv(dashboard_file_path, index=False)  # Commit updates directly back onto database files
            print("Step 4 Completed successfully!")  # Display completion status feedback


    # ==============================================================================
    # STEP 5: CLUSTER COUNT REPORT AGGREGATION (FIXED SAVE LOGIC)
    # ==============================================================================
    cluster_count_dir = r"D:\Automation\One_Outage\Output\olympiad Backup\Site wise CMO\Cluster Count Report"
    step5_output_dir = r"D:\Automation\One_Outage\Output\olympiad Backup\Site wise CMO\Dashboard"
    #step5_final_file = os.path.join(step5_output_dir, f"RNA_NWO_{date_month_year_str}.csv")
    formatted_date_compact = file_date_str.replace("-", "")
    step5_final_file = os.path.join(step5_output_dir, f"RNA_NWO_{formatted_date_compact}.csv")

    # 1. Output directory ko hamesha pehle hi create karein
    if not os.path.exists(step5_output_dir):
        os.makedirs(step5_output_dir)

    if os.path.exists(dashboard_file_path):
        print(f"\n--- Executing Step 5: Generating Summary Report for {date_month_year_str} ---")
        
        cc_files = []
        if os.path.exists(cluster_count_dir):
            cc_files = glob.glob(os.path.join(cluster_count_dir, "*.xlsx")) + glob.glob(os.path.join(cluster_count_dir, "*.csv"))
        
        if not cc_files:
            print(f"Warning: Cluster Count Report folder me koi file nahi mili: {cluster_count_dir}")
        else:
            cc_list = []
            for file in cc_files:
                try:
                    if file.endswith('.xlsx'):
                        df_cc_single = pd.read_excel(file, dtype=str)
                    else:
                        df_cc_single = pd.read_csv(file, dtype=str)
                    cc_list.append(df_cc_single)
                except Exception as e:
                    print(f"Error reading {os.path.basename(file)}: {e}")
            
            if cc_list:
                df_cc_master = pd.concat(cc_list, ignore_index=True).drop_duplicates()
                
                base_cc_cols = ["Circle", "CLUSTER_NAME", "Total Cell Count"]
                for col in base_cc_cols:
                    if col not in df_cc_master.columns:
                        df_cc_master[col] = ""
                
                df_cc_report = df_cc_master[base_cc_cols].copy()
                df_cc_report["Temp_Correct_Cluster"] = ""
                df_cc_report["Total CMO"] = "0.00"
                df_cc_report["RNA"] = "0.00"

                df_dash = pd.read_csv(dashboard_file_path, dtype=str)
                df_dash["Correct_Cluster_Name"] = df_dash["Correct_Cluster_Name"].fillna("").astype(str).str.strip()
                df_dash["Unique_MS2"] = df_dash["Unique_MS2"].fillna("").astype(str).str.strip()
                df_dash["RBS_TYPE"] = df_dash["RBS_TYPE"].fillna("").astype(str).str.strip()
                
                df_dash_valid = df_dash[df_dash["Cluster_Name"].fillna("") != ""].drop_duplicates(subset=["Cluster_Name"])
                cc_name_map = {}
                for _, d_row in df_dash_valid.iterrows():
                    d_cluster_raw = str(d_row["Cluster_Name"]).strip().lower()
                    d_key = "itanagar" if d_cluster_raw == "itanagar/ne_lcl_214_arunachalpradesh" else d_cluster_raw
                    cc_name_map[d_key] = d_row["Correct_Cluster_Name"]

                static_keys = ["Circle", "Cluster_Name", "Correct_Cluster_Name", "Unique_MS2", "RBS_TYPE", "Physical ID"]
                date_columns = [col for col in df_dash.columns if col not in static_keys]
                
                formatted_date_val = ""
                if date_columns:
                    # Specific active date identification for Backfill
                    target_date_header = pd.to_datetime(file_date_str, format='%d-%m-%Y').strftime('%d-%B-%y')
                    latest_date_column = target_date_header if target_date_header in df_dash.columns else date_columns[-1]
                    
                    try:
                        latest_date_obj = pd.to_datetime(latest_date_column, format='%d-%B-%y')
                        formatted_date_val = f"{latest_date_obj.day}/{latest_date_obj.month}/{latest_date_obj.year}"
                    except Exception:
                        formatted_date_val = ""

                    df_dash_filtered = df_dash[
                        (df_dash["Unique_MS2"] != "") & (df_dash["Unique_MS2"].str.lower() != "nan") &
                        (df_dash["RBS_TYPE"] != "") & (df_dash["RBS_TYPE"].str.lower() != "nan")
                    ].copy()
                    
                    df_dash_filtered[latest_date_column] = pd.to_numeric(df_dash_filtered[latest_date_column], errors='coerce').fillna(0.0)
                    
                    cluster_total_sum_map = {}
                    for cluster_nm, grp in df_dash_filtered.groupby("Cluster_Name"):
                        c_clean = str(cluster_nm).strip().lower()
                        if c_clean in ["itanagar", "ne_lcl_214_arunachalpradesh", "itanagar/ne_lcl_214_arunachalpradesh"] or "arunachalpradesh" in c_clean or "itanagar" in c_clean:
                            c_key = "itanagar"
                        else:
                            c_key = c_clean
                        cluster_total_sum_map[c_key] = cluster_total_sum_map.get(c_key, 0.0) + grp[latest_date_column].sum()
                    
                    for idx, row in df_cc_report.iterrows():
                        cc_cluster_raw = str(row["CLUSTER_NAME"]).strip().lower()
                        if cc_cluster_raw in ["itanagar", "ne_lcl_214_arunachalpradesh", "itanagar/ne_lcl_214_arunachalpradesh"] or "arunachalpradesh" in cc_cluster_raw or "itanagar" in cc_cluster_raw:
                            cluster_key = "itanagar"
                        else:
                            cluster_key = cc_cluster_raw
                        
                        if cluster_key in cc_name_map:
                            df_cc_report.at[idx, "Temp_Correct_Cluster"] = cc_name_map[cluster_key]
                        
                        try:
                            cell_count = float(row["Total Cell Count"]) if row["Total Cell Count"] not in ["", "nan"] else 0.0
                        except:
                            cell_count = 0.0
                        
                        total_cmo = cluster_total_sum_map.get(cluster_key, 0.0)
                        df_cc_report.at[idx, "Total CMO"] = "{:.2f}".format(total_cmo)
                        
                        if cell_count > 0:
                            rna_denominator = 1440.0 * cell_count * 1.0
                            rna_numerator = 100.0 * (rna_denominator - total_cmo)
                            df_cc_report.at[idx, "RNA"] = "{:.2f}".format(rna_numerator / rna_denominator)
                        else:
                            df_cc_report.at[idx, "RNA"] = "0.00"

                df_cc_report = df_cc_report.rename(columns={"Temp_Correct_Cluster": "Cluster"})
                df_cc_report["Cluster"] = df_cc_report["Cluster"].fillna("").astype(str).str.strip()

                if os.path.exists(correction_file_path):
                    df_corr_step5 = pd.read_excel(correction_file_path, dtype=str)
                    if "CL2" in df_corr_step5.columns and "CL3" in df_corr_step5.columns:
                        df_corr_step5["CL2"] = df_corr_step5["CL2"].fillna("").astype(str).str.strip()
                        df_corr_step5["CL3"] = df_corr_step5["CL3"].fillna("").astype(str).str.strip()
                        cl2_to_cl3_dict = dict(zip(df_corr_step5.drop_duplicates(subset=["CL2"])["CL2"], df_corr_step5.drop_duplicates(subset=["CL2"])["CL3"]))
                        df_cc_report["Correct_Cluster_Name"] = df_cc_report["Cluster"].map(cl2_to_cl3_dict)
                    else:
                        df_cc_report["Correct_Cluster_Name"] = ""
                else:
                    df_cc_report["Correct_Cluster_Name"] = ""

                df_cc_report["Correct_Cluster_Name"] = df_cc_report["Correct_Cluster_Name"].fillna("").replace(["nan", "0"], "")
                df_cc_report["Date"] = formatted_date_val

                final_summary_cols = ["Circle", "CLUSTER_NAME", "Total Cell Count", "Cluster", "Correct_Cluster_Name", "Total CMO", "RNA", "Date"]
                for col in final_summary_cols:
                    if col not in df_cc_report.columns:
                        df_cc_report[col] = ""
                
                df_cc_report = df_cc_report[final_summary_cols]
                
                # FORCE WRITE TO CSV
                df_cc_report.to_csv(step5_final_file, index=False)
                print(f"SUCCESS: Step 5 file saved at: {step5_final_file}")
    else:
        print(f"Step 5 Skipped: Dashboard missing at {dashboard_file_path}")
