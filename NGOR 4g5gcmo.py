import os
import glob
import re
import time
import traceback
from datetime import datetime

import pandas as pd


# ============================================================
# 1. CONFIGURATION
# ============================================================

BASE_FILE = (
    r"C:\Users\b0335496\Downloads\PAN_India_PerceptionList_4g_5g_cmo_20102026.xlsx"
)

SOURCE_FOLDER = (
    r"D:\Automation\One_Outage\Output\Daily_Combined_Dump"
)

OUTPUT_FILE = (
    r"C:\Users\b0335496\Downloads\PAN_India_PerceptionList_4g_5g_cmo_02112026.xlsx"
)

SOURCE_FILE_PREFIX = "NGOR_Dashboard_Dump_"

SOURCE_SHEET_NAME = "One_Outage"

SUPPORTED_EXTENSIONS = (
    ".csv",
    ".xlsx",
    ".xls",
    ".xlsb"
)


# ============================================================
# 2. START DATE AND END DATE
# ============================================================

# Required format:
# DD-MM-YYYY

START_DATE = "21-10-2026"
END_DATE = "3-11-2026"
#


# ============================================================
# 3. COLUMN CONFIGURATION
# ============================================================

PHYSICAL_ID_COLUMN = "Physical ID"

DATE_COLUMN = "Date"

DURATION_COLUMNS = [
    "Duration of Cell Total Outage Minutes - 4G TDD",
    "Duration of Cell Total Outage Minutes - 4G FDD",
    "Duration of Cell Total Outage Minutes - 5G",
    "Duration of Cell Total Outage Minutes - 4G SC"
]

SOURCE_REQUIRED_COLUMNS = (
    [
        PHYSICAL_ID_COLUMN,
        DATE_COLUMN
    ]
    + DURATION_COLUMNS
)

MATCHING_BASE_LENGTH = 9

TOTAL_DURATION_COLUMN = "TOTAL_OUTAGE_MINUTES"


# ============================================================
# 4. HELPER FUNCTIONS
# ============================================================

def clean_column_names(dataframe):
    """
    DataFrame ke column headers clean karta hai.
    """

    dataframe.columns = (
        dataframe.columns
        .astype(str)
        .str.strip()
    )

    return dataframe


def normalize_id_series(series):
    """
    Physical ID ko matching ke liye normalize karta hai.

    Example:
    ' APVJN087210BM12 '
    becomes:
    'APVJN087210BM12'
    """

    return (
        series
        .fillna("")
        .astype(str)
        .str.strip()
        .str.replace(
            r"\s+",
            "",
            regex=True
        )
        .str.upper()
    )


def parse_configuration_date(
    date_value,
    variable_name
):
    """
    START_DATE aur END_DATE validate karta hai.
    """

    date_text = str(
        date_value
    ).strip()

    try:

        return datetime.strptime(
            date_text,
            "%d-%m-%Y"
        )

    except ValueError as error:

        raise ValueError(
            f"{variable_name} ka date format galat hai.\n"
            f"Current value: {date_text}\n"
            "Required format: DD-MM-YYYY"
        ) from error


def extract_date_from_source_file(
    file_path
):
    """
    Source filename se DD-MM-YYYY date extract karta hai.

    Valid example:
    NGOR_Dashboard_Dump_29-08-2026.xlsx
    """

    file_name_without_extension = (
        os.path.splitext(
            os.path.basename(
                file_path
            )
        )[0]
    )

    date_pattern = (
        rf"^{re.escape(SOURCE_FILE_PREFIX)}"
        rf"(\d{{2}}-\d{{2}}-\d{{4}})$"
    )

    date_match = re.match(
        date_pattern,
        file_name_without_extension,
        flags=re.IGNORECASE
    )

    if not date_match:

        raise ValueError(
            f"Invalid source filename: "
            f"{file_name_without_extension}"
        )

    return datetime.strptime(
        date_match.group(1),
        "%d-%m-%Y"
    )


def create_output_header(
    source_file_date
):
    """
    Source file date se output column header banata hai.

    Example:
    29-08-2026 becomes 29-Aug
    """

    return source_file_date.strftime(
        "%d-%b"
    )


# ============================================================
# 5. READ BASE DATA RCA FILE
# ============================================================

def read_base_file():
    """
    Data RCA.xlsx read karta hai.
    """

    if not os.path.isfile(
        BASE_FILE
    ):

        raise FileNotFoundError(
            "Data RCA base file nahi mili:\n"
            f"{BASE_FILE}"
        )

    print("\nData RCA file read ho rahi hai:")

    print(BASE_FILE)

    base_dataframe = pd.read_excel(
        BASE_FILE,
        engine="openpyxl"
    )

    base_dataframe = clean_column_names(
        base_dataframe
    )

    if (
        PHYSICAL_ID_COLUMN
        not in base_dataframe.columns
    ):

        raise KeyError(
            "Data RCA file mein required column "
            "available nahi hai:\n"
            f"{PHYSICAL_ID_COLUMN}"
        )

    print(
        f"Data RCA rows: "
        f"{len(base_dataframe):,}"
    )

    print(
        f"Data RCA columns: "
        f"{len(base_dataframe.columns):,}"
    )

    # Data RCA Physical ID ka first 9 base

    base_dataframe["_Physical_ID_Base_9"] = (
        normalize_id_series(
            base_dataframe[
                PHYSICAL_ID_COLUMN
            ]
        )
        .str[
            :MATCHING_BASE_LENGTH
        ]
    )

    return base_dataframe


# ============================================================
# 6. SELECT SOURCE FILES BY DATE RANGE
# ============================================================

def select_source_files():
    """
    START_DATE se END_DATE tak available NGOR files select karta hai.

    Same date ki multiple files available hon to system-modified
    time ke basis par latest file select hoti hai.
    """

    if not os.path.isdir(
        SOURCE_FOLDER
    ):

        raise FileNotFoundError(
            "Source folder nahi mila:\n"
            f"{SOURCE_FOLDER}"
        )

    start_date = parse_configuration_date(
        START_DATE,
        "START_DATE"
    )

    end_date = parse_configuration_date(
        END_DATE,
        "END_DATE"
    )

    if start_date > end_date:

        raise ValueError(
            "START_DATE, END_DATE se badi nahi ho sakti."
        )

    available_files = []

    for extension in SUPPORTED_EXTENSIONS:

        file_pattern = os.path.join(
            SOURCE_FOLDER,
            (
                f"{SOURCE_FILE_PREFIX}"
                f"*{extension}"
            )
        )

        available_files.extend(
            glob.glob(
                file_pattern
            )
        )

    valid_range_files = []

    for file_path in available_files:

        try:

            source_file_date = (
                extract_date_from_source_file(
                    file_path
                )
            )

            if (
                start_date
                <= source_file_date
                <= end_date
            ):

                valid_range_files.append(
                    {
                        "file_path": file_path,
                        "file_date": source_file_date,
                        "modified_time": os.path.getmtime(
                            file_path
                        )
                    }
                )

        except ValueError:

            print(
                f"Invalid source file skipped: "
                f"{file_path}"
            )

    if not valid_range_files:

        raise FileNotFoundError(
            "Selected START_DATE aur END_DATE ke beech "
            "koi valid NGOR file nahi mili.\n"
            f"Start Date: {START_DATE}\n"
            f"End Date: {END_DATE}"
        )

    # Same date ki multiple files mein latest modified file

    files_by_date = {}

    for file_information in valid_range_files:

        file_date = file_information[
            "file_date"
        ]

        existing_file = files_by_date.get(
            file_date
        )

        if (
            existing_file is None
            or file_information["modified_time"]
            > existing_file["modified_time"]
        ):

            files_by_date[
                file_date
            ] = file_information

    selected_files = list(
        files_by_date.values()
    )

    # Oldest date se latest date

    selected_files.sort(
        key=lambda item: item[
            "file_date"
        ]
    )

    print("\nSelected source date range:")

    print(
        start_date.strftime("%d-%m-%Y"),
        "to",
        end_date.strftime("%d-%m-%Y")
    )

    print(
        f"Total selected files: "
        f"{len(selected_files):,}"
    )

    print("\nSelected files:")

    for file_information in selected_files:

        print(
            file_information[
                "file_path"
            ]
        )

    return selected_files


# ============================================================
# 7. READ ONE SOURCE FILE
# ============================================================

def read_source_file(
    file_path
):
    """
    NGOR Excel ya CSV file se sirf required columns read karta hai.
    """

    file_extension = os.path.splitext(
        file_path
    )[1].lower()

    def use_columns(column):
        return (
            str(column).strip()
            in SOURCE_REQUIRED_COLUMNS
        )

    if file_extension == ".csv":

        try:

            source_dataframe = pd.read_csv(
                file_path,
                usecols=use_columns,
                encoding="utf-8-sig",
                low_memory=False
            )

        except UnicodeDecodeError:

            source_dataframe = pd.read_csv(
                file_path,
                usecols=use_columns,
                encoding="latin-1",
                low_memory=False
            )

    elif file_extension == ".xlsx":

        source_dataframe = pd.read_excel(
            file_path,
            sheet_name=SOURCE_SHEET_NAME,
            usecols=use_columns,
            engine="openpyxl"
        )

    elif file_extension == ".xls":

        source_dataframe = pd.read_excel(
            file_path,
            sheet_name=SOURCE_SHEET_NAME,
            usecols=use_columns
        )

    elif file_extension == ".xlsb":

        source_dataframe = pd.read_excel(
            file_path,
            sheet_name=SOURCE_SHEET_NAME,
            usecols=use_columns,
            engine="pyxlsb"
        )

    else:

        raise ValueError(
            f"Unsupported source format: "
            f"{file_extension}"
        )

    source_dataframe = clean_column_names(
        source_dataframe
    )

    missing_columns = [
        column
        for column in SOURCE_REQUIRED_COLUMNS
        if column not in source_dataframe.columns
    ]

    if missing_columns:

        raise KeyError(
            f"Source file:\n{file_path}\n"
            "Required columns missing:\n"
            + "\n".join(
                missing_columns
            )
        )

    return source_dataframe


# ============================================================
# 8. PREPARE DATE-WISE SOURCE MAPPING
# ============================================================

def create_date_mapping(
    source_dataframe,
    source_file_date
):
    """
    Source data ko file date ke basis par filter karta hai.

    Physical ID ke first 9 characters ke against
    4 duration columns ka SUM karta hai.
    """

    source_dataframe = source_dataframe[
        SOURCE_REQUIRED_COLUMNS
    ].copy()

    # Physical ID ka first 9 base

    source_dataframe[
        "_Physical_ID_Base_9"
    ] = (
        normalize_id_series(
            source_dataframe[
                PHYSICAL_ID_COLUMN
            ]
        )
        .str[
            :MATCHING_BASE_LENGTH
        ]
    )

    # Blank ya incomplete Physical ID bases remove karna

    valid_physical_id_mask = (
        source_dataframe[
            "_Physical_ID_Base_9"
        ]
        .str.len()
        .eq(
            MATCHING_BASE_LENGTH
        )
    )

    source_dataframe = source_dataframe.loc[
        valid_physical_id_mask
    ].copy()

    # Date conversion

    source_dataframe[
        DATE_COLUMN
    ] = pd.to_datetime(
        source_dataframe[
            DATE_COLUMN
        ],
        errors="coerce",
        cache=True
    )

    # Source filename wali date ka data select karna

    source_date_mask = (
        source_dataframe[
            DATE_COLUMN
        ].notna()
        & (
            source_dataframe[
                DATE_COLUMN
            ].dt.normalize()
            == pd.Timestamp(
                source_file_date.date()
            )
        )
    )

    matching_date_rows = int(
        source_date_mask.sum()
    )

    if matching_date_rows > 0:

        source_dataframe = (
            source_dataframe.loc[
                source_date_mask
            ]
            .copy()
        )

        print(
            f"File-date matching rows: "
            f"{matching_date_rows:,}"
        )

    else:

        print(
            "Warning: Source Date column mein filename wali "
            "date nahi mili. Complete source file process hogi."
        )

    # Sabhi 4 duration columns ko numeric mein convert karna

    for duration_column in DURATION_COLUMNS:

        source_dataframe[
            duration_column
        ] = pd.to_numeric(
            source_dataframe[
                duration_column
            ]
            .fillna("0")
            .astype(str)
            .str.replace(
                ",",
                "",
                regex=False
            )
            .str.strip(),
            errors="coerce"
        ).fillna(0)

    # Har row mein 4 duration columns ka total nikalna

    source_dataframe[
        TOTAL_DURATION_COLUMN
    ] = (
        source_dataframe[
            DURATION_COLUMNS
        ]
        .sum(
            axis=1
        )
    )

    print(
        "Duration calculation: "
        "4G TDD + 4G FDD + 5G + 4G SC"
    )

    # First 9 Physical ID base ke against total duration SUM

    date_mapping = (
        source_dataframe.groupby(
            "_Physical_ID_Base_9",
            sort=False
        )[
            TOTAL_DURATION_COLUMN
        ]
        .sum()
    )

    return date_mapping


# ============================================================
# 9. PROCESS ALL DATE RANGE FILES
# ============================================================

def process_all_source_files(
    base_dataframe,
    selected_files
):
    """
    Selected date range ki har file process karke
    Data RCA mein separate date column add karta hai.
    """

    total_files = len(
        selected_files
    )

    for file_number, file_information in enumerate(
        selected_files,
        start=1
    ):

        file_process_start_time = (
            time.perf_counter()
        )

        file_path = file_information[
            "file_path"
        ]

        source_file_date = file_information[
            "file_date"
        ]

        output_header = create_output_header(
            source_file_date
        )

        print("\n" + "=" * 70)

        print(
            f"Processing source file "
            f"{file_number} of {total_files}"
        )

        print(
            f"Processing date: "
            f"{source_file_date.strftime('%d-%m-%Y')}"
        )

        print(
            f"Output header: "
            f"{output_header}"
        )

        print(
            f"Source file:\n"
            f"{file_path}"
        )

        print("=" * 70)

        source_dataframe = read_source_file(
            file_path
        )

        print(
            f"Source rows: "
            f"{len(source_dataframe):,}"
        )

        date_mapping = create_date_mapping(
            source_dataframe,
            source_file_date
        )

        del source_dataframe

        # VLOOKUP/XLOOKUP type first-9 mapping

        mapped_values = (
            base_dataframe[
                "_Physical_ID_Base_9"
            ]
            .map(
                date_mapping
            )
        )

        # No match value ko 0 karna

        base_dataframe[
            output_header
        ] = (
            mapped_values
            .fillna(0)
        )

        mapped_row_count = int(
            mapped_values.notna().sum()
        )

        print(
            f"Date mapping unique first-9 IDs: "
            f"{len(date_mapping):,}"
        )

        print(
            f"Data RCA matched rows: "
            f"{mapped_row_count:,}"
        )

        print(
            f"Data RCA unmatched rows: "
            f"{len(base_dataframe) - mapped_row_count:,}"
        )

        print(
            f"File processing time: "
            f"{time.perf_counter() - file_process_start_time:.2f} "
            "seconds"
        )

    return base_dataframe


# ============================================================
# 10. SAVE FINAL OUTPUT
# ============================================================

def save_final_output(
    dataframe
):
    """
    Updated Data RCA Excel save aur verify karta hai.
    """

    output_folder = os.path.dirname(
        OUTPUT_FILE
    )

    os.makedirs(
        output_folder,
        exist_ok=True
    )

    final_dataframe = dataframe.drop(
        columns=[
            "_Physical_ID_Base_9"
        ],
        errors="ignore"
    )

    print("\nFinal output save ho rahi hai:")

    print(OUTPUT_FILE)

    try:

        final_dataframe.to_excel(
            OUTPUT_FILE,
            index=False,
            engine="openpyxl"
        )

    except PermissionError as error:

        raise PermissionError(
            "Output Excel save nahi hui.\n"
            "Agar Data RCA_Updated.xlsx open hai to close karo.\n"
            f"{OUTPUT_FILE}"
        ) from error

    if not os.path.isfile(
        OUTPUT_FILE
    ):

        raise FileNotFoundError(
            "Updated output file save nahi hui:\n"
            f"{OUTPUT_FILE}"
        )

    output_file_size = os.path.getsize(
        OUTPUT_FILE
    )

    if output_file_size <= 0:

        raise ValueError(
            "Updated output file blank save hui:\n"
            f"{OUTPUT_FILE}"
        )

    print("\nOutput successfully saved and verified.")

    print(
        f"Output rows: "
        f"{len(final_dataframe):,}"
    )

    print(
        f"Output columns: "
        f"{len(final_dataframe.columns):,}"
    )

    print(
        f"Output size: "
        f"{output_file_size:,} bytes"
    )

    print(
        f"Output path:\n"
        f"{OUTPUT_FILE}"
    )

    return OUTPUT_FILE


# ============================================================
# 11. MAIN FUNCTION
# ============================================================

def main():

    complete_process_start_time = (
        time.perf_counter()
    )

    print("=" * 70)

    print(
        "Data RCA Date-Range Mapping Started"
    )

    print("=" * 70)

    # Step 1: Data RCA base file read

    base_dataframe = read_base_file()

    # Step 2: Start Date to End Date source files select

    selected_files = select_source_files()

    # Step 3: Har selected file ki date-wise mapping

    final_dataframe = process_all_source_files(
        base_dataframe,
        selected_files
    )

    # Step 4: Updated Data RCA save

    output_file = save_final_output(
        final_dataframe
    )

    total_processing_time = (
        time.perf_counter()
        - complete_process_start_time
    )

    print("\n" + "=" * 70)

    print(
        "Data RCA Date-Range Mapping Completed Successfully"
    )

    print("=" * 70)

    print(
        f"Start Date: "
        f"{START_DATE}"
    )

    print(
        f"End Date: "
        f"{END_DATE}"
    )

    print(
        f"Total files processed: "
        f"{len(selected_files):,}"
    )

    print(
        f"Total processing time: "
        f"{total_processing_time:.2f} seconds"
    )

    print(
        f"Final output:\n"
        f"{output_file}"
    )


# ============================================================
# 12. RUN AUTOMATION
# ============================================================

if __name__ == "__main__":

    try:

        main()

    except Exception:

        print("\n" + "=" * 70)

        print(
            "AUTOMATION FAILED"
        )

        print("=" * 70)

        traceback.print_exc()

        print(
            "\nImportant checks:"
            "\n1. Data RCA.xlsx file path correct ho."
            "\n2. Data RCA mein Physical ID column available ho."
            "\n3. NGOR filenames DD-MM-YYYY format mein hon."
            "\n4. Excel NGOR file mein One_Outage sheet available ho."
            "\n5. NGOR mein Physical ID column available ho."
            "\n6. NGOR mein Date column available ho."
            "\n7. NGOR mein 4G TDD duration column exact ho."
            "\n8. NGOR mein 4G FDD duration column exact ho."
            "\n9. NGOR mein 5G duration column exact ho."
            "\n10. NGOR mein 4G SC duration column exact ho."
            "\n11. START_DATE aur END_DATE DD-MM-YYYY format mein hon."
            "\n12. Output Excel open na ho."
        )

        input(
            "\nPress Enter to close..."
        )
