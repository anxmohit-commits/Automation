import os
import glob
import re
import time
import traceback
from datetime import datetime

import pandas as pd


# ============================================================
# 1. PATH CONFIGURATION
# ============================================================

INPUT_FOLDER = (
    r"D:\Automation\One_Outage\Output\Daily_Combined_Dump"
)

OUTPUT_FOLDER = (
    r"D:\Automation\One_Outage\Output\Daily cmo report\bb"
)

SDB_FOLDER = (
    r"D:\Automation\One_Outage\Output\SDB Dump"
)

CELL_COUNT_FILE = (
    r"D:\Automation\One_Outage\Output\Daily cmo report"
    r"\Physical_Site_Cell_Count.csv"
)

INPUT_SHEET_NAME = "One_Outage"

INPUT_FILE_PREFIX = "NGOR_Dashboard_Dump_"

OUTPUT_FILE_PREFIX = "Daily_Without_SDO_One_Outage_Report_"

SUPPORTED_EXTENSIONS = (
    ".csv",
    ".xlsx",
    ".xls",
    ".xlsb"
)


# ============================================================
# 2. PROCESSING CONFIGURATION
# ============================================================

ROLLING_DAYS = 30

LAST_7_DAYS = 7

MAXIMUM_PREFIX_LENGTH = 12

MINIMUM_PREFIX_LENGTH = 9

SITE_BASE_LENGTH = 9


# ============================================================
# 3. OPTIONAL START DATE AND END DATE
# ============================================================

# Historical mode example:
#

START_DATE = "27-10-2026"
END_DATE = "3-11-2026"
#
# Daily mode:
#
# START_DATE = None
# END_DATE = None
#



# ============================================================
# 4. NGOR SOURCE COLUMNS
# ============================================================

CIRCLE_COLUMN = "Circle"

DATE_COLUMN = "Date"

PHYSICAL_ID_COLUMN = "Physical ID"

COLO_SITE_COLUMN = "Colo Site ID ( For Future Ref)"

DURATION_COLUMN = (
    "Total Duration of Outage (Minutes) - All Tech"
)

MTTR_CATEGORY_COLUMN = (
    "MTTR Category ( SDO; <1 Hr; >1 to <2 Hrs, "
    ">2 to <4 Hrs, >4 to <8 hrs, >8 hr )"
)

HVS_NHVS_SOURCE_COLUMN = "HVS/NHVS"

SITE_TYPE_SOURCE_COLUMN = "Site Type (DG/Non DG)"

PRINCIPAL_OWNER_SOURCE_COLUMN = "Principal Owner ( Infra)"

CBS_STATUS_SOURCE_COLUMN = "CBS Status (MS1 / MS2)"


# ============================================================
# 5. NGOR OUTPUT MAPPING COLUMNS
# ============================================================

CLUSTER_TYPE_COLUMN = "Cluster Type"

DG_NONDG_ECO_COLUMN = "DG NonDG ECO"

TOCO_NAME_COLUMN = "Toco Name"

MS1_MS2_COLUMN = "MS1_MS2"


# ============================================================
# 6. SDB SOURCE COLUMNS
# ============================================================

SDB_PHYSICAL_ID_COLUMN = "PHYSICAL_SITE_ID"

SDB_CLUSTER_NAME_COLUMN = "CLUSTER_NAME"

SDB_DISTRICT_NAME_COLUMN = "DISTRICT_NAME"

SDB_RBS_TYPE_COLUMN = "RBS_TYPE"

SDB_MEDIA_COLUMN = "MEDIA"
SDB_CLUSTER_TYPE_COLUMN = "CLUSTER_TYPE"
SDB_DG_NONDG_COLUMN = "DG_NONDG"
SDB_TOCO_NAME_COLUMN = "TOCO_NAME"
SDB_MS1_MS2_COLUMN = "MS1_MS2"


# ============================================================
# 7. SDB OUTPUT COLUMNS
# ============================================================

CLUSTER_NAME_COLUMN = "Cluster Name"

DISTRICT_NAME_COLUMN = "District Name"

RBS_TYPE_COLUMN = "RBS Type"

MEDIA_COLUMN = "Media"


# ============================================================
# 8. CELL COUNT FILE COLUMNS
# ============================================================

CELL_COUNT_PHYSICAL_ID_COLUMN = "PHYSICAL_SITE_ID"

TOTAL_MAX_COUNT_COLUMN = "TOTAL_MAX_Count"


# ============================================================
# 9. FINAL CALCULATION COLUMNS
# ============================================================

TOTAL_CELL_COLUMN = "Total Cell"

ROLLING_30_CMO_COLUMN = "Rolling 30-Days CMO"

ROLLING_30_RNA_COLUMN = "Rolling 30-Days RNA"

ROLLING_7_CMO_COLUMN = "Rolling last 7-Days CMO"

ROLLING_7_RNA_COLUMN = "Rolling last 7-Days RNA"

ROLLING_30_OUTAGE_COUNT_COLUMN = (
    "Rolling 30 D Outage Day count"
)

ROLLING_7_OUTAGE_COUNT_COLUMN = (
    "Rolling last 7-Days Outage count"
)

SITE_PRIORITY_COLUMN = "Site Priority (P0/P1/P2)"

STATUS_COLUMN = "Status"

AGING_DATE_COLUMN = "Aging Date"

AGING_DAYS_COLUMN = "Aging Days"

AGING_BUCKET_COLUMN = "Aging Bucket"


# ============================================================
# 10. COLUMN GROUPS
# ============================================================

IDENTIFIER_COLUMNS = [
    CIRCLE_COLUMN,
    PHYSICAL_ID_COLUMN,
    COLO_SITE_COLUMN
]

NGOR_MAPPING_COLUMNS = [
    CLUSTER_TYPE_COLUMN,
    DG_NONDG_ECO_COLUMN,
    TOCO_NAME_COLUMN,
    MS1_MS2_COLUMN
]

SDB_OUTPUT_COLUMNS = [
    CLUSTER_NAME_COLUMN,
    DISTRICT_NAME_COLUMN,
    RBS_TYPE_COLUMN,
    MEDIA_COLUMN
]

FIXED_OUTPUT_COLUMNS = (
    IDENTIFIER_COLUMNS
    + NGOR_MAPPING_COLUMNS
    + SDB_OUTPUT_COLUMNS
)

REQUIRED_INPUT_COLUMNS = [
    CIRCLE_COLUMN,
    DATE_COLUMN,
    PHYSICAL_ID_COLUMN,
    COLO_SITE_COLUMN,
    DURATION_COLUMN,
    MTTR_CATEGORY_COLUMN,
    HVS_NHVS_SOURCE_COLUMN,
    SITE_TYPE_SOURCE_COLUMN,
    PRINCIPAL_OWNER_SOURCE_COLUMN,
    CBS_STATUS_SOURCE_COLUMN
]

SDB_REQUIRED_COLUMNS = [
    SDB_PHYSICAL_ID_COLUMN,
    SDB_CLUSTER_NAME_COLUMN,
    SDB_DISTRICT_NAME_COLUMN,
    SDB_RBS_TYPE_COLUMN,
    SDB_MEDIA_COLUMN,
    SDB_CLUSTER_TYPE_COLUMN,
    SDB_DG_NONDG_COLUMN,
    SDB_TOCO_NAME_COLUMN,
    SDB_MS1_MS2_COLUMN
]

ADDITIONAL_COLUMNS = [
    TOTAL_CELL_COLUMN,
    ROLLING_30_CMO_COLUMN,
    ROLLING_30_RNA_COLUMN,
    ROLLING_7_CMO_COLUMN,
    ROLLING_7_RNA_COLUMN,
    ROLLING_30_OUTAGE_COUNT_COLUMN,
    ROLLING_7_OUTAGE_COUNT_COLUMN,
    SITE_PRIORITY_COLUMN,
    STATUS_COLUMN,
    AGING_DATE_COLUMN,
    AGING_DAYS_COLUMN,
    AGING_BUCKET_COLUMN
]


# ============================================================
# 11. GENERAL HELPER FUNCTIONS
# ============================================================

def clean_column_names(dataframe):

    dataframe.columns = (
        dataframe.columns
        .astype(str)
        .str.strip()
    )

    return dataframe


def clean_series(series):

    return (
        series
        .fillna("")
        .astype(str)
        .str.strip()
    )


def normalize_id_series(series):

    return (
        series
        .fillna("")
        .astype(str)
        .str.strip()
        .str.replace(r"\s+", "", regex=True)
        .str.upper()
    )


def first_non_blank(series):

    cleaned_series = clean_series(series)

    valid_values = cleaned_series.loc[
        cleaned_series.ne("")
    ]

    if valid_values.empty:

        return ""

    return valid_values.iloc[0]


def parse_configuration_date(
    date_value,
    variable_name
):

    if date_value is None:

        return None

    date_text = str(
        date_value
    ).strip()

    if date_text == "":

        return None

    try:

        return datetime.strptime(
            date_text,
            "%d-%m-%Y"
        )

    except ValueError as error:

        raise ValueError(
            f"{variable_name} ka format galat hai.\n"
            f"Current value: {date_text}\n"
            "Required format: DD-MM-YYYY"
        ) from error


def extract_date_from_file_name(
    file_path,
    file_prefix
):

    file_name = os.path.splitext(
        os.path.basename(file_path)
    )[0]

    date_pattern = (
        rf"^{re.escape(file_prefix)}"
        rf"(\d{{2}}-\d{{2}}-\d{{4}})$"
    )

    date_match = re.match(
        date_pattern,
        file_name,
        flags=re.IGNORECASE
    )

    if not date_match:

        raise ValueError(
            f"Invalid file name: {file_name}"
        )

    return datetime.strptime(
        date_match.group(1),
        "%d-%m-%Y"
    )


def parse_output_header_date(
    column_name
):

    column_text = str(
        column_name
    ).strip()

    try:

        return datetime.strptime(
            column_text,
            "%d-%b-%y"
        )

    except ValueError:

        return None


def is_date_column(
    column_name
):

    return (
        parse_output_header_date(
            column_name
        )
        is not None
    )


def get_date_columns(
    dataframe
):

    date_columns = []

    for column in dataframe.columns:

        parsed_date = parse_output_header_date(
            column
        )

        if parsed_date is not None:

            date_columns.append(
                (
                    parsed_date,
                    column
                )
            )

    date_columns.sort(
        key=lambda item: item[0]
    )

    return [
        column
        for _, column in date_columns
    ]


# ============================================================
# 12. GET VALID NGOR INPUT FILES
# ============================================================

def get_all_valid_input_files():

    if not os.path.isdir(
        INPUT_FOLDER
    ):

        raise FileNotFoundError(
            f"Input folder nahi mila:\n"
            f"{INPUT_FOLDER}"
        )

    available_files = []

    for extension in SUPPORTED_EXTENSIONS:

        file_pattern = os.path.join(
            INPUT_FOLDER,
            f"{INPUT_FILE_PREFIX}*{extension}"
        )

        available_files.extend(
            glob.glob(
                file_pattern
            )
        )

    valid_files = []

    for file_path in available_files:

        try:

            file_date = extract_date_from_file_name(
                file_path,
                INPUT_FILE_PREFIX
            )

            valid_files.append(
                {
                    "file_path": file_path,
                    "file_date": file_date,
                    "modified_time": os.path.getmtime(
                        file_path
                    )
                }
            )

        except ValueError:

            print(
                f"Skipped invalid NGOR file: "
                f"{file_path}"
            )

    if not valid_files:

        raise FileNotFoundError(
            "Valid NGOR input file nahi mili.\n"
            f"Expected format:\n"
            f"{INPUT_FILE_PREFIX}DD-MM-YYYY.xlsx"
        )

    return valid_files


# ============================================================
# 13. SELECT NGOR INPUT FILES
# ============================================================

def select_input_files():

    start_date = parse_configuration_date(
        START_DATE,
        "START_DATE"
    )

    end_date = parse_configuration_date(
        END_DATE,
        "END_DATE"
    )

    if (
        (start_date is None)
        != (end_date is None)
    ):

        raise ValueError(
            "Historical mode mein START_DATE aur "
            "END_DATE dono enter karo.\n"
            "Daily mode mein dono None rakho."
        )

    if (
        start_date is not None
        and start_date > end_date
    ):

        raise ValueError(
            "START_DATE, END_DATE se badi nahi ho sakti."
        )

    valid_files = get_all_valid_input_files()

    # --------------------------------------------------------
    # DAILY MODE
    # --------------------------------------------------------

    if start_date is None:

        selected_file = max(
            valid_files,
            key=lambda item: item[
                "modified_time"
            ]
        )

        modified_datetime = datetime.fromtimestamp(
            selected_file[
                "modified_time"
            ]
        )

        print("\nProcessing mode: DAILY")

        print(
            "Latest modified input:"
        )

        print(
            selected_file[
                "file_path"
            ]
        )

        print(
            "System modified date/time:",
            modified_datetime.strftime(
                "%d-%m-%Y %I:%M:%S %p"
            )
        )

        return [
            selected_file
        ], "DAILY"

    # --------------------------------------------------------
    # HISTORICAL MODE
    # --------------------------------------------------------

    selected_range = [
        item
        for item in valid_files
        if (
            start_date
            <= item["file_date"]
            <= end_date
        )
    ]

    if not selected_range:

        raise FileNotFoundError(
            "Selected date range mein NGOR file nahi mili."
        )

    unique_date_files = {}

    for item in selected_range:

        file_date = item[
            "file_date"
        ]

        existing_file = unique_date_files.get(
            file_date
        )

        if (
            existing_file is None
            or item["modified_time"]
            > existing_file["modified_time"]
        ):

            unique_date_files[
                file_date
            ] = item

    selected_files = list(
        unique_date_files.values()
    )

    selected_files.sort(
        key=lambda item: item[
            "file_date"
        ]
    )

    print("\nProcessing mode: HISTORICAL")

    print(
        "Selected date range:",
        start_date.strftime(
            "%d-%m-%Y"
        ),
        "to",
        end_date.strftime(
            "%d-%m-%Y"
        )
    )

    print(
        f"Selected files: "
        f"{len(selected_files):,}"
    )

    return selected_files, "HISTORICAL"


# ============================================================
# 14. FIND PREVIOUS OUTPUT FILE
# ============================================================

def find_previous_output_file(
    current_date
):

    os.makedirs(
        OUTPUT_FOLDER,
        exist_ok=True
    )

    output_files = glob.glob(
        os.path.join(
            OUTPUT_FOLDER,
            f"{OUTPUT_FILE_PREFIX}*.csv"
        )
    )

    previous_files = []

    for file_path in output_files:

        try:

            output_date = extract_date_from_file_name(
                file_path,
                OUTPUT_FILE_PREFIX
            )

            if output_date < current_date:

                previous_files.append(
                    {
                        "file_path":
                            file_path,

                        "file_date":
                            output_date,

                        "modified_time":
                            os.path.getmtime(
                                file_path
                            )
                    }
                )

        except ValueError:

            print(
                f"Skipped invalid output file: "
                f"{file_path}"
            )

    if not previous_files:

        print(
            "\nPrevious output nahi mili. "
            "First report create hogi."
        )

        return None

    previous_file = max(
        previous_files,
        key=lambda item: (
            item["file_date"],
            item["modified_time"]
        )
    )

    print("\nPrevious output selected:")

    print(
        previous_file[
            "file_path"
        ]
    )

    print(
        "Previous output date:",
        previous_file[
            "file_date"
        ].strftime(
            "%d-%m-%Y"
        )
    )

    return previous_file[
        "file_path"
    ]


# ============================================================
# 15. READ NGOR INPUT FILE
# ============================================================

def read_input_file(
    file_path
):

    read_start_time = (
        time.perf_counter()
    )

    file_extension = os.path.splitext(
        file_path
    )[1].lower()

    use_columns = lambda column: (
        str(column).strip() in REQUIRED_INPUT_COLUMNS
        or (
            str(column).strip().upper().startswith("MTTR CATEGORY (")
            and "SDO" in str(column).strip().upper()
        )
    )

    print("\nNGOR input read ho rahi hai:")

    print(file_path)

    if file_extension == ".csv":

        try:

            dataframe = pd.read_csv(
                file_path,
                usecols=use_columns,
                encoding="utf-8-sig",
                low_memory=False
            )

        except UnicodeDecodeError:

            dataframe = pd.read_csv(
                file_path,
                usecols=use_columns,
                encoding="latin-1",
                low_memory=False
            )

    elif file_extension == ".xlsx":

        dataframe = pd.read_excel(
            file_path,
            sheet_name=INPUT_SHEET_NAME,
            usecols=use_columns,
            engine="openpyxl"
        )

    elif file_extension == ".xls":

        dataframe = pd.read_excel(
            file_path,
            sheet_name=INPUT_SHEET_NAME,
            usecols=use_columns
        )

    elif file_extension == ".xlsb":

        dataframe = pd.read_excel(
            file_path,
            sheet_name=INPUT_SHEET_NAME,
            usecols=use_columns,
            engine="pyxlsb"
        )

    else:

        raise ValueError(
            f"Unsupported NGOR format: "
            f"{file_extension}"
        )

    dataframe = clean_column_names(
        dataframe
    )

    mttr_matching_columns = [
        column for column in dataframe.columns
        if str(column).strip().upper().startswith("MTTR CATEGORY (")
        and "SDO" in str(column).strip().upper()
    ]
    if MTTR_CATEGORY_COLUMN not in dataframe.columns and mttr_matching_columns:
        dataframe.rename(columns={mttr_matching_columns[0]: MTTR_CATEGORY_COLUMN}, inplace=True)

    print(
        f"NGOR read time: "
        f"{time.perf_counter() - read_start_time:.2f} "
        "seconds"
    )

    return dataframe


# ============================================================
# 16. VALIDATE NGOR INPUT COLUMNS
# ============================================================

def validate_input_columns(
    dataframe,
    file_path
):

    missing_columns = [
        column
        for column in REQUIRED_INPUT_COLUMNS
        if column not in dataframe.columns
    ]

    if missing_columns:

        raise KeyError(
            f"Input file: {file_path}\n"
            "Required columns missing:\n"
            + "\n".join(
                missing_columns
            )
        )

    print(
        "Required NGOR columns validated."
    )


# ============================================================
# 17. PREPARE CURRENT DAILY DATA
# ============================================================

def prepare_current_data(
    dataframe,
    current_file_date
):

    preparation_start_time = (
        time.perf_counter()
    )

    dataframe = dataframe[
        REQUIRED_INPUT_COLUMNS
    ].copy()

    print(
        f"Total NGOR rows: "
        f"{len(dataframe):,}"
    )

    text_columns = [
        CIRCLE_COLUMN,
        PHYSICAL_ID_COLUMN,
        COLO_SITE_COLUMN,
        MTTR_CATEGORY_COLUMN,
        HVS_NHVS_SOURCE_COLUMN,
        SITE_TYPE_SOURCE_COLUMN,
        PRINCIPAL_OWNER_SOURCE_COLUMN,
        CBS_STATUS_SOURCE_COLUMN
    ]

    dataframe[
        text_columns
    ] = (
        dataframe[
            text_columns
        ]
        .fillna("")
        .astype(str)
        .apply(
            lambda series:
                series.str.strip()
        )
    )

    dataframe[
        "_Normalized_ID"
    ] = normalize_id_series(
        dataframe[
            PHYSICAL_ID_COLUMN
        ]
    )

    blank_id_mask = dataframe[
        "_Normalized_ID"
    ].eq("")

    blank_id_count = int(
        blank_id_mask.sum()
    )

    if blank_id_count > 0:

        dataframe = dataframe.loc[
            ~blank_id_mask
        ].copy()

        print(
            f"Blank Physical ID rows removed: "
            f"{blank_id_count:,}"
        )

    if dataframe.empty:

        raise ValueError(
            "Valid Physical ID wala data nahi mila."
        )

    dataframe[
        DATE_COLUMN
    ] = pd.to_datetime(
        dataframe[
            DATE_COLUMN
        ],
        errors="coerce",
        cache=True
    )

    current_date_timestamp = pd.Timestamp(
        current_file_date.date()
    )

    current_date_mask = (
        dataframe[
            DATE_COLUMN
        ].notna()
        & (
            dataframe[
                DATE_COLUMN
            ].dt.normalize()
            == current_date_timestamp
        )
    )

    current_date_count = int(
        current_date_mask.sum()
    )

    if current_date_count > 0:

        dataframe = dataframe.loc[
            current_date_mask
        ].copy()

        print(
            f"Current date rows selected: "
            f"{current_date_count:,}"
        )

    else:

        print(
            "Warning: File-name date Date column mein "
            "nahi mili. Complete input file process hogi."
        )

    # MTTR Category = SDO rows Duration sum se pehle exclude hongi.
    sdo_mask = (
        dataframe[MTTR_CATEGORY_COLUMN].fillna("").astype(str)
        .str.strip().str.upper().eq("SDO")
    )
    sdo_removed_count = int(sdo_mask.sum())
    dataframe = dataframe.loc[~sdo_mask].copy()
    print(f"MTTR Category SDO rows excluded before Duration sum: {sdo_removed_count:,}")
    if dataframe.empty:
        raise ValueError("SDO rows exclude karne ke baad valid data nahi bacha.")

    dataframe[
        DURATION_COLUMN
    ] = pd.to_numeric(
        dataframe[
            DURATION_COLUMN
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

    current_summary = (
        dataframe.groupby(
            "_Normalized_ID",
            as_index=False,
            sort=False
        )
        .agg(
            {
                CIRCLE_COLUMN:
                    first_non_blank,

                PHYSICAL_ID_COLUMN:
                    first_non_blank,

                COLO_SITE_COLUMN:
                    first_non_blank,

                HVS_NHVS_SOURCE_COLUMN:
                    first_non_blank,

                SITE_TYPE_SOURCE_COLUMN:
                    first_non_blank,

                PRINCIPAL_OWNER_SOURCE_COLUMN:
                    first_non_blank,

                CBS_STATUS_SOURCE_COLUMN:
                    first_non_blank,

                DURATION_COLUMN:
                    "sum"
            }
        )
    )

    current_summary.rename(
        columns={
            HVS_NHVS_SOURCE_COLUMN:
                CLUSTER_TYPE_COLUMN,

            SITE_TYPE_SOURCE_COLUMN:
                DG_NONDG_ECO_COLUMN,

            PRINCIPAL_OWNER_SOURCE_COLUMN:
                TOCO_NAME_COLUMN,

            CBS_STATUS_SOURCE_COLUMN:
                MS1_MS2_COLUMN
        },
        inplace=True
    )

    print(
        f"Current unique Physical IDs: "
        f"{len(current_summary):,}"
    )

    print(
        f"Preparation time: "
        f"{time.perf_counter() - preparation_start_time:.2f} "
        "seconds"
    )

    return current_summary


# ============================================================
# 18. READ PREVIOUS OUTPUT
# ============================================================

def read_previous_output(
    file_path
):

    print("\nPrevious output read ho rahi hai:")

    print(file_path)

    try:

        dataframe = pd.read_csv(
            file_path,
            encoding="utf-8-sig",
            low_memory=False
        )

    except UnicodeDecodeError:

        dataframe = pd.read_csv(
            file_path,
            encoding="latin-1",
            low_memory=False
        )

    dataframe = clean_column_names(
        dataframe
    )

    missing_columns = [
        column
        for column in IDENTIFIER_COLUMNS
        if column not in dataframe.columns
    ]

    if missing_columns:

        raise KeyError(
            "Previous output columns missing:\n"
            + "\n".join(
                missing_columns
            )
        )

    print(
        f"Previous output rows: "
        f"{len(dataframe):,}"
    )

    return dataframe


# ============================================================
# 19. PREPARE PREVIOUS OUTPUT
# ============================================================

def prepare_previous_output(
    dataframe
):

    dataframe = dataframe.copy()

    # Calculated columns last mein fresh calculate honge
    # Aging Date previous output se preserve rahegi.
    columns_to_remove = [
        column
        for column in ADDITIONAL_COLUMNS
        if column != AGING_DATE_COLUMN
    ]

    dataframe.drop(
        columns=columns_to_remove,
        errors="ignore",
        inplace=True
    )

    if AGING_DATE_COLUMN not in dataframe.columns:
        dataframe[AGING_DATE_COLUMN] = ""

    for column in (
        NGOR_MAPPING_COLUMNS
        + SDB_OUTPUT_COLUMNS
    ):

        if column not in dataframe.columns:

            dataframe[
                column
            ] = ""

    fixed_columns_available = [
        column
        for column in FIXED_OUTPUT_COLUMNS
        if column in dataframe.columns
    ]

    dataframe[
        fixed_columns_available
    ] = (
        dataframe[
            fixed_columns_available
        ]
        .fillna("")
        .astype(str)
        .apply(
            lambda series:
                series.str.strip()
        )
    )

    dataframe[
        "_Normalized_ID"
    ] = normalize_id_series(
        dataframe[
            PHYSICAL_ID_COLUMN
        ]
    )

    date_columns = get_date_columns(
        dataframe
    )

    if date_columns:

        dataframe[
            date_columns
        ] = (
            dataframe[
                date_columns
            ]
            .apply(
                pd.to_numeric,
                errors="coerce"
            )
            .fillna(0)
        )

    return dataframe


# ============================================================
# 20. BUILD PHYSICAL ID MATCHING LOOKUPS
# ============================================================

def build_match_lookups(
    previous_output
):

    exact_lookup = {}

    prefix_lookups = {
        prefix_length: {}
        for prefix_length in range(
            MAXIMUM_PREFIX_LENGTH,
            MINIMUM_PREFIX_LENGTH - 1,
            -1
        )
    }

    previous_ids = previous_output[
        "_Normalized_ID"
    ].tolist()

    for row_index, physical_id in enumerate(
        previous_ids
    ):

        if not physical_id:

            continue

        exact_lookup.setdefault(
            physical_id,
            row_index
        )

        maximum_length = min(
            MAXIMUM_PREFIX_LENGTH,
            len(
                physical_id
            )
        )

        for prefix_length in range(
            maximum_length,
            MINIMUM_PREFIX_LENGTH - 1,
            -1
        ):

            prefix_lookups[
                prefix_length
            ].setdefault(
                physical_id[
                    :prefix_length
                ],
                row_index
            )

    return exact_lookup, prefix_lookups


# ============================================================
# 21. MATCH CURRENT PHYSICAL IDS
# ============================================================

def match_current_ids(
    current_summary,
    exact_lookup,
    prefix_lookups
):

    current_ids = current_summary[
        "_Normalized_ID"
    ].tolist()

    matched_indexes = [
        -1
    ] * len(
        current_ids
    )

    match_types = [
        "New"
    ] * len(
        current_ids
    )

    for position, physical_id in enumerate(
        current_ids
    ):

        matched_index = exact_lookup.get(
            physical_id
        )

        if matched_index is not None:

            matched_indexes[
                position
            ] = matched_index

            match_types[
                position
            ] = "Exact"

            continue

        maximum_length = min(
            MAXIMUM_PREFIX_LENGTH,
            len(
                physical_id
            )
        )

        for prefix_length in range(
            maximum_length,
            MINIMUM_PREFIX_LENGTH - 1,
            -1
        ):

            matched_index = (
                prefix_lookups[
                    prefix_length
                ].get(
                    physical_id[
                        :prefix_length
                    ]
                )
            )

            if matched_index is not None:

                matched_indexes[
                    position
                ] = matched_index

                match_types[
                    position
                ] = (
                    f"First {prefix_length}"
                )

                break

    matched_result = (
        current_summary.copy()
    )

    matched_result[
        "_Matched_Index"
    ] = matched_indexes

    matched_result[
        "_Match_Type"
    ] = match_types

    return matched_result


# ============================================================
# 22. CREATE FIRST-RUN REPORT
# ============================================================

def create_first_run_report(
    current_summary,
    current_date_header
):

    first_run_columns = (
        IDENTIFIER_COLUMNS
        + NGOR_MAPPING_COLUMNS
        + [
            DURATION_COLUMN
        ]
    )

    final_report = current_summary[
        first_run_columns
    ].copy()

    final_report.rename(
        columns={
            DURATION_COLUMN:
                current_date_header
        },
        inplace=True
    )

    return final_report


# ============================================================
# 23. UPDATE BLANK NGOR MAPPINGS
# ============================================================

def update_blank_ngor_mapping(
    previous_output,
    matched_current
):

    matched_mapping_rows = (
        matched_current.loc[
            matched_current[
                "_Matched_Index"
            ].ge(0),
            (
                [
                    "_Matched_Index"
                ]
                + NGOR_MAPPING_COLUMNS
            )
        ]
        .copy()
    )

    if matched_mapping_rows.empty:

        return previous_output

    mapping_updates = (
        matched_mapping_rows.groupby(
            "_Matched_Index",
            sort=False
        )[
            NGOR_MAPPING_COLUMNS
        ]
        .agg(
            first_non_blank
        )
    )

    mapping_updates.index = (
        mapping_updates
        .index
        .astype(int)
    )

    for column in NGOR_MAPPING_COLUMNS:

        target_indexes = (
            mapping_updates.index
        )

        previous_values = (
            previous_output.loc[
                target_indexes,
                column
            ]
            .fillna("")
            .astype(str)
            .str.strip()
        )

        current_values = (
            mapping_updates[
                column
            ]
            .fillna("")
            .astype(str)
            .str.strip()
        )

        update_mask = (
            previous_values.eq("")
            & current_values.ne("")
        )

        indexes_to_update = (
            target_indexes[
                update_mask.to_numpy()
            ]
        )

        if len(
            indexes_to_update
        ) > 0:

            previous_output.loc[
                indexes_to_update,
                column
            ] = current_values.loc[
                indexes_to_update
            ].to_numpy()

    return previous_output


# ============================================================
# 24. UPDATE PREVIOUS REPORT
# ============================================================

def update_previous_report(
    previous_output,
    current_summary,
    current_date_header
):

    update_start_time = (
        time.perf_counter()
    )

    previous_output = prepare_previous_output(
        previous_output
    )

    # Current date fresh calculate hogi
    previous_output[
        current_date_header
    ] = 0.0

    exact_lookup, prefix_lookups = (
        build_match_lookups(
            previous_output
        )
    )

    matched_current = match_current_ids(
        current_summary,
        exact_lookup,
        prefix_lookups
    )

    matched_mask = matched_current[
        "_Matched_Index"
    ].ge(0)

    matched_rows = matched_current.loc[
        matched_mask
    ]

    unmatched_rows = matched_current.loc[
        ~matched_mask
    ]

    # --------------------------------------------------------
    # MATCHED ROWS UPDATE
    # --------------------------------------------------------

    if not matched_rows.empty:

        duration_summary = (
            matched_rows.groupby(
                "_Matched_Index",
                sort=False
            )[
                DURATION_COLUMN
            ]
            .sum()
        )

        matched_indexes = (
            duration_summary
            .index
            .astype(int)
        )

        previous_output.loc[
            matched_indexes,
            current_date_header
        ] = duration_summary.to_numpy()

        previous_output = (
            update_blank_ngor_mapping(
                previous_output,
                matched_current
            )
        )

    # --------------------------------------------------------
    # UNMATCHED ROWS APPEND
    # --------------------------------------------------------

    if not unmatched_rows.empty:

        existing_date_columns = (
            get_date_columns(
                previous_output
            )
        )

        new_rows = pd.DataFrame(
            index=range(
                len(
                    unmatched_rows
                )
            )
        )

        for column in IDENTIFIER_COLUMNS:

            new_rows[
                column
            ] = unmatched_rows[
                column
            ].to_numpy()

        for column in NGOR_MAPPING_COLUMNS:

            new_rows[
                column
            ] = unmatched_rows[
                column
            ].to_numpy()

        for column in SDB_OUTPUT_COLUMNS:

            new_rows[
                column
            ] = ""

        if existing_date_columns:

            zero_date_dataframe = (
                pd.DataFrame(
                    0.0,
                    index=new_rows.index,
                    columns=(
                        existing_date_columns
                    )
                )
            )

            new_rows = pd.concat(
                [
                    new_rows,
                    zero_date_dataframe
                ],
                axis=1
            )

        new_rows[
            current_date_header
        ] = unmatched_rows[
            DURATION_COLUMN
        ].to_numpy()

        new_rows[
            "_Normalized_ID"
        ] = unmatched_rows[
            "_Normalized_ID"
        ].to_numpy()

        for column in previous_output.columns:

            if column not in new_rows.columns:

                if (
                    column in FIXED_OUTPUT_COLUMNS
                    or column == AGING_DATE_COLUMN
                ):
                    new_rows[column] = ""
                else:
                    new_rows[column] = 0

        new_rows = new_rows[
            previous_output.columns
        ]

        previous_output = pd.concat(
            [
                previous_output,
                new_rows
            ],
            ignore_index=True,
            copy=False
        )

    match_summary = (
        matched_current[
            "_Match_Type"
        ]
        .value_counts()
    )

    print(
        "\nPhysical ID matching summary"
    )

    print(
        "-" * 50
    )

    for match_type in [
        "Exact",
        "First 12",
        "First 11",
        "First 10",
        "First 9",
        "New"
    ]:

        match_count = int(
            match_summary.get(
                match_type,
                0
            )
        )

        print(
            f"{match_type:<10}: "
            f"{match_count:,}"
        )

    previous_output.drop(
        columns=[
            "_Normalized_ID"
        ],
        errors="ignore",
        inplace=True
    )

    print(
        f"Previous report update time: "
        f"{time.perf_counter() - update_start_time:.2f} "
        "seconds"
    )

    return previous_output


# ============================================================
# 25. APPLY ROLLING 30 DATE COLUMNS
# ============================================================

def arrange_output_columns(
    dataframe
):

    dataframe = dataframe.copy()

    # Calculation columns last mein fresh calculate honge
    # Aging Date previous output se preserve rahegi.
    columns_to_remove = [
        column
        for column in ADDITIONAL_COLUMNS
        if column != AGING_DATE_COLUMN
    ]

    dataframe.drop(
        columns=columns_to_remove,
        errors="ignore",
        inplace=True
    )

    if AGING_DATE_COLUMN not in dataframe.columns:
        dataframe[AGING_DATE_COLUMN] = ""

    for column in (
        NGOR_MAPPING_COLUMNS
        + SDB_OUTPUT_COLUMNS
    ):

        if column not in dataframe.columns:

            dataframe[
                column
            ] = ""

    date_columns = get_date_columns(
        dataframe
    )

    retained_date_columns = (
        date_columns[
            -ROLLING_DAYS:
        ]
    )

    removed_date_columns = (
        date_columns[
            :-ROLLING_DAYS
        ]
        if len(
            date_columns
        ) > ROLLING_DAYS
        else []
    )

    if removed_date_columns:

        print(
            "\n30-Days Rolling Update"
        )

        print(
            "-" * 50
        )

        for removed_column in removed_date_columns:

            print(
                f"Old date column removed: "
                f"{removed_column}"
            )

    print(
        f"Date columns retained: "
        f"{len(retained_date_columns)}"
    )

    if retained_date_columns:

        print(
            "Rolling date range:",
            retained_date_columns[0],
            "to",
            retained_date_columns[-1]
        )

    return dataframe[
        FIXED_OUTPUT_COLUMNS
        + retained_date_columns
        + [AGING_DATE_COLUMN]
    ]


# ============================================================
# 26. FORMAT DAILY DATE COLUMNS
# ============================================================

def format_duration_columns(
    dataframe
):

    dataframe = dataframe.copy()

    date_columns = get_date_columns(
        dataframe
    )

    if date_columns:

        dataframe[
            date_columns
        ] = (
            dataframe[
                date_columns
            ]
            .apply(
                pd.to_numeric,
                errors="coerce"
            )
            .fillna(0)
        )

    return dataframe


# ============================================================
# 27. GET SDB FILES
# ============================================================

def get_sdb_files():

    if not os.path.isdir(
        SDB_FOLDER
    ):

        raise FileNotFoundError(
            f"SDB folder nahi mila:\n"
            f"{SDB_FOLDER}"
        )

    sdb_files = []

    for extension in SUPPORTED_EXTENSIONS:

        file_pattern = os.path.join(
            SDB_FOLDER,
            f"*{extension}"
        )

        sdb_files.extend(
            glob.glob(
                file_pattern
            )
        )

    if not sdb_files:

        raise FileNotFoundError(
            f"SDB files nahi mili:\n"
            f"{SDB_FOLDER}"
        )

    return sdb_files


# ============================================================
# 28. READ SDB FILE
# ============================================================

def read_sdb_file(
    file_path
):

    file_extension = os.path.splitext(
        file_path
    )[1].lower()

    use_columns = lambda column: (
        str(column).strip()
        in SDB_REQUIRED_COLUMNS
    )

    if file_extension == ".csv":

        try:

            dataframe = pd.read_csv(
                file_path,
                usecols=use_columns,
                encoding="utf-8-sig",
                low_memory=False,
                dtype=str
            )

        except UnicodeDecodeError:

            dataframe = pd.read_csv(
                file_path,
                usecols=use_columns,
                encoding="latin-1",
                low_memory=False,
                dtype=str
            )

    elif file_extension == ".xlsx":

        dataframe = pd.read_excel(
            file_path,
            usecols=use_columns,
            engine="openpyxl",
            dtype=str
        )

    elif file_extension == ".xls":

        dataframe = pd.read_excel(
            file_path,
            usecols=use_columns,
            dtype=str
        )

    elif file_extension == ".xlsb":

        dataframe = pd.read_excel(
            file_path,
            usecols=use_columns,
            engine="pyxlsb",
            dtype=str
        )

    else:

        return None

    dataframe = clean_column_names(
        dataframe
    )

    missing_columns = [
        column
        for column in SDB_REQUIRED_COLUMNS
        if column not in dataframe.columns
    ]

    if missing_columns:

        print(
            "\nSDB file skipped:"
        )

        print(
            file_path
        )

        print(
            "Missing columns:",
            ", ".join(
                missing_columns
            )
        )

        return None

    return dataframe[
        SDB_REQUIRED_COLUMNS
    ].copy()


# ============================================================
# 29. CREATE SDB FIRST-9 MAPPING
# ============================================================

def create_sdb_site_mapping():

    mapping_start_time = (
        time.perf_counter()
    )

    sdb_files = get_sdb_files()

    print(
        "\n" + "=" * 70
    )

    print(
        "SDB First-9 Mapping Started"
    )

    print(
        "=" * 70
    )

    valid_frames = []

    for file_number, file_path in enumerate(
        sdb_files,
        start=1
    ):

        print(
            f"Reading SDB file "
            f"{file_number} of "
            f"{len(sdb_files)}"
        )

        print(
            file_path
        )

        try:

            current_sdb = read_sdb_file(
                file_path
            )

            if (
                current_sdb is not None
                and not current_sdb.empty
            ):

                valid_frames.append(
                    current_sdb
                )

        except Exception as error:

            print(
                f"SDB file skipped:\n"
                f"{file_path}\n"
                f"Error: {error}"
            )

    if not valid_frames:

        raise ValueError(
            "SDB files se valid mapping data nahi mila."
        )

    combined_sdb = pd.concat(
        valid_frames,
        ignore_index=True,
        copy=False
    )

    del valid_frames

    print(
        f"Combined SDB rows: "
        f"{len(combined_sdb):,}"
    )

    combined_sdb[
        "_Site_Base_9"
    ] = (
        normalize_id_series(
            combined_sdb[
                SDB_PHYSICAL_ID_COLUMN
            ]
        )
        .str[
            :SITE_BASE_LENGTH
        ]
    )

    source_mapping_columns = [
        SDB_CLUSTER_NAME_COLUMN,
        SDB_DISTRICT_NAME_COLUMN,
        SDB_RBS_TYPE_COLUMN,
        SDB_MEDIA_COLUMN,
        SDB_CLUSTER_TYPE_COLUMN,
        SDB_DG_NONDG_COLUMN,
        SDB_TOCO_NAME_COLUMN,
        SDB_MS1_MS2_COLUMN
    ]

    valid_base_mask = combined_sdb[
        "_Site_Base_9"
    ].str.len().eq(
        SITE_BASE_LENGTH
    )

    combined_sdb = combined_sdb.loc[
        valid_base_mask,
        [
            "_Site_Base_9"
        ]
        + source_mapping_columns
    ].copy()

    if combined_sdb.empty:

        raise ValueError(
            "SDB mein valid first-9 site base nahi mila."
        )

    combined_sdb[
        source_mapping_columns
    ] = (
        combined_sdb[
            source_mapping_columns
        ]
        .fillna("")
        .astype(str)
        .apply(
            lambda series:
                series.str.strip()
        )
        .replace(
            "",
            pd.NA
        )
    )

    # XLOOKUP-type first non-blank value
    site_mapping_dataframe = (
        combined_sdb.groupby(
            "_Site_Base_9",
            as_index=False,
            sort=False
        )[
            source_mapping_columns
        ]
        .first()
    )

    site_mapping_dataframe.rename(
        columns={
            SDB_CLUSTER_NAME_COLUMN:
                CLUSTER_NAME_COLUMN,

            SDB_DISTRICT_NAME_COLUMN:
                DISTRICT_NAME_COLUMN,

            SDB_RBS_TYPE_COLUMN:
                RBS_TYPE_COLUMN,

            SDB_MEDIA_COLUMN:
                MEDIA_COLUMN,
            SDB_CLUSTER_TYPE_COLUMN:
                CLUSTER_TYPE_COLUMN,
            SDB_DG_NONDG_COLUMN:
                DG_NONDG_ECO_COLUMN,
            SDB_TOCO_NAME_COLUMN:
                TOCO_NAME_COLUMN,
            SDB_MS1_MS2_COLUMN:
                MS1_MS2_COLUMN
        },
        inplace=True
    )

    all_sdb_mapped_output_columns = SDB_OUTPUT_COLUMNS + NGOR_MAPPING_COLUMNS
    site_mapping_dataframe[all_sdb_mapped_output_columns] = (
        site_mapping_dataframe[all_sdb_mapped_output_columns].fillna("")
    )

    site_mapping_dataframe.drop_duplicates(
        subset=[
            "_Site_Base_9"
        ],
        keep="first",
        inplace=True
    )

    print(
        f"Unique SDB first-9 mappings: "
        f"{len(site_mapping_dataframe):,}"
    )

    print(
        f"SDB mapping time: "
        f"{time.perf_counter() - mapping_start_time:.2f} "
        "seconds"
    )

    return site_mapping_dataframe


# ============================================================
# 30. CREATE TOTAL CELL FIRST-9 MAPPING
# ============================================================

def create_total_cell_mapping():

    mapping_start_time = (
        time.perf_counter()
    )

    if not os.path.isfile(
        CELL_COUNT_FILE
    ):

        raise FileNotFoundError(
            "Physical Site Cell Count file nahi mili:\n"
            f"{CELL_COUNT_FILE}"
        )

    required_columns = [
        CELL_COUNT_PHYSICAL_ID_COLUMN,
        TOTAL_MAX_COUNT_COLUMN
    ]

    print(
        "\nTotal Cell mapping read ho rahi hai:"
    )

    print(
        CELL_COUNT_FILE
    )

    try:

        mapping_dataframe = pd.read_csv(
            CELL_COUNT_FILE,
            usecols=lambda column: (
                str(column).strip()
                in required_columns
            ),
            encoding="utf-8-sig",
            low_memory=False,
            dtype=str
        )

    except UnicodeDecodeError:

        mapping_dataframe = pd.read_csv(
            CELL_COUNT_FILE,
            usecols=lambda column: (
                str(column).strip()
                in required_columns
            ),
            encoding="latin-1",
            low_memory=False,
            dtype=str
        )

    mapping_dataframe = clean_column_names(
        mapping_dataframe
    )

    missing_columns = [
        column
        for column in required_columns
        if column not in mapping_dataframe.columns
    ]

    if missing_columns:

        raise KeyError(
            "Cell Count file mein columns missing:\n"
            + "\n".join(
                missing_columns
            )
        )

    mapping_dataframe[
        "_Site_Base_9"
    ] = (
        normalize_id_series(
            mapping_dataframe[
                CELL_COUNT_PHYSICAL_ID_COLUMN
            ]
        )
        .str[
            :SITE_BASE_LENGTH
        ]
    )

    mapping_dataframe[
        TOTAL_MAX_COUNT_COLUMN
    ] = pd.to_numeric(
        mapping_dataframe[
            TOTAL_MAX_COUNT_COLUMN
        ]
        .fillna("")
        .astype(str)
        .str.replace(
            ",",
            "",
            regex=False
        )
        .str.strip(),
        errors="coerce"
    )

    valid_mapping_mask = (
        mapping_dataframe[
            "_Site_Base_9"
        ].str.len().eq(
            SITE_BASE_LENGTH
        )
        & mapping_dataframe[
            TOTAL_MAX_COUNT_COLUMN
        ].notna()
    )

    mapping_dataframe = (
        mapping_dataframe.loc[
            valid_mapping_mask,
            [
                "_Site_Base_9",
                TOTAL_MAX_COUNT_COLUMN
            ]
        ]
        .copy()
    )

    if mapping_dataframe.empty:

        raise ValueError(
            "Cell Count file mein valid first-9 "
            "mapping nahi mili."
        )

    # XLOOKUP ki tarah first match
    mapping_dataframe.drop_duplicates(
        subset=[
            "_Site_Base_9"
        ],
        keep="first",
        inplace=True
    )

    total_cell_mapping = (
        mapping_dataframe
        .set_index(
            "_Site_Base_9"
        )[
            TOTAL_MAX_COUNT_COLUMN
        ]
    )

    print(
        f"Unique Total Cell mappings: "
        f"{len(total_cell_mapping):,}"
    )

    print(
        f"Total Cell mapping time: "
        f"{time.perf_counter() - mapping_start_time:.2f} "
        "seconds"
    )

    return total_cell_mapping


# ============================================================
# 31. FINAL MAPPING AND CALCULATIONS
# ============================================================

def add_final_calculation_columns(
    dataframe,
    site_mapping_dataframe,
    total_cell_mapping,
    current_file_date
):

    calculation_start_time = (
        time.perf_counter()
    )

    dataframe = dataframe.copy()

    # Old calculated columns fresh calculate honge.
    # Aging Date previous output se preserve rahegi.
    columns_to_remove = [
        column
        for column in ADDITIONAL_COLUMNS
        if column != AGING_DATE_COLUMN
    ]

    dataframe.drop(
        columns=columns_to_remove,
        errors="ignore",
        inplace=True
    )

    if AGING_DATE_COLUMN not in dataframe.columns:
        dataframe[AGING_DATE_COLUMN] = ""

    # Requested columns SDB path se same First-9 logic par fresh map honge.
    dataframe.drop(
        columns=(SDB_OUTPUT_COLUMNS + NGOR_MAPPING_COLUMNS),
        errors="ignore",
        inplace=True
    )

    latest_30_date_columns = (
        get_date_columns(
            dataframe
        )[
            -ROLLING_DAYS:
        ]
    )

    # Current/latest date included
    latest_7_date_columns = (
        latest_30_date_columns[
            -LAST_7_DAYS:
        ]
    )

    rolling_30_date_count = len(
        latest_30_date_columns
    )

    rolling_7_date_count = len(
        latest_7_date_columns
    )

    # --------------------------------------------------------
    # OUTPUT PHYSICAL ID FIRST 9
    # --------------------------------------------------------

    dataframe[
        "_Site_Base_9"
    ] = (
        normalize_id_series(
            dataframe[
                PHYSICAL_ID_COLUMN
            ]
        )
        .str[
            :SITE_BASE_LENGTH
        ]
    )

    # --------------------------------------------------------
    # SDB MAPPING
    # --------------------------------------------------------

    dataframe = dataframe.merge(
        site_mapping_dataframe,
        how="left",
        on="_Site_Base_9",
        sort=False,
        validate="many_to_one"
    )

    all_sdb_mapped_output_columns = SDB_OUTPUT_COLUMNS + NGOR_MAPPING_COLUMNS
    dataframe[all_sdb_mapped_output_columns] = (
        dataframe[all_sdb_mapped_output_columns].fillna("")
    )

    # --------------------------------------------------------
    # TOTAL CELL MAPPING
    # --------------------------------------------------------

    dataframe[
        TOTAL_CELL_COLUMN
    ] = (
        dataframe[
            "_Site_Base_9"
        ]
        .map(
            total_cell_mapping
        )
    )

    dataframe.drop(
        columns=[
            "_Site_Base_9"
        ],
        inplace=True
    )

    # --------------------------------------------------------
    # DAILY DATA NUMERIC
    # --------------------------------------------------------

    if latest_30_date_columns:

        numeric_30_day_data = (
            dataframe[
                latest_30_date_columns
            ]
            .apply(
                pd.to_numeric,
                errors="coerce"
            )
            .fillna(0)
        )

    else:

        numeric_30_day_data = pd.DataFrame(
            index=dataframe.index
        )

    # --------------------------------------------------------
    # ROLLING 30-DAYS CMO
    # --------------------------------------------------------

    if latest_30_date_columns:

        dataframe[
            ROLLING_30_CMO_COLUMN
        ] = (
            numeric_30_day_data
            .sum(
                axis=1
            )
        )

    else:

        dataframe[
            ROLLING_30_CMO_COLUMN
        ] = 0.0

    total_cell_numeric = pd.to_numeric(
        dataframe[
            TOTAL_CELL_COLUMN
        ],
        errors="coerce"
    )

    rolling_30_cmo_numeric = pd.to_numeric(
        dataframe[
            ROLLING_30_CMO_COLUMN
        ],
        errors="coerce"
    ).fillna(0)

    # --------------------------------------------------------
    # ROLLING 30-DAYS RNA
    # --------------------------------------------------------

    rolling_30_available_minutes = (
        1440.0
        * float(
            rolling_30_date_count
        )
        * total_cell_numeric
    )

    valid_30_rna_mask = (
        rolling_30_available_minutes.notna()
        & rolling_30_available_minutes.gt(0)
    )

    rolling_30_rna_values = pd.Series(
        pd.NA,
        index=dataframe.index,
        dtype="Float64"
    )

    rolling_30_rna_values.loc[
        valid_30_rna_mask
    ] = (
        (
            rolling_30_available_minutes.loc[
                valid_30_rna_mask
            ]
            - rolling_30_cmo_numeric.loc[
                valid_30_rna_mask
            ]
        )
        / rolling_30_available_minutes.loc[
            valid_30_rna_mask
        ]
        * 100
    ).round(2)

    dataframe[
        ROLLING_30_RNA_COLUMN
    ] = rolling_30_rna_values

    # --------------------------------------------------------
    # ROLLING LAST 7-DAYS CMO
    # --------------------------------------------------------

    if latest_7_date_columns:

        numeric_7_day_data = (
            numeric_30_day_data[
                latest_7_date_columns
            ]
        )

        dataframe[
            ROLLING_7_CMO_COLUMN
        ] = (
            numeric_7_day_data
            .sum(
                axis=1
            )
        )

    else:

        numeric_7_day_data = pd.DataFrame(
            index=dataframe.index
        )

        dataframe[
            ROLLING_7_CMO_COLUMN
        ] = 0.0

    rolling_7_cmo_numeric = pd.to_numeric(
        dataframe[
            ROLLING_7_CMO_COLUMN
        ],
        errors="coerce"
    ).fillna(0)

    # --------------------------------------------------------
    # ROLLING LAST 7-DAYS RNA
    # --------------------------------------------------------

    rolling_7_available_minutes = (
        1440.0
        * float(
            rolling_7_date_count
        )
        * total_cell_numeric
    )

    valid_7_rna_mask = (
        rolling_7_available_minutes.notna()
        & rolling_7_available_minutes.gt(0)
    )

    rolling_7_rna_values = pd.Series(
        pd.NA,
        index=dataframe.index,
        dtype="Float64"
    )

    rolling_7_rna_values.loc[
        valid_7_rna_mask
    ] = (
        (
            rolling_7_available_minutes.loc[
                valid_7_rna_mask
            ]
            - rolling_7_cmo_numeric.loc[
                valid_7_rna_mask
            ]
        )
        / rolling_7_available_minutes.loc[
            valid_7_rna_mask
        ]
        * 100
    ).round(2)

    dataframe[
        ROLLING_7_RNA_COLUMN
    ] = rolling_7_rna_values

    # --------------------------------------------------------
    # ROLLING 30 D OUTAGE DAY COUNT
    #
    # COUNTIF(latest maximum 30 dates, ">0")
    # --------------------------------------------------------

    if latest_30_date_columns:

        dataframe[
            ROLLING_30_OUTAGE_COUNT_COLUMN
        ] = (
            numeric_30_day_data
            .gt(0)
            .sum(
                axis=1
            )
            .astype(int)
        )

    else:

        dataframe[
            ROLLING_30_OUTAGE_COUNT_COLUMN
        ] = 0

    # --------------------------------------------------------
    # ROLLING LAST 7-DAYS OUTAGE COUNT
    #
    # COUNTIF(latest maximum 7 dates, ">0")
    # --------------------------------------------------------

    if latest_7_date_columns:

        dataframe[
            ROLLING_7_OUTAGE_COUNT_COLUMN
        ] = (
            numeric_7_day_data
            .gt(0)
            .sum(
                axis=1
            )
            .astype(int)
        )

    else:

        dataframe[
            ROLLING_7_OUTAGE_COUNT_COLUMN
        ] = 0

    # --------------------------------------------------------
    # SITE PRIORITY - REQUESTED FORMULA
    # --------------------------------------------------------

    rolling_30_rna_numeric = pd.to_numeric(
        dataframe[ROLLING_30_RNA_COLUMN], errors="coerce"
    )
    rolling_30_outage_count_numeric = pd.to_numeric(
        dataframe[ROLLING_30_OUTAGE_COUNT_COLUMN], errors="coerce"
    )
    rolling_7_outage_count_numeric = pd.to_numeric(
        dataframe[ROLLING_7_OUTAGE_COUNT_COLUMN], errors="coerce"
    )

    dataframe[SITE_PRIORITY_COLUMN] = ""

    p0_mask = (
        rolling_30_rna_numeric.notna()
        & rolling_30_rna_numeric.lt(99)
        & rolling_30_outage_count_numeric.notna()
        & rolling_30_outage_count_numeric.gt(7)
        & rolling_7_outage_count_numeric.notna()
        & rolling_7_outage_count_numeric.gt(0)
    )

    p1_mask = (
        rolling_7_outage_count_numeric.notna()
        & rolling_7_outage_count_numeric.ge(5)
        & ~p0_mask
    )

    dataframe.loc[p0_mask, SITE_PRIORITY_COLUMN] = "P0"
    dataframe.loc[p1_mask, SITE_PRIORITY_COLUMN] = "P1"

    # Requested formula mein P2 condition nahi hai.
    p2_mask = pd.Series(False, index=dataframe.index, dtype=bool)

    # --------------------------------------------------------
    # TOTAL CELL UNMAPPED VALUES BLANK
    # --------------------------------------------------------

    dataframe[
        TOTAL_CELL_COLUMN
    ] = (
        dataframe[
            TOTAL_CELL_COLUMN
        ]
        .where(
            dataframe[
                TOTAL_CELL_COLUMN
            ].notna(),
            ""
        )
    )
    
    
    # --------------------------------------------------------
    # TOTAL CELL UNMAPPED VALUES BLANK
    # --------------------------------------------------------

    dataframe[TOTAL_CELL_COLUMN] = (
        dataframe[TOTAL_CELL_COLUMN]
        .where(
            dataframe[TOTAL_CELL_COLUMN].notna(),
            ""
        )
    )

    # --------------------------------------------------------
    # STATUS CALCULATION
    # P0 / P1 / P2 = Open
    # Blank / Other = Closed
    # --------------------------------------------------------

    dataframe[STATUS_COLUMN] = (
        dataframe[SITE_PRIORITY_COLUMN]
        .fillna("")
        .astype(str)
        .str.strip()
        .isin(["P0", "P1", "P2"])
        .map({
            True: "Open",
            False: "Closed"
        })
    )

    # --------------------------------------------------------
    # AGING LOGIC - 30 DATE HEADERS COMPLETE HONE KE BAAD
    # --------------------------------------------------------

    if rolling_30_date_count >= ROLLING_DAYS:

        current_aging_date = current_file_date.strftime("%d-%m-%Y")

        previous_aging_date = (
            dataframe[AGING_DATE_COLUMN]
            .fillna("")
            .astype(str)
            .str.strip()
            .replace({"nan": "", "NaN": "", "0": "", "0.0": ""})
        )

        open_mask = (
            dataframe[SITE_PRIORITY_COLUMN]
            .fillna("")
            .astype(str)
            .str.strip()
            .isin(["P0", "P1", "P2"])
        )

        # Day 30 par pehli date lagegi. Day 31 onward purani date preserve rahegi.
        new_open_cycle_mask = open_mask & previous_aging_date.eq("")
        dataframe[AGING_DATE_COLUMN] = previous_aging_date
        dataframe.loc[new_open_cycle_mask, AGING_DATE_COLUMN] = current_aging_date

        # Particular site Closed hone par Aging Date blank hogi.
        dataframe.loc[~open_mask, AGING_DATE_COLUMN] = ""

        # Aging Days = TODAY() - Aging Date
        aging_date_dt = pd.to_datetime(
            dataframe[AGING_DATE_COLUMN],
            format="%d-%m-%Y",
            errors="coerce"
        )
        aging_days = (
            pd.Timestamp.today().normalize() - aging_date_dt
        ).dt.days
        dataframe[AGING_DAYS_COLUMN] = aging_days.where(
            aging_date_dt.notna(),
            ""
        )

        # Aging Bucket
        aging_days_numeric = pd.to_numeric(
            dataframe[AGING_DAYS_COLUMN],
            errors="coerce"
        )
        dataframe[AGING_BUCKET_COLUMN] = ""
        dataframe.loc[aging_days_numeric.notna() & aging_days_numeric.le(10), AGING_BUCKET_COLUMN] = "0-10 Days"
        dataframe.loc[aging_days_numeric.gt(10) & aging_days_numeric.le(20), AGING_BUCKET_COLUMN] = "11-20 Days"
        dataframe.loc[aging_days_numeric.gt(20) & aging_days_numeric.le(30), AGING_BUCKET_COLUMN] = "21-30 Days"
        dataframe.loc[aging_days_numeric.gt(30) & aging_days_numeric.le(60), AGING_BUCKET_COLUMN] = "30-60 Days"
        dataframe.loc[aging_days_numeric.gt(60) & aging_days_numeric.le(90), AGING_BUCKET_COLUMN] = "60-90 Days"
        dataframe.loc[aging_days_numeric.gt(90), AGING_BUCKET_COLUMN] = ">90 Days"

    else:
        # Day 1 se Day 29 tak Aging fields blank rahenge.
        dataframe[AGING_DATE_COLUMN] = ""
        dataframe[AGING_DAYS_COLUMN] = ""
        dataframe[AGING_BUCKET_COLUMN] = ""

    # --------------------------------------------------------
    # FINAL COLUMN ORDER
    # --------------------------------------------------------

    final_column_order = (
        FIXED_OUTPUT_COLUMNS
        + latest_30_date_columns
        + ADDITIONAL_COLUMNS
    )

    dataframe = dataframe[
        final_column_order
    ]

 
    # --------------------------------------------------------
    # FINAL SUMMARY
    # --------------------------------------------------------

    print(
        "\nFinal Calculation Summary"
    )

    print(
        "-" * 60
    )

    print(
        f"Rolling 30-Days date count: "
        f"{rolling_30_date_count}"
    )

    if latest_30_date_columns:

        print(
            "Rolling 30-Days range:",
            latest_30_date_columns[0],
            "to",
            latest_30_date_columns[-1]
        )

    print(
        f"Rolling last 7-Days date count: "
        f"{rolling_7_date_count}"
    )

    if latest_7_date_columns:

        print(
            "Rolling last 7-Days range:",
            latest_7_date_columns[0],
            "to",
            latest_7_date_columns[-1]
        )

    print(
        f"Valid Rolling 30-Days RNA rows: "
        f"{int(valid_30_rna_mask.sum()):,}"
    )

    print(
        f"Valid Rolling last 7-Days RNA rows: "
        f"{int(valid_7_rna_mask.sum()):,}"
    )

    print(
        f"P0 Sites: "
        f"{int(p0_mask.sum()):,}"
    )

    print(
        f"P1 Sites: "
        f"{int(p1_mask.sum()):,}"
    )

    print(
        f"P2 Sites: "
        f"{int(p2_mask.sum()):,}"
    )

    blank_priority_count = int(
        dataframe[
            SITE_PRIORITY_COLUMN
        ]
        .eq("")
        .sum()
    )

    print(
        f"Blank Priority Sites: "
        f"{blank_priority_count:,}"
    )

    print(
        f"Final calculation time: "
        f"{time.perf_counter() - calculation_start_time:.2f} "
        "seconds"
    )

    return dataframe


# ============================================================
# 32. SAVE AND VERIFY OUTPUT
# ============================================================

def save_final_output(
    dataframe,
    current_file_date
):

    save_start_time = (
        time.perf_counter()
    )

    os.makedirs(
        OUTPUT_FOLDER,
        exist_ok=True
    )

    output_file_name = (
        f"{OUTPUT_FILE_PREFIX}"
        f"{current_file_date.strftime('%d-%m-%Y')}"
        ".csv"
    )

    output_file_path = os.path.join(
        OUTPUT_FOLDER,
        output_file_name
    )

    temporary_output_path = (
        output_file_path
        + ".tmp"
    )

    print(
        "\nOutput save ho rahi hai:"
    )

    print(
        output_file_path
    )

    try:

        dataframe.to_csv(
            temporary_output_path,
            index=False,
            encoding="utf-8-sig"
        )

        if not os.path.isfile(
            temporary_output_path
        ):

            raise FileNotFoundError(
                "Temporary output save nahi hui."
            )

        temporary_file_size = os.path.getsize(
            temporary_output_path
        )

        if temporary_file_size <= 0:

            raise ValueError(
                "Temporary output blank save hui."
            )

        os.replace(
            temporary_output_path,
            output_file_path
        )

    except PermissionError as error:

        if os.path.isfile(
            temporary_output_path
        ):

            try:

                os.remove(
                    temporary_output_path
                )

            except OSError:

                pass

        raise PermissionError(
            "Output file Excel mein open ho sakti hai.\n"
            "Output file close karke automation dobara run karo.\n"
            f"{output_file_path}"
        ) from error

    if not os.path.isfile(
        output_file_path
    ):

        raise FileNotFoundError(
            f"Output save nahi hui:\n"
            f"{output_file_path}"
        )

    output_file_size = os.path.getsize(
        output_file_path
    )

    if output_file_size <= 0:

        raise ValueError(
            f"Output blank save hui:\n"
            f"{output_file_path}"
        )

    print(
        "\nOutput successfully saved and verified."
    )

    print(
        f"Output rows: "
        f"{len(dataframe):,}"
    )

    print(
        f"Output columns: "
        f"{len(dataframe.columns):,}"
    )

    print(
        f"Output size: "
        f"{output_file_size:,} bytes"
    )

    print(
        f"Save time: "
        f"{time.perf_counter() - save_start_time:.2f} "
        "seconds"
    )

    print(
        f"Output path:\n"
        f"{output_file_path}"
    )

    return output_file_path


# ============================================================
# 33. PROCESS ONE NGOR INPUT FILE
# ============================================================

def process_one_input_file(
    input_file_information,
    site_mapping_dataframe,
    total_cell_mapping
):

    file_process_start_time = (
        time.perf_counter()
    )

    input_file_path = (
        input_file_information[
            "file_path"
        ]
    )

    current_file_date = (
        input_file_information[
            "file_date"
        ]
    )

    current_date_header = (
        current_file_date.strftime(
            "%d-%b-%y"
        )
    )

    print(
        "\n" + "=" * 70
    )

    print(
        "Processing date:",
        current_file_date.strftime(
            "%d-%m-%Y"
        )
    )

    print(
        "New date header:",
        current_date_header
    )

    print(
        "=" * 70
    )

    # Step 1: NGOR input read
    input_dataframe = read_input_file(
        input_file_path
    )

    # Step 2: Required columns validation
    validate_input_columns(
        input_dataframe,
        input_file_path
    )

    # Step 3: Current Physical ID summary
    current_summary = prepare_current_data(
        input_dataframe,
        current_file_date
    )

    del input_dataframe

    # Step 4: Previous saved output
    previous_output_file = (
        find_previous_output_file(
            current_file_date
        )
    )

    # Step 5: First-run or incremental processing
    if previous_output_file is None:

        final_report = (
            create_first_run_report(
                current_summary,
                current_date_header
            )
        )

    else:

        previous_output = (
            read_previous_output(
                previous_output_file
            )
        )

        final_report = (
            update_previous_report(
                previous_output,
                current_summary,
                current_date_header
            )
        )

        del previous_output

    del current_summary

    # Step 6: Latest 30 date columns retain
    final_report = arrange_output_columns(
        final_report
    )

    # Step 7: Date columns numeric
    final_report = format_duration_columns(
        final_report
    )

    # Step 8: Final calculations
    # Site Priority isi function mein sabse last mein apply hogi
    final_report = add_final_calculation_columns(
        final_report,
        site_mapping_dataframe,
        total_cell_mapping,
        current_file_date
    )

    # Step 9: Save and verify
    output_file_path = save_final_output(
        final_report,
        current_file_date
    )

    print(
        f"\nCurrent date total process time: "
        f"{time.perf_counter() - file_process_start_time:.2f} "
        "seconds"
    )

    return output_file_path


# ============================================================
# 34. MAIN FUNCTION
# ============================================================

def main():

    complete_process_start_time = (
        time.perf_counter()
    )

    print(
        "=" * 70
    )

    print(
        "One Outage First-9 Rolling Automation Started"
    )

    print(
        "=" * 70
    )

    # SDB mapping preparation sirf ek baar
    site_mapping_dataframe = (
        create_sdb_site_mapping()
    )

    # Total Cell mapping preparation sirf ek baar
    total_cell_mapping = (
        create_total_cell_mapping()
    )

    selected_files, processing_mode = (
        select_input_files()
    )

    total_selected_files = len(
        selected_files
    )

    latest_output_file = None

    # Historical mode:
    # Har date save aur verify hone ke baad next date chalegi.
    # Next date pichhli saved output read karegi.
    for file_number, file_information in enumerate(
        selected_files,
        start=1
    ):

        print(
            f"\nProcessing file "
            f"{file_number} of "
            f"{total_selected_files}"
        )

        latest_output_file = (
            process_one_input_file(
                file_information,
                site_mapping_dataframe,
                total_cell_mapping
            )
        )

        print(
            f"\nFile {file_number} successfully "
            "processed, saved and verified."
        )

    total_seconds = (
        time.perf_counter()
        - complete_process_start_time
    )

    print(
        "\n" + "=" * 70
    )

    print(
        "Automation Completed Successfully"
    )

    print(
        "=" * 70
    )

    print(
        f"Processing mode: "
        f"{processing_mode}"
    )

    print(
        f"Files processed: "
        f"{total_selected_files:,}"
    )

    print(
        f"Total processing time: "
        f"{total_seconds:.2f} seconds"
    )

    print(
        f"Latest output:\n"
        f"{latest_output_file}"
    )


# ============================================================
# 35. RUN AUTOMATION
# ============================================================

if __name__ == "__main__":

    try:

        main()

    except Exception:

        print(
            "\n" + "=" * 70
        )

        print(
            "AUTOMATION FAILED"
        )

        print(
            "=" * 70
        )

        traceback.print_exc()

        print(
            "\nImportant checks:"
            "\n1. NGOR file name DD-MM-YYYY format mein ho."
            "\n2. Excel input mein One_Outage sheet available ho."
            "\n3. Required NGOR columns exact hon."
            "\n4. SDB required columns exact hon."
            "\n5. Physical_Site_Cell_Count.csv available ho."
            "\n6. PHYSICAL_SITE_ID column exact ho."
            "\n7. TOTAL_MAX_Count column exact ho."
            "\n8. Output CSV Excel mein open na ho."
            "\n9. Historical mode mein START_DATE aur "
            "END_DATE dono enter karo."
            "\n10. Daily mode mein START_DATE aur END_DATE "
            "dono None rakho."
            "\n11. D drive aur sabhi folder paths accessible hon."
        )

        input(
            "\nPress Enter to close..."
        )
