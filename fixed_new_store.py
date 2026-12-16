
import pandas as pd
from pathlib import Path
from datetime import datetime
import re
import json
import hashlib
import os
import tempfile


# ==========================================
# STEP 1: MAIN FOLDERS
# ==========================================

downloads_folder = Path(
    r"C:\Users\niru4002\Downloads"
)

base_folder = Path(
    r"C:\Users\niru4002\Documents\Turkey\New Stores\December - 2026"
)

output_name = "792_STORE ADDRESS_FS.csv"

today = datetime.now().date()

today_folder_name = today.strftime("%m-%d-%Y")

output_folder = base_folder / today_folder_name

history_file = base_folder / "processed_store_files.json"


# ==========================================
# STEP 2: FIND LATEST NEW STORE EXCEL
# ==========================================

print("\nSearching Downloads for New Store files...")

excel_pattern = re.compile(
    r"^New Store MOD2_1460 (\d+)\.xlsx$",
    re.IGNORECASE
)

excel_files = []

for file in downloads_folder.iterdir():

    if not file.is_file():
        continue

    match = excel_pattern.fullmatch(file.name)

    if match:

        excel_files.append(
            (int(match.group(1)), file)
        )

if not excel_files:

    raise SystemExit(
        "ERROR: No New Store Excel files found."
    )

# Sort from latest version to oldest

excel_files.sort(
    key=lambda item: item[0],
    reverse=True
)


# ==========================================
# STEP 3: READ PROCESSING HISTORY
# ==========================================

if history_file.exists():

    with open(
        history_file,
        "r",
        encoding="utf-8"
    ) as f:

        history = json.load(f)

else:

    history = {}


def file_hash(file_path):

    sha = hashlib.sha256()

    with open(file_path, "rb") as f:

        for chunk in iter(
            lambda: f.read(1024 * 1024),
            b""
        ):

            sha.update(chunk)

    return sha.hexdigest()


source_file = None
source_hash = None

for number, file in excel_files:

    current_hash = file_hash(file)

    if current_hash not in history:

        source_file = file
        source_hash = current_hash

        break

if source_file is None:

    raise SystemExit(
        "No new Excel files to process. "
        "All files have already been processed."
    )

print("Selected Excel:", source_file.name)


# ==========================================
# STEP 4: FIND PREVIOUS STORE ADDRESS CSV
# ==========================================

print("\nSearching previous CSV files...")

csv_pattern = re.compile(
    r"^792_STORE ADDRESS_FS(?:_(v?)(\d+))?\.csv$",
    re.IGNORECASE
)

checkpoint_files = []

for folder in base_folder.iterdir():

    if not folder.is_dir():
        continue

    try:

        folder_date = datetime.strptime(
            folder.name,
            "%m-%d-%Y"
        ).date()

    except ValueError:

        continue

    if folder_date > today:

        continue

    for file in folder.iterdir():

        if not file.is_file():
            continue

        match = csv_pattern.fullmatch(file.name)

        if match:

            if match.group(2) is None:

                version = 1

            elif match.group(1).lower() == "v":

                version = int(match.group(2))

            else:

                # Support old versions such as _1.csv

                version = int(match.group(2)) + 1

            checkpoint_files.append(
                (folder_date, version, file)
            )

checkpoint_files.sort(
    key=lambda item: (item[0], item[1])
)

if not checkpoint_files:

    raise SystemExit(
        "ERROR: No previous STORE ADDRESS CSV files found."
    )

checkpoint_file = checkpoint_files[-1][2]

print(
    "Latest checkpoint CSV:",
    checkpoint_file
)


# ==========================================
# STEP 5: READ SOURCE EXCEL
# ==========================================

print("\nReading source Excel...")

df = pd.read_excel(
    source_file,
    dtype=str,
    engine="openpyxl",
    keep_default_na=False
)

df.columns = df.columns.str.strip()

if df.columns.duplicated().any():

    raise SystemExit(
        "ERROR: Duplicate source headers found."
    )


# ==========================================
# STEP 6: COLUMN MAPPING
# ==========================================

mapping = {

    "Cıty": "CITY",

    "DIGER ADRES": "STORE_ADDRESS",

    "STORE_NAME": "STORE_NAME",

    "Province": "PROVINCE",

    "LATITUDE": "LATITUDE",

    "LONGITUDE": "LONGITUDE",

    "Store Type": "STORE_TYPE",

    "Acıklama": "DA_COMMENT",

    "TIER": "TIER",

    "ShopType": "TYPE_ID",

    "Tobocca_Lic": "Tobacco_Lic",

    "Alcohol_Lic": "Alcohol_Lic"

}


destination_columns = [

    "CITY",
    "STORE_ADDRESS",
    "STORE_NAME",
    "SMS_ID",
    "STORE_SERVICE",
    "COUNTRY_ID",
    "PROVINCE",
    "LATITUDE",
    "LONGITUDE",
    "DA_STORE_TYPE",
    "DA_COMMENT",
    "RI_SENT",
    "TIER",
    "TYPE_ID",
    "IS_CHAIN",
    "Tobacco_Lic",
    "Alcohol_Lic",
    "STORE_TYPE",
    "TRADE_TYPE",
    "URBANITY",
    "REGION",
    "RMS_STATUS"

]


required_columns = list(mapping.keys()) + ["SMS_ID"]

missing_columns = [

    column

    for column in required_columns

    if column not in df.columns

]

if missing_columns:

    raise SystemExit(
        "ERROR: Missing source columns:\n"
        + "\n".join(missing_columns)
    )


# ==========================================
# STEP 7: COUNT STORES AUTOMATICALLY
# ==========================================

# Remove completely empty store rows

df = df.loc[
    df["STORE_NAME"].str.strip().ne("") |
    df["DIGER ADRES"].str.strip().ne("")
].reset_index(drop=True)

if df.empty:

    raise SystemExit(
        "ERROR: Source Excel contains no stores."
    )

total_stores = len(df)

print("Total source stores:", total_stores)


# ==========================================
# STEP 8: CREATE DESTINATION DATA
# ==========================================

result = pd.DataFrame(
    "",
    index=df.index,
    columns=destination_columns
)

print("\nTransferring store information...")

for source, destination in mapping.items():

    result[destination] = df[source]

    print(f"OK: {source} -> {destination}")

result["DA_STORE_TYPE"] = df["Store Type"]


# ==========================================
# STEP 9: FIXED VALUES
# ==========================================

result["STORE_SERVICE"] = "1"

result["COUNTRY_ID"] = "792"

result["RI_SENT"] = "0"

result["IS_CHAIN"] = "1"

result["TRADE_TYPE"] = "TT"

result["URBANITY"] = ""

result["REGION"] = ""

result["RMS_STATUS"] = ""


# ==========================================
# STEP 10: FIND HIGHEST PREVIOUS SMS_ID
# ==========================================

print("\nChecking previous SMS_ID values...")

id_pattern = re.compile(
    r"^28W0MT(\d+)$",
    re.IGNORECASE
)

highest_number = None

number_width = 4

used_ids = set()

# Read all existing CSV files,
# including today's original CSV, v2, v3, etc.

for folder_date, version, csv_file in checkpoint_files:

    print("Checking:", csv_file.name)

    previous_df = pd.read_csv(
        csv_file,
        sep=",",
        dtype=str,
        keep_default_na=False,
        encoding="utf-8-sig"
    )

    previous_df.columns = (
        previous_df.columns.str.strip()
    )

    if "SMS_ID" not in previous_df.columns:

        raise SystemExit(
            f"ERROR: SMS_ID missing in {csv_file}"
        )

    for sms_id in previous_df["SMS_ID"]:

        sms_id = str(sms_id).strip()

        if sms_id:

            used_ids.add(sms_id.upper())

        match = id_pattern.fullmatch(sms_id)

        if match:

            number_text = match.group(1)

            number = int(number_text)

            if (
                highest_number is None
                or number > highest_number
            ):

                highest_number = number

                number_width = len(number_text)


if highest_number is None:

    raise SystemExit(
        "ERROR: No valid 28W0MT SMS_ID "
        "found in previous CSV files."
    )


previous_highest_id = (
    "28W0MT"
    + str(highest_number).zfill(number_width)
)

print(
    "Highest previous SMS_ID:",
    previous_highest_id
)


# ==========================================
# STEP 11: GENERATE NEW SMS_ID VALUES
# ==========================================

print("\nGenerating SMS_ID values...")

result["SMS_ID"] = (
    df["SMS_ID"].astype(str).str.strip()
)

# Keep existing SMS_ID values.
# Generate new ones only for blank rows.

blank_mask = result["SMS_ID"].eq("")

new_id_count = 0

first_generated_id = None

last_generated_id = None


existing_source_ids = [

    sms_id.upper()

    for sms_id in result["SMS_ID"]

    if sms_id

]


# Prevent duplicate SMS_ID values
# inside the source Excel file

if len(existing_source_ids) != len(
    set(existing_source_ids)
):

    raise SystemExit(
        "ERROR: Duplicate SMS_ID values in source Excel."
    )


used_ids.update(existing_source_ids)

next_number = highest_number + 1


for index in result.index[blank_mask]:

    while True:

        new_sms_id = (
            "28W0MT"
            + str(next_number).zfill(number_width)
        )

        next_number += 1

        if new_sms_id.upper() not in used_ids:

            break

    result.at[index, "SMS_ID"] = new_sms_id

    used_ids.add(new_sms_id.upper())

    new_id_count += 1

    if first_generated_id is None:

        first_generated_id = new_sms_id

    last_generated_id = new_sms_id


print("Total stores:", total_stores)

print(
    "Existing SMS_ID values:",
    total_stores - new_id_count
)

print(
    "New SMS_ID values generated:",
    new_id_count
)

if new_id_count > 0:

    print(
        "First generated SMS_ID:",
        first_generated_id
    )

    print(
        "Last generated SMS_ID:",
        last_generated_id
    )


# ==========================================
# STEP 12: CREATE OR REUSE TODAY'S FOLDER
# ==========================================

if output_folder.exists():

    print(
        "\nToday's folder already exists:",
        output_folder
    )

else:

    output_folder.mkdir(
        parents=True,
        exist_ok=True
    )

    print(
        "\nToday's folder created:",
        output_folder
    )


# ==========================================
# STEP 13: FIND NEXT CSV VERSION
# ==========================================

print("\nChecking existing CSV versions...")

version = 1

for file in output_folder.iterdir():

    if not file.is_file():

        continue

    match = csv_pattern.fullmatch(file.name)

    if match:

        if match.group(2) is None:

            existing_version = 1

        elif match.group(1).lower() == "v":

            existing_version = int(match.group(2))

        else:

            existing_version = int(match.group(2)) + 1

        version = max(
            version,
            existing_version + 1
        )


# First file: original name
# Second file: _v2
# Third file: _v3
# Fourth file: _v4
# Continue automatically


if version == 1:

    candidate_name = output_name

else:

    candidate_name = (
        f"792_STORE ADDRESS_FS_v{version}.csv"
    )


candidate_path = output_folder / candidate_name

print("New CSV version:", candidate_name)


# ==========================================
# STEP 14: SAVE CSV COMMA DELIMITED
# ==========================================

print("\nSaving CSV comma-delimited file...")

try:

    result.to_csv(
        candidate_path,
        sep=",",
        index=False,
        encoding="utf-8-sig",
        mode="x"
    )

except FileExistsError:

    raise SystemExit(
        "ERROR: Output file already exists. "
        "No file was overwritten."
    )

print("CSV created successfully!")

print("File:", candidate_path)


# ==========================================
# STEP 15: UPDATE PROCESSING HISTORY
# ==========================================

history[source_hash] = {

    "source_file": source_file.name,

    "output_file": str(candidate_path),

    "processed_at": datetime.now().isoformat(),

    "total_stores": total_stores,

    "new_sms_ids": new_id_count

}


temp_path = None

try:

    with tempfile.NamedTemporaryFile(

        mode="w",

        encoding="utf-8",

        dir=base_folder,

        suffix=".tmp",

        delete=False

    ) as temp_file:

        temp_path = Path(temp_file.name)

        json.dump(

            history,

            temp_file,

            indent=4,

            ensure_ascii=False

        )

    os.replace(
        temp_path,
        history_file
    )

except Exception as e:

    if temp_path and temp_path.exists():

        temp_path.unlink()

    raise SystemExit(
        f"ERROR: Could not update processing history: {e}"
    )

print("Processing history updated.")


# ==========================================
# STEP 16: FINAL SUMMARY
# ==========================================

print("\n==========================================")
print("PROCESS COMPLETED SUCCESSFULLY")
print("==========================================")

print("Source Excel:", source_file.name)

print("Created CSV:", candidate_name)

print("CSV format: Comma delimited")

print("CSV version:", version)

print("Total stores:", total_stores)

print("New SMS_ID values:", new_id_count)

print("Previous highest SMS_ID:", previous_highest_id)

if new_id_count > 0:

    print("First new SMS_ID:", first_generated_id)

    print("Last new SMS_ID:", last_generated_id)

print("Output folder:", output_folder)

print("==========================================")
