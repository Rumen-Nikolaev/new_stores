import hashlib
import json
import os
import re
import tempfile
from datetime import datetime
from pathlib import Path

import pandas as pd

DOWNLOADS_FOLDER = Path(r"C:\Users\niru4002\Downloads")
BASE_FOLDER = Path(r"C:\Users\niru4002\Documents\Turkey\New Stores\December - 2026")
OUTPUT_STEM = "792_STORE ADDRESS_FS"
EXCEL_PATTERN = re.compile(r"^New Store MOD2_1460 (\d+)\.xlsx$", re.IGNORECASE)
# Old _1 means the second file; new _v2 also means the second file.
CSV_PATTERN = re.compile(r"^792_STORE ADDRESS_FS(?:_(?:v(\d+)|(\d+)))?\.csv$", re.IGNORECASE)
ID_PATTERN = re.compile(r"^28W0MT(\d+)$", re.IGNORECASE)

MAPPING = {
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
    "Alcohol_Lic": "Alcohol_Lic",
}
DESTINATION_COLUMNS = [
    "CITY", "STORE_ADDRESS", "STORE_NAME", "SMS_ID", "STORE_SERVICE",
    "COUNTRY_ID", "PROVINCE", "LATITUDE", "LONGITUDE", "DA_STORE_TYPE",
    "DA_COMMENT", "RI_SENT", "TIER", "TYPE_ID", "IS_CHAIN", "Tobacco_Lic",
    "Alcohol_Lic", "STORE_TYPE", "TRADE_TYPE", "URBANITY", "REGION", "RMS_STATUS",
]
FIXED_VALUES = {
    "STORE_SERVICE": "1", "COUNTRY_ID": "792", "RI_SENT": "0",
    "IS_CHAIN": "1", "TRADE_TYPE": "TT", "URBANITY": "", "REGION": "",
    "RMS_STATUS": "",
}


def file_hash(path):
    sha = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            sha.update(chunk)
    return sha.hexdigest()


def download_date(path):
    """Use file creation date on Windows; modification date if unavailable."""
    stat = path.stat()
    timestamp = getattr(stat, "st_birthtime", None)
    if timestamp is None:
        timestamp = stat.st_ctime if os.name == "nt" else stat.st_mtime
    return datetime.fromtimestamp(timestamp).date()


def find_checkpoints(base_folder, today):
    checkpoints = []
    for folder in base_folder.iterdir():
        if not folder.is_dir():
            continue
        try:
            folder_date = datetime.strptime(folder.name, "%m-%d-%Y").date()
        except ValueError:
            continue
        if folder_date > today:
            continue
        for path in folder.iterdir():
            if not path.is_file():
                continue
            match = CSV_PATTERN.fullmatch(path.name)
            if not match:
                continue
            if match.group(1):
                version = int(match.group(1))
            elif match.group(2):
                version = int(match.group(2)) + 1
            else:
                version = 1
            checkpoints.append((folder_date, version, path))
    return sorted(checkpoints, key=lambda x: (x[0], x[1], x[2].name))


def read_checkpoint_ids(checkpoints):
    highest_number = None
    number_width = 4
    used_ids = set()
    for _, _, path in checkpoints:
        previous_df = pd.read_csv(path, dtype=str, keep_default_na=False,
                                  encoding="utf-8-sig")
        previous_df.columns = previous_df.columns.str.strip()
        if "SMS_ID" not in previous_df.columns:
            raise ValueError(f"SMS_ID missing in {path}")
        for value in previous_df["SMS_ID"]:
            sms_id = str(value).strip().upper()
            if sms_id:
                used_ids.add(sms_id)
            match = ID_PATTERN.fullmatch(sms_id)
            if match:
                number_text = match.group(1)
                number = int(number_text)
                if highest_number is None or number > highest_number:
                    highest_number = number
                    number_width = len(number_text)
    if highest_number is None:
        raise ValueError("No valid 28W0MT SMS_ID found in previous CSV files.")
    return highest_number, number_width, used_ids


def next_output_path(output_folder, checkpoints, today):
    versions = [version for day, version, _ in checkpoints if day == today]
    version = max(versions, default=0) + 1
    while True:
        name = (f"{OUTPUT_STEM}.csv" if version == 1
                else f"{OUTPUT_STEM}_v{version}.csv")
        path = output_folder / name
        if not path.exists():
            return path
        version += 1


def read_source(source_file):
    df = pd.read_excel(source_file, dtype=str, engine="openpyxl",
                       keep_default_na=False)
    df.columns = df.columns.str.strip()
    if df.empty:
        raise ValueError(f"Source Excel contains no stores: {source_file.name}")
    if df.columns.duplicated().any():
        raise ValueError(f"Duplicate source headers: {source_file.name}")
    missing = [c for c in [*MAPPING, "SMS_ID"] if c not in df.columns]
    if missing:
        raise ValueError(f"Missing source columns in {source_file.name}: {missing}")
    ids = df["SMS_ID"].astype(str).str.strip()
    existing = [value.upper() for value in ids if value]
    if len(existing) != len(set(existing)):
        raise ValueError(f"Duplicate SMS_ID values in {source_file.name}")
    return df, ids, set(existing)


def save_history(history_file, history):
    temp_path = None
    try:
        with tempfile.NamedTemporaryFile(mode="w", encoding="utf-8",
                                         dir=history_file.parent, suffix=".tmp",
                                         delete=False) as f:
            temp_path = Path(f.name)
            json.dump(history, f, indent=4, ensure_ascii=False)
        os.replace(temp_path, history_file)
    finally:
        if temp_path is not None and temp_path.exists():
            temp_path.unlink()


def main(downloads_folder=DOWNLOADS_FOLDER, base_folder=BASE_FOLDER, today=None):
    today = today or datetime.now().date()
    output_folder = base_folder / today.strftime("%m-%d-%Y")
    history_file = base_folder / "processed_store_files.json"
    if history_file.exists():
        with history_file.open(encoding="utf-8") as f:
            history = json.load(f)
    else:
        history = {}

    # Process all unseen files downloaded today, lowest file number first.
    candidates = []
    for path in downloads_folder.iterdir():
        match = EXCEL_PATTERN.fullmatch(path.name)
        if path.is_file() and match and download_date(path) == today:
            candidates.append((int(match.group(1)), path))
    candidates.sort(key=lambda item: (item[0], item[1].name))

    pending = []
    seen_hashes = set(history)
    for _, path in candidates:
        digest = file_hash(path)
        if digest not in seen_hashes:
            pending.append((path, digest))
            seen_hashes.add(digest)
    if not pending:
        print("No new Excel files downloaded today to process.")
        return []
    print(f"New Excel files to process: {len(pending)}")

    # Reserve existing source IDs across this batch before allocating any new IDs.
    sources = []
    reserved_source_ids = set()
    for path, digest in pending:
        df, ids, existing = read_source(path)
        sources.append((path, digest, df, ids))
        reserved_source_ids.update(existing)

    checkpoints = find_checkpoints(base_folder, today)
    highest_number, number_width, used_ids = read_checkpoint_ids(checkpoints)
    output_folder.mkdir(parents=True, exist_ok=True)
    created = []

    for source_file, source_hash, df, ids in sources:
        print(f"\nProcessing: {source_file.name}")
        # Re-read checkpoints for every file, including CSVs just created today.
        checkpoints = find_checkpoints(base_folder, today)
        highest_number, number_width, used_ids = read_checkpoint_ids(checkpoints)
        print("Latest checkpoint CSV:", checkpoints[-1][2])
        print("Highest previous SMS_ID:", f"28W0MT{highest_number:0{number_width}d}")
        used_ids.update(reserved_source_ids)

        result = pd.DataFrame("", index=df.index, columns=DESTINATION_COLUMNS)
        for source, destination in MAPPING.items():
            result[destination] = df[source]
        result["DA_STORE_TYPE"] = df["Store Type"]
        for column, value in FIXED_VALUES.items():
            result[column] = value
        result["SMS_ID"] = ids

        # Keep nonblank source IDs; generate IDs only for blank rows.
        next_number = highest_number + 1
        generated_ids = []
        for index in result.index[result["SMS_ID"].eq("")]:
            while True:
                new_id = f"28W0MT{next_number:0{number_width}d}"
                next_number += 1
                if new_id.upper() not in used_ids:
                    break
            result.at[index, "SMS_ID"] = new_id
            used_ids.add(new_id.upper())
            generated_ids.append(new_id)

        candidate_path = next_output_path(output_folder, checkpoints, today)
        # Exclusive creation: never overwrite a CSV.
        with candidate_path.open("x", encoding="utf-8-sig", newline="") as f:
            result.to_csv(f, index=False)
        history[source_hash] = {
            "source_file": source_file.name,
            "output_file": str(candidate_path),
            "processed_at": datetime.now().isoformat(),
            "total_stores": len(result),
            "new_sms_ids": len(generated_ids),
        }
        save_history(history_file, history)
        created.append(candidate_path)
        print("Created CSV:", candidate_path)
        print("Total stores:", len(result))
        print("New SMS_ID values generated:", len(generated_ids))
        if generated_ids:
            print("First generated SMS_ID:", generated_ids[0])
            print("Last generated SMS_ID:", generated_ids[-1])

    print(f"\nPROCESS COMPLETED: {len(created)} CSV file(s) created.")
    return created


if __name__ == "__main__":
    try:
        main()
    except (OSError, ValueError) as exc:
        raise SystemExit(f"ERROR: {exc}") from exc
