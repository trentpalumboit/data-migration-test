"""
Contact data migration script.

Reads the provided contact data, applies the required transformations, and
writes a cleaned CSV.
Usage:
    python migrate_contacts.py [input_path] [output_path]

Defaults: input  = Migration_Interview_Data__Python_.xlsx
          output = contacts_cleaned.csv
"""

import datetime
import sys

import pandas as pd

# Maps initials to full names for the "Assigned" column. Blanks use the default below.
ASSIGNED_LEGEND = {
    "GM": "Gabe Michel",
    "AA": "Aaron Artsen",
    "BL": "Bond Liver",
    "IC": "Individual Contributor",
    "TM": "Tim Mint",
}
ASSIGNED_DEFAULT = "Gabe Michel"

# Name columns to proper-case.
NAME_COLUMNS = ["First Name", "Middle Name", "Last Name"]

# Spec calls this "Birthday" but the file header is "Date of Birth".
DATE_COLUMN = "Date of Birth"


def load_data(path):
    # The brief says CSV but the supplied file is .xlsx; read_csv is the fallback if a true CSV is passed.
    if str(path).lower().endswith((".xlsx", ".xls")):
        return pd.read_excel(path)
    return pd.read_csv(path)


def standardize_names(df):
    # title() also fixes ALL-CAPS ("MARTIN" -> "Martin") and leaves "J." alone.
    for col in NAME_COLUMNS:
        df[col] = df[col].str.title()
    return df


def reformat_dates(df):
    """
    Mixed column: some cells are "DD/MM/YYYY" text, some are real datetimes. The source was
    all DD/MM/YYYY text to begin with, but Excel auto-parsed the ambiguous ones (day <= 12)
    as US MM/DD when the file got saved. You can see it in the split: text cells all lead
    with 13-31, the datetimes all have a stored day of 12 or less. So for datetimes the
    stored month is the real day and the stored day is the real month, so swap them back.
    """
    def convert(value):
        if pd.isna(value):
            return ""
        if isinstance(value, (pd.Timestamp, datetime.datetime)):
            # Swap back: stored month = real day, stored day = real month.
            return f"{value.day:02d}/{value.month:02d}/{value.year}"
        # Text DD/MM/YYYY -> MM/DD/YYYY.
        day, month, year = str(value).strip().split("/")
        return f"{int(month):02d}/{int(day):02d}/{year}"

    df[DATE_COLUMN] = df[DATE_COLUMN].apply(convert)
    return df


def remap_assigned(df):
    def convert(value):
        # NaN or whitespace-only -> default owner.
        if pd.isna(value) or str(value).strip() == "":
            return ASSIGNED_DEFAULT
        return ASSIGNED_LEGEND.get(str(value).strip(), ASSIGNED_DEFAULT)

    df["Assigned"] = df["Assigned"].apply(convert)
    return df


def generate_ids(df):
    # Sequential 1..N: numeric, unique per row, deterministic (no random sampling).
    df["ID"] = range(1, len(df) + 1)
    return df


def main(input_path, output_path):
    df = load_data(input_path)

    # 1) Drop exact duplicate rows first, so IDs only get assigned to the surviving rows.
    df = df.drop_duplicates().reset_index(drop=True)

    # 2) Field transforms.
    df = standardize_names(df)
    df = reformat_dates(df)
    df = remap_assigned(df)

    # 3) IDs, after dedup.
    df = generate_ids(df)

    # 4) Prefix headers with "Contact: " (last, so the transforms above can use the original names).
    df.columns = [f"Contact: {col}" for col in df.columns]

    # 5) Write out. index=False drops the phantom index column.
    df.to_csv(output_path, index=False)
    print(f"Wrote {len(df)} rows to {output_path}")


if __name__ == "__main__":
    in_path = sys.argv[1] if len(sys.argv) > 1 else "Migration_Interview_Data__Python_.xlsx"
    out_path = sys.argv[2] if len(sys.argv) > 2 else "contacts_cleaned.csv"
    main(in_path, out_path)