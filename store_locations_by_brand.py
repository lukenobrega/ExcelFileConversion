"""
Store Locations by Brand: Excel template automation

Converts a ~135,000-row retail-account CSV export into a supplier-ready Excel
workbook that follows a fixed template, with one worksheet tab per brand.

What it does:
  1. Reads the source CSV and checks that the required columns exist.
  2. Removes duplicate Brand + VIPId rows (one row per store per brand).
  3. Maps the source fields onto the 13 template columns (store name,
     address, city, state, postal code, and fixed values such as country).
  4. Copies the template's formatting into a new tab for each brand,
     writes that brand's stores, then freezes the header row and adds filters.
  5. Saves the finished workbook and prints a summary of rows per brand.

Inputs (not included in this repository; confidential company data):
  - BFNDDA.CSV                            source data export
  - StoreLocations_Template_Client.xlsx   template with the required headers

Written to run in Google Colab (it prompts for file uploads and downloads the
result). It also runs locally if both input files are in the working folder.

Author: Luke Nobrega
"""

from pathlib import Path
import re

import pandas as pd
from openpyxl import load_workbook

try:
    from google.colab import files  # Colab only: file upload/download dialogs
except ImportError:
    files = None


# 1. FILE NAMES
DATA_FILE = Path("BFNDDA.CSV")
TEMPLATE_FILE = Path("StoreLocations_Template_Client.xlsx")
OUTPUT_FILE = Path("StoreLocations_By_Brand.xlsx")
TEMPLATE_SHEET_NAME = "StoreLocations_Template"

if (not DATA_FILE.exists() or not TEMPLATE_FILE.exists()) and files is not None:
    print("Upload BFNDDA.CSV and StoreLocations_Template_Client.xlsx")
    files.upload()

if not DATA_FILE.exists():
    raise FileNotFoundError(f"Could not find {DATA_FILE.name}")
if not TEMPLATE_FILE.exists():
    raise FileNotFoundError(f"Could not find {TEMPLATE_FILE.name}")

EXPECTED_TEMPLATE_COLUMNS = [
    "StoreName",
    "LocationType",
    "LocationId",
    "Location",
    "LocationName",
    "AddressLine1",
    "StateOrProvince",
    "PostCode",
    "CityOrTown",
    "IsClickAndCollectLocation",
    "IsPublicLocation",
    "CountryISOCode",
    "StoreWebsite",
]

REQUIRED_SOURCE_COLUMNS = [
    "BrandDescription",
    "VIPId",
    "DBAName",
    "StreetNumber",
    "StreetName",
    "City",
    "State",
    "Zip+4",
]


def clean_text(series: pd.Series) -> pd.Series:
    """Return trimmed text while preserving blank values as blank strings."""
    return series.fillna("").astype(str).str.strip()


def safe_sheet_name(name: str, used_names: set[str]) -> str:
    """Create a valid, unique Excel worksheet name of at most 31 characters."""
    cleaned = re.sub(r'[\\/*?:\[\]]', "-", str(name)).strip()
    cleaned = cleaned or "UNNAMED BRAND"
    base = cleaned[:31]
    candidate = base
    counter = 2

    while candidate.casefold() in used_names:
        suffix = f" ({counter})"
        candidate = f"{base[:31 - len(suffix)]}{suffix}"
        counter += 1

    used_names.add(candidate.casefold())
    return candidate


# 2. READ AND VALIDATE CSV

print("Reading source CSV...")
df = pd.read_csv(
    DATA_FILE,
    dtype=str,
    keep_default_na=False,
    low_memory=False,
)

missing_source_columns = [
    column for column in REQUIRED_SOURCE_COLUMNS if column not in df.columns
]
if missing_source_columns:
    raise ValueError(
        "The CSV is missing required columns: "
        + ", ".join(missing_source_columns)
    )

for column in REQUIRED_SOURCE_COLUMNS:
    df[column] = clean_text(df[column])

# Upper-case keys so matching ignores capitalization differences
df["_BrandKey"] = df["BrandDescription"].str.upper()
df["_VIPKey"] = df["VIPId"]

df["_DBAKey"] = df["DBAName"].str.upper()
df["_CityKey"] = df["City"].str.upper()

# LocationName rule: if a store name (DBA) appears in more than one city,
# add the city to the name so each location is distinguishable.
city_count_by_dba = df.groupby("_DBAKey", dropna=False)["_CityKey"].nunique()
df["_HasMultipleCities"] = df["_DBAKey"].map(city_count_by_dba).gt(1)

# Keep one row for each Brand + VIPId combination
source_row_count = len(df)
deduped = df.drop_duplicates(
    subset=["_BrandKey", "_VIPKey"],
    keep="first",
).copy()
removed_duplicate_count = source_row_count - len(deduped)

# 3. MAP SOURCE COLUMNS TO THE TEMPLATE COLUMNS
deduped["StoreName"] = deduped["DBAName"]
deduped["LocationType"] = "Store"
# Store numeric-looking IDs as actual numbers so Excel does not display
# the "Number Stored as Text" warning.
deduped["LocationId"] = deduped["VIPId"].astype(int)
deduped["Location"] = deduped["City"]

deduped["LocationName"] = deduped["DBAName"].where(
    ~deduped["_HasMultipleCities"],
    deduped["DBAName"] + " - " + deduped["City"],
)

deduped["AddressLine1"] = (
    deduped["StreetNumber"] + " " + deduped["StreetName"]
).str.strip()

deduped["StateOrProvince"] = deduped["State"]
# Keep postal codes exactly as they appear in the CSV, including leading zeroes.
deduped["PostCode"] = deduped["Zip+4"].astype(str)
deduped["CityOrTown"] = deduped["City"]
deduped["IsClickAndCollectLocation"] = False
deduped["IsPublicLocation"] = True
deduped["CountryISOCode"] = "US"
deduped["StoreWebsite"] = None


# 4. LOAD THE TEMPLATE AND CREATE ONE WORKSHEET TAB PER BRAND
print("Loading template workbook...")
workbook = load_workbook(TEMPLATE_FILE)

if TEMPLATE_SHEET_NAME in workbook.sheetnames:
    template_ws = workbook[TEMPLATE_SHEET_NAME]
else:
    template_ws = workbook[workbook.sheetnames[0]]
    print(
        f"Template sheet '{TEMPLATE_SHEET_NAME}' was not found; "
        f"using '{template_ws.title}' instead."
    )

template_columns = [
    template_ws.cell(row=1, column=column_number).value
    for column_number in range(1, template_ws.max_column + 1)
]

if template_columns != EXPECTED_TEMPLATE_COLUMNS:
    raise ValueError(
        "The template headers do not match the expected layout.\n"
        f"Found:    {template_columns}\n"
        f"Expected: {EXPECTED_TEMPLATE_COLUMNS}"
    )

# Remove blank/unrelated worksheets, keeping only the template tab
# long enough to copy its formatting for every brand tab.
for worksheet in list(workbook.worksheets):
    if worksheet != template_ws:
        workbook.remove(worksheet)

used_sheet_names: set[str] = set()
brand_summary = []

for brand_name in sorted(deduped["_BrandKey"].unique()):
    brand_mask = deduped["_BrandKey"].eq(brand_name)

    brand_rows = deduped.loc[
        brand_mask,
        EXPECTED_TEMPLATE_COLUMNS,
    ]

    tab_name = safe_sheet_name(brand_name, used_sheet_names)

    # Copy the template worksheet to preserve headers and column widths.
    ws = workbook.copy_worksheet(template_ws)
    ws.title = tab_name

    # Remove the example and instruction rows.
    if ws.max_row > 1:
        ws.delete_rows(2, ws.max_row - 1)

    # Remove unusually large row heights inherited from the template.
    for row_number in list(ws.row_dimensions.keys()):
        if row_number > 1:
            del ws.row_dimensions[row_number]

    ws.sheet_format.defaultRowHeight = 15

    # Write each store to the worksheet.
    for excel_row, output_row in enumerate(
        brand_rows.itertuples(index=False, name=None),
        start=2,
    ):
        ws.append(output_row)

        # Store LocationId as a number.
        ws.cell(row=excel_row, column=3).number_format = "0"

        # Store PostCode as text to preserve leading zeroes.
        ws.cell(row=excel_row, column=8).number_format = "@"

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:M{ws.max_row}"

    brand_summary.append((tab_name, len(brand_rows)))
    print(f"Created tab {tab_name!r}: {len(brand_rows):,} unique stores")

# Remove the original untouched template tab.
workbook.remove(template_ws)
workbook.active = 0

# 5. SAVE AND DOWNLOAD THE FINISHED WORKBOOK
print("Saving output workbook...")
workbook.save(OUTPUT_FILE)

print("\nCompleted successfully.")
print(f"Source rows read: {source_row_count:,}")
print(f"Duplicate Brand/VIPId rows removed: {removed_duplicate_count:,}")
print(f"Unique output rows: {len(deduped):,}")
print(f"Output file: {OUTPUT_FILE.name}")
print("\nRows by brand tab:")
for tab_name, row_count in brand_summary:
    print(f"  {tab_name}: {row_count:,}")

if files is not None:
    files.download(str(OUTPUT_FILE))