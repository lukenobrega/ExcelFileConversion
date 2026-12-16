# Excel Template Automation: Store Locations by Brand

**Python | Pandas | openpyxl | Excel Automation | Data Cleaning**

A Python script I wrote during my internship at **Disaronno International USA**. It turned a 135,000-row, 27-column data export into a supplier-ready Excel workbook in a required template, with one tab per brand. Before this, the file was being built by hand, typing in values and deleting rows.

## Overview

- **Context:** Internship at Disaronno International USA (individual task)
- **Business problem:** A manager needed a large retail-account export converted into a strict supplier template. Only certain fields were needed, they had to be reformatted, and each brand needed its own worksheet tab. This was being done manually, which was slow and easy to get wrong.
- **My role:** I offered to help, took the file and the instructions, built the automation, and gave the finished workbook back to the manager to send to our suppliers.
- **Outcome:** Replaced a slow manual process with a script that builds the whole workbook in one run. This was a one-time job.

## How It Works

```mermaid
flowchart LR
    A["Source CSV<br/>135,000+ rows, 27 columns"] --> B["Validate &<br/>clean text"]
    B --> C["Remove duplicate<br/>Brand + Store rows"]
    C --> D["Map fields to<br/>13 template columns"]
    D --> E["One formatted tab<br/>per brand"]
    E --> F["Supplier-ready<br/>Excel workbook"]
```

1. **Validate the input.** Checks that the CSV has every required column and that the template's headers match the expected layout. If either doesn't, it stops with a clear error.
2. **Clean and de-duplicate.** Trims text, compares values without regard to capitalization, and keeps one row for each brand and store pair (`BrandDescription` + `VIPId`).
3. **Map to the template.** Builds the 13 template columns from the source fields. For example, it combines street number and name into `AddressLine1`, keeps postal codes as text so leading zeros survive, and fills fixed values such as `CountryISOCode = US`.
4. **Handle naming conflicts.** If one store name appears in more than one city, it adds the city to `LocationName` so each location is unique.
5. **Build one tab per brand.** Copies the template's formatting into a new worksheet for each brand, removes the example rows, writes the data, freezes the header row, and adds filters. Tab names are trimmed to Excel's 31-character limit and kept unique.
6. **Summarize.** Prints the rows read, the duplicates removed, and the row count for each brand tab, so the output can be checked quickly.

### Column Mapping

| Template column | Built from |
|---|---|
| `StoreName` | `DBAName` |
| `LocationId` | `VIPId` (stored as a number) |
| `LocationName` | `DBAName`, plus ` - City` when the name appears in several cities |
| `AddressLine1` | `StreetNumber` + `StreetName` |
| `CityOrTown` / `Location` | `City` |
| `StateOrProvince` | `State` |
| `PostCode` | `Zip+4` (text, leading zeros kept) |
| `LocationType`, `IsClickAndCollectLocation`, `IsPublicLocation`, `CountryISOCode` | Fixed values required by the template |

## Data & Confidentiality

The source data and the finished workbook contain confidential company information, so **neither is included in this repository**. The README names the column headers only. It shows no store, brand, or location values.

## How to Run

The script was written for **Google Colab**. It also runs locally.

```bash
pip install -r requirements.txt
```

1. Put the source CSV (`BFNDDA.CSV`) and the template (`StoreLocations_Template_Client.xlsx`) in the same folder as the script. In Colab, the script asks you to upload them.
2. Run `python store_locations_by_brand.py`.
3. The output is saved as `StoreLocations_By_Brand.xlsx`. In Colab, it downloads automatically.

## Repository Contents

| File | Description |
|---|---|
| [store_locations_by_brand.py](store_locations_by_brand.py) | The automation script |
| [requirements.txt](requirements.txt) | Python dependencies |
| [README.md](README.md) | Project documentation |

## Skills Demonstrated

- **Python & Pandas:** reading large CSV files, cleaning text, de-duplicating, conditional column logic
- **Excel automation (openpyxl):** copying template formatting, building sheets dynamically, number and text formats, frozen panes, filters
- **Data quality:** checking inputs and outputs, preserving leading zeros, avoiding duplicate or invalid sheet names
- **Business impact:** spotting a manual bottleneck, offering to take it on, and delivering a working tool for a real supplier deliverable

---

*Luke Nobrega · Internship project, Disaronno International USA*
