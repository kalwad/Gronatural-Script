# USDA Crop Data Extractor

A Python script that extracts bearing acreage, yield per acre, and price data from USDA PDF reports and compiles them into a structured Excel spreadsheet.

## Overview

This tool processes multiple USDA agricultural reports (PDF format) to extract crop production data for 29 different crops including fruits, tree nuts, herbs, and specialty crops. It handles unit conversions, extracts data from specific tables, and outputs a standardized Excel file with three key metrics:

- **Yield/Acre**: Production yield per acre
- **$/Yield**: Price per unit (with unit specified: per ton, per lb, per cwt, or per barrel)
- **$/Acre**: Calculated revenue per acre (Yield/Acre × $/Yield, with proper unit conversions)

## Requirements

### Python Dependencies

Install the required packages:

```bash
pip install -r requirements.txt
```

**Dependencies:**
- `PyMuPDF` (fitz) - Fast PDF text extraction
- `pandas` - Data manipulation and Excel output
- `openpyxl` - Excel file writing

### PDF Files Required

The script expects the following USDA PDF reports in the project directory:

1. **ncit0525.pdf** - Noncitrus Fruits and Nuts 2024 Summary (May 2025)
   - Contains most fruit and tree nut data
   
2. **cfrt0825.pdf** - Citrus Fruits 2024 Summary (August 2025)
   - Contains citrus crop data (oranges, grapefruit, etc.)
   
3. **hops1224.pdf** - National Hop Report 2024
   - Contains hops production data
   
4. **cropan24.pdf** - Crop Production 2023 Summary
   - Contains mint production data
   
5. **SCROPS.pdf** - 2022 Census of Agriculture Specialty Crops
   - Contains Christmas tree and other specialty crop data

## Usage

1. Place all required PDF files in the project directory
2. Run the extraction script:

```bash
python extract_usda_crop_data.py
```

3. The script will:
   - Read all PDF files
   - Extract data from specific tables and pages
   - Compile results for all 29 crops
   - Generate `usda_crop_data_output.xlsx`

## Output Format

The Excel file contains the following columns:

| Column | Description |
|--------|-------------|
| **ID** | Crop identifier number |
| **Category** | Crop category (e.g., "Fruit: apples", "Tree nut: almonds") |
| **Crop Name** | Specific crop name |
| **Yield/Acre** | Production yield per acre (units vary by crop) |
| **$/Yield** | Price per unit with unit specified (e.g., "$2.63 per lb", "$2270.0 per ton") |
| **$/Acre** | Calculated revenue per acre |

## Crops Included

### Fruits (20 crops)
- Apples, Apricots, Avocados, Blueberries, Cherries (sweet), Cranberries, Grapes, Nectarines, Olives, Oranges, Peaches, Pears, Plums, Prunes, Raspberries/Blackberries (caneberries), Strawberries, and more

### Tree Nuts (4 crops)
- Almonds, Pecans, Pistachios, Walnuts

### Specialty Crops (5 crops)
- Hops, Mint (Peppermint/Spearmint), Christmas trees, and others

## Data Sources and Extraction

### Noncitrus Fruits and Nuts (ncit0525.pdf)

**Summary Table (Pages 8-10):**
- Most fruits extracted from the main summary table
- Bearing acreage, yield, and price for 2024 data
- Crops include: apples, apricots, avocados, blueberries, cherries, grapes, nectarines, olives, peaches, pears, plums, prunes, raspberries

**Special Crop Tables:**
- **Strawberries (Page 58)**: Yield in cwt (hundredweight), price per cwt
- **Cranberries (Page 33)**: Yield in barrels, price per barrel

**Tree Nut Tables:**
- **Almonds (Page 65)**: Yield in lbs/acre, price per lb
- **Pistachios (Page 73)**: Yield in lbs/acre, price per lb
- **Walnuts (Page 74)**: Yield converted to lbs/acre, price per lb (for consistency)
- **Pecans (Pages 69-71)**: Yield in lbs/acre, price per lb

### Citrus Fruits (cfrt0825.pdf)
- Citrus acreage and production data
- Orange-specific data

### Hops (hops1224.pdf)
- 2024 US data: 44,793 acres, 1,944 lbs/acre, $5.12/lb
- Extracted from narrative text and data tables

### Mint (cropan24.pdf)
- Peppermint/Spearmint data from crop production summary
- Yield in lbs/acre

## Unit Conversions

The script handles unit conversions when calculating $/Acre:

### Conversion Rules

1. **Tons to Pounds**: When yield is in tons but price is per lb
   - Conversion: `yield (tons) × 2000 = yield (lbs)`
   - Example: Raspberries: 5.39 tons/acre × 2000 = 10,780 lbs/acre
   - Then: 10,780 lbs × $2.63/lb = $28,351.40/acre

2. **Tons to CWT**: When yield is in tons but price is per cwt
   - Conversion: `yield (tons) × 20 = yield (cwt)`
   - Example: Strawberries: 26.41 tons × 20 = 528 cwt (but USDA reports directly in cwt)

3. **No Conversion**: When yield and price units match
   - Tons/ton, lbs/lb, barrels/barrel, cwt/cwt

### Unit Consistency

- **Tree Nuts**: All standardized to lbs/acre and $/lb for consistency
  - Walnuts converted from tons to lbs (3,260 lbs/acre at $0.86/lb)
  - Almonds, Pecans, Pistachios already in lbs

- **Fruits**: Units vary by crop
  - Most fruits: yield in tons, price per ton or per lb
  - Strawberries: yield in cwt, price per cwt
  - Cranberries: yield in barrels, price per barrel

## Important Notes

### Data Year Consistency
- Most data is from **2024** reports
- Hops uses **2024** data (from hops1224.pdf, not 2025)
- Mint uses **2023** data (latest available in cropan24.pdf)
- Christmas trees uses **2022** census data

### Crop Labeling
- **Cherries**: Labeled as "Cherries, sweet" (not "all") since only sweet cherry data is used
- **Caneberries**: Category correctly labeled (not "craneberries")
- **Raspberries/Blackberries**: Combined under "caneberries" category

### Missing Data
Some crops show "N/A" because:
- Data not available in the provided PDFs
- Data format differs from standard USDA table structure
- Crop not included in the specific reports

## Limitations

1. **PDF Structure Dependency**: The script relies on specific page numbers and table structures. If USDA changes their report format, the script may need updates.

2. **Manual Data Entry**: Some crops (like tree nuts) have hardcoded values based on manual verification of PDF tables.

3. **Year Mixing**: Some crops use data from different years (2022-2024) depending on report availability.

4. **Unit Assumptions**: The script makes assumptions about yield units (tons vs lbs) based on value ranges. Very large yields (>100) are assumed to already be in lbs.

## Troubleshooting

### No Data Extracted
- Verify all PDF files are in the project directory
- Check that PDF files are not corrupted
- Ensure PDFs match the expected report names

### Incorrect Values
- Verify PDF page numbers haven't changed in newer reports
- Check that the report year matches expected data (2024 for most crops)
- Review unit conversions in the `create_excel_output()` function

### Missing Crops
- Some crops may not have data in the provided PDFs
- Check the PDFs manually to see if data exists in a different format

## File Structure

```
gronatural_script/
├── extract_usda_crop_data.py  # Main extraction script
├── requirements.txt            # Python dependencies
├── README.md                  # This file
├── usda_crop_data_output.xlsx # Generated output file
├── ncit0525.pdf               # Noncitrus fruits and nuts report
├── cfrt0825.pdf               # Citrus fruits report
├── hops1224.pdf               # Hops report (2024)
├── cropan24.pdf               # Crop production report
└── SCROPS.pdf                 # Specialty crops census
```

## Example Output

```
ID  Category              Crop Name              Yield/Acre  $/Yield          $/Acre
68  Fruit: apples         Apples, all            18.12       $0.276 per lb    $10,002.24
221 Fruit: strawberries   Strawberries           528.00      $124 per cwt     $65,472.00
75  Tree nut: almonds     Almonds                1980.00     $2.14 per lb     $4,237.20
```

## License

This script is provided as-is for data extraction purposes. USDA reports are public domain.

## Contact

For issues or questions about the extraction logic, please review the code comments or check the USDA source PDFs for data verification.
