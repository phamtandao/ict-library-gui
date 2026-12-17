# ICT Library GUI - Documentation

## Overview

GUI application to parse data from BOM.htm and TestPlan.xlsx files to create ICT library CSV files for database import. Supports both OLD and NEW TestPlan formats with interactive duplicate handling.

## Files

### Input Files

- **BOM.htm**: Bill of Materials file containing MPN and RefDes mapping
  - Column `COMP_VALUE`: MPN (Manufacturer Part Number)
  - Column `REFDES`: Reference Designator
  - Naming pattern: `*BOM*.htm`

- **TestPlan.xlsx**: ICT Test Plan file containing test information
  - **OLD format**: Multiple sheets
    - Sheet `IC-CLK`: IC and Clock components test info
    - Sheet `CON-SKT-HDR`: Connectors, Sockets, Headers test info
    - Sheet `TRS-SWT-LED`: Transistors, Switches, LEDs test info
  - **NEW format**: Single sheet named "Testplan"
    - Columns: MPN, REFDES, TYPE, Total Pins, Accessible Pins, Test A, Test B, Test C, Test D, Test E, Remarks
  - **NEW2 format**: Multiple sheets
    - Sheet `IC`: IC components test info (TestJet, Clamping Diode, Boundary Scan, Flash Programming, Test Library, Voltage, Frequency, Strain Gauge)
    - Sheet `Connector & Switch`: Connectors and Switches test info (TestJet, Top Probe, Switch Probe, Mechinal Switch Activation, Cable Test, Strain Gauge)
    - Sheet `Crystal`: Crystal components test info (Frequency)
    - Sheet `LED`: LED components test info (Diode Test, Color Test, Intensity Test)
    - Sheet `Others`: Other components (no test types)
  - Naming pattern: `*TestPlan*.xlsx`

### Output Files

- **GUI Mode**: `PCBA_ICT_library.csv` (default name, customizable)

### Script Files

- **ict_library_gui.py**: GUI version for manual single-pair processing with interactive features

## Usage

### GUI Mode

```bash
python ict_library_gui.py
```

**GUI Features:**

- Select BOM.htm file manually
- Select TestPlan.xlsx file manually
- Select output CSV file (auto-generated if left empty: `PCBA_ICT_library.csv`)
- File path display: Full path shown with wrap text (Text widget, height=3, width=50) for better visibility
- Window size: 800x600 for better readability
- REFDES filter display: Full list shown with wrap text (Text widget, height=3, width=50)
- Append mode: Adds new MPNs to existing CSV without overwriting
- Duplicate handling: Popup with 6 options when MPN already exists:
  - **Keep Old**: Keep existing data, skip new
  - **Update New**: Use new data, discard old
  - **Update Both (Merge)**: Merge test steps from both, remove duplicates
  - **Keep Old ALL**: Keep existing data for all remaining duplicates (no more popups)
  - **Update New ALL**: Use new data for all remaining duplicates (no more popups)
  - **Update Both (Merge) ALL**: Merge test steps from both for all remaining duplicates (no more popups)
- Popup shows remaining duplicates count (e.g., "Remaining duplicates to review: 5")
- CSV update: CSV is updated at the end after processing all duplicates (not immediately after each action)
- No test step warning: Popup warning if MPN has no test steps (Test_A-D all empty)
- Detailed success popup shows:
  - TestPlan format (OLD/NEW)
  - Excel sheets processed
  - MPN-REFDES in BOM but not in TestPlan
  - REFDES in TestPlan but not in BOM
  - MPNs without test steps

## CSV Output Format

|| Column | Description | Source | Format ||
||--------|-------------|--------|--------||
|| MPN | Manufacturer Part Number | BOM.htm (COMP_VALUE) | Text ||
|| Total_Pin | Total number of pins | TestPlan.xlsx | Text (string) ||
|| Mandatory_Accessible_Pin | Mandatory accessible pins | **Manual update** (left empty) | Text (string) ||
|| Reverse_1 | Reverse pin 1 | Reserved | Text ||
|| Reverse_2 | Reverse pin 2 | Reserved | Text ||
|| Test_A | Test step 1 | TestPlan.xlsx | Text ||
|| Test_B | Test step 2 | TestPlan.xlsx | Text ||
|| Test_C | Test step 3 | TestPlan.xlsx | Text ||
|| Test_D | Test step 4 | TestPlan.xlsx | Text ||
|| Remark | Additional notes | TestPlan.xlsx | Text ||
|| Project | Project name | **Always empty in GUI mode** | Text ||

## Logic

### 1. Parse BOM.htm

- Read `COMP_VALUE` and `REFDES` columns
- Build mapping: `{MPN: [list of RefDes]}`
- No electronic value filtering (all values are kept)

### 2. Parse TestPlan.xlsx

- **Auto-detect format**:
  - **NEW format**: Single sheet named "Testplan" with columns: MPN, REFDES, TYPE, Total Pins, Accessible Pins, Test A-E, Remarks
  - **OLD format**: Multiple sheets (IC-CLK, CON-SKT-HDR, TRS-SWT-LED)
  - **OLD format processing**: Creates Testplan_Combine sheet from 3 sheets, then parses as NEW format
  - **NEW2 format**: Multiple sheets (IC, Connector & Switch, Crystal, LED, Others)
  - **NEW2 format processing**: Creates Testplan_Combine sheet from 5 sheets, then parses as NEW format

- Build mapping: `{REFDES: test_info_dict}`
- Test info includes: Total Pins, Accessible Pins, Testjet, Library Test, Boundary Scan, Power Check, etc.

- Sheet-specific test types:
  - **IC-CLK**: Library Test, Boundary Scan, Power Check, On Board Programming, FRU, MCU, CPLD, VR, Frequency Measurement, Strain Gauge
  - **CON-SKT-HDR**: Testjet, Pin Probing, Switch Probe, Mating Card Test, Strain Gauge
  - **TRS-SWT-LED**: On/Off Test, Diode Test, Power Check, Color/Intensity Test

- **REFDES filtering**: Excludes REFDES starting with FD*, H*, PG*, SH*, Z_, TP*, R*, PR*, C*, PC*, L*, PL*, MH*, PFB*, FB*, PAD*
  - **Prefix "L"**: Only filter if REFDES is exactly "L" + number (e.g., "L1", "L2", not "LED38")
  - **Other prefixes**: Filter if REFDES starts with prefix (e.g., "R100" filtered by "R", "FD1" filtered by "FD")

- **OLD format parsing**:
  - IC-CLK: Check if first row is header or data, skip if REFDES is empty/NaN
  - CON-SKT-HDR: First row (row 0) contains actual data (e.g., J_PSU3), not skipped
  - TRS-SWT-LED: Check if first row is header or data, skip if REFDES is empty/NaN

- **Testplan_Combine sheet creation**:
  - Gom 3 sheet IC-CLK, CON-SKT-HDR, TRS-SWT-LED thành sheet Testplan_Combine
  - Format giống NEW format (MPN, REFDES, TYPE, Total Pins, Accessible Pins, Test A-E, Remarks)
  - Parse từ Testplan_Combine sau khi tạo

- **Test step collection**:
  - Chỉ collect field có giá trị "V"
  - "On Baord Programming" chỉ được collect nếu không có FRU, MAC, MCU, CPLD, VR
  - Hiển thị tên field làm test step
  - Sheet IC-CLK specific rules:
    - Cột I-M (index 8-12) → Test step = "FRU", "MAC", "MCU", "CPLD", "VR" (luôn)
    - Cột N-O (index 13-14) → Test step = "FreqCheck" (luôn)
    - Các cột khác → Test step = header
  - Các sheet khác → Test step = header

### 3. Create CSV Rows

- For each MPN from BOM:
  - Find matching RefDes in TestPlan
  - **Merge test steps from ALL matched RefDes** (remove duplicates)
  - Map test steps into Test_A, Test_B, Test_C, Test_D
  - Write to CSV

## Important Notes

### MPN Source

- **MPN comes ONLY from BOM.htm** (COMP_VALUE column)
- TestPlan.xlsx does NOT contain MPN information (OLD format)
- NEW format TestPlan has MPN column, but BOM MPN takes priority
- Test info is mapped based on RefDes matching

### Test Step Merging

- **Multiple REFDES for same MPN**: Test steps are merged from all REFDES, duplicates removed
- **Same MPN in existing CSV** (GUI mode): Popup with 6 options (Keep Old / Update New / Merge / Keep Old ALL / Update New ALL / Update Both (Merge) ALL)
- **Test step normalization**:
  - Remove ":V" suffix from test steps
  - Convert to Title Case to avoid duplicates (e.g., "PowerCheck" vs "Powercheck")
  - Normalize for comparison: lowercase, remove spaces (not case-sensitive)

### REFDES Filtering

- REFDES starting with the following prefixes are automatically excluded:
  - **FD***: Fiducial marks
  - **H***: Hole types
  - **PG***: Pad types
  - **SH***: Shield types
  - **Z_**: Special components
  - **TP***: Test points
- Filtering applies to both BOM parsing and TestPlan parsing
- These REFDES will not appear in the output CSV
- **REFDES comparison logic**:
  - `bom_refdes_not_filtered`: REFDES không bị filter từ BOM
  - `testplan_refdes_not_filtered`: REFDES không bị filter từ TestPlan
  - `bom_only_refdes`: REFDES chỉ có trong BOM (bom_refdes_not_filtered - testplan_refdes_not_filtered) → Hiển thị ở "MPN-REFDES in BOM but NOT in TestPlan"
  - `testplan_only_refdes`: REFDES chỉ có trong TestPlan (testplan_refdes_not_filtered - bom_refdes_not_filtered) → Hiển thị ở "REFDES in TestPlan but NOT in BOM"
  - `matching_refdes`: REFDES có trong cả BOM và TestPlan (intersection) → Dùng để tạo CSV rows
  - `bom_refdes_filtered`: REFDES bị filter từ BOM
  - `testplan_refdes_filtered`: REFDES bị filter từ TestPlan
  - `matching_filtered_refdes`: REFDES bị filter có trong cả BOM và TestPlan (intersection) → Hiển thị ở "Matching REFDES Filtered"
  - `mismatching_filtered_refdes`: REFDES bị filter chỉ có trong 1 file (symmetric difference) → Hiển thị ở "Mismatching REFDES Filtered"

### Mandatory_Accessible_Pin

- This column is **left empty** in the generated CSV
- Must be **updated manually** by the user
- Not automatically populated from TestPlan

### Sheet Handling

- **CON-SKT-HDR**: First row (row 0) contains actual data (e.g., J2), not skipped
- **IC-CLK** and **TRS-SWT-LED**: First row is checked - if REFDES is empty/NaN, it's skipped

## Troubleshooting

### GUI Mode Troubleshooting

#### Popup Warning for No Test Steps

If you see a warning popup about MPNs without test steps:
- This means Test_A, Test_B, Test_C, Test_D are all empty for those MPNs
- Check if RefDes from BOM exists in TestPlan
- Verify the TestPlan format is correctly detected (OLD/NEW)
- Click "Yes" to continue or "No" to cancel

#### Duplicate MPN Popup

If you see a popup about duplicate MPN:
- **Keep Old**: Keep existing data from CSV, skip new data
- **Update New**: Use new data from TestPlan, discard old data
- **Update Both (Merge)**: Merge test steps from both, remove duplicates
- **Keep Old ALL**: Keep existing data for all remaining duplicates
- **Update New ALL**: Use new data for all remaining duplicates
- **Update Both (Merge) ALL**: Merge test steps from both for all remaining duplicates
- Changed fields are highlighted in red

### Missing Test Info

If an MPN shows "No test info found":
- Check if RefDes from BOM exists in TestPlan
- Verify RefDes spelling matches exactly
- Check if RefDes is in the correct sheet (IC-CLK, CON-SKT-HDR, or TRS-SWT-LED)

### Wrong Total_Pin Values

If Total_Pin is 0 or incorrect:
- Check if RefDes exists in the correct sheet of TestPlan
- Verify the Total Pins column has valid data

## Dependencies

- Python 3.8+
- pandas
- openpyxl
- beautifulsoup4
- tkinter (included with Python, for GUI mode)

Install dependencies:

```bash
pip install pandas openpyxl beautifulsoup4
```

## Version History

- **v11**: Updated NEW2 format to handle multiple REFDES on same row (split by comma). Format now supports REFDES like "DS8,DS1,DS5,DS6,DS7,DS4,DS2,DS3" in a single cell. Logic splits REFDES by comma and processes each individually with same test steps.
- **v10**: Updated MPNs without test steps logic to only show from file being processed (new_rows), not from existing CSV. Added original_sheet logic for OLD format (similar to NEW2) to display original sheet names in log. Filter logic (Prefix "L" only filters L + number) applies to all 3 formats (NEW, OLD, NEW2).
- **v9**: Updated GUI to use Text widget with wrap text for file path display (better visibility of full paths). Increased window size to 800x600. Filter display also uses Text widget with wrap text. Text widget dimensions: height=3, width=50.
- **v8**: Added NEW2 format support (5 sheets: IC, Connector & Switch, Crystal, LED, Others). Auto-detect 3 formats (NEW, OLD, NEW2). NEW2 format creates Testplan_Combine sheet from 5 sheets, then parses as NEW format. Added test types: Clamping Diode, Flash Programming, Test Library, Top Probe, Mechinal Switch Activation, Cable Test, Diode Test, Color Test, Intensity Test. Added log format: {MPN} - {REFDES#1, REFDES#2...} - {Sheet#1, Sheet#2...} - {Test Step 1, Test Step 2, ...}. Updated filter logic: Prefix "L" only filters if REFDES is exactly "L" + number (e.g., "L1", "L2", not "LED38").
- **v7**: Added "Update New ALL", "Keep Old ALL", "Update Both (Merge) ALL" buttons to duplicate popup. Layout: 2 rows, 3 buttons per row. CSV updated at end after processing all duplicates. Added test step normalization (lowercase, remove spaces) for comparison. Mandatory_Accessible_Pin always empty. Fixed string vs int comparison error.
- **v6**: Added Testplan_Combine sheet creation for OLD format (goms 3 sheets IC-CLK, CON-SKT-HDR, TRS-SWT-LED into NEW format). Added IC-CLK specific test step rules (I-M columns → FRU/MAC/MCU/CPLD/VR, N-O columns → FreqCheck). Total_Pin and Mandatory_Accessible_Pin displayed as text (string) instead of integer.
- **v5**: Updated Total_Pin and Mandatory_Accessible_Pin to text format (string) instead of integer. Simplified OLD format parsing logic (no multi-row header detection). Removed "On Baord Programming" from test step collection. Test step collection only collects fields with value "V".
- **v4**: Added GUI mode (ict_library_gui.py) with manual file selection, append mode, duplicate handling popup, no test step warning, and detailed success popup. Added NEW TestPlan format support (single "Testplan" sheet). Added REFDES prefix filtering (FD*, H*, PG*, SH*, Z_, TP*). Removed ":V" suffix from test steps. Added Title Case normalization.

## Contact

For issues or questions, please refer to the project documentation or contact the development team.
