# Film Data Update Tool

## Overview
This is a Python GUI application that allows you to copy partial data from a source Excel file to a destination Excel file. It's specifically designed for film data updates with support for multiple run IDs.

## Features
- **File Selection**: Browse and select both source and destination Excel files
- **Film Data Update**: Automatically extract run IDs from the source file's THK sheet and copy corresponding data to the destination file's F1 Aleris sheet
- **Status Logging**: Real-time status updates showing progress and any errors
- **Error Handling**: Comprehensive error checking and reporting

## Requirements
- Python 3.6+
- openpyxl library (will be automatically installed)

## Installation & Setup

### Option 1: Using the Batch Script (Easiest)
1. Navigate to the folder containing the files
2. Double-click `run_app.bat`
3. The application will install dependencies if needed and launch

### Option 2: Manual Setup
1. Open Command Prompt or PowerShell
2. Navigate to the project folder:
   ```
   cd C:\Users\vhuang01\PycharmProjects\PD2_film_update
   ```
3. Install dependencies:
   ```
   pip install -r requirements.txt
   ```
4. Run the application:
   ```
   python excel_film_update.py
   ```

## Usage

### Step 1: Select Files
1. Click "Browse" next to "Source File:" to select your source Excel file
   - The app will look for a "THK" sheet containing run IDs in a "NO" column
2. Click "Browse" next to "Destination File:" to select your destination Excel file
   - The app will look for an "F1 Aleris" sheet

### Step 2: Run Film Data Update
1. Click the "Film Data Update" button
2. The application will:
   - Find the "NO" column in the THK sheet (contains run IDs like 492, 493, 494, 495)
   - Extract all run IDs and their row numbers
   - Copy data from columns HI, HJ, HK, HL (rows 3-51) from the source file
   - Paste the data to the destination file's F1 Aleris sheet
   - Save the destination file

### Step 3: Monitor Progress
- Watch the Status box for real-time updates
- The timestamp shows when each action occurred
- Any errors will be displayed with details on how to fix them

### Additional Actions
- **Clear Status**: Clears the status log to start fresh

## How It Works

### Source File (THK Sheet)
The application expects:
- A sheet named "THK"
- A "NO" column containing run IDs (numeric values like 492, 493, 494, 495)
- Data columns HI, HJ, HK, HL with rows 3 through 51

### Destination File (F1 Aleris Sheet)
The application will:
- Locate the "F1 Aleris" sheet
- Copy the data to columns HI, HJ, HK, HL in rows 3-51
- The ranges are identified with the run ID (e.g., BN_492, BN_493)

## Data Flow
```
Source File (THK Sheet)
├─ Run ID 492 → HI3:HL51 ──→ Destination File (F1 Aleris) → HI3:HL51
├─ Run ID 493 → HI3:HL51 ──→ Destination File (F1 Aleris) → HI3:HL51
├─ Run ID 494 → HI3:HL51 ──→ Destination File (F1 Aleris) → HI3:HL51
└─ Run ID 495 → HI3:HL51 ──→ Destination File (F1 Aleris) → HI3:HL51
```

## Troubleshooting

### "THK sheet not found"
- Make sure your source file has a sheet named "THK"
- Check the sheet tabs at the bottom of the Excel file

### "NO column not found"
- Make sure the THK sheet has a column with header "NO" (or "no")
- The column must be in the first row

### "F1 Aleris sheet not found"
- Make sure your destination file has a sheet named "F1 Aleris"
- Check spelling and capitalization

### File not saving
- Make sure the destination file is not open in another program
- Check that you have write permissions for the file location

## Notes
- The tool requires openpyxl which will automatically be installed
- Both source and destination files must be in .xlsx or .xls format
- Always keep a backup of your destination file before running updates
- The application runs in a separate thread to prevent freezing during long operations

## Support
If you encounter any issues or need to modify the functionality, check the status log for detailed error messages.

