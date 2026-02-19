# Array Alarm Description Updater

A Python GUI tool that updates array alarm descriptions in JSON configuration files using data from Excel spreadsheets.

## Overview

This tool reads alarm configuration data from an Excel file (SCADA_SIGNAL sheet) and uses it to populate array alarm descriptions in a JSON file. It's designed to streamline the process of maintaining synchronized alarm descriptions across different system configurations.

## Requirements

### For Python Version
- Python 3.7+
- openpyxl (for Excel file handling)
- tkinter (usually included with Python)

### For Executable Version
- Windows 10 or later
- No additional dependencies required

## Installation

### Option 1: Run from Python Source
1. Clone or download this repository
2. Install required dependencies:
```bash
pip install -r requirements.txt
```

### Option 2: Use Standalone Executable
1. Download the `.exe` file from the releases
2. No installation needed - simply run the executable

## Usage

### Python Version
Run the application:
```bash
python ArrayAlarmDescriptionUpdater.py
```

### Executable Version
Simply double-click `ArrayAlarmDescriptionUpdater.exe` to launch the application.

---

### Using the Application

1. In the GUI:
   - **Select Excel File**: Choose an Excel file containing the SCADA_SIGNAL sheet with alarm data
   - **Select JSON File**: Choose the JSON configuration file to update
   - **Click "Update Array Alarms"**: The tool will process both files and ask for an output location

2. A success message will appear with the updated count, and the output folder will open automatically

## File Formats

### Excel File (SCADA_SIGNAL Sheet)

Required columns (starting from row 2):

| Column | Header | Description |
|--------|--------|-------------|
| A | Area | Area/region identifier |
| B | DataBlock | Data block name |
| C | Tag Name | Alarm tag name |
| D | Dest Tag | Destination field name (e.g., Alarm_Description, Label, Fault_Description) |
| E | Index | Array index (numeric) |
| F | Description | Description text for the array element |

**Example:**
```
Area          | DataBlock      | Tag Name       | Dest Tag            | Index | Description
Production    | SystemA        | TempAlarm      | Alarm_Description   | 0     | Temperature High
Production    | SystemA        | TempAlarm      | Alarm_Description   | 1     | Temperature Critical
```

### JSON File Structure

Expected format with UDT instances and Configuration folders:

```json
{
  "tags": [
    {
      "name": "SystemFolder",
      "tagType": "Folder",
      "tags": [
        {
          "name": "TempAlarm",
          "tagType": "UdtInstance",
          "parameters": {
            "DataBlock": {
              "value": "SystemA"
            }
          },
          "tags": [
            {
              "name": "Configuration",
              "tagType": "Folder",
              "tags": [
                {
                  "name": "Alarm_Description",
                  "value": []
                }
              ]
            }
          ]
        }
      ]
    }
  ]
}
```

## Example Workflow

1. Prepare an Excel file with alarm data in SCADA_SIGNAL sheet
2. Prepare a JSON configuration file with UDT instances
3. Run the application
4. Select both files
5. Click "Update Array Alarms"
6. Save the output JSON file
7. The tool will populate array descriptions and display the number of updates made

## Troubleshooting

- **"SCADA_SIGNAL sheet not found!"**: Ensure the Excel file has a sheet named exactly "SCADA_SIGNAL"
- **"No array alarm data found!"**: Verify the Excel data has all required columns (A-F) and at least one complete row
- **"Error: An error occurred"**: Check the log output for specific details about what went wrong
- **EXE won't start**: Ensure you're running on Windows 10 or later. Some antivirus software may flag the executable - this is normal for compiled Python applications

## Building the Executable

To create the standalone EXE from the Python source:

1. Install PyInstaller:
```bash
pip install pyinstaller
```

2. Build the executable:
```bash
pyinstaller --onefile --windowed --icon=icon.ico ArrayAlarmDescriptionUpdater.py
```

The compiled EXE will be in the `dist` folder.

## Output

The updated JSON file will have array descriptions populated in the fields specified in the "Dest Tag" column of your Excel file, such as:
- `Alarm_Description`
- `Fault_Description`
- `Label`
- Any other field name you specify

Each description array will contain the text values from the Excel sheet, indexed by the Index column.

