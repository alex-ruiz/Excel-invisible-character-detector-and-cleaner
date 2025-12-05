# Excel Invisible Character Detector and Cleaner

A Python script to detect and remove invisible/control characters from Excel files.

## Detected Characters

This script finds the following invisible characters:
- **Control characters**: `\u0000-\u001F` (NULL, TAB, LINE FEED, CARRIAGE RETURN, etc.)
- **Delete and C1 controls**: `\u007F-\u009F`
- **Zero-width space**: `\u200B`
- **Zero-width no-break space (BOM)**: `\uFEFF`

## Quick Start

### Installation

```bash
make install
```

This will:
- Create a virtual environment in `venv/`
- Install all required dependencies (`openpyxl`)

### Usage

Run the script interactively:
```bash
make run
```

Or specify a file directly:
```bash
make run FILE=your_file.xlsx
```

### Manual Usage (without Make)

If you prefer not to use Make:

1. Activate the virtual environment:
   ```bash
   source venv/bin/activate
   ```

2. Run the script:
   ```bash
   python main.py your_file.xlsx
   ```

## Features

### Detection
- Scans all sheets in the Excel file
- Reports exact location (sheet name, row, column, cell reference)
- Shows character type and Unicode code point
- Displays value preview with visible placeholders
- **Automatic repair** for corrupted Excel files caused by invisible characters

### Cleaning
- Interactive prompt before making changes
- Removes all detected invisible characters
- **Two-step cleaning process**:
  1. Repairs XML structure (removes XML-unsafe characters)
  2. Cleans remaining invisible characters from cell values
- Saves to a new file (preserves original)
- Customizable output filename
- Handles severely corrupted Excel files

## Example Output

### Normal File
```
🔍 Scanning 'data.xlsx' for invisible characters...

⚠ Found 3 invisible character(s):

Sheet                Cell     Row    Col    Character                      Value Preview
------------------------------------------------------------------------------------------------------------------------
Sheet1               A1       1      1      ZERO WIDTH SPACE (U+200B)      Hello␣World
Sheet1               B2       2      2      NULL (U+0000)                  Test␀Data
Sheet2               C5       5      3      CARRIAGE RETURN (U+000D)       Multi␍line

Do you want to remove these invisible characters? (y/n): y

Output file will be: data_cleaned.xlsx
Press Enter to confirm or type a new path:

🧹 Cleaning invisible characters...
   Step 1/2: Repairing XML structure...
   Step 2/2: Cleaning cell values...

✓ Successfully cleaned 3 cell(s)!
✓ Output saved to: data_cleaned.xlsx
```

### Corrupted File (Auto-Repair)
```
🔍 Scanning 'corrupted.xlsx' for invisible characters...

⚠ File appears to be corrupted (XML parse error).
   This is likely due to invisible characters breaking the XML structure.
   Attempting to repair the file first...

✓ File successfully repaired and loaded!

⚠ Found 15 invisible character(s):
...
```

## Makefile Commands

| Command | Description |
|---------|-------------|
| `make install` | Create virtual environment and install dependencies |
| `make run` | Run the script (prompts for file path) |
| `make run FILE=<path>` | Run the script with specified file |
| `make clean` | Remove virtual environment and cache files |
| `make venv` | Create virtual environment only |
| `make test` | Run test with sample file (if exists) |
| `make help` | Show available commands |

## Requirements

- Python 3.6 or higher
- openpyxl library (installed automatically via `make install`)

## Project Structure

```
excel_detect_invisibles/
├── main.py              # Main script
├── requirements.txt     # Python dependencies
├── Makefile             # Build automation
├── README.md            # This file
└── venv/                # Virtual environment (created by make install)
```

## Cleaning Up

To remove the virtual environment and all cache files:
```bash
make clean
```

## How Auto-Repair Works

When the script encounters a corrupted Excel file (XML parse error), it automatically:

1. **Extracts** the Excel file (which is actually a ZIP archive containing XML files)
2. **Scans** all internal XML files for characters that break XML parsing
3. **Removes** XML-unsafe characters while preserving valid ones (TAB, LF, CR are kept as they're XML-legal)
4. **Repackages** the cleaned XML files back into an Excel file
5. **Continues** with normal detection and cleaning

This two-tier approach handles even severely corrupted files that Excel itself may struggle to open.

## Notes

- The script preserves all Excel formatting, formulas, and other data
- Original files are never modified
- Cleaned files are saved with `_cleaned` suffix by default
- Both `.xlsx` and `.xlsm` file formats are supported
- Auto-repair is enabled by default for corrupted files
- The repair process is non-destructive and works on a copy

## Disclaimer

This tool is provided "as is" without any warranties or guarantees. The author is not responsible for any damage, data loss, or other issues that may arise from using this software. Use at your own risk. Always backup your files before processing them.
