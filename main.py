#!/usr/bin/env python3
"""
Excel Invisible Character Detector and Cleaner

This script detects control characters and invisible Unicode characters in Excel files:
- Control characters: \u0000-\u001F (C0 controls)
- Delete and C1 controls: \u007F-\u009F
- Zero-width space: \u200B
- Zero-width no-break space (BOM): \uFEFF
"""

import re
import sys
import zipfile
import shutil
import tempfile
from pathlib import Path
from openpyxl import load_workbook, Workbook
from openpyxl.utils import get_column_letter
from xml.etree import ElementTree as ET


# Pattern to match invisible/control characters
INVISIBLE_CHARS_PATTERN = re.compile(r'[\u0000-\u001F\u007F-\u009F\u200B\uFEFF]')

# Pattern for XML-safe characters (exclude TAB, LF, CR which are allowed in XML)
XML_UNSAFE_PATTERN = re.compile(r'[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F-\u009F\u200B\uFEFF]')


def get_char_description(char):
    """Get a human-readable description of a control/invisible character."""
    code = ord(char)
    descriptions = {
        0x0000: 'NULL',
        0x0009: 'TAB',
        0x000A: 'LINE FEED',
        0x000D: 'CARRIAGE RETURN',
        0x001B: 'ESCAPE',
        0x007F: 'DELETE',
        0x200B: 'ZERO WIDTH SPACE',
        0xFEFF: 'ZERO WIDTH NO-BREAK SPACE (BOM)',
    }
    return descriptions.get(code, f'U+{code:04X}')


def repair_excel_xml(file_path, output_path=None):
    """
    Repair corrupted Excel file by cleaning XML-unsafe characters from the internal XML.
    Returns the path to the repaired file.
    """
    if output_path is None:
        temp_dir = tempfile.mkdtemp()
        output_path = Path(temp_dir) / file_path.name

    # Create a temporary directory to extract the Excel file
    extract_dir = tempfile.mkdtemp()

    try:
        # Extract the Excel file (it's a zip file)
        with zipfile.ZipFile(file_path, 'r') as zip_ref:
            zip_ref.extractall(extract_dir)

        # Process all XML files in the extracted directory
        for xml_file in Path(extract_dir).rglob('*.xml'):
            try:
                # Read the XML file as binary
                with open(xml_file, 'rb') as f:
                    content = f.read()

                # Decode and clean XML-unsafe characters
                try:
                    text = content.decode('utf-8')
                except UnicodeDecodeError:
                    text = content.decode('utf-8', errors='ignore')

                # Remove XML-unsafe characters
                cleaned_text = XML_UNSAFE_PATTERN.sub('', text)

                # Write back
                with open(xml_file, 'w', encoding='utf-8') as f:
                    f.write(cleaned_text)
            except Exception as e:
                # If we can't process a specific XML file, skip it
                print(f"Warning: Could not repair {xml_file.name}: {e}")

        # Repackage as Excel file
        with zipfile.ZipFile(output_path, 'w', zipfile.ZIP_DEFLATED) as zip_ref:
            for file_path_item in Path(extract_dir).rglob('*'):
                if file_path_item.is_file():
                    arcname = file_path_item.relative_to(extract_dir)
                    zip_ref.write(file_path_item, arcname)

        return output_path
    finally:
        # Clean up temporary extraction directory
        shutil.rmtree(extract_dir, ignore_errors=True)


def detect_invisibles(file_path, auto_repair=True):
    """
    Detect invisible characters in an Excel file.

    Returns a list of detections with sheet, row, column, cell value, and character info.
    """
    repaired_file = None

    try:
        wb = load_workbook(file_path, data_only=False)
    except ET.ParseError as e:
        if not auto_repair:
            raise

        print(f"\n⚠ File appears to be corrupted (XML parse error).")
        print(f"   This is likely due to invisible characters breaking the XML structure.")
        print(f"   Attempting to repair the file first...\n")

        # Repair the file
        repaired_file = repair_excel_xml(file_path)

        try:
            wb = load_workbook(repaired_file, data_only=False)
            print(f"✓ File successfully repaired and loaded!\n")
        except Exception as e2:
            raise Exception(f"Could not repair file: {e2}") from e

    detections = []

    for sheet_name in wb.sheetnames:
        sheet = wb[sheet_name]

        for row_idx, row in enumerate(sheet.iter_rows(), start=1):
            for col_idx, cell in enumerate(row, start=1):
                if cell.value and isinstance(cell.value, str):
                    matches = INVISIBLE_CHARS_PATTERN.finditer(cell.value)

                    for match in matches:
                        char = match.group()
                        detections.append({
                            'sheet': sheet_name,
                            'row': row_idx,
                            'column': col_idx,
                            'column_letter': get_column_letter(col_idx),
                            'cell_ref': f'{get_column_letter(col_idx)}{row_idx}',
                            'value': cell.value,
                            'char': char,
                            'char_code': f'U+{ord(char):04X}',
                            'char_desc': get_char_description(char),
                            'position': match.start()
                        })

    wb.close()

    # Clean up repaired file if it was created
    if repaired_file:
        try:
            shutil.rmtree(repaired_file.parent, ignore_errors=True)
        except:
            pass

    return detections


def clean_invisibles(input_path, output_path):
    """
    Remove invisible characters from an Excel file and save to a new file.
    Uses the XML repair method to handle corrupted files.
    """
    # First, repair the XML structure by removing XML-unsafe characters
    print("   Step 1/2: Repairing XML structure...")
    repaired_file = repair_excel_xml(input_path, output_path)

    # Now clean the remaining invisible characters from cell values
    print("   Step 2/2: Cleaning cell values...")
    try:
        wb = load_workbook(repaired_file, data_only=False)
        cleaned_count = 0

        for sheet_name in wb.sheetnames:
            sheet = wb[sheet_name]

            for row in sheet.iter_rows():
                for cell in row:
                    if cell.value and isinstance(cell.value, str):
                        original = cell.value
                        # Remove any remaining invisible characters
                        cleaned = INVISIBLE_CHARS_PATTERN.sub('', original)

                        if original != cleaned:
                            cell.value = cleaned
                            cleaned_count += 1

        wb.save(output_path)
        wb.close()
        return cleaned_count
    finally:
        # Clean up temporary repaired file if needed
        if repaired_file != output_path:
            try:
                shutil.rmtree(repaired_file.parent, ignore_errors=True)
            except:
                pass


def print_detections(detections):
    """Print detections in a formatted table."""
    if not detections:
        print("\n✓ No invisible characters detected!")
        return

    print(f"\n⚠ Found {len(detections)} invisible character(s):\n")
    print(f"{'Sheet':<20} {'Cell':<8} {'Row':<6} {'Col':<6} {'Character':<30} {'Value Preview':<40}")
    print("-" * 120)

    for det in detections:
        value_preview = det['value'][:37] + '...' if len(det['value']) > 40 else det['value']
        # Replace invisible chars with a visible placeholder for display
        value_preview = value_preview.replace('\u0000', '␀').replace('\u200B', '␣').replace('\uFEFF', '␣')

        char_info = f"{det['char_desc']} ({det['char_code']})"

        print(f"{det['sheet']:<20} {det['cell_ref']:<8} {det['row']:<6} {det['column']:<6} {char_info:<30} {value_preview:<40}")


def main():
    print("=" * 60)
    print("Excel Invisible Character Detector and Cleaner")
    print("=" * 60)

    # Get input file
    if len(sys.argv) > 1:
        input_file = sys.argv[1]
    else:
        input_file = input("\nEnter the path to the Excel file: ").strip()

    input_path = Path(input_file)

    if not input_path.exists():
        print(f"\n❌ Error: File '{input_file}' not found!")
        sys.exit(1)

    if not input_path.suffix.lower() in ['.xlsx', '.xlsm']:
        print(f"\n❌ Error: File must be an Excel file (.xlsx or .xlsm)")
        sys.exit(1)

    # Detect invisible characters
    print(f"\n🔍 Scanning '{input_path.name}' for invisible characters...")
    detections = detect_invisibles(input_path)

    # Print results
    print_detections(detections)

    # Ask if user wants to clean
    if detections:
        print("\n" + "=" * 60)
        response = input("\nDo you want to remove these invisible characters? (y/n): ").strip().lower()

        if response in ['y', 'yes']:
            # Generate output filename
            output_path = input_path.parent / f"{input_path.stem}_cleaned{input_path.suffix}"

            # Ask for custom output path
            custom_output = input(f"\nOutput file will be: {output_path}\nPress Enter to confirm or type a new path: ").strip()
            if custom_output:
                output_path = Path(custom_output)

            # Clean the file
            print(f"\n🧹 Cleaning invisible characters...")
            cleaned_count = clean_invisibles(input_path, output_path)

            print(f"\n✓ Successfully cleaned {cleaned_count} cell(s)!")
            print(f"✓ Output saved to: {output_path}")
        else:
            print("\n✓ No changes made.")

    print("\n" + "=" * 60)


if __name__ == "__main__":
    main()
