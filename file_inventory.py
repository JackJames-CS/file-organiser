import os
import sys
import string
import datetime
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, PatternFill
from openpyxl.utils import get_column_letter

def get_all_drives():
    drives = []
    for letter in string.ascii_uppercase:
        drive = f"{letter}:\\"
        if os.path.exists(drive):
            drives.append(drive)
    return drives

def format_size(size_bytes):
    for unit in ['B', 'KB', 'MB', 'GB', 'TB']:
        if size_bytes < 1024:
            return f"{size_bytes:.2f} {unit}"
        size_bytes /= 1024
    return f"{size_bytes:.2f} PB"

def scan_drives(drives):
    rows = []
    for drive in drives:
        print(f"Scanning {drive}...")
        for root, dirs, files in os.walk(drive):
            for filename in files:
                try:
                    filepath = Path(root) / filename
                    stat = filepath.stat()
                    ext = filepath.suffix.lower() or "(no extension)"
                    size_bytes = stat.st_size
                    modified = datetime.datetime.fromtimestamp(stat.st_mtime).strftime("%Y-%m-%d %H:%M:%S")
                    rows.append([
                        filename,
                        ext,
                        str(filepath),
                        str(filepath.parent),
                        drive,
                        format_size(size_bytes),
                        size_bytes,
                        modified,
                    ])
                except (PermissionError, OSError):
                    continue
    return rows

def build_excel(rows, output_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "File Inventory"

    headers = ["File Name", "Type / Extension", "Full Path", "Folder", "Drive", "Size", "Size (Bytes)", "Last Modified"]

    # Header styling
    header_fill = PatternFill("solid", start_color="1F4E79")
    header_font = Font(bold=True, color="FFFFFF", name="Arial", size=11)

    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    ws.row_dimensions[1].height = 20

    # Data rows
    row_font = Font(name="Arial", size=10)
    alt_fill = PatternFill("solid", start_color="DCE6F1")

    for i, row in enumerate(rows, 2):
        for col, value in enumerate(row, 1):
            cell = ws.cell(row=i, column=col, value=value)
            cell.font = row_font
            if i % 2 == 0:
                cell.fill = alt_fill

    # Column widths
    col_widths = [40, 18, 80, 70, 8, 12, 16, 22]
    for col, width in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = width

    # Freeze top row
    ws.freeze_panes = "A2"

    # Auto-filter
    ws.auto_filter.ref = ws.dimensions

    # Summary sheet
    ws2 = wb.create_sheet("Summary")
    ws2["A1"] = "Summary"
    ws2["A1"].font = Font(bold=True, name="Arial", size=13)

    ws2["A3"] = "Total Files"
    ws2["B3"] = len(rows)
    ws2["A4"] = "Scan Date"
    ws2["B4"] = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    # File type breakdown
    ext_counts = {}
    ext_sizes = {}
    for row in rows:
        ext = row[1]
        ext_counts[ext] = ext_counts.get(ext, 0) + 1
        ext_sizes[ext] = ext_sizes.get(ext, 0) + row[6]

    ws2["A6"] = "Extension"
    ws2["B6"] = "File Count"
    ws2["C6"] = "Total Size"
    for cell in [ws2["A6"], ws2["B6"], ws2["C6"]]:
        cell.font = Font(bold=True, name="Arial")
        cell.fill = PatternFill("solid", start_color="1F4E79")
        cell.font = Font(bold=True, color="FFFFFF", name="Arial")

    sorted_exts = sorted(ext_counts.items(), key=lambda x: x[1], reverse=True)
    for i, (ext, count) in enumerate(sorted_exts, 7):
        ws2.cell(row=i, column=1, value=ext).font = Font(name="Arial", size=10)
        ws2.cell(row=i, column=2, value=count).font = Font(name="Arial", size=10)
        ws2.cell(row=i, column=3, value=format_size(ext_sizes[ext])).font = Font(name="Arial", size=10)

    ws2.column_dimensions["A"].width = 22
    ws2.column_dimensions["B"].width = 14
    ws2.column_dimensions["C"].width = 16

    wb.save(output_path)
    print(f"\nSaved to: {output_path}")

if __name__ == "__main__":
    output = sys.argv[1] if len(sys.argv) > 1 else "file_inventory.xlsx"
    drives = get_all_drives()
    print(f"Found drives: {', '.join(drives)}")
    rows = scan_drives(drives)
    print(f"Total files found: {len(rows)}")
    build_excel(rows, output)
