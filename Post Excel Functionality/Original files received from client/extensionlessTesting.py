import xml.etree.ElementTree as ET
from datetime import datetime
from datetime import datetime, timedelta
import os
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.formatting.rule import FormulaRule
import sys
import tkinter as tk
from tkinter import messagebox, filedialog

def parse_folder(base_dir):
    print("Starting parse_folder")
    all_rows = []
    all_units = set()
    row_index = 1
    xml_count = 0

    for root_dir, _, files in os.walk(base_dir):
        for filename in files:
            file_path = os.path.join(root_dir, filename)
            # Check if file ends with .xml or has no extension
            if filename.lower().endswith(".xml") or '.' not in filename:
                try:
                    # Attempt to parse to confirm it's valid XML
                    ET.parse(file_path)
                    xml_count += 1
                    print(f"Parsing file: {file_path}")
                    rows, units_found, row_index = parse_xml_file(file_path, row_index)
                    all_rows.extend(rows)
                    all_units.update(units_found)
                except ET.ParseError:
                    print(f"Invalid XML skipped: {file_path}")
                except Exception as e:
                    print(f"Error processing {file_path}: {e}")
            else:
                print(f"Not parsing: {filename}")

    print("Finished parse_folder")
    return all_rows, all_units, xml_count

def parse_xml_file(file_path, row_index):
    # print(f"Starting parse_xml_file for: {file_path}")
    rows = []
    units_in_this_file = set()

    try:
        tree = ET.parse(file_path)
        root = tree.getroot()
    except Exception as e:
        print(f"❌ Failed to parse {file_path}: {e}")
        return [], units_in_this_file, row_index

    sap_sid = root.findtext(".//System/SAP_SID", "")
    # print(f"Found SAP SID: {sap_sid}")

    db_map = {}
    for part in root.findall(".//Part"):
        part_id_elem = part.find("PartId")
        db_elem = part.find("DatabaseName")
        if part_id_elem is not None and db_elem is not None:
            db_map[int(part_id_elem.text)] = db_elem.text

    for part_result in root.findall(".//PartResult"):
        part_id_elem = part_result.find("PartId")
        if part_id_elem is None:
            continue
        part_id = int(part_id_elem.text)

        deferred_candidates = []

        for result in part_result.findall("Result"):
            unit_elem = result.find("Unit")
            counter_elem = result.find("Counter")
            per_start_elem = result.find("PerStart")

            if unit_elem is None or counter_elem is None or unit_elem.text is None:
                continue

            unit_code = unit_elem.text
            short_code = unit_code[-4:]
            units_in_this_file.add(short_code)

            try:
                counter_value = int(counter_elem.text)
            except ValueError:
                continue

            per_start_date = None
            if per_start_elem is not None:
                try:
                    per_start_date = datetime.strptime(per_start_elem.text, "%Y%m%d")
                except ValueError:
                    pass

            deferred_candidates.append({
                "Unit": short_code,
                "Counter": counter_value,
                "PerStart": per_start_date or datetime.min
            })

        row = {
            "RowIndex": row_index,
            "Database": db_map.get(part_id),
            "System": sap_sid,
            "Part": f"Part {part_id}"
        }
        row_index += 1

        apply_deferred_logic_dynamic(row, deferred_candidates)
        rows.append(row)

    # print(f"Finished parse_xml_file for: {file_path}")
    return rows, units_in_this_file, row_index

def initialize_row(index, part_id, database, system):
    return {
        "RowIndex": index,
        "Database": database,
        "System": system,
        "Part": f"Part {part_id}",
        "0672": None,
        "0673": None,
        "H001": None,
        "H002": None,
        "H003": None,
        "H010": None,
        "H011": None,
        "H012": None,
        "H013": None,
        "H072": None,
        "H079": None
    }

def apply_deferred_logic_dynamic(row, deferred_candidates):
    # print("🔁 Running apply_deferred_logic_dynamic")
    from collections import defaultdict

    #Define the cutoffdate 
    today = datetime.today().replace(day=1)
    month = today.month + 3
    year = today.year + (month - 1) // 12
    month = (month - 1) % 12 + 1
    cutoff_date = today.replace(year=year, month=month)

    grouped = defaultdict(list)
    for entry in deferred_candidates:
        grouped[entry["Unit"]].append(entry)

    for unit_code, items in grouped.items():
        valid_items = [entry for entry in items if entry["PerStart"] <= cutoff_date]
        items_to_use = valid_items if valid_items else items

        sorted_items = sorted(items_to_use, key=lambda x: x["PerStart"], reverse=True)
        top_two = sorted_items[:2]

        if top_two:
            best = max(top_two, key=lambda x: x["Counter"])
            row[unit_code] = best["Counter"]

    # print("✅ Finished apply_deferred_logic_dynamic")

def export_to_excel(rows, path):

    df = pd.DataFrame(rows)
    df.to_excel(path, index=False)

    wb = load_workbook(path)
    ws = wb.active

    # === Header Styling ===
    header_fill = PatternFill(start_color="B7B7B7", end_color="B7B7B7", fill_type="solid")
    header_font = Font(bold=True, size=14)
    ws.row_dimensions[1].height = 50

    for cell in ws[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(vertical="center")

    # === Manual Column Widths ===
    fixed_widths = {
        "A": 14.5,   # ~90px
        "B": 14.5, # ~100px
        "C": 11, # ~80px
        "D": 11     # ~ more than 60px
    }

    for col in ws.iter_cols(min_row=1, max_row=1):
        col_letter = col[0].column_letter
        ws.column_dimensions[col_letter].width = fixed_widths.get(col_letter, 11)  # Default ~65px

    # === Identify Columns ===
    col_map = {cell.value: get_column_letter(idx + 1) for idx, cell in enumerate(ws[1])}
    col_letter_part = col_map.get("Part")
    unit_cols = [key for key in col_map if key not in {"RowIndex", "Database", "System", "Part"}]
    first_data_row = 2
    last_data_row = ws.max_row

    # === Insert Two Totals Rows ===
    ws.insert_rows(last_data_row + 1)
    part1_total_row = last_data_row + 1
    all_parts_total_row = last_data_row + 2

    # # === Set Labels and Fill
    # header_cells = {"A": "TOTALS (part 1 only)", "B": None, "C": None}
    # for col_letter, label in header_cells.items():
    #     cell = ws[f"{col_letter}{part1_total_row}"]
    #     if label:
    #         cell.value = label
    #     cell.font = Font(bold=True)
    #     cell.fill = header_fill

    # ws[f"A{all_parts_total_row}"].value = "TOTALS (all parts)"
    # ws[f"A{all_parts_total_row}"].font = Font(bold=True)
    # ws[f"A{all_parts_total_row}"].fill = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")

    # === Set Labels and Fill
    header_cells = {"A": "TOTALS (part 1 only)", "B": None, "C": None}
    for col_letter, label in header_cells.items():
        cell = ws[f"{col_letter}{part1_total_row}"]
        if label:
            cell.value = label
        cell.font = Font(bold=True)
        cell.fill = header_fill

    # Apply label and styling to "TOTALS (all parts)" row
    gray_fill = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
    ws[f"A{all_parts_total_row}"].value = "TOTALS (all parts)"
    for col in ws.iter_cols(min_row=1, max_row=1):
        col_letter = col[0].column_letter
        cell = ws[f"{col_letter}{all_parts_total_row}"]
        cell.font = Font(bold=True)
        cell.fill = gray_fill

    # === Create Table After Totals Rows Exist ===
    last_col_letter = get_column_letter(ws.max_column)
    full_table_range = f"A1:{last_col_letter}{all_parts_total_row}"
    table = Table(displayName="ResultsTable", ref=full_table_range)
    style = TableStyleInfo(name="TableStyleMedium9", showFirstColumn=False,
                           showLastColumn=False, showRowStripes=True, showColumnStripes=False)
    table.tableStyleInfo = style
    ws.add_table(table)

    # === Add Totals Formulas ===
    for col_name in unit_cols:
        col_letter = col_map[col_name]

        # Part 1 Totals
        formula1 = f'=SUMIFS({col_letter}{first_data_row}:{col_letter}{last_data_row},' \
                   f'${col_letter_part}${first_data_row}:${col_letter_part}{last_data_row},"Part 1")'
        ws[f"{col_letter}{part1_total_row}"].value = formula1
        ws[f"{col_letter}{part1_total_row}"].font = Font(bold=True)
        ws[f"{col_letter}{part1_total_row}"].fill = header_fill

        # All Parts Totals
        formula2 = f"=SUM({col_letter}{first_data_row}:{col_letter}{last_data_row})"
        ws[f"{col_letter}{all_parts_total_row}"].value = formula2
        ws[f"{col_letter}{all_parts_total_row}"].font = Font(bold=True)
        ws[f"{col_letter}{all_parts_total_row}"].fill = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")

    # === Highlight 0673 in totals (Part 1 row)
    darker_green = PatternFill(start_color="A9D08E", end_color="A9D08E", fill_type="solid")
    col_letter_0673 = col_map.get("0673")
    if col_letter_0673:
        ws[f"{col_letter_0673}{part1_total_row}"].fill = darker_green

    # === Conditional Formatting for 0673 if Part == "Part 1"
    if col_letter_0673 and col_letter_part:
        formula = f'INDIRECT("${col_letter_part}" & ROW())="Part 1"'
        ws.conditional_formatting.add(
            f"{col_letter_0673}{first_data_row}:{col_letter_0673}{last_data_row}",
            FormulaRule(
                formula=[formula],
                fill=PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
            )
        )

    wb.save(path)
    print(f"Excel export saved to {path}")

    '''The input statement should be included if you want print statmentes. Remove it if the exe file will be windowed. '''

    # input('Press enter to close window')

def get_executable_dir():
    if getattr(sys, 'frozen', False):
        # Running as a PyInstaller bundle
        return os.path.dirname(sys.executable)
    else:
        # Running as a .py script
        return os.path.dirname(os.path.abspath(__file__))

def startup_window():
    import tkinter as tk

    root = tk.Tk()
    root.attributes('-topmost', True)
    root.title("Welcome to the HANA Summary Tool")

    # Resize to ~60% of screen width and height
    screen_width = root.winfo_screenwidth()
    screen_height = root.winfo_screenheight()
    width = int(screen_width * 0.6)
    height = int(screen_height * 0.6)
    x = (screen_width // 2) - (width // 2)
    y = (screen_height // 2) - (height // 2)
    root.geometry(f"{width}x{height}+{x}+{y}")
    root.configure(bg="white")

    message = (
        "📘 Welcome to the HANA Summary Tool\n\n"
        "This program scans XML files in a selected folder and creates a summary report in Excel.\n\n"
        "📂 Step 1: Select the folder containing your HANA Database XML files.\n"
        "📊 Step 2: Wait for the processing to complete.\n"
        "✅ Step 3: Review the generated Excel summary.\n\n"
        "Click OK to continue."
    )

    label = tk.Label(root, text=message, font=("Segoe UI", 14), justify="left", bg="white", wraplength=width - 60)
    label.pack(pady=40, padx=40)

    def proceed():
        root.destroy()

    ok_button = tk.Button(root, text="OK", font=("Segoe UI", 12, "bold"), width=16, command=proceed)
    ok_button.pack(pady=20)

    root.mainloop()

def closing_window(xml_count=15, output_path="C:/example/HANA Summary.xlsx"):
    import tkinter as tk

    root = tk.Tk()
    root.attributes('-topmost', True)
    root.title("Summary Complete")

    # Resize to ~60% of screen width and height
    screen_width = root.winfo_screenwidth()
    screen_height = root.winfo_screenheight()
    width = int(screen_width * 0.6)
    height = int(screen_height * 0.6)
    x = (screen_width // 2) - (width // 2)
    y = (screen_height // 2) - (height // 2)
    root.geometry(f"{width}x{height}+{x}+{y}")
    root.configure(bg="white")

    message = (
        f"🎉 Process Complete\n\n"
        f"Scanned Files: {xml_count}\n\n"
        f"Output saved to:\n     {output_path}\n\n"
        "Click Close to finish."
    )

    label = tk.Label(
        root,
        text=message,
        font=("Segoe UI", 14),
        justify="left",
        anchor="w",  # Align to west (left)
        bg="white",
        wraplength=width - 100  # Adjusted wraplength to keep it inside bounds
    )
    label.pack(pady=40, padx=50, fill='both', expand=True)

    def close_window():
        root.destroy()

    ok_button = tk.Button(root, text="Close", font=("Segoe UI", 12, "bold"), width=16, command=close_window)
    ok_button.pack(pady=20)

    root.mainloop()

def select_folder_gui():
    root = tk.Tk()
    root.withdraw()
    root.attributes('-topmost', True)
    folder_selected = filedialog.askdirectory(title="Select Folder with .xml Files", parent=root)

    if not folder_selected:
        messagebox.showwarning("No Folder Selected", "No folder was selected. The program will now exit.", parent=root)
        root.destroy()
        exit()

    root.destroy()
    return folder_selected

def main_execution():
    startup_window()  # Show welcome/instructions

    current_dir = select_folder_gui()  # Ask user to pick folder
    print(f"📁 Folder selected: {current_dir}")

    rows, all_units, xml_count = parse_folder(current_dir)

    always_include = ["Database", "System", "Part", "0672", "0673"]
    dynamic_units = sorted({u for u in all_units if u not in {"0672", "0673"}})
    final_columns = always_include + dynamic_units

    padded_rows = []
    for row in rows:
        full_row = {col: row.get(col) for col in final_columns}
        padded_rows.append(full_row)

    output_path = os.path.join(current_dir, 'HANA Summary.xlsx')
    export_to_excel(padded_rows, output_path)

    # === Also export a second copy to a fixed path for VBA ===
    shared_vba_output_dir = os.path.join(get_executable_dir(), "vba_output")
    os.makedirs(shared_vba_output_dir, exist_ok=True)
    vba_output_path = os.path.join(shared_vba_output_dir, "HANA Summary.xlsx")
    export_to_excel(padded_rows, vba_output_path)
    print(f"exported to {vba_output_path}")
    # input("press enter to continue")


    closing_window(xml_count, output_path)  # Show result summary
    sys.exit(0)  # Clean exit to signal end of script

if __name__ == "__main__":
    main_execution()