import xml.etree.ElementTree as ET
from datetime import datetime
from dateutil.relativedelta import relativedelta
import zipfile
import tempfile
import os
import pandas as pd
from collections import defaultdict
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.formatting.rule import CellIsRule
from openpyxl.formatting.rule import FormulaRule

# === Config ===
#Zip path in testing folder: 
# zip_path = r"C:\Users\AlexGillen\Documents\May19AutomationProject\HANA Folder Examples\HANA\May 2025\May2025_HANA.zip"
# zip_path = r"C:\Users\AlexGillen\Documents\May19AutomationProject\HANA Folder Examples\004 Country HANA DB files copy.zip"
zip_path = r"C:\Users\AlexGillen\Documents\May19AutomationProject\HANA Folder Examples\SAP HANA Consumption.zip"
output_path = r"C:\Users\AlexGillen\Documents\May19AutomationProject\sapHANAConsumptionDeferredUnitsDynamicOutput.xlsx"
cutoff_date = datetime.today().replace(day=1) + relativedelta(months=3)

def parse_zip(zip_path):
    all_rows = []
    all_units = set()
    row_index = 1

    with tempfile.TemporaryDirectory() as temp_dir:
        with zipfile.ZipFile(zip_path, 'r') as zip_ref:
            zip_ref.extractall(temp_dir)

        for root_dir, _, files in os.walk(temp_dir):
            for filename in files:
                if filename.lower().endswith(".xml"):
                    file_path = os.path.join(root_dir, filename)
                    rows, units_found, row_index = parse_xml_file(file_path, row_index)
                    all_rows.extend(rows)
                    all_units.update(units_found)

    return all_rows, all_units
 
current_dir = os.path.dirname(os.path.abspath(__file__))
rows, all_units = parse_folder(current_dir)

def parse_xml_file(file_path, row_index):
    rows = []
    # unit_counts = defaultdict(int)
    units_in_this_file = set()

    try:
        tree = ET.parse(file_path)
        root = tree.getroot()
    except Exception as e:
        print(f"Failed to parse {file_path}: {e}")
        return [], units_in_this_file, row_index

    # Extract SAP SID
    sap_sid = root.findtext(".//System/SAP_SID", "")

    # Map PartId to DatabaseName
    db_map = {}
    for part in root.findall(".//Part"):
        part_id_elem = part.find("PartId")
        db_elem = part.find("DatabaseName")
        if part_id_elem is not None and db_elem is not None:
            db_map[int(part_id_elem.text)] = db_elem.text

    # Iterate through each PartResult
    for part_result in root.findall(".//PartResult"):
        part_id_elem = part_result.find("PartId")
        if part_id_elem is None:
            continue
        part_id = int(part_id_elem.text)

        deferred_candidates = []
        unit_values = {}

        for result in part_result.findall("Result"):
            unit_elem = result.find("Unit")
            counter_elem = result.find("Counter")
            per_start_elem = result.find("PerStart")

            if unit_elem is None or counter_elem is None or unit_elem.text is None:
                continue

            unit_code = unit_elem.text
            short_code = unit_code[-4:]

            #Checks if code is already in set. Adds to deferred candidates if so.
            deferred_units = set()

            if short_code in units_in_this_file:
                deferred_units.add(short_code)
            #Adds value to the units in file set. 
            units_in_this_file.add(short_code)
            # unit_counts[short_code] += 1


            try:
                counter_value = int(counter_elem.text)
            except ValueError:
                continue

            # Ensure per_start is parsed safely before branching
            per_start_date = None
            if per_start_elem is not None:
                try:
                    per_start_date = datetime.strptime(per_start_elem.text, "%Y%m%d")
                except ValueError:
                    pass

            if short_code == "0672":
                unit_values[short_code] = counter_value
            elif short_code in deferred_units:
                if per_start_date:
                    deferred_candidates.append({
                        "Unit": short_code,
                        "Counter": counter_value,
                        "PerStart": per_start_date
                    })
            else:
                unit_values[short_code] = counter_value

            units_in_this_file.add(short_code)

            try:
                counter_value = int(counter_elem.text)
            except ValueError:
                continue

            if short_code in {"0672", "0673"}:
                # Always store in hardcoded columns
                row_key = short_code
                unit_values[row_key] = counter_value
            elif short_code in deferred_units and per_start_elem is not None:
                try:
                    per_start_date = datetime.strptime(per_start_elem.text, "%Y%m%d")
                    deferred_candidates.append({
                        "Unit": short_code,  # ✅ use short form here too
                        "Counter": counter_value,
                        "PerStart": per_start_date
                    })
                except ValueError:
                    pass

            else:
                unit_values[short_code] = counter_value

        row = {
            "RowIndex": row_index,
            "Database": db_map.get(part_id),
            "System": sap_sid,
            "Part": f"Part {part_id}"
        }
        row_index += 1

        # Handle deferred units
        apply_deferred_logic_dynamic(row, deferred_candidates)

        # Add regular unit values
        # Prevent deferred units from overwriting the correct value
        for key in deferred_units:
            unit_values.pop(key, None)

        row.update(unit_values)

        rows.append(row)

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
    from collections import defaultdict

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
        "A": 13,   # ~90px
        "B": 14.5, # ~100px
        "C": 11.5, # ~80px
        "D": 9     # ~60px
    }

    for col in ws.iter_cols(min_row=1, max_row=1):
        col_letter = col[0].column_letter
        ws.column_dimensions[col_letter].width = fixed_widths.get(col_letter, 8.43)  # Default ~65px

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

    # === Set Labels and Fill
    header_cells = {"A": "TOTALS (part 1 only)", "B": None, "C": None}
    for col_letter, label in header_cells.items():
        cell = ws[f"{col_letter}{part1_total_row}"]
        if label:
            cell.value = label
        cell.font = Font(bold=True)
        cell.fill = header_fill

    ws[f"A{all_parts_total_row}"].value = "TOTALS (all parts)"
    ws[f"A{all_parts_total_row}"].font = Font(bold=True)
    ws[f"A{all_parts_total_row}"].fill = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")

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
    print(f"✅ Styled Excel export saved to {path}")

# === Main Execution ===

if __name__ == "__main__":
    rows, all_units = parse_zip(zip_path)

    # Build final column set
    always_include = ["Database", "System", "Part", "0672", "0673"]
    dynamic_units = sorted({u for u in all_units if u not in {"0672", "0673"}})
    final_columns = always_include + dynamic_units

    # Pad rows with missing keys
    padded_rows = []
    for row in rows:
        full_row = {col: row.get(col) for col in final_columns}
        padded_rows.append(full_row)

    export_to_excel(padded_rows, output_path)