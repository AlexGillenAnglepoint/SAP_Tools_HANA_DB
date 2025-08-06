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
# zip_path = r"C:\Users\AlexGillen\Documents\May19AutomationProject\004 Country HANA DB files copy.zip"

zip_path = r"C:\Users\AlexGillen\Documents\May19AutomationProject\HANA Folder Examples\004 Country HANA DB files copy.zip"
output_path = r"C:\Users\AlexGillen\Documents\May19AutomationProject\FormatTestingOutput.xlsx"
cutoff_date = datetime.today().replace(day=1) + relativedelta(months=3)

unit_map = {
    "UNT0000672": "0672",
    "UNT0000673": "0673",
    "UNT000H001": "H001",
    "UNT000H002": "H002",
    "UNT000H003": "H003",
    "UNT000H010": "H010",
    "UNT000H011": "H011",
    "UNT000H012": "H012",
    "UNT000H013": "H013",
    "UNT000H072": "H072",
    "UNT000H079": "H079",
}

deferred_units = {"UNT0000673", "UNT000H011"}


def parse_zip(zip_path):
    all_rows = []
    row_index = 1

    with tempfile.TemporaryDirectory() as temp_dir:
        with zipfile.ZipFile(zip_path, 'r') as zip_ref:
            zip_ref.extractall(temp_dir)

        for root_dir, _, files in os.walk(temp_dir):
            for filename in files:
                if filename.lower().endswith(".xml"):
                    file_path = os.path.join(root_dir, filename)
                    rows, row_index = parse_xml_file(file_path, row_index)
                    all_rows.extend(rows)

    return all_rows


def parse_xml_file(file_path, row_index):
    rows = []

    try:
        tree = ET.parse(file_path)
        root = tree.getroot()
    except Exception as e:
        print(f"Failed to parse {file_path}: {e}")
        return [], row_index

    # Get SAP SID
    sap_sid = ""
    system_elem = root.find(".//System/SAP_SID")
    if system_elem is not None and system_elem.text:
        sap_sid = system_elem.text

    # Map part ID to database name
    db_map = {}
    for part in root.findall(".//Part"):
        part_id_elem = part.find("PartId")
        db_elem = part.find("DatabaseName")
        if part_id_elem is not None and db_elem is not None:
            db_map[int(part_id_elem.text)] = db_elem.text

    # Process each PartResult
    for part_result in root.findall(".//PartResult"):
        part_id_elem = part_result.find("PartId")
        if part_id_elem is None:
            continue
        part_id = int(part_id_elem.text)

        row = initialize_row(row_index, part_id, db_map.get(part_id), sap_sid)
        row_index += 1

        deferred_candidates = []

        for result in part_result.findall("Result"):
            unit = result.find("Unit")
            counter = result.find("Counter")

            if unit is not None and counter is not None:
                unit_text = unit.text
                col_name = unit_map.get(unit_text)

                if unit_text in deferred_units:
                    per_start_elem = result.find("PerStart")
                    if per_start_elem is not None and col_name:
                        try:
                            per_start_date = datetime.strptime(per_start_elem.text, "%Y%m%d")
                            deferred_candidates.append({
                                "Unit": col_name,
                                "Counter": int(counter.text),
                                "PerStart": per_start_date
                            })
                        except ValueError:
                            pass
                elif col_name:
                    row[col_name] = int(counter.text)

        apply_deferred_logic(row, deferred_candidates)
        rows.append(row)

    return rows, row_index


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


def apply_deferred_logic(row, deferred_candidates):
    grouped = defaultdict(list)
    for entry in deferred_candidates:
        grouped[entry["Unit"]].append(entry)

    for unit_col, items in grouped.items():
        has_valid = any(entry["PerStart"] <= cutoff_date for entry in items)
        if has_valid:
            items = [entry for entry in items if entry["PerStart"] <= cutoff_date]

        sorted_items = sorted(items, key=lambda x: x["PerStart"], reverse=True)
        top_two = sorted_items[:2]

        if top_two:
            best = max(top_two, key=lambda x: x["Counter"])
            row[unit_col] = best["Counter"]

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
        if col_letter in fixed_widths:
            ws.column_dimensions[col_letter].width = fixed_widths[col_letter]
        else:
            ws.column_dimensions[col_letter].width = 8.43  # ~65px default

    # === Identify Key Column Letters ===
    col_map = {cell.value: get_column_letter(idx + 1) for idx, cell in enumerate(ws[1])}
    col_letter_part = col_map.get("Part")

    # === Insert Two Totals Rows ===
    first_data_row = 2
    last_data_row = ws.max_row
    unit_cols = [key for key in col_map if key in unit_map.values()]
    last_col_letter = get_column_letter(ws.max_column)

    # Shift current totals row down 1
    ws.insert_rows(last_data_row + 1)
    part1_total_row = last_data_row + 1
    all_parts_total_row = last_data_row + 2

    # === Add "TOTALS (part 1 only)" Row ===
    ws[f"A{part1_total_row}"].value = "TOTALS (part 1 only)"
    ws[f"A{part1_total_row}"].font = Font(bold=True)
    ws[f"A{part1_total_row}"].fill = header_fill
    for col_name in unit_cols:
        col_letter = col_map[col_name]
        formula = f'=SUMIFS({col_letter}{first_data_row}:{col_letter}{last_data_row},' \
                  f'${col_letter_part}${first_data_row}:${col_letter_part}${last_data_row},"Part 1")'
        ws[f"{col_letter}{part1_total_row}"].value = formula
        ws[f"{col_letter}{part1_total_row}"].font = Font(bold=True)
        ws[f"{col_letter}{part1_total_row}"].fill = header_fill

    # === Add "TOTALS (all parts)" Row ===
    ws[f"A{all_parts_total_row}"].value = "TOTALS (all parts)"
    ws[f"A{all_parts_total_row}"].font = Font(bold=True)
    ws[f"A{all_parts_total_row}"].fill = header_fill
    for col_name in unit_cols:
        col_letter = col_map[col_name]
        formula = f"=SUM({col_letter}{first_data_row}:{col_letter}{last_data_row})"
        ws[f"{col_letter}{all_parts_total_row}"].value = formula
        ws[f"{col_letter}{all_parts_total_row}"].font = Font(bold=True)
        ws[f"{col_letter}{all_parts_total_row}"].fill = header_fill

        # === Fill totals row cells with distinct styles ===
    darker_green = PatternFill(start_color="A9D08E", end_color="A9D08E", fill_type="solid")
    lighter_gray = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")

    for col_idx in range(1, ws.max_column + 1):
        col_letter = get_column_letter(col_idx)
        # Part 1 totals row — default gray
        ws[f"{col_letter}{part1_total_row}"].fill = header_fill
        # Special green for 0673 cell
        if col_map.get("0673") == col_letter:
            ws[f"{col_letter}{part1_total_row}"].fill = darker_green

        # All parts totals row — light gray
        ws[f"{col_letter}{all_parts_total_row}"].fill = lighter_gray

    # === Add Excel Table (include new total rows) ===
    full_table_range = f"A1:{last_col_letter}{all_parts_total_row}"
    table = Table(displayName="ResultsTable", ref=full_table_range)
    style = TableStyleInfo(name="TableStyleMedium9", showFirstColumn=False,
                           showLastColumn=False, showRowStripes=True, showColumnStripes=False)
    table.tableStyleInfo = style
    ws.add_table(table)

    # === Conditional Formatting for 0673 if Part == "Part 1" ===
    col_letter_673 = col_map.get("0673")
    if col_letter_673 and col_letter_part:
        formula = f'INDIRECT("${col_letter_part}" & ROW())="Part 1"'
        ws.conditional_formatting.add(
            f"{col_letter_673}{first_data_row}:{col_letter_673}{last_data_row}",
            FormulaRule(
                formula=[formula],
                fill=PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
            )
        )

    wb.save(path)
    print(f"✅ Styled Excel export saved to {path}")

# === Main Execution ===
if __name__ == "__main__":
    rows = parse_zip(zip_path)
    export_to_excel(rows, output_path)
