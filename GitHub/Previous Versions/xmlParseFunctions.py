import xml.etree.ElementTree as ET
from datetime import datetime
from dateutil.relativedelta import relativedelta
import zipfile
import tempfile
import os
import pandas as pd
from collections import defaultdict

# === Config ===
#Zip path in testing folder: 
# zip_path = r"C:\Users\AlexGillen\Documents\May19AutomationProject\004 Country HANA DB files copy.zip"

zip_path = r"C:\Users\AlexGillen\Documents\May19AutomationProject\HANA Folder Examples\004 Country HANA DB files copy.zip"
output_path = r"C:\Users\AlexGillen\Documents\May19AutomationProject\TestingOutput.xlsx"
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
    print(f"✅ Exported to {path}")


# === Main Execution ===
if __name__ == "__main__":
    rows = parse_zip(zip_path)
    export_to_excel(rows, output_path)
