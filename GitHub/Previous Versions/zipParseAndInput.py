import xml.etree.ElementTree as ET
from datetime import datetime
from dateutil.relativedelta import relativedelta
import zipfile
import tempfile
import os
import pandas as pd
from collections import defaultdict


# === Config ===
zip_path = r"C:\Users\AlexGillen\Documents\May19AutomationProject\004 Country HANA DB files copy.zip"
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

# === Storage for structured row-based records ===
rows = []
row_index = 1  # start at 1 for RowIndex

# === Step 1: Extract ZIP and walk XML files ===
with tempfile.TemporaryDirectory() as temp_dir:
    with zipfile.ZipFile(zip_path, 'r') as zip_ref:
        zip_ref.extractall(temp_dir)

    for root_dir, _, files in os.walk(temp_dir):
        for filename in files:
            if filename.lower().endswith(".xml"):
                file_path = os.path.join(root_dir, filename)

                try:
                    tree = ET.parse(file_path)
                    root = tree.getroot()
                except Exception as e:
                    print(f"Failed to parse {filename}: {e}")
                    continue

                sap_sid = ""
                system_elem = root.find(".//System/SAP_SID")
                if system_elem is not None and system_elem.text:
                    sap_sid = system_elem.text

                # === Get PartId → Database mapping
                db_map = {}
                for part in root.findall(".//Part"):
                    part_id_elem = part.find("PartId")
                    db_elem = part.find("DatabaseName")
                    if part_id_elem is not None and db_elem is not None:
                        db_map[int(part_id_elem.text)] = db_elem.text

                # === Loop over each PartResult
                for part_result in root.findall(".//PartResult"):
                    part_id_elem = part_result.find("PartId")
                    if part_id_elem is None:
                        continue
                    part_id = int(part_id_elem.text)

                    # Initialize row dictionary with blank fields
                    row = {
                        "RowIndex": row_index,
                        "Database": db_map.get(part_id, None),
                        "System": sap_sid,  # Leave blank for now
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

                    row_index += 1

                    #List to catch 0673 and H011 candidates: 
                    deferred_units = {"UNT0000673", "UNT000H011"}
                    deferred_candidates = []

                    #Loop to hit each result value:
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
                                        # Do NOT apply cutoff here — collect everything
                                        deferred_candidates.append({
                                            "Unit": col_name,
                                            "Counter": int(counter.text),
                                            "PerStart": per_start_date
                                        })
                                    except ValueError:
                                        pass

                            elif col_name:
                                row[col_name] = int(counter.text)

                    #Handle deferred candidates: 
                    grouped = defaultdict(list)
                    for entry in deferred_candidates:
                        grouped[entry["Unit"]].append(entry)

                    #Remove all print statements when done
                    for unit_col, items in grouped.items():
                        # Conditional cutoff logic
                        has_valid = any(entry["PerStart"] <= cutoff_date for entry in items)
                        if has_valid:
                            items = [entry for entry in items if entry["PerStart"] <= cutoff_date]

                        sorted_items = sorted(items, key=lambda x: x["PerStart"], reverse=True)
                        top_two = sorted_items[:2]

                        if top_two:
                            best = max(top_two, key=lambda x: x["Counter"])
                            row[unit_col] = best["Counter"]

                    rows.append(row)


# === Convert to Excel ===
df = pd.DataFrame(rows)
output_path = r"C:\Users\AlexGillen\Documents\May19AutomationProject\TestingOutput.xlsx"
df.to_excel(output_path, index=False)
print(f"✅ Exported to {output_path}")