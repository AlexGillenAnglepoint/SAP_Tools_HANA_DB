'''I wrote the logic to remove dates 3 months after the current date. 
The purpose of this was to remove entries in the data that are way out of range.
The documents that have been filled out by A&N ignore dates out of range when there are many dates, 
But keep dates out of range when there is only one date.

I commented out the logic that removes dates, so right now there is no cutoffdate set, and there is no
consequence for dates out of range. Add funcitonality back in if needed. '''

'''I added H012 and H013. I can do it for each number easily too. 
Q: Should I add all the other numbers outside the ordinary ones? 
Q: What should I do when the spreadsheet is different from what is in the XML?'''

'''Q: What are the Database and Relates to System Columns?'''

import xml.etree.ElementTree as ET
from datetime import datetime
from dateutil.relativedelta import relativedelta
import zipfile
import tempfile
import os

# === Config ===
zip_path = r"C:\Users\AlexGillen\Documents\May19AutomationProject\004 Country HANA DB files copy.zip"  # Change to your actual zip file path
cutoff_date = datetime.today().replace(day=1) + relativedelta(months=3)
unit_targets = {"UNT0000672", "UNT000H001", "UNT000H002", "UNT000H003", "UNT000H012", "UNT000H013"}

# === Storage for all results ===
records = []

# === Step 1: Extract ZIP and walk XML files ===
with tempfile.TemporaryDirectory() as temp_dir:
    with zipfile.ZipFile(zip_path, 'r') as zip_ref:
        zip_ref.extractall(temp_dir)

    # Walk through extracted files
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

                # === Step 2: Run your logic on each XML ===
                for part_result in root.findall(".//PartResult"):
                    part_id_elem = part_result.find("PartId")
                    if part_id_elem is None:
                        continue
                    part_id = int(part_id_elem.text)

                    unit673_candidates = []

                    for result in part_result.findall("Result"):
                        unit = result.find("Unit")
                        counter = result.find("Counter")

                        if unit is not None and unit.text in unit_targets and counter is not None:
                            records.append({
                                "PartId": part_id,
                                "Unit": unit.text,
                                "Counter": int(counter.text)
                            })

                        if unit is not None and unit.text == "UNT0000673" and counter is not None:
                            per_start_elem = result.find("PerStart")
                            if per_start_elem is not None:
                                try:
                                    per_start_date = datetime.strptime(per_start_elem.text, "%Y%m%d")
                                    if per_start_date > cutoff_date:
                                        continue
                                    unit673_candidates.append({
                                        "PartId": part_id,
                                        "Unit": unit.text,
                                        "Counter": int(counter.text),
                                        "PerStart": per_start_date
                                    })
                                except ValueError:
                                    pass

                    if unit673_candidates:
                        unit673_sorted = sorted(unit673_candidates, key=lambda x: x["PerStart"], reverse=True)
                        top_two = unit673_sorted[:2]
                        if top_two:
                            best_entry = max(top_two, key=lambda x: x["Counter"])
                            records.append({
                                "PartId": best_entry["PartId"],
                                "Unit": best_entry["Unit"],
                                "Counter": best_entry["Counter"]
                            })

# === Final Output ===
for r in records:
    print(r)
