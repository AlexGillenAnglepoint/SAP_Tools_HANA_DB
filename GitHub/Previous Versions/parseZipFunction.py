import os
import zipfile
import tempfile
import os

'''This was the function that I originally used when the logic involved using a zip file.
It requires the other functions in the current program to work, namely the parse_xml_file function.
If there is a need to include zip file functionality use this file to implement that. '''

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

zip_path = r"C:\Users\AlexGillen\Documents\May19AutomationProject\HANA Folder Examples\SAP HANA Consumption.zip"