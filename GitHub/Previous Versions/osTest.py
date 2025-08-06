import os

def parse_folder(base_dir):
    all_rows = []
    all_units = set()
    row_index = 1

    for root_dir, _, files in os.walk(base_dir):
        for filename in files: 
            if filename.lower().endswith(".xml"):
                file_path = os.path.join(root_dir, filename)
                rows, units_found, row_index = parse_xml_file(file_path, row_index)
                all_rows.extend(rows)
                all_units.update(units_found)

    return all_rows, all_units
    

current_dir = os.path.dirname(os.path.abspath(__file__))
rows, all_units = parse_folder(current_dir)