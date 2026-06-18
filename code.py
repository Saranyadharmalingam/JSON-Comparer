import json
import os
import pandas as pd


def find_key_values(data, target_keys, current_path=""):
    """Recursively searches the JSON data for target keys

    and returns a dictionary of {key_name: value}.
    """
    found_data = {}

    if isinstance(data, dict):
        for k, v in data.items():
            # If this key is one of our target keys, record its value
            if k in target_keys:
                # If value is a dict or list, convert to string for Excel readability
                if isinstance(v, (dict, list)):
                    found_data[k] = json.dumps(v)
                else:
                    found_data[k] = v

            # Continue searching deeper if the value is nested
            if isinstance(v, (dict, list)):
                deep_found = find_key_values(v, target_keys, current_path)
                found_data.update(deep_found)

    elif isinstance(data, list):
        for item in data:
            if isinstance(item, (dict, list)):
                deep_found = find_key_values(item, target_keys, current_path)
                found_data.update(deep_found)

    return found_data


def compare_targeted_keys(folder_path, golden_file, sample_file, keys_file, output_file):
    """Compares specific keys across two JSON files and exports styled Excel."""
    
    # 1. Setup paths
    golden_path = os.path.join(folder_path, golden_file)
    sample_path = os.path.join(folder_path, sample_file)
    keys_path = os.path.join(folder_path, keys_file)
    excel_path = os.path.join(folder_path, output_file)

    # 2. Load the list of target keys from File 3
    # Works if keys are listed one per line in a text/csv file
    with open(keys_path, 'r', encoding='utf-8') as f:
        target_keys = [line.strip() for line in f if line.strip()]

    # 3. Load JSON data
    with open(golden_path, 'r', encoding='utf-8') as f:
        golden_json = json.load(f)
        
    with open(sample_path, 'r', encoding='utf-8') as f:
        sample_json = json.load(f)

    # 4. Extract target key values from both files
    golden_extracted = find_key_values(golden_json, set(target_keys))
    sample_extracted = find_key_values(sample_json, set(target_keys))

    # 5. Build the side-by-side rows
    comparison_rows = []
    for key in target_keys:
        # Get values, mark as blank or explicit text if missing completely
        g_val = golden_extracted.get(key, "NOT_FOUND_IN_GOLDEN")
        s_val = sample_extracted.get(key, "NOT_FOUND_IN_SAMPLE")

        comparison_rows.append({
            "Key Name": key,
            "Golden Set Value": g_val,
            "Sample Value": s_val
        })

    # 6. Convert to DataFrame
    df = pd.DataFrame(comparison_rows)

    # 7. Define function to highlight mismatches in red
    def highlight_mismatches(row):
        # Default style for matching rows (no background change)
        style = [''] * len(row)
        
        # If the values in Column 2 and Column 3 don't match, highlight the row red
        if row['Golden Set Value'] != row['Sample Value']:
            # Using soft light red (#FFC7CE) so text stays readable
            style = ['background-color: #FFC7CE; color: #9C0006'] * len(row)
            
        return style

    # Apply the styling rules
    styled_df = df.style.apply(highlight_mismatches, axis=1)

    # 8. Save to folder using openpyxl engine to preserve colors
    with pd.ExcelWriter(excel_path, engine='openpyxl') as writer:
        styled_df.to_excel(writer, index=False, sheet_name="Comparison Report")

    print(f"Audit completed successfully! Saved to: {excel_path}")


# --- EXECUTION BLOCK ---
if __name__ == "__main__":
    # Define your single working directory
    WORKING_FOLDER = "D:/JSON Comparer"

    # Define your files
    FILE_1_GOLDEN = "golden_set.json"
    FILE_2_SAMPLE = "sample.json"
    FILE_3_KEYS   = "target_keys.txt" # Simple text file with one key name per line
    FINAL_OUTPUT  = "audit_output.xlsx"

    # Quick test data setup (creates the folder and files automatically if missing)
    if not os.path.exists(WORKING_FOLDER):
        os.makedirs(WORKING_FOLDER)
        
        # Write dummy target keys list
        with open(os.path.join(WORKING_FOLDER, FILE_3_KEYS), 'w') as f:
            f.write("id\nstatus\nversion\n")
            
        # Write dummy golden JSON
        with open(os.path.join(WORKING_FOLDER, FILE_1_GOLDEN), 'w') as f:
            json.dump({"id": "A101", "meta": {"status": "Active", "version": 1.0}}, f)
            
        # Write dummy sample JSON (with a mismatch in status)
        with open(os.path.join(WORKING_FOLDER, FILE_2_SAMPLE), 'w') as f:
            json.dump({"id": "A101", "meta": {"status": "Pending", "version": 1.0}}, f)

    # Execute the comparison
    compare_targeted_keys(WORKING_FOLDER, FILE_1_GOLDEN, FILE_2_SAMPLE, FILE_3_KEYS, FINAL_OUTPUT)
