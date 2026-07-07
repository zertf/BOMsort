import os
import re
import sys
import pandas as pd
from reportlab.lib import colors
from reportlab.lib.pagesizes import letter, landscape
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle

# Custom ordering for designators
CUSTOM_ORDER = {
    "C": 1,
    "R": 2,
    "L": 3,
    "VD": 4,
    "VT": 5,
    "V": 6,
    "D": 7,
    "Z": 8,
    "FU": 9,
    "F": 10,
    "J": 11,
    "SB": 12,
    "S": 13
}

def designator_key(designator):
    """
    Extracts a sorting key for the designator.
    It extracts the prefix (letters until the first digit) and any following numeric value.
    If the prefix is in the CUSTOM_ORDER mapping then its order is used;
    otherwise, a default value (14) is assigned so that unknown prefixes come last.
    """
    match = re.match(r"([A-Za-z]+)(\d+)?", designator)
    if match:
        prefix = match.group(1)
        number = int(match.group(2)) if match.group(2) is not None else float('inf')
    else:
        prefix = designator
        number = float('inf')
    order_index = CUSTOM_ORDER.get(prefix, 14)
    return order_index, prefix, number

def parse_value(val):
    """
    For the Value column, if the content starts with a number (even with a comma as decimal separator),
    this function extracts that number. If immediately followed by a metric prefix letter,
    it applies the correct multiplier. Metric prefixes considered are:
    p:1e-12, n:1e-9, u:1e-6, m:1e-3, k:1e3, M:1e6, G:1e9.
    Letters that do not belong to these prefixes (e.g., R, F, H) are ignored.
    Returns a tuple: (group_indicator, numeric_value or string)
    where group_indicator is 0 for numeric values and 1 for non-numeric ones.
    (This tuple guarantees that numeric ones sort ahead of non-numeric ones.)
    """
    # Convert to string and replace comma with dot for standard format.
    s = str(val).replace(",", ".")
    # Regex to capture: number (with optional dot) and an optional metric prefix letter
    match = re.match(r'^(\d+(?:\.\d+)?)([pnumkMG]?)', s, flags=re.IGNORECASE)
    if match:
        try:
            num = float(match.group(1))
        except ValueError:
            return (1, s)
        prefix_letter = match.group(2)
        multipliers = {
            "p": 1e-12,
            "n": 1e-9,
            "u": 1e-6,
            "m": 1e-3,
            "k": 1e3,
            "M": 1e6,
            "G": 1e9
        }
        factor = multipliers.get(prefix_letter, 1)
        return (0, num * factor)
    else:
        return (1, s)

def load_table_xlsx(filepath):
    """
    Loads an Excel file from the given filepath into a DataFrame.
    Expects the columns: Value, Voltage, Quantity, Package, Designator, PartNumber, Fitted.
    """
    try:
        df = pd.read_excel(filepath)
        expected_columns = {"Value", "Voltage", "Quantity", "Package", "Designator", "PartNumber", "Fitted"}
        if not expected_columns.issubset(set(df.columns)):
            print(f"Warning: File {filepath} may not have the expected columns.")
        return df
    except Exception as e:
        print(f"Error reading {filepath}: {e}")
        return None

def sort_dataframe(df):
    """
    Sorts the DataFrame following these priorities:
    1. Rows where Fitted is "Not Fitted" are moved to the end.
    2. Sorted by Designator using a custom key.
    3. Then sorted by Package alphabetically.
    4. Finally, rows are sorted by Value numerically (if the Value begins with a number).
    """
    # 1. Fitted flag: 0 for fitted rows, 1 for "Not Fitted"
    df["fitted_flag"] = df["Fitted"].apply(lambda x: 1 if x == "Not Fitted" else 0)

    # 2. Process Designator column:
    df["d_order"] = df["Designator"].apply(lambda x: designator_key(x)[0])
    df["d_prefix"] = df["Designator"].apply(lambda x: designator_key(x)[1])
    df["d_num"] = df["Designator"].apply(lambda x: designator_key(x)[2])

    # 3. Process Value column:
    # The parse_value function returns a tuple: (group, numeric_value or string)
    value_keys = df["Value"].apply(parse_value)
    df["v_group"] = value_keys.apply(lambda x: x[0])
    df["v_val"] = value_keys.apply(lambda x: x[1])

    # 4. Now perform the sort:
    df_sorted = df.sort_values(
        by=["fitted_flag", "d_order", "d_prefix", "d_num", "Package", "v_group", "v_val"],
        ascending=[True, True, True, True, True, True, True]
    )
    return df_sorted

def export_to_excel(df, filepath):
    """
    Exports the sorted DataFrame to an Excel file.
    The helper columns used for sorting are dropped.
    The file at filepath is overwritten.
    """
    cols_to_drop = ["fitted_flag", "d_order", "d_prefix", "d_num", "v_group", "v_val"]
    df_export = df.drop(columns=cols_to_drop)
    try:
        df_export.to_excel(filepath, index=False)
        print(f"Excel output saved to: {filepath}")
    except Exception as e:
        print(f"Error writing Excel file {filepath}: {e}")

def export_to_pdf(df, filepath):
    """
    Exports the sorted DataFrame to a PDF file.
    A table is built using reportlab's Platypus. The header is styled, and every odd row
    (i.e. row indices 1, 3, 5, etc.) is shaded with light grey.
    """
    cols_to_drop = ["fitted_flag", "d_order", "d_prefix", "d_num", "v_group", "v_val"]
    df_export = df.drop(columns=cols_to_drop)

    # Prepare data for table (convert header and rows to string lists)
    data = [list(df_export.columns)]
    for _, row in df_export.iterrows():
        data.append([str(item) for item in row.tolist()])

    pdf = SimpleDocTemplate(filepath, pagesize=landscape(letter))
    table = Table(data)

    # Create a base style for the table.
    style = TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.lightgrey),  # header row
        ('GRID', (0, 0), (-1, -1), 0.5, colors.black),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('BOTTOMPADDING', (0, 0), (-1, 0), 12)
    ])
    # Apply light grey shade for every odd data row (excluding header)
    for i in range(1, len(data)):
        if i % 2 == 1:  # odd row index (1, 3, 5, ...)
            style.add('BACKGROUND', (0, i), (-1, i), colors.whitesmoke)

    table.setStyle(style)

    try:
        pdf.build([table])
        print(f"PDF output saved to: {filepath}")
    except Exception as e:
        print(f"Error writing PDF file {filepath}: {e}")

def process_file(filepath):
    """
    Processes a single Excel file:
    - Loads the file,
    - Sorts the DataFrame,
    - Overwrites the original Excel file with the sorted data,
    - Creates a PDF version with the same base filename.
    """
    df = load_table_xlsx(filepath)
    if df is None:
        return
    df_sorted = sort_dataframe(df)
    export_to_excel(df_sorted, filepath)

    # Generate PDF filename (same name but .pdf extension)
    base, _ = os.path.splitext(filepath)
    pdf_filepath = base + ".pdf"
    export_to_pdf(df_sorted, pdf_filepath)

def process_folder(folder_path):
    """
    Traverses the given folder (and its subfolders) and processes all Excel files
    with names starting with 'Bill of Materials'. The original xlsx files are overwritten
    (i.e. replaced with the sorted data) and a PDF version is also generated.
    """
    for root, dirs, files in os.walk(folder_path):
        for file in files:
            if file.startswith("Bill of Materials") and file.lower().endswith(".xlsx"):
                full_path = os.path.join(root, file)
                print(f"Processing file: {full_path}")
                process_file(full_path)

def choose_sorting_mode():
    """
    Asks the user what to sort:
      1. Sort one table (asks for Excel file path),
      2. Sort all tables in a folder (asks for folder path; searches recursively for files
         with names starting with 'Bill of Materials'),
      3. Use the default example (a sample DataFrame).
    Returns a tuple (mode, path) where mode is one of "single", "folder", or "default".
    For "default", path is None.
    """
    print("Choose sorting mode:")
    print("1 - Sort one table (provide the xlsx file path)")
    print("2 - Sort all tables in a folder (recursively process files starting with 'Bill of Materials')")
    print("3 - Use the default sample data")
    mode_choice = input("Enter 1, 2, or 3: ").strip()
    if mode_choice == "1":
        file_path = input("Enter the full path of the xlsx file: ").strip()
        if not os.path.isfile(file_path):
            print("File not found. Exiting.")
            sys.exit(1)
        return ("single", file_path)
    elif mode_choice == "2":
        folder_path = input("Enter the full path of the folder: ").strip()
        if not os.path.isdir(folder_path):
            print("Folder not found. Exiting.")
            sys.exit(1)
        return ("folder", folder_path)
    elif mode_choice == "3":
        return ("default", None)
    else:
        print("Invalid choice. Exiting.")
        sys.exit(1)

def main():
    mode, path = choose_sorting_mode()
    if mode == "single":
        process_file(path)
    elif mode == "folder":
        process_folder(path)
    elif mode == "default":
        # Use default sample data
        df = pd.DataFrame([
            {"Value": "10uF", "Voltage": "16V", "Quantity": 2, "Package": "SMD0603", "Designator": "VD1", "PartNumber": "PN1001", "Fitted": "Fitted"},
            {"Value": "680R", "Voltage": "", "Quantity": 5, "Package": "SMD1206", "Designator": "R32", "PartNumber": "PN1002", "Fitted": "Fitted"},
            {"Value": "1,2uF", "Voltage": "25V", "Quantity": 1, "Package": "SMD0805", "Designator": "L10", "PartNumber": "PN1003", "Fitted": "Fitted"},
            {"Value": "BZT52C3V3S", "Voltage": "3.3V", "Quantity": 3, "Package": "SMD1206", "Designator": "C5", "PartNumber": "PN1004", "Fitted": "Fitted"},
            {"Value": "3.3nH", "Voltage": "", "Quantity": 10, "Package": "SMD0603", "Designator": "D20", "PartNumber": "PN1005", "Fitted": "Not Fitted"},
            {"Value": "5mF", "Voltage": "50V", "Quantity": 4, "Package": "SMD0805", "Designator": "SB2", "PartNumber": "PN1006", "Fitted": "Fitted"},
            {"Value": "100R", "Voltage": "", "Quantity": 8, "Package": "SMD1206", "Designator": "VT3", "PartNumber": "PN1007", "Fitted": "Fitted"},
            {"Value": "22uF", "Voltage": "25V", "Quantity": 6, "Package": "SMD0603", "Designator": "FU1", "PartNumber": "PN1008", "Fitted": "Not Fitted"},
            {"Value": "4.7k", "Voltage": "", "Quantity": 12, "Package": "SMD1206", "Designator": "S15", "PartNumber": "PN1009", "Fitted": "Fitted"},
            {"Value": "B123", "Voltage": "5V", "Quantity": 7, "Package": "SMD0805", "Designator": "X1", "PartNumber": "PN1010", "Fitted": "Fitted"}
        ])
        print("Using the default sample data.")
        df_sorted = sort_dataframe(df)
        # For the example, write files in the current working directory.
        excel_filename = "sorted_output.xlsx"
        pdf_filename = "sorted_output.pdf"
        export_to_excel(df_sorted, excel_filename)
        export_to_pdf(df_sorted, pdf_filename)
    else:
        print("Invalid mode. Exiting.")

if __name__ == "__main__":
    main()
