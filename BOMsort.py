import os
import re
import sys
from xml.sax.saxutils import escape
import pandas as pd
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph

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

HELPER_COLUMNS = [
    "source_row",
    "empty_partnumber_flag",
    "fitted_flag",
    "d_order",
    "d_prefix",
    "v_group",
    "v_val",
]

REQUIRED_COLUMNS = {"Value", "Voltage", "Quantity", "Package", "Designator", "PartNumber", "Fitted"}

def designator_key(designator):
    """
    Extracts a sorting key for the designator.
    It extracts the prefix (letters until the first digit) and any following numeric value.
    If the prefix is in the CUSTOM_ORDER mapping then its order is used;
    otherwise, a default value (14) is assigned so that unknown prefixes come last.
    """
    if pd.isna(designator):
        designator = ""
    designator = str(designator).strip()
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
    if pd.isna(val):
        return (1, "")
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
    Additional columns are preserved and sorted together with their rows.
    """
    try:
        df = pd.read_excel(filepath)
        if not REQUIRED_COLUMNS.issubset(set(df.columns)):
            print(f"Warning: File {filepath} may not have the expected columns.")
        return df
    except Exception as e:
        print(f"Error reading {filepath}: {e}")
        return None

def normalize_cell(value):
    """
    Converts BOM cell values to a clean string for comparisons and reporting.
    """
    if pd.isna(value):
        return ""
    return str(value).strip()

def value_has_multiple_entries(value_text):
    """
    Detects whether a Value cell contains multiple comma-separated entries.
    A decimal-comma number such as '1,2uF' is treated as a single value.
    """
    text = normalize_cell(value_text)
    if "," not in text:
        return False
    if re.fullmatch(r"\d+,\d+[A-Za-z%Ωµμ/-]*", text):
        return False
    return True

def summarize_component_counts(df_sorted):
    """
    Calculates total component counts from the Quantity column.
    Returns totals for all components, Fitted, and Not Fitted rows.
    """
    quantities = pd.to_numeric(df_sorted["Quantity"], errors="coerce").fillna(0)
    fitted_values = df_sorted["Fitted"].apply(normalize_cell)
    fitted_total = quantities[fitted_values.eq("Fitted")].sum()
    not_fitted_total = quantities[fitted_values.eq("Not Fitted")].sum()
    total_components = quantities.sum()
    return total_components, fitted_total, not_fitted_total

def format_quantity_total(value):
    """
    Formats a quantity total for display.
    """
    if pd.isna(value):
        return "0"
    if float(value).is_integer():
        return str(int(value))
    return f"{float(value):g}"

def format_pdf_cell(value, wrap_style=None):
    """
    Formats a PDF table cell and wraps long text when it exceeds 50 characters.
    """
    text = normalize_cell(value)
    if len(text) > 50:
        return Paragraph(escape(text), wrap_style)
    return text

def build_issue_report(df_sorted):
    """
    Builds a list of BOM data issues without changing the sorting result.
    Returns a tuple (issues, total_rows) where issues is a list of dictionaries.
    """
    issues = []
    total_rows = len(df_sorted)

    # Empty PartNumber rows must be reported and sort to the very top.
    for sorted_row, (_, row) in enumerate(df_sorted.iterrows(), start=2):
        part_number = normalize_cell(row.get("PartNumber"))
        if part_number == "":
            issues.append({
                "issue": "Empty PartNumber",
                "unsorted_row": int(row["source_row"]),
                "sorted_row": sorted_row,
                "partnumber": "<empty>",
            })

    # Duplicate PartNumbers are checked separately inside the fitted and not fitted groups.
    fitted_values = df_sorted["Fitted"].apply(normalize_cell)
    for fitted_state in ["Fitted", "Not Fitted"]:
        group_mask = fitted_values.eq(fitted_state)
        group_part_numbers = df_sorted.loc[group_mask, "PartNumber"].apply(normalize_cell)
        duplicate_mask = group_part_numbers.ne("") & group_part_numbers.duplicated(keep=False)
        group_indices = df_sorted.index[group_mask]
        for idx, is_duplicate in zip(group_indices, duplicate_mask):
            if not is_duplicate:
                continue
            row = df_sorted.loc[idx]
            issues.append({
                "issue": f"Duplicate PartNumber within {fitted_state}",
                "unsorted_row": int(row["source_row"]),
                "sorted_row": int(idx) + 2,
                "partnumber": normalize_cell(row.get("PartNumber")),
            })

    # Rows with multiple values in the specified fields.
    for column in ["Value", "Voltage", "Package"]:
        if column == "Value":
            mask = df_sorted[column].apply(value_has_multiple_entries)
        else:
            mask = df_sorted[column].apply(lambda x: "," in normalize_cell(x))

        for idx, row in df_sorted.iterrows():
            if not mask.iloc[idx]:
                continue
            issues.append({
                "issue": f"Multiple entries in {column}",
                "unsorted_row": int(row["source_row"]),
                "sorted_row": int(idx) + 2,
                "partnumber": normalize_cell(row.get("PartNumber")) or "<empty>",
            })

    return issues, total_rows

def print_issue_report(df_sorted):
    """
    Prints the issue summary for a sorted BOM table.
    """
    issues, total_rows = build_issue_report(df_sorted)
    total_components, fitted_total, not_fitted_total = summarize_component_counts(df_sorted)
    print(f"Table rows: {total_rows}")
    print(
        "Total components: "
        f"{format_quantity_total(total_components)} "
        f"(Fitted: {format_quantity_total(fitted_total)}, "
        f"Not Fitted: {format_quantity_total(not_fitted_total)})"
    )
    print(f"Issues found: {len(issues)}")
    if not issues:
        print("No issues were found in this table.")
        return

    print("Warning: issues were found in this table.")
    for issue in issues:
        print(
            f"- {issue['issue']}: unsorted row {issue['unsorted_row']}, "
            f"sorted row {issue['sorted_row']}, PartNumber {issue['partnumber']}"
        )

def sort_dataframe(df):
    """
    Sorts the DataFrame following these priorities:
    1. Rows with an empty PartNumber are moved to the very top.
    2. Rows where Fitted is "Not Fitted" are moved to the end.
    3. Sorted by Designator using a custom key based on the letter prefix only.
    4. Then sorted by Package alphabetically.
    5. Finally, rows are sorted by Value numerically (if the Value begins with a number).
    """
    df = df.copy()
    df["source_row"] = range(2, len(df) + 2)

    # Empty PartNumber rows must take precedence over all other sort rules.
    df["empty_partnumber_flag"] = df["PartNumber"].apply(lambda x: 0 if normalize_cell(x) == "" else 1)

    # 1. Fitted flag: 0 for fitted rows, 1 for "Not Fitted"
    df["fitted_flag"] = df["Fitted"].apply(lambda x: 1 if x == "Not Fitted" else 0)

    # 2. Process Designator column:
    df["d_order"] = df["Designator"].apply(lambda x: designator_key(x)[0])
    df["d_prefix"] = df["Designator"].apply(lambda x: designator_key(x)[1])

    # 3. Process Value column:
    # The parse_value function returns a tuple: (group, numeric_value or string)
    value_keys = df["Value"].apply(parse_value)
    df["v_group"] = value_keys.apply(lambda x: x[0])
    df["v_val"] = value_keys.apply(lambda x: x[1])

    # 4. Now perform the sort:
    df_sorted = df.sort_values(
        by=["empty_partnumber_flag", "fitted_flag", "d_order", "d_prefix", "Package", "v_group", "v_val"],
        ascending=[True, True, True, True, True, True, True],
        kind="mergesort"
    ).reset_index(drop=True)
    return df_sorted

def export_to_excel(df, filepath):
    """
    Exports the sorted DataFrame to an Excel file.
    The helper columns used for sorting are dropped.
    The file at filepath is overwritten.
    """
    cols_to_drop = [col for col in HELPER_COLUMNS if col in df.columns]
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
    cols_to_drop = [col for col in HELPER_COLUMNS if col in df.columns]
    df_export = df.drop(columns=cols_to_drop)

    styles = getSampleStyleSheet()
    wrap_style = ParagraphStyle(
        "BOMWrapCell",
        parent=styles["BodyText"],
        fontName="Helvetica",
        fontSize=6,
        leading=7,
        alignment=1,
        splitLongWords=1,
    )

    # Prepare data for table (convert header and rows to string lists)
    data = [list(df_export.columns)]
    for _, row in df_export.iterrows():
        data.append([format_pdf_cell(item, wrap_style) for item in row.tolist()])

    pdf = SimpleDocTemplate(filepath, pagesize=landscape(A4))
    table = Table(data)

    # Create a base style for the table.
    style = TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.lightgrey),  # header row
        ('GRID', (0, 0), (-1, -1), 0.5, colors.black),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, -1), 6),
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
    print_issue_report(df_sorted)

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
        print_issue_report(df_sorted)
    else:
        print("Invalid mode. Exiting.")

if __name__ == "__main__":
    main()
