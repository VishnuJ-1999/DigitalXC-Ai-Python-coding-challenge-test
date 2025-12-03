import pandas as pd
import re
import os

def extract_count_to_text():
    file_path = input("Enter Excel file path: ")
    sheet_name = input("Enter sheet name (press Enter for default): ")

    print("\nEnter the fixed text around the value you want to extract.")
    before_text = input("Enter text BEFORE the value: ")
    after_text = input("Enter text AFTER the value: ")

    print("\nEnter a required word (OPTIONAL).")
    required_word = input("Enter required word (optional): ").strip()

    print("\nEnter full output file path (OPTIONAL).")
    print("If you leave it blank, the file will be saved automatically in Downloads.")
    output_file = input("Output file path: ").strip()


    if not output_file:
        downloads = os.path.join(os.path.expanduser("~"), "Downloads")
        os.makedirs(downloads, exist_ok=True)
        output_file = os.path.join(downloads, "extracted_counts.txt")
        print(f"\nNo output path given. Default path selected:\n{output_file}")

    # Validating folder
    folder = os.path.dirname(output_file)
    try:
        os.makedirs(folder, exist_ok=True)
    except PermissionError:
        print("\n Cannot create or write to this folder. Try Desktop or Documents.")
        return

    
    pattern = re.escape(before_text) + r"(.*?)" + re.escape(after_text)
    regex = re.compile(pattern)

    # Load Excel
    try:
        df = pd.read_excel(file_path) if sheet_name.strip() == "" else pd.read_excel(file_path, sheet_name=sheet_name)
    except Exception as e:
        print(" Error loading Excel:", e)
        return

    extracted = []

    # Scan cells
    for col in df.columns:
        for cell in df[col].astype(str):

            # Optional required word filter
            if required_word:
                if required_word.lower() not in cell.lower():
                    continue

            matches = regex.findall(cell)
            if matches:
                extracted.extend(matches)

    if not extracted:
        print("\n No matches found.")
        return

    counts = pd.Series(extracted).value_counts()

    # ALIGN OUTPUT 
    max_group_length = max(len(str(x)) for x in counts.index)
    max_count_length = max(len(str(c)) for c in counts.values)

    group_col_width = max(max_group_length, 12) + 2
    count_col_width = max(max_count_length, 10) + 2

    header_group = "Group Name".ljust(group_col_width)
    header_count = "Number of Occurrences".ljust(count_col_width)

    # Write output
    try:
        with open(output_file, "w", encoding="utf-8") as f:
            f.write(f"{header_group}{header_count}\n")
            f.write(f"{'-'*group_col_width}{'-'*count_col_width}\n")

            for value, count in counts.items():
                f.write(f"{str(value).ljust(group_col_width)}{str(count).ljust(count_col_width)}\n")

    # exception  handling
    except PermissionError:
        print("\n Permission denied while writing to file.")
        return

    print("\n Results successfully saved!")
    print("Saved to:", output_file)
    print("\nPreview:\n")
    print(counts)


extract_count_to_text()
