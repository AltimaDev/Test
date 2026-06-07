import argparse
import sys

try:
    import pandas as pd
except ImportError:
    print("This script requires pandas. Install it with: pip install pandas openpyxl")
    sys.exit(1)


def read_excel_file(path: str, sheet_name=None):
    if sheet_name is None:
        df = pd.read_excel(path)
    else:
        df = pd.read_excel(path, sheet_name=sheet_name)
    return df


def main():
    parser = argparse.ArgumentParser(description="Read an Excel file and print its contents.")
    parser.add_argument("file", help="Path to the Excel file (.xlsx, .xls)")
    parser.add_argument("-s", "--sheet", help="Sheet name or index to read", default=None)
    args = parser.parse_args()

    try:
        df = read_excel_file(args.file, args.sheet)
    except Exception as error:
        print(f"Error reading Excel file: {error}")
        sys.exit(1)

    print(df.to_string(index=False))


if __name__ == "__main__":
    main()
