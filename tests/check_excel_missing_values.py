
from openpyxl import load_workbook

EXCEL_FILE = "output/MagnaCare_In_Network_Extract.xlsx"

workbook = load_workbook(
    EXCEL_FILE,
    read_only=True,
    data_only=True
)

for sheet in workbook.worksheets:
    print("\n" + "=" * 60)
    print("SHEET:", sheet.title)
    print("=" * 60)

    rows = sheet.iter_rows(values_only=True)

    headers = next(rows, None)

    if not headers:
        print("Empty worksheet")
        continue

    missing_counts = [0] * len(headers)
    total_rows = 0

    for row in rows:
        total_rows += 1

        for index, value in enumerate(row):
            if value is None or (
                isinstance(value, str) and value.strip() == ""
            ):
                missing_counts[index] += 1

    print("Total data rows:", total_rows)

    for header, count in zip(headers, missing_counts):
        print(f"{header}: {count} missing values")

workbook.close()
