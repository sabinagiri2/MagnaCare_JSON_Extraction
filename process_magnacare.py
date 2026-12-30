
import os
import tempfile
from openpyxl import load_workbook
import xlsxwriter


INPUT_FILE = "output/MagnaCare_In_Network_Extract.xlsx"

MAPPINGS = {
    "Negotiation_Arrangement": {
        "ffs": 1,
        "bundle": 2,
        "capitation": 3
    },
    "Negotiated_Type": {
        "negotiated": 1,
        "derived": 2,
        "fee schedule": 3,
        "percentage": 4,
        "per diem": 5
    },
    "Billing_Class": {
        "institutional": 1,
        "professional": 2
    },
    "TIN_Type": {
        "ein": 1,
        "npi": 2
    }
}


def safe_value(value):
    if value is None:
        return ""

    return value


def apply_mapping(column_name, value):
    if not isinstance(value, str):
        return value

    mapping = MAPPINGS.get(column_name, {})
    normalized_value = value.strip().lower()

    return mapping.get(normalized_value, value)


def process_workbook():

    if not os.path.exists(INPUT_FILE):
        raise FileNotFoundError(
            f"Workbook not found: {INPUT_FILE}"
        )

    temp_fd, temp_path = tempfile.mkstemp(
        prefix="MagnaCare_Update_",
        suffix=".xlsx",
        dir=tempfile.gettempdir()
    )

    os.close(temp_fd)

    source_workbook = None
    output_workbook = None

    mapping_counts = {
        column: 0
        for column in MAPPINGS
    }

    try:
        print("Opening existing extracted workbook...")

        source_workbook = load_workbook(
            INPUT_FILE,
            read_only=True,
            data_only=True
        )

        output_workbook = xlsxwriter.Workbook(
            temp_path,
            {
                "constant_memory": True,
                "strings_to_formulas": False,
                "strings_to_urls": False
            }
        )

        header_format = output_workbook.add_format({
            "bold": True,
            "bg_color": "#D9EAF7",
            "border": 1
        })

        original_sheet_names = source_workbook.sheetnames.copy()

        for source_sheet in source_workbook.worksheets:

            print(f"\nProcessing worksheet: {source_sheet.title}")

            rows = source_sheet.iter_rows(values_only=True)
            headers = next(rows, None)

            if headers is None:
                continue

            headers = list(headers)

            output_sheet = output_workbook.add_worksheet(
                source_sheet.title
            )

            output_sheet.freeze_panes(1, 0)

            output_sheet.autofilter(
                0, 0, 0, len(headers) - 1
            )

            output_sheet.write_row(
                0, 0, headers, header_format
            )

            for col, header in enumerate(headers):
                output_sheet.set_column(
                    col,
                    col,
                    min(max(len(str(header)) + 3, 15), 30)
                )

            mapping_columns = {
                index: header
                for index, header in enumerate(headers)
                if header in MAPPINGS
            }

            output_row = 1

            for row in rows:

                processed_row = list(row)

                for column_index, column_name in mapping_columns.items():

                    original_value = processed_row[column_index]

                    updated_value = apply_mapping(
                        column_name,
                        original_value
                    )

                    if updated_value != original_value:
                        mapping_counts[column_name] += 1

                    processed_row[column_index] = updated_value

                output_sheet.write_row(
                    output_row,
                    0,
                    [safe_value(value) for value in processed_row]
                )

                output_row += 1

                if output_row % 100000 == 0:
                    print(
                        f"  Processed {output_row - 1} data rows"
                    )

            print(
                f"Completed {source_sheet.title}: "
                f"{output_row - 1} data rows"
            )

        # Finish writing the temporary workbook
        output_workbook.close()
        output_workbook = None

        source_workbook.close()
        source_workbook = None

        # Check that the temporary workbook can be opened
        print("\nChecking updated workbook...")

        check_workbook = load_workbook(
            temp_path,
            read_only=True,
            data_only=True
        )

        try:
            if check_workbook.sheetnames != original_sheet_names:
                raise ValueError("Worksheet structure does not match.")

            for sheet in check_workbook.worksheets:
                first_row = next(
                    sheet.iter_rows(
                        min_row=1,
                        max_row=1,
                        values_only=True
                    ),
                    None
                )

                if first_row is None:
                    raise ValueError(
                        f"Header missing in {sheet.title}"
                    )
        finally:
            check_workbook.close()

        # Replace the original workbook
        os.replace(temp_path, INPUT_FILE)
        temp_path = None

        print("\nWorkbook updated successfully!")
        print(f"Updated file: {INPUT_FILE}")

        print("\nNumeric mapping results:")

        for column, count in mapping_counts.items():
            print(f"{column}: {count} values converted")

    finally:
        if source_workbook is not None:
            source_workbook.close()

        if output_workbook is not None:
            output_workbook.close()

        if temp_path and os.path.exists(temp_path):
            os.remove(temp_path)


if __name__ == "__main__":
    process_workbook()
