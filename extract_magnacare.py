
import os
import json
import ijson
import xlsxwriter
from decimal import Decimal

INPUT_FILE = "input/MagnaCarePPO_In-Network.json"
OUTPUT_FILE = "output/MagnaCare_In_Network_Extract.xlsx"

EXCEL_MAX_ROWS = 1048576

os.makedirs("output", exist_ok=True)

workbook = xlsxwriter.Workbook(
    OUTPUT_FILE,
    {"constant_memory": True}
)

header_format = workbook.add_format({
    "bold": True,
    "bg_color": "#D9EAF7",
    "border": 1
})


def safe_value(value):
    if value is None:
        return ""

    if isinstance(value, Decimal):
        return float(value)

    if isinstance(value, (dict, list)):
        return json.dumps(
            value,
            ensure_ascii=False,
            default=str
        )

    return value


def create_sheet(name, headers):
    sheet = workbook.add_worksheet(name)

    sheet.freeze_panes(1, 0)
    sheet.write_row(0, 0, headers, header_format)
    sheet.autofilter(0, 0, 0, len(headers) - 1)

    for col, header in enumerate(headers):
        sheet.set_column(
            col, col,
            min(max(len(header) + 3, 15), 30)
        )

    return sheet


def write_row(sheet, row_number, values):
    sheet.write_row(
        row_number,
        0,
        [safe_value(value) for value in values]
    )


# 1. Source metadata

metadata = {}

with open(INPUT_FILE, "rb") as file:
    for field in [
        "reporting_entity_name",
        "reporting_entity_type",
        "last_updated_on",
        "version"
    ]:
        file.seek(0)
        metadata[field] = next(
            ijson.items(file, field),
            ""
        )

summary_sheet = create_sheet(
    "Summary",
    ["Field", "Value"]
)

summary_rows = [
    ["Reporting Entity Name", metadata["reporting_entity_name"]],
    ["Reporting Entity Type", metadata["reporting_entity_type"]],
    ["Last Updated On", metadata["last_updated_on"]],
    ["Version", metadata["version"]],
    ["Source File", os.path.basename(INPUT_FILE)]
]

for row_number, values in enumerate(summary_rows, start=1):
    write_row(summary_sheet, row_number, values)


# 2. Provider reference groups and NPI/TIN

group_headers = [
    "Provider_Group_ID",
    "Network_Name",
    "Provider_Group_Count"
]

provider_headers = [
    "Provider_Group_ID",
    "NPI",
    "TIN_Type",
    "TIN_Value",
    "Business_Name"
]

group_sheet = create_sheet(
    "Provider_Reference_Groups",
    group_headers
)

provider_sheet = create_sheet(
    "Provider_NPI_TIN_Map",
    provider_headers
)

group_row = 1
provider_row = 1
provider_reference_count = 0

with open(INPUT_FILE, "rb") as file:

    for reference in ijson.items(
        file, "provider_references.item"
    ):

        provider_reference_count += 1

        group_id = reference.get("provider_group_id", "")
        network_names = reference.get("network_name", [])
        provider_groups = reference.get("provider_groups", [])

        write_row(
            group_sheet,
            group_row,
            [
                group_id,
                ", ".join(str(x) for x in network_names),
                len(provider_groups)
            ]
        )

        group_row += 1

        for provider_group in provider_groups:

            tin = provider_group.get("tin", {})

            for npi in provider_group.get("npi", []):

                write_row(
                    provider_sheet,
                    provider_row,
                    [
                        group_id,
                        npi,
                        tin.get("type", ""),
                        tin.get("value", ""),
                        tin.get("business_name", "")
                    ]
                )

                provider_row += 1


# 3. In-network negotiated rates

rate_headers = [
    "Source_Record_Number",
    "Negotiation_Arrangement",
    "Name",
    "Billing_Code_Type",
    "Billing_Code_Type_Version",
    "Billing_Code",
    "Description",
    "Provider_Reference_ID",
    "Setting",
    "Negotiated_Type",
    "Negotiated_Rate",
    "Expiration_Date",
    "Service_Code",
    "Billing_Class"
]

sheet_number = 1

rate_sheet = create_sheet(
    "In_Network_Rates",
    rate_headers
)

rate_row = 1
source_record_count = 0
rate_row_count = 0


def next_rate_sheet():
    global sheet_number, rate_sheet, rate_row

    sheet_number += 1

    rate_sheet = create_sheet(
        f"In_Network_Rates_{sheet_number}",
        rate_headers
    )

    rate_row = 1


with open(INPUT_FILE, "rb") as file:

    for record in ijson.items(file, "in_network.item"):

        source_record_count += 1

        common_data = [
            source_record_count,
            record.get("negotiation_arrangement", ""),
            record.get("name", ""),
            record.get("billing_code_type", ""),
            record.get("billing_code_type_version", ""),
            record.get("billing_code", ""),
            record.get("description", "")
        ]

        for negotiated_rate in record.get("negotiated_rates", []):

            provider_ids = negotiated_rate.get(
                "provider_references", []
            )

            negotiated_prices = negotiated_rate.get(
                "negotiated_prices", []
            )

            if not provider_ids:
                provider_ids = [""]

            for price in negotiated_prices:

                service_codes = price.get("service_code", [])

                service_code_text = ", ".join(
                    str(code) for code in service_codes
                )

                for provider_id in provider_ids:

                    if rate_row >= EXCEL_MAX_ROWS:
                        next_rate_sheet()

                    values = common_data + [
                        provider_id,
                        price.get("setting", ""),
                        price.get("negotiated_type", ""),
                        price.get("negotiated_rate", ""),
                        price.get("expiration_date", ""),
                        service_code_text,
                        price.get("billing_class", "")
                    ]

                    write_row(rate_sheet, rate_row, values)

                    rate_row += 1
                    rate_row_count += 1

        if source_record_count % 1000 == 0:
            print(
                f"Processed {source_record_count} source records; "
                f"{rate_row_count} rate rows extracted."
            )


# 4. Summary counts

summary_sheet.write_row(
    len(summary_rows) + 1,
    0,
    ["Provider Reference Count", provider_reference_count]
)

summary_sheet.write_row(
    len(summary_rows) + 2,
    0,
    ["In-Network Source Records", source_record_count]
)

summary_sheet.write_row(
    len(summary_rows) + 3,
    0,
    ["Extracted Rate Rows", rate_row_count]
)

summary_sheet.write_row(
    len(summary_rows) + 4,
    0,
    ["Rate Worksheet Count", sheet_number]
)

workbook.close()

print("\nExtraction completed successfully!")
print("Output file:", OUTPUT_FILE)
print("Provider references:", provider_reference_count)
print("In-network source records:", source_record_count)
print("Extracted rate rows:", rate_row_count)
print("Rate worksheets:", sheet_number)
