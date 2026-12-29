
import ijson

INPUT_FILE = "input/MagnaCarePPO_In-Network.json"

missing_key = 0
null_values = 0
empty_values = 0
expected_missing_excel_rows = 0

with open(INPUT_FILE, "rb") as file:
    records = ijson.items(file, "in_network.item")

    for record in records:
        for negotiated_rate in record.get("negotiated_rates", []):

            provider_references = negotiated_rate.get(
                "provider_references", []
            )

            for price in negotiated_rate.get("negotiated_prices", []):

                if "service_code" not in price:
                    missing_key += 1
                    expected_missing_excel_rows += len(
                        provider_references
                    )

                elif price["service_code"] is None:
                    null_values += 1
                    expected_missing_excel_rows += len(
                        provider_references
                    )

                elif (
                    isinstance(price["service_code"], str)
                    and price["service_code"].strip() == ""
                ):
                    empty_values += 1
                    expected_missing_excel_rows += len(
                        provider_references
                    )

print("Missing service_code key:", missing_key)
print("Null service_code:", null_values)
print("Empty service_code:", empty_values)

print(
    "Expected missing Excel rows:",
    expected_missing_excel_rows
)
