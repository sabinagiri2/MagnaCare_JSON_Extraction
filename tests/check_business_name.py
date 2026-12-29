import ijson

INPUT_FILE = "input/MagnaCarePPO_In-Network.json"

# total_tin = 0
missing_business_name_groups = 0
expected_missing_excel_rows = 0
# null_business_name = 0
# empty_business_name = 0

with open(INPUT_FILE, "rb") as file:
    for reference in ijson.items(file, "provider_references.item"):
        for provider_group in reference.get("provider_groups", []):
            tin = provider_group.get("tin", {})
            

            if "business_name" not in tin:
                missing_business_name_groups += 1
                expected_missing_excel_rows += len(
                    provider_group.get("npi", [])
                )

print("Missing Business Name Groups:",missing_business_name_groups)
print("Expected Missing Excel Rows:",expected_missing_excel_rows)