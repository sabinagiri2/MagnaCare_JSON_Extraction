# MagnaCare JSON Extraction

## GitHub Releases

- [Version 1.0]https://github.com/sabinagiri2/MagnaCare_JSON_Extraction/releases/tag/v1.0
- [Version 2.0]https://github.com/sabinagiri2/MagnaCare_JSON_Extraction/releases/tag/v2.0

## 1. Project Overview

Extracted and validated in-network provider rate data from the MagnaCare PPO JSON file.

| Field | Value |
|---|---|
| Reporting Entity Name | MagnaCare PPO |
| Reporting Entity Type | Health Insurance Issuer |
| Last Updated On | 2026-12-16 |
| Version | 2.0.368 |
| Source File | MagnaCarePPO_In-Network.json |
| Source File Size | 451.46 MB |
| Provider Reference Count | 621 |
| In-Network Source Records | 35,194 |
| Extracted Rate Rows | 5,909,607 |

## 2. Technologies Used

| Technology | Version / Purpose |
|---|---|
| Python | 3.15.2 |
| ijson | 3.6.0 – Streaming JSON parsing |
| XlsxWriter | 3.3.7 – Excel generation |
| OpenPyXL | 3.1.5 – Excel validation |
| Git | Version control |
| GitHub | Repository hosting |
| Microsoft Excel | Output inspection |

## 3. Project Structure

```text
MagnaCare_JSON_Extraction/
├── input/
│   └── MagnaCarePPO_In-Network.json
├── output/
│   └── MagnaCare_In_Network_Extract.xlsx
├── tests/
│   ├── check_business_name.py
│   ├── check_excel_missing_values.py
│   └── check_service_code_source.py
├── extract_magnacare.py
├── requirements.txt
├── .gitignore
└── README.md
```

## 4. Extraction Strategy

- Used `ijson` for streaming JSON processing.
- Used XlsxWriter with `constant_memory=True`.
- Expanded negotiated rates and provider references into Excel rows.
- Split rate data across multiple worksheets to respect Excel's maximum row limit.

### Extraction Results

| Worksheet | Data Rows |
|---|---:|
| In_Network_Rates_1 | 1,048,575 |
| In_Network_Rates_2 | 1,048,575 |
| In_Network_Rates_3 | 1,048,575 |
| In_Network_Rates_4 | 1,048,575 |
| In_Network_Rates_5 | 1,048,575 |
| In_Network_Rates_6 | 666,732 |
| **Total** | **5,909,607** |

## 5. Excel Workbook Structure and Headers

The output workbook contains 9 worksheets.

### 5.1 Summary

| Column Header | Description |
|---|---|
| Field | Metadata field name |
| Value | Corresponding field value |

### 5.2 Provider_Reference_Groups

| Column Header | Description |
|---|---|
| Provider_Group_ID | Provider group reference ID |
| Network_Name | Network name |
| Provider_Group_Count | Number of provider groups |

**Data Rows:** 621

### 5.3 Provider_NPI_TIN_Map

| Column Header | Description |
|---|---|
| Provider_Group_ID | Provider group reference ID |
| NPI | National Provider Identifier |
| TIN_Type | Tax Identification Number type |
| TIN_Value | Tax Identification Number value |
| Business_Name | Provider business or organization name |

**Data Rows:** 202,441

### 5.4 In_Network_Rates_1 to In_Network_Rates_6

All six rate worksheets contain the same 14 column headers.

| Column Header | Description |
|---|---|
| Source_Record_Number | Original in-network record number |
| Negotiation_Arrangement | Negotiation arrangement type |
| Name | Network or plan name |
| Billing_Code_Type | Billing code type |
| Billing_Code_Type_Version | Billing code version |
| Billing_Code | Billing code value |
| Description | Service or billing code description |
| Provider_Reference_ID | Provider reference group ID |
| Setting | Service setting |
| Negotiated_Type | Type of negotiated rate |
| Negotiated_Rate | Negotiated price or rate |
| Expiration_Date | Rate expiration date |
| Service_Code | Service code information |
| Billing_Class | Billing class information |

**Total Extracted Rate Rows:** 5,909,607

## 6. Data Validation

### 6.1 Missing Values in Excel

| Worksheet | Column | Missing Values |
|---|---|---:|
| Provider_NPI_TIN_Map | Business_Name | 17,304 |
| In_Network_Rates_6 | Service_Code | 63,062 |

All other audited columns contained zero missing values.

### 6.2 Business Name Source Validation

| Check | Count |
|---|---:|
| Total TIN Records | 41,688 |
| Missing business_name keys in JSON | 16,280 |
| Null business_name | 0 |
| Empty business_name | 0 |
| Expected Missing Excel Rows | 17,304 |
| Actual Missing Excel Rows | 17,304 |

**Result:** Expected and actual missing Excel row counts matched.

### 6.3 Service Code Source Validation

| Check | Count |
|---|---:|
| Missing service_code keys in JSON | 40,474 |
| Null service_code | 0 |
| Empty service_code | 0 |
| Expected Missing Excel Rows | 63,062 |
| Actual Missing Excel Rows | 63,062 |

**Result:** Expected and actual missing Excel row counts matched.

*Note: Source missing-key counts and Excel missing-row counts differ because one source record can expand into multiple Excel rows through provider-reference and negotiated-price expansion.*

### 6.4 Validation Scripts

| Script | Purpose |
|---|---|
| check_excel_missing_values.py | Checks missing values across Excel worksheets |
| check_business_name.py | Validates Business_Name missing values against source JSON |
| check_service_code_source.py | Validates Service_Code missing values against source JSON |

## 7. Version 2.0 – Excel Numeric Mapping Updates

Version 2.0 includes numeric mapping updates to existing Excel columns. The existing workbook structure and worksheet names are preserved.

### 7.1 Confirmed Numeric Mappings

The following values were confirmed in the updated Excel data:

| Excel Column | Original Value | Updated Numeric Value |
|---|---|---:|
| Negotiation_Arrangement | ffs | 1 |
| Negotiated_Type | negotiated | 1 |
| Billing_Class | professional | 2 |
| TIN_Type | EIN | 1 |
| TIN_Type | NPI | 2 |

Only the values confirmed in the extracted data are listed above.

### 7.2 Workbook Structure

- Preserved the existing 9 worksheets.
- Kept the existing column headers.
- Updated the applicable values in the existing Excel columns.
- Preserved the extracted provider and negotiated-rate records.
- No additional worksheet was introduced for the numeric mappings.

## 8. Installation and Setup

### Clone Repository

```powershell
clone repo link
MagnaCare_JSON_Extraction.git
cd MagnaCare_JSON_Extraction
```

### Create Virtual Environment

```powershell
python -m venv .venv
```

### Activate Virtual Environment

```powershell
.\.venv\Scripts\Activate.ps1
```

### Install Dependencies

```powershell
python -m pip install -r requirements.txt
```

### Verify Dependencies

```powershell
python -m pip check
```

### Create Input and Output Folders

```powershell
New-Item -ItemType Directory -Force input, output
```

Place the authorized source JSON file inside the `input` folder:

`input/MagnaCarePPO_In-Network.json`

## 9. Execution

### Run Extraction

```powershell
python extract_magnacare.py
```

### Run Excel Missing Value Check

```powershell
python tests/check_excel_missing_values.py
```

### Run Business Name Source Validation

```powershell
python tests/check_business_name.py
```

### Run Service Code Source Validation

```powershell
python tests/check_service_code_source.py
```

## 10. Requirements

Dependencies are maintained in `requirements.txt`.

```text
ijson==3.6.0
xlsxwriter==3.3.7
openpyxl==3.1.5
et_xmlfile==2.0.0
```

