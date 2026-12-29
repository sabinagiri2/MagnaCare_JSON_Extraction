# MagnaCare JSON Extraction and Data QC

## 1. Project Overview

Extracted and validated in-network provider rate data from the MagnaCare PPO JSON file.

| Field | Value |
|---|---|
| Reporting Entity | MagnaCare PPO |
| Entity Type | Health Insurance Issuer |
| Last Updated | 2026-12-16 |
| Version | 2.0.368 |
| Source File Size | 451.46 MB |
| Provider References | 621 |
| In-Network Source Records | 35,194 |
| Extracted Rate Rows | 5,909,607 |

## 2. Technologies Used

- Python 3.15.2
- ijson 3.6.0
- XlsxWriter 3.3.7
- OpenPyXL 3.1.5
- Git and GitHub
- Microsoft Excel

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
- Split rate data across multiple worksheets to respect Excel's row limit.

| Worksheet | Data Rows |
|---|---:|
| In_Network_Rates_1 | 1,048,575 |
| In_Network_Rates_2 | 1,048,575 |
| In_Network_Rates_3 | 1,048,575 |
| In_Network_Rates_4 | 1,048,575 |
| In_Network_Rates_5 | 1,048,575 |
| In_Network_Rates_6 | 666,732 |
| **Total** | **5,909,607** |

## 5. Excel Workbook Structure

The output workbook contains 9 worksheets:

- `Summary` – source and extraction information.
- `Provider_Reference_Groups` – provider group information.
- `Provider_NPI_TIN_Map` – provider NPI, TIN and business name information.
- `In_Network_Rates_1` to `In_Network_Rates_6` – extracted negotiated rate information.

## 6. Data Quality Control

QC scripts were used to check missing values and compare Excel results with the source JSON.

| Worksheet | Field | Missing Values |
|---|---|---:|
| Provider_NPI_TIN_Map | Business_Name | 17,304 |
| In_Network_Rates_6 | Service_Code | 63,062 |

All other audited fields contained zero missing values.

### Source Validation

**Business Name**
- Missing `business_name` keys in source: 16,280
- Expected missing Excel rows: 17,304
- Actual missing Excel rows: 17,304
- Result: Count matched.

**Service Code**
- Missing `service_code` keys in source: 40,474
- Expected missing Excel rows: 63,062
- Actual missing Excel rows: 63,062
- Result: Count matched.

The missing values were also found to be absent from the corresponding source JSON fields.

## 7. Installation and Setup

Clone the repository:

```powershell
git clone https://github.com/sabinagiri2/MagnaCare_JSON_Extraction.git
cd MagnaCare_JSON_Extraction
```

Create and activate the virtual environment:

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
```

Install dependencies:

```powershell
python -m pip install -r requirements.txt
python -m pip check
```

Create input and output folders:

```powershell
New-Item -ItemType Directory -Force input, output
```

Place the authorized source JSON file inside the `input` folder with the expected filename:

`MagnaCarePPO_In-Network.json`

## 8. Execution

Run the extraction script:

```powershell
python extract_magnacare.py
```

Run QC scripts:

```powershell
python tests/check_excel_missing_values.py
python tests/check_business_name.py
python tests/check_service_code_source.py
```

## 9. Requirements

ijson==3.6.0
xlsxwriter==3.3.7
openpyxl==3.1.5
et_xmlfile==2.0.0
