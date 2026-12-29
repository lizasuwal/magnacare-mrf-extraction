# MagnaCare In-Network File Extractor

A Python script that converts a MagnaCare Transparency in Coverage in-network rates file (JSON) into a readable Excel workbook.

## Requirements

- Python 3.8 or later
- Libraries in `requirements.txt` (`ijson`, `openpyxl`)

## Setup

```bash
python -m pip install -r requirements.txt
```

## Get the data

1. Open https://clm.magnacare.com/transparency
2. Download the MagnaCare In-Network file and extract it if it is zipped.
3. Place the file in the same folder as `extract_mrf.py`.

## Usage

Full extraction:

```bash
python extract_mrf.py "MagnaCarePPO_In-Network.json" -o magnacare_in_network.xlsx
```


| Option | Description |
|---|---|
| `file` | Input `.json` or `.json.gz` file |
| `-o`, `--output` | Output file name (default `magnacare_in_network.xlsx`) |
| `--codes` | Billing codes to keep in `Rates` |

## Output

### Rates (one row per negotiated price and provider group)

| Column | Meaning |
|---|---|
| `reporting_entity_name` | Entity publishing the file |
| `last_updated_on` | Date the file was last updated |
| `billing_code_type` | Code system, such as CPT or HCPCS |
| `billing_code_type_version` | Version of the code system |
| `billing_code` | Procedure or service code |
| `name` | Short name of the service |
| `description` | Description of the service |
| `negotiation_arrangement` | Payment arrangement, such as `ffs` or `bundle` |
| `provider_group_id` | Key linking to `Providers` |
| `negotiated_type` | How the rate is expressed, such as negotiated, percentage or per diem |
| `negotiated_rate` | Dollar amount or percentage, depending on `negotiated_type` |
| `billing_class` | Such as professional or institutional |
| `setting` | Such as inpatient or outpatient |
| `service_code` | Place of service codes |
| `billing_code_modifier` | Billing code modifiers |
| `expiration_date` | Date the rate expires |
| `additional_information` | Extra notes from the payer |

### Providers (one row per provider group and NPI)

| Column | Meaning |
|---|---|
| `provider_group_id` | Key linking to `Rates` |
| `tin_type` | Type of tax identifier, such as `ein` or `npi` |
| `tin_value` | Tax identifier |
| `business_name` | Provider business name |
| `npi` | National Provider Identifier |

Columns are blank when the source file does not include the field.

## Notes

- Excel allows 1,048,576 rows per sheet, so larger results continue in `Rates_2`, `Providers_2` and so on.
- Large files can take a long time to process.
- `--codes` filters shared provider groups out of `Rates` only; `Providers` still lists all of them.
- Data files and Excel outputs are excluded from Git by `.gitignore`.
