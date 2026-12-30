# MagnaCare In-Network Extraction

A Python script that extracts the MagnaCare PPO in-network machine-readable file (JSON) into a scrubbed Excel workbook.

## Requirements

- Python 3.8 or later
- `ijson` and `openpyxl` (listed in `requirements.txt`)

## Setup

```bash
python -m pip install -r requirements.txt
```

## Input

1. Open https://clm.magnacare.com/transparency
2. Download the MagnaCare In-Network file and extract it if it is zipped.
3. Place the file in the same folder as `extract_mrf.py`.

## Usage

Full extraction:

```bash
python extract_mrf.py "MagnaCarePPO_In-Network.json" -o magnacare_in_network.xlsx
```

## Output

The `PR` (provider) and `NR` (negotiated rate) sheets are linked by `provider_group_id`.

### PR

| Column | Meaning |
|---|---|
| `provider_group_id` | Provider group key |
| `npi` | National Provider Identifier |
| `tinT` | TIN type code |
| `tin` | Tax identification number |

### NR

| Column | Meaning |
|---|---|
| `provider_group_id` | Provider group key |
| `bC` | Billing code |
| `bCT` | Billing code type (CPT, HCPCS, MS-DRG, RC and so on) |
| `bCls` | Billing class code |
| `bCModifier` | Billing code modifier |
| `svcCode` | Place of service code |
| `negT` | Negotiated type code |
| `negR` | Negotiated rate |
| `negA` | Negotiation arrangement code |

## Code mappings

| Field | Codes |
|---|---|
| `bCls` | 1 = institutional, 2 = professional |
| `negA` | 1 = ffs, 2 = bundle, 3 = capitation |
| `negT` | 1 = negotiated, 2 = derived, 3 = fee schedule, 4 = percentage, 5 = per diem |
| `tinT` | 1 = EIN (9 digits), 2 = NPI (10 digits) |

## Scrubbing rules

- Exact duplicate rows are removed.
- Empty values are written as `null`.
- Hyphens are removed from TINs, and leading zeros are restored.
- Multiple modifiers or service codes are comma-separated in one cell.
- Values not covered by the mappings are kept as they are and reported at the end of the run.

## Notes

- `negR` is a percentage, not a dollar amount, when `negT` is 4.
- Excel allows 1,048,576 rows per sheet, so larger results continue in `PR_2`, `NR_2` and so on.
- Large files can take a long time to process.