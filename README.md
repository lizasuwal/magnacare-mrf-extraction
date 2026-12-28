# MagnaCare MRF Data Extraction

## Project Overview
This project extracts in-network negotiated rates and healthcare provider information from MagnaCare's Transparency in Coverage JSON file and exports the data into an Excel workbook.

## Technologies Used
- Python
- ijson
- openpyxl

## Features
- Extracts negotiated rate information.
- Extracts provider details such as NPI and TIN.
- Processes large JSON files using streaming.
- Exports data into Excel worksheets.
- Supports filtering by billing codes.

## Installation

Install the required libraries:

```bash
pip install ijson openpyxl
```

## Usage

```bash
python extract_mrf.py MagnaCarePPO_In-Network.json -o magnacare_in_network.xlsx
```


## Output
The generated Excel workbook contains two worksheets:

- **Rates:** Negotiated rates and billing information.
- **Providers:** Provider details, including NPI and TIN.
