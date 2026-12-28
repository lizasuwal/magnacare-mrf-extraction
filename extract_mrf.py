"""Convert a CMS Transparency in Coverage in-network file (.json or .json.gz) to Excel.

Sheets: Rates (one row per negotiated price) and Providers (one row per group/NPI).
Join the two on provider_group_id. The file is streamed, so large files fit in memory.

Usage: python extract_mrf.py FILE [-o out.xlsx] [--codes 99213 99214]
"""
import argparse, gzip, json, urllib.request

import ijson
from openpyxl import Workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Font

MAX_ROWS = 1_048_576  # Excel's per-sheet limit, header included

RATE_COLS = ["reporting_entity_name", "last_updated_on", "billing_code_type",
             "billing_code_type_version", "billing_code", "name", "description",
             "negotiation_arrangement", "provider_group_id", "negotiated_type",
             "negotiated_rate", "billing_class", "setting", "service_code",
             "billing_code_modifier", "expiration_date", "additional_information"]
PROVIDER_COLS = ["provider_group_id", "tin_type", "tin_value", "business_name", "npi"]


def open_file(path):
    with open(path, "rb") as f:
        gzipped = f.read(2) == b"\x1f\x8b"
    return gzip.open(path, "rb") if gzipped else open(path, "rb")


def clean(value):
    if isinstance(value, list):
        value = ", ".join(map(str, value))
    if isinstance(value, str):
        value = ILLEGAL_CHARACTERS_RE.sub("", value)
        # keep text that starts with "=" from being read as a formula
        return "'" + value if value.startswith("=") else value
    return value


class Sheet:
    """Write-only sheet that rolls over to a new tab when full."""
    def __init__(self, wb, title, cols):
        self.wb, self.title, self.cols, self.part = wb, title, cols, 0
        self._new()

    def _new(self):
        self.part += 1
        name = self.title if self.part == 1 else f"{self.title}_{self.part}"
        self.ws = self.wb.create_sheet(name)
        self.ws.freeze_panes = "A2"
        header = []
        for col in self.cols:
            cell = WriteOnlyCell(self.ws, value=col)
            cell.font = Font(name="Arial", bold=True)
            header.append(cell)
        self.ws.append(header)
        self.rows = 1

    def add(self, record):
        if self.rows >= MAX_ROWS:
            self._new()
        self.ws.append([clean(record.get(c)) for c in self.cols])
        self.rows += 1


def add_providers(sheet, group_id, groups):
    for group in groups:
        tin = group.get("tin", {})
        for npi in group.get("npi", []):
            sheet.add({"provider_group_id": group_id, "tin_type": tin.get("type"),
                       "tin_value": str(tin.get("value", "")),
                       "business_name": tin.get("business_name"), "npi": str(npi)})


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("file")
    ap.add_argument("-o", "--output", default="magnacare_in_network.xlsx")
    ap.add_argument("--codes", nargs="*", help="only keep these billing codes")
    args = ap.parse_args()
    codes = set(args.codes or [])

    wb = Workbook(write_only=True)
    rates = Sheet(wb, "Rates", RATE_COLS)
    providers = Sheet(wb, "Providers", PROVIDER_COLS)

    header = {}
    with open_file(args.file) as f:
        for prefix, event, value in ijson.parse(f):
            if prefix in ("reporting_entity_name", "last_updated_on"):
                header[prefix] = value

    # Shared provider groups (may sit before or after in_network)
    with open_file(args.file) as f:
        for ref in ijson.items(f, "provider_references.item", use_float=True):
            groups = ref.get("provider_groups")
            if groups is None and ref.get("location"):
                with urllib.request.urlopen(ref["location"], timeout=60) as resp:
                    raw = resp.read()
                if raw[:2] == b"\x1f\x8b":
                    raw = gzip.decompress(raw)
                groups = json.loads(raw)["provider_groups"]
            add_providers(providers, str(ref["provider_group_id"]), groups or [])

    inline = 0
    with open_file(args.file) as f:
        for item in ijson.items(f, "in_network.item", use_float=True):
            if codes and str(item.get("billing_code")) not in codes:
                continue
            for rate in item.get("negotiated_rates", []):
                ids = [str(i) for i in rate.get("provider_references", [])]
                if rate.get("provider_groups"):
                    inline += 1
                    ids.append(f"inline-{inline}")
                    add_providers(providers, ids[-1], rate["provider_groups"])
                for price in rate.get("negotiated_prices", []):
                    for group_id in ids or [None]:
                        rates.add({**header, **item, **price, "provider_group_id": group_id})

    wb.save(args.output)
    print(f"Saved {args.output}")


if __name__ == "__main__":
    main()
