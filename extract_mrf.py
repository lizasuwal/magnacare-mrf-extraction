"""Extract a CMS in-network file (.json or .json.gz) to Excel in the scrubbed PR/NR layout.

PR: provider_group_id, npi, tinT, tin
NR: provider_group_id, bC, bCT, bCls, bCModifier, svcCode, negT, negR, negA

Usage: python extract_mrf.py FILE [-o out.xlsx] [--codes 99213 99214]
"""
import argparse, gzip, hashlib, json, urllib.request
from collections import Counter

import ijson
from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE

MAX_ROWS = 1_048_576  # Excel's per-sheet limit, header included

BCLS = {"institutional": 1, "professional": 2}
NEGA = {"ffs": 1, "bundle": 2, "capitation": 3}
NEGT = {"negotiated": 1, "derived": 2, "fee schedule": 3, "percentage": 4, "per diem": 5}
TINT = {"ein": (1, 9), "npi": (2, 10)}  # code, digits

PR_COLS = ["provider_group_id", "npi", "tinT", "tin"]
NR_COLS = ["provider_group_id", "bC", "bCT", "bCls", "bCModifier", "svcCode",
           "negT", "negR", "negA"]

unmapped = Counter()


def open_file(path):
    with open(path, "rb") as f:
        gzipped = f.read(2) == b"\x1f\x8b"
    return gzip.open(path, "rb") if gzipped else open(path, "rb")


def clean(value):
    if value is None or value == "" or value == []:
        return "null"
    if isinstance(value, list):
        value = ",".join(map(str, value))
    if isinstance(value, str):
        value = ILLEGAL_CHARACTERS_RE.sub("", value).strip()
        return "'" + value if value.startswith("=") else value
    return value


def code(table, value, column):
    """Map text to its code; unknown values are kept as they are and reported."""
    key = str(value or "").strip().lower()
    if key in table:
        return table[key]
    unmapped[(column, value)] += 1
    return value


class Sheet:
    """Write-only sheet that drops duplicate rows and rolls over when full."""
    def __init__(self, wb, title, cols):
        self.wb, self.title, self.cols, self.part = wb, title, cols, 0
        self.seen = set()
        self._new()

    def _new(self):
        self.part += 1
        name = self.title if self.part == 1 else f"{self.title}_{self.part}"
        self.ws = self.wb.create_sheet(name)
        self.ws.freeze_panes = "A2"
        self.ws.append(self.cols)
        self.rows = 1

    def add(self, *values):
        row = [clean(v) for v in values]
        key = hashlib.blake2b(repr(row).encode(), digest_size=16).digest()
        if key in self.seen:
            return
        self.seen.add(key)
        if self.rows >= MAX_ROWS:
            self._new()
        self.ws.append(row)
        self.rows += 1


def add_providers(pr, group_id, groups):
    for group in groups:
        tin = group.get("tin", {})
        tin_type = str(tin.get("type", "")).lower()
        value = str(tin.get("value", "")).replace("-", "").strip()
        if tin_type in TINT and value:
            value = value.zfill(TINT[tin_type][1])
        tint = code({k: v[0] for k, v in TINT.items()}, tin.get("type"), "tinT")
        for npi in group.get("npi", []):
            pr.add(group_id, str(npi), tint, value)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("file")
    ap.add_argument("-o", "--output", default="magnacare_in_network.xlsx")
    ap.add_argument("--codes", nargs="*", help="only keep these billing codes")
    args = ap.parse_args()
    codes = set(args.codes or [])

    wb = Workbook(write_only=True)
    pr = Sheet(wb, "PR", PR_COLS)
    nr = Sheet(wb, "NR", NR_COLS)

    print("Reading provider groups...", flush=True)
    with open_file(args.file) as f:
        for ref in ijson.items(f, "provider_references.item", use_float=True):
            groups = ref.get("provider_groups")
            if groups is None and ref.get("location"):
                with urllib.request.urlopen(ref["location"], timeout=60) as resp:
                    raw = resp.read()
                if raw[:2] == b"\x1f\x8b":
                    raw = gzip.decompress(raw)
                groups = json.loads(raw)["provider_groups"]
            add_providers(pr, str(ref["provider_group_id"]), groups or [])

    print("Reading rates...", flush=True)
    inline = {}
    with open_file(args.file) as f:
        for item in ijson.items(f, "in_network.item", use_float=True):
            if codes and str(item.get("billing_code")) not in codes:
                continue
            nega = code(NEGA, item.get("negotiation_arrangement"), "negA")
            for rate in item.get("negotiated_rates", []):
                ids = [str(i) for i in rate.get("provider_references", [])]
                groups = rate.get("provider_groups")
                if groups:
                    text = json.dumps(groups, sort_keys=True)
                    if text not in inline:
                        inline[text] = f"inline-{len(inline) + 1}"
                        add_providers(pr, inline[text], groups)
                    ids.append(inline[text])
                for price in rate.get("negotiated_prices", []):
                    bcls = code(BCLS, price.get("billing_class"), "bCls")
                    negt = code(NEGT, price.get("negotiated_type"), "negT")
                    for group_id in ids or [None]:
                        nr.add(group_id, str(item.get("billing_code", "")),
                               item.get("billing_code_type"), bcls,
                               price.get("billing_code_modifier"),
                               price.get("service_code"), negt,
                               price.get("negotiated_rate"), nega)

    print("Saving Excel file...", flush=True)
    wb.save(args.output)
    for (column, value), count in unmapped.items():
        print(f"Not in the rules: {column} = {value!r} ({count} times)")
    print(f"Saved {args.output}")


if __name__ == "__main__":
    main()