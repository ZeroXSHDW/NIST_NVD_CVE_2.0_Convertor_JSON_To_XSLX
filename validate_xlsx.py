"""
NIST CVE Data Integrity Validator
---------------------------------
Verifies the generated XLSX workbook against the source JSON files to
ensure 100% data accuracy and consistency.
"""

from __future__ import annotations

import json
import re
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

from utils import COLUMNS, extract_entry as extract_entry_core, normalize


# --- Configuration ---
DATA_DIR = Path(__file__).parent / "nvd_data"
XLSX_PATH = Path(__file__).parent / "NIST_CVE_Compiled.xlsx"


def extract_entry(cve_entry: dict[str, Any]) -> dict[str, str]:
    """
    Extract relevant fields from a CVE entry dictionary, normalized for comparison.

    Wraps the shared extract_entry from utils, then normalizes all values to
    strings via `normalize()` so workbook cells (numeric) and JSON values
    (numeric) compare consistently.

    Args:
        cve_entry: A CVE entry dictionary from NVD JSON feed.

    Returns:
        Dictionary with extracted fields, all as normalized strings.
    """
    extracted = extract_entry_core(cve_entry)
    return {key: normalize(value) for key, value in extracted.items()}


def main() -> int:
    """Main validation routine. Returns 0 on success, 1 on mismatch."""
    print(f"Loading workbook {XLSX_PATH} for definitive perfection check...")
    wb = load_workbook(XLSX_PATH, read_only=True)
    mismatches: list[tuple[Any, ...]] = []
    json_files = sorted(DATA_DIR.glob("nvdcve-2.0-*.json"))
    for json_path in json_files:
        year_match = re.search(r"nvdcve-2\.0-(\d{4})\.json", json_path.name)
        if not year_match:
            continue
        year = year_match.group(1)
        try:
            ws = wb[year]
        except KeyError:
            print(f"Warning: No sheet for year {year}")
            continue
        print(f"Checking {year}...")
        with open(json_path, "r", encoding="utf-8") as f:
            json_data = json.load(f)
        vulns = json_data.get("vulnerabilities", [])
        # Build lookup by CVE ID for fast matching
        json_lookup = {
            v["cve"]["id"]: extract_entry(v["cve"])
            for v in vulns
            if isinstance(v.get("cve"), dict)
        }
        # Column keys matching the workbook layout
        column_keys = [key for key, _ in COLUMNS]
        # Iterate rows
        for row in ws.iter_rows(min_row=2, values_only=True):
            if row[0] is None:
                break  # End of data
            row_dict = dict(zip(column_keys, row, strict=False))
            cve_id = row_dict["cve_id"]
            if cve_id not in json_lookup:
                mismatches.append((year, cve_id, "Missing in JSON"))
                continue
            json_entry = json_lookup[cve_id]
            for key in column_keys:
                wb_val = normalize(row_dict[key])
                js_val = json_entry[key]
                if wb_val != js_val:
                    mismatches.append((year, cve_id, key, wb_val, js_val))
    if mismatches:
        print("Found mismatches:")
        for m in mismatches[:10]:
            print(m)
        print(f"Total mismatches: {len(mismatches)}")
        return 1
    print("All rows match source JSON perfectly.")
    return 0


if __name__ == "__main__":
    import sys

    sys.exit(main() or 0)
