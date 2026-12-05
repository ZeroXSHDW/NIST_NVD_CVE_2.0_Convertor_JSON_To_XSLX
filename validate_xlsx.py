"""
NIST CVE Data Integrity Validator
-----------------------------------
Verifies the generated XLSX workbook against the source JSON files to
ensure 100% data accuracy and consistency.

Checks performed per yearly feed:
- Every workbook row exists in the source JSON with matching field values
- Every CVE in the JSON is present in the workbook (reverse coverage)
- No duplicate CVE rows in the workbook
- A sheet exists for each yearly feed

Usage:
    python validate_xlsx.py

Validates the workbook at 'output/NIST_CVE_Compiled.xlsx' against JSON feeds
in 'nvd_data/'.
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

from openpyxl import load_workbook

from utils import COLUMNS, feed_year, load_vulnerabilities, normalize
from utils import extract_entry as extract_entry_core

# --- Configuration ---
PROJECT_ROOT: Path = Path(__file__).parent
DATA_DIR: Path = PROJECT_ROOT / "nvd_data"
OUTPUT_DIR: Path = PROJECT_ROOT / "output"
XLSX_PATH: Path = OUTPUT_DIR / "NIST_CVE_Compiled.xlsx"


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


def build_json_lookup(json_path: Path) -> dict[str, dict[str, str]]:
    """Load a feed and map CVE ID -> normalized extracted fields.

    If multiple entries share the same CVE ID, only the first is kept and
    a warning is emitted; this prevents silent data loss from overwriting.
    """
    lookup: dict[str, dict[str, str]] = {}
    seen: set[str] = set()
    for vuln in load_vulnerabilities(json_path):
        if not isinstance(vuln, dict):
            continue
        cve = vuln.get("cve")
        if not isinstance(cve, dict):
            continue
        cve_id = str(cve.get("id") or "")
        if not cve_id:
            continue
        if cve_id in seen:
            print(f"Warning: duplicate CVE ID {cve_id} in {json_path.name}; keeping first occurrence")
            continue
        seen.add(cve_id)
        lookup[cve_id] = extract_entry(cve)
    return lookup


def validate_year_sheet(
    wb: Any,
    year: str,
    json_lookup: dict[str, dict[str, str]],
    mismatches: list[tuple[Any, ...]],
) -> None:
    """Compare one annual sheet against its JSON lookup, in both directions."""
    ws = wb[year]
    column_keys = [key for key, _ in COLUMNS]
    workbook_ids: set[str] = set()

    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row:
            continue
        row_dict = dict(zip(column_keys, row, strict=False))
        cve_id = str(row_dict.get("cve_id") or "")
        if not cve_id:
            continue  # tolerate blank rows from malformed source entries
        if cve_id in workbook_ids:
            mismatches.append((year, cve_id, "Duplicate row in XLSX"))
            continue
        workbook_ids.add(cve_id)

        if cve_id not in json_lookup:
            mismatches.append((year, cve_id, "Missing in JSON"))
            continue
        json_entry = json_lookup[cve_id]
        for key in column_keys:
            workbook_value = normalize(row_dict.get(key))
            if workbook_value != json_entry[key]:
                mismatches.append((year, cve_id, key, workbook_value, json_entry[key]))

    # Reverse coverage: every JSON CVE must be present in the sheet.
    for cve_id in json_lookup:
        if cve_id not in workbook_ids:
            mismatches.append((year, cve_id, "Missing in XLSX"))


def validate_workbook(data_dir: Path = DATA_DIR, xlsx_path: Path = XLSX_PATH) -> int:
    """
    Validate the compiled workbook against the yearly source JSON feeds.

    Args:
        data_dir: Directory containing NVD JSON feed files.
        xlsx_path: Path to the generated workbook.

    Returns:
        0 if all rows match in both directions, 1 otherwise.
    """
    data_dir = Path(data_dir)
    xlsx_path = Path(xlsx_path)

    if not xlsx_path.is_file():
        print(f"ERROR: Workbook not found: {xlsx_path}")
        return 1

    json_files = [
        path
        for path in sorted(data_dir.glob("nvdcve-2.0-*.json"))
        if feed_year(path.name) is not None
    ]
    if not data_dir.is_dir() or not json_files:
        print(f"ERROR: No yearly NVD JSON feeds found in {data_dir}")
        return 1

    print(f"Loading workbook {xlsx_path} for integrity check...")
    try:
        wb = load_workbook(xlsx_path, read_only=True)
    except Exception as exc:
        print(f"ERROR: Could not open workbook {xlsx_path}: {exc}")
        return 1

    mismatches: list[tuple[Any, ...]] = []
    try:
        for json_path in json_files:
            year = feed_year(json_path.name)
            if year is None:
                continue
            if year not in wb.sheetnames:
                print(f"Warning: No sheet for year {year}")
                mismatches.append((year, None, "Missing sheet in XLSX"))
                continue
            print(f"Checking {year}...")
            validate_year_sheet(wb, year, build_json_lookup(json_path), mismatches)
    finally:
        wb.close()

    if mismatches:
        print("Found mismatches:")
        for m in mismatches[:10]:
            print(m)
        print(f"Total mismatches: {len(mismatches)}")
        return 1
    print("All rows match source JSON perfectly.")
    return 0


def main() -> int:
    """Main validation routine. Returns 0 on success, 1 on mismatch."""
    return validate_workbook()


if __name__ == "__main__":
    import sys

    sys.exit(main())
