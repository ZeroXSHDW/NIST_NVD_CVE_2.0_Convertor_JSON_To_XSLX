"""
NVD CVE JSON to XLSX Converter
-------------------------------
Processes a collection of NVD CVE 2.0 JSON files and compiles them into
a single, highly-structured Excel workbook with annual sheets and a master index.

Features:
- Annual sheets (2002-present) for detailed CVE data
- Master INDEX sheet for rapid lookup (CVE ID, Year, Severity, Score, Summary)
- Proper handling of CVSS v2/v3/v4 metrics with Primary/Secondary preferences
- Tolerance for missing or malformed data

Output Format:
- Numeric values (baseScore) are stored as Excel numbers for sorting/filtering
- Text fields are normalized (line endings, None handling)
- INDEX is sorted by CVE ID in reverse order (Z-A) for quick access
"""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any

from openpyxl import Workbook
from openpyxl.utils import get_column_letter

from utils import (
    COLUMNS,
    INDEX_COLUMNS,
    clean_text,  # noqa: F401 - imported by tests
    extract_entry,
    load_vulnerabilities,
)


# --- Configuration ---
DATA_DIR: Path = Path(__file__).parent / "nvd_data"
OUTPUT_FILE: Path = Path(__file__).parent / "NIST_CVE_Compiled.xlsx"


def build_workbook(data_dir: Path = DATA_DIR, output_file: Path = OUTPUT_FILE) -> Path:
    """
    Build the compiled XLSX from yearly NVD JSON feeds under data_dir.

    Creates annual sheets for each year's CVE data and a master INDEX sheet
    sorted by CVE ID. Handles missing directories and malformed data gracefully.

    Args:
        data_dir: Directory containing NVD JSON feed files.
        output_file: Path where the output XLSX will be saved.

    Returns:
        Path to the created workbook.

    Output Structure:
        - Annual sheets named by year (e.g., "2024")
        - INDEX sheet at position 0 with summary data
        - Columns: CVE ID, Description, Published, Last Modified, Base Score,
          Severity, CVSS Vector
    """
    wb = Workbook()
    default_sheet = wb.active
    wb.remove(default_sheet)

    master_index: list[dict[str, Any]] = []
    data_dir = Path(data_dir)
    if not data_dir.is_dir():
        print(f"Warning: data directory missing: {data_dir}")
        json_files: list[Path] = []
    else:
        json_files = sorted(data_dir.glob("nvdcve-2.0-*.json"))

    if not json_files:
        print("No yearly NVD JSON feeds found; writing INDEX-only workbook.")

    for json_path in json_files:
        match = re.search(r"nvdcve-2\.0-(\d{4})\.json", json_path.name)
        if not match:
            continue
        year = match.group(1)
        print(f"Processing {year}...")
        ws = wb.create_sheet(title=year)
        for col_idx, (_, header) in enumerate(COLUMNS, start=1):
            ws.cell(row=1, column=col_idx, value=header)

        row_num_sheet = 2
        vulns = load_vulnerabilities(json_path)
        for vuln in vulns:
            if not isinstance(vuln, dict):
                continue
            cve_entry = vuln.get("cve")
            extracted = extract_entry(cve_entry if isinstance(cve_entry, dict) else {})
            for col_idx, (key, _) in enumerate(COLUMNS, start=1):
                ws.cell(row=row_num_sheet, column=col_idx, value=extracted.get(key, ""))

            description = str(extracted["description"])
            summary = description[:200]
            if len(description) > 200:
                summary += "..."
            master_index.append(
                {
                    "cve_id": extracted["cve_id"],
                    "year": year,
                    "severity": extracted["severity"],
                    "baseScore": extracted["baseScore"],
                    "summary": summary,
                }
            )
            row_num_sheet += 1

        # Set column widths for this year's sheet
        for col_idx, (_, header) in enumerate(COLUMNS, start=1):
            max_width = max(len(header), 15)
            # Account for content length if we have data
            if row_num_sheet > 2:
                try:
                    content_width = max(
                        len(str(ws.cell(r, col_idx).value or ""))
                        for r in range(2, row_num_sheet)
                        if ws.cell(r, col_idx).value
                    )
                except ValueError:
                    content_width = 0
                max_width = max(max_width, content_width)
            ws.column_dimensions[get_column_letter(col_idx)].width = max_width

    print("Creating Master INDEX sheet...")
    idx_ws = wb.create_sheet(title="INDEX", index=0)
    for col_idx, (_, header) in enumerate(INDEX_COLUMNS, start=1):
        idx_ws.cell(row=1, column=col_idx, value=header)

    master_index.sort(key=lambda x: x["cve_id"], reverse=True)

    total_rows = len(master_index) + 1  # +1 for header row
    for row_idx, entry in enumerate(master_index, start=2):
        for col_idx, (key, _) in enumerate(INDEX_COLUMNS, start=1):
            idx_ws.cell(row=row_idx, column=col_idx, value=entry.get(key, ""))

    for col_idx, (_, header) in enumerate(INDEX_COLUMNS, start=1):
        max_width = max(len(header), 15)
        # Account for content length
        try:
            content_width = max(
                len(str(idx_ws.cell(r, col_idx).value or ""))
                for r in range(2, total_rows)
                if idx_ws.cell(r, col_idx).value and str(idx_ws.cell(r, col_idx).value)
            )
        except ValueError:
            content_width = 0
        idx_ws.column_dimensions[get_column_letter(col_idx)].width = max(
            max_width, content_width
        )

    output_file = Path(output_file)
    wb.save(output_file)
    print(f"Workbook saved with INDEX to {output_file}")
    return output_file


def main() -> int:
    build_workbook()
    return 0


if __name__ == "__main__":
    import sys

    try:
        raise SystemExit(main())
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        raise SystemExit(1) from exc
