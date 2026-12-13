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
- Duplicate CVE IDs are skipped (first occurrence wins)
- Feed-supplied strings starting with '=' are stored as text, never formulas
  (prevents Excel formula injection from CVE data)

Output Format:
- Numeric values (baseScore) are stored as Excel numbers for sorting/filtering
- Text fields are normalized (line endings, None handling)
- INDEX is sorted by CVE ID in reverse order (Z-A) for quick access

Usage:
    python json_to_xlsx.py

Output files are written to the 'output/' directory.
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path
from typing import Any

from openpyxl import Workbook
from openpyxl.utils import get_column_letter

from utils import (
    COLUMNS,
    INDEX_COLUMNS,
    extract_entry,
    feed_year,
    load_vulnerabilities,
)

# --- Configuration ---
PROJECT_ROOT: Path = Path(__file__).parent
DATA_DIR: Path = PROJECT_ROOT / "nvd_data"
OUTPUT_DIR: Path = PROJECT_ROOT / "output"
OUTPUT_FILE: Path = OUTPUT_DIR / "NIST_CVE_Compiled.xlsx"

SUMMARY_MAX_LEN = 200
TRUNCATION_SUFFIX = "..."
MIN_COL_WIDTH = 15
# Excel clamps column widths at 255 characters; keep sheets readable and safe.
MAX_COL_WIDTH = 100


def append_text_row(ws: Any, row: list[Any]) -> None:
    """Append a row, coercing '='-prefixed strings to text cells.

    openpyxl stores strings starting with '=' as formulas. Feed data such as
    CVE descriptions is third-party content, so a description beginning with
    '=' would otherwise become a live Excel formula when the workbook is
    opened (CWE-1236 formula injection). Forcing the cell data type to 's'
    preserves the exact string as text.

    Uses explicit cell referencing instead of iterating ws[ws.max_row] for
    clarity and to avoid potential issues with worksheet view modes.
    """
    ws.append(row)
    for col_idx in range(1, len(row) + 1):
        cell = ws.cell(row=ws.max_row, column=col_idx)
        if cell.data_type == "f":
            cell.data_type = "s"


def truncate_summary(description: str, max_len: int = SUMMARY_MAX_LEN) -> str:
    """Return a short summary, appending an ellipsis only when truncated."""
    if len(description) <= max_len:
        return description
    return description[:max_len] + TRUNCATION_SUFFIX


def fit_column_widths(
    ws: Any,
    headers: list[str],
    content_widths: list[int],
) -> None:
    """Set column widths from tracked content lengths, clamped to sane bounds.

    Note: Widths are calculated based on character count via ``len(str(value))``
    and do not account for openpyxl's cell line wrapping. Multi-line cell content
    may appear cramped; adjust manually if wrapping is expected.
    """
    for col_idx, (header, content_width) in enumerate(
        zip(headers, content_widths, strict=True), start=1
    ):
        width = min(MAX_COL_WIDTH, max(MIN_COL_WIDTH, len(header), content_width))
        ws.column_dimensions[get_column_letter(col_idx)].width = width


def write_year_sheet(
    wb: Workbook,
    year: str,
    vulns: list[dict[str, Any]],
    master_index: list[dict[str, Any]],
    seen_cves: set[str],
    severity_filter: list[str] | None = None,
    date_range: tuple[str, str] | None = None,
) -> None:
    """Write one annual sheet and extend master_index with its CVEs.

    Entries whose CVE ID was already written (in any year) are skipped so the
    workbook never contains duplicate CVE rows. Entries without a CVE ID are
    still written to the sheet for data tolerance, but do not register in
    seen_cves and are excluded from the INDEX.

    Args:
        wb: Workbook to write to.
        year: Year label for the sheet.
        vulns: List of vulnerability dictionaries.
        master_index: Accumulator for index entries.
        seen_cves: Set of already-seen CVE IDs.
        severity_filter: Optional list of severity levels to include (e.g., ["HIGH", "CRITICAL"]).
        date_range: Optional tuple of (start_date, end_date) in YYYY-MM-DD format.
    """
    ws = wb.create_sheet(title=year)
    headers = [header for _, header in COLUMNS]
    ws.append(headers)
    content_widths = [0] * len(COLUMNS)

    for vuln in vulns:
        if not isinstance(vuln, dict):
            continue
        cve_entry = vuln.get("cve")
        extracted = extract_entry(cve_entry if isinstance(cve_entry, dict) else {})

        cve_id = str(extracted["cve_id"])

        # Apply severity filter
        if severity_filter and extracted["severity"] not in severity_filter:
            continue

        # Apply date range filter (on extracted published date)
        if date_range and extracted["published"]:
            pub_date = str(extracted["published"])
            start_date, end_date = date_range
            if not (start_date <= pub_date[:10] <= end_date):
                continue

        # Check for duplicates and add to seen_cves
        if cve_id:
            if cve_id in seen_cves:
                print(f"Skipping duplicate CVE {cve_id} in {year} feed")
                continue
            seen_cves.add(cve_id)

        # Write row to sheet (data tolerance: include entries even without CVE ID)
        row = [extracted.get(key, "") for key, _ in COLUMNS]
        append_text_row(ws, row)
        for col_idx, value in enumerate(row):
            content_widths[col_idx] = max(content_widths[col_idx], len(str(value)))

        # Add to master_index only if CVE ID exists
        if cve_id:
            master_index.append(
                {
                    "cve_id": cve_id,
                    "year": year,
                    "severity": extracted["severity"],
                    "baseScore": extracted["baseScore"],
                    "summary": truncate_summary(str(extracted["description"])),
                }
            )

    fit_column_widths(ws, headers, content_widths)


def write_index_sheet(wb: Workbook, master_index: list[dict[str, Any]]) -> None:
    """Write the master INDEX sheet at position 0, sorted by CVE ID (Z-A)."""
    idx_ws = wb.create_sheet(title="INDEX", index=0)
    headers = [header for _, header in INDEX_COLUMNS]
    idx_ws.append(headers)
    content_widths = [0] * len(INDEX_COLUMNS)

    master_index.sort(key=lambda entry: entry["cve_id"], reverse=True)
    for entry in master_index:
        row = [entry.get(key, "") for key, _ in INDEX_COLUMNS]
        append_text_row(idx_ws, row)
        for col_idx, value in enumerate(row):
            content_widths[col_idx] = max(content_widths[col_idx], len(str(value)))

    fit_column_widths(idx_ws, headers, content_widths)


def collect_feed_files(data_dir: Path) -> list[Path]:
    """Return sorted yearly NVD feed files under data_dir (empty if missing)."""
    data_dir = Path(data_dir)
    if not data_dir.is_dir():
        print(f"Warning: data directory missing: {data_dir}")
        return []
    return [
        path
        for path in sorted(data_dir.glob("nvdcve-2.0-*.json"))
        if feed_year(path.name) is not None
    ]


def build_workbook(
    data_dir: Path = DATA_DIR,
    output_file: Path = OUTPUT_FILE,
    severity_filter: list[str] | None = None,
    date_range: tuple[str, str] | None = None,
) -> Path:
    """
    Build the compiled XLSX from yearly NVD JSON feeds under data_dir.

    Creates annual sheets for each year's CVE data and a master INDEX sheet
    sorted by CVE ID. Handles missing directories and malformed data gracefully.

    Args:
        data_dir: Directory containing NVD JSON feed files.
        output_file: Path where the output XLSX will be saved.
        severity_filter: Optional list of severity levels to include (e.g., ["HIGH", "CRITICAL"]).
          If None, all CVEs are included.
        date_range: Optional tuple of (start_date, end_date) in YYYY-MM-DD format.
          If None, no date filtering is applied.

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
    if default_sheet is not None:
        wb.remove(default_sheet)

    master_index: list[dict[str, Any]] = []
    seen_cves: set[str] = set()

    json_files = collect_feed_files(data_dir)
    if not json_files:
        print("No yearly NVD JSON feeds found; writing INDEX-only workbook.")

    for json_path in json_files:
        year = feed_year(json_path.name)
        if year is None:
            continue
        print(f"Processing {year}...")
        write_year_sheet(
            wb,
            year,
            load_vulnerabilities(json_path),
            master_index,
            seen_cves,
            severity_filter=severity_filter,
            date_range=date_range,
        )

    print("Creating Master INDEX sheet...")
    write_index_sheet(wb, master_index)

    output_file = Path(output_file)
    output_file.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_file)
    print(f"Workbook saved with INDEX to {output_file}")
    return output_file


def parse_args(args: list[str] | None = None) -> argparse.Namespace:
    """Parse command-line arguments for the JSON to XLSX converter."""
    parser = argparse.ArgumentParser(
        description="Convert NIST NVD CVE 2.0 JSON feeds to XLSX format",
    )
    parser.add_argument(
        "--data-dir",
        type=Path,
        default=Path(__file__).parent / "nvd_data",
        help="Directory containing NVD JSON feed files (default: ./nvd_data)",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=Path(__file__).parent / "output" / "NIST_CVE_Compiled.xlsx",
        help="Output XLSX file path (default: ./output/NIST_CVE_Compiled.xlsx)",
    )
    parser.add_argument(
        "--severity-filter",
        nargs="+",
        choices=["LOW", "MEDIUM", "HIGH", "CRITICAL"],
        default=None,
        help="Filter CVEs by severity level (e.g., --severity-filter HIGH CRITICAL)",
    )
    parser.add_argument(
        "--date-range",
        nargs=2,
        metavar="START END",
        default=None,
        help="Filter CVEs by published date range (e.g., --date-range 2024-01-01 2024-12-31)",
    )
    parser.add_argument(
        "--verbosity",
        type=int,
        choices=[0, 1, 2],
        default=1,
        help="Verbosity level: 0=quiet, 1=normal (default), 2=debug",
    )
    return parser.parse_args(args)


def main(cli_args: list[str] | None = None) -> int:
    try:
        parsed_args = parse_args(cli_args)
    except SystemExit as e:
        # argparse calls sys.exit on error, which raises SystemExit
        return e.code if isinstance(e.code, int) else 1

    severity_filter: list[str] | None = (
        parsed_args.severity_filter if parsed_args.severity_filter else None
    )

    date_range: tuple[str, str] | None = None
    if parsed_args.date_range:
        date_range = (parsed_args.date_range[0], parsed_args.date_range[1])

    try:
        build_workbook(
            data_dir=parsed_args.data_dir,
            output_file=parsed_args.output,
            severity_filter=severity_filter,
            date_range=date_range,
        )
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1

    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        raise SystemExit(1) from exc
