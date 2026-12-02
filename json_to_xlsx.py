"""
NVD CVE JSON to XLSX Converter
--------------------------------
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

import json
import re
from pathlib import Path
from typing import Any

from openpyxl import Workbook
from openpyxl.utils import get_column_letter

# --- Configuration ---
DATA_DIR: Path = Path(__file__).parent / "nvd_data"
OUTPUT_FILE: Path = Path(__file__).parent / "NIST_CVE_Compiled.xlsx"

# Define columns we want in the annual sheets
COLUMNS: list[tuple[str, str]] = [
    ('cve_id', 'CVE ID'),
    ('description', 'Description (EN)'),
    ('published', 'Published Date'),
    ('lastModified', 'Last Modified Date'),
    ('baseScore', 'Base Score'),
    ('severity', 'Severity'),
    ('vectorString', 'CVSS Vector'),
]

# Columns for the Master INDEX sheet
INDEX_COLUMNS: list[tuple[str, str]] = [
    ('cve_id', 'CVE ID'),
    ('year', 'Year/Sheet'),
    ('severity', 'Severity'),
    ('baseScore', 'Base Score'),
    ('summary', 'Summary (Short Description)'),
]


def clean_text(text: str | None) -> str:
    r"""
    Normalize text by converting non-strings and normalizing line endings.

    Args:
        text: Input text that may be a string, None, or other type.

    Returns:
        Normalized string with CRLF/CR converted to LF.

    Examples:
        >>> clean_text("a\\r\\nb")
        'a\\nb'
        >>> clean_text(None)
        ''
        >>> clean_text(42)
        '42'
    """
    if not isinstance(text, str):
        return str(text or '')
    return text.replace('\r\n', '\n').replace('\n\r', '\n').replace('\r', '\n')


def extract_entry(cve_entry: dict[str, Any]) -> dict[str, str | int | float]:
    """
    Extract relevant fields from a CVE entry dictionary.

    Handles CVSS metrics in priority order:
    1. Primary metric (type='Primary')
    2. First available metric if no Primary exists
    3. CVSS V4.0 > V3.1 > V3.0 > V2 priority

    Args:
        cve_entry: A CVE entry dictionary from NVD JSON feed.

    Returns:
        Dictionary with extracted fields: cve_id, description, published,
        lastModified, baseScore (int/float or empty str), severity, vectorString.

    Note:
        baseScore is kept as int/float for Excel numeric storage.
        Other fields are always strings.
    """
    if not isinstance(cve_entry, dict):
        cve_entry = {}

    cve_id = str(cve_entry.get('id') or '')
    description = ''
    descriptions = cve_entry.get('descriptions')
    if isinstance(descriptions, list):
        for desc in descriptions:
            if not isinstance(desc, dict):
                continue
            if desc.get('lang') == 'en':
                description = clean_text(desc.get('value', ''))
                break
    published = str(cve_entry.get('published') or '')
    last_modified = str(cve_entry.get('lastModified') or '')

    base_score: str | int | float = ''
    severity = ''
    vector = ''
    metrics = cve_entry.get('metrics')
    if not isinstance(metrics, dict):
        metrics = {}

    metric_keys = ['cvssMetricV40', 'cvssMetricV31', 'cvssMetricV30', 'cvssMetricV2']
    found_metric: tuple[str, dict] | None = None
    for key in metric_keys:
        for m in metrics.get(key) or []:
            if not isinstance(m, dict):
                continue
            if m.get('type') == 'Primary':
                found_metric = (key, m)
                break
        if found_metric:
            break

    if not found_metric:
        for key in metric_keys:
            for m in metrics.get(key) or []:
                if not isinstance(m, dict):
                    continue
                found_metric = (key, m)
                break
            if found_metric:
                break

    if found_metric:
        key, m = found_metric
        cvss_data = m.get('cvssData') or {}
        if not isinstance(cvss_data, dict):
            cvss_data = {}
        ds = cvss_data.get('baseScore')
        # Keep baseScore as-is (int/float) so Excel stores it as a number
        base_score = ds if ds is not None else ''
        severity = cvss_data.get('baseSeverity') or m.get('baseSeverity') or m.get('severity') or ''
        vector = cvss_data.get('vectorString') or ''

    return {
        'cve_id': cve_id,
        'description': description,
        'published': published,
        'lastModified': last_modified,
        'baseScore': base_score,
        'severity': severity if severity is not None else '',
        'vectorString': vector if vector is not None else '',
    }


def load_vulnerabilities(json_path: Path) -> list[dict[str, Any]]:
    """
    Load a feed JSON and return its vulnerabilities list (empty on edge cases).

    Args:
        json_path: Path to a NVD CVE JSON feed file.

    Returns:
        List of vulnerability dictionaries, or empty list on any error.

    Handles:
        - Missing files
        - Invalid JSON syntax
        - Non-object JSON root
        - Missing or non-list 'vulnerabilities' key
    """
    try:
        with open(json_path, 'r', encoding='utf-8') as f:
            data = json.load(f)
    except (OSError, json.JSONDecodeError) as exc:
        print(f"Warning: skipping unreadable feed {json_path.name}: {exc}")
        return []

    if not isinstance(data, dict):
        print(f"Warning: skipping non-object feed {json_path.name}")
        return []

    vulns = data.get('vulnerabilities')
    if not isinstance(vulns, list):
        if vulns is None:
            return []
        print(f"Warning: skipping feed with non-list vulnerabilities: {json_path.name}")
        return []
    return vulns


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

    master_index: list[dict[str, str | int | float]] = []
    data_dir = Path(data_dir)
    if not data_dir.is_dir():
        print(f"Warning: data directory missing: {data_dir}")
        json_files: list[Path] = []
    else:
        json_files = sorted(data_dir.glob('nvdcve-2.0-*.json'))

    if not json_files:
        print("No yearly NVD JSON feeds found; writing INDEX-only workbook.")

    row_num = 2
    for json_path in json_files:
        match = re.search(r'nvdcve-2\.0-(\d{4})\.json', json_path.name)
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
            cve_entry = vuln.get('cve')
            extracted = extract_entry(cve_entry if isinstance(cve_entry, dict) else {})
            for col_idx, (key, _) in enumerate(COLUMNS, start=1):
                ws.cell(row=row_num_sheet, column=col_idx, value=extracted.get(key, ''))

            summary = extracted['description'][:200]
            if len(extracted['description']) > 200:
                summary += '...'
            master_index.append({
                'cve_id': extracted['cve_id'],
                'year': year,
                'severity': extracted['severity'],
                'baseScore': extracted['baseScore'],
                'summary': summary,
            })
            row_num_sheet += 1

        # Set column widths for this year's sheet
        for col_idx, (_, header) in enumerate(COLUMNS, start=1):
            max_width = max(len(header), 15)
            # Account for content length if we have data
            if row_num_sheet > 2:
                try:
                    content_width = max(
                        len(str(ws.cell(r, col_idx).value or ''))
                        for r in range(2, row_num_sheet)
                        if ws.cell(r, col_idx).value
                    )
                except ValueError:
                    content_width = 0
                max_width = max(max_width, content_width)
            ws.column_dimensions[get_column_letter(col_idx)].width = max_width

    print("Creating Master INDEX sheet...")
    idx_ws = wb.create_sheet(title='INDEX', index=0)
    for col_idx, (_, header) in enumerate(INDEX_COLUMNS, start=1):
        idx_ws.cell(row=1, column=col_idx, value=header)

    master_index.sort(key=lambda x: x['cve_id'], reverse=True)

    total_rows = len(master_index) + 1  # +1 for header row
    for row_idx, entry in enumerate(master_index, start=2):
        for col_idx, (key, _) in enumerate(INDEX_COLUMNS, start=1):
            idx_ws.cell(row=row_idx, column=col_idx, value=entry.get(key, ''))

    for col_idx, (_, header) in enumerate(INDEX_COLUMNS, start=1):
        max_width = max(len(header), 15)
        # Account for content length
        try:
            content_width = max(
                len(str(idx_ws.cell(r, col_idx).value or ''))
                for r in range(2, total_rows)
                if idx_ws.cell(r, col_idx).value and str(idx_ws.cell(r, col_idx).value)
            )
        except ValueError:
            content_width = 0
        idx_ws.column_dimensions[get_column_letter(col_idx)].width = max(max_width, content_width)

    output_file = Path(output_file)
    wb.save(output_file)
    print(f'Workbook saved with INDEX to {output_file}')
    return output_file


def main() -> int:
    build_workbook()
    return 0


if __name__ == '__main__':
    import sys
    try:
        raise SystemExit(main())
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        raise SystemExit(1) from exc
