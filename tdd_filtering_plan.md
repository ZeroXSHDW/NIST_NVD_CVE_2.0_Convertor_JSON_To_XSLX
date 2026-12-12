# TDD Implementation Plan: CVE Filtering Feature

## Feature: Filter CVEs by Severity and Date Range

This plan follows strict TDD methodology (RED-GREEN-REFACTOR).

---

## Phase 1: Severity Filtering

### RED Phase - Write Failing Test

**Step 1.1: Create test for severity filter parameter**

File: `tests/test_extract.py`

```python
def test_build_workbook_with_severity_filter(tmp_path):
    """Test filter_by_severity removes low severity CVEs when filter is provided."""
    # Arrange - Create test data with different severities
    data_dir = tmp_path / "feeds"
    data_dir.mkdir()

    (data_dir / "nvdcve-2.0-2024.json").write_text(
        json.dumps(
            {
                "vulnerabilities": [
                    {
                        "cve": {
                            "id": "CVE-2024-LOW1",
                            "descriptions": [{"lang": "en", "value": "Low severity 1"}],
                            "metrics": {
                                "cvssMetricV31": [
                                    {
                                        "type": "Primary",
                                        "cvssData": {
                                            "baseScore": 3.5,
                                            "baseSeverity": "LOW",
                                            "vectorString": "CVSS:3.1/AV:N/AC:L/PR:N/UI:N/S:U/C:L/I:N/A:N",
                                        },
                                    }
                                ]
                            },
                        }
                    },
                    {
                        "cve": {
                            "id": "CVE-2024-MEDIUM1",
                            "descriptions": [{"lang": "en", "value": "Medium severity 1"}],
                            "metrics": {
                                "cvssMetricV31": [
                                    {
                                        "type": "Primary",
                                        "cvssData": {
                                            "baseScore": 5.5,
                                            "baseSeverity": "MEDIUM",
                                            "vectorString": "CVSS:3.1/AV:N/AC:L/PR:N/UI:N/S:U/C:L/I:L/A:N",
                                        },
                                    }
                                ]
                            },
                        }
                    },
                    {
                        "cve": {
                            "id": "CVE-2024-HIGH1",
                            "descriptions": [{"lang": "en", "value": "High severity 1"}],
                            "metrics": {
                                "cvssMetricV31": [
                                    {
                                        "type": "Primary",
                                        "cvssData": {
                                            "baseScore": 7.5,
                                            "baseSeverity": "HIGH",
                                            "vectorString": "CVSS:3.1/AV:N/AC:L/PR:N/UI:N/S:U/C:L/I:L/A:L",
                                        },
                                    }
                                ]
                            },
                        }
                    },
                    {
                        "cve": {
                            "id": "CVE-2024-CRITICAL1",
                            "descriptions": [{"lang": "en", "value": "Critical severity 1"}],
                            "metrics": {
                                "cvssMetricV31": [
                                    {
                                        "type": "Primary",
                                        "cvssData": {
                                            "baseScore": 9.8,
                                            "baseSeverity": "CRITICAL",
                                            "vectorString": "CVSS:3.1/AV:N/AC:L/PR:N/UI:N/S:U/C:H/I:H/A:H",
                                        },
                                    }
                                ]
                            },
                        }
                    },
                ]
            }
        ),
        encoding="utf-8",
    )

    # Act - Build workbook with severity filter
    out = tmp_path / "filtered.xlsx"
    build_workbook(data_dir=data_dir, output_file=out, severity_filter=["HIGH", "CRITICAL"])

    # Assert - Only HIGH and CRITICAL CVEs present
    wb = load_workbook(out)
    try:
        ws = wb["INDEX"]
        cve_ids = [
            ws.cell(row, r"CVES".__class__().__doc__ or "value") for row in range(2, ws.max_row + 1)
        ]

        # Simpler approach
        cve_ids = []
        for row in ws.iter_rows(min_row=2, max_col=1, values_only=True):
            if row and row[0]:
                cve_ids.append(str(row[0]))

        assert "CVE-2024-LOW1" not in cve_ids, "LOW severity CVE should be filtered out"
        assert "CVE-2024-MEDIUM1" not in cve_ids, "MEDIUM severity CVE should be filtered out"
        assert "CVE-2024-HIGH1" in cve_ids, "HIGH severity CVE should be included"
        assert "CVE-2024-CRITICAL1" in cve_ids, "CRITICAL severity CVE should be included"
    finally:
        wb.close()
```

**Expected Result**: Test FAILS (functionality not implemented)

### GREEN Phase - Write Minimal Implementation

**Step 1.2: Add severity_filter parameter to build_workbook**

File: `json_to_xlsx.py`

```python
def build_workbook(
    data_dir: Path = DATA_DIR,
    output_file: Path = OUTPUT_FILE,
    severity_filter: list[str] | None = None,
) -> Path:
    """Build XLSX with optional severity filtering."""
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
            wb, year, load_vulnerabilities(json_path), master_index, seen_cves, severity_filter
        )

    print("Creating Master INDEX sheet...")
    write_index_sheet(wb, master_index)

    output_file = Path(output_file)
    output_file.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_file)
    print(f"Workbook saved with INDEX to {output_file}")
    return output_file
```

**Step 1.3: Add severity filtering to write_year_sheet**

File: `json_to_xlsx.py`

```python
def write_year_sheet(
    wb: Workbook,
    year: str,
    vulns: list[dict[str, Any]],
    master_index: list[dict[str, Any]],
    seen_cves: set[str],
    severity_filter: list[str] | None = None,
) -> None:
    """Write one annual sheet with optional severity filtering."""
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

        # Check severity filter
        if severity_filter and extracted["severity"] not in severity_filter:
            continue

        # Check for duplicates and add to seen_cves
        if cve_id:
            if cve_id in seen_cves:
                print(f"Skipping duplicate CVE {cve_id} in {year} feed")
                continue
            seen_cves.add(cve_id)

        # Write row to sheet
        row = [extracted.get(key, "") for key, _ in COLUMNS]
        append_text_row(ws, row)
        for col_idx, value in enumerate(row):
            content_widths[col_idx] = max(content_widths[col_idx], len(str(value)))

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
```

**Expected Result**: Test PASSES

### REFACTOR Phase - Improve Code Quality

**Step 2.1: Extract severity filtering logic**

File: `json_to_xlsx.py`

```python
def filter_by_severity(
    extracted: dict[str, Any],
    severity_filter: list[str] | None,
) -> bool:
    """Return True if CVE should be included (passes filter)."""
    if severity_filter is None:
        return True
    return extracted["severity"] in severity_filter
```

Update `write_year_sheet` to use helper:

```python
if not filter_by_severity(extracted, severity_filter):
    continue
```

**Step 2.2: Add type definitions**

File: `json_to_xlsx.py` (top of file)

```python
from typing import Literal

SeverityLevel = Literal["LOW", "MEDIUM", "HIGH", "CRITICAL"]
SeverityFilter = list[SeverityLevel] | None
```

---

## Phase 2: Date Range Filtering

### RED Phase

```python
def test_build_workbook_with_date_range(tmp_path):
    """Test filter_by_date_range excludes CVEs outside the date range."""
    # Arrange - CVEs with different dates
    data_dir = tmp_path / "feeds"
    data_dir.mkdir()

    (data_dir / "nvdcve-2.0-2024.json").write_text(
        json.dumps(
            {
                "vulnerabilities": [
                    {
                        "cve": {
                            "id": "CVE-2024-OLD",
                            "published": "2023-01-15T00:00:00.000",
                            "descriptions": [{"lang": "en", "value": "Old CVE"}],
                            "metrics": {
                                "cvssMetricV31": [
                                    {
                                        "type": "Primary",
                                        "cvssData": {"baseScore": 5.0, "baseSeverity": "MEDIUM"},
                                    }
                                ]
                            },
                        }
                    },
                    {
                        "cve": {
                            "id": "CVE-2024-NEW",
                            "published": "2024-06-15T00:00:00.000",
                            "descriptions": [{"lang": "en", "value": "New CVE"}],
                            "metrics": {
                                "cvssMetricV31": [
                                    {
                                        "type": "Primary",
                                        "cvssData": {"baseScore": 7.0, "baseSeverity": "HIGH"},
                                    }
                                ]
                            },
                        }
                    },
                ]
            }
        ),
        encoding="utf-8",
    )

    # Act
    out = tmp_path / "filtered.xlsx"
    start_date = "2024-01-01"
    end_date = "2024-12-31"
    build_workbook(
        data_dir=data_dir,
        output_file=out,
        date_range=(start_date, end_date),
    )

    # Assert
    wb = load_workbook(out)
    ws = wb["INDEX"]
    cve_ids = [ws.cell(row, 1).value for row in range(2, ws.max_row + 1)]

    assert "CVE-2024-OLD" not in cve_ids
    assert "CVE-2024-NEW" in cve_ids
    wb.close()
```

### GREEN Phase

```python
from datetime import datetime


def build_workbook(
    data_dir: Path = DATA_DIR,
    output_file: Path = OUTPUT_FILE,
    severity_filter: list[str] | None = None,
    date_range: tuple[str, str] | None = None,
) -> Path:
    """Build XLSX with optional severity and date range filtering."""
    # ... existing code ...
    # Pass filters through


def filter_by_date(
    published: str,
    date_range: tuple[str, str] | None,
) -> bool:
    """Return True if CVE falls within the date range."""
    if date_range is None:
        return True

    start_date, end_date = date_range
    try:
        pub_date = datetime.fromisoformat(published.replace("Z", "+00:00").split("+")[0])
        start = datetime.fromisoformat(start_date)
        end = datetime.fromisoformat(end_date)
        return start <= pub_date <= end
    except (ValueError, TypeError):
        return True  # Include if date parsing fails
```

---

## Phase 3: CLI Integration

### RED Phase

```python
def test_cli_args_severity_filter():
    """Test CLI parsing of --severity-filter argument."""
    from json_to_xlsx import parse_args

    args = parse_args(["--severity-filter", "HIGH,CRITICAL"])
    assert args.severity_filter == ["HIGH", "CRITICAL"]


def test_cli_args_date_range():
    """Test CLI parsing of --date-range argument."""
    from json_to_xlsx import parse_args

    args = parse_args(["--date-range", "2024-01-01:2024-12-31"])
    assert args.date_range == ("2024-01-01", "2024-12-31")
```

### GREEN Phase

Add argparse support:

```python
import argparse


def parse_args():
    parser = argparse.ArgumentParser(description="Convert NVD CVE JSON to XLSX")
    parser.add_argument(
        "--severity-filter",
        type=str,
        help="Comma-separated severity levels (LOW,MEDIUM,HIGH,CRITICAL)",
    )
    parser.add_argument(
        "--date-range",
        type=str,
        help="Date range in format YYYY-MM-DD:YYYY-MM-DD",
    )
    parser.add_argument(
        "--data-dir",
        type=Path,
        default=DATA_DIR,
        help="Directory containing NVD JSON feeds",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=OUTPUT_FILE,
        help="Output XLSX file path",
    )
    return parser.parse_args()
```

---

## Verification Checklist

After each feature:
- [ ] All tests pass
- [ ] Code coverage maintained ≥80%
- [ ] Linting passes
- [ ] Type checking passes
- [ ] Security scan passes
- [ ] Data integrity validated

---

## Running Tests

```bash
# Run test for new feature
pytest tests/test_extract.py::test_build_workbook_with_severity_filter -v

# Run all tests
pytest tests/test_extract.py -v

# Run with coverage
pytest tests/test_extract.py --cov=json_to_xlsx --cov-report=term-missing

# Run full verification
python3 verify.py --mode full
```

---

*Plan follows TDD workflow: RED → GREEN → REFACTOR*
*Current coverage: 93%*
*Next test file: tests/test_extract.py*