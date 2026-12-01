"""Unit tests for json_to_xlsx extract helpers and edge-case feeds."""

import json
import sys
import zipfile
from pathlib import Path

import pytest
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from download_nvd import collect_feed_links, extract_zip_safely  # noqa: E402
from json_to_xlsx import (  # noqa: E402
    build_workbook,
    clean_text,
    extract_entry,
    load_vulnerabilities,
)
# Import validate module for its extract_entry function
from validate_xlsx import extract_entry as validate_extract_entry  # noqa: E402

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
    assert extracted["vectorString"].startswith("CVSS:3.1/")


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
                    {"cve": {"id": "CVE-2024-0001", "descriptions": [{"lang": "en", "value": "Vuln 2024"}]}},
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
                    {"cve": {"id": "CVE-2023-0001", "descriptions": [{"lang": "en", "value": "Vuln 2023"}]}},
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
        assert idx_ws.cell(2, 1).value == "CVE-2024-0001" or idx_ws.cell(2, 1).value == "CVE-2023-0001"
        assert idx_ws.cell(3, 1).value == "CVE-2024-0001" or idx_ws.cell(3, 1).value == "CVE-2023-0001"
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
    """Test extract_entry from validate_xlsx handles None descriptions."""
    extracted = validate_extract_entry({"descriptions": None})
    assert extracted["cve_id"] == ""
    assert extracted["description"] == ""


def test_validate_extract_entry_none_metrics():
    """Test extract_entry from validate_xlsx handles None metrics."""
    extracted = validate_extract_entry({"metrics": None})
    assert extracted["cve_id"] == ""
    assert extracted["baseScore"] == ""


def test_validate_extract_entry_empty_cve():
    """Test extract_entry from validate_xlsx handles empty dict."""
    extracted = validate_extract_entry({})
    assert extracted["cve_id"] == ""
    assert extracted["description"] == ""
    assert extracted["baseScore"] == ""
    assert extracted["severity"] == ""


def test_validate_extract_entry_mixed_none_and_valid():
    """Test extract_entry from validate_xlsx handles mixed None/valid fields."""
    extracted = validate_extract_entry({
        "id": None,
        "descriptions": [{"lang": "en", "value": "ok"}],
        "metrics": {"cvssMetricV31": [{"type": "Primary", "cvssData": {"baseScore": 7.5, "baseSeverity": "HIGH", "vectorString": "CVSS:3.1/AV:N"}}]},
        "published": None,
        "lastModified": None,
    })
    assert extracted["cve_id"] == ""
    assert extracted["description"] == "ok"
    assert extracted["baseScore"] == "7.5"
    assert extracted["severity"] == "HIGH"
    assert extracted["vectorString"] == "CVSS:3.1/AV:N"


def test_validate_extract_entry_cvssv2_secondary():
    """Test extract_entry falls back to secondary CVSS V2 metric."""
    extracted = validate_extract_entry({
        "id": "CVE-2020-1",
        "descriptions": [{"lang": "en", "value": "test"}],
        "metrics": {
            "cvssMetricV31": [{"type": "Secondary", "cvssData": None}],
            "cvssMetricV2": [{"type": "Secondary", "baseSeverity": "MEDIUM", "cvssData": {"version": "2.0", "vectorString": "AV:N/AC:L/Au:N/C:P/I:P/A:P", "baseScore": 5.0}}]
        }
    })
    assert extracted["cve_id"] == "CVE-2020-1"
    assert extracted["baseScore"] == "5.0"
    assert extracted["severity"] == "MEDIUM"
    assert extracted["vectorString"] == "AV:N/AC:L/Au:N/C:P/I:P/A:P"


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
    extracted = extract_entry({
        "id": "CVE-2020-1",
        "descriptions": [{"lang": "en", "value": "test"}],
    })
    assert extracted["cve_id"] == "CVE-2020-1"
    assert extracted["description"] == "test"
    assert extracted["baseScore"] == ""
    assert extracted["severity"] == ""
    assert extracted["vectorString"] == ""


def test_extract_entry_empty_descriptions_list():
    """Test extract_entry with empty descriptions list."""
    extracted = extract_entry({
        "id": "CVE-2020-1",
        "descriptions": [],
    })
    assert extracted["cve_id"] == "CVE-2020-1"
    assert extracted["description"] == ""


def test_extract_entry_non_english_descriptions_only():
    """Test extract_entry when only non-English descriptions exist."""
    extracted = extract_entry({
        "id": "CVE-2020-1",
        "descriptions": [
            {"lang": "es", "value": "Spanish description"},
            {"lang": "fr", "value": "French description"},
        ],
    })
    assert extracted["cve_id"] == "CVE-2020-1"
    assert extracted["description"] == ""


def test_extract_entry_mixed_description_langs():
    """Test extract_entry picks first English description."""
    extracted = extract_entry({
        "id": "CVE-2020-1",
        "descriptions": [
            {"lang": "es", "value": "Spanish"},
            {"lang": "en", "value": "English primary"},
            {"lang": "en", "value": "English secondary"},
        ],
    })
    assert extracted["cve_id"] == "CVE-2020-1"
    assert extracted["description"] == "English primary"


def test_extract_entry_cvssv40_primary():
    """Test extract_entry finds Primary CVSS V4.0 metric."""
    extracted = extract_entry({
        "id": "CVE-2020-1",
        "descriptions": [{"lang": "en", "value": "test"}],
        "metrics": {
            "cvssMetricV40": [
                {"type": "Primary", "cvssData": {
                    "version": "4.0",
                    "vectorString": "CVSS:4.0/AV:N/AC:L/PR:N/UI:N/S:U/C:H/I:H/A:H",
                    "baseScore": 8.8,
                    "baseSeverity": "CRITICAL"
                }}
            ]
        }
    })
    assert extracted["cve_id"] == "CVE-2020-1"
    assert extracted["baseScore"] == 8.8
    assert extracted["severity"] == "CRITICAL"
    assert extracted["vectorString"].startswith("CVSS:4.0/")


def test_validate_extract_entry_cvssv40_primary():
    """Test validate_extract_entry finds Primary CVSS V4.0 metric."""
    extracted = validate_extract_entry({
        "id": "CVE-2020-1",
        "descriptions": [{"lang": "en", "value": "test"}],
        "metrics": {
            "cvssMetricV40": [
                {"type": "Primary", "cvssData": {
                    "version": "4.0",
                    "vectorString": "CVSS:4.0/AV:N/AC:L/PR:N/UI:N/S:U/C:H/I:H/A:H",
                    "baseScore": 8.8,
                    "baseSeverity": "CRITICAL"
                }}
            ]
        }
    })
    assert extracted["cve_id"] == "CVE-2020-1"
    assert extracted["baseScore"] == "8.8"
    assert extracted["severity"] == "CRITICAL"
    assert extracted["vectorString"].startswith("CVSS:4.0/")


def test_validate_extract_entry_tertiary_fallback():
    """Test validate_extract_entry falls back through all priority levels."""
    extracted = validate_extract_entry({
        "id": "CVE-2020-1",
        "descriptions": [{"lang": "en", "value": "test"}],
        "metrics": {
            "cvssMetricV31": [{"type": "Secondary", "cvssData": None}],
            "cvssMetricV2": [{"type": "Secondary", "baseSeverity": "MEDIUM"}]
        }
    })
    assert extracted["cve_id"] == "CVE-2020-1"
    # Should fall back to V2 metric without valid cvssData
    assert extracted["baseScore"] == ""
    assert extracted["severity"] == "MEDIUM"
    assert extracted["vectorString"] == ""
