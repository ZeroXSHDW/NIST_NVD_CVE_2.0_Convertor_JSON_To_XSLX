"""
Shared utilities for NVD CVE 2.0 processing.

Provides common functions for text cleaning, value normalization,
and CVE entry extraction used across the pipeline.
"""

from __future__ import annotations

import json
import re
from pathlib import Path
from typing import Any

# Matches NVD 2.0 yearly feed filenames, e.g. nvdcve-2.0-2024.json.
# Dynamic feeds (modified/recent) deliberately do not match.
FEED_YEAR_PATTERN = re.compile(r"nvdcve-2\.0-(\d{4})\.json$")

# CVSS metric key priority order (V4.0 > V3.1 > V3.0 > V2)
CVSS_METRIC_KEYS = ["cvssMetricV40", "cvssMetricV31", "cvssMetricV30", "cvssMetricV2"]


def feed_year(filename: str | None) -> str | None:
    """Return the 4-digit year encoded in an NVD 2.0 feed filename, or None."""
    if filename is None:
        return None
    match = FEED_YEAR_PATTERN.match(filename)
    return match.group(1) if match else None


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
        with open(json_path, encoding="utf-8") as f:
            data = json.load(f)
    except (OSError, json.JSONDecodeError) as exc:
        print(f"Warning: skipping unreadable feed {json_path.name}: {exc}")
        return []

    if not isinstance(data, dict):
        print(f"Warning: skipping non-object feed {json_path.name}")
        return []

    vulns = data.get("vulnerabilities")
    if not isinstance(vulns, list):
        if vulns is None:
            return []
        print(f"Warning: skipping feed with non-list vulnerabilities: {json_path.name}")
        return []
    return vulns


def _normalize_line_endings(text: str) -> str:
    """
    Normalize line endings in a string: CRLF/CR → LF.
    Internal helper used by both clean_text() and normalize().
    """
    return text.replace("\r\n", "\n").replace("\n\r", "\n").replace("\r", "\n")


def clean_text(text: Any) -> str:
    """
    Normalize text by converting non-strings and normalizing line endings.

    .. deprecated:: 3.0
        Use normalize() for comprehensive value normalization.
        clean_text() is retained for backward compatibility but may be removed in a future version.
    Args:
        text: Input text that may be a string, bytes, None, or other type.

    Returns:
        Normalized string with CRLF/CR converted to LF.

    Examples:
        >>> clean_text("a\r\nb")
        'a\nb'
        >>> clean_text(None)
        ''
        >>> clean_text(42)
        '42'
        >>> clean_text(b"hello")
        'hello'
    """
    if isinstance(text, bytes):
        return (
            text.decode("utf-8", errors="replace")
            .replace("\r\n", "\n")
            .replace("\n\r", "\n")
            .replace("\r", "\n")
        )
    if not isinstance(text, str):
        # bool is a subclass of int in Python; map True -> "True", False -> "False"
        # via str() to avoid the int-branch confusion, but here we want plain str.
        return str(text or "")
    return _normalize_line_endings(text)


def normalize(val: Any) -> str:
    """
    Normalize a value for consistent comparison.

    Handles ``None``/``""`` → ``""``, ``bool`` → ``"True"/"False"``, numeric values
    (preserving int vs float representation), and normalizes line endings for strings.

    This is the primary normalization function; ``clean_text()`` is a lower-level
    utility that only handles line ending conversion and type coercion.

    Args:
        val: Value to normalize (any type)

    Returns:
        Normalized string representation

    Examples:
        >>> normalize(None)
        ''
        >>> normalize("")
        ''
        >>> normalize(True)
        'True'
        >>> normalize(42)
        '42'
        >>> normalize(9.8)
        '9.8'
        >>> normalize("hello\r\nworld")
        'hello\nworld'
    """
    # Handle None and empty string immediately
    if val is None or val == "":
        return ""

    # bool must be checked before int because bool is a subclass of int in Python
    if isinstance(val, bool):
        return str(val)

    # Try to normalize as a numeric value
    try:
        f = float(val)
    except (TypeError, ValueError):
        # Not numeric; normalize line endings via _normalize_line_endings()
        return _normalize_line_endings(str(val) if val is not None else "")

    # f is the float representation; now decide how to format the output
    if isinstance(val, int):
        # Integer: preserve exact form (no trailing ".0")
        return str(val)
    if isinstance(val, float):
        # Float: normalize representation
        return str(f)
    if isinstance(val, str):
        # String: try to preserve original if it looks like an integer
        try:
            int(val)
            return val
        except ValueError:
            # Not an integer string; return normalized float representation
            return str(f)
    # Fallback for any other type
    return str(f)


def extract_english_description(
    descriptions: Any,
) -> str:
    """
    Extract the first English description from a list of description dicts.

    Args:
        descriptions: List of dicts with 'lang' and 'value' keys, or None/other.

    Returns:
        Cleaned English description, or empty string if none found.
    """
    if not isinstance(descriptions, list):
        return ""
    for desc in descriptions:
        if not isinstance(desc, dict):
            continue
        if desc.get("lang") == "en":
            return normalize(desc.get("value", ""))
    return ""


def find_best_cvss_metric(
    metrics: Any | None,
    metric_keys: list[str] | None = None,
) -> tuple[str, dict[Any, Any]] | None:
    """
    Find the best CVSS metric from metrics dict following priority order.

    Priority:
    1. Primary metric (type='Primary') in version order V40 > V31 > V30 > V2
    2. Any metric with valid cvssData dict in version order
    3. First metric that carries a severity field, else the first metric

    Args:
        metrics: The metrics dict from a CVE entry.
        metric_keys: Ordered list of metric keys to check
            (e.g., cvssMetricV40, cvssMetricV31, etc.).
            Defaults to CVSS_METRIC_KEYS if None.

    Returns:
        Tuple of (metric_key, metric_dict) or None if no valid metric found
        (e.g., when ``metrics`` is empty or contains no parseable entries).
    """
    if metrics is None or not isinstance(metrics, dict):
        return None

    keys = metric_keys if metric_keys is not None else CVSS_METRIC_KEYS

    # First priority: Primary metric
    for key in keys:
        for m in metrics.get(key) or []:
            if isinstance(m, dict) and m.get("type") == "Primary":
                return (key, m)

    # Second priority: Any metric with valid cvssData dict
    for key in keys:
        for m in metrics.get(key) or []:
            if isinstance(m, dict) and isinstance(m.get("cvssData"), dict):
                return (key, m)

    # Third priority: first metric that carries a severity field, else the first metric.
    candidates = [(key, m) for key in keys for m in metrics.get(key) or [] if isinstance(m, dict)]
    for key, m in candidates:
        if m.get("baseSeverity") or m.get("severity"):
            return (key, m)
    return candidates[0] if candidates else None


def extract_cvss_data(
    metric: dict[str, Any],
) -> tuple[str | int | float, str, str]:
    """
    Extract baseScore, severity, and vectorString from a CVSS metric.

    Args:
        metric: A single metric dict (e.g., from cvssMetricV31 list).

    Returns:
        Tuple of (baseScore, severity, vectorString).
        baseScore is kept as int/float for Excel numeric storage,
        severity and vectorString are strings.
    """
    cvss_data = metric.get("cvssData")
    if not isinstance(cvss_data, dict):
        cvss_data = {}

    raw_score: Any = cvss_data.get("baseScore")
    if raw_score is None:
        base_score: str | int | float = ""
    elif isinstance(raw_score, (int, float)):
        base_score = raw_score
    else:
        base_score = str(raw_score)
    # Note: severity falls back to metric-level fields if not in cvssData
    severity = (
        cvss_data.get("baseSeverity") or metric.get("baseSeverity") or metric.get("severity") or ""
    )
    vector = cvss_data.get("vectorString") or ""

    return base_score, severity, vector


def extract_entry(cve_entry: dict[str, Any] | None) -> dict[str, str | int | float]:
    """
    Extract relevant fields from a CVE entry dictionary.

    Handles CVSS metrics in priority order:
    1. Primary metric (type='Primary')
    2. First available metric with valid cvssData if no Primary exists
    3. Best metric with baseSeverity/severity fields as fallback
    4. CVSS V4.0 > V3.1 > V3.0 > V2 version priority

    Args:
        cve_entry: A CVE entry dictionary from NVD JSON feed.
            None or non-dict entries are treated as empty.

    Returns:
        Dictionary with extracted fields: cve_id, description, published,
        lastModified, baseScore (int/float or empty str), severity, vectorString.
        baseScore is kept as int/float for Excel numeric storage.
        Other fields are always strings.

    Note:
        - Missing or malformed fields default to empty strings/"".
        - Duplicate CVE IDs across years: first occurrence wins.
        - baseScore numeric type preserved for Excel sorting/filtering.
    """
    if not isinstance(cve_entry, dict):
        cve_entry = {}

    cve_id = str(cve_entry.get("id") or "")
    description = extract_english_description(cve_entry.get("descriptions"))
    published = str(cve_entry.get("published") or "")
    last_modified = str(cve_entry.get("lastModified") or "")

    metrics = cve_entry.get("metrics")
    if not isinstance(metrics, dict):
        metrics = {}

    found_metric = find_best_cvss_metric(metrics, CVSS_METRIC_KEYS)

    base_score: str | int | float = ""
    severity: str = ""
    vector: str = ""

    if found_metric:
        _, m = found_metric
        base_score, severity, vector = extract_cvss_data(m)

    return {
        "cve_id": cve_id,
        "description": description,
        "published": published,
        "lastModified": last_modified,
        "baseScore": base_score,
        "severity": severity,
        "vectorString": vector,
    }


# --- Column Definitions ---

# Columns for annual sheets
COLUMNS: list[tuple[str, str]] = [
    ("cve_id", "CVE ID"),
    ("description", "Description (EN)"),
    ("published", "Published Date"),
    ("lastModified", "Last Modified Date"),
    ("baseScore", "Base Score"),
    ("severity", "Severity"),
    ("vectorString", "CVSS Vector"),
]

# Columns for the Master INDEX sheet
INDEX_COLUMNS: list[tuple[str, str]] = [
    ("cve_id", "CVE ID"),
    ("year", "Year/Sheet"),
    ("severity", "Severity"),
    ("baseScore", "Base Score"),
    ("summary", "Summary (Short Description)"),
]
