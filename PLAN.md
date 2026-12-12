# Plan: NIST NVD CVE 2.0 Convertor JSON To XSLX

## Overview

This project converts NIST NVD CVE 2.0 JSON feeds into a compiled XLSX workbook with annual sheets and a master INDEX. The codebase has **319/319 passing tests** and **94% test coverage** (exceeds the 80% threshold).

### Current Status

- **Test Results**: 319 passed, 0 failed ✅
- **Coverage**: 94% overall (target: ≥80%) ✅
- **Modules with high coverage**:
  - `download_nvd.py`: 98%
  - `json_to_xlsx.py`: 94%
  - `security_scanner.py`: 97%
  - `utils.py`: 100%
  - `validate_xlsx.py`: 97%
  - `run_pipeline.py`: 89%

- **Project Health**: All linting, type checking, and security scans pass

## Current Issues - Status

| Issue | Location | Status |
|-------|----------|--------|
| Bug 1: Variable name mismatch (`args` vs `parsed_args`) | `json_to_xlsx.py`, lines 328-334 | ✅ **Fixed** - code uses `parsed_args` consistently |
| Bug 2: Redefinition of `sys` | `json_to_xlsx.py`, line 346 | ✅ **Not present** - no redundant `import sys` |
| Test Failure 3: parse_args monkeypatch | `tests/test_extract.py` | ✅ **Fixed** - lambdas accept proper parameters |
| Test Failure 4: download_nvd network test import | `tests/test_extract.py` | ✅ **Fixed** - `requests` imported at module level |

## Phase 1: Maintain and Stabilize ✅

### Status: Complete

All critical bugs have been fixed and all 319 tests pass. Coverage is at 94%.

### Completed Items

- [x] Fixed `json_to_xlsx.py` variable name mismatch (used `parsed_args` instead of `args`)
- [x] Fixed test monkeypatch issues for `parse_args`
- [x] Fixed `requests` import in download_nvd tests
- [x] Verified all 319 tests pass
- [x] Confirmed coverage ≥80% (currently 94%)
- [x] Verified linting and type checking pass

## Phase 2: Feature Enhancements (TDD Approach)

### Priority 2.1: CVE Filtering by Severity and Date Range

The code already has severity_filter and date_range parameters implemented in `build_workbook()` and `write_year_sheet()`. However, the CLI argument parsing and full TDD test coverage should be verified.

#### Current Implementation Status

- `build_workbook()` accepts `severity_filter: list[str] | None = None` and `date_range: tuple[str, str] | None = None`
- `write_year_sheet()` applies both filters
- `parse_args()` supports `--severity-filter` and `--date-range` CLI arguments

#### Enhancement Opportunities

1. **Add CLI `--severity-filter` and `--date-range` integration testing**
2. **Ensure edge cases are covered** (empty filters, invalid date formats, etc.)
3. **Add type hints** using `Literal` for severity levels

#### TDD Cycle for Filtering Features

**RED Phase**: Write tests that exercise filtering edge cases

```python
def test_build_workbook_with_severity_filter_all_low():
    """Test that severity_filter=['LOW'] excludes all but LOW CVEs."""
    ...


def test_build_workbook_with_date_range_invalid_format():
    """Test that invalid date range still processes all CVEs gracefully."""
    ...
```

**GREEN Phase**: Ensure implementation handles all edge cases

**REFACTOR Phase**: Extract filtering logic to reusable helpers

### Priority 2.2: Enhance CLI Verbosity Support

The `parse_args()` already includes `--verbosity` argument (0=quiet, 1=normal, 2=debug). Consider:

- Using verbosity to control output formatting
- Adding `--verbose` as a alias for `--verbosity 2`

### Priority 2.3: Documentation Improvements

Enhance README and docs with:

- Quick Start Guide
- Data Sources (NVD feed URLs)
- Output File Format Reference
- Troubleshooting Guide
- Performance Considerations

## Phase 3: Code Modernization

### Priority 3.1: Pattern Matching (Python 3.10+)

Replace if/elif chains with match/case where appropriate:

- CVSS metric selection logic
- Error handling branches

Example:
```python
def select_cvss_metric(metrics: dict, version: str) -> dict | None:
    match version:
        case "4.0":
            return metrics.get("cvssMetricV40", [None])[0]
        case "3.1":
            return metrics.get("cvssMetricV31", [None])[0]
        case _:
            return None
```

### Priority 3.2: Type Hints Enhancement

Add more precise type hints:

- `Literal` for severity levels: `SeverityLevel = Literal["LOW", "MEDIUM", "HIGH", "CRITICAL"]`
- `TypedDict` for CVE entry structure
- `Protocol` for duck-typing interfaces

## Phase 4: Performance & Scalability

### Priority 4.1: Streaming JSON Processing

For very large feeds, implement streaming with `ijson`:

```python
def stream_vulnerabilities(json_path: Path) -> Iterator[dict]:
    """Stream CVE vulnerabilities without loading entire file."""
    import ijson

    with ijson.items(open(json_path, "rb"), "vulnerabilities.item") as vulns:
        for vuln in vulns:
            yield vuln
```

### Priority 4.2: Parallel Processing

Enable parallel processing for:
- Multiple yearly feeds (process in parallel threads/processes)
- CVE entry extraction (when safe to do so)

## Verification Checklist

Before each commit:

- [ ] All tests pass (319/319)
- [ ] Code coverage ≥80% (current: 94%)
- [ ] No security vulnerabilities found
- [ ] Linting passes (ruff check)
- [ ] Type checking passes (mypy --strict)
- [ ] Security scanner passes
- [ ] Data integrity validated
- [ ] End-to-end pipeline works correctly

## Risk Assessment

| Risk | Mitigation |
|------|------------|
| Breaking existing functionality | Maintain full test coverage (319 tests) |
| Performance regression | Add benchmarks and monitor |
| Security vulnerabilities in new code | Run security_scanner.py |
| Data integrity issues | Validate against JSON after changes |

## Next Steps

1. ✅ Run full test suite - baseline established (319 tests, 94% coverage)
2. ✅ Run security scanner - no issues found
3. ✅ Execute verify.py - all checks passed
4. 🔄 Begin implementation of filtering feature enhancements
5. Use TDD for all new development
6. Enhance documentation and CLI usability
7. Modernize code with pattern matching and type hints

---

*Plan updated: Current date*
*Coverage: 94%*
*Tests: 319/319 passing*