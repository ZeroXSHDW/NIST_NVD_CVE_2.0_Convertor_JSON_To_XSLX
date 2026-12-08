---
description: Analyze test coverage for the NVD CVE convertor pipeline
---
# Test Coverage Analysis

## Purpose

Analyzes test coverage for the NIST NVD CVE 2.0 Convertor project, checking coverage thresholds, generating reports, and identifying untested code paths.

## Usage

```
/test-coverage [mode]
/test-coverage quick          # Essential coverage checks (default)
/test-coverage full           # Comprehensive coverage analysis
/test-coverage report         # Generate coverage report
/test-coverage help           # Show detailed checklist
```

## Quick Mode (Default)

Runs essential coverage checks:

- Test coverage meets 80% threshold
- Critical data validation tests pass
- Key function behavior verified
- Coverage summary with missing lines

## Full Mode

Comprehensive coverage analysis includes:

- Full test suite execution with coverage
- Coverage percentage by module
- Missing line analysis
- Edge case coverage validation
- Coverage trend comparison (if previous coverage exists)
- HTML coverage report generation

## Test Mode

Runs the actual test suite with coverage reporting:

```bash
/test-coverage test
```

Equivalent to running:
```bash
python -m pytest --cov=download_nvd,json_to_xlsx,utils,validate_xlsx --cov-report=term-missing --cov-report=html
```

## Coverage Threshold

| Check | Description |
|-------|-------------|
| **Coverage Threshold** | Minimum 80% code coverage required |
| **Coverage Report** | Generated in `coverage.json` |
| **HTML Report** | Generated in `htmlcov/` directory |
| **Critical Paths** | Core functions (extract, convert, validate) tested |

## Coverage Categories

### Unit Test Coverage

Tests individual functions and utilities in isolation.

| Function | Focus |
|----------|-------|
| `extract_description` | Data extraction from CVE JSON |
| `convert_json_to_xlsx` | JSON to XLSX pipeline |
| `check_data_integrity` | Data validation |
| `extract_english_description` | Description extraction |

### Integration Test Coverage

Tests the interaction between components (JSON → XLSX pipeline).

| Test Suite | Focus |
|------------|-------|
| `test_extract.py` | Data extraction functions |
| `test_verify.py` | Verification and validation |
| `test_run_pipeline_gaps.py` | Pipeline gap analysis |
| `test_download_nvd_gaps.py` | Download gap analysis |

### Edge Case Coverage

Tests error conditions and malformed input.

| Scenario | Tested |
|----------|--------|
| None input | `handle_none()` |
| Empty input | `handle_empty()` |
| Malformed JSON | `handle_malformed()` |
| Missing optional fields | `handle_missing_fields()` |

## Quick Examples

### Run Quick Coverage Check

```bash
/test-coverage quick
```

Equivalent to `python verify.py --mode quick` but focused on coverage metrics.

### Run Full Coverage Analysis

```bash
/test-coverage full
```

Runs comprehensive verification including coverage, linting, type checking, and data integrity.

### Generate Coverage Report

```bash
/test-coverage report
```

Generates both text and HTML coverage reports.

## Integration with Verification System

The `/test-coverage` command integrates with the existing `verify.py` system:

- `/test-coverage quick` → Runs test coverage + data integrity checks
- `/test-coverage full` → Runs all verification checks including security and linting
- `/test-coverage test` → Runs pytest directly with coverage

The coverage analysis follows the Red-Green-Refactor cycle:

1. **RED:** Identify gaps in test coverage
2. **GREEN:** Ensure critical paths are covered
3. **REFACTOR:** Improve test coverage while maintaining functionality

## Exit Codes

- `0`: All coverage checks passed (coverage ≥80%, all tests pass)
- `1`: One or more checks failed (coverage below 80% or tests failed)
- `2`: Usage error or invalid mode specified

## Related Commands

- `/tdd` - Test-driven development workflow (ensures TDD compliance)
- `/verify` - Comprehensive verification system (full pipeline validation)
- `/security-scan` - Security analysis of codebase

## Common Commands

```bash
# Run all tests with coverage
pytest --cov=json_to_xlsx,utils,validate_xlsx --cov-report=term-missing

# Run specific test file
pytest tests/test_extract.py -v --cov=json_to_xlsx --cov-report=term-missing

# Check coverage percentage
python -c "import json; d=json.load(open('coverage.json')); print(d['totals']['percent_covered'], '%')"

# Generate HTML coverage report
pytest --cov=json_to_xlsx,utils,validate_xlsx --cov-report=html
```