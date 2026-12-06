---
description: Test-driven development workflow for the NVD CVE convertor pipeline
---
# Test-Driven Development (TDD)

## Purpose

Provides a test-driven development workflow for the NIST NVD CVE 2.0 Convertor project, ensuring 80%+ test coverage, proper test isolation, and comprehensive validation of the JSON-to-XLSX pipeline.

## Usage

```
/tdd [mode]
/tdd quick          # Essential TDD checks (default)
/tdd full           # Comprehensive TDD verification
/tdd test           # Run test suite with coverage
/tdd help           # Show detailed checklist
```

## Quick Mode (Default)

Runs essential TDD checks:

- Test coverage meets 80% threshold
- Critical data validation tests pass
- Key function behavior verified

## Full Mode

Comprehensive TDD verification includes:

- All quick checks plus:
- Full test suite execution
- Linting and type checking
- Data integrity validation
- Security scan of test code
- Code quality metrics

## Test Mode

Runs the actual test suite with coverage reporting:

```bash
/tdd test
```

This is equivalent to running:
```bash
python -m pytest --cov=download_nvd,json_to_xlsx,utils,validate_xlsx --cov-report=term-missing
```

## Verification Checks

### Test Coverage

| Check | Description |
|-------|-------------|
| Coverage Threshold | Minimum 80% code coverage required |
| Coverage Report | Generated in `coverage.json` |
| Critical Paths | Core functions (extract, convert, validate) tested |

### Test Suite Structure

| Category | Focus |
|----------|-------|
| Unit Tests | Individual functions, data extraction, validation |
| Integration Tests | JSON → XLSX pipeline end-to-end |
| Data Integrity | Bidirectional JSON ↔ XLSX validation |
| Edge Cases | Malformed input, missing fields, None handling |

### Code Quality

| Check | Description |
|-------|-------------|
| Linting | Ruff checks for code style and errors |
| Type Checking | MyPy strict type validation |
| Test Isolation | No external dependencies in unit tests |
| Fixture Usage | Test data via pytest fixtures |

## Examples

### Run Quick TDD Verification

```bash
/tdd quick
```

Equivalent to `python verify.py --mode quick` but focused on TDD metrics.

### Run Full TDD Verification

```bash
/tdd full
```

Runs comprehensive verification including coverage, linting, type checking, and data integrity.

### Run Test Suite

```bash
/tdd test
```

Runs the pytest test suite with coverage and outputs coverage percentage.

### Show Help

```bash
/tdd help
```

Shows this detailed checklist and usage information.

## Exit Codes

- `0`: All TDD checks passed (coverage ≥80%, all tests pass)
- `1`: One or more checks failed (coverage below 80% or tests failed)
- `2`: Usage error or invalid mode specified

## Integration with Verification System

The `/tdd` command integrates with the existing `verify.py` system:

- `/tdd quick` → Runs test coverage + data integrity checks
- `/tdd full` → Runs all verification checks including security and linting
- `/tdd test` → Runs pytest directly with coverage

The TDD workflow follows the Red-Green-Refactor cycle:

1. **RED:** Write a failing test defining expected behavior
2. **GREEN:** Write minimal code to make test pass
3. **REFACTOR:** Improve code structure while tests pass

## Related Commands

- `/verify` - Comprehensive verification system (full pipeline validation)
- `/security-scan` - Security analysis of codebase