---
description: Run comprehensive verification for the NVD CVE convertor pipeline
---

# Verify - Comprehensive Verification System

## Purpose

Runs comprehensive verification checks for the NIST NVD CVE 2.0 Convertor pipeline, ensuring:
- Test coverage meets quality thresholds (80% minimum)
- Data integrity between source JSON and output XLSX
- Security compliance (no injection vulnerabilities, hardcoded secrets)
- Code quality (linting, type checking)

## Usage

```
/verify [mode]
/verify quick   # Default: Essential checks
/verify full    # Comprehensive: All checks
/verify ci      # CI-friendly JSON output
/verify help    # Show detailed checklist
```

## Verification Checks

| Check | Description |
|-------|-------------|
| Dependencies | Verifies all required packages are installed |
| Pipeline Syntax | Validates Python syntax for all scripts |
| Test Coverage | Runs tests with coverage, requires 80%+ |
| Code Linting | Ruff linting for code quality |
| Type Checking | Mypy strict type checking |
| Data Integrity | Validates XLSX against JSON source |
| XLSX Structure | Verifies workbook structure and sheets |
| Column Structure | Validates column headers match spec |
| Formula Injection | Ensures no Excel formula injection |
| Duplicate CVEs | Checks for duplicate CVE entries |
| Security Scan | Static analysis for vulnerabilities |
| Code Quality | Metrics on code organization |
| Git Hooks | Status of git hook configuration |

## Exit Codes

- `0`: All verifications passed
- `1`: One or more verifications failed

## Examples

```bash
# Quick verification (default)
python verify.py

# Comprehensive verification
python verify.py --mode full

# CI-friendly output
python verify.py --mode ci

# JSON format output
python verify.py --output json

# Verbose output
python verify.py --verbose
```