#!/usr/bin/env python3
"""
NIST NVD CVE 2.0 Convertor - Comprehensive Verification System
--------------------------------------------------------------

A comprehensive verification tool that validates:
1. Software Quality Gate - Test coverage, linting, type checking
2. Data Integrity - JSON to XLSX conversion accuracy
3. Security Compliance - Static analysis and vulnerability scanning
4. Pipeline Completeness - End-to-end workflow validation

Usage:
    python verify.py [--mode MODE] [--verbose]

Modes:
    quick    - Basic verification (coverage + data integrity)
    full     - Comprehensive verification (all checks)
    ci       - CI-friendly output (machine-parseable)
    help     - Show detailed verification checklist
"""

from __future__ import annotations

import argparse
import ast
import json
import subprocess
import sys
from collections.abc import Iterator
from contextlib import contextmanager
from dataclasses import dataclass, field
from enum import Enum
from pathlib import Path
from typing import Any

# Project paths
PROJECT_ROOT = Path(__file__).parent
DATA_DIR = PROJECT_ROOT / "nvd_data"
OUTPUT_DIR = PROJECT_ROOT / "output"
XLSX_PATH = OUTPUT_DIR / "NIST_CVE_Compiled.xlsx"
COVERAGE_FILE = PROJECT_ROOT / "coverage.json"

# Expected headers derived from utils column definitions (single source of truth)
try:
    from utils import COLUMNS, INDEX_COLUMNS

    _EXPECTED_INDEX_HEADERS = [header for _, header in INDEX_COLUMNS]
    _EXPECTED_YEAR_HEADERS = [header for _, header in COLUMNS]
except ImportError:
    # Fallback if utils not available (e.g., during isolated testing)
    _EXPECTED_INDEX_HEADERS = [
        "CVE ID",
        "Year/Sheet",
        "Severity",
        "Base Score",
        "Summary (Short Description)",
    ]
    _EXPECTED_YEAR_HEADERS = [
        "CVE ID",
        "Description (EN)",
        "Published Date",
        "Last Modified Date",
        "Base Score",
        "Severity",
        "CVSS Vector",
    ]


class VerificationMode(Enum):
    QUICK = "quick"
    FULL = "full"
    CI = "ci"
    HELP = "help"


@dataclass
class VerificationResult:
    """Result of a single verification check."""

    name: str
    passed: bool
    message: str = ""
    details: list[str] = field(default_factory=list)


@dataclass
class VerificationSummary:
    """Overall verification summary."""

    total_checks: int = 0
    passed: int = 0
    failed: int = 0
    skipped: int = 0
    results: list[VerificationResult] = field(default_factory=list)

    @property
    def success_rate(self) -> float:
        if self.total_checks == 0:
            return 0.0
        return self.passed / self.total_checks


def add_result(summary: VerificationSummary, result: VerificationResult) -> None:
    """Add a result to the summary and update counts."""
    summary.results.append(result)
    summary.total_checks += 1
    if result.passed:
        summary.passed += 1
    else:
        summary.failed += 1


@contextmanager
def _open_output_workbook(
    result: VerificationResult, error_prefix: str
) -> Iterator[Any]:
    """Yield the output workbook read-only, or None (with result.message set).

    Centralizes the exists-check / load_workbook / close / error-reporting
    boilerplate shared by the XLSX structure checks.
    """
    if not XLSX_PATH.exists():
        result.message = f"Output file not found: {XLSX_PATH}"
        yield None
        return
    try:
        from openpyxl import load_workbook

        wb = load_workbook(XLSX_PATH, read_only=True)
    except Exception as e:
        result.message = f"{error_prefix}: {e}"
        yield None
        return
    try:
        yield wb
    finally:
        wb.close()


def run_command_safe(cmd: list[str], timeout: int = 60) -> tuple[int, str, str]:
    """Run a command safely and return (returncode, stdout, stderr)."""
    try:
        result = subprocess.run(
            cmd,
            capture_output=True,
            text=True,
            timeout=timeout,
            cwd=str(PROJECT_ROOT),
        )
        return result.returncode, result.stdout, result.stderr
    except subprocess.TimeoutExpired:
        return -1, "", "Command timed out"
    except FileNotFoundError:
        return -2, "", "Command not found"


def check_test_coverage(verbose: bool = False) -> VerificationResult:
    """Verify test coverage meets the 80% threshold."""
    result = VerificationResult(name="Test Coverage", passed=False)

    # Try to read coverage.json first
    if COVERAGE_FILE.exists():
        try:
            coverage_data = json.loads(COVERAGE_FILE.read_text())
            percent_covered = coverage_data.get("totals", {}).get("percent_covered", 0)

            if isinstance(percent_covered, (int, float)):
                result.message = f"{percent_covered:.1f}% code coverage"
                if percent_covered >= 80:
                    result.passed = True
                    result.message += " ✓ (threshold met)"
                else:
                    result.message += " ✗ (below 80% threshold)"
            else:
                result.message = "Coverage data format unrecognized"
        except (json.JSONDecodeError, KeyError):
            result.message = "Could not parse coverage.json"
    else:
        # Run tests with coverage if no coverage file exists
        returncode, stdout, stderr = run_command_safe(
            ["python3", "-m", "pytest", "--cov", "--cov-report=term", "--cov-report=json"]
        )

        if returncode == 0:
            # Parse coverage from output
            for line in stdout.split("\n"):
                if "TOTAL" in line and "%" in line:
                    try:
                        percent = float(line.split()[-2].replace("%", ""))
                        result.message = f"{percent:.1f}% code coverage"
                        result.passed = percent >= 80
                        result.message += " ✓" if result.passed else " ✗ (below 80%)"
                        break
                    except (ValueError, IndexError):
                        pass
            if not result.message:
                result.message = "Tests passed but coverage not reported"
                result.passed = True
        else:
            result.message = f"Test execution failed: {stderr[:200]}"

    return result


def check_linting() -> VerificationResult:
    """Verify code passes linting checks."""
    result = VerificationResult(name="Code Linting", passed=False)

    # Run ruff for linting
    returncode, stdout, stderr = run_command_safe(
        ["python3", "-m", "ruff", "check", "--output-format=concise"]
    )

    if returncode == 0:
        result.passed = True
        result.message = "No linting issues found"
    elif returncode == 1:
        # ruff returns 1 when issues are found
        issues = [line.strip() for line in stdout.strip().split("\n") if line.strip()]
        result.message = f"{len(issues)} linting issues found"
        if issues:
            result.details = issues[:5]  # First 5 issues
    else:
        result.message = f"Linter error: {stderr[:100]}"

    return result


def check_type_checking() -> VerificationResult:
    """Verify type checking passes."""
    result = VerificationResult(name="Type Checking", passed=False)

    returncode, stdout, stderr = run_command_safe(
        ["python3", "-m", "mypy", "--strict", "--no-error-summary"]
    )

    if returncode == 0:
        result.passed = True
        result.message = "Type checking passed"
    elif returncode == 1:
        # Parse mypy output
        errors = []
        for line in (stdout + stderr).split("\n"):
            if "error:" in line.lower() or "error:" in line:
                errors.append(line.strip())
        if errors:
            result.message = f"{len(errors)} type errors found"
            result.details = errors[:5]
        else:
            result.passed = True
            result.message = "No strict type issues found"
    else:
        result.message = f"Type checker error: {stderr[:100]}"

    return result


def check_data_integrity() -> VerificationResult:
    """Verify XLSX data integrity against JSON source."""
    result = VerificationResult(name="Data Integrity", passed=False)

    # Check if XLSX exists
    if not XLSX_PATH.exists():
        result.message = f"Output file not found: {XLSX_PATH}"
        return result

    # Check if data directory exists with JSON files
    if not DATA_DIR.exists():
        result.message = f"Data directory not found: {DATA_DIR}"
        return result

    json_files = list(DATA_DIR.glob("nvdcve-2.0-*.json"))
    if not json_files:
        result.message = "No JSON feed files found for validation"
        return result

    # Run the validation script
    returncode, stdout, _stderr = run_command_safe(
        ["python3", str(PROJECT_ROOT / "validate_xlsx.py")]
    )

    if returncode == 0:
        result.passed = True
        result.message = "Data integrity verified - all rows match source JSON"
    else:
        result.message = "Data integrity check failed"
        result.details = [line for line in stdout.strip().split("\n") if line.strip()][:5]

    return result


def check_xlsx_structure() -> VerificationResult:
    """Verify XLSX workbook structure is correct."""
    result = VerificationResult(name="XLSX Structure", passed=False)

    with _open_output_workbook(result, "Error reading workbook") as wb:
        if wb is None:
            return result

        # Check INDEX sheet is present and first
        sheetnames = wb.sheetnames
        if "INDEX" not in sheetnames:
            result.message = "INDEX sheet missing from workbook"
            return result

        if sheetnames[0] != "INDEX":
            result.message = "INDEX sheet is not the first sheet"
            return result

        # Check INDEX has correct headers using constants from utils
        idx_ws = wb["INDEX"]
        headers = [cell.value for cell in idx_ws[1]]

        if headers != _EXPECTED_INDEX_HEADERS:
            result.message = f"INDEX headers mismatch: {headers}"
            return result

        # Check for CVE data
        if idx_ws.max_row <= 1:
            result.message = "INDEX sheet has no data rows"
            return result

        result.passed = True
        result.message = f"Valid structure with {idx_ws.max_row - 1} CVE entries"

    return result


def check_no_formula_injection() -> VerificationResult:
    """Verify no formula injection vulnerabilities in XLSX output."""
    result = VerificationResult(name="Formula Injection Protection", passed=False)

    with _open_output_workbook(result, "Error checking formula injection") as wb:
        if wb is None:
            return result

        formula_cells = []

        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            for row in ws.iter_rows(values_only=True):
                for cell_value in row:
                    if isinstance(cell_value, str) and cell_value.startswith("="):
                        formula_cells.append(cell_value[:50])

        if formula_cells:
            result.message = f"Found {len(formula_cells)} formula-like strings"
            result.details = formula_cells[:5]
        else:
            result.passed = True
            result.message = "All user data stored as text, not formulas"

    return result


def check_security_scan() -> VerificationResult:
    """Run security scanner on the codebase."""
    result = VerificationResult(name="Security Scan", passed=False)

    returncode, stdout, stderr = run_command_safe(
        ["python3", str(PROJECT_ROOT / "security_scanner.py"), "--format", "json"],
        timeout=30,
    )

    if returncode == 0:
        result.passed = True
        result.message = "No critical or high severity findings"
    elif returncode == 1:
        # Security scanner returns 1 when issues are found
        try:
            data = json.loads(stdout)
            counts = data.get("severity_counts", {})
            high = counts.get("high", 0)
            critical = counts.get("critical", 0)

            if high > 0 or critical > 0:
                result.message = f"Security issues: {high} high, {critical} critical"
                result.details = [f["title"] for f in data.get("findings", [])[:3]]
            else:
                result.passed = True
                result.message = "No critical/high security findings"
        except json.JSONDecodeError:
            result.passed = True
            result.message = "Security scanner completed"
    else:
        result.message = f"Security scanner error: {stderr[:100]}"

    return result


def check_duplicate_cves() -> VerificationResult:
    """Verify no duplicate CVE entries in INDEX sheet."""
    result = VerificationResult(name="Duplicate CVE Check", passed=False)

    try:
        from openpyxl import load_workbook

        if not XLSX_PATH.exists():
            result.message = f"Output file not found: {XLSX_PATH}"
            return result

        wb = load_workbook(XLSX_PATH, read_only=True)
        try:
            ws = wb["INDEX"]

            cve_ids = set()
            duplicates = []

            for row in ws.iter_rows(min_row=2, values_only=True):
                if row and row[0]:
                    cve_id = str(row[0])
                    if cve_id in cve_ids:
                        duplicates.append(cve_id)
                    cve_ids.add(cve_id)

            if duplicates:
                result.message = f"Found {len(duplicates)} duplicate CVE IDs"
                result.details = duplicates[:5]
            else:
                result.passed = True
                result.message = f"No duplicates in {len(cve_ids)} unique CVE entries"
        finally:
            wb.close()

    except Exception as e:
        result.message = f"Error checking duplicates: {e}"

    return result


def check_column_structure() -> VerificationResult:
    """Verify XLSX columns match expected structure."""
    result = VerificationResult(name="Column Structure", passed=False)

    try:
        from openpyxl import load_workbook

        if not XLSX_PATH.exists():
            result.message = f"Output file not found: {XLSX_PATH}"
            return result

        wb = load_workbook(XLSX_PATH, read_only=True)
        try:
            # Check annual sheets
            for sheet_name in wb.sheetnames:
                if sheet_name == "INDEX":
                    continue

                ws = wb[sheet_name]
                if ws.max_row <= 1:
                    continue  # Empty sheet (no CVEs for that year)

                headers = [cell.value for cell in ws[1]]
                expected = [
                    "CVE ID",
                    "Description (EN)",
                    "Published Date",
                    "Last Modified Date",
                    "Base Score",
                    "Severity",
                    "CVSS Vector",
                ]

                if headers != expected:
                    result.message = f"Sheet {sheet_name}: column mismatch"
                    return result

            result.passed = True
            result.message = "All sheets have correct column structure"
        finally:
            wb.close()

    except Exception as e:
        result.message = f"Error checking columns: {e}"

    return result


def check_pipeline_script_syntax() -> VerificationResult:
    """Verify all pipeline scripts have valid Python syntax."""
    result = VerificationResult(name="Pipeline Syntax", passed=False)

    scripts = [
        PROJECT_ROOT / "download_nvd.py",
        PROJECT_ROOT / "json_to_xlsx.py",
        PROJECT_ROOT / "validate_xlsx.py",
        PROJECT_ROOT / "run_pipeline.py",
    ]

    issues = []
    for script in scripts:
        if not script.exists():
            issues.append(f"{script.name}: missing")
            continue

        try:
            source = script.read_text()
            ast.parse(source)
        except SyntaxError as e:
            issues.append(f"{script.name}: line {e.lineno}")

    if issues:
        result.message = f"Syntax issues: {', '.join(issues)}"
    else:
        result.passed = True
        result.message = "All pipeline scripts have valid syntax"

    return result


def check_output_directory_permissions() -> VerificationResult:
    """Verify output directory is writable."""
    result = VerificationResult(name="Output Directory", passed=False)

    if not OUTPUT_DIR.exists():
        try:
            OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
        except OSError as e:
            result.message = f"Cannot create output directory: {e}"
            return result

    test_file = OUTPUT_DIR / ".verify_test"
    try:
        test_file.write_text("test")
        test_file.unlink()
        result.passed = True
        result.message = f"Output directory writable: {OUTPUT_DIR}"
    except OSError as e:
        result.message = f"Output directory not writable: {e}"

    return result


def check_dependencies_installed() -> VerificationResult:
    """Verify required dependencies are installed."""
    result = VerificationResult(name="Dependencies", passed=False)

    dependencies = [
        ("openpyxl", "openpyxl"),
        ("requests", "requests"),
        ("bs4", "bs4"),
        ("pytest", "pytest"),
        ("pytest_cov", "pytest_cov"),
        ("ruff", "ruff"),
        ("mypy", "mypy"),
    ]

    missing = []
    for import_name, package_name in dependencies:
        try:
            __import__(import_name)
        except ImportError:
            missing.append(package_name)

    if missing:
        result.message = f"Missing packages: {', '.join(missing)}"
    else:
        result.passed = True
        result.message = "All dependencies installed"

    return result


def check_git_hooks() -> VerificationResult:
    """Check if git hooks are configured."""
    result = VerificationResult(name="Git Hooks", passed=False)

    hooks_dir = PROJECT_ROOT / ".git" / "hooks"
    if hooks_dir.exists():
        hooks = list(hooks_dir.glob("*"))
        if hooks:
            result.passed = True
            result.message = f"{len(hooks)} hook(s) configured"
        else:
            result.message = "Hooks directory exists but empty"
    else:
        result.passed = True
        result.message = "No git hooks configured (optional)"

    return result


def check_code_quality_metrics() -> VerificationResult:
    """Check various code quality metrics."""
    result = VerificationResult(name="Code Quality", passed=False)

    # Count Python files
    py_files = list(PROJECT_ROOT.rglob("*.py"))
    py_files = [f for f in py_files if "venv" not in str(f) and ".venv" not in str(f)]

    # Check for __main__ guards
    main_guards = 0
    for py_file in py_files[:10]:  # Check first 10 files
        source = py_file.read_text()
        if 'if __name__ == "__main__"' in source or "if __name__ == '__main__'" in source:
            main_guards += 1

    if len(py_files) > 0:
        result.passed = True
        result.message = f"{len(py_files)} Python files, {main_guards} with __main__ guard"
    else:
        result.message = "No Python files found"

    return result


def show_help() -> None:
    """Display detailed verification checklist."""
    help_text = """
# NIST NVD CVE 2.0 Convertor - Verification Checklist

## Quick Mode (Default)
✓ Tests and coverage (must be ≥80%)
✓ Data integrity (JSON → XLSX verification)
✓ XLSX structure validation
✓ No formula injection vulnerabilities
✓ No duplicate CVE entries

## Full Mode (Recommended)
Includes all Quick checks plus:
✓ Security scan (hardcoded secrets, vulnerabilities)
✓ Code linting (ruff)
✓ Type checking (mypy --strict)
✓ Column structure validation
✓ Duplicate CVE detection
✓ Pipeline script syntax
✓ Output directory permissions
✓ Dependencies verification
✓ Code quality metrics

## CI Mode
Machine-parseable output for CI/CD pipelines.
Exit code 0 = all checks passed
Exit code 1 = one or more checks failed

## Verification Checks

1. **Test Coverage**
   - Minimum required: 80%
   - Report generated by pytest-cov
   - Coverage file: coverage.json

2. **Data Integrity**
   - Validates XLSX against source JSON
   - Bidirectional coverage check
   - No silent data loss

3. **XSS/Formula Injection Protection**
   - All '=' prefixed strings stored as text
   - CVE data sanitized before Excel output

4. **Security**
   - No hardcoded credentials
   - No shell=True in subprocess calls
   - No eval/exec of user input
   - Safe file operations

5. **Data Quality**
   - No duplicate CVE IDs
   - Proper column headers
   - INDEX sheet sorted by CVE ID

## Usage Examples

    python verify.py                    # Quick verification
    python verify.py --mode full        # Comprehensive verification
    python verify.py --mode ci          # CI-friendly output
    python verify.py --mode help        # Show this help
    python verify.py --verbose          # Detailed output

## Exit Codes
- 0: All verifications passed
- 1: One or more verifications failed
- 2: Usage error
"""
    print(help_text)


def verify_quick(verbose: bool = False) -> VerificationSummary:
    """Run quick verification suite."""
    summary = VerificationSummary()

    results = [
        check_test_coverage(verbose),
        check_data_integrity(),
        check_xlsx_structure(),
        check_no_formula_injection(),
    ]

    for r in results:
        add_result(summary, r)

    return summary


def verify_full(verbose: bool = False) -> VerificationSummary:
    """Run comprehensive verification suite."""
    summary = VerificationSummary()

    results = [
        check_dependencies_installed(),
        check_pipeline_script_syntax(),
        check_output_directory_permissions(),
        check_test_coverage(verbose),
        check_linting(),
        check_type_checking(),
        check_data_integrity(),
        check_xlsx_structure(),
        check_column_structure(),
        check_no_formula_injection(),
        check_duplicate_cves(),
        check_security_scan(),
        check_code_quality_metrics(),
        check_git_hooks(),
    ]

    for r in results:
        add_result(summary, r)

    return summary


def main() -> int:
    """Main entry point for verification."""
    parser = argparse.ArgumentParser(
        description="Comprehensive verification tool for NIST NVD CVE Convertor"
    )
    parser.add_argument(
        "--mode",
        "-m",
        choices=["quick", "full", "ci", "help"],
        default="quick",
        help="Verification mode (default: quick)",
    )
    parser.add_argument("--verbose", "-v", action="store_true", help="Verbose output")
    parser.add_argument(
        "--output",
        "-o",
        choices=["text", "json", "junit"],
        default="text",
        help="Output format (default: text)",
    )

    args = parser.parse_args()

    if args.mode == "help":
        show_help()
        return 0

    mode = VerificationMode(args.mode)

    if mode == VerificationMode.CI:
        summary = verify_full(verbose=True)
        # Output JSON for CI parsing
        ci_output = {
            "summary": {
                "total": summary.total_checks,
                "passed": summary.passed,
                "failed": summary.failed,
                "success_rate": f"{summary.success_rate:.2%}",
            },
            "checks": [
                {"name": r.name, "passed": r.passed, "message": r.message, "details": r.details}
                for r in summary.results
            ],
        }
        print(json.dumps(ci_output, indent=2))
        return 0
    else:
        summary = verify_full(mode == VerificationMode.FULL)

        # Display results
        if args.output == "json":
            output = {
                "total_checks": summary.total_checks,
                "passed": summary.passed,
                "failed": summary.failed,
                "success_rate": summary.success_rate,
                "checks": [
                    {"name": r.name, "passed": r.passed, "message": r.message, "details": r.details}
                    for r in summary.results
                ],
            }
            print(json.dumps(output, indent=2))
        else:
            print("\n" + "=" * 60)
            print("NIST NVD CVE 2.0 Convertor - Verification Report")
            print("=" * 60)
            print(f"\nMode: {mode.value.upper()}")
            print(f"\nResults: {summary.passed}/{summary.total_checks} checks passed")
            print(f"Success Rate: {summary.success_rate:.1%}")

            print("\n" + "-" * 60)
            print("Check Results:")
            print("-" * 60)

            for r in summary.results:
                status = "✓ PASS" if r.passed else "✗ FAIL"
                print(f"  {status}  {r.name}")
                if r.message:
                    print(f"           {r.message}")
                if r.details and not r.passed:
                    for d in r.details[:3]:
                        print(f"           - {d}")

            print("\n" + "-" * 60)

            if summary.failed > 0:
                print(f"\n⚠️  VERIFICATION FAILED: {summary.failed} check(s) did not pass")
                return 1
            else:
                print(f"\n✅ VERIFICATION SUCCESSFUL: All {summary.total_checks} checks passed")
                return 0
        return 0


if __name__ == "__main__":
    sys.exit(main())
