#!/usr/bin/env python3
"""
Test Coverage Analysis for NIST NVD CVE 2.0 Convertor
=======================================================

Analyzes test coverage for the NIST NVD CVE 2.0 Convertor project,
checking coverage thresholds, generating reports, and identifying
untested code paths.

Usage:
    python test_coverage.py [quick|full|report|test|help]

Modes:
    quick   - Essential coverage checks (default)
    full    - Comprehensive coverage analysis
    report  - Generate coverage reports (term + HTML + JSON)
    test    - Run test suite with coverage
    help    - Show detailed checklist
"""

from __future__ import annotations

import argparse
import json
import subprocess
import sys
from pathlib import Path

# Project paths
PROJECT_ROOT = Path(__file__).parent
COVERAGE_FILE = PROJECT_ROOT / "coverage.json"
HTML_COV_DIR = PROJECT_ROOT / "htmlcov"

# Coverage threshold
MIN_COVERAGE = 80.0

# Modules to track
MODULES = [
    "download_nvd",
    "json_to_xlsx",
    "utils",
    "validate_xlsx",
    "run_pipeline",
    "security_scanner",
]


def run_command(cmd: list[str], capture: bool = True) -> tuple[int, str, str]:
    """Run a command and return (returncode, stdout, stderr)."""
    try:
        result = subprocess.run(
            cmd,
            capture_output=capture,
            text=True,
            cwd=str(PROJECT_ROOT),
            timeout=120,
        )
        return result.returncode, result.stdout, result.stderr
    except subprocess.TimeoutExpired:
        return -1, "", "Command timed out"
    except FileNotFoundError:
        return -2, "", "Command not found"


def check_coverage_threshold(verbose: bool = False) -> bool:
    """Check if test coverage meets the 80% threshold."""
    print("Checking test coverage threshold...")

    # Run tests with coverage - use --cov=. to cover all modules properly
    cmd = [
        "python3",
        "-m",
        "pytest",
        "--cov=.",
        "--cov-report=term-missing",
        "--cov-report=json",
    ]

    returncode, _stdout, stderr = run_command(cmd)

    if returncode != 0:
        print(f"✗ Tests failed: {stderr[:200]}")
        return False

    # Read coverage.json
    if COVERAGE_FILE.exists():
        try:
            with open(COVERAGE_FILE) as f:
                coverage_data = json.load(f)

            percent_covered = coverage_data.get("totals", {}).get("percent_covered", 0)

            if isinstance(percent_covered, (int, float)):
                print(f"Coverage: {percent_covered:.1f}%")

                if percent_covered >= MIN_COVERAGE:
                    print(f"✓ Coverage threshold met ({percent_covered:.1f}% >= {MIN_COVERAGE}%)")
                    return True
                else:
                    print(f"✗ Coverage below threshold ({percent_covered:.1f}% < {MIN_COVERAGE}%)")
                    return False
            else:
                print("✗ Could not parse coverage percentage")
                return False

        except (json.JSONDecodeError, KeyError) as e:
            print(f"✗ Error parsing coverage.json: {e}")
            return False
    else:
        print("✗ coverage.json not generated")
        return False


def run_full_coverage_analysis() -> bool:
    """Run comprehensive coverage analysis."""
    print("=" * 60)
    print("NIST NVD CVE 2.0 Convertor - Full Coverage Analysis")
    print("=" * 60)

    # Run tests with all coverage reports
    cmd = [
        "python3",
        "-m",
        "pytest",
        "--cov=download_nvd,json_to_xlsx,utils,validate_xlsx,run_pipeline,security_scanner",
        "--cov-report=term-missing",
        "--cov-report=html",
        "--cov-report=json",
        "-v",
    ]

    returncode, _stdout, stderr = run_command(cmd)

    if returncode != 0:
        print("Tests failed:")
        print(stderr[:500])
        return False

    # Parse and display coverage summary
    if COVERAGE_FILE.exists():
        try:
            with open(COVERAGE_FILE) as f:
                coverage_data = json.load(f)

            totals = coverage_data.get("totals", {})
            percent_covered = float(totals.get("percent_covered", 0))
            covered_lines = int(totals.get("covered_lines", 0))
            missing_lines = int(totals.get("missing_lines", 0))
            num_statements = int(totals.get("num_statements", 0))

            print("\n" + "=" * 60)
            print("COVERAGE SUMMARY")
            print("=" * 60)
            print(f"Total Statements: {num_statements}")
            print(f"Covered Lines:    {covered_lines}")
            print(f"Missing Lines:    {missing_lines}")
            print(f"Coverage:         {percent_covered:.1f}%")
            print(f"Threshold:        {MIN_COVERAGE}%")
            status = "✓ PASSED" if percent_covered >= MIN_COVERAGE else "✗ FAILED"
            print(f"Status:           {status}")
            print("=" * 60)

            # Per-module breakdown
            print("\nPER-MODULE COVERAGE:")
            files = coverage_data.get("files", {})
            for module in MODULES:
                module_file = f"{module}.py"
                if module_file in files:
                    file_data = files[module_file]
                    file_percent = file_data.get("summary", {}).get("percent_covered", 0)
                    status = "✓" if file_percent >= MIN_COVERAGE else "✗"
                    print(f"  {status} {module}: {file_percent:.1f}%")

            print(f"\nHTML report: {HTML_COV_DIR}/index.html")
            print(f"JSON report: {COVERAGE_FILE}")

            return percent_covered >= MIN_COVERAGE

        except (json.JSONDecodeError, KeyError) as e:
            print(f"Error parsing coverage data: {e}")
            return False

    return False


def generate_coverage_report() -> bool:
    """Generate coverage reports in multiple formats."""
    print("Generating coverage reports...")

    cmd = [
        "python3",
        "-m",
        "pytest",
        "--cov=download_nvd,json_to_xlsx,utils,validate_xlsx,run_pipeline,security_scanner",
        "--cov-report=term-missing",
        "--cov-report=html",
        "--cov-report=json",
    ]

    returncode, _stdout, stderr = run_command(cmd, capture=False)

    if returncode == 0:
        print("\n✓ Reports generated successfully:")
        print("  - Terminal: (see output above)")
        print(f"  - HTML:     {HTML_COV_DIR}/index.html")
        print(f"  - JSON:     {COVERAGE_FILE}")
        return True
    else:
        print(f"✗ Report generation failed: {stderr}")
        return False


def run_tests_with_coverage() -> bool:
    """Run the test suite with coverage reporting."""
    print("Running test suite with coverage...")

    cmd = [
        "python3",
        "-m",
        "pytest",
        "--cov=download_nvd,json_to_xlsx,utils,validate_xlsx,run_pipeline,security_scanner",
        "--cov-report=term-missing",
        "-v",
    ]

    returncode, _stdout, _stderr = run_command(cmd, capture=False)

    return returncode == 0


def show_help() -> None:
    """Display detailed help and checklist."""
    help_text = """
NIST NVD CVE 2.0 Convertor - Test Coverage Analysis
====================================================

USAGE:
    python test_coverage.py [mode]

MODES:
    quick    - Essential coverage checks (default, ~10s)
    full     - Comprehensive coverage analysis (~30s)
    report   - Generate coverage reports (term + HTML + JSON)
    test     - Run test suite with coverage reporting
    help     - Show this help

EXAMPLES:
    python test_coverage.py
    python test_coverage.py quick
    python test_coverage.py full
    python test_coverage.py report
    python test_coverage.py test

COVERAGE THRESHOLD:
    Minimum 80% code coverage required

REPORTS:
    - Terminal: --cov-report=term-missing
    - HTML:     --cov-report=html (htmlcov/index.html)
    - JSON:     --cov-report=json (coverage.json)

MODULES TRACKED:
    - download_nvd    - NVD feed download and extraction
    - json_to_xlsx    - JSON to XLSX conversion pipeline
    - utils           - Shared utilities and helpers
    - validate_xlsx   - XLSX data integrity validation
    - run_pipeline    - Pipeline orchestration
    - security_scanner - Security vulnerability scanning

TEST SUITES:
    - tests/test_extract.py          - Unit tests for extraction functions
    - tests/test_verify.py           - Verification system tests
    - tests/test_run_pipeline_gaps.py - Pipeline gap analysis
    - tests/test_download_nvd_gaps.py - Download gap analysis
    - tests/test_security_scanner.py - Security scanner tests

EXIT CODES:
    0 - All checks passed (coverage >= 80%, all tests pass)
    1 - One or more checks failed
    2 - Usage error or invalid mode

RELATED COMMANDS:
    python verify.py --mode quick    # Quick verification
    python verify.py --mode full     # Full verification
    python verify.py --mode ci       # CI-friendly JSON output
"""
    print(help_text)


def main() -> int:
    """Main entry point."""
    parser = argparse.ArgumentParser(
        description="Test Coverage Analysis for NIST NVD CVE 2.0 Convertor"
    )
    parser.add_argument(
        "mode",
        nargs="?",
        choices=["quick", "full", "report", "test", "help"],
        default="quick",
        help="Analysis mode (default: quick)",
    )
    parser.add_argument("--verbose", "-v", action="store_true", help="Verbose output")

    args = parser.parse_args()

    if args.mode == "help":
        show_help()
        return 0

    if args.mode == "quick":
        success = check_coverage_threshold(args.verbose)
        return 0 if success else 1

    elif args.mode == "full":
        success = run_full_coverage_analysis()
        return 0 if success else 1

    elif args.mode == "report":
        success = generate_coverage_report()
        return 0 if success else 1

    elif args.mode == "test":
        success = run_tests_with_coverage()
        return 0 if success else 1

    else:
        print(f"Unknown mode: {args.mode}")
        return 2


if __name__ == "__main__":
    sys.exit(main())
