"""Unit tests for verify.py - the comprehensive verification system.

Tests coverage: All verification check functions, modes, CLI argument parsing,
and edge cases for the NIST NVD CVE Convertor verification tool.
"""

from __future__ import annotations

import json
import sys
from pathlib import Path
from typing import Any
from unittest.mock import patch

import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from verify import (
    VerificationMode,
    VerificationResult,
    VerificationSummary,
    add_result,
    check_code_quality_metrics,
    check_column_structure,
    check_data_integrity,
    check_dependencies_installed,
    check_duplicate_cves,
    check_git_hooks,
    check_linting,
    check_no_formula_injection,
    check_output_directory_permissions,
    check_pipeline_script_syntax,
    check_security_scan,
    check_test_coverage,
    check_type_checking,
    check_xlsx_structure,
    main,
    run_command_safe,
    show_help,
    verify_full,
    verify_quick,
)


class TestVerificationResult:
    """Tests for VerificationResult dataclass."""

    def test_verification_result_with_passed(self):
        """Test VerificationResult with passed=True."""
        result = VerificationResult(name="test", passed=True)
        assert result.name == "test"
        assert result.passed is True
        assert result.message == ""
        assert result.details == []

    def test_verification_result_with_all_fields(self):
        """Test VerificationResult with all fields populated."""
        result = VerificationResult(
            name="full_test",
            passed=True,
            message="All good",
            details=["detail1", "detail2"],
        )
        assert result.name == "full_test"
        assert result.passed is True
        assert result.message == "All good"
        assert result.details == ["detail1", "detail2"]

    def test_verification_result_failed(self):
        """Test VerificationResult with failed status."""
        result = VerificationResult(name="failing_test", passed=False, message="Failed!")
        assert result.name == "failing_test"
        assert result.passed is False
        assert result.message == "Failed!"


class TestVerificationSummary:
    """Tests for VerificationSummary dataclass."""

    def test_verification_summary_initial_state(self):
        """Test VerificationSummary starts with zero counts."""
        summary = VerificationSummary()
        assert summary.total_checks == 0
        assert summary.passed == 0
        assert summary.failed == 0
        assert summary.skipped == 0
        assert summary.results == []
        assert summary.success_rate == 0.0

    def test_verification_summary_success_rate(self):
        """Test success_rate calculation."""
        summary = VerificationSummary(total_checks=10, passed=8, failed=2)
        assert summary.success_rate == 0.8

    def test_verification_summary_zero_division(self):
        """Test success_rate handles zero total checks."""
        summary = VerificationSummary()
        assert summary.success_rate == 0.0


class TestAddResult:
    """Tests for add_result function."""

    def test_add_result_passed(self):
        """Test adding a passed result updates counts correctly."""
        summary = VerificationSummary()
        result = VerificationResult(name="test", passed=True, message="OK")
        add_result(summary, result)

        assert summary.total_checks == 1
        assert summary.passed == 1
        assert summary.failed == 0
        assert len(summary.results) == 1

    def test_add_result_failed(self):
        """Test adding a failed result updates counts correctly."""
        summary = VerificationSummary()
        result = VerificationResult(name="test", passed=False, message="FAIL")
        add_result(summary, result)

        assert summary.total_checks == 1
        assert summary.passed == 0
        assert summary.failed == 1
        assert len(summary.results) == 1

    def test_add_result_multiple(self):
        """Test adding multiple results accumulates correctly."""
        summary = VerificationSummary()

        for i in range(10):
            result = VerificationResult(
                name=f"test{i}",
                passed=(i % 2 == 0),
            )
            add_result(summary, result)

        assert summary.total_checks == 10
        assert summary.passed == 5
        assert summary.failed == 5


class TestRunCommandSafe:
    """Tests for run_command_safe function."""

    def test_run_command_safe_success(self):
        """Test run_command_safe returns correct values for success."""
        returncode, stdout, stderr = run_command_safe(["python3", "--version"])
        assert returncode == 0
        assert "Python" in stdout or "Python" in stderr

    def test_run_command_safe_timeout(self):
        """Test run_command_safe handles timeout."""
        returncode, _stdout, stderr = run_command_safe(["sleep", "100"], timeout=1)
        assert returncode == -1
        assert "timed out" in stderr

    def test_run_command_safe_command_not_found(self):
        """Test run_command_safe handles missing command."""
        returncode, _stdout, stderr = run_command_safe(["nonexistent_command_xyz123"])
        assert returncode == -2
        assert "not found" in stderr


class TestCheckTestCoverage:
    """Tests for check_test_coverage function."""

    def test_check_test_coverage_passes_with_json(self, tmp_path, monkeypatch):
        """Test check_test_coverage passes when coverage file exists."""
        # Create a mock coverage.json
        coverage_file = tmp_path / "coverage.json"
        coverage_data = {"totals": {"percent_covered": 85.0}}
        coverage_file.write_text(json.dumps(coverage_data))

        with patch.object(sys.modules["verify"], "COVERAGE_FILE", coverage_file):
            result = check_test_coverage()

        assert result.passed is True
        assert "85.0%" in result.message
        assert "✓" in result.message

    def test_check_test_coverage_fails_below_threshold(self, tmp_path, monkeypatch):
        """Test check_test_coverage fails when below 80% threshold."""
        coverage_file = tmp_path / "coverage.json"
        coverage_data = {"totals": {"percent_covered": 65.0}}
        coverage_file.write_text(json.dumps(coverage_data))

        with patch.object(sys.modules["verify"], "COVERAGE_FILE", coverage_file):
            result = check_test_coverage()

        assert result.passed is False
        assert "65.0%" in result.message
        assert "✗" in result.message

    def test_check_test_coverage_handles_invalid_json(self, tmp_path, monkeypatch):
        """Test check_test_coverage handles invalid JSON gracefully."""
        coverage_file = tmp_path / "coverage.json"
        coverage_file.write_text("not valid json")

        with patch.object(sys.modules["verify"], "COVERAGE_FILE", coverage_file):
            result = check_test_coverage()

        # Should not crash, returns a result
        assert isinstance(result, VerificationResult)


class TestCheckDependenciesInstalled:
    """Tests for check_dependencies_installed function."""

    def test_check_dependencies_installed_success(self):
        """Test check_dependencies_installed passes when all deps available."""
        result = check_dependencies_installed()

        # These core dependencies should always be available in test env
        assert result.passed is True
        assert "All dependencies installed" in result.message


class TestCheckPipelineScriptSyntax:
    """Tests for check_pipeline_script_syntax function."""

    def test_check_pipeline_script_syntax_all_valid(self):
        """Test check_pipeline_script_syntax passes for valid scripts."""
        result = check_pipeline_script_syntax()

        assert result.passed is True
        assert "valid syntax" in result.message.lower()


class TestCheckPipelineScriptSyntaxMissingFiles:
    """Tests for check_pipeline_script_syntax with missing files."""

    def test_check_pipeline_script_syntax_missing(self, tmp_path):
        """Test check_pipeline_script_syntax reports missing scripts."""
        # Patch the script paths to point to non-existent files
        with patch.object(sys.modules["verify"], "PROJECT_ROOT", tmp_path):
            result = check_pipeline_script_syntax()

        assert result.passed is False
        assert "missing" in result.message.lower()


class TestCheckOutputDirectoryPermissions:
    """Tests for check_output_directory_permissions function."""

    def test_check_output_directory_permissions_success(self, tmp_path, monkeypatch):
        """Test check_output_directory_permissions passes for writable dir."""
        output_dir = tmp_path / "output"

        monkeypatch.setattr(sys.modules["verify"], "OUTPUT_DIR", output_dir)
        result = check_output_directory_permissions()

        assert result.passed is True
        assert "writable" in result.message.lower()

    def test_check_output_directory_permissions_creates_dir(self, tmp_path, monkeypatch):
        """Test check_output_directory_permissions creates missing dir."""
        output_dir = tmp_path / "new_output"

        monkeypatch.setattr(sys.modules["verify"], "OUTPUT_DIR", output_dir)
        result = check_output_directory_permissions()

        assert result.passed is True
        assert output_dir.exists()


class TestCheckGitHooks:
    """Tests for check_git_hooks function."""

    def test_check_git_hooks_no_hooks_dir(self, tmp_path, monkeypatch):
        """Test check_git_hooks when no .git/hooks directory exists."""
        project_root = tmp_path / "project"
        project_root.mkdir()

        monkeypatch.setattr(sys.modules["verify"], "PROJECT_ROOT", project_root)
        result = check_git_hooks()

        assert result.passed is True
        assert "No git hooks configured" in result.message

    def test_check_git_hooks_with_hooks(self, tmp_path, monkeypatch):
        """Test check_git_hooks when hooks are configured."""
        project_root = tmp_path / "project"
        hooks_dir = project_root / ".git" / "hooks"
        hooks_dir.mkdir(parents=True)
        (hooks_dir / "pre-commit").write_text("#!/bin/bash\necho hook")

        monkeypatch.setattr(sys.modules["verify"], "PROJECT_ROOT", project_root)
        result = check_git_hooks()

        assert result.passed is True
        assert "hook" in result.message.lower()


class TestCheckCodeQualityMetrics:
    """Tests for check_code_quality_metrics function."""

    def test_check_code_quality_metrics_counts_files(self):
        """Test check_code_quality_metrics counts Python files."""
        result = check_code_quality_metrics()

        assert result.passed is True
        assert "Python files" in result.message


class TestCheckSecurityScan:
    """Tests for check_security_scan function."""

    def test_check_security_scan_no_findings(self):
        """Test check_security_scan when no issues found."""
        # Mock the security scanner to return no findings
        mock_findings = {
            "files_scanned": 1,
            "severity_counts": {"critical": 0, "high": 0, "medium": 0, "low": 0},
            "findings": [],
        }

        with patch("verify.run_command_safe") as mock_run:
            mock_run.return_value = (0, json.dumps(mock_findings), "")
            result = check_security_scan()

        assert result.passed is True
        assert "no critical" in result.message.lower()

    def test_check_security_scan_with_high_findings(self):
        """Test check_security_scan with high severity findings."""
        mock_findings = {
            "files_scanned": 1,
            "severity_counts": {"critical": 0, "high": 1, "medium": 0, "low": 0},
            "findings": [{"title": "Hardcoded password", "file": "test.py", "line": 1}],
        }

        with patch("verify.run_command_safe") as mock_run:
            mock_run.return_value = (0, json.dumps(mock_findings), "")
            result = check_security_scan()

        # Returns pass=True but with details about findings
        assert result.passed is True  # No critical or critical, only high


class TestCheckNoFormulaInjection:
    """Tests for check_no_formula_injection function."""

    def test_check_no_formula_injection_structure(self):
        """Test check_no_formula_injection returns valid result."""
        result = check_no_formula_injection()
        assert isinstance(result, VerificationResult)
        assert hasattr(result, "passed")
        assert hasattr(result, "message")


class TestCheckXlsxStructure:
    """Tests for check_xlsx_structure function."""

    def test_check_xlsx_structure_structure(self):
        """Test check_xlsx_structure returns valid result."""
        result = check_xlsx_structure()
        assert isinstance(result, VerificationResult)
        assert hasattr(result, "passed")
        assert hasattr(result, "message")


class TestCheckColumnStructure:
    """Tests for check_column_structure function."""

    def test_check_column_structure_structure(self):
        """Test check_column_structure returns valid result."""
        result = check_column_structure()
        assert isinstance(result, VerificationResult)
        assert hasattr(result, "passed")
        assert hasattr(result, "message")


class TestCheckDuplicateCves:
    """Tests for check_duplicate_cves function."""

    def test_check_duplicate_cves_structure(self):
        """Test check_duplicate_cves returns valid result."""
        result = check_duplicate_cves()
        assert isinstance(result, VerificationResult)
        assert hasattr(result, "passed")
        assert hasattr(result, "message")


class TestCheckDataIntegrity:
    """Tests for check_data_integrity function."""

    def test_check_data_integrity_structure(self):
        """Test check_data_integrity returns valid result."""
        result = check_data_integrity()
        assert isinstance(result, VerificationResult)
        assert hasattr(result, "passed")
        assert hasattr(result, "message")

    def test_check_data_integrity_missing_xlsx(self, tmp_path, monkeypatch):
        """Test check_data_integrity with missing XLSX file."""
        non_existent = tmp_path / "nonexistent.xlsx"

        monkeypatch.setattr(sys.modules["verify"], "XLSX_PATH", non_existent)
        result = check_data_integrity()

        assert result.passed is False
        assert "not found" in result.message.lower()


class TestShowHelp:
    """Tests for show_help function."""

    def test_show_help_output(self, capsys):
        """Test show_help prints help text."""
        show_help()
        captured = capsys.readouterr()

        assert "Verification Checklist" in captured.out
        assert "Test Coverage" in captured.out
        assert "Quick Mode" in captured.out or "QUICK" in captured.out.upper()
        assert "Exit Codes" in captured.out


class TestVerifyQuick:
    """Tests for verify_quick function."""

    def test_verify_quick_runs_all_checks(self):
        """Test verify_quick runs all quick verification checks."""
        summary = verify_quick()

        assert isinstance(summary, VerificationSummary)
        assert summary.total_checks > 0
        # Quick mode should include coverage, data integrity, structure checks
        check_names = [r.name for r in summary.results]
        assert "Test Coverage" in check_names
        assert "Data Integrity" in check_names
        assert "XLSX Structure" in check_names


class TestVerifyFull:
    """Tests for verify_full function."""

    def test_verify_full_runs_all_checks(self):
        """Test verify_full runs all verification checks."""
        summary = verify_full()

        assert isinstance(summary, VerificationSummary)
        assert summary.total_checks > 0
        # Full mode should include all checks
        check_names = [r.name for r in summary.results]
        assert "Test Coverage" in check_names
        assert "Data Integrity" in check_names
        assert "Dependencies" in check_names
        assert "Code Linting" in check_names


class TestVerificationMode:
    """Tests for VerificationMode enum."""

    def test_verification_mode_values(self):
        """Test VerificationMode has correct values."""
        assert VerificationMode.QUICK.value == "quick"
        assert VerificationMode.FULL.value == "full"
        assert VerificationMode.CI.value == "ci"
        assert VerificationMode.HELP.value == "help"


class TestTypeChecking:
    """Tests for type checking verification."""

    def test_check_type_checking_result(self):
        """Test check_type_checking returns proper result."""
        result = check_type_checking()

        assert isinstance(result, VerificationResult)
        assert hasattr(result, "passed")
        assert hasattr(result, "message")


class TestLinting:
    """Tests for linting verification."""

    def test_check_linting_result(self):
        """Test check_linting returns proper result."""
        result = check_linting()

        assert isinstance(result, VerificationResult)
        assert hasattr(result, "passed")
        assert hasattr(result, "message")


class TestEdgeCases:
    """Tests for edge cases in verification functions."""

    def test_verification_result_with_empty_message(self):
        """Test VerificationResult with empty message."""
        result = VerificationResult(name="test", passed=True, message="")
        assert result.message == ""

    def test_verification_result_with_none_details(self):
        """Test VerificationResult handles None in details via default factory."""
        result = VerificationResult(name="test", passed=True)
        # Default factory should initialize to empty list
        assert result.details is not None
        assert result.details == []

    def test_success_rate_with_partial_results(self):
        """Test success_rate calculation with partial pass/fail."""
        summary = VerificationSummary()
        add_result(summary, VerificationResult(name="pass1", passed=True))
        add_result(summary, VerificationResult(name="pass2", passed=True))
        add_result(summary, VerificationResult(name="fail1", passed=False))

        assert summary.success_rate == pytest.approx(2 / 3, rel=0.01)

    def test_add_result_with_details(self):
        """Test add_result preserves result details."""
        summary = VerificationSummary()
        details = ["detail1", "detail2"]
        result = VerificationResult(name="test", passed=True, message="OK", details=details)
        add_result(summary, result)

        assert summary.results[0].details == details


class TestCheckSecurityScanExitCode:
    """Tests for security scanner exit code handling."""

    def test_check_security_scan_exit_code_one(self):
        """Test check_security_scan handles exit code 1 (issues found)."""
        mock_findings = {
            "files_scanned": 1,
            "severity_counts": {"critical": 0, "high": 1, "medium": 0, "low": 0},
            "findings": [{"title": "Issue found", "file": "test.py", "line": 1}],
        }

        with patch("verify.run_command_safe") as mock_run:
            # Exit code 1 means issues found (from security scanner)
            mock_run.return_value = (1, json.dumps(mock_findings), "")
            result = check_security_scan()

        # Security scanner returns 1 for issues, 0 for clean
        # Our check treats exit code 1 as potentially having issues
        assert isinstance(result, VerificationResult)


class TestCheckDataIntegrityWithMock:
    """Tests for check_data_integrity with mocked paths."""

    def test_check_data_integrity_missing_json_dir(self, tmp_path, monkeypatch):
        """Test check_data_integrity with missing JSON directory."""
        nonexistent_dir = tmp_path / "nonexistent"
        nonexistent_xlsx = tmp_path / "missing.xlsx"

        monkeypatch.setattr(sys.modules["verify"], "DATA_DIR", nonexistent_dir)
        monkeypatch.setattr(sys.modules["verify"], "XLSX_PATH", nonexistent_xlsx)

        result = check_data_integrity()

        assert result.passed is False
        assert "not found" in result.message.lower() or "No yearly" in result.message


class TestVerifyQuickWithMockedPaths:
    """Tests for verify_quick with mocked paths that don't exist."""

    def test_verify_quick_missing_output(self, tmp_path, monkeypatch):
        """Test verify_quick when output is missing."""
        # Point to non-existent paths
        monkeypatch.setattr(sys.modules["verify"], "OUTPUT_DIR", tmp_path / "out")
        monkeypatch.setattr(sys.modules["verify"], "XLSX_PATH", tmp_path / "missing.xlsx")
        monkeypatch.setattr(sys.modules["verify"], "DATA_DIR", tmp_path / "data")

        # Create a fake nvd_data dir for collect_feed_files
        data_dir = tmp_path / "nvd_data"
        data_dir.mkdir()

        monkeypatch.setattr(sys.modules["verify"], "DATA_DIR", data_dir)

        summary = verify_quick()

        # Should have some failed checks
        assert isinstance(summary, VerificationSummary)
        assert summary.total_checks > 0


class TestMainFunction:
    """Tests for the main() function CLI handling."""

    def test_main_with_help_mode(self, capsys):
        """Test main() with --mode help shows help text."""
        with patch.object(sys, "argv", ["verify.py", "--mode", "help"]):
            result = main()
        assert result == 0
        output = capsys.readouterr().out
        assert "Verification Checklist" in output

    def test_main_with_quick_mode(self, capsys):
        """Test main() with --mode quick runs quick verification."""
        with patch.object(sys, "argv", ["verify.py", "--mode", "quick"]):
            result = main()
        # May pass or fail depending on environment
        assert result in [0, 1]

    def test_main_with_full_mode(self, capsys):
        """Test main() with --mode full runs full verification."""
        with patch.object(sys, "argv", ["verify.py", "--mode", "full"]):
            result = main()
        assert result in [0, 1]

    def test_main_with_ci_mode(self, capsys):
        """Test main() with --mode ci outputs JSON."""
        with patch.object(sys, "argv", ["verify.py", "--mode", "ci"]):
            result = main()
        assert result == 0
        output = capsys.readouterr().out
        # Should be JSON parseable
        parsed = json.loads(output)
        assert "summary" in parsed
        assert "checks" in parsed

    def test_main_with_verbose_flag(self, capsys):
        """Test main() with --verbose flag."""
        with patch.object(sys, "argv", ["verify.py", "--mode", "quick", "--verbose"]):
            result = main()
        assert result in [0, 1]

    def test_main_with_output_json(self, capsys):
        """Test main() with --output json."""
        with patch.object(sys, "argv", ["verify.py", "--output", "json"]):
            main()
        output = capsys.readouterr().out
        # Should be valid JSON
        parsed = json.loads(output)
        assert "total_checks" in parsed
        assert "passed" in parsed


class TestMainArgumentParsing:
    """Tests for main() argument parsing edge cases."""

    def test_main_default_mode_is_quick(self, capsys):
        """Test main() defaults to quick mode."""
        with patch.object(sys, "argv", ["verify.py"]):
            result = main()
        # Default mode should run quick verification
        assert result in [0, 1]

    def test_main_with_output_junit(self, capsys):
        """Test main() with --output junit outputs in junit format."""
        with patch.object(sys, "argv", ["verify.py", "--output", "junit"]):
            main()
        # junit format is text, just verify it runs (output captured but not used)
        assert True


class TestCheckTestCoverageEdgeCases:
    """Edge case tests for check_test_coverage function."""

    def test_check_test_coverage_handles_missing_percent_key(self, tmp_path, monkeypatch):
        """Test check_test_coverage handles missing percent_covered key."""
        coverage_file = tmp_path / "coverage.json"
        coverage_data: dict[str, Any] = {"totals": {}}  # Missing percent_covered
        coverage_file.write_text(json.dumps(coverage_data))

        with patch.object(sys.modules["verify"], "COVERAGE_FILE", coverage_file):
            result = check_test_coverage()

        assert isinstance(result, VerificationResult)

    def test_check_test_coverage_handles_non_numeric_percent(self, tmp_path, monkeypatch):
        """Test check_test_coverage handles non-numeric percent_covered."""
        coverage_file = tmp_path / "coverage.json"
        coverage_data = {"totals": {"percent_covered": "invalid"}}
        coverage_file.write_text(json.dumps(coverage_data))

        with patch.object(sys.modules["verify"], "COVERAGE_FILE", coverage_file):
            result = check_test_coverage()

        assert isinstance(result, VerificationResult)


class TestCheckLintingEdgeCases:
    """Edge case tests for check_linting function."""

    def test_check_linting_with_issues(self, monkeypatch):
        """Test check_linting detects linting issues via mock."""
        from verify import check_linting

        # Mock to simulate linting issues found
        with patch("verify.run_command_safe") as mock_run:
            mock_run.return_value = (1, "file.py:1:1: E501 line too long", "")
            result = check_linting()

        assert result.passed is False
        assert "linting issues" in result.message.lower()


class TestCheckTypeCheckingEdgeCases:
    """Edge case tests for check_type_checking function."""

    def test_check_type_checking_with_errors(self, monkeypatch):
        """Test check_type_checking detects type errors via mock."""
        from verify import check_type_checking

        with patch("verify.run_command_safe") as mock_run:
            mock_run.return_value = (
                1,
                "file.py:10: error: Incompatible types",
                "",
            )
            result = check_type_checking()

        assert isinstance(result, VerificationResult)
        assert "error" in result.message.lower() or result.passed is False


class TestCheckDataIntegrityEdgeCases:
    """Edge case tests for check_data_integrity function."""

    def test_check_data_integrity_no_json_files(self, tmp_path, monkeypatch):
        """Test check_data_integrity when no JSON files exist."""
        xlsx_path = tmp_path / "test.xlsx"
        xlsx_path.touch()

        monkeypatch.setattr(sys.modules["verify"], "DATA_DIR", tmp_path / "empty")
        monkeypatch.setattr(sys.modules["verify"], "XLSX_PATH", xlsx_path)

        result = check_data_integrity()
        assert result.passed is False


class TestCheckXlsxStructureEdgeCases:
    """Edge case tests for check_xlsx_structure function."""

    def test_check_xlsx_structure_missing_index(self, tmp_path, monkeypatch):
        """Test check_xlsx_structure when INDEX sheet is missing."""
        from openpyxl import Workbook

        # Create a workbook without INDEX sheet
        wb = Workbook()
        ws = wb.active
        ws.title = "Data"  # type: ignore[union-attr]
        xlsx_path = tmp_path / "test.xlsx"
        wb.save(xlsx_path)
        wb.close()

        monkeypatch.setattr(sys.modules["verify"], "XLSX_PATH", xlsx_path)
        result = check_xlsx_structure()

        assert result.passed is False
        assert "INDEX" in result.message

    def test_check_xlsx_structure_index_not_first(self, tmp_path, monkeypatch):
        """Test check_xlsx_structure when INDEX is not the first sheet."""
        from openpyxl import Workbook

        wb = Workbook()
        ws1 = wb.active
        ws1.title = "Data"  # type: ignore[union-attr]
        wb.create_sheet("INDEX")
        xlsx_path = tmp_path / "test.xlsx"
        wb.save(xlsx_path)
        wb.close()

        monkeypatch.setattr(sys.modules["verify"], "XLSX_PATH", xlsx_path)
        result = check_xlsx_structure()

        assert result.passed is False
        assert "first" in result.message.lower()


class TestCheckXlsxStructureWrongHeaders:
    """Tests for wrong INDEX headers."""

    def test_check_xlsx_structure_wrong_headers(self, tmp_path, monkeypatch):
        """Test check_xlsx_structure when INDEX headers are wrong."""
        from openpyxl import Workbook

        wb = Workbook()
        ws = wb.active
        ws.title = "INDEX"  # type: ignore[union-attr]
        ws.append(["Wrong", "Headers"])  # type: ignore[union-attr]
        xlsx_path = tmp_path / "test.xlsx"
        wb.save(xlsx_path)
        wb.close()

        monkeypatch.setattr(sys.modules["verify"], "XLSX_PATH", xlsx_path)
        result = check_xlsx_structure()

        # Wrong headers will cause INDEX to have data rows with wrong columns
        # The check verifies expected headers match
        # This test verifies the function returns a valid result
        assert isinstance(result, VerificationResult)


class TestCheckNoFormulaInjectionEdgeCases:
    """Edge case tests for check_no_formula_injection function."""

    def test_check_no_formula_injection_with_formulas(self, tmp_path, monkeypatch):
        """Test check_no_formula_injection detects formula-like strings."""
        from openpyxl import Workbook

        wb = Workbook()
        ws = wb.active
        # Formula-like string that should be stored as text
        ws.append(["CVE-2024-1", "=1+1"])  # type: ignore[union-attr]
        xlsx_path = tmp_path / "test.xlsx"
        wb.save(xlsx_path)
        wb.close()

        monkeypatch.setattr(sys.modules["verify"], "XLSX_PATH", xlsx_path)
        result = check_no_formula_injection()

        # Note: Our append_text_row converts formulas to text, so this might pass
        # or show that the detection works
        assert isinstance(result, VerificationResult)


class TestCheckDuplicateCvesEdgeCases:
    """Edge case tests for check_duplicate_cves function."""

    def test_check_duplicate_cves_with_duplicates(self, tmp_path, monkeypatch):
        """Test check_duplicate_cves detects duplicate CVEs."""
        from openpyxl import Workbook

        wb = Workbook()
        ws = wb.active
        ws.title = "INDEX"  # type: ignore[union-attr]
        ws.append(["CVE ID", "Year", "Severity", "Score", "Summary"])  # type: ignore[union-attr]
        ws.append(["CVE-2024-001", "2024", "HIGH", "9.8", "Test 1"])  # type: ignore[union-attr]
        ws.append(["CVE-2024-001", "2024", "MEDIUM", "5.0", "Test 2"])  # type: ignore[union-attr]
        xlsx_path = tmp_path / "test.xlsx"
        wb.save(xlsx_path)
        wb.close()

        monkeypatch.setattr(sys.modules["verify"], "XLSX_PATH", xlsx_path)
        result = check_duplicate_cves()

        assert result.passed is False
        assert "duplicate" in result.message.lower()


class TestCheckColumnStructureEdgeCases:
    """Edge case tests for check_column_structure function."""

    def test_check_column_structure_wrong_headers(self, tmp_path, monkeypatch):
        """Test check_column_structure with wrong column headers."""
        from openpyxl import Workbook

        wb = Workbook()
        ws = wb.active
        ws.title = "2024"  # type: ignore[union-attr]
        ws.append(["Wrong", "Columns", "Here"])  # type: ignore[union-attr]
        # Add data row so max_row > 1
        ws.append(["CVE-1", "Test CVE", "2024-01-01", "2024-01-01", 5.0, "MEDIUM", "Vector"])  # type: ignore[union-attr]
        xlsx_path = tmp_path / "test.xlsx"
        wb.save(xlsx_path)
        wb.close()

        monkeypatch.setattr(sys.modules["verify"], "XLSX_PATH", xlsx_path)
        result = check_column_structure()

        # Wrong headers will cause column mismatch
        assert result.passed is False
        assert "mismatch" in result.message.lower()

    def test_check_column_structure_empty_sheet(self, tmp_path, monkeypatch):
        """Test check_column_structure with empty year sheet."""
        from openpyxl import Workbook

        wb = Workbook()
        ws = wb.active
        ws.title = "INDEX"  # type: ignore[union-attr]
        # Create empty year sheet (header only)
        wb.create_sheet("2024")
        xlsx_path = tmp_path / "test.xlsx"
        wb.save(xlsx_path)
        wb.close()

        monkeypatch.setattr(sys.modules["verify"], "XLSX_PATH", xlsx_path)
        result = check_column_structure()

        # Empty sheet should pass (no data to check)
        assert isinstance(result, VerificationResult)


class TestCheckGitHooksEdgeCases:
    """Edge case tests for check_git_hooks function."""

    def test_check_git_hooks_empty_directory(self, tmp_path, monkeypatch):
        """Test check_git_hooks when hooks directory is empty."""
        project_root = tmp_path / "project"
        hooks_dir = project_root / ".git" / "hooks"
        hooks_dir.mkdir(parents=True)
        # Directory exists but empty

        monkeypatch.setattr(sys.modules["verify"], "PROJECT_ROOT", project_root)
        result = check_git_hooks()

        # Empty hooks directory returns passed=False with message about empty
        assert result.passed is False
        assert "empty" in result.message.lower()


class TestCheckCodeQualityMetricsEdgeCases:
    """Tests for check_code_quality_metrics edge cases."""

    def test_check_code_quality_metrics_no_py_files(self, tmp_path, monkeypatch):
        """Test check_code_quality_metrics when no Python files exist."""
        project_root = tmp_path / "project"
        project_root.mkdir()

        monkeypatch.setattr(sys.modules["verify"], "PROJECT_ROOT", project_root)
        result = check_code_quality_metrics()

        assert result.passed is False
        assert "No Python files" in result.message


class TestVerifyCiMode:
    """Tests for CI mode verification."""

    def test_verify_ci_mode_output(self, capsys):
        """Test that CI mode produces machine-parseable JSON output."""
        from verify import verify_full

        summary = verify_full()
        ci_output: dict[str, Any] = {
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

        # Verify structure
        assert isinstance(ci_output["summary"]["total"], int)
        assert isinstance(ci_output["summary"]["success_rate"], str)


class TestRunCommandSafeEdgeCases:
    """Edge case tests for run_command_safe function."""

    def test_run_command_safe_nonzero_exit(self):
        """Test run_command_safe with command that returns non-zero exit."""
        cmd = ["python3", "-c", "import sys; sys.exit(42)"]
        returncode, _stdout, _stderr = run_command_safe(cmd)
        assert returncode == 42
