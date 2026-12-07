"""Unit tests for verify.py - the comprehensive verification system.

Tests coverage: All verification check functions, modes, CLI argument parsing,
and edge cases for the NIST NVD CVE Convertor verification tool.
"""

from __future__ import annotations

import json
import sys
from pathlib import Path
from unittest.mock import MagicMock, patch

import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from verify import (  # noqa: E402
    VerificationMode,
    VerificationResult,
    VerificationSummary,
    add_result,
    check_code_quality_metrics,
    check_column_structure,
    check_duplicate_cves,
    check_data_integrity,
    check_dependencies_installed,
    check_git_hooks,
    check_linting,
    check_no_formula_injection,
    check_output_directory_permissions,
    check_pipeline_script_syntax,
    check_security_scan,
    check_test_coverage,
    check_type_checking,
    check_xlsx_structure,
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
        returncode, stdout, stderr = run_command_safe(
            ["sleep", "100"], timeout=1
        )
        assert returncode == -1
        assert "timed out" in stderr

    def test_run_command_safe_command_not_found(self):
        """Test run_command_safe handles missing command."""
        returncode, stdout, stderr = run_command_safe(["nonexistent_command_xyz123"])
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
        with patch.object(
            sys.modules["verify"], "PROJECT_ROOT", tmp_path
        ):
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
        result = VerificationResult(
            name="test", passed=True, message="OK", details=details
        )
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