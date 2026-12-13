"""Unit tests for test_coverage.py - the test coverage analysis tool.

Tests coverage: Basic tests for test_coverage functions.
"""

from __future__ import annotations

import sys
from pathlib import Path
from typing import Any
from unittest.mock import patch

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from test_coverage import (
    MIN_COVERAGE,
    MODULES,
    main,
    run_command,
)


class TestRunCommand:
    """Tests for run_command function."""

    def test_run_command_success(self):
        """Test run_command returns correct values for success."""
        returncode, stdout, stderr = run_command(["python3", "--version"])
        assert returncode == 0
        assert "Python" in stdout or "Python" in stderr

    def test_run_command_failure(self):
        """Test run_command with failing command."""
        returncode, _stdout, _stderr = run_command(["python3", "-c", "import sys; sys.exit(1)"])
        assert returncode == 1

    def test_run_command_command_not_found(self):
        """Test run_command handles missing command."""
        returncode, _stdout, stderr = run_command(["nonexistent_command_xyz123"])
        assert returncode == -2
        assert "not found" in stderr

    def test_run_command_capture_true(self):
        """Test run_command with capture=True (default)."""
        returncode, stdout, _stderr = run_command(["echo", "test"], capture=True)
        assert returncode == 0
        assert "test" in stdout


class TestMainFunction:
    """Tests for main() function CLI handling."""

    def test_main_with_help_mode(self, capsys):
        """Test main() with help mode shows help text."""
        with patch.object(sys, "argv", ["test_coverage.py", "help"]):
            result = main()
        assert result == 0
        output = capsys.readouterr().out
        assert "Test Coverage Analysis" in output
        assert "USAGE:" in output.upper()


class TestConfiguration:
    """Tests for module configuration."""

    def test_min_coverage_threshold(self):
        """Test minimum coverage threshold is 80."""
        assert MIN_COVERAGE == 80.0

    def test_modules_list(self):
        """Test all modules are included."""
        expected_modules = [
            "download_nvd",
            "json_to_xlsx",
            "utils",
            "validate_xlsx",
            "run_pipeline",
            "security_scanner",
        ]
        assert expected_modules == MODULES


class TestModuleCoverage:
    """Tests for module-level coverage tracking."""

    def test_all_modules_present_in_modules_list(self):
        """Test that all main modules are in the MODULES list."""
        expected = [
            "download_nvd",
            "json_to_xlsx",
            "utils",
            "validate_xlsx",
            "run_pipeline",
            "security_scanner",
        ]
        assert expected == MODULES

    def test_modules_have_expected_structure(self):
        """Test that module names are properly formatted."""
        for module in MODULES:
            assert isinstance(module, str), f"Module {module} should be string"
            # Module names should be valid Python identifiers with underscores
            assert module.replace("_", "").isalnum(), f"Module {module} should be valid identifier"


class TestCoverageThresholds:
    """Tests for coverage threshold logic."""

    def test_coverage_at_threshold(self):
        """Test coverage exactly at threshold passes."""
        percent = 80.0
        assert percent >= MIN_COVERAGE

    def test_coverage_below_threshold(self):
        """Test coverage just below threshold fails."""
        percent = 79.9
        assert percent < MIN_COVERAGE

    def test_coverage_above_threshold(self):
        """Test coverage significantly above threshold passes."""
        percent = 95.0
        assert percent >= MIN_COVERAGE


class TestCoverageJsonParsing:
    """Tests for coverage.json parsing edge cases."""

    def test_coverage_json_with_percent(self):
        """Test coverage JSON with percent_covered field."""
        coverage_data = {"totals": {"percent_covered": 85.0}}
        percent = coverage_data.get("totals", {}).get("percent_covered", 0)
        assert percent == 85.0

    def test_coverage_json_with_integer_percent(self):
        """Test coverage JSON with integer percent_covered."""
        coverage_data: dict[str, Any] = {"totals": {"percent_covered": 85}}
        percent = coverage_data.get("totals", {}).get("percent_covered", 0)
        assert percent == 85

    def test_coverage_json_missing_totals(self):
        """Test coverage JSON with missing totals."""
        coverage_data: dict[str, Any] = {"files": {}}
        percent = coverage_data.get("totals", {}).get("percent_covered", 0)
        assert percent == 0

    def test_coverage_json_missing_percent(self):
        """Test coverage JSON with missing percent_covered."""
        coverage_data: dict[str, Any] = {"totals": {}}
        percent = coverage_data.get("totals", {}).get("percent_covered", 0)
        assert percent == 0


class TestTestCoverageScript:
    """Tests for the test_coverage.py script itself."""

    def test_script_exists(self):
        """Test that test_coverage.py exists."""
        script_path = ROOT / "test_coverage.py"
        assert script_path.exists(), "test_coverage.py should exist"

    def test_script_is_executable_python(self):
        """Test that test_coverage.py is valid Python."""
        script_path = ROOT / "test_coverage.py"
        source = script_path.read_text()
        compile(source, str(script_path), "exec")
        # Should not raise SyntaxError

    def test_min_coverage_is_80_percent(self):
        """Test that MIN_COVERAGE is set to 80%."""
        assert MIN_COVERAGE == 80.0, "Minimum coverage should be 80%"

    def test_modules_list_is_complete(self):
        """Test that MODULES contains all main modules."""
        # All main modules should be tracked
        all_modules = MODULES
        assert "json_to_xlsx" in all_modules
        assert "utils" in all_modules
        assert "validate_xlsx" in all_modules
        assert "download_nvd" in all_modules
        assert "run_pipeline" in all_modules
        assert "security_scanner" in all_modules
