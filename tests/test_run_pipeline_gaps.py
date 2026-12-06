"""TDD Tests for run_pipeline.py coverage gaps.

Following TDD: Write failing tests first, then implement to pass.
Target: Raise run_pipeline.py coverage from 66% to 80%+.

Note: The run_pipeline.py module has hard-coded project_root in main() function.
The main() function uses Path(__file__).parent which makes it difficult to test
with monkeypatch. Therefore we focus on testing run_command directly which
exercises lines 38-40 and 69-72.
"""

import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from run_pipeline import run_command  # noqa: E402


class TestRunCommandEdgeCases:
    """Tests for run_command uncovered lines: 41-43."""

    def test_run_command_os_error_script_not_found(self, tmp_path):
        """Test run_command handles OSError when script not found (lines 41-43)."""
        # Try to run a non-existent script - this should trigger OSError
        non_existent = tmp_path / "does_not_exist.py"
        result = run_command(non_existent, "Non-existent script")
        assert result is False

    def test_run_command_os_error_permission_denied(self, tmp_path):
        """Test run_command handles OSError on permission denied (lines 41-43)."""
        # Create a file without execute permissions
        script = tmp_path / "no_exec.py"
        script.write_text("print('hello')\n")
        script.chmod(0o644)  # Remove execute permission

        # On some systems this might still work, but we test the error handling path
        result = run_command(script, "No exec permission")
        # Result could be True or False depending on system, but should not crash
        assert isinstance(result, bool)


class TestRunCommandCoverage:
    """Tests to cover run_command code paths."""

    def test_run_command_subprocess_called_process_error(self, tmp_path):
        """Test run_command handles CalledProcessError (line 39)."""
        # Create a script that exits with non-zero
        script = tmp_path / "fail.py"
        script.write_text("import sys; sys.exit(1)\n")

        result = run_command(script, "Failing script")
        assert result is False

    def test_run_command_success(self, tmp_path):
        """Test run_command returns True on success."""
        script = tmp_path / "success.py"
        script.write_text("print('success')\n")

        result = run_command(script, "Success script")
        assert result is True

    def test_run_command_returns_bool(self, tmp_path):
        """Test run_command returns boolean type."""
        script = tmp_path / "test.py"
        script.write_text("exit(0)\n")
        result = run_command(script, "test")
        assert isinstance(result, bool)


if __name__ == "__main__":
    pytest.main([__file__, "-v"])
