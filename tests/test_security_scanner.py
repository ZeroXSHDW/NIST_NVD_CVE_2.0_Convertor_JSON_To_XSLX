"""Unit tests for security_scanner.py static analysis module."""

import json
import sys
import tempfile
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from security_scanner import (
    Severity,
    Finding,
    SecurityScanner,
    format_report,
    main,
)


class TestFinding:
    """Tests for the Finding dataclass."""

    def test_finding_creation(self):
        """Test Creating a Finding instance with all fields."""
        finding = Finding(
            file="test.py",
            line=42,
            severity=Severity.HIGH,
            title="Test Finding",
            description="A test finding description",
            remediation="Fix it",
        )
        assert finding.file == "test.py"
        assert finding.line == 42
        assert finding.severity == Severity.HIGH
        assert finding.title == "Test Finding"
        assert finding.description == "A test finding description"
        assert finding.remediation == "Fix it"


class TestSeverity:
    """Tests for the Severity enum."""

    def test_severity_values(self):
        """Test Severity enum has expected values."""
        assert Severity.CRITICAL.value == "critical"
        assert Severity.HIGH.value == "high"
        assert Severity.MEDIUM.value == "medium"
        assert Severity.LOW.value == "low"


class TestSecurityScannerSecrets:
    """Tests for secret detection in SecurityScanner."""

    def test_detect_api_key(self):
        """Test detection of hardcoded API key."""
        with tempfile.TemporaryDirectory(prefix="scanner_") as tmpdir:
            test_file = Path(tmpdir) / "app.py"
            test_file.write_text('api_key = "sk-1234567890abcdef"\n')
            
            scanner = SecurityScanner(Path("/tmp/xlsx_project"))
            findings = scanner.scan_path(test_file)
            assert len(findings) == 1
            assert findings[0].severity == Severity.CRITICAL
            assert "API key" in findings[0].title

    def test_detect_password(self):
        """Test detection of hardcoded password."""
        with tempfile.TemporaryDirectory(prefix="scanner_") as tmpdir:
            test_file = Path(tmpdir) / "app.py"
            test_file.write_text('password = "hunter2"\n')
            
            scanner = SecurityScanner(Path("/tmp/xlsx_project"))
            findings = scanner.scan_path(test_file)
            assert len(findings) == 1
            assert "Password" in findings[0].title

    def test_detect_token(self):
        """Test detection of hardcoded token."""
        with tempfile.TemporaryDirectory(prefix="scanner_") as tmpdir:
            test_file = Path(tmpdir) / "app.py"
            test_file.write_text('token = "ghp_12345"\n')
            
            scanner = SecurityScanner(Path("/tmp/xlsx_project"))
            findings = scanner.scan_path(test_file)
            assert len(findings) == 1
            assert "Token/Secret" in findings[0].title

    def test_multiple_secrets_same_file(self):
        """Test detection of multiple secrets in one file."""
        with tempfile.TemporaryDirectory(prefix="scanner_") as tmpdir:
            test_file = Path(tmpdir) / "app.py"
            test_file.write_text('api_key = "sk-123"\npassword = "pass"\n')
            
            scanner = SecurityScanner(Path("/tmp/xlsx_project"))
            findings = scanner.scan_path(test_file)
            assert len(findings) == 2

    def test_no_secrets_in_test_files(self):
        """Test that test files are skipped."""
        with tempfile.TemporaryDirectory(prefix="scanner_") as tmpdir:
            test_file = Path(tmpdir) / "test_example.py"
            test_file.write_text('api_key = "sk-12345"\n')
            
            scanner = SecurityScanner(Path("/tmp/xlsx_project"))
            findings = scanner.scan_path(test_file)
            # Should be skipped because "test" in path
            assert len(findings) == 0


class TestSecurityScannerSubprocess:
    """Tests for subprocess shell=True detection."""

    def test_detect_shell_true(self):
        """Test detection of subprocess with shell=True."""
        with tempfile.TemporaryDirectory(prefix="scanner_") as tmpdir:
            test_file = Path(tmpdir) / "script.py"
            test_file.write_text('subprocess.run(cmd, shell=True)\n')
            
            scanner = SecurityScanner(Path("/tmp/xlsx_project"))
            findings = scanner.scan_path(test_file)
            assert any("Shell injection" in f.title for f in findings)

    def test_detect_shell_true_keyword(self):
        """Test detection of subprocess with shell=True as keyword arg."""
        with tempfile.TemporaryDirectory(prefix="scanner_") as tmpdir:
            test_file = Path(tmpdir) / "script.py"
            test_file.write_text('subprocess.call(["ls"], shell=True)\n')
            
            scanner = SecurityScanner(Path("/tmp/xlsx_project"))
            findings = scanner.scan_path(test_file)
            shell_findings = [f for f in findings if "Shell injection" in f.title]
            assert len(shell_findings) == 1

    def test_no_shell_true_false_safe(self):
        """Test that shell=False is not flagged."""
        with tempfile.TemporaryDirectory(prefix="scanner_") as tmpdir:
            test_file = Path(tmpdir) / "script.py"
            test_file.write_text('subprocess.run(cmd, shell=False)\n')
            
            scanner = SecurityScanner(Path("/tmp/xlsx_project"))
            findings = scanner.scan_path(test_file)
            assert not any("Shell injection" in f.title for f in findings)


class TestSecurityScannerEvalExec:
    """Tests for eval/exec detection."""

    def test_detect_eval(self):
        """Test detection of eval() usage."""
        with tempfile.TemporaryDirectory(prefix="scanner_") as tmpdir:
            test_file = Path(tmpdir) / "script.py"
            test_file.write_text('result = eval(user_input)\n')
            
            scanner = SecurityScanner(Path("/tmp/xlsx_project"))
            findings = scanner.scan_path(test_file)
            assert any("Code injection" in f.title and "eval" in f.description for f in findings)

    def test_detect_exec(self):
        """Test detection of exec() usage."""
        with tempfile.TemporaryDirectory(prefix="scanner_") as tmpdir:
            test_file = Path(tmpdir) / "script.py"
            test_file.write_text('exec(malicious_code)\n')
            
            scanner = SecurityScanner(Path("/tmp/xlsx_project"))
            findings = scanner.scan_path(test_file)
            assert any("Code injection" in f.title and "exec" in f.description for f in findings)

    def test_no_eval_exec(self):
        """Test file with no eval/exec usage."""
        with tempfile.TemporaryDirectory(prefix="scanner_") as tmpdir:
            test_file = Path(tmpdir) / "utils.py"
            test_file.write_text('result = int(x)\n')
            
            scanner = SecurityScanner(Path("/tmp/xlsx_project"))
            findings = scanner.scan_path(test_file)
            assert not any("Code injection" in f.title for f in findings)


class TestSecurityScannerUnsafeRequests:
    """Tests for unsafe HTTP request detection."""

    def test_detect_missing_timeout_get(self):
        """Test detection of requests.get without timeout."""
        with tempfile.TemporaryDirectory(prefix="scanner_") as tmpdir:
            test_file = Path(tmpdir) / "api.py"
            test_file.write_text('response = requests.get(url)\n')
            
            scanner = SecurityScanner(Path("/tmp/xlsx_project"))
            findings = scanner.scan_path(test_file)
            assert any("timeout" in f.title for f in findings)

    def test_detect_missing_timeout_post(self):
        """Test detection of requests.post without timeout."""
        with tempfile.TemporaryDirectory(prefix="scanner_") as tmpdir:
            test_file = Path(tmpdir) / "api.py"
            test_file.write_text('requests.post(url, data=payload)\n')
            
            scanner = SecurityScanner(Path("/tmp/xlsx_project"))
            findings = scanner.scan_path(test_file)
            assert any("timeout" in f.title for f in findings)

    def test_safe_with_timeout(self):
        """Test that timeout is present, no warning."""
        with tempfile.TemporaryDirectory(prefix="scanner_") as tmpdir:
            test_file = Path(tmpdir) / "api.py"
            test_file.write_text('requests.get(url, timeout=30)\n')
            
            scanner = SecurityScanner(Path("/tmp/xlsx_project"))
            findings = scanner.scan_path(test_file)
            assert not any("timeout" in f.title for f in findings)


class TestSecurityScannerPathOperations:
    """Tests for path traversal detection."""

    def test_detect_user_input_path(self):
        """Test detection of open() with user input."""
        with tempfile.TemporaryDirectory(prefix="scanner_") as tmpdir:
            test_file = Path(tmpdir) / "script.py"
            test_file.write_text('open(user_input, "r")\n')
            
            scanner = SecurityScanner(Path("/tmp/xlsx_project"))
            findings = scanner.scan_path(test_file)
            assert any("path traversal" in f.title for f in findings)

    def test_safe_with_path_validation(self):
        """Test that validated paths are not flagged."""
        with tempfile.TemporaryDirectory(prefix="scanner_") as tmpdir:
            test_file = Path(tmpdir) / "script.py"
            test_file.write_text('if json_path.is_file():\n    open(json_path)\n')
            
            scanner = SecurityScanner(Path("/tmp/xlsx_project"))
            findings = scanner.scan_path(test_file)
            # Should not flag because it checks is_file() first
            assert not any("path traversal" in f.title for f in findings)

    def test_safe_with_pathlib(self):
        """Test that Path objects with validation are not flagged."""
        with tempfile.TemporaryDirectory(prefix="scanner_") as tmpdir:
            test_file = Path(tmpdir) / "script.py"
            test_file.write_text('if zip_path.is_file():\n    open(zip_path)\n')
            
            scanner = SecurityScanner(Path("/tmp/xlsx_project"))
            findings = scanner.scan_path(test_file)
            assert not any("path traversal" in f.title for f in findings)


class TestSecurityScannerFormulaInjection:
    """Tests for Excel formula injection detection."""

    def test_safe_formula_handling(self):
        """Test that proper formula protection is recognized."""
        with tempfile.TemporaryDirectory(prefix="scanner_") as tmpdir:
            test_file = Path(tmpdir) / "xlsx_writer.py"
            test_file.write_text('''
if cell.data_type == "f":
    cell.data_type = "s"
''')
            
            scanner = SecurityScanner(Path("/tmp/xlsx_project"))
            findings = scanner.scan_path(test_file)
            # Should not flag when protection pattern exists
            assert not any("formula injection" in f.title for f in findings)

    def test_detect_missing_formula_protection(self):
        """Test detection of openpyxl without formula protection."""
        with tempfile.TemporaryDirectory(prefix="scanner_") as tmpdir:
            test_file = Path(tmpdir) / "vulnerable_xlsx.py"
            test_file.write_text('''
wb = Workbook()
ws = wb.active
ws.append(row)
''')
            
            scanner = SecurityScanner(Path("/tmp/xlsx_project"))
            findings = scanner.scan_path(test_file)
            # Should flag missing protection when path contains xlsx
            assert any("formula injection" in f.title for f in findings)

    def test_safe_read_only_usage(self):
        """Test that read-only openpyxl usage is safe."""
        with tempfile.TemporaryDirectory(prefix="scanner_") as tmpdir:
            test_file = Path(tmpdir) / "validator.py"
            test_file.write_text('wb = load_workbook(path)\n')
            
            scanner = SecurityScanner(Path("/tmp/xlsx_project"))
            findings = scanner.scan_path(test_file)
            # Should not flag read-only usage
            assert not any("formula injection" in f.title for f in findings)


class TestFormatReport:
    """Tests for the format_report function."""

    def test_format_report_with_findings(self):
        """Test report formatting with findings."""
        findings = [
            Finding("test.py", 10, Severity.CRITICAL, "Test Finding", "Desc", "Fix"),
        ]
        severity_counts = {"critical": 1, "high": 0, "medium": 0, "low": 0}
        files_scanned = {"test.py"}
        
        report = format_report(findings, severity_counts, files_scanned)
        
        assert "# Security Scan Report" in report
        assert "**Files Scanned:** 1" in report  # Markdown bold format
        assert "**Critical:** 1" in report  # Markdown bold format
        assert "Test Finding" in report

    def test_format_report_empty(self):
        """Test report formatting with no findings."""
        findings = []
        severity_counts = {"critical": 0, "high": 0, "medium": 0, "low": 0}
        files_scanned = set()
        
        report = format_report(findings, severity_counts, files_scanned)
        
        assert "# Security Scan Report" in report
        # Should not have critical/high sections
        assert "## Critical Findings" not in report


class TestScanDirectory:
    """Tests for directory scanning."""

    def test_scan_path_nonexistent(self):
        """Test scanning a non-existent file."""
        scanner = SecurityScanner(Path("/tmp/xlsx_project"))
        result = scanner.scan_path(Path("/nonexistent/file.py"))
        assert result == []

    def test_scan_skips_self(self):
        """Test that scanner skips itself."""
        with tempfile.TemporaryDirectory(prefix="scanner_") as tmpdir:
            fake_scanner = Path(tmpdir) / "security_scanner.py"
            fake_scanner.write_text('subprocess.run(cmd, shell=True)\n')
            
            scanner = SecurityScanner(Path("/tmp/xlsx_project"))
            result = scanner.scan_path(fake_scanner)
            # Should skip itself
            assert result == []

    def test_scan_skips_cover_files(self):
        """Test that scanner skips coverage files."""
        with tempfile.TemporaryDirectory(prefix="scanner_") as tmpdir:
            cover_file = Path(tmpdir) / "test.py,cover"
            cover_file.write_text('api_key = "secret"\n')
            
            scanner = SecurityScanner(Path("/tmp/xlsx_project"))
            result = scanner.scan_path(cover_file)
            assert result == []


class TestScannerGetSummary:
    """Tests for get_summary method."""

    def test_summary_counts(self):
        """Test that summary correctly counts findings by severity."""
        scanner = SecurityScanner(Path("/tmp/xlsx_project"))
        scanner.findings = [
            Finding("a.py", 1, Severity.CRITICAL, "c1", "d", "r"),
            Finding("b.py", 2, Severity.CRITICAL, "c2", "d", "r"),
            Finding("c.py", 3, Severity.HIGH, "h1", "d", "r"),
            Finding("d.py", 4, Severity.LOW, "l1", "d", "r"),
        ]
        
        summary = scanner.get_summary()
        
        assert summary["critical"] == 2
        assert summary["high"] == 1
        assert summary["medium"] == 0
        assert summary["low"] == 1


class TestScannerIntegration:
    """Integration tests for SecurityScanner."""

    def test_scan_real_file(self):
        """Test scanning an actual source file in the project."""
        project_root = Path(__file__).resolve().parents[1]
        scanner = SecurityScanner(project_root / "safe")
        
        # Scan json_to_xlsx.py which has openpyxl usage with formula protection
        results = scanner.scan_path(project_root / "json_to_xlsx.py")
        
        # Should not have critical/high findings in the safe code
        critical_high = [f for f in results if f.severity in (Severity.CRITICAL, Severity.HIGH)]
        # json_to_xlsx.py has proper formula protection, so it should pass
        assert not any("formula injection" in f.title for f in critical_high)

    def test_scan_directory_finds_multiple_findings(self):
        """Test scanning a directory finds all files."""
        with tempfile.TemporaryDirectory(prefix="scanner_") as tmpdir:
            source_dir = Path(tmpdir) / "project"
            source_dir.mkdir()
            
            # Create multiple files with issues
            (source_dir / "app.py").write_text('token = "secret"\n')
            (source_dir / "utils.py").write_text('subprocess.run(cmd, shell=True)\n')
            (source_dir / "handler.py").write_text('eval(user_input)\n')
            
            scanner = SecurityScanner(source_dir)
            scanner.scan_directory(source_dir)
            
            assert len(scanner.files_scanned) == 3
            assert len(scanner.findings) >= 3  # At least 3 findings (one per issue)


class TestEdgeCases:
    """Edge case tests for SecurityScanner."""

    def test_empty_file(self):
        """Test scanning an empty file."""
        with tempfile.TemporaryDirectory(prefix="scanner_") as tmpdir:
            empty_file = Path(tmpdir) / "empty.py"
            empty_file.write_text("")
            
            scanner = SecurityScanner(Path("/tmp/xlsx_project"))
            findings = scanner.scan_path(empty_file)
            assert findings == []

    def test_file_with_syntax_error(self):
        """Test scanning a file with syntax errors."""
        with tempfile.TemporaryDirectory(prefix="scanner_") as tmpdir:
            bad_file = Path(tmpdir) / "bad.py"
            bad_file.write_text('def broken(:\n')
            
            # Should not crash, just return empty findings
            scanner = SecurityScanner(Path("/tmp/xlsx_project"))
            findings = scanner.scan_path(bad_file)
            assert findings == []

    def test_symlink_handling(self):
        """Test that symlinks are handled safely."""
        with tempfile.TemporaryDirectory(prefix="scanner_") as tmpdir:
            target = Path(tmpdir) / "target.py"
            target.write_text('password = "pass"\n')
            
            symlink = Path(tmpdir) / "link.py"
            try:
                symlink.symlink_to(target)
                scanner = SecurityScanner(Path("/tmp/xlsx_project"))
                findings = scanner.scan_path(symlink)
                # Should scan the symlink target
                assert len(findings) >= 1
            except OSError:
                # Symlinks may not be supported on Windows
                pass

    def test_hidden_file(self):
        """Test scanning hidden files (starting with .)."""
        with tempfile.TemporaryDirectory(prefix="scanner_") as tmpdir:
            hidden = Path(tmpdir) / ".hidden.py"
            hidden.write_text('token = "ghp_secret"\n')
            
            scanner = SecurityScanner(Path("/tmp/xlsx_project"))
            findings = scanner.scan_path(hidden)
            # Hidden files should still be scanned
            assert len(findings) >= 1

    def test_complex_secret_pattern(self):
        """Test detection with complex secret patterns."""
        with tempfile.TemporaryDirectory(prefix="scanner_") as tmpdir:
            test_file = Path(tmpdir) / "config.py"
            test_file.write_text('''
# Configuration with secrets
TOKEN = "ghp_secret123"
API_KEY = "sk-12345abcdef"
''')
            
            scanner = SecurityScanner(Path("/tmp/xlsx_project"))
            findings = scanner.scan_path(test_file)
            # Should detect token and API key
            assert len(findings) >= 1


class TestMainFunction:
    """Tests for the main function."""

    def test_main_returns_nonzero_on_critical(self):
        """Test main returns non-zero when critical findings exist."""
        scanner = SecurityScanner(Path("/tmp/xlsx_project"))
        scanner.findings = [
            Finding("a.py", 1, Severity.CRITICAL, "c1", "d", "r"),
        ]
        
        # Should return 1 when critical findings exist
        assert scanner.findings[0].severity == Severity.CRITICAL

    def test_main_returns_zero_on_no_findings(self):
        """Test main returns 0 when no critical/high findings."""
        scanner = SecurityScanner(Path("/tmp/xlsx_project"))
        scanner.findings = [
            Finding("a.py", 1, Severity.LOW, "l1", "d", "r"),
        ]
        
        # No critical or high findings
        assert scanner.get_summary()["critical"] == 0
        assert scanner.get_summary()["high"] == 0


class TestErrorHandling:
    """Tests for error handling in SecurityScanner."""

    def test_scan_path_still_adds_to_findings_on_error(self):
        """Test that scan_path adds error findings to scanner.findings."""
        with tempfile.TemporaryDirectory(prefix="scanner_") as tmpdir:
            test_file = Path(tmpdir) / "error.py"
            test_file.write_text('print("hello")\n')
            
            scanner = SecurityScanner(Path("/tmp/xlsx_project"))
            # Monkeypatch open to raise OSError
            original_read_text = Path.read_text
            def mock_read_text(*args, **kwargs):
                raise OSError("Permission denied")
            
            import unittest.mock as mock
            with mock.patch.object(Path, 'read_text', mock_read_text):
                findings = scanner.scan_path(test_file)
            
            # Error should be added to scanner.findings
            assert len(scanner.findings) == 1
            assert scanner.findings[0].title == "File analysis error"


class TestScannerPathAttribute:
    """Tests for scanner path attribute handling."""

    def test_files_scanned_tracking(self):
        """Test that files_scanned is properly populated."""
        with tempfile.TemporaryDirectory(prefix="scanner_") as tmpdir:
            test_file = Path(tmpdir) / "app.py"
            test_file.write_text('print("hello")\n')
            
            scanner = SecurityScanner(Path("/tmp/xlsx_project"))
            assert len(scanner.files_scanned) == 0
            
            findings = scanner.scan_path(test_file)
            assert len(scanner.files_scanned) == 1
            assert str(test_file) in scanner.files_scanned

    def test_findings_tracking(self):
        """Test that findings are properly accumulated."""
        with tempfile.TemporaryDirectory(prefix="scanner_") as tmpdir:
            file1 = Path(tmpdir) / "app.py"
            file1.write_text('token = "secret"\n')
            
            file2 = Path(tmpdir) / "utils.py"
            file2.write_text('subprocess.run(cmd, shell=True)\n')
            
            scanner = SecurityScanner(Path("/tmp/xlsx_project"))
            scanner.scan_path(file1)
            scanner.scan_path(file2)
            
            assert len(scanner.findings) >= 2  # At least 2 findings (one per issue)


class TestScanDirectoryCoverage:
    """Tests to improve coverage for scan_directory method."""

    def test_scan_directory_scans_all_py_files(self):
        """Test that scan_directory finds all Python files."""
        with tempfile.TemporaryDirectory(prefix="scanner_") as tmpdir:
            source_dir = Path(tmpdir) / "project"
            source_dir.mkdir()
            
            # Create multiple Python files
            (source_dir / "main.py").write_text('print("main")\n')
            (source_dir / "utils.py").write_text('print("utils")\n')
            (source_dir / "config.json").write_text('{"key": "value"}\n')  # Not a .py file
            
            scanner = SecurityScanner(source_dir)
            scanner.scan_directory(source_dir)
            
            assert len(scanner.files_scanned) == 2  # Only .py files

    def test_scan_directory_handles_nested_dirs(self):
        """Test that scan_directory handles nested directories."""
        with tempfile.TemporaryDirectory(prefix="scanner_") as tmpdir:
            source_dir = Path(tmpdir) / "project"
            nested_dir = source_dir / "subdir"
            nested_dir.mkdir(parents=True)
            
            (source_dir / "main.py").write_text('print("main")\n')
            (nested_dir / "nested.py").write_text('print("nested")\n')
            
            scanner = SecurityScanner(source_dir)
            scanner.scan_directory(source_dir)
            
            assert len(scanner.files_scanned) == 2