#!/usr/bin/env python3
"""
Security Scanner for NVD CVE Convertor
---------------------------------------
Static security analysis for the CVE data processing pipeline.

Identifies:
- Hardcoded secrets and credentials
- Injection vulnerabilities
- Unsafe file operations
- Trust boundary issues
- Security anti-patterns

Usage:
    python security_scanner.py [--path PATH] [--format text|json|markdown]
"""

from __future__ import annotations

import argparse
import ast
import json
import re
import sys
from dataclasses import dataclass
from enum import Enum
from pathlib import Path


class Severity(Enum):
    CRITICAL = "critical"
    HIGH = "high"
    MEDIUM = "medium"
    LOW = "low"


@dataclass
class Finding:
    file: str
    line: int
    severity: Severity
    title: str
    description: str
    remediation: str


class SecurityScanner:
    """Static security analysis for Python projects."""

    # Patterns for hardcoded secrets (immutable class attribute)
    SECRET_PATTERNS: tuple[tuple[re.Pattern[str], str], ...] = (
        (re.compile(r'(?i)(api[_-]?key|apikey)\s*=\s*["\'][^"\']+["\']'), "API key"),
        (re.compile(r'(?i)(password|passwd|pwd)\s*=\s*["\'][^"\']+["\']'), "Password"),
        (re.compile(r'(?i)(token|secret[_-]?key)\s*=\s*["\'][^"\']+["\']'), "Token/Secret"),
    )

    def __init__(self, project_root: Path):
        self.project_root = project_root
        self.findings: list[Finding] = []
        self.files_scanned: set[str] = set()

    def scan_path(self, path: Path) -> list[Finding]:
        """Scan a single Python file for security issues."""
        if not path.is_file() or path.suffix != ".py":
            return []

        # Skip this scanner itself and generated/coverage files
        path_str = str(path)
        if "security_scanner.py" in path_str or ",cover" in path_str:
            return []

        self.files_scanned.add(str(path))
        findings: list[Finding] = []

        try:
            content = path.read_text(encoding="utf-8")
            lines = content.split("\n")

            # Parse AST for structural analysis
            try:
                tree = ast.parse(content, filename=str(path))
            except SyntaxError:
                return findings

            # Run all security checks
            findings.extend(self._check_secrets(path, content, lines))
            findings.extend(self._check_subprocess(tree, path))
            findings.extend(self._check_eval_exec(tree, path))
            findings.extend(self._check_unsafe_requests(content, lines, path))
            findings.extend(self._check_path_operations(content, lines, path))
            findings.extend(self._check_formula_injection(path, content, lines))

        except Exception as e:
            self.findings.append(
                Finding(
                    file=str(path),
                    line=0,
                    severity=Severity.LOW,
                    title="File analysis error",
                    description=f"Could not fully analyze file: {e}",
                    remediation="Manually review this file",
                )
            )

        self.findings.extend(findings)
        return findings

    def _check_secrets(self, path: Path, content: str, lines: list[str]) -> list[Finding]:
        """Check for hardcoded secrets and credentials."""
        findings = []

        for pattern, secret_type in self.SECRET_PATTERNS:
            for match in pattern.finditer(content):
                line_num = content[: match.start()].count("\n") + 1
                # Skip if it's a test fixture or example
                if "test" in str(path).lower() or "fixture" in str(path).lower():
                    continue
                findings.append(
                    Finding(
                        file=str(path),
                        line=line_num,
                        severity=Severity.CRITICAL,
                        title=f"Hardcoded {secret_type}",
                        description="Potential hardcoded credential found",
                        remediation="Use environment variables: os.environ.get('KEY_NAME')",
                    )
                )

        return findings

    def _check_subprocess(self, tree: ast.AST, path: Path) -> list[Finding]:
        """Check for unsafe subprocess calls."""
        findings: list[Finding] = []

        class SubprocessVisitor(ast.NodeVisitor):
            def __init__(self, findings: list[Finding], path: Path):
                self.findings = findings
                self.path = path

            def visit_Call(self, node: ast.Call) -> None:
                # Check for subprocess call with shell=True
                if (
                    isinstance(node.func, ast.Attribute)
                    and node.func.attr in ("call", "run", "Popen", "check_output")
                    and isinstance(node.func.value, ast.Name)
                    and node.func.value.id == "subprocess"
                ):
                    # Check for shell=True argument
                    for keyword in node.keywords:
                        if (
                            keyword.arg == "shell"
                            and isinstance(keyword.value, ast.Constant)
                            and keyword.value.value is True
                        ):
                            self.findings.append(
                                Finding(
                                    file=str(self.path),
                                    line=node.lineno,
                                    severity=Severity.CRITICAL,
                                    title="Shell injection risk",
                                    description="subprocess call with shell=True is vulnerable to "
                                    "command injection",
                                    remediation="Use shell=False or pass arguments as a list",
                                )
                            )
                self.generic_visit(node)

        SubprocessVisitor(findings, path).visit(tree)
        return findings

    def _check_eval_exec(self, tree: ast.AST, path: Path) -> list[Finding]:
        """Check for eval and exec usage."""
        findings: list[Finding] = []

        class EvalExecVisitor(ast.NodeVisitor):
            def __init__(self, findings: list[Finding], path: Path):
                self.findings = findings
                self.path = path

            def visit_Call(self, node: ast.Call) -> None:
                if isinstance(node.func, ast.Name) and node.func.id in ("eval", "exec"):
                    self.findings.append(
                        Finding(
                            file=str(self.path),
                            line=node.lineno,
                            severity=Severity.HIGH,
                            title="Code injection risk",
                            description=f"{node.func.id}() can execute arbitrary code",
                            remediation=(
                                "Avoid eval/exec; use safe alternatives like ast.literal_eval()"
                            ),
                        )
                    )
                self.generic_visit(node)

        EvalExecVisitor(findings, path).visit(tree)
        return findings

    def _check_unsafe_requests(self, content: str, lines: list[str], path: Path) -> list[Finding]:
        """Check for requests without timeouts or HTTPS enforcement."""
        findings: list[Finding] = []

        # Check for requests.get/post without timeout
        for i, line in enumerate(lines, 1):
            if ("requests.get" in line or "requests.post" in line) and "timeout" not in line:
                # Check if this is test code - only warn if not in test dir
                is_test = "test" in str(path).lower()
                cond = not is_test or "test" not in path.parent.name.lower()
                if cond:
                    findings.append(
                        Finding(
                            file=str(path),
                            line=i,
                            severity=Severity.HIGH,
                            title="Missing request timeout",
                            description="HTTP request without timeout can hang indefinitely",
                            remediation=(
                                "Add timeout parameter: requests.get(url, timeout=(30, 60))"
                            ),
                        )
                    )

        return findings

    def _check_path_operations(self, content: str, lines: list[str], path: Path) -> list[Finding]:
        """Check for path traversal vulnerabilities."""
        findings = []

        for i, line in enumerate(lines, 1):
            # Check for open() with user-provided paths
            if "open(" in line:
                # Check if it's reading from already-validated paths or local files
                context_start = max(0, content.find(line) - 500)
                context = content[context_start : content.find(line) + 100]

                # Skip if path comes from validated sources or is a constant
                if any(
                    skip in context
                    for skip in [
                        "json_path",
                        "zip_path",
                        "xlsx_path",
                        "local_",
                        "is_file()",
                        "is_dir()",
                        "exists()",
                    ]
                ):
                    continue

                if "input" in line.lower() or "path" in line.lower():
                    findings.append(
                        Finding(
                            file=str(path),
                            line=i,
                            severity=Severity.HIGH,
                            title="Potential path traversal",
                            description="File open with potentially user-controlled path",
                            remediation="Validate path with resolve() and relative_to() checks",
                        )
                    )

        return findings

    def _check_formula_injection(self, path: Path, content: str, lines: list[str]) -> list[Finding]:
        """Check for Excel formula injection risk mitigation."""
        findings = []

        # Check if file uses openpyxl for WRITING (not just reading)
        # load_workbook is read-only, so no formula injection risk there
        is_write_operation = (
            (
                "Workbook()" in content
                or "wb.create_sheet" in content
                or "ws.append" in content
                or "openpyxl.Workbook" in content
            )
            and "load_workbook" not in content.replace("Workbook()", "")  # Exclude read-only usage
        )

        if is_write_operation:
            # Check for cell data_type protection pattern - safe handling of formulas
            # The pattern: if cell.data_type == "f": cell.data_type = "s"
            has_protection = (
                "data_type" in content
                and ('cell.data_type == "f"' in content or "cell.data_type == 'f'" in content)
                and ('data_type = "s"' in content or "data_type = 's'" in content)
            )

            if not has_protection:
                # Check if it's processing external data (CVE, Excel output)
                is_critical_path = (
                    "CVE" in str(path).upper()
                    or "xlsx" in str(path).lower()
                    or "excel" in str(path).lower()
                )
                if is_critical_path:
                    findings.append(
                        Finding(
                            file=str(path),
                            line=1,
                            severity=Severity.CRITICAL,
                            title="Missing Excel formula injection protection",
                            description=(
                                "openpyxl writes '=' strings as formulas; "
                                "external data could be malicious"
                            ),
                            remediation=(
                                "Set cell.data_type = 's' for cells that may contain user data"
                            ),
                        )
                    )

        return findings

    # Directories to skip when scanning recursively (third-party code,
    # caches, and build artifacts are not part of the audited codebase)
    EXCLUDED_DIRS: frozenset[str] = frozenset(
        {
            ".venv",
            "venv",
            "env",
            ".env",
            "__pycache__",
            ".git",
            ".mypy_cache",
            ".pytest_cache",
            ".ruff_cache",
            ".tox",
            ".nox",
            "node_modules",
            "build",
            "dist",
            ".eggs",
            "htmlcov",
        }
    )

    def scan_directory(self, path: Path) -> list[Finding]:
        """Recursively scan all Python files in directory, skipping excluded dirs."""
        for py_file in path.rglob("*.py"):
            if any(part in self.EXCLUDED_DIRS for part in py_file.parts):
                continue
            self.scan_path(py_file)
        return self.findings

    def get_summary(self) -> dict[str, int]:
        """Return severity counts."""
        counts = {sev.value: 0 for sev in Severity}
        for finding in self.findings:
            counts[finding.severity.value] += 1
        return counts


def format_report(
    findings: list[Finding],
    severity_counts: dict[str, int],
    files_scanned: set[str],
) -> str:
    """Format findings as a markdown report."""
    lines = [
        "# Security Scan Report",
        "",
        "## Summary",
        f"- **Files Scanned:** {len(files_scanned)}",
        (
            f"- **Critical:** {severity_counts['critical']} | **High:** {severity_counts['high']}"
            f" | **Medium:** {severity_counts['medium']} | **Low:** {severity_counts['low']}"
        ),
        "",
    ]

    # Group by severity
    by_severity: dict[str, list[Finding]] = {"critical": [], "high": [], "medium": [], "low": []}
    for finding in findings:
        by_severity[finding.severity.value].append(finding)

    # Critical findings
    if by_severity["critical"]:
        lines.append("## Critical Findings")
        for f in by_severity["critical"]:
            lines.extend(
                [
                    f"### {f.title} - `{f.file}:{f.line}`",
                    f"- **Description:** {f.description}",
                    f"- **Remediation:** {f.remediation}",
                    "",
                ]
            )

    # High findings
    if by_severity["high"]:
        lines.append("## High Severity Findings")
        for f in by_severity["high"]:
            lines.extend(
                [
                    f"### {f.title} - `{f.file}:{f.line}`",
                    f"- **Description:** {f.description}",
                    f"- **Remediation:** {f.remediation}",
                    "",
                ]
            )

    # Medium findings
    if by_severity["medium"]:
        lines.append("## Medium Severity Findings")
        for f in by_severity["medium"]:
            lines.extend(
                [
                    f"### {f.title} - `{f.file}:{f.line}`",
                    f"- **Description:** {f.description}",
                    f"- **Remediation:** {f.remediation}",
                    "",
                ]
            )

    # Remediation priority
    lines.extend(
        [
            "## Remediation Priority",
            "",
            "1. Fix all **critical** findings before production deployment",
            "2. Address all **high** severity findings",
            "3. Review and fix **medium** severity findings",
            "4. Consider **low** severity findings for future hardening",
            "",
        ]
    )

    return "\n".join(lines)


def main() -> int:
    parser = argparse.ArgumentParser(description="Security scanner for Python projects")
    parser.add_argument("--path", type=Path, default=Path("."), help="Path to scan")
    parser.add_argument(
        "--format", choices=["text", "json", "markdown"], default="text", help="Output format"
    )
    args = parser.parse_args()

    scanner = SecurityScanner(args.path)

    if args.path.is_file():
        scanner.scan_path(args.path)
    else:
        scanner.scan_directory(args.path)

    severity_counts = scanner.get_summary()

    if args.format == "json":
        result = {
            "files_scanned": len(scanner.files_scanned),
            "severity_counts": severity_counts,
            "findings": [
                {
                    "file": f.file,
                    "line": f.line,
                    "severity": f.severity.value,
                    "title": f.title,
                    "description": f.description,
                    "remediation": f.remediation,
                }
                for f in scanner.findings
            ],
        }
        print(json.dumps(result, indent=2))
    else:
        print(format_report(scanner.findings, severity_counts, scanner.files_scanned))

    # Return non-zero exit code if critical/high findings
    if severity_counts["critical"] > 0 or severity_counts["high"] > 0:
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
