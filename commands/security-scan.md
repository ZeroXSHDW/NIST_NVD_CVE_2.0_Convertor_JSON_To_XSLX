---
description: Run security analysis on the Python project for vulnerabilities and secrets
---

# Security Scan

## Purpose

Run a comprehensive security analysis on the NVD CVE Convertor project to identify:
- Hardcoded secrets or credentials
- Injection vulnerabilities
- Unsafe file operations
- Trust boundary issues
- Dependency security risks

## Usage

```
/security-scan [path] [--fix]
```

## Workflow

1. **Scan for secrets** - Check for hardcoded credentials, API keys, tokens
2. **Analyze injection risks** - Find shell=True, eval, subprocess risks
3. **Validate input handling** - Verify type checks and sanitization
4. **Check network security** - Verify HTTPS, timeouts, allow-lists
5. **Review file operations** - Check path traversal, zip slip protection
6. **Generate report** - Provide prioritized remediation list

## Output

Returns a structured security report:

- **Severity counts** (Critical, High, Medium, Low)
- **Critical findings** with exact paths and remediation steps
- **Remediation priority list** for fixing issues

## Examples

### Basic scan
```
/security-scan
```

### Scan specific path
```
/security-scan ./download_nvd.py
```

### Scan with auto-fix (safe findings only)
```
/security-scan --fix
```