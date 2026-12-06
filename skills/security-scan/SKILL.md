---
name: security-scan
description: Comprehensive Python security analysis for CVE data processing pipelines. Identifies secrets, injection risks, and security vulnerabilities.
origin: ECC
---

# Security Scan Skill

This skill provides guidance for conducting security scans on Python data processing projects like the NVD CVE Convertor.

## When to Activate

- Before committing code or merging pull requests
- When reviewing project security posture
- After adding new dependencies or network requests
- When handling new file formats or external data
- As part of CI/CD pipeline for security gate enforcement
- Before deploying to production

## Core Concepts

This project handles sensitive cybersecurity data. Key security areas:

### 1. Formula Injection Prevention (CWE-1236)
**Critical for this project.** OpenPyXL stores strings starting with `=` as Excel formulas. CVE data descriptions could maliciously start with formula expressions.

```python
# Safe: Force text cells (already implemented)
def append_text_row(ws: Any, row: list[Any]) -> None:
    ws.append(row)
    for col_idx in range(1, len(row) + 1):
        cell = ws.cell(row=ws.max_row, column=col_idx)
        if cell.data_type == "f":
            cell.data_type = "s"
```

### 2. Input Validation (CWE-20)
NVD JSON feeds are untrusted external data. Validate all fields before processing:

```python
def extract_entry(cve_entry: dict[str, Any] | None) -> dict[str, str | int | float]:
    if not isinstance(cve_entry, dict):
        cve_entry = {}
    # Handle malformed data gracefully
    description = extract_english_description(cve_entry.get("descriptions"))
```

### 3. Trust Boundaries
- **Trusted:** Source code, configuration files
- **Untrusted:** NVD JSON feeds, command-line arguments
- **Validated:** CVE fields, CVSS metrics, file paths

## Security Scan Checklist for Python Projects

### Secrets & Credentials
- [ ] No API keys or tokens in source code
- [ ] No hardcoded passwords or secrets
- [ ] Sensitive config in environment variables
- [ ] No credentials in test fixtures

### Network Security
- [ ] All requests use HTTPS
- [ ] Request timeouts set (connect/read)
- [ ] Certificate validation enabled
- [ ] User-Agent identifies purpose (not "Python-urllib/3.x")
- [ ] Download size limits enforced
- [ ] Allow-list for trusted hosts

### Input Validation & Injection
- [ ] JSON data validated with `isinstance()` checks
- [ ] No `shell=True` in subprocess calls
- [ ] File paths validated with `resolve()` and `relative_to()`
- [ ] ZIP extraction protected against path traversal
- [ ] String sanitization for Excel output

### File System Security
- [ ] Atomic writes (write to `.part` file, then rename)
- [ ] ZIP slip protection (validate paths before extraction)
- [ ] Zip bomb protection (size limits on extraction)
- [ ] Proper file permissions on sensitive files

### Dependency Security
- [ ] `requirements.txt` with pinned versions
- [ ] `requirements-dev.txt` with security tools
- [ ] No unpinned dependencies
- [ ] Regular dependency updates

### Error Handling
- [ ] No stack traces in production logs
- [ ] Errors don't leak sensitive data
- [ ] Graceful handling of malformed input
- [ ] Proper exception types caught

### Data Protection
- [ ] No sensitive data in logs
- [ ] Proper handling of None values
- [ ] Safe defaults for missing fields

## Usage

### Manual Security Review

```bash
# 1. Check for hardcoded secrets
grep -r "password\|api_key\|token\|secret" --include="*.py" .

# 2. Check for shell injection risks
grep -r "shell=True" --include="*.py" .

# 3. Check for unsafe subprocess calls
grep -r "subprocess" --include="*.py" .

# 4. Check for formula injection protection
grep -r "data_type" --include="*.py" .

# 5. Check for path traversal protection
grep -r "resolve()\|relative_to()" --include="*.py" .
```

### Automated Security Tools

```bash
# Install security tools
pip install bandit safety

# Run Bandit for static analysis
bandit -r *.py -ll

# Check for vulnerable dependencies
safety check -r requirements.txt

# Run with test coverage
pytest --cov=download_nvd,json_to_xlsx,utils,validate_xlsx
```

## Code Examples

### Safe Patterns (from this project)

```python
# Safe: HTTPS with allow-list
ALLOWED_FEED_HOSTS = {"nvd.nist.gov"}
parts = urlsplit(href)
if parts.scheme != "https" or parts.netloc not in ALLOWED_FEED_HOSTS:
    continue

# Safe: Timeout on all requests
REQUEST_TIMEOUT = (30, 60)
requests.get(url, headers=headers, timeout=REQUEST_TIMEOUT)

# Safe: Path traversal protection
dest_dir_abs = dest_dir.resolve()
member_path = (dest_dir_abs / name).resolve()
try:
    member_path.relative_to(dest_dir_abs)
except ValueError:
    print("ZIP contains path traversal attempt")
    return False

# Safe: Zip bomb protection
MAX_UNCOMPRESSED_BYTES = 10 * 1024**3
total_uncompressed = sum(info.file_size for info in z.infolist())
if total_uncompressed > max_uncompressed:
    return False

# Safe: Formula injection protection
if cell.data_type == "f":
    cell.data_type = "s"

# Safe: Atomic file writes
part_path = zip_path.with_name(zip_path.name + ".part")
# ... write to part_path ...
os.replace(part_path, zip_path)
```

### Dangerous Patterns (Avoid)

```python
# Dangerous: Shell injection
subprocess.call(cmd, shell=True)

# Dangerous: No timeout
requests.get(url)

# Dangerous: No HTTPS validation
url.startswith("http")  # Allows http://

# Dangerous: No path validation
open(user_provided_path)

# Dangerous: No size limits
zipfile.ZipFile(file).extractall(dest)
```

## Common Vulnerabilities in This Project Context

| Vulnerability | Risk Level | Mitigation |
|--------------|------------|------------|
| Formula injection from CVE data | Critical | `append_text_row()` forces text cells |
| Malformed JSON crashes | High | `isinstance()` checks, try/except blocks |
| ZIP path traversal | Critical | `pathlib.resolve()` + `relative_to()` |
| ZIP bomb | High | Size limits on uncompressed content |
| Large download exhaustion | Medium | `MAX_DOWNLOAD_BYTES` limit |
| HTTP feed hijacking | Critical | HTTPS only, host allow-list |

## Related Skills

- `delivery-gate` - Quality gate for production releases
- `tdd-workflow` - Test-driven development for security testing