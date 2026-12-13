---
description: Review code quality, maintainability, and patterns for the NVD CVE Converter project
---
# Code Review

## Purpose

Review code quality, maintainability, test coverage, and security for the NIST NVD CVE 2.0 Converter project. Provides a structured analysis of the codebase and recommendations for improvements.

## Usage

```
/code-review [--json] [--path <directory>]
```

- `--json`: Output results as structured JSON
- `--path`: Path to review (defaults to project root)

## What It Reviews

### Code Quality

- Function and method size (ideally < 50 lines)
- Nesting depth (max 4 levels)
- Variable naming consistency
- Code duplication
- Comment quality and coverage

### Test Coverage

- Unit test coverage percentage (minimum 80% required)
- Test completeness for edge cases
- Integration test coverage
- Missing test scenarios

### Security

- Hardcoded secrets or credentials
- Injection vulnerabilities (SQL, formula injection XSS)
- Input validation and sanitization
- Trust boundary handling
- Dependency security

### Data Integrity

- CVE field preservation through the pipeline
- CVSS metric priority handling
- Description extraction and truncation
- Duplicate detection and handling

## Output

Returns a structured report including:

- **Overall health score** (0-100)
- **Severity counts** (Critical, High, Medium, Low)
- **File-by-file analysis** with line counts and issues
- **Test coverage summary**
- **Priority remediation list**
- **Specific code suggestions** with line references

## Examples

### Basic code review

```
/code-review
```

### Review specific path

```
/code-review --path ./json_to_xlsx.py
```

### JSON output for programmatic consumption

```
/code-review --json
```

## Checklist

- [ ] All functions have docstrings
- [ ] Test coverage ≥ 80%
- [ ] No hardcoded secrets
- [ ] Input validation at boundaries
- [ ] Error handling at every level
- [ ] No deep nesting (> 4 levels)
- [ ] Functions small and focused
- [ ] Consistent naming conventions
- [ ] Comments explain why, not what
- [ ] Edge cases covered in tests
- [ ] Security best practices followed