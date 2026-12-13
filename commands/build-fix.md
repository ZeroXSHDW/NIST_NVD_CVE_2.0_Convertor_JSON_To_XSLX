---
description: Fix build errors, type checking errors, and test failures with minimal changes
---

# Build Fix Command

## Purpose

Fixes build errors, type checking errors, linting issues, and test failures in Python projects with minimal changes. Used when the build pipeline fails or local development environment has issues.

## Usage

```
/build-fix [--dry-run] [--fix-lint] [--fix-type] [file_or_directory]
```

- `--dry-run`: Show what would be fixed without making changes
- `--fix-lint`: Auto-fix linting issues (requires ruff)
- `--fix-type`: Auto-fix type errors (requires pyright/mypy)
- `file_or_directory`: Limit fix to specific path (defaults to project root)

## Workflow

### 1. Run Tests and Check Failures

```bash
pytest -v
mypy <files>
ruff check <files>
ruff format <files>
```

### 2. Analyze Failure Types

Common Python build failures:
- **Import errors**: Missing dependencies, incorrect module paths
- **Type errors**: Missing type hints, incorrect type annotations
- **Linting errors**: PEP 8 violations, naming issues, unused imports
- **Runtime errors**: Missing files, permission issues, environment setup
- **Coverage drop**: Tests missing coverage thresholds

### 3. Fix Failures with Minimal Changes

Focus on:
- Adding missing type hints where required
- Fixing import paths to be absolute
- Correcting function signatures
- Adding missing environment setup
- Updating test fixtures for new data formats

## Output

Returns a structured report including:

- **Failure summary**: Count of each error type
- **Fixed issues**: List of corrections made
- **Remaining issues**: Issues that need manual review
- **Run commands**: Suggested commands to verify fixes

## Examples

### Basic build fix

```
/build-fix
```

### Fix with auto-linting

```
/build-fix --fix-lint
```

### Fix specific file

```
/build-fix json_to_xlsx.py
```

### Dry run to see potential fixes

```
/build-fix --dry-run
```

## Checklist

- [ ] Import errors resolved
- [ ] All mypy type checks pass
- [ ] All ruff linting errors fixed
- [ ] Tests pass (minimum 80% coverage)
- [ ] Format is consistent
- [ ] No new security issues introduced
- [ ] Changes are minimal and focused