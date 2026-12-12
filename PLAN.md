# Plan: NIST NVD CVE 2.0 Convertor JSON To XSLX

## Overview
This project converts NIST NVD CVE 2.0 JSON feeds into a compiled XLSX workbook with annual sheets and a master INDEX. The codebase has 312 passing tests and 7 failing tests that need attention.

## Current Issues

### Bug 1: json_to_xlsx.py - Variable name mismatch (CRITICAL)
**Location**: `json_to_xlsx.py`, lines 328-334
**Problem**: The `main()` function assigns `parsed_args = parse_args(cli_args)` but then uses `args` instead of `parsed_args` in three places:
- Line 328: `if args.date_range:` should be `if parsed_args.date_range:`
- Line 333: `args.data_dir` should be `parsed_args.data_dir`
- Line 334: `args.output` should be `parsed_args.output`

**Impact**: `main()` will crash with `NameError: name 'args' is not defined` when called with CLI arguments.

### Bug 2: json_to_xlsx.py - Redefinition of unused `sys`
**Location**: `json_to_xlsx.py`, line 346
**Problem**: `import sys` on line 346 redefines `sys` that was already imported at the top of the file (line 31). While this doesn't cause a runtime error, it's poor practice and mypy flags it.

### Test Failure 3: parse_args monkeypatch issue
**Location**: `tests/test_extract.py`, multiple tests (test_json_to_xlsx_main_returns_zero, test_json_to_xlsx_main_with_file_error, test_build_workbook_main_exception_handling, test_json_to_xlsx_main_block_success, test_json_to_xlsx_main_block_error)
**Problem**: Tests monkeypatch `json_to_xlsx.parse_args` with a lambda that takes no arguments, but `main()` calls `parse_args(cli_args)` passing one argument.

**Fix**: The lambdas need to accept `*args` or `cli_args` parameter.

### Test Failure 4: download_nvd network test missing import
**Location**: `tests/test_extract.py`, test_download_nvd_main_block_network_failure
**Problem**: The test uses `requests.RequestException` but `requests` is not imported in the test file (it's imported in `download_nvd.py`, not the test).

**Fix**: Add `import requests` to the test or use the correct import path.

## Test Coverage Status
- **Total tests**: 319
- **Passing**: 312
- **Failing**: 7 (all related to the issues above)
- **Coverage**: Need to verify 80%+ threshold is maintained

## Plan

### Phase 1: Fix Critical Bugs (Immediate)
1. Fix `json_to_xlsx.py` lines 328-334 to use `parsed_args` instead of `args`
2. Fix `json_to_xlsx.py` line 346 to avoid redefining `sys`

### Phase 2: Fix Test Issues (Immediate)
3. Update test lambdas to accept `cli_args` parameter
4. Add `import requests` to the download_nvd test

### Phase 3: Verify and Test
5. Run all tests to confirm 319/319 passing
6. Verify coverage remains ≥80%
7. Run the pipeline end-to-end to ensure no regressions

### Phase 4: Documentation and Quality
8. Update any documentation referencing the fixed code
9. Verify ruff/linting passes
10. Ensure mypy type checking passes

## Success Criteria
- [ ] All 319 tests pass
- [ ] Coverage ≥ 80%
- [ ] No NameError or TypeError from the fixed bugs
- [ ] Code passes linting and type checking
- [ ] End-to-end pipeline works correctly