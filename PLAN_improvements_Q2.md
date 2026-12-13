# Q2 Implementation Plan — CLI & Configurability

**Project:** NIST NVD CVE 2.0 → XLSX Converter  
**Phase:** Q2 (per existing roadmap in `PLAN_improvements.md` §7)  
**Status:** Ready for user confirmation  
**Complexity:** MEDIUM — 5 interrelated changes, ~3-5 days total  

---

## Requirements Restatement

The project currently has hardcoded configuration throughout:
- `json_to_xlsx.py`: `DATA_DIR = PROJECT_ROOT / "nvd_data"`, `OUTPUT_FILE = OUTPUT_DIR / "NIST_CVE_Compiled.xlsx"`, `SUMMARY_MAX_LEN = 200`
- `run_pipeline.py`: hardcoded script list and step descriptions

Users need command-line configurability to:
1. Specify a custom data directory (`--data-dir`) instead of default `nvd_data/`
2. Specify a custom output file path (`--output-file`) instead of default `output/NIST_CVE_Compiled.xlsx`
3. Filter by year range (`--start-year` / `--end-year`) to only process selected annual feeds
4. Adjust summary truncation length (`--summary-max-len`) beyond the hardcoded 200 chars
5. Load configuration from a config file (`--config`) merging: CLI args > config file > defaults
6. Make the project pip-installable with console script entry points

---

## Architecture Changes

### 1. `json_to_xlsx.py` — `main()` → argparse + config support

**Files:** `json_to_xlsx.py`

**a) Add argparse to `main()`:**
- `--data-dir` (default: `nvd_data` relative to script dir, or `PYTHON_NVD_DATA_DIR` env var)
- `--output-file` (default: `output/NIST_CVE_Compiled.xlsx` relative to script dir, or `PYTHON_NVD_OUTPUT_FILE` env var)
- `--summary-max-len` (type int, default 200)
- `--config` (path to YAML/TOML/INI config file)
- `--start-year` / `--end-year` (optional int, filter yearly sheets)

**b) Add `load_config()` function:**
- If `--config` provided, read from file (prefer `configparser` for py310 compat; fallback to simple key=value parser)
- Merge order: CLI args > config file > hardcoded defaults
- Config file format: INI-style (py310 compatible via stdlib `configparser`):
  ```ini
  [default]
  data-dir = ./custom_data
  output-file = ./output/custom.xlsx
  summary-max-len = 250
  start-year = 2022
  end-year = 2024
  ```

**c) Modify `build_workbook()` signature to accept optional params:**
```python
def build_workbook(
    data_dir: Path | None = None,
    output_file: Path | None = None,
    summary_max_len: int | None = None,
    start_year: int | None = None,
    end_year: int | None = None,
) -> Path:
```
- When `None`, use resolved values from the argparse/config merge
- Keep existing keyword argument defaults for backward compatibility (tests monkeypatch module globals)

**d) Update `main()` to resolve config → args → build_workbook:**
```python
def main() -> int:
    # 1. Parse args
    # 2. Load config file if --config provided
    # 3. Merge: config values as base, CLI overrides
    # 4. Call build_workbook(resolved_data_dir, resolved_output_file, ...)
    # 5. Return 0/1
```

**e) Preserve test compatibility:**
- Existing tests monkeypatch `json_to_xlsx.DATA_DIR` and `json_to_xlsx.OUTPUT_FILE` module globals
- `build_workbook()` must still accept keyword args `data_dir=DATA_DIR, output_file=OUTPUT_FILE` for those tests
- When no CLI args given, defaults to module globals (backward compatible)

### 2. `run_pipeline.py` — Forward CLI flags to child scripts

**Files:** `run_pipeline.py`

**a) Modify `main()` to accept and forward `--data-dir` / `--output-file`:**
- Use `os.environ` to pass resolved values to child scripts as environment variables
- Or: have child scripts also parse their own argparse (simpler but duplicated)
- Decision: **Pass via environment variables** for minimal code duplication:
  - `PYTHON_NVD_DATA_DIR`
  - `PYTHON_NVD_OUTPUT_FILE`
  - `PYTHON_NVD_SUMMARY_MAX_LEN`
  - `PYTHON_NVD_START_YEAR`
  - `PYTHON_NVD_END_YEAR`

**b) Each child script (`download_nvd.py`, `json_to_xlsx.py`, `validate_xlsx.py`)** should at startup read these env vars and override their module-level defaults:
```python
import os

DATA_DIR = Path(os.getenv("PYTHON_NVD_DATA_DIR", PROJECT_ROOT / "nvd_data"))
```
- This is backward compatible: env vars not set → existing behavior

### 3. Package scaffolding — `pyproject.toml`

**Files:** `pyproject.toml`

**a) Add `[project]` table for pip-installability:**
```toml
[project]
name = "nist-nvd-cve-convertor"
version = "1.0.0"
description = "Convert NIST NVD CVE 2.0 JSON feeds to compiled XLSX workbooks"
requires-python = ">=3.10"
dependencies = [
    "openpyxl==3.1.5",
    "requests==2.34.2",
    "beautifulsoup4==4.15.0",
]

[project.scripts]
download-nvd = "download_nvd:main"
json-to-xlsx = "json_to_xlsx:main"
validate-xlsx = "validate_xlsx:main"
run-pipeline = "run_pipeline:main"
```

**b) Ensure `[tool.pytest.ini_options]` stays for test discovery** (already present).

**c) No `setup.py` needed** since pyproject.toml handles it via PEP 517/518.

---

## Implementation Steps

### Phase 1: json_to_xlsx.py argparse & config (Est: 1.5 days)

| Step | File | Action | Why | Dependencies | Risk |
|------|------|--------|-----|--------------|------|
| 1.1 | `json_to_xlsx.py` | Add `argparse.ArgumentParser()` in `main()` with `--data-dir`, `--output-file`, `--summary-max-len`, `--config`, `--start-year`, `--end-year` | Core user-facing configurability | None | LOW |
| 1.2 | `json_to_xlsx.py` | Add `load_config(path: str | None) -> dict` using `configparser` (py310 compat) | Config file support without new deps | None | LOW |
| 1.3 | `json_to_xlsx.py` | Refactor `build_workbook()` to accept `data_dir`, `output_file`, `summary_max_len`, `start_year`, `end_year` params (all optional, default to module globals) | Clean separation of config vs logic | 1.1, 1.2 | LOW |
| 1.4 | `json_to_xlsx.py` | Update `main()` to: load config → merge with CLI → call `build_workbook()` with resolved values | End-to-end flow | 1.1-1.3 | MEDIUM |
| 1.5 | `json_to_xlsx.py` | Verify existing tests still pass (monkeypatch `DATA_DIR`/`OUTPUT_FILE` still works) | Test compatibility | 1.4 | LOW |

### Phase 2: run_pipeline.py env-var forwarding (Est: 0.5 days)

| Step | File | Action | Why | Dependencies | Risk |
|------|------|--------|-----|--------------|------|
| 2.1 | `run_pipeline.py` | In `main()`, after parsing (or before running steps), set `os.environ` vars from resolved config/args | Forward config to child scripts | Phase 1 | LOW |
| 2.2 | `download_nvd.py`, `json_to_xlsx.py`, `validate_xlsx.py` | Add top-of-file: `DATA_DIR = Path(os.getenv("PYTHON_NVD_DATA_DIR", ...))` etc. (only if not already using globals monkeytrapped in tests) | Each script reads env var fallback to default | Phase 1 | LOW |
| 2.3 | Verify `run_pipeline.py` runs end-to-end with env vars set | Integration check | 2.1, 2.2 | MEDIUM |

### Phase 3: pyproject.toml package scaffolding (Est: 0.5 days)

| Step | File | Action | Why | Dependencies | Risk |
|------|------|--------|-----|--------------|------|
| 3.1 | `pyproject.toml` | Add `[project]` table with `name`, `version`, `description`, `requires-python`, `dependencies`, `[project.scripts]` entry points | Make pip-installable | None | LOW |
| 3.2 | Verify `pip install -e .` works and `download-nvd`, `json-to-xlsx`, `validate-xlsx`, `run-pipeline` entry points function | Integration check | 3.1 | LOW |
| 3.3 | Ensure tests still discover via `pytest` (addpaths unchanged) | Test compatibility | 3.1 | LOW |

### Phase 4: Year-range filtering (Est: 0.5 days)

| Step | File | Action | Why | Dependencies | Risk |
|------|------|--------|-----|--------------|------|
| 4.1 | `json_to_xlsx.py` `build_workbook()` | After `collect_feed_files()`, filter `json_files` by `start_year <= year <= end_year` when those params are not None | User can limit which annual sheets generated | Phase 1.3 | LOW |
| 4.2 | Verify with test: mixed years, filter to subset, only those sheets appear | Unit test | 4.1 | LOW |

### Phase 5: Documentation & checklist (Est: 0.3 days)

| Step | File | Action | Why | Dependencies | Risk |
|------|------|--------|-----|--------------|------|
| 5.1 | `PLAN_improvements.md` | Mark Q2 items as in-progress / completed per actual implementation | Track roadmap progress | None | LOW |
| 5.2 | Update `README.md` with new CLI flags documented | User docs | None | LOW |
| 5.3 | Run full test suite + ruff + mypy to confirm no regressions | Quality gate | All prior phases | MEDIUM |

---

## Dependencies

- `configparser` (stdlib, Python 3.10 compatible — no new runtime dep)
- `pyproject.toml` `[project.scripts]` for pip install (PEP 517/518, no build deps)
- Existing: `openpyxl`, `requests`, `beautifulsoup4` (already in `requirements.txt`)
- No external TOML/YAML parser needed; keep py310 compat via stdlib

---

## Risks & Mitigations

| Risk | Classification | Mitigation |
|------|---------------|------------|
| **HIGH**: Breaking existing tests that monkeypatch `json_to_xlsx.DATA_DIR` / `json_to_xlsx.OUTPUT_FILE` | MEDIUM | Keep `build_workbook(data_dir=DATA_DIR, output_file=OUTPUT_FILE)` keyword args functional; when no CLI args given, default to module globals (backward compat). Update test monkeypatches deliberately as part of PR. |
| **HIGH**: Config file format not intuitive for users | LOW | Use well-documented INI format via `configparser`; include example in help text and `README.md`. |
| **MEDIUM**: `run_pipeline.py` env var forwarding conflicts with existing test monkeypatches | LOW | Each child script reads env var *only if not already explicitly set*; or use a sentinel (e.g., env var "NOTSET" means "use default"). |
| **LOW**: `--summary-max-len` CLI flag name conflicts with internal `SUMMARY_MAX_LEN` constant | LOW | Prefix CLI flag as `--summary-max-len` (kebab-case); internal constant stays `SUMMARY_MAX_LEN` (snake_case). |
| **LOW**: Year-filtering edge case where `start_year > end_year` | LOW | Clamp/validate: if `start_year` and `end_year` provided and `start_year > end_year`, swap them or error with clear message. |

---

## Estimated Complexity

- **Overall:** MEDIUM
- **Time:** ~3-5 days for full implementation
- **Lines changed:** ~80-120 across 3 files (`json_to_xlsx.py`, `run_pipeline.py`, `pyproject.toml`)
- **New deps:** Zero (stdlib-only: `argparse`, `configparser`, `os`)

---

## Success Criteria

- [ ] `python json_to_xlsx.py --data-dir /custom/data --output-file /custom/output.xlsx` works and uses custom paths
- [ ] `python json_to_xlsx.py --summary-max-len 300` truncates summaries at 300 chars
- [ ] `python json_to_xlsx.py --start-year 2023 --end-year 2024` only generates 2023+2024 sheets
- [ ] `python json_to_xlsx.py --config config.ini` reads and merges config file values
- [ ] `python -m pip install -e .` installs successfully and `download-nvd`, `json-to-xlsx`, `validate-xlsx`, `run-pipeline` CLI commands are available
- [ ] All existing 253+ tests still pass (no regressions from monkeypatch compatibility)
- [ ] `ruff check .` and `mypy --strict` pass unchanged
- [ ] Backward compatibility: `python json_to_xlsx.py` with no flags produces identical output to current behavior

---

## WAITING FOR CONFIRMATION

Proceed with this plan? (yes/no/modify)