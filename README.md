<p align="center"><img src="https://raw.githubusercontent.com/ZeroXSHDW/ZeroXSHDW/main/assets/zerodev-banner.svg" alt="ZeroDevLLC 3D cyber theme" width="100%"/></p>

<!-- zerodevllc-theme -->
[![ZeroDevLLC](https://img.shields.io/badge/ZeroDevLLC-cyber--deck-00ff88?style=for-the-badge&labelColor=050a08)](https://ZeroDevLLC.com)
[![Theme](https://img.shields.io/badge/theme-3D%20cyber-00f0ff?style=flat-square&labelColor=050a08)](https://ZeroDevLLC.com)

```
  ______             ____              _     _     ____
 |__  /___ _ __ ___ |  _ \  _____   __| |   | |   / ___|
   / // _ \ '__/ _ \| | | |/ _ \ \ / /| |   | |  | |
  / /|  __/ | | (_) | |_| |  __/\ V / | |___| |__| |___
 /____\___|_|  \___/|____/ \___| \_/  |_____|_____\____|
                    ZeroDev LLC
           NIST NVD CVE 2.0 Convertor (JSON → XLSX)
    https://ZeroDevLLC.com  ·  https://zerodevllc.store
```

# NIST NVD CVE 2.0 Convertor (JSON → XLSX)
![ZeroXSHDW](https://img.shields.io/badge/ZeroXSHDW-8f45c8?style=for-the-badge)
![Reviewed](https://img.shields.io/badge/reviewed-by-OpenCode-8e44ad?style=for-the-badge)

**[NIST NVD CVE 2.0 Convertor (JSON → XLSX)](https://ZeroDevLLC.com)** by [ZeroDev LLC](https://ZeroDevLLC.com) · GitHub: [ZeroXSHDW/NIST_NVD_CVE_2.0_Convertor_JSON_To_XSLX](https://github.com/ZeroXSHDW/NIST_NVD_CVE_2.0_Convertor_JSON_To_XSLX)

> Brand: **[https://ZeroDevLLC.com](https://ZeroDevLLC.com)** · Store: **[https://zerodevllc.store](https://zerodevllc.store)**  
> Production releases → public-bound `NIST_NVD_CVE_2.0_Convertor_JSON_To_XSLX`.  
> Active development → private twin [`NIST_NVD_CVE_2.0_Convertor_JSON_To_XSLX-dev`](https://github.com/ZeroXSHDW/NIST_NVD_CVE_2.0_Convertor_JSON_To_XSLX-dev).


## Screenshots

Sample INDEX sheet rendered from a real workbook produced by `json_to_xlsx.py` against [`tests/fixtures/sample_cve.json`](tests/fixtures/sample_cve.json):

![Sample INDEX sheet from NIST CVE XLSX converter](docs/branding/hero-sample-xlsx.jpg)

The companion sample workbook is checked in at [`docs/branding/sample-NIST_CVE_Compiled.xlsx`](docs/branding/sample-NIST_CVE_Compiled.xlsx).

See [`docs/branding/SCREENSHOTS.md`](docs/branding/SCREENSHOTS.md) for provenance notes.

---
[![Python Version](https://img.shields.io/badge/python-3.10+-blue.svg)](https://www.python.org/downloads/)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](https://opensource.org/licenses/MIT)
[![NVD Feed](https://img.shields.io/badge/NVD-CVE_2.0-orange.svg)](https://nvd.nist.gov/vuln/data-feeds)

Toolkit for downloading NIST NVD CVE 2.0 JSON feeds and compiling them into a structured Excel workbook with annual sheets and a master index.

> **Spelling note:** The GitHub repository name keeps the historical `Convertor` / `XSLX` spellings. Preferred English spellings are **Converter** and **XLSX** (as used throughout this README and the scripts).

## Features

- **Automated data fetching**: Downloads CVE 2.0 JSON feeds (2002–present).
- **Smart caching**: Skips re-downloading historical yearly archives.
- **Incremental updates**: Always fetches the latest `modified` and `recent` feeds.
- **Excel output**: Indexed XLSX with annual sheets and a searchable master index.
- **Integrity verification**: Validates the workbook against source JSON.
- **Automation ready**: Suitable for CI/CD and scheduled runs.

## Architecture

```mermaid
graph TD
    A[NIST NVD Website] -->|Scrape| B(download_nvd.py)
    B -->|Download ZIPs| C[nvd_data/ Folder]
    C -->|Extract| D[JSON Files]
    D -->|Process| E(json_to_xlsx.py)
    E -->|Generate| F[NIST_CVE_Compiled.xlsx]
    F -->|Verify| G(validate_xlsx.py)
    G -->|Result| H{100% Valid?}
```

## Quick Start

```bash
# 1. Install runtime deps
![ZeroXSHDW](https://img.shields.io/badge/ZeroXSHDW-8f45c8?style=for-the-badge)
![Reviewed](https://img.shields.io/badge/reviewed-by-OpenCode-8e44ad?style=for-the-badge)
pip install -r requirements.txt

# 2. Run the full pipeline (download → convert → validate)
![ZeroXSHDW](https://img.shields.io/badge/ZeroXSHDW-8f45c8?style=for-the-badge)
![Reviewed](https://img.shields.io/badge/reviewed-by-OpenCode-8e44ad?style=for-the-badge)
#    Note: run_pipeline.py takes no CLI flags; it runs all three stages in order.
![ZeroXSHDW](https://img.shields.io/badge/ZeroXSHDW-8f45c8?style=for-the-badge)
![Reviewed](https://img.shields.io/badge/reviewed-by-OpenCode-8e44ad?style=for-the-badge)
python run_pipeline.py
```

Output workbook: `NIST_CVE_Compiled.xlsx` in the project root.

### Optional: unit tests

```bash
pip install -r requirements-dev.txt
python -m pytest tests/ -q
```

## Individual Components

| Script | Purpose |
| :--- | :--- |
| `download_nvd.py` | Fetches and extracts the latest data feeds from NIST. |
| `json_to_xlsx.py` | Compiles extracted JSON files into a structured Excel workbook. |
| `validate_xlsx.py` | Validates the final Excel file against the source JSON data. |
| `run_pipeline.py` | Runs the three scripts above in sequence. |

Run a single stage the same way:

```bash
python download_nvd.py
python json_to_xlsx.py
python validate_xlsx.py
```

## Data Structure

The generated `NIST_CVE_Compiled.xlsx` includes:

- **INDEX sheet**: Rapid-lookup summary (ID, Year, Severity, Score, Summary).
- **Annual sheets (2002–present)**: Descriptions, timestamps, and CVSS vectors.

## Contributing

Contributions are welcome! Please feel free to submit a Pull Request.

## License

This project is licensed under the MIT License — see the [LICENSE](LICENSE) file for details.

---

<p align="center"><sub><code>ZeroDevLLC · cyber-deck · local-first · no cloud · no telemetry</code></sub></p>
