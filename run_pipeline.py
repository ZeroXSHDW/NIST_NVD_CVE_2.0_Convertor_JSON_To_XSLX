"""
NIST CVE Data Pipeline Orchestrator
-------------------------------------
A master controller script that sequentially runs the download,
conversion, and validation stages of the NIST CVE Data Repository.

Usage:
    python run_pipeline.py

This will:
1. Download/Extract NVD JSON feeds to nvd_data/
2. Convert JSON to XLSX in output/NIST_CVE_Compiled.xlsx
3. Validate the generated workbook
"""

from __future__ import annotations

import subprocess
import sys
from pathlib import Path


def run_command(script_path: Path, description: str) -> bool:
    """Run a pipeline stage script and report status."""
    print(f"\n{'=' * 60}")
    print(f"STEP: {description}")
    print(f"{'=' * 60}")

    try:
        # Use sys.executable to ensure we use the same python interpreter,
        # and an absolute path so the pipeline works from any cwd.
        subprocess.run(
            [sys.executable, str(script_path)],
            check=True,
            cwd=str(script_path.parent),
        )
        return True
    except subprocess.CalledProcessError as e:
        print(f"\n❌ FAILED: {description} (Exit code: {e.returncode})")
        return False
    except OSError as e:
        print(f"\n❌ ERROR: Could not launch {description}: {e}")
        return False


def main() -> int:
    """
    Main orchestrator for the NIST CVE Data Pipeline.

    Steps:
        1. Download/Extract NVD data feeds
        2. Convert JSON to XLSX format
        3. Validate XLSX data integrity
    """
    project_root = Path(__file__).parent

    steps = [
        ("download_nvd.py", "Downloading and Extracting NIST Data Feeds"),
        ("json_to_xlsx.py", "Converting JSON Feeds to Master XLSX"),
        ("validate_xlsx.py", "Validating XLSX Data Integrity"),
    ]

    for script, description in steps:
        script_path = project_root / script
        if not script_path.exists():
            print(f"❌ ERROR: Could not find {script} in {project_root}")
            return 1

        success = run_command(script_path, description)
        if not success:
            print(f"\n🛑 Pipeline halted due to error in {script}.")
            return 1

    print(f"\n{'=' * 60}")
    print("✅ FULL PIPELINE COMPLETED SUCCESSFULLY!")
    print(f"{'=' * 60}")
    print("Final Output: output/NIST_CVE_Compiled.xlsx is ready for use.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
