"""
NVD CVE 2.0 Data Feed Downloader
--------------------------------
Scrapes the NIST NVD data feeds page for CVE 2.0 JSON ZIP links,
downloads them, and extracts the JSON files for processing.

Features:
- Skip historical yearly files if already present.
- Always fetch 'modified' and 'recent' feeds for latest updates.
- Robust error handling with a descriptive User-Agent.
"""

from __future__ import annotations

import zipfile
from pathlib import Path

import requests
from bs4 import BeautifulSoup

# --- Configuration ---
BASE_URL = "https://nvd.nist.gov"
FEEDS_URL = "https://nvd.nist.gov/vuln/data-feeds"
TARGET_DIR = Path(__file__).parent / "nvd_data"
USER_AGENT = (
    "NIST-NVD-CVE-2.0-Converter/1.0 "
    "(+https://github.com/ZeroXSHDW/NIST_NVD_CVE_2.0_Convertor_JSON_To_XSLX; "
    "research/data-pipeline)"
)


def collect_feed_links(html: str, base_url: str = BASE_URL) -> list[str]:
    """Parse feed page HTML and return unique CVE 2.0 JSON ZIP URLs."""
    if not html or not html.strip():
        return []

    soup = BeautifulSoup(html, "html.parser")
    links: list[str] = []
    for link in soup.find_all("a", href=True):
        href = link["href"]
        if "nvdcve-2.0-" in href and href.endswith(".json.zip"):
            if not href.startswith("http"):
                href = f"{base_url.rstrip('/')}/{href.lstrip('/')}"
            links.append(href)
    return sorted(set(links))


def extract_zip_safely(zip_path: Path, dest_dir: Path) -> bool:
    """
    Extract a ZIP if it contains at least one member, safely avoiding ZIP slip.

    Returns False for missing, empty, corrupt archives, or path traversal attempts.
    """
    if not zip_path.is_file() or zip_path.stat().st_size == 0:
        return False
    try:
        with zipfile.ZipFile(zip_path, "r") as z:
            names = z.namelist()
            if not names:
                return False
            # Validate all paths before extraction to prevent ZIP slip
            dest_dir_resolved = dest_dir.resolve()
            for name in names:
                member_path = (dest_dir / name).resolve()
                # Check that the extracted path is within the destination directory
                try:
                    member_path.relative_to(dest_dir_resolved)
                except ValueError:
                    print(f"Warning: ZIP contains path traversal attempt: {name}")
                    return False
            z.extractall(dest_dir)
        return True
    except zipfile.BadZipFile:
        return False
    except OSError:
        return False


def download_and_extract_feeds() -> bool:
    """
    Downloads and extracts all CVE 2.0 JSON ZIP feeds from the NVD website.
    Always fetches the latest 'modified' and 'recent' files.
    Skips historical yearly files if they already exist locally to save bandwidth.
    """
    if not TARGET_DIR.exists():
        print(f"Creating directory: {TARGET_DIR}")
        TARGET_DIR.mkdir(parents=True, exist_ok=True)

    print(f"Fetching feeds list from {FEEDS_URL}...")
    headers = {
        "User-Agent": USER_AGENT,
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    }
    try:
        response = requests.get(FEEDS_URL, headers=headers, timeout=30)
        response.raise_for_status()
    except requests.RequestException as e:
        print(f"Error fetching the feeds page: {e}")
        return False

    links = collect_feed_links(response.text)
    if not links:
        print("No CVE 2.0 JSON ZIP feeds found on the page.")
        return False

    print(f"Found {len(links)} feed ZIPs. Starting download/extraction...")

    success_count = 0
    for url in links:
        zip_name = url.split("/")[-1]
        local_zip_path = TARGET_DIR / zip_name
        json_name = zip_name.replace(".zip", "")
        local_json_path = TARGET_DIR / json_name

        # Always re-download "modified" and "recent" feeds for latest updates.
        # Skip yearly files if both ZIP and JSON exist.
        is_dynamic = "modified" in zip_name or "recent" in zip_name
        if not is_dynamic and local_zip_path.exists() and local_json_path.exists():
            print(f"✓ Skipping {zip_name} (historical file already exists)")
            success_count += 1
            continue

        print(f"↓ Downloading {zip_name}...", end=" ", flush=True)
        try:
            r = requests.get(url, headers=headers, stream=True, timeout=60)
            r.raise_for_status()

            with open(local_zip_path, "wb") as f:
                for chunk in r.iter_content(chunk_size=8192):
                    if chunk:
                        f.write(chunk)

            if not extract_zip_safely(local_zip_path, TARGET_DIR):
                print("Failed! Error: empty or corrupt ZIP")
                continue

            print("Done.")
            success_count += 1
        except requests.RequestException as e:
            print(f"Failed! Error: {e}")

    print(f"\nSummary: {success_count}/{len(links)} feeds processed successfully.")
    print(f"Data directory: {TARGET_DIR.absolute()}")
    return success_count == len(links)


if __name__ == "__main__":
    import sys

    sys.exit(0 if download_and_extract_feeds() else 1)
