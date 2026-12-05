"""
NVD CVE 2.0 Data Feed Downloader
--------------------------------
Scrapes the NIST NVD data feeds page for CVE 2.0 JSON ZIP links,
downloads them, and extracts the JSON files for processing.

Features:
- Skip historical yearly files if already present.
- Always fetch 'modified' and 'recent' feeds for latest updates.
- Robust error handling with a descriptive User-Agent.
- Atomic downloads (partial files never linger under the final name).
- Download size cap and ZIP slip / zip-bomb protection during extraction.
- Feed links restricted to HTTPS on the official NVD host.

Usage:
    python download_nvd.py

Downloads data to 'nvd_data/' directory.
"""

from __future__ import annotations

import os
import re
import zipfile
from pathlib import Path
from urllib.parse import urlsplit

import requests
from bs4 import BeautifulSoup

# --- Configuration ---
PROJECT_ROOT: Path = Path(__file__).parent
BASE_URL = "https://nvd.nist.gov"
FEEDS_URL = f"{BASE_URL}/vuln/data-feeds"
# Feed ZIPs are only ever hosted here; reject anything else found on the page
# so a compromised/injected feeds page cannot redirect downloads elsewhere.
ALLOWED_FEED_HOSTS = {"nvd.nist.gov"}
TARGET_DIR: Path = PROJECT_ROOT / "nvd_data"
USER_AGENT = (
    "NIST-NVD-CVE-2.0-Converter/1.0 "
    "(+https://github.com/ZeroXSHDW/NIST_NVD_CVE_2.0_Convertor_JSON_To_XSLX; "
    "research/data-pipeline)"
)

# (connect timeout, read timeout) in seconds.
REQUEST_TIMEOUT = (30, 60)
DOWNLOAD_CHUNK_SIZE = 8192
# Safety limit on total uncompressed ZIP content to blunt zip bombs.
# Real NVD yearly feeds stay far below this.
MAX_UNCOMPRESSED_BYTES = 10 * 1024**3  # 10 GiB
# Safety limit on the compressed download itself so a hostile feed link
# cannot exhaust disk space with an endless/huge response body.
MAX_DOWNLOAD_BYTES = 10 * 1024**3  # 10 GiB


def zip_filename(url: str) -> str:
    """Return the local filename for a feed ZIP URL (query/fragment stripped)."""
    return Path(urlsplit(url).path).name


def collect_feed_links(html: str, base_url: str = BASE_URL) -> list[str]:
    """Parse feed page HTML and return unique CVE 2.0 JSON ZIP URLs.

    Only HTTPS links on an allow-listed NVD host are returned; relative and
    protocol-relative URLs are resolved against the official base URL.
    """
    if not html or not html.strip():
        return []

    soup = BeautifulSoup(html, "html.parser")
    links: list[str] = []
    for link in soup.find_all("a", href=True):
        href_value = link["href"]
        if not isinstance(href_value, str):
            continue
        href = href_value.strip()
        if "nvdcve-2.0-" not in href or not href.endswith(".json.zip"):
            continue
        if href.startswith("//"):
            href = f"https:{href}"
        elif not href.startswith(("http://", "https://")):
            href = f"{base_url.rstrip('/')}/{href.lstrip('/')}"
        # Defense-in-depth: never follow plain HTTP or off-host mirrors.
        parts = urlsplit(href)
        if parts.scheme != "https" or parts.netloc.lower() not in ALLOWED_FEED_HOSTS:
            continue
        links.append(href)
    return sorted(set(links))


def extract_zip_safely(
    zip_path: Path,
    dest_dir: Path,
    max_uncompressed: int = MAX_UNCOMPRESSED_BYTES,
) -> bool:
    """
    Extract a ZIP if it contains at least one member, safely.

    Guards against:
    - Missing, empty, or corrupt archives
    - Path traversal (ZIP slip)
    - Zip bombs (total uncompressed size cap)

    Returns False when any check fails or extraction errors occur.
    """
    if not zip_path.is_file() or zip_path.stat().st_size == 0:
        return False
    try:
        with zipfile.ZipFile(zip_path, "r") as z:
            names = z.namelist()
            if not names:
                return False

            # Zip-bomb guard: refuse archives whose declared uncompressed
            # size exceeds the safety limit.
            total_uncompressed = sum(info.file_size for info in z.infolist())
            if total_uncompressed > max_uncompressed:
                print(
                    f"Warning: ZIP too large to extract safely "
                    f"({total_uncompressed} > {max_uncompressed} bytes): {zip_path.name}"
                )
                return False

            # Validate all paths before extraction to prevent ZIP slip.
            # Resolve dest_dir to an absolute path once, then check each member
            # entry's resolved path stays within the destination directory.
            dest_dir_abs = dest_dir.resolve()
            for name in names:
                member_path = (dest_dir_abs / name).resolve()
                try:
                    member_path.relative_to(dest_dir_abs)
                except ValueError:
                    print(f"Warning: ZIP contains path traversal attempt: {name}")
                    return False

            z.extractall(dest_dir)
        return True
    except zipfile.BadZipFile:
        return False
    except OSError:
        return False


def download_feed(
    url: str,
    zip_path: Path,
    headers: dict[str, str],
    max_download_bytes: int = MAX_DOWNLOAD_BYTES,
) -> bool:
    """Stream-download `url` to `zip_path` atomically. True on success.

    The file is written to a `.part` sibling and moved into place only after a
    complete download, so an interrupted run never leaves a truncated file
    under the final name. Downloads larger than `max_download_bytes` are
    aborted to blunt disk-exhaustion attacks.

    Raises OSError if the destination is unavailable (e.g., permission error).
    Catches requests.RequestException for download-level errors.
    """
    part_path = zip_path.with_name(zip_path.name + ".part")
    try:
        with requests.get(url, headers=headers, stream=True, timeout=REQUEST_TIMEOUT) as r:
            r.raise_for_status()
            total_written = 0
            with open(part_path, "wb") as f:
                for chunk in r.iter_content(chunk_size=DOWNLOAD_CHUNK_SIZE):
                    if not chunk:
                        continue
                    total_written += len(chunk)
                    if total_written > max_download_bytes:
                        print(
                            f"Failed! Error: download exceeds safety cap "
                            f"({max_download_bytes} bytes): {url}"
                        )
                        return False
                    f.write(chunk)
        os.replace(part_path, zip_path)
        return True
    except requests.RequestException as exc:
        print(f"Failed! Error: {exc}")
        return False
    except OSError as exc:
        print(f"Failed! Write error: {exc}")
        return False
    finally:
        part_path.unlink(missing_ok=True)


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
        response = requests.get(FEEDS_URL, headers=headers, timeout=REQUEST_TIMEOUT)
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
        zip_name = zip_filename(url)
        local_zip_path = TARGET_DIR / zip_name
        json_name = zip_name.removesuffix(".zip")
        local_json_path = TARGET_DIR / json_name

        # Always re-download "modified" and "recent" feeds for latest updates.
        # Skip yearly files if both ZIP and JSON exist.
        is_dynamic = bool(re.search(r"(modified|recent)$", zip_name))
        if not is_dynamic and local_zip_path.exists() and local_json_path.exists():
            print(f"✓ Skipping {zip_name} (historical file already exists)")
            success_count += 1
            continue

        print(f"↓ Downloading {zip_name}...", end=" ", flush=True)
        if not download_feed(url, local_zip_path, headers):
            continue

        if not extract_zip_safely(local_zip_path, TARGET_DIR):
            print("Failed! Error: empty, corrupt, or unsafe ZIP")
            continue

        print("Done.")
        success_count += 1

    print(f"\nSummary: {success_count}/{len(links)} feeds processed successfully.")
    print(f"Data directory: {TARGET_DIR.absolute()}")
    return success_count == len(links)


if __name__ == "__main__":
    import sys

    sys.exit(0 if download_and_extract_feeds() else 1)
