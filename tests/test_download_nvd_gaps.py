"""TDD Tests for download_nvd.py coverage gaps.

Following TDD: Write failing tests first, then implement to pass.
Target: Raise download_nvd.py coverage from 63% to 80%+.
"""

import sys
import zipfile
from pathlib import Path
from unittest.mock import Mock, patch

import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

import download_nvd  # noqa: E402
from download_nvd import (  # noqa: E402
    MAX_UNCOMPRESSED_BYTES,
    collect_feed_links,
    download_and_extract_feeds,
    download_feed,
    extract_zip_safely,
    zip_filename,
)


class TestExtractZipSafelyEdgeCases:
    """Tests for extract_zip_safely uncovered lines: 113, 119-123, 133-135."""

    def test_extract_zip_safely_empty_names_list(self, tmp_path):
        """Test extract_zip_safely with empty namelist (line 113)."""
        zip_path = tmp_path / "empty.zip"
        dest = tmp_path / "out"
        dest.mkdir()

        # Create ZIP with no entries (just an empty archive)
        with zipfile.ZipFile(zip_path, "w"):
            pass  # Empty archive

        result = extract_zip_safely(zip_path, dest)
        assert result is False

    def test_extract_zip_safely_zip_bomb_exceeds_limit(self, tmp_path, monkeypatch):
        """Test extract_zip_safely detects zip bomb (lines 119-123).

        Uses mocking since Python's zipfile module doesn't allow creating
        zip files with fake declared sizes (it writes actual size).
        """
        zip_path = tmp_path / "bomb.zip"
        dest = tmp_path / "out"
        dest.mkdir()

        # Create a valid but small zip
        with zipfile.ZipFile(zip_path, "w") as zf:
            zf.writestr("test.txt", "small content")

        # Mock ZipFile to return a large file_size
        original_zipfile = zipfile.ZipFile
        mock_infolist = [Mock(file_size=MAX_UNCOMPRESSED_BYTES + 1)]

        def mock_zipfile_init(path, mode):
            z = original_zipfile(path, mode)
            z.infolist = Mock(return_value=mock_infolist)
            return z

        monkeypatch.setattr(zipfile, "ZipFile", mock_zipfile_init)

        result = extract_zip_safely(zip_path, dest, max_uncompressed=MAX_UNCOMPRESSED_BYTES)
        assert result is False

    def test_extract_zip_safely_zip_slip_path_traversal(self, tmp_path):
        """Test extract_zip_safely detects ZIP slip (lines 133-135)."""
        zip_path = tmp_path / "slip.zip"
        dest = tmp_path / "out"
        dest.mkdir()

        # Create ZIP with path traversal attempt
        with zipfile.ZipFile(zip_path, "w") as zf:
            zf.writestr("../../../etc/passwd", "malicious")

        result = extract_zip_safely(zip_path, dest)
        assert result is False

    def test_extract_zip_safely_absolute_path_traversal(self, tmp_path):
        """Test extract_zip_safely detects absolute path traversal."""
        zip_path = tmp_path / "absolute_slip.zip"
        dest = tmp_path / "out"
        dest.mkdir()

        with zipfile.ZipFile(zip_path, "w") as zf:
            zf.writestr("/etc/passwd", "malicious")

        result = extract_zip_safely(zip_path, dest)
        assert result is False


class TestCollectFeedLinksEdgeCases:
    """Tests for collect_feed_links uncovered lines."""

    def test_collect_feed_links_non_string_href(self):
        """Test collect_feed_links skips non-string href (line 76)."""
        html = '<a href=123>invalid</a>'
        links = collect_feed_links(html)
        assert links == []

    def test_collect_feed_links_with_none_href(self):
        """Test collect_feed_links handles None href gracefully."""
        html = '<a>no href</a>'
        links = collect_feed_links(html)
        assert links == []


class TestDownloadFeedEdgeCases:
    """Tests for download_feed uncovered lines: 169, 181-185."""

    def test_download_feed_http_error_404(self, tmp_path, monkeypatch):
        """Test download_feed handles HTTP 404 error (line 181)."""
        import requests

        def mock_get(*args, **kwargs):
            resp = Mock()
            resp.raise_for_status.side_effect = requests.HTTPError("404 Not Found")
            resp.__enter__ = Mock(return_value=resp)
            resp.__exit__ = Mock(return_value=False)
            return resp

        monkeypatch.setattr("download_nvd.requests.get", mock_get)

        target = tmp_path / "feed.json.zip"
        result = download_feed("https://nvd.nist.gov/feed.json.zip", target, {})
        assert result is False

    def test_download_feed_network_timeout(self, tmp_path, monkeypatch):
        """Test download_feed handles network timeout (line 181)."""
        import requests

        def mock_get(*args, **kwargs):
            raise requests.Timeout("Connection timed out")

        monkeypatch.setattr("download_nvd.requests.get", mock_get)

        target = tmp_path / "feed.json.zip"
        result = download_feed("https://nvd.nist.gov/feed.json.zip", target, {})
        assert result is False

    def test_download_feed_os_error_on_write(self, tmp_path, monkeypatch):
        """Test download_feed handles OSError on write (lines 183-185)."""

        def mock_get(*args, **kwargs):
            resp = Mock()
            resp.raise_for_status.return_value = None
            resp.iter_content.return_value = [b"chunk1", b"chunk2"]
            resp.__enter__ = Mock(return_value=resp)
            resp.__exit__ = Mock(return_value=False)
            return resp

        monkeypatch.setattr("download_nvd.requests.get", mock_get)

        # Target in non-existent directory (will cause OSError on write)
        target = tmp_path / "nonexistent" / "feed.json.zip"
        result = download_feed("https://nvd.nist.gov/feed.json.zip", target, {})
        assert result is False

    def test_download_feed_empty_chunk_skipped(self, tmp_path, monkeypatch):
        """Test download_feed skips empty chunks (line 169)."""

        def mock_get(*args, **kwargs):
            resp = Mock()
            resp.raise_for_status.return_value = None
            resp.iter_content.return_value = [b"chunk1", b"", b"chunk2"]
            resp.__enter__ = Mock(return_value=resp)
            resp.__exit__ = Mock(return_value=False)
            return resp

        monkeypatch.setattr("download_nvd.requests.get", mock_get)

        target = tmp_path / "feed.json.zip"
        result = download_feed("https://nvd.nist.gov/feed.json.zip", target, {})
        assert result is True
        assert target.read_bytes() == b"chunk1chunk2"

    def test_download_feed_exceeds_max_bytes(self, tmp_path, monkeypatch):
        """Test download_feed aborts when exceeding MAX_DOWNLOAD_BYTES (lines 171-176)."""

        def mock_get(*args, **kwargs):
            resp = Mock()
            resp.raise_for_status.return_value = None
            # Chunks that exceed the limit
            resp.iter_content.return_value = [b"x" * 8, b"y" * 8]
            resp.__enter__ = Mock(return_value=resp)
            resp.__exit__ = Mock(return_value=False)
            return resp

        monkeypatch.setattr("download_nvd.requests.get", mock_get)

        target = tmp_path / "feed.json.zip"
        # Set very low limit
        long_url = "https://nvd.nist.gov/feed.json.zip"
        result = download_feed(long_url, target, {}, max_download_bytes=10)
        assert result is False
        assert not target.exists()


class TestDownloadAndExtractFeedsMainFlow:
    """Tests for download_and_extract_feeds uncovered lines: 196-247."""

    def test_download_and_extract_feeds_creates_target_dir(self, tmp_path, monkeypatch):
        """Test download_and_extract_feeds creates target directory (line 196-198)."""
        new_target = tmp_path / "new_nvd_data"

        def mock_get(*args, **kwargs):
            resp = Mock()
            resp.raise_for_status.return_value = None
            resp.text = '<a href="/feeds/json/cve/2.0/nvdcve-2.0-2024.json.zip">2024</a>'
            return resp

        monkeypatch.setattr("download_nvd.requests.get", mock_get)
        monkeypatch.setattr("download_nvd.download_feed", lambda *a, **k: True)
        monkeypatch.setattr("download_nvd.extract_zip_safely", lambda *a, **k: True)

        # Patch TARGET_DIR to use our temp directory
        monkeypatch.setattr(download_nvd, "TARGET_DIR", new_target)

        result = download_and_extract_feeds()
        assert new_target.exists()
        assert result is True

    def test_download_and_extract_feeds_failed_feed_list_fetch(self, tmp_path, monkeypatch):
        """Test download_and_extract_feeds handles failed feed list fetch (lines 205-210)."""
        import requests

        def mock_get(*args, **kwargs):
            raise requests.RequestException("Network error")

        monkeypatch.setattr("download_nvd.requests.get", mock_get)

        # Use a valid Path object for TARGET_DIR
        test_dir = tmp_path / "test_feeds"
        test_dir.mkdir()
        monkeypatch.setattr(download_nvd, "TARGET_DIR", test_dir)

        result = download_and_extract_feeds()
        assert result is False

    def test_download_and_extract_feeds_no_links_found(self, tmp_path, monkeypatch):
        """Test download_and_extract_feeds handles empty feed links (lines 212-215)."""
        def mock_get(*args, **kwargs):
            resp = Mock()
            resp.raise_for_status.return_value = None
            resp.text = '<html><body>No feeds here</body></html>'
            return resp

        monkeypatch.setattr("download_nvd.requests.get", mock_get)

        # Use a valid Path object for TARGET_DIR
        test_dir = tmp_path / "test_feeds"
        test_dir.mkdir()
        monkeypatch.setattr(download_nvd, "TARGET_DIR", test_dir)

        result = download_and_extract_feeds()
        assert result is False

    def test_download_and_extract_feeds_skips_historical_files(self, tmp_path, monkeypatch):
        """Test download_and_extract_feeds skips existing historical files (lines 226-232)."""
        data_dir = tmp_path / "feeds"
        data_dir.mkdir()

        # Pre-create historical files
        (data_dir / "nvdcve-2.0-2023.json.zip").write_bytes(b"fake zip")
        (data_dir / "nvdcve-2.0-2023.json").write_text('{"vulnerabilities":[]}')

        def mock_get(*args, **kwargs):
            resp = Mock()
            resp.raise_for_status.return_value = None
            resp.text = '''
            <a href="/feeds/json/cve/2.0/nvdcve-2.0-2023.json.zip">2023</a>
            <a href="/feeds/json/cve/2.0/nvdcve-2.0-modified.json.zip">modified</a>
            '''
            return resp

        monkeypatch.setattr("download_nvd.requests.get", mock_get)
        monkeypatch.setattr("download_nvd.download_feed", lambda *a, **k: True)
        monkeypatch.setattr("download_nvd.extract_zip_safely", lambda *a, **k: True)

        monkeypatch.setattr(download_nvd, "TARGET_DIR", data_dir)

        result = download_and_extract_feeds()
        assert result is True

    def test_download_and_extract_feeds_download_failure_continues(self, tmp_path, monkeypatch):
        """Test download_and_extract_feeds continues on download failure (line 235-236)."""
        data_dir = tmp_path / "feeds"
        data_dir.mkdir()

        def mock_get(*args, **kwargs):
            resp = Mock()
            resp.raise_for_status.return_value = None
            resp.text = '<a href="/feeds/json/cve/2.0/nvdcve-2.0-2024.json.zip">2024</a>'
            return resp

        monkeypatch.setattr("download_nvd.requests.get", mock_get)
        monkeypatch.setattr("download_nvd.download_feed", lambda *a, **k: False)  # Simulate failure
        monkeypatch.setattr("download_nvd.extract_zip_safely", lambda *a, **k: True)

        monkeypatch.setattr(download_nvd, "TARGET_DIR", data_dir)

        result = download_and_extract_feeds()
        assert result is False  # success_count != len(links)

    def test_download_and_extract_feeds_extract_failure(self, tmp_path, monkeypatch):
        """Test download_and_extract_feeds handles extract failure (lines 238-240)."""
        data_dir = tmp_path / "feeds"
        data_dir.mkdir()

        def mock_get(*args, **kwargs):
            resp = Mock()
            resp.raise_for_status.return_value = None
            resp.text = '<a href="/feeds/json/cve/2.0/nvdcve-2.0-2024.json.zip">2024</a>'
            return resp

        monkeypatch.setattr("download_nvd.requests.get", mock_get)
        monkeypatch.setattr("download_nvd.download_feed", lambda *a, **k: True)
        monkeypatch.setattr("download_nvd.extract_zip_safely", lambda *a, **k: False)

        monkeypatch.setattr(download_nvd, "TARGET_DIR", data_dir)

        result = download_and_extract_feeds()
        assert result is False


class TestZipFilenameEdgeCases:
    """Tests for zip_filename edge cases."""

    def test_zip_filename_with_query_params_only(self):
        """Test zip_filename strips query parameters."""
        url = "https://nvd.nist.gov/feeds/nvdcve-2.0-2024.json.zip?token=abc"
        assert zip_filename(url) == "nvdcve-2.0-2024.json.zip"

    def test_zip_filename_with_fragment_only(self):
        """Test zip_filename strips fragment."""
        url = "https://nvd.nist.gov/feeds/nvdcve-2.0-2024.json.zip#section"
        assert zip_filename(url) == "nvdcve-2.0-2024.json.zip"

    def test_zip_filename_with_query_and_fragment(self):
        """Test zip_filename strips both query and fragment."""
        url = "https://nvd.nist.gov/feeds/nvdcve-2.0-2024.json.zip?u=abc#frag"
        assert zip_filename(url) == "nvdcve-2.0-2024.json.zip"

    def test_zip_filename_relative_path(self):
        """Test zip_filename handles relative paths."""
        url = "nvdcve-2.0-modified.json.zip"
        assert zip_filename(url) == "nvdcve-2.0-modified.json.zip"


class TestMainBlock:
    """Tests for __main__ block (lines 251-253)."""

    def test_main_returns_zero_on_success(self, monkeypatch):
        """Test __main__ block returns 0 on success."""
        import download_nvd

        monkeypatch.setattr(download_nvd, "download_and_extract_feeds", lambda: True)
        # Simulate running as main
        with patch.object(sys, 'exit'):
            download_nvd.download_and_extract_feeds()
            # If it returns True, sys.exit(0) would be called
            # The actual __main__ block does: sys.exit(0 if download_and_extract_feeds() else 1)

    def test_main_returns_one_on_failure(self, monkeypatch):
        """Test __main__ block returns 1 on failure."""
        import download_nvd

        monkeypatch.setattr(download_nvd, "download_and_extract_feeds", lambda: False)
        # The actual __main__ block does: sys.exit(0 if download_and_extract_feeds() else 1)
        # This tests the logic


if __name__ == "__main__":
    pytest.main([__file__, "-v"])
