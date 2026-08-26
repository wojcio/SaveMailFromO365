#!/usr/bin/env python3
"""
Unit tests for Microsoft 365 attachment downloader and SecretManager.
"""

import os
import unittest
from unittest.mock import MagicMock
from datetime import datetime

from download_attachments import sanitize_filename
from config import SecretManager


class TestDownloaderLogic(unittest.TestCase):

    def test_sanitize_filename(self):
        dirty = "Re: Invoice / Details <2026> & *Test*? | File:"
        clean = sanitize_filename(dirty)
        self.assertNotIn("/", clean)
        self.assertNotIn("\\", clean)
        self.assertNotIn(":", clean)
        self.assertNotIn("*", clean)
        self.assertNotIn("?", clean)
        self.assertNotIn("<", clean)
        self.assertNotIn(">", clean)
        self.assertNotIn("|", clean)

        self.assertEqual(sanitize_filename(""), "No_Subject")
        self.assertEqual(sanitize_filename(None), "No_Subject")

        long_subject = "A" * 200
        self.assertLessEqual(len(sanitize_filename(long_subject, max_length=50)), 50)

    def test_filename_formatting_simulation(self):
        subject = "Monthly Report HTML Summary"
        current_date = datetime.now().strftime("%Y-%m-%d")
        ext = ".pdf"
        sanitized = sanitize_filename(subject)
        expected_filename = f"{sanitized}_{current_date}{ext}"
        self.assertEqual(expected_filename, f"Monthly_Report_HTML_Summary_{current_date}.pdf")


class TestSecretManager(unittest.TestCase):

    def test_local_env_fallback(self):
        mgr = SecretManager()
        os.environ["TEST_LOCAL_KEY"] = "local_value_123"
        val = mgr.get("TEST_LOCAL_KEY")
        self.assertEqual(val, "local_value_123")

    def test_key_vault_mock(self):
        mgr = SecretManager()
        mock_client = MagicMock()
        mock_secret = MagicMock()
        mock_secret.value = "secret_from_azure_kv"
        mock_client.get_secret.return_value = mock_secret
        mgr.client = mock_client

        val = mgr.get("AZURE_CLIENT_ID")
        self.assertEqual(val, "secret_from_azure_kv")
        # Verify it attempted to look up hyphenated key
        mock_client.get_secret.assert_called_with("AZURE-CLIENT-ID")


if __name__ == "__main__":
    unittest.main()
