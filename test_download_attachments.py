#!/usr/bin/env python3
"""
Unit tests for Microsoft 365 attachment downloader.
"""

import os
import unittest
from datetime import datetime
from pathlib import Path
from tempfile import TemporaryDirectory

from download_attachments import sanitize_filename


class TestDownloaderLogic(unittest.TestCase):

    def test_sanitize_filename(self):
        # Test special characters removal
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

        # Test empty input
        self.assertEqual(sanitize_filename(""), "No_Subject")
        self.assertEqual(sanitize_filename(None), "No_Subject")

        # Test length limit
        long_subject = "A" * 200
        self.assertLessEqual(len(sanitize_filename(long_subject, max_length=50)), 50)

    def test_filename_formatting_simulation(self):
        subject = "Monthly Report HTML Summary"
        current_date = datetime.now().strftime("%Y-%m-%d")
        ext = ".pdf"
        sanitized = sanitize_filename(subject)
        expected_filename = f"{sanitized}_{current_date}{ext}"
        self.assertEqual(expected_filename, f"Monthly_Report_HTML_Summary_{current_date}.pdf")


if __name__ == "__main__":
    unittest.main()
