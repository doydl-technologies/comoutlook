# -*- coding: utf-8 -*-
#
# DOYDL's Microsoft Outlook COM Automation Toolkit — comoutlook
#
# The `comoutlook` package provides reusable Python clients for automating
# Microsoft Outlook through the Windows Component Object Model (COM).
# It supports mailbox access, message retrieval and filtering, email
# composition, attachment processing, and calendar operations.
#
# The library provides specialized clients for reading messages, composing
# emails, and interacting with calendar items. It abstracts common Outlook
# COM operations behind a structured Python interface, simplifying
# integration into automation scripts, applications, and data workflows.
#
# Operations depend on a compatible Windows environment, an installed and
# configured Microsoft Outlook desktop application, and the permissions
# available to the active Outlook profile. Installing the package does not
# grant access to mailboxes, calendars, or other protected resources.
#
# Microsoft, Microsoft Outlook, and Windows are trademarks of Microsoft
# Corporation. This project is independently developed and is not an
# official Microsoft product. No affiliation, sponsorship, or endorsement
# by Microsoft is implied. Third-party trademarks and assets remain
# subject to their respective terms and notices.
#
# Copyright (c) 2024-2026 DOYDL Technologies.
#
# SPDX-License-Identifier: MIT
#
# Permission is hereby granted, free of charge, to any person obtaining a copy
# of this software and associated documentation files (the "Software"), to deal
# in the Software without restriction, including without limitation the rights
# to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
# copies of the Software, and to permit persons to whom the Software is
# furnished to do so, subject to the following conditions:
#
# The above copyright notice and this permission notice shall be included in all
# copies or substantial portions of the Software.
#
# THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
# IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
# FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
# AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
# LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
# OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
# SOFTWARE.
#

"""Verify metadata/build safety without executing real setup install hooks."""
import ast
from email import message_from_bytes
import os
from pathlib import Path
import runpy
from unittest.mock import patch
from zipfile import ZipFile
import tarfile

from _offline import OfflineTest


ROOT = Path(__file__).resolve().parents[1]


class PackagingTests(OfflineTest):
    def test_setup_declares_portable_dependencies_without_custom_hooks(self):
        import subprocess
        with patch("setuptools.setup") as setup, patch.object(subprocess, "run") as run, \
                patch.object(subprocess, "check_call") as check:
            previous = Path.cwd()
            try:
                os.chdir(ROOT)
                runpy.run_path(str(ROOT / "setup.py"), run_name="__main__")
            finally:
                os.chdir(previous)
        metadata = setup.call_args.kwargs
        self.assertNotIn("cmdclass", metadata)
        self.assertEqual(metadata["python_requires"], ">=3.12")
        self.assertIn('pywin32; sys_platform == "win32"', metadata["install_requires"])
        self.assertIn("python-dateutil>=2.8.2,<3", metadata["install_requires"])
        self.assertIn("comoutlook", metadata["packages"])
        self.assertFalse(any(name.startswith("comoutlook.__archive__") for name in metadata["packages"]))
        run.assert_not_called()
        check.assert_not_called()

    def test_all_repository_python_including_archived_notes_parses(self):
        for file in ROOT.rglob("*.py"):
            if file.parts and not any(part in ("build", ".venv", "venv") for part in file.parts):
                with self.subTest(file=file.relative_to(ROOT)):
                    ast.parse(file.read_text(encoding="utf-8-sig"), filename=str(file))

    def test_distributions_have_dependency_metadata_and_no_archive(self):
        directory = os.environ.get("COMOUTLOOK_DISTRIBUTION_DIR")
        if not directory:
            self.skipTest("Set COMOUTLOOK_DISTRIBUTION_DIR to validate built artifacts")
        directory = Path(directory)
        wheel, = directory.glob("*.whl")
        sdist, = directory.glob("*.tar.gz")
        with ZipFile(wheel) as archive:
            names = archive.namelist()
            self.assertFalse(any("/__archive__/" in name for name in names))
            metadata, = [name for name in names if name.endswith(".dist-info/METADATA")]
            msg = message_from_bytes(archive.read(metadata))
            self.assertEqual(msg["Requires-Python"], ">=3.12")
            self.assertIn('pywin32; sys_platform == "win32"', msg.get_all("Requires-Dist"))
            self.assertIn("python-dateutil<3,>=2.8.2", msg.get_all("Requires-Dist"))
            self.assertIn("comoutlook/_core/dates.py", names)
            self.assertIsNone(archive.testzip())
        with tarfile.open(sdist, "r:gz") as archive:
            names = archive.getnames()
            metadata, = [name for name in names if name.endswith("/PKG-INFO") and name.count("/") == 1]
            with archive.extractfile(metadata) as stream:
                msg = message_from_bytes(stream.read())
            self.assertEqual(msg["Requires-Python"], ">=3.12")
            self.assertFalse(any("/__archive__/" in name for name in names))
            self.assertTrue(any(name.endswith("/tests/test_lifecycle.py") for name in names))

    def test_public_clients_share_implementations(self):
        import comoutlook
        from comoutlook import client, clients
        for name in ("ReadClient", "ComposeClient", "CalendarClient"):
            self.assertIs(getattr(comoutlook, name), getattr(client, name))
            self.assertIs(getattr(comoutlook, name), getattr(clients, name))
        self.assertTrue(callable(comoutlook.diagnose))
