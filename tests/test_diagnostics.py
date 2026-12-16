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

"""No real Outlook calls in these tests."""
from unittest.mock import patch, MagicMock
from _offline import OfflineTest, client
from comoutlook import diagnostics as d
from comoutlook import exceptions as errors


class DiagnosticsTests(OfflineTest):
    def test_unsupported_platforms(self):
        for platform in ("darwin", "linux"):
            with patch.object(d.sys, "platform", platform):
                self.assertIn("OutlookPlatformError", d._probe(False).errors[0])

    def test_broken_dll(self):
        cause = OSError("private-path")
        with patch.object(d.importlib, "import_module", side_effect=cause):
            with self.assertRaises(errors.OutlookDependencyError) as ctx:
                d.check_dependencies()
        self.assertIs(ctx.exception.__cause__, cause)
        self.assertNotIn("private-path", str(ctx.exception))

    def test_missing_dateutil(self):
        with patch.object(d.importlib, "import_module", side_effect=[1, 2, 3, ImportError()]):
            with self.assertRaisesRegex(errors.OutlookDependencyError, "python-dateutil"):
                d.check_dependencies()

    def test_class_registration(self):
        for code in (-2147221164, 0x800401F3):
            self.assertIsInstance(errors.activation_error(MagicMock(hresult=code), 3),
                                  errors.OutlookCompatibilityError)

    def test_timeout_hresult(self):
        self.assertIsInstance(errors.activation_error(MagicMock(hresult=0x800705B4), 3),
                              errors.OutlookTimeoutError)

    def test_disconnected_is_not_missing(self):
        self.assertIsInstance(errors.activation_error(MagicMock(hresult=-2147023174), 3),
                              errors.OutlookConnectionError)

    def test_passive_never_dispatches(self):
        with patch.object(d, "_registered", return_value=True), patch.object(d, "_active") as active:
            result = d._probe(True)
            active.assert_not_called()
            self.assertFalse(result.ready)
            self.assertFalse(result.errors)

    def test_registry_denied(self):
        with patch.object(d, "_registered", side_effect=PermissionError()):
            self.assertTrue(d._probe(True).warnings)

    def test_invalid_limits(self):
        for value in (0, -1, True, "30", float("nan"), float("inf"), 3601):
            with self.assertRaises(ValueError):
                d.diagnose(timeout=value)
        with self.assertRaises(TypeError):
            d.diagnose(passive=1)

    def test_worker_timeout(self):
        with patch.object(d.subprocess, "run", side_effect=d.subprocess.TimeoutExpired("cmd", 1)):
            self.assertIn("OutlookTimeoutError", d.diagnose().errors[0])

    def test_worker_failure(self):
        with patch.object(d.subprocess, "run", side_effect=OSError("private")):
            self.assertNotIn("private", d.diagnose().errors[0])

    def test_empty_profile(self):
        with patch.object(client, "OutlookClientBase") as ctor:
            ctor.return_value.__enter__.return_value.account_configurations = [{"Accounts": []}]
            with self.assertRaises(errors.OutlookProfileError):
                d._active(d.DiagnosticResult())

    def test_calendar_independent_of_inbox(self):
        with patch.object(client, "OutlookClientBase") as ctor:
            instance = ctor.return_value.__enter__.return_value
            instance.account_configurations = [{"Accounts": [object()]}]
            instance.mapi_namespace.GetDefaultFolder.side_effect = [OSError("private"), object()]
            result = d.DiagnosticResult()
            d._active(result)
            self.assertIn("Inbox", result.errors[0])
            self.assertNotIn("private", result.errors[0])
            self.assertEqual(result.checks["Calendar"], "available")
