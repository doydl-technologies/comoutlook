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

"""Synthetic export tests; no real Outlook items are used."""
from datetime import datetime
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import Mock

from _offline import OfflineTest, readonly


class Attachment:
    def __init__(self, name, payload=b"synthetic", fail=False):
        self.FileName = name
        self.payload = payload
        self.fail = fail
        self.Size = len(payload)

    def SaveAsFile(self, path):
        if self.fail:
            raise OSError("Synthetic save failure")
        Path(path).write_bytes(self.payload)


class _MailItem:
    ReceivedTime = datetime(2026, 11, 18, 10, 20)

    def __init__(self, body="synthetic body", attachments=()):
        self.Body = body
        self.HTMLBody = "<p>" + body + "</p>"
        self.Attachments = list(attachments)
        self.Move = Mock(side_effect=AssertionError("Not a deletion test"))
        self.Delete = Mock(side_effect=AssertionError("Not a deletion test"))

    def SaveAs(self, Path, Type):
        from pathlib import Path as LocalPath
        LocalPath(Path).write_bytes(self.Body.encode("utf-8"))


class ExportTests(OfflineTest):
    def setUp(self):
        super().setUp()
        self.directory = Path(self.stack.enter_context(TemporaryDirectory()))

    def test_all_attachments_saved_before_container_is_cleared(self):
        values = readonly.olookFiltered([Attachment("a.txt", b"a"), Attachment("b.txt", b"b")])
        files = values.saveAttachment(str(self.directory))
        self.assertEqual([Path(p).read_bytes() for p in files], [b"a", b"b"])
        self.assertEqual(values, [])

    def test_tuple_attachments_and_unicode_name(self):
        values = readonly.olookFiltered([(_MailItem(), Attachment("café.txt")),
                                        (_MailItem(), Attachment("attachment"))])
        files = values.saveAttachment(str(self.directory))
        self.assertEqual(len(files), 2)
        self.assertEqual(Path(files[0]).name, "café.txt")
        self.assertEqual(Path(files[1]).suffix, ".dat")

    def test_attachment_failure_retains_input_for_inspection(self):
        items = [Attachment("a.txt"), Attachment("b.txt", fail=True), Attachment("c.txt")]
        values = readonly.olookFiltered(items)
        with self.assertRaisesRegex(Exception, "Synthetic save failure"):
            values.saveAttachment(str(self.directory))
        self.assertEqual(values, items)
        self.assertTrue((self.directory / "a.txt").is_file())
        self.assertFalse((self.directory / "c.txt").exists())

    def test_attachment_no_overwrite_adds_suffix(self):
        existing = self.directory / "a.txt"
        existing.write_bytes(b"original")
        values = readonly.olookFiltered([Attachment("a.txt", b"new")])
        files = values.saveAttachment(str(self.directory))
        self.assertEqual(existing.read_bytes(), b"original")
        self.assertEqual(Path(files[0]).name, "a_1.txt")
        self.assertEqual(Path(files[0]).read_bytes(), b"new")

    def test_attachment_explicit_override_remains_supported(self):
        path = self.directory / "a.txt"
        path.write_bytes(b"original")
        files = readonly.olookFiltered([Attachment("a.txt", b"new")]).saveAttachment(
            str(self.directory), override=True)
        self.assertEqual(files, [str(path)])
        self.assertEqual(path.read_bytes(), b"new")

    def test_all_bodies_saved_without_overwrite(self):
        values = readonly.olookFiltered([_MailItem("first"), _MailItem("second")])
        files = values.saveBody(str(self.directory))
        self.assertEqual([Path(p).read_text(encoding="utf-8") for p in files], ["first", "second"])
        self.assertNotEqual(files[0], files[1])
        self.assertEqual(values, [])

    def test_html_bodies_preserved(self):
        values = readonly.olookFiltered([_MailItem("café"), _MailItem("other")])
        files = values.saveBody(str(self.directory), html=True)
        self.assertEqual([Path(p).read_text(encoding="utf-8") for p in files],
                         ["<p>café</p>", "<p>other</p>"])
        self.assertTrue(all(Path(p).suffix == ".html" for p in files))

    def test_body_failure_does_not_clear_remaining_items(self):
        original = [_MailItem("first"), _MailItem("")]
        values = readonly.olookFiltered(original)
        with self.assertRaises(ValueError):
            values.saveBody(str(self.directory))
        self.assertEqual(values, original)
        self.assertEqual(len(list(self.directory.iterdir())), 1)

    def test_all_message_items_saved_and_existing_file_preserved(self):
        path = self.directory / "message.msg"
        path.write_bytes(b"original")
        values = readonly.olookFiltered([_MailItem("first"), _MailItem("second")])
        files = values.saveMessageItem(str(path), file_format="MSG")
        self.assertEqual([Path(p).read_bytes() for p in files], [b"first", b"second"])
        self.assertEqual(path.read_bytes(), b"original")
        self.assertEqual(values, [])

    def test_message_failure_retains_items(self):
        a, b = _MailItem(), _MailItem()
        b.SaveAs = Mock(side_effect=OSError("Synthetic"))
        values = readonly.olookFiltered([a, b])
        with self.assertRaisesRegex(Exception, "Synthetic"):
            values.saveMessageItem(str(self.directory), file_format="MSG")
        self.assertEqual(values, [a, b])
        self.assertEqual(len(list(self.directory.iterdir())), 1)
