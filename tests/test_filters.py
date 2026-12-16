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

"""Empty attachment filters never fall back to the source messages."""
from types import SimpleNamespace
from unittest.mock import patch

from _offline import OfflineTest, collection, readonly
from test_exports import Attachment, _MailItem


class Attachments(list):
    @property
    def Count(self):
        return len(self)


class FilterTests(OfflineTest):
    def message(self):
        value = _MailItem(attachments=[Attachment("present.pdf")])
        value.Attachments = Attachments(value.Attachments)
        value.EntryID = "fixture-id"
        return value

    def test_zero_match_all_modes_and_limits(self):
        for mode in ("mail", "attachment", "both"):
            for limit in (None, 0, 1):
                with self.subTest(mode=mode, limit=limit):
                    result = readonly.collect([self.message()], filter_attachments=True,
                                              attachment_file_name="absent.pdf",
                                              attachment_return_mode=mode, limit=limit)
                    self.assertEqual(result, [])

    def test_positive_attachment_return_shapes(self):
        msg = self.message()
        for mode, expected in (("mail", [msg]), ("attachment", [msg.Attachments[0]]),
                               ("both", [(msg, msg.Attachments[0])])):
            with self.subTest(mode=mode):
                self.assertEqual(readonly.collect(
                    [msg], filter_attachments=True, attachment_file_name="present.pdf",
                    attachment_return_mode=mode), expected)

    def test_matching_result_limit_is_respected(self):
        msg = self.message()
        msg.Attachments.append(Attachment("another.pdf"))
        self.assertEqual(len(readonly.collect(
            [msg], filter_attachments=True, attachment_return_mode="attachment", limit=1)), 1)

    def test_no_attachment_filter_preserves_messages(self):
        msg = self.message()
        self.assertEqual(readonly.collect([msg]), [msg])

    def test_read_client_wraps_empty_result_and_retains_owner(self):
        from _offline import client
        owner = object.__new__(client.ReadClient)
        owner.target_folder_instance = SimpleNamespace(Items=[self.message()])
        with patch.object(collection, "filter_attachments_in_messages", return_value=[]):
            result = owner.collect(filter_attachments=True)
        self.assertEqual(result, [])
        self.assertIs(result.owner, owner)
