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

"""F-008 through F-015. Exercise the public paths without connecting to Outlook."""
from datetime import datetime, timedelta, timezone
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
from unittest.mock import Mock, patch

from _offline import OfflineTest, client, readonly
from comoutlook._core import dates as _dates
from test_exports import Attachment, _MailItem
from test_filters import Attachments


class ClockChangeTests(OfflineTest):
    def setUp(self):
        super().setUp()
        self.first = datetime(2026, 11, 1, 5, 30, tzinfo=timezone.utc)
        self.second = self.first + timedelta(hours=1)
        self.minute = timedelta(minutes=1)

        # Simulate Eastern time independently of the machine running the suite.
        def local(value):
            if value.tzinfo is None:
                return value
            utc = value.astimezone(timezone.utc)
            offset = 4 if utc.hour < 6 else 5
            return utc.replace(tzinfo=None) - timedelta(hours=offset)

        self.stack.enter_context(patch.object(_dates, "local_wall_time", local))
        self.stack.enter_context(patch.object(_dates, "_offset_changes",
                                              side_effect=lambda t: t is not None))
        self.items = Mock()
        self.early, self.late = [
            SimpleNamespace(Class=43, ReceivedTime=local(t), Move=Mock(), Delete=Mock(),
                            Parent=SimpleNamespace(Store=Mock()),
                            PropertyAccessor=SimpleNamespace(GetProperty=Mock(return_value=t)))
            for t in (self.first, self.second)
        ]
        self.items.Restrict.return_value = [self.late, self.early]

    def test_repeated_clock_refined_before_limit_and_deletion(self):
        start, end = self.first - self.minute, self.first + self.minute
        self.assertEqual(readonly.collect(self.items, start_date=start, end_date=end, limit=1),
                         [self.early])
        query = self.items.Restrict.call_args.args[0]
        self.assertIn("11/01/2026 12:00 AM", query)
        self.assertIn("11/02/2026 12:00 AM", query)
        self.assertEqual(readonly.collect(self.items, start_date=self.second), [self.late])
        self.assertEqual(readonly.collect(self.items, end_date=self.first), [self.early])
        batch = readonly.olookFiltered([self.early, self.late], start_date=start, end_date=end)
        batch.deleteMessageItem()
        self.early.Move.assert_called_once()
        self.late.Move.assert_not_called()
        self.assertEqual(batch, [self.late])

    def test_order_by_instant_even_when_clocks_go_backwards(self):
        start, end = self.first + 15 * self.minute, self.second - 15 * self.minute
        batch = readonly.olookFiltered([self.early, self.late])
        with self.assertRaises(ValueError):
            batch.deleteMessageItem(end, start)
        with self.assertRaises(ValueError):
            readonly.collect(self.items, start_date=end, end_date=start)
        self.items.Restrict.assert_not_called()
        self.assertEqual(readonly.collect(self.items, start_date=start, end_date=end), [])
        batch.deleteMessageItem(start.isoformat(), end.isoformat())
        for msg in batch:
            msg.Move.assert_not_called()
        self.assertEqual(len(batch), 2)

    def test_unknown_instant_cannot_trigger_a_move_or_direct_delete(self):
        del self.early.PropertyAccessor
        batch = readonly.olookFiltered([self.early])
        with self.assertRaisesRegex(RuntimeError, "Cannot verify ReceivedTime"):
            batch.deleteMessageItem(self.first, self.first, allow_hard_delete=True)
        self.early.Move.assert_not_called()
        self.early.Delete.assert_not_called()
        self.assertEqual(batch, [self.early])


class InboxTests(OfflineTest):
    def test_report_uses_mapi_time_for_precise_bounds(self):
        stamp = datetime(2026, 12, 10, 12, 0, 3, 500000, tzinfo=timezone.utc)
        get = Mock(return_value=stamp)
        report = SimpleNamespace(Class=46, PropertyAccessor=SimpleNamespace(GetProperty=get))
        items = Mock()
        items.Restrict.return_value = [report]
        for field, tag in (("ReceivedTime", "0x0E060040"), ("CreationTime", "0x30070040"),
                           ("LastModificationTime", "0x30080040")):
            self.assertEqual(readonly.collect(items, date_field=field, start_date=stamp,
                                              end_date=stamp), [report])
            get.assert_called_with("http://schemas.microsoft.com/mapi/proptag/" + tag)
            self.assertEqual(readonly.collect(items, date_field=field,
                                              start_date=stamp + timedelta(microseconds=1)), [])

    def test_filter_groups_require_a_criterion(self):
        for flag in ("filter_by_addresses", "filter_by_names"):
            for limit in (None, 0):
                with self.subTest(flag=flag, limit=limit), self.assertRaises(ValueError):
                    readonly.collect([], **{flag: True}, limit=limit)
        for helper in (readonly.filter_messages_by_addresses, readonly.filter_messages_by_name):
            with self.assertRaises(ValueError):
                helper([])

    def test_reject_non_boolean_switches(self):
        for flag in ("filter_by_addresses", "filter_by_names", "partial_email_match",
                     "partial_name_match", "is_read", "has_attachments", "filter_attachments",
                     "attachment_partial_name_match"):
            for value in ("false", 0, 1):
                items = Mock()
                with self.subTest(flag=flag, value=value), self.assertRaises(ValueError):
                    readonly.collect(items, **{flag: value})
                items.Restrict.assert_not_called()

    def test_attachment_criteria_require_nonblank_strings(self):
        for key in ("attachment_file_name", "attachment_extension", "attachment_mime_type"):
            for value in ("", "  ", False, 12):
                with self.subTest(key=key, value=value), self.assertRaises(ValueError):
                    readonly.collect([], filter_attachments=True, attachment_partial_name_match=True,
                                     **{key: value})

    def test_mail_mode_skips_report_before_limit(self):
        attachment = Attachment("fixture.txt")
        report = SimpleNamespace(Class=46, Attachments=Attachments([attachment]))
        mail = SimpleNamespace(Class=43, Attachments=Attachments([attachment]))
        for mode, expected in (("mail", mail), ("attachment", attachment),
                               ("both", (report, attachment))):
            self.assertEqual(readonly.collect([report, mail], filter_attachments=True,
                                              attachment_return_mode=mode, limit=1), [expected])


class BatchExportTests(OfflineTest):
    def setUp(self):
        super().setUp()
        self.folder = Path(self.stack.enter_context(TemporaryDirectory()))
        self.dest = self.folder / "sample.txt"
        self.dest.write_bytes(b"original")

    def test_duplicate_attachment_names_preserve_both_and_existing_suffix(self):
        other = self.folder / "sample_1.txt"
        other.write_bytes(b"keep")
        batch = readonly.olookFiltered([Attachment("sample.txt", b"a"),
                                        Attachment("sample.txt", b"b")])
        paths = batch.saveAttachment(self.folder, override=True)
        self.assertEqual([Path(p).read_bytes() for p in paths], [b"a", b"b"])
        self.assertEqual(other.read_bytes(), b"keep")
        self.assertEqual(self.dest.read_bytes(), b"a")

    def test_multiple_bodies_with_one_explicit_destination(self):
        batch = readonly.olookFiltered([_MailItem("first"), _MailItem("second")])
        paths = batch.saveBody(self.dest, override=True)
        self.assertEqual([Path(p).read_text() for p in paths], ["first", "second"])

    def test_invalid_export_flags_leave_inputs_and_files_alone(self):
        bodies = readonly.olookFiltered([_MailItem()])
        files = readonly.olookFiltered([Attachment("sample.txt")])
        with self.assertRaises(ValueError):
            bodies.saveBody(self.dest, override="false")
        with self.assertRaises(ValueError):
            bodies.saveBody(self.dest, html=1)
        with self.assertRaises(ValueError):
            files.saveAttachment(self.folder, override="false")
        self.assertEqual(self.dest.read_bytes(), b"original")
        self.assertEqual((len(bodies), len(files)), (1, 1))


class SenderTests(OfflineTest):
    def test_smtp_precedes_display_and_ambiguity_stops_creation(self):
        owner = object.__new__(client.ComposeClient)
        owner.outlook_app = Mock()
        owner.default_outlook_account_obj = object()
        owner.account_name = "target@example.invalid"
        first = dict(MailboxName=owner.account_name, MailboxEmail="other@example.invalid",
                     MailboxObject=object())
        second = dict(MailboxName="Target", MailboxEmail=owner.account_name, MailboxObject=object())
        self.assertIs(owner._locate_account(None), owner.default_outlook_account_obj)
        for order in ([first, second], [second, first]):
            owner.resolvable_mailboxes = [{"Accounts": order}]
            self.assertIs(owner._locate_account(owner.account_name.upper() + "/Inbox"),
                          second["MailboxObject"])
            self.assertIs(owner._locate_account("Target"), second["MailboxObject"])
        for field in ("MailboxName", "MailboxEmail"):
            duplicate = dict(first, **{field: second[field]})
            owner.resolvable_mailboxes = [{"Accounts": [duplicate, second]}]
            owner.account_name = second[field]
            with self.assertRaisesRegex(ValueError, "Ambiguous"):
                owner._locate_account(owner.account_name)
            self.assertFalse(owner._initialize_compose_client())
            owner.outlook_app.CreateItem.assert_not_called()
