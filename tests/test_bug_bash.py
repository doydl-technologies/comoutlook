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

"""Regressions from live Outlook and synthetic bug-bash checks."""
from datetime import datetime, timedelta, timezone
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
from unittest.mock import Mock

from _offline import OfflineTest, client, pywintypes, readonly
from test_exports import Attachment, _MailItem
from test_filters import Attachments


class BugBashTests(OfflineTest):
    def test_late_bound_mail_and_attachment_are_not_enumerated(self):
        class Dispatch:
            def __init__(self, kind):
                self.Class = kind

            def __iter__(self):
                raise TypeError("This object does not support enumeration")

        message, attachment = Dispatch(43), Dispatch(5)
        self.assertEqual(readonly.olookFiltered([message])._result_type, "mail")
        self.assertEqual(readonly.olookFiltered([(message, attachment)])._result_type, "attachment")

    def test_plain_text_with_terminal_angle_bracket_and_path_object(self):
        text = "The result is 2 <\nUnicode: café"
        with TemporaryDirectory() as folder:
            target = Path(folder) / "example.txt"
            exports = readonly.olookFiltered([_MailItem(text)]).saveBody(target)
            self.assertEqual(exports, [str(target)])
            self.assertEqual(target.read_text(encoding="utf-8"), text)

    def test_empty_batch_exports_are_noops(self):
        result = readonly.olookFiltered([])
        self.assertEqual(result.saveAttachment(), [])
        self.assertEqual(result.saveBody(), [])
        self.assertEqual(result.saveMessageItem("example.msg"), [])

    def test_apostrophes_are_escaped_in_all_text_restrictions(self):
        items = Mock()
        items.Restrict.return_value = []
        for name in ("subject_filter", "body_keywords", "categories_filter"):
            with self.subTest(name=name):
                readonly.collect(items, **{name: ["O'Brien", "Other"]})
                expression = items.Restrict.call_args.args[0]
                self.assertIn("O''Brien", expression)
                self.assertIn(" OR ", expression)

    def test_mixed_offsets_for_the_same_instant_yield_the_same_local_clock_time(self):
        items = Mock()
        start = datetime(2026, 7, 1, 12, tzinfo=timezone.utc)
        end = start.astimezone(timezone(timedelta(hours=-4)))
        readonly.restrict_messages_by_date(items, start=start, end=end)
        timestamp = start.astimezone().strftime("%m/%d/%Y %I:%M %p")
        items.Restrict.assert_called_once_with(
            f"[ReceivedTime] >= '{timestamp}' AND [ReceivedTime] <= '{timestamp}'"
        )

    def test_explicit_blank_date_and_blank_partial_sender_are_rejected(self):
        items = Mock()
        with self.assertRaises(ValueError):
            readonly.collect(items, start_date="")
        items.Restrict.assert_not_called()
        with self.assertRaises(ValueError):
            readonly.collect([], filter_by_addresses=True, sender_addresses="  ", partial_email_match=True)

    def test_sender_filter_is_independent_of_unresolved_recipients(self):
        sender = SimpleNamespace(Type="SMTP", Address="fixture@example.invalid")
        recipient = SimpleNamespace(Type=1, AddressEntry=None)
        msg = SimpleNamespace(Class=43, Sender=sender, Recipients=[recipient])
        self.assertEqual(readonly.collect([msg], filter_by_addresses=True,
                                          sender_addresses=sender.Address), [msg])
        self.assertEqual(readonly.collect([msg], filter_by_addresses=True,
                                          to_addresses=sender.Address), [])

    def test_each_collection_mode_stops_at_the_requested_result(self):
        message = SimpleNamespace(
            Class=43, EntryID=None, SenderName="Fixture",
            Sender=SimpleNamespace(Type="SMTP", Address="fixture@example.invalid"),
            Attachments=Attachments([Attachment("one.txt"), Attachment("two.txt")]),
        )

        def first_only():
            yield message
            raise AssertionError("Read past the requested result")

        cases = [
            ({}, [message]),
            ({"filter_by_addresses": True, "sender_addresses": message.Sender.Address}, [message]),
            ({"filter_by_names": True, "sender_name": "Fixture"}, [message]),
            ({"filter_attachments": True}, [(message, message.Attachments[0])]),
            ({"filter_attachments": True, "attachment_return_mode": "attachment"}, [message.Attachments[0]]),
            ({"filter_attachments": True, "attachment_return_mode": "mail"}, [message]),
        ]
        for arguments, expected in cases:
            with self.subTest(arguments=arguments):
                self.assertEqual(readonly.collect(first_only(), limit=1, **arguments), expected)

    def test_invalid_limits_are_rejected_and_zero_does_not_enumerate(self):
        for limit in (-1, True, 1.5):
            with self.subTest(limit=limit), self.assertRaises(ValueError):
                readonly.collect([], limit=limit)
        def unread():
            self.fail("A zero limit read a message")
            yield

        self.assertEqual(readonly.collect(unread(), limit=0), [])

    def test_default_inbox_uses_outlook_folder_identifier(self):
        reader = object.__new__(client.ReadClient)
        reader.parent_folder_path = None
        folder = SimpleNamespace(FolderPath=r"\\Mailbox\Posteingang")
        reader.mapi_namespace = SimpleNamespace(GetDefaultFolder=Mock(return_value=folder))
        reader._initialize_read_client()
        reader.mapi_namespace.GetDefaultFolder.assert_called_once_with(6)
        self.assertEqual(reader.target_folder, "Posteingang")
        self.assertIs(reader.target_folder_instance, folder)

    def test_mailbox_path_retains_punctuation(self):
        reader = object.__new__(client.ReadClient)
        expected = SimpleNamespace(Name="Inbox")
        reader.account_configurations = [{"Accounts": []}]
        reader.mapi_namespace = SimpleNamespace(
            Stores=[],
            Folders=[SimpleNamespace(Name="[Team] Mail", Folders=[expected])]
        )
        self.assertIs(reader._get_folder_from_path("[Team] Mail/Inbox"), expected)

    def test_calendar_requires_exact_mailbox_and_a_calendar_folder(self):
        calendar = object.__new__(client.CalendarClient)
        calendar.account_configurations = [{"Accounts": []}]
        exact = SimpleNamespace(DisplayName="Operations", StoreID="exact",
                                GetDefaultFolder=Mock(return_value=SimpleNamespace(DefaultItemType=1)))
        prefix = SimpleNamespace(DisplayName="Operations Shared", StoreID="prefix")
        bad_folder = SimpleNamespace(Name="Inbox", DefaultItemType=0)
        root = SimpleNamespace(Name="Operations", StoreID="exact", Folders=[bad_folder])
        exact.GetRootFolder = Mock(return_value=root)
        calendar.mapi_namespace = SimpleNamespace(Stores=[prefix, exact], Folders=[root])
        calendar.account_name = "Operations"
        self.assertTrue(calendar._initialize_calendar_client())
        exact.GetDefaultFolder.assert_called_once_with(9)
        calendar.account_name = "Missing"
        with self.assertRaises(FileNotFoundError):
            calendar._initialize_calendar_client()
        calendar.account_name = "Operations/Inbox"
        with self.assertRaisesRegex(ValueError, "not a calendar"):
            calendar._initialize_calendar_client()


class DeletionSafetyTests(OfflineTest):
    def fixture(self, day, error=None):
        msg = _MailItem()
        msg.ReceivedTime = datetime(2026, 7, day, 10)
        store = SimpleNamespace(GetDefaultFolder=Mock(return_value=object(), side_effect=error))
        msg.Parent = SimpleNamespace(Store=store)
        msg.Session = SimpleNamespace(GetDefaultFolder=Mock(return_value=object()))
        msg.Move = Mock()
        msg.Delete = Mock()
        return msg

    def test_explicit_bounds_cannot_override_collected_dates(self):
        msg = self.fixture(1)
        batch = readonly.olookFiltered([msg], start_date="2026-07-01", end_date="2026-07-01")
        with self.assertRaises(ValueError):
            batch.deleteMessageItem("2026-07-02", "2026-07-02")
        msg.Move.assert_not_called()

    def test_unavailable_own_deleted_items_never_uses_default_store(self):
        msg = self.fixture(1, pywintypes.com_error(-2147221233, "folder unavailable", None, None))
        batch = readonly.olookFiltered([msg])
        with self.assertRaisesRegex(RuntimeError, "no accessible Deleted Items"):
            batch.deleteMessageItem("2026-07-01", "2026-07-01")
        msg.Session.GetDefaultFolder.assert_not_called()
        msg.Move.assert_not_called()
        msg.Delete.assert_not_called()
        self.assertEqual(batch, [msg])

    def test_partial_failure_retains_failed_and_out_of_range_messages(self):
        failed, good, outside = self.fixture(1), self.fixture(1), self.fixture(2)
        failed.Move.side_effect = PermissionError("synthetic move denied")
        batch = readonly.olookFiltered([failed, good, outside])
        with self.assertRaisesRegex(RuntimeError, "1 succeeded"):
            batch.deleteMessageItem("2026-07-01", "2026-07-01")
        good.Move.assert_called_once_with(good.Parent.Store.GetDefaultFolder.return_value)
        outside.Move.assert_not_called()
        self.assertEqual(batch, [failed, outside])

    def test_direct_delete_requires_explicit_boolean_opt_in(self):
        msg = self.fixture(1, pywintypes.com_error(-2147221233, "folder unavailable", None, None))
        batch = readonly.olookFiltered([msg])
        with self.assertRaises(ValueError):
            batch.deleteMessageItem("2026-07-01", "2026-07-01", allow_hard_delete="false")
        msg.Delete.assert_not_called()
        batch.deleteMessageItem("2026-07-01", "2026-07-01", allow_hard_delete=True)
        msg.Delete.assert_called_once_with()
        self.assertEqual(batch, [])
