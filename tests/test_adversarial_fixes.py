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

"""Offline checks for the F-016 through F-041 remediation."""
from datetime import datetime
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace as NS
from unittest.mock import Mock, patch

from _offline import connection, exports, OfflineTest, client, pywintypes, readonly as r
from test_exports import Attachment, _MailItem
from test_filters import Attachments


class RoutingTests(OfflineTest):
    def test_partial_accounts_are_never_published(self):
        owner = object.__new__(client.ComposeClient)
        first = NS(DisplayName="b@example.test", SmtpAddress="a@example.test")
        accounts = NS(Count=3, Item=Mock(side_effect=[first, OSError(), object()]))
        owner.mapi_namespace = NS(Session=NS(Accounts=accounts))
        with self.assertRaisesRegex(RuntimeError, "incomplete"):
            owner._list_account_configurations(False)

    def test_both_clients_reject_a_conflicting_root(self):
        store = NS(StoreID="B", GetRootFolder=Mock())
        account = dict(MailboxName="B", MailboxEmail="b@example.test",
                       MailboxObject=NS(DeliveryStore=store))
        for cls in (client.ReadClient, client.CalendarClient):
            owner = object.__new__(cls)
            owner.account_configurations = [dict(Accounts=[account])]
            owner.mapi_namespace = NS(Stores=[], Folders=[NS(Name="b@example.test", StoreID="A")])
            with self.assertRaises(ValueError):
                owner._get_mailbox_root("b@example.test")
        store.GetRootFolder.assert_not_called()

    def test_default_is_not_selected_by_nonstring_values(self):
        owner = object.__new__(client.ComposeClient)
        owner.default_outlook_account_obj = object()
        for value in (False, 0, [], (), {}, b"", True, 123):
            with self.assertRaises(TypeError):
                owner._locate_account(value)

    def test_release_resets_reader_state(self):
        owner = object.__new__(client.ReadClient)
        owner._com_initialized = owner.initialized = True
        owner._com_thread_id = connection.threading.get_ident()
        owner.target_folder_instance = object()
        owner.release()
        self.assertFalse(owner.initialized)
        self.assertNotIn("collect", dir(owner))


class BatchTests(OfflineTest):
    def setUp(self):
        super().setUp()
        self.root = Path(self.stack.enter_context(TemporaryDirectory()))

    def test_interrupted_batch_prunes_every_successful_alias(self):
        one, two = _MailItem(), _MailItem()
        for item in (one, two):
            item.Parent = NS(Store=NS(GetDefaultFolder=Mock()))
            item.Move = Mock()
        two.Move.side_effect = KeyboardInterrupt
        batch = r.olookFiltered([one, two, one])
        with self.assertRaises(KeyboardInterrupt):
            batch.deleteMessageItem("2026-11-18", "2026-11-18")
        self.assertEqual(batch, [two])
        two.Move.side_effect = None
        batch.deleteMessageItem("2026-11-18", "2026-11-18")
        one.Move.assert_called_once()

    def test_unrecognized_timezone_stops_before_move(self):
        item = _MailItem()
        with self.assertRaises(ValueError):
            r.olookFiltered([item]).deleteMessageItem("2026-11-18 00:00 XYZ", "2026-11-19")
        item.Move.assert_not_called()

    def test_failed_encoding_or_replacement_preserves_previous_body(self):
        dest = self.root / "old.txt"
        dest.write_bytes(b"keep")
        for body in ("\ud800", "replacement"):
            batch = r.olookFiltered([_MailItem(body)])
            with patch.object(exports.os, "replace", side_effect=PermissionError()), self.assertRaises(Exception):
                batch.saveBody(dest, override=True)
            self.assertEqual(dest.read_bytes(), b"keep")
            self.assertEqual(list(self.root.iterdir()), [dest])
            self.assertEqual(len(batch), 1)

    def test_preserve_original_urls_and_anchor_text(self):
        body = '<a href="https://ct.sendgrid.net/wf/open?abc">Invoice 123</a>'
        for html in (False, True):
            item = _MailItem(body)
            paths = r.olookFiltered([item]).saveBody(self.root, html=html)
            self.assertIsInstance(paths, list)
            self.assertEqual(Path(paths[0]).read_text(), item.HTMLBody if html else body)

    def test_reject_non_mail_and_boolean_formats_before_save(self):
        item = _MailItem()
        item.SaveAs = Mock()
        for fmt in (True, False, "VCard", "olVCal", "ICal", 6, 7, 8):
            with self.assertRaises(ValueError):
                r.olookFiltered([item]).saveMessageItem(self.root, fmt)
        item.SaveAs.assert_not_called()

    def test_html_suffix_reserved_for_html(self):
        for fmt, ext in (("HTML", ".htm"), ("TXT", ".txt"), ("MSG", ".msg")):
            paths = r.olookFiltered([_MailItem()]).saveMessageItem(self.root / "item.htm", fmt)
            self.assertEqual(Path(paths[0]).suffix, ext)

    def test_missing_and_sanitized_filenames_remain_in_directory(self):
        dest = self.root / "nested"
        batch = r.olookFiltered([(_MailItem(), Attachment(name)) for name in (None, "***", ".", "..")])
        paths = batch.saveAttachment(dest)
        self.assertEqual(len(set(paths)), 4)
        for path in paths:
            self.assertEqual(Path(path).parent, dest)
            self.assertTrue(Path(path).is_file())


class SelectionTests(OfflineTest):
    def test_exchange_fallback_on_empty_or_unavailable_primary_address(self):
        for error in (None, pywintypes.com_error("offline")):
            entry = NS(Type="EX", GetExchangeUser=Mock(side_effect=error,
                       return_value=NS(PrimarySmtpAddress=" ")),
                       PropertyAccessor=NS(GetProperty=Mock(return_value="user@example.test")))
            item = NS(Class=43, Sender=entry, Recipients=[NS(Type=1, AddressEntry=entry)])
            self.assertEqual(r.collect([item], filter_by_addresses=True,
                                       sender_addresses="user@example.test",
                                       to_addresses="user@example.test"), [item])

    def test_missing_sender_and_international_recipient(self):
        address = "用户@例子.测试"
        item = NS(Class=43, SenderEmailType="SMTP", SenderEmailAddress="me@example.test",
                  Recipients=[NS(Type=1, Address=address)])
        self.assertEqual(r.collect([item], filter_by_addresses=True, to_addresses=address,
                                   sender_addresses="me@example.test"), [item])

    def test_only_current_mail_name_is_read(self):
        class Item:
            Class = 43
            ReceivedByName = "Me"

            @property
            def SenderName(self):
                raise pywintypes.com_error("unavailable")

        mail = Item()
        report = NS(Class=46, SenderName="Someone", ReceivedByName="Me")
        self.assertEqual(r.collect([report, mail], filter_by_names=True,
                                   received_by_name="me", limit=1), [mail])

    def test_attachment_identity_and_unused_size(self):
        class Part:
            FileName = "a.txt"

            @property
            def Size(self):
                raise pywintypes.com_error("unavailable")

        first, alias, other = [NS(Class=43, EntryID="same", Parent=NS(StoreID=key),
                                  Attachments=Attachments([Part()])) for key in ("a", "a", "b")]
        self.assertEqual(r.filter_attachments_in_messages([first, alias, other],
                         return_mode="mail"), [first, other])

    def test_numbers_and_field_selectors_fail_before_provider_calls(self):
        items = Mock()
        for options in (dict(sort_field=1, sort_order="asc"), dict(message_class=False),
                        dict(importance_level=3), dict(importance_level=True),
                        dict(importance_level="1")):
            with self.assertRaises(ValueError):
                r.collect(items, **options)
        items.Restrict.assert_not_called()
        items.Sort.assert_not_called()
        for name in ("limit", "min_size", "max_size", "min_attachments", "max_attachments"):
            for val in (True, -1, 0.1, float("nan")):
                with self.assertRaises(ValueError):
                    r.filter_attachments_in_messages([], **{name: val})
        with self.assertRaises(ValueError):
            r.filter_attachments_in_messages([], min_size=2, max_size=1)

    def test_zero_limit_validates_filters_without_reading_items(self):
        def forbidden():
            raise AssertionError("zero limit enumerated the folder")
            yield

        for options in (dict(filter_by_names=True, sender_name=" "),
                        dict(filter_by_addresses=True, to_addresses=[])):
            with self.assertRaises(ValueError):
                r.collect(forbidden(), limit=0, **options)
