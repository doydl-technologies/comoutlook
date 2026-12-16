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

"""Regressions for F-057 through F-067 and the MIME audit contract."""
from datetime import timedelta
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace as NS
from unittest.mock import Mock, patch

from _offline import OfflineTest, client, ole32, pywintypes, readonly as r, winclient
from test_exports import Attachment, _MailItem
from test_filters import Attachments


def message():
    item = _MailItem()
    item.Class = 43
    item.EntryID = "test"
    item.Parent = NS(StoreID="A", Store=NS(GetDefaultFolder=Mock(return_value="bin")))
    item.Move, item.Delete = Mock(), Mock()
    item.Attachments = Attachments([Attachment("notapdf"), Attachment("real.pdf")])
    return item


class ReviewTests(OfflineTest):
    def test_oversized_limit(self):
        item = message()
        for limit in (2**63, 10**50):
            self.assertEqual(r.collect([item], limit=limit), [item])
            self.assertEqual(len(r.collect([item], filter_attachments=True, limit=limit)), 2)

    def test_uncertain_folder_lookup_retains_item_even_with_consent(self):
        for error in (pywintypes.com_error("offline"), AttributeError(), PermissionError()):
            item = message()
            item.Parent.Store.GetDefaultFolder.side_effect = error
            batch = r.olookFiltered([item])
            day = item.ReceivedTime.date()
            with self.assertRaises(RuntimeError):
                batch.deleteMessageItem(day, day, allow_hard_delete=True)
            item.Delete.assert_not_called()
            item.Move.assert_not_called()
            self.assertEqual(batch, [item])

    def test_collected_field_survives_deletion_and_retry(self):
        for field in ("CreationTime", "LastModificationTime"):
            item = message()
            clock = item.ReceivedTime
            setattr(item, field, clock)
            item.ReceivedTime -= timedelta(days=1)
            reader = object.__new__(client.ReadClient)
            items = NS(Restrict=Mock(return_value=[item]))
            reader.target_folder_instance = NS(Items=items)
            batch = reader.collect(date_field="[" + field.lower() + "]", start_date=clock, end_date=clock)
            self.assertEqual(len(batch), 1)
            self.assertIn("[" + field + "]", items.Restrict.call_args[0][0])
            item.Move.side_effect = PermissionError()
            with self.assertRaises(RuntimeError):
                batch.deleteMessageItem()
            self.assertEqual(batch, [item])
            item.Move.side_effect = None
            batch.deleteMessageItem()
            self.assertEqual(batch, [])
            self.assertEqual(item.Move.call_count, 2)

    def test_silent_provider_preserves_batch_and_previous_bytes(self):
        with TemporaryDirectory() as directory:
            root = Path(directory)
            original = root / "existing.txt"
            original.write_bytes(b"original")
            for item in (Attachment(original.name), Attachment("new.txt"), message()):
                item.SaveAs = item.SaveAsFile = Mock()
                batch = r.olookFiltered([item])
                with self.assertRaisesRegex(Exception, "without saving"):
                    if isinstance(item, Attachment):
                        batch.saveAttachment(root, override=True)
                    else:
                        batch.saveMessageItem(root, "MSG")
                self.assertEqual(list(root.iterdir()), [original])
                self.assertEqual(original.read_bytes(), b"original")
                self.assertEqual(batch, [item])
            empty = Attachment(original.name, b"")
            r.olookFiltered([empty]).saveAttachment(root, override=True)
            self.assertEqual(original.read_bytes(), b"")

    def test_mixed_exports_stop_before_writing(self):
        with TemporaryDirectory() as directory:
            root = Path(directory)
            for kind in (46, 53, 26):
                other = NS(Class=kind, Body="report", SaveAs=Mock())
                for operation in ("saveMessageItem", "saveBody"):
                    for items in ([message(), other], [other, message()]):
                        batch = r.olookFiltered(items)
                        with self.assertRaises(AttributeError):
                            getattr(batch, operation)(root)
                        self.assertEqual(batch, items)
                        other.SaveAs.assert_not_called()
                        self.assertFalse(list(root.iterdir()))

    def test_extension_requires_dot_boundary(self):
        for ext in ("pdf", ".pdf", "PDF", " .PDF "):
            item = message()
            self.assertEqual(r.collect([item], filter_attachments=True, attachment_extension=ext,
                                       attachment_return_mode="attachment"), [item.Attachments[1]])

    def test_unresolved_sender_surfaces_failure_after_fallback(self):
        class Unreadable:
            Class = 43

            @property
            def Sender(self):
                raise pywintypes.com_error("offline")

        item = Unreadable()
        criteria = dict(filter_by_addresses=True, sender_addresses="sender@example.test")
        with self.assertRaisesRegex(RuntimeError, "sender"):
            r.collect([item], **criteria)
        item.SenderEmailType = "SMTP"
        item.SenderEmailAddress = criteria["sender_addresses"]
        self.assertEqual(r.collect([item], **criteria), [item])
        self.assertEqual(r.collect([NS(Class=43)], **criteria), [])

    def test_mime_missing_and_failed_lookup_matrix(self):
        for i in range(12):
            item = message()
            lookup = Mock(side_effect=pywintypes.com_error(-2147221233, "missing", None, None))
            item.Attachments[0].PropertyAccessor = NS(GetProperty=lookup)
            item.Attachments[1].PropertyAccessor = NS(GetProperty=lambda tag: "text/html")
            options = dict(filter_attachments=True, limit=1 + i // 3,
                           attachment_mime_type="text/plain" if i % 2 else "text/html",
                           attachment_return_mode=("attachment", "both", "mail")[i % 3])
            self.assertEqual(len(r.collect([item], **options)), int(i % 2 == 0))
            lookup.side_effect = pywintypes.com_error("unavailable")
            with self.assertRaises(pywintypes.com_error):
                r.collect([item], **options)


class ClientReviewTests(OfflineTest):
    clients = ((client.ReadClient, "email_items"), (client.CalendarClient, "create"),
               (client.ComposeClient, "compose"))

    def setUp(self):
        super().setUp()
        store = NS(StoreID="A")
        self.accounts = [NS(DisplayName=k, SmtpAddress=k + "@example.test", DeliveryStore=store)
                         for k in ("a", "b")]
        accounts = NS(Count=1, Item=lambda i: self.accounts[i - 1])
        inbox = NS(FolderPath="A/Inbox", Items=[message()])
        calendar = NS(DefaultItemType=1)
        self.ns = NS(Session=NS(Accounts=accounts, DefaultStore=store),
                     GetDefaultFolder={6: inbox, 9: calendar}.__getitem__)
        self.app = Mock()
        self.app.GetNamespace.return_value = self.ns
        draft = self.app.CreateItem.return_value
        draft._oleobj_.Invoke.side_effect = lambda *args: setattr(draft, "SendUsingAccount", args[-1])
        winclient.gencache.EnsureDispatch.side_effect = None
        winclient.gencache.EnsureDispatch.return_value = self.app
        self.stack.enter_context(patch.object(client.OutlookClientBase, "_list_account_configurations",
                                             side_effect=self.config))

    def config(self, **kwargs):
        return [dict(Stores=[], Accounts=[
            dict(MailboxObject=a, MailboxName=a.DisplayName, MailboxEmail=a.SmtpAddress)
            for a in self.accounts[:self.ns.Session.Accounts.Count]])]

    def test_nested_context_keeps_outer_client_usable(self):
        for i, (cls, prop) in enumerate(self.clients):
            with cls() as owner:
                with self.assertRaises(ValueError):
                    with owner as inner:
                        self.assertIs(inner, owner)
                        raise ValueError("inner")
                self.assertTrue(owner._com_initialized)
                self.assertIsNotNone(getattr(owner, prop))
                self.assertEqual(ole32.CoUninitialize.call_count, i)
            self.assertEqual(ole32.CoUninitialize.call_count, i + 1)

    def test_shared_store_rejects_implicit_sender_only(self):
        self.ns.Session.Accounts.Count = 2
        for _ in range(2):
            self.app.CreateItem.reset_mock()
            with self.assertRaises((ValueError, RuntimeError)):
                client.ComposeClient()
            self.app.CreateItem.assert_not_called()
            for account in self.accounts:
                with client.ComposeClient(account.SmtpAddress) as owner:
                    self.assertIs(owner.account_instance, account)
            with client.ReadClient() as reader:
                self.assertIsNotNone(reader.email_items)
            self.accounts.reverse()

    def test_reentry_after_release(self):
        for cls, _ in self.clients:
            owner = cls()
            owner.release()
            with self.assertRaisesRegex(RuntimeError, "released"):
                with owner:
                    pass
            owner.release()

    def test_properties_reject_released_clients(self):
        for cls, prop in self.clients:
            owner = cls()
            owner.release()
            with self.assertRaisesRegex(RuntimeError, "released"):
                getattr(owner, prop)
