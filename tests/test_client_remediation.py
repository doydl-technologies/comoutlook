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

"""Regression controls for the three Outlook clients. No real COM dispatch."""
import copy
from types import SimpleNamespace as NS
from unittest.mock import Mock

from _offline import OfflineTest, client, ole32, winclient, readonly, pywintypes
from test_exports import _MailItem
from test_filters import Attachments


class ClientRemediation(OfflineTest):
    def setUp(self):
        super().setUp()
        self.cal = NS(Name="Calendar", EntryID="01", StoreID="AB", DefaultItemType=1)
        self.root = NS(Name="Owner", StoreID="ab", EntryID="02", Folders=[self.cal])
        self.cal.Parent = self.root
        self.store = NS(DisplayName="Owner", StoreID="AB", GetRootFolder=lambda: self.root,
                        GetDefaultFolder=Mock(return_value=self.cal))
        self.account = NS(DisplayName="Owner", SmtpAddress="a@example.test", DeliveryStore=self.store)
        self.accounts = NS(Count=1, Item=lambda i: self.account)
        self.ns = NS(Session=NS(Accounts=self.accounts, DefaultStore=self.store),
                     Folders=[self.root], Stores=[self.store])
        self.app = Mock()
        self.app.GetNamespace.return_value = self.ns
        winclient.gencache.EnsureDispatch.side_effect = None
        winclient.gencache.EnsureDispatch.return_value = self.app

    def test_path_consumed_once_and_no_inbox_probe(self):
        class Selector:
            calls = 0

            def __fspath__(self):
                self.calls += 1
                return "Owner/Calendar" if self.calls == 1 else "Wrong/Calendar"

        path = Selector()
        with client.CalendarClient(path) as c:
            self.assertIs(c.create, self.cal)
            self.assertEqual(path.calls, 1)
        self.store.GetDefaultFolder.assert_not_called()

    def test_ambiguous_and_stale_paths(self):
        with self.assertRaises(ValueError):
            client.CalendarClient("Owner//Calendar")
        self.cal.Parent = NS(EntryID="03")
        with self.assertRaises(ValueError):
            client.CalendarClient("Owner/Calendar")
        self.root.StoreID = None
        with self.assertRaises(ValueError):
            client.CalendarClient("Owner")

    def test_short_collection(self):
        class Short(list):
            Count = 2

        self.root.Folders = Short([self.cal])
        with self.assertRaises(RuntimeError):
            client.CalendarClient("Owner/Calendar")

    def test_ownership_is_not_transferable(self):
        with client.CalendarClient("Owner") as owner:
            for fn in (copy.copy, copy.deepcopy):
                with self.assertRaises(TypeError):
                    fn(owner)
            with self.assertRaises(RuntimeError):
                owner.__init__("Owner")
            self.assertIs(owner.create, self.cal)
        owner.release()
        ole32.CoUninitialize.assert_called_once()

    def test_invalid_selector_precedes_activation(self):
        for cls, bad in [(client.ComposeClient, False), (client.ReadClient, []),
                         (client.CalendarClient, b"bad")]:
            with self.assertRaises((RuntimeError, TypeError)):
                cls(bad)
        winclient.gencache.EnsureDispatch.assert_not_called()

    def test_preserve_creation_failure(self):
        cause = RuntimeError("draft unavailable")
        self.app.CreateItem.side_effect = cause
        with self.assertRaises(RuntimeError) as raised:
            client.ComposeClient("a@example.test")
        self.assertIs(raised.exception.__cause__, cause)

    def test_account_replacement(self):
        self.accounts.Item = Mock(side_effect=[self.account, NS(DisplayName="Other")])
        with self.assertRaises(RuntimeError):
            client.ComposeClient("Owner")
        self.app.CreateItem.assert_not_called()

    def test_zero_count_is_a_mail_query(self):
        mail = _MailItem()
        mail.Attachments = Attachments()
        self.assertEqual(list(readonly.collect([mail], filter_attachments=True,
                         attachment_return_mode="mail", max_attachments=0)), [mail])
        self.assertFalse(list(readonly.collect([mail], filter_attachments=True,
                         attachment_return_mode="mail", max_attachments=0, attachment_extension="pdf")))

    def test_recipient_failure_and_unicode_fallback(self):
        class Recipient:
            Type = 1

            @property
            def AddressEntry(self):
                raise pywintypes.com_error("disconnected")

        r = Recipient()
        mail = NS(Recipients=[r])
        with self.assertRaises(RuntimeError):
            readonly._get_recipient_emails(mail, 1)
        r.PropertyAccessor = NS(GetProperty=lambda tag: "user@example.test" if tag.endswith("001F") else None)
        self.assertEqual(readonly._get_recipient_emails(mail, 1), "user@example.test")

    def test_invalid_offset_minutes(self):
        for offset in ("+0260", "-05:75"):
            with self.assertRaises(ValueError):
                client.range_boundary("2026-05-12 10:00" + offset)

    def test_null_filter_rejected_before_outlook(self):
        for key in ("subject_filter", "body_keywords", "categories_filter"):
            items = Mock()
            with self.assertRaises(ValueError):
                readonly.collect(items, **{key: ["valid", "bad\x00term"]})
            items.Restrict.assert_not_called()

    def test_invalid_criteria_never_sort(self):
        for kw in (dict(filter_by_names=True, sender_name=" "),
                   dict(filter_by_addresses=True, sender_addresses=[""]),
                   dict(filter_attachments=True, attachment_return_mode=[]),
                   dict(message_class="Invalid"), dict(importance_level=4)):
            items = Mock()
            with self.assertRaises(ValueError):
                readonly.collect(items, sort_field="Subject", sort_order="asc", **kw)
            items.Sort.assert_not_called()

    def test_malformed_clock_requires_real_fallback(self):
        from datetime import datetime, timezone
        instant = datetime(2026, 11, 18, 15, tzinfo=timezone.utc)
        wall = instant.astimezone().replace(tzinfo=None)
        for stamp in ("", "  ", False):
            item = NS(ReceivedTime=stamp, PropertyAccessor=NS(GetProperty=lambda _: instant))
            self.assertTrue(readonly.DateWindow(wall, wall).matches(item))
            item.PropertyAccessor = None
            with self.assertRaises(RuntimeError):
                readonly.DateWindow(wall, wall).matches(item)

    def test_truncated_attachment_collection(self):
        class Short(list):
            Count = 2
        mail = _MailItem()
        mail.Attachments = Short([object()])
        for mode in ("attachment", "both", "mail"):
            with self.assertRaises(RuntimeError):
                readonly.collect([mail], filter_attachments=True, attachment_return_mode=mode,
                                 min_attachments=2, limit=1)

    def test_invalid_projection_values(self):
        for mode in ([], {}, set(), None, True):
            with self.assertRaises(ValueError):
                readonly.collect([], filter_attachments=True, attachment_return_mode=mode)

    def test_historical_bounds_preserve_refinement(self):
        from datetime import datetime
        old = NS(ReceivedTime=datetime(1601, 1, 1))
        new = NS(ReceivedTime=datetime(2020, 1, 1))
        self.assertEqual(list(readonly.restrict_messages_by_date(
            [old, new], start=datetime(1601, 1, 2))), [new])
        self.assertEqual(list(readonly.restrict_messages_by_date(
            [old, new], end=datetime(1601, 1, 2))), [old])

    def test_draft_sender_must_survive_assignment(self):
        for wrong in (None, NS(SmtpAddress="wrong@example.test")):
            self.app.CreateItem.return_value.SendUsingAccount = wrong
            with self.assertRaises(RuntimeError):
                client.ComposeClient("Owner")
        self.app.CreateItem.return_value.SendUsingAccount = NS(SmtpAddress="A@example.test")
        with client.ComposeClient("Owner") as c:
            self.assertIs(c.account_instance, self.account)

    def test_malformed_sender_path(self):
        for selector in ("Owner//UK", "Owner/UK@example.test", r"Owner\/Drafts"):
            with self.assertRaises(RuntimeError):
                client.ComposeClient(selector)
        self.app.CreateItem.assert_not_called()

    def test_parameterized_mime(self):
        mail = _MailItem()
        part = NS(PropertyAccessor=NS(GetProperty=lambda _: "text/plain; charset=UTF-8"))
        mail.Attachments = Attachments([part])
        for query, count in [("TEXT/plain", 1), ("text/plain; charset=utf-8", 1),
                             ("text/plain; charset=ascii", 0), ("text/html", 0)]:
            actual = readonly.collect([mail], filter_attachments=True, attachment_mime_type=query)
            self.assertEqual(len(actual), count)

    def test_non_delivery_report(self):
        items = Mock()
        readonly.restrict_messages_by_messageClass(items, "REPORT.IPM.Note.NDR")
        items.Restrict.assert_called_once_with("[MessageClass] = 'REPORT.IPM.Note.NDR'")
        with self.assertRaises(ValueError):
            readonly.restrict_messages_by_messageClass(items, "REPORT.IPM.Note.Unknown")

    def test_verified_duplicate_folders(self):
        self.ns.Folders.append(copy.copy(self.root))
        self.root.Folders.append(copy.copy(self.cal))
        with client.CalendarClient("Owner/Calendar") as c:
            self.assertIs(c.create, self.cal)
        self.root.Folders[-1].EntryID = "02"
        with self.assertRaises(ValueError):
            client.CalendarClient("Owner/Calendar")

    def test_unique_calendar_root_alias(self):
        self.root.Name = "Alias"
        with client.CalendarClient("Alias") as c:
            self.assertIs(c.create, self.cal)
        self.root.StoreID = "FF"
        with self.assertRaises(ValueError):
            client.CalendarClient("Alias")

    def test_unmatched_exit_preserves_valid_context(self):
        c = client.CalendarClient("Owner")
        with self.assertRaises(RuntimeError):
            c.__exit__(None, None, None)
        self.assertEqual(c._context_depth, 0)
        with c:
            with c:
                self.assertIs(c.create, self.cal)
            self.assertTrue(c._com_initialized)
        c.__exit__(None, None, None)
        ole32.CoUninitialize.assert_called_once()

    def test_conflicting_store_wrappers_in_both_orders(self):
        other = copy.copy(self.store)
        root = copy.copy(self.root)
        other.GetRootFolder = lambda: root
        for order in ([other, self.store], [self.store, other]):
            self.ns.Stores = order
            for root.StoreID, root.EntryID in (("FF", "02"), ("AB", "03")):
                for selector in ("Owner", "Owner/Calendar"):
                    with self.assertRaises(ValueError):
                        client.CalendarClient(selector)
            root.StoreID, root.EntryID = "AB", "02"
            with client.CalendarClient("Owner") as c:
                self.assertIs(c.create, self.cal)

    def test_abandonment_warns_without_finalizer_cleanup(self):
        import gc
        import warnings
        with warnings.catch_warnings(record=True) as caught:
            warnings.simplefilter("always", ResourceWarning)
            c = client.CalendarClient("Owner")
            del c
            gc.collect()
        self.assertEqual(sum("Unreleased CalendarClient" in str(w.message) for w in caught), 1)
        ole32.CoUninitialize.assert_not_called()

    def test_released_client_does_not_warn(self):
        import gc
        import warnings
        with warnings.catch_warnings(record=True) as caught:
            warnings.simplefilter("always", ResourceWarning)
            with client.CalendarClient("Owner") as c:
                self.assertIs(c.create, self.cal)
            del c
            gc.collect()
        self.assertFalse(any("Unreleased CalendarClient" in str(w.message) for w in caught))
        ole32.CoUninitialize.assert_called_once()
