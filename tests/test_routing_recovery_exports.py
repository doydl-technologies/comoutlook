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

"""Regressions for the second Outlook routing and recovery audit (F-042 to F-056)."""
from contextlib import redirect_stdout
from datetime import datetime
from io import BytesIO, TextIOWrapper
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace as NS
from unittest.mock import Mock, patch

from _offline import exports, OfflineTest, client, pywintypes, readonly as r
from comoutlook._core import dates as _dates
from test_exports import Attachment, _MailItem
from test_filters import Attachments


class SelectorTests(OfflineTest):
    def test_exact_selector_before_path(self):
        owner = object.__new__(client.ComposeClient)
        a = dict(MailboxName="Support", MailboxEmail="a@example.test", MailboxObject="A")
        b = dict(MailboxName="Support/EU", MailboxEmail="support/eu@example.test", MailboxObject="B")
        for order in ([a, b], [b, a]):
            owner.resolvable_mailboxes = [dict(Accounts=order)]
            for selector in ("Support/EU", "SUPPORT/eu@example.test"):
                self.assertEqual(owner._locate_account(selector), "B")
            self.assertEqual(owner._locate_account("Support/Inbox"), "A")

    def test_unavailable_store_cannot_fall_through(self):
        for cls in (client.ReadClient, client.CalendarClient):
            owner = object.__new__(cls)
            name = "x@example.test"
            account = dict(MailboxName="X", MailboxEmail=name, MailboxObject=NS(DeliveryStore=None))
            owner.account_configurations = [dict(Accounts=[account])]
            owner.mapi_namespace = NS(Stores=[NS(DisplayName=name, StoreID="A")],
                                      Folders=[NS(Name=name, StoreID="A")])
            for lookup in (owner._resolve_mailbox_store, owner._get_mailbox_root):
                with self.assertRaises(ValueError):
                    lookup(name)

    def test_blank_calendar_segments(self):
        owner = object.__new__(client.CalendarClient)
        for selector in (" ", "\t/Calendar", "Inbox/  "):
            with self.assertRaises(ValueError):
                owner._parse_calendar_path(selector)

    def test_only_text_paths(self):
        for convert in (object.__new__(client.CalendarClient)._parse_calendar_path,
                        object.__new__(client.ReadClient)._to_nt_path):
            for arg in (False, 123, {}, b"x"):
                with self.assertRaises(TypeError):
                    convert(arg)
            self.assertTrue(convert(Path("Account")))

    def test_child_ambiguity(self):
        root = NS(Folders=[NS(Name="Sub"), NS(Name="SUB")])
        for cls, method in ((client.CalendarClient, "_get_calendar_folder_from_path"),
                            (client.ReadClient, "_get_folder_from_path")):
            owner = object.__new__(cls)
            owner._get_mailbox_root = Mock(return_value=root)
            with self.assertRaises(ValueError):
                getattr(owner, method)("Box/Sub")


class WindowTests(OfflineTest):
    @staticmethod
    def mail(store="A"):
        item = _MailItem()
        item.EntryID = "shared"
        item.Parent = NS(StoreID=store, Store=NS(StoreID=store, GetDefaultFolder=Mock()))
        item.Move, item.Delete = Mock(), Mock()
        return item

    def test_stale_alias_does_not_replay(self):
        for hard in (True, False):
            for reverse in (True, False):
                stale, good = self.mail(), self.mail()
                stale.ReceivedTime = None
                if hard:
                    good.Parent.Store.GetDefaultFolder.return_value = None
                batch = r.olookFiltered([good, stale] if reverse else [stale, good])
                day = good.ReceivedTime.date()
                batch.deleteMessageItem(day, day, allow_hard_delete=hard)
                stale.ReceivedTime = good.ReceivedTime
                batch.deleteMessageItem(day, day, allow_hard_delete=hard)
                self.assertFalse(batch)
                self.assertEqual((good.Move.call_count, good.Delete.call_count), (int(not hard), int(hard)))
                stale.Move.assert_not_called()
                stale.Delete.assert_not_called()

    def test_unverified_identities_retained_even_with_consent(self):
        for key in (None, "", "  "):
            items = [self.mail(key), self.mail(key)]
            batch = r.olookFiltered(items)
            day = items[0].ReceivedTime.date()
            with self.assertRaisesRegex(RuntimeError, "2 item"):
                batch.deleteMessageItem(day, day, allow_hard_delete=True)
            self.assertEqual(batch, items)
            for item in items:
                item.Move.assert_not_called()
                item.Delete.assert_not_called()

    def test_time_only_bounds_survive_midnight(self):
        item = self.mail()
        owner = object.__new__(client.ReadClient)
        owner.target_folder_instance = NS(Items=NS(Restrict=Mock(return_value=[item])))

        class Clock(datetime):
            now = Mock(return_value=datetime(2026, 11, 18, 12))

        with patch.object(_dates, "datetime", Clock):
            batch = owner.collect(start_date="09:00", end_date="14:00")
            self.assertEqual(batch.end_date, datetime(2026, 11, 18, 14))
            Clock.now.return_value = datetime(2026, 12, 19, 12)
            batch.deleteMessageItem()
        item.Move.assert_called_once()

    def test_historical_boundary_is_refined(self):
        class Limited(datetime):
            def astimezone(self, *args):
                raise OSError("CRT date out of range")

        with patch.object(_dates, "datetime", Limited):
            pivot = datetime(1900, 1, 1, 12)
            items = NS(Restrict=Mock(return_value=[NS(ReceivedTime=pivot),
                                                    NS(ReceivedTime=pivot.replace(hour=11))]))
            selected = list(r.restrict_messages_by_date(items, start=pivot, end=pivot))
            self.assertEqual([m.ReceivedTime for m in selected], [pivot])


class MetadataTests(OfflineTest):
    @staticmethod
    def select(part, **kwargs):
        item = _MailItem()
        item.Attachments = Attachments([part])
        return r.collect([item], filter_attachments=True, attachment_return_mode="attachment", **kwargs)

    def test_filename_only_when_requested(self):
        class Part:
            Size = 10

            @property
            def FileName(self):
                raise pywintypes.com_error("unreadable")

        part = Part()
        self.assertEqual(self.select(part, attachment_min_size=1), [part])
        with self.assertRaises(pywintypes.com_error):
            self.select(part, attachment_extension=".txt")

    def test_missing_mime_distinguished_from_error(self):
        getter = Mock()
        part = NS(PropertyAccessor=NS(GetProperty=getter))
        nested = pywintypes.com_error("wrapper")
        nested.excepinfo = (0, "", "", "", 0, -2147221233)
        for error in (pywintypes.com_error(-2147221233), nested):
            getter.side_effect = error
            self.assertEqual(self.select(part, attachment_mime_type="text/plain"), [])
        for error in (pywintypes.com_error("disconnected"), PermissionError()):
            getter.side_effect = error
            with self.assertRaises(type(error)):
                self.select(part, attachment_mime_type="text/plain")


class LocalExportTests(OfflineTest):
    def setUp(self):
        super().setUp()
        self.root = Path(self.stack.enter_context(TemporaryDirectory()))

    def test_interrupted_overwrite_preserves_bytes_batch_and_directory(self):
        dest = self.root / "old.txt"
        dest.write_bytes(b"original")
        part = Attachment(dest.name)
        batch = r.olookFiltered([part])

        def partial(path):
            Path(path).write_bytes(b"x")
            raise KeyboardInterrupt

        with patch.object(part, "SaveAsFile", partial), self.assertRaises(KeyboardInterrupt):
            batch.saveAttachment(self.root, override=True)
        self.assertEqual(batch, [part])
        self.assertEqual(list(self.root.iterdir()), [dest])
        self.assertEqual(dest.read_bytes(), b"original")
        batch.saveAttachment(self.root, override=True)
        self.assertEqual(dest.read_bytes(), part.payload)

    def test_unicode_message_export_with_ascii_stdout(self):
        dest = self.root / "\u674e.txt"
        with TextIOWrapper(BytesIO(), encoding="ascii") as console, redirect_stdout(console):
            r.olookFiltered([_MailItem()]).saveMessageItem(dest, "TXT")
        self.assertEqual(dest.read_text(), "synthetic body")

    def test_suffix_fits_without_breaking_utf16_pairs(self):
        # Make the last character at the truncation point a surrogate pair.
        units = 259 - len(str(self.root).encode("utf-16-le")) // 2 - 5
        leaf = "x" * (units - 3) + "\U0001f601y.txt"
        dest = self.root / leaf
        dest.write_bytes(b"before")
        for call in (lambda: r.olookFiltered([_MailItem()]).saveMessageItem(dest, "TXT"),
                     lambda: r.olookFiltered([_MailItem()]).saveBody(dest),
                     lambda: r.olookFiltered([Attachment(leaf)]).saveAttachment(self.root)):
            path = Path(call()[0])
            self.assertTrue(path.is_file())
            self.assertLessEqual(len(str(path).encode("utf-16-le")), 518)
            self.assertEqual(path.suffix, ".txt")
            self.assertEqual(dest.read_bytes(), b"before")

    def test_suffix_search_resumes_and_preserves_existing_names(self):
        (self.root / "x_1.txt").write_bytes(b"keep")
        parts = [Attachment("x.txt", bytes([i])) for i in range(64)]
        with patch.object(exports.os.path, "abspath", wraps=exports.os.path.abspath) as absolute:
            paths = r.olookFiltered(parts).saveAttachment(self.root, override=True)
        self.assertLess(absolute.call_count, len(parts) * 4)
        self.assertEqual([Path(p).read_bytes() for p in paths], [a.payload for a in parts])
        self.assertEqual((self.root / "x_1.txt").read_bytes(), b"keep")
