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

"""Regression coverage for F-001 through F-007 using only synthetic Outlook items."""
from datetime import date, datetime, timedelta, timezone
from types import SimpleNamespace
from unittest.mock import Mock

from _offline import OfflineTest, pywintypes, readonly


class TimeAndFilterTests(OfflineTest):
    def test_outlook_local_clock_and_regular_utc_are_distinct(self):
        utc = datetime(2026, 12, 15, 10, 27, 10, 127000, tzinfo=timezone.utc)
        wall = utc.astimezone().replace(tzinfo=None)
        outlook = pywintypes.TimeType(
            wall.year, wall.month, wall.day, wall.hour, wall.minute,
            wall.second, wall.microsecond, tzinfo=timezone.utc
        )
        items = Mock()
        match = SimpleNamespace(ReceivedTime=outlook)
        items.Restrict.return_value = [match]
        self.assertEqual(readonly.collect(items, start_date=outlook, end_date=utc), [match])
        self.assertIn(f">= '{wall:%m/%d/%Y %I:%M %p}'", items.Restrict.call_args.args[0])

    def test_exact_time_refinement_before_limit_and_for_all_fields(self):
        stamp = datetime(2026, 12, 15, 5, 27, 10, 127000)
        tick = timedelta(microseconds=1)
        for field in ("ReceivedTime", "CreationTime", "LastModificationTime"):
            with self.subTest(field=field):
                items = Mock()
                before, match, after = [SimpleNamespace(**{field: t}) for t in
                                        (stamp - tick, stamp, stamp + tick)]
                items.Restrict.return_value = [before, match, after]
                result = readonly.collect(items, date_field=field, start_date=stamp, end_date=stamp)
                self.assertEqual(result, [match])
                self.assertEqual(readonly.collect(items, date_field=field, start_date=stamp,
                                                  limit=1), [match])
                self.assertEqual(readonly.collect(items, date_field=field, end_date=stamp),
                                 [before, match])

    def test_address_lists_and_name_criteria_must_be_valid(self):
        for field in ("to_addresses", "cc_addresses", "bcc_addresses", "sender_addresses"):
            for invalid in ([], (), [" "], ["valid@example.invalid", ""], 123):
                with self.subTest(field=field, invalid=invalid), self.assertRaises(ValueError):
                    readonly.collect([], filter_by_addresses=True, **{field: invalid})
        for field in ("sender_name", "received_by_name", "received_on_behalf_of_name",
                      "sent_on_behalf_of_name"):
            for invalid in ("", " \t ", [], ["Fixture"], 42, False):
                with self.subTest(field=field, invalid=invalid), self.assertRaises(ValueError):
                    readonly.collect([], filter_by_names=True, **{field: invalid})

    def test_name_normalization_and_missing_item_properties(self):
        item = SimpleNamespace(Class=43, SenderName="  Example   User ")
        self.assertEqual(readonly.collect([item], filter_by_names=True, sender_name="example user"),
                         [item])
        self.assertEqual(readonly.collect([item], filter_by_names=True, received_by_name="example"), [])


class DeletionTests(OfflineTest):
    day = date(2026, 12, 15)

    def mail(self, hour=10, store="store", entry="fixture"):
        parent = SimpleNamespace(StoreID=store, Store=SimpleNamespace(GetDefaultFolder=Mock()))
        return SimpleNamespace(Class=43, ReceivedTime=pywintypes.TimeType(
            2026, 12, 15, hour, 1, tzinfo=timezone.utc
        ), Parent=parent, EntryID=entry, Move=Mock(), Delete=Mock())

    def test_early_outlook_mail_stays_on_its_local_day(self):
        for hour in (0, 1, 4, 5):
            with self.subTest(hour=hour):
                item = self.mail(hour)
                batch = readonly.olookFiltered([item])
                prior = self.day - timedelta(days=1)
                batch.deleteMessageItem(prior, prior)
                item.Move.assert_not_called()
                self.assertEqual(batch, [item])
                batch.deleteMessageItem(self.day, self.day)
                item.Move.assert_called_once()
                self.assertEqual(batch, [])

    def test_same_day_reversal_rejected_before_moving_anything(self):
        item = self.mail()
        start = "2026-12-15 15:00"
        end = "2026-12-15 11:00"
        explicit = readonly.olookFiltered([item])
        stored = readonly.olookFiltered([item], start_date=start, end_date=end)
        with self.assertRaises(ValueError):
            explicit.deleteMessageItem(start, end)
        with self.assertRaises(ValueError):
            stored.deleteMessageItem()
        item.Move.assert_not_called()
        item.Delete.assert_not_called()

    def test_explicit_times_select_only_matching_mail(self):
        item = self.mail()
        batch = readonly.olookFiltered([item])
        batch.deleteMessageItem("2026-12-15 17:00", "2026-12-15 18:00")
        item.Move.assert_not_called()
        batch.deleteMessageItem("2026-12-15 10:01:00", "2026-12-15 10:01:00")
        item.Move.assert_called_once()

    def test_unreadable_class_is_reported_and_retained(self):
        class Unreadable:
            @property
            def Class(self):
                raise pywintypes.com_error("class unavailable")

        unreadable = Unreadable()
        good = self.mail()
        batch = readonly.olookFiltered([good, unreadable])
        with self.assertRaisesRegex(RuntimeError, "1 succeeded.*item 1"):
            batch.deleteMessageItem(self.day, self.day)
        self.assertEqual(batch, [unreadable])
        with self.assertRaisesRegex(RuntimeError, "item 0"):
            batch.deleteMessageItem(self.day, self.day)
        good.Move.assert_called_once()

    def test_duplicate_wrappers_and_distinct_stores(self):
        original = self.mail()
        alias = self.mail()
        other = self.mail(store="other")
        batch = readonly.olookFiltered([original, original, alias, other])
        batch.deleteMessageItem(self.day, self.day)
        original.Move.assert_called_once()
        alias.Move.assert_not_called()
        other.Move.assert_called_once()
        self.assertEqual(batch, [])

    def test_duplicate_failure_once_then_retry(self):
        item = self.mail(entry=None)
        item.Move.side_effect = PermissionError("denied")
        batch = readonly.olookFiltered([item, item])
        with self.assertRaisesRegex(RuntimeError, "1 item"):
            batch.deleteMessageItem(self.day, self.day)
        item.Move.assert_called_once()
        self.assertEqual(batch, [item, item])
        item.Move.side_effect = None
        batch.deleteMessageItem(self.day, self.day)
        self.assertEqual(item.Move.call_count, 2)
        self.assertEqual(batch, [])

    def test_duplicate_direct_delete_opt_in_once(self):
        item = self.mail()
        item.Parent.Store.GetDefaultFolder.return_value = None
        batch = readonly.olookFiltered([item, item])
        batch.deleteMessageItem(self.day, self.day, allow_hard_delete=True)
        item.Delete.assert_called_once()
        self.assertEqual(batch, [])
