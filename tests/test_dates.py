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

"""Date parsing and range integration never require local dateplumb installs."""
from datetime import date, datetime
from unittest.mock import Mock

from _offline import OfflineTest, readonly
from comoutlook._core.dates import parse_datetime, range_boundary
from test_exports import _MailItem


class DateTests(OfflineTest):
    def test_datetime_identity_preserved(self):
        value = datetime(2026, 11, 18, 10, 31)
        self.assertIs(parse_datetime(value), value)

    def test_date_only_bounds_expand(self):
        for value in (date(2026, 11, 18), "2026-11-18", "November 18, 2026"):
            with self.subTest(value=value):
                self.assertEqual(range_boundary(value), datetime(2026, 11, 18))
                self.assertEqual(range_boundary(value, end=True), datetime(2026, 11, 18, 23, 59, 59, 999999))

    def test_explicit_midnight_is_not_end_of_day(self):
        for value in (datetime(2026, 11, 18), "2026-11-18 00:00", "2026-11-18T00:00:00"):
            with self.subTest(value=value):
                self.assertEqual(range_boundary(value, end=True), datetime(2026, 11, 18))

    def test_explicit_time_and_timezone_preserved(self):
        value = "2026-11-18T10:31:45+02:00"
        self.assertEqual(range_boundary(value, end=True), parse_datetime(value))

    def test_invalid_inputs_fail(self):
        for value in (True, 0, "", "not-a-date", None, object()):
            with self.subTest(value=value), self.assertRaises((TypeError, ValueError)):
                parse_datetime(value)

    def test_no_date_bounds_never_restricts(self):
        items = Mock()
        self.assertIs(readonly.restrict_messages_by_date(items), items)
        items.Restrict.assert_not_called()

    def test_one_sided_start(self):
        items = Mock()
        self.assertIs(readonly.restrict_messages_by_date(items, start="2026-11-18"),
                      items.Restrict.return_value)
        items.Restrict.assert_called_once_with("[ReceivedTime] >= '11/18/2026 12:00 AM'")

    def test_one_sided_end(self):
        items = Mock()
        readonly.restrict_messages_by_date(items, end=date(2026, 11, 18))
        items.Restrict.assert_called_once_with("[ReceivedTime] < '11/19/2026 12:00 AM'")

    def test_reversed_or_invalid_bounds_never_restrict(self):
        items = Mock()
        for kwargs in (dict(start="2026-11-19", end="2026-11-18"),
                       dict(start="invalid"), dict(field="not-a-field", end="2026-11-18")):
            with self.subTest(kwargs=kwargs), self.assertRaises(ValueError):
                readonly.restrict_messages_by_date(items, **kwargs)
        items.Restrict.assert_not_called()

    def test_collect_uses_date_restriction_without_dateplumb(self):
        items = Mock()
        items.Restrict.return_value = []
        self.assertEqual(readonly.collect(items, start_date=date(2026, 11, 18)), [])
        items.Restrict.assert_called_once()

    def test_deletion_date_validation_stops_before_any_synthetic_move(self):
        msg = _MailItem()
        values = readonly.olookFiltered([msg])
        with self.assertRaises(ValueError):
            values.deleteMessageItem(start_date="2026-11-19", end_date="2026-11-18")
        msg.Move.assert_not_called()
        msg.Delete.assert_not_called()

    def test_deletion_requires_complete_bounds(self):
        msg = _MailItem()
        for kwargs in ({}, dict(start_date="2026-11-18")):
            with self.subTest(kwargs=kwargs), self.assertRaises(ValueError):
                readonly.olookFiltered([msg]).deleteMessageItem(**kwargs)
        msg.Move.assert_not_called()
        msg.Delete.assert_not_called()
