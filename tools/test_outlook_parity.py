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

"""Offline controls for the read-only audit runner. No Outlook session needed."""
import unittest
from run_outlook_parity import attachment_result, size_result


class AttachmentChecks(unittest.TestCase):
    def test_same_selection_in_different_order(self):
        self.assertEqual(attachment_result(["a", "b"], ["b", "a"], {"a", "b"}, set()), "pass")

    def test_hidden_difference_in_both_directions(self):
        self.assertEqual(attachment_result(["a"], ["a"], {"a", "b"}, {"b"}), "info")
        self.assertEqual(attachment_result(["b"], ["b"], set(), {"b"}), "info")

    def test_unexplained_difference_needs_review(self):
        self.assertEqual(attachment_result(["a"], ["a"], {"a", "b"}, set()), "review")

    def test_native_mismatch_even_when_raw_flag_matches(self):
        self.assertEqual(attachment_result(["a"], ["a", "b"], {"a", "b"}, {"b"}), "fail")

    def test_duplicate_or_wrong_identity_fails(self):
        for actual in (["a", "a"], ["b"]):
            self.assertEqual(attachment_result(["a"], actual, {"a"}, set()), "fail")


class SizeChecks(unittest.TestCase):
    def test_strict_order(self):
        self.assertEqual(size_result([("a", 2), ("b", 1)], [("a", 2), ("b", 1)], True), "pass")

    def test_native_inversions_are_informational(self):
        items = [("a", 1), ("b", 3), ("c", 2)]
        for descending in (True, False):
            self.assertEqual(size_result(items, items, descending), "info")

    def test_native_mismatch_even_when_library_is_numerically_sorted(self):
        items = [("a", 1), ("b", 3)]
        self.assertEqual(size_result(items, items[::-1], True), "fail")

    def test_wrong_size_or_missing_item_fails(self):
        for actual in ([], [("a", 2)]):
            self.assertEqual(size_result([("a", 1)], actual, False), "fail")


if __name__ == "__main__":
    unittest.main()
