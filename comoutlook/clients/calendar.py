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

from comoutlook.clients.base import OutlookClientBase


class CalendarClient(OutlookClientBase):
    """
    Outlook client for accessing a calendar folder.
    """
    def __init__(self, account_name=None):
        """
        Initialize a CalendarClient instance.

        :param account_name: (Optional) The display name or email address of the Outlook account
                             whose calendar should be used. If omitted, the default calendar is used.
        """
        if account_name is not None:
            account_name = self._text_path(account_name)
        super().__init__(include_stores=True)
        try:
            self.mode = "calendar"
            self.account_name = account_name
            self.calendar_folder = None

            if not self._initialize_calendar_client():
                raise RuntimeError("Failed to initialize CalendarClient.")
        except BaseException:
            self.release()
            raise

    def _initialize_calendar_client(self):
        """Resolve a default calendar, an exact mailbox, or an explicit folder path."""
        if self.account_name is None:
            folder = self._default_folder(9)
        else:
            mailbox, subfolders = self._parse_calendar_path(self.account_name)
            if subfolders:
                folder = self._get_calendar_folder_from_path(self.account_name, (mailbox, subfolders))
            else:
                folder = self._default_folder(9, mailbox)
        item_type = getattr(folder, "DefaultItemType", None)
        if type(item_type) is not int or item_type != 1:  # olAppointmentItem
            raise ValueError("The selected Outlook folder is not a calendar.")
        self.calendar_folder = folder
        return True

    @property
    def create(self):
        """
        Read-only property that returns the calendar folder instance, if available.
        
        Access the calendar folder via attribute syntax (e.g., client.create)
        instead of a method call.
        """
        self._require_active()
        return self.calendar_folder

    def _parse_calendar_path(self, path_str):
        """
        Normalize a path. Returns (mailbox_name, subpath_parts).
        A mailbox alone selects its default calendar.
        """
        norm = self._text_path(path_str).replace("/", "\\").strip("\\/")
        segs = norm.split("\\")
        if not segs or any(not part.strip() for part in segs):
            raise ValueError(f"Cannot parse calendar path from '{path_str}'")
        mailbox = segs[0]
        subparts = segs[1:]
        return mailbox, subparts

    def _get_calendar_folder_from_path(self, path_str, parsed=None):
        """
        Resolve a calendar folder from a full path like:
          '\\Mailbox Display Name\\Calendar\\Subfolder'
        If only the mailbox is given, default the final target to 'Calendar'.
        Uses mapi_namespace.Folders to walk the tree.
        """
        mailbox, subparts = parsed or self._parse_calendar_path(path_str)
        self._reject_path_collision(path_str)

        current = self._get_mailbox_root(mailbox)
        for index, name in enumerate(subparts):
            current = self._unique_child(current, name, subparts[index + 1:])
        return current

    def __dir__(self):
        """
        Return a sorted list of attribute names for this CalendarClient instance.
        """
        default_attrs = [f for f in super().__dir__() if f.startswith("__") and f.endswith("__")]
        public_attrs = [
            "mode",
            "account_name",
            "default_outlook_account_name",
            "release",
        ]
        if self.calendar_folder is not None:
            public_attrs.append("create")
        return sorted(set(default_attrs + public_attrs))
