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

from pywintypes import com_error

from comoutlook._core.dates import DateWindow


def _mapi_not_found(exc):
    """MAPI_E_NOT_FOUND can also be wrapped by DISP_E_EXCEPTION."""
    info = getattr(exc, "excepinfo", None)
    codes = (getattr(exc, "hresult", None), exc.args[0] if exc.args else None,
             info[5] if info and len(info) >= 6 else None)
    return any(code in (-2147221233, 0x8004010F) for code in codes)


class DeletionMixin:
    def deleteMessageItem(self, start_date=None, end_date=None, allow_hard_delete=False):
        """Move in-range mail to its own store's Deleted Items folder.

        Two explicit dates or two dates from collect are required. The range
        includes entire date-only bounds and respects explicit times. Dates cannot override a
        complete range saved by collect. Direct deletion is available only
        when explicitly enabled and the owning Deleted Items folder is unavailable.

        Successfully processed messages leave the result. Other messages stay
        available, and individual failures are reported in a RuntimeError.
        """
        if not isinstance(allow_hard_delete, bool):
            raise ValueError("allow_hard_delete must be a boolean.")
        stored_range = self.start_date is not None and self.end_date is not None
        if start_date is None and end_date is None and stored_range:
            start_date, end_date = self.start_date, self.end_date
        elif start_date is None or end_date is None:
            raise ValueError("Both start_date and end_date are required.")
        elif stored_range:
            raise ValueError("Use the collected dates or collect again before supplying deletion dates.")

        window = DateWindow(start_date, end_date)
        if not self:
            return
        # Resolve duplicates before moving anything. Outlook can invalidate every
        # wrapper for a message as soon as the first Move succeeds.
        groups = {}
        errors = []
        has_mail = False
        has_attachments = False
        for index, message in enumerate(self):
            try:
                if isinstance(message, tuple) or type(message).__name__ == "Attachment":
                    has_attachments = True
                    continue
                kind = getattr(message, "Class", None)
                if kind == 5:
                    has_attachments = True
                    continue
                if kind != 43 and type(message).__name__ != "_MailItem":
                    if kind is None:
                        raise ValueError("Cannot identify Outlook item class.")
                    continue
                has_mail = True
                entry_id = getattr(message, "EntryID", None)
                key = id(message)
                if entry_id:
                    parent = message.Parent
                    store_id = getattr(parent, "StoreID", None)
                    if not isinstance(store_id, str) or not store_id.strip():
                        store_id = parent.Store.StoreID
                    if not isinstance(store_id, str) or not store_id.strip():
                        raise ValueError("Cannot verify message store identity.")
                    key = (store_id, entry_id)
                groups.setdefault(key, []).append(index)
            except Exception as exc:
                errors.append(f"item {index}: {exc}")

        if has_attachments or (not has_mail and not errors):
            raise AttributeError("deleteMessageItem is only available for mail item results.")

        # Try another wrapper if the first clock is stale. Complete every
        # verified alias together, including those with unreadable timestamps.
        eligible = []
        for indices in groups.values():
            failures = []
            for index in indices:
                try:
                    if window.matches(self[index], self.date_field):
                        eligible.append((index, indices))
                        break
                except Exception as exc:
                    failures.append(f"item {index}: {exc}")
            else:
                errors.extend(failures)

        completed = set()
        succeeded = 0
        try:
            for index, indices in eligible:
                message = self[index]
                try:
                    store = message.Parent.Store
                    try:
                        deleted_folder = store.GetDefaultFolder(3)  # olFolderDeletedItems
                    except com_error as exc:
                        if not _mapi_not_found(exc):
                            raise
                        deleted_folder = None
                    if deleted_folder is not None:
                        message.Move(deleted_folder)
                    elif allow_hard_delete:
                        message.Delete()
                    else:
                        raise RuntimeError("The message's store has no accessible Deleted Items folder.")
                    completed.update(indices)
                    succeeded += 1
                except Exception as exc:
                    errors.append(f"item {index}: {exc}")
        finally:
            # An interrupt on a later move must not replay a confirmed success.
            if completed:
                self[:] = [item for index, item in enumerate(self) if index not in completed]
        if errors:
            raise RuntimeError(
                f"Deletion failed for {len(errors)} item(s); {succeeded} succeeded. "
                + "; ".join(errors)
            )
