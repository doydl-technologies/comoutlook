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

from comoutlook._core.folders import _identity
from comoutlook.exceptions import OutlookProfileError


class AccountMixin:
    def _list_account_configurations(self, include_stores=True):
        """Snapshot configured accounts without probing unrelated store Inboxes."""
        combined_results = {"Accounts": [], "Stores": []}
        
        if self.mapi_namespace is None:
            self._initialize_outlook_with_retry()
        
        try:
            accounts = self.mapi_namespace.Session.Accounts
            count = accounts.Count
            for i in range(1, count + 1):
                account = accounts.Item(i)
                smtp_address = getattr(account, "SmtpAddress", None)
                name = account.DisplayName
                if not isinstance(name, str):
                    raise ValueError("Invalid Outlook account display name.")
                combined_results["Accounts"].append({
                    "MailboxName": name,
                    "MailboxEmail": smtp_address,
                    "MailboxObject": account
                })
            # Count alone misses a replacement at an existing index.
            for i, record in enumerate(combined_results["Accounts"], 1):
                current = accounts.Item(i)
                previous = record["MailboxObject"]
                if (getattr(current, "_oleobj_", current) != getattr(previous, "_oleobj_", previous)
                        or current.DisplayName != record["MailboxName"]
                        or getattr(current, "SmtpAddress", None) != record["MailboxEmail"]):
                    raise RuntimeError("Outlook account changed during enumeration.")
            if accounts.Count != count:
                raise RuntimeError("Account collection changed.")
        except Exception as exc:
            # An unseen account may own a matching SMTP address or display name.
            raise OutlookProfileError("Outlook account enumeration was incomplete.") from exc
        
        # Resolve stores on demand. Calendar access does not require Inbox access.
        return [combined_results]


    def _smtp_primary(self, data):
        """
        Keep accounts and stores whose MailboxEmail is not None.

        Preserve the one-element configuration list. Raise ValueError if
        the list is empty or a required collection is missing.
        """
        if not isinstance(data, list) or not data:
            raise ValueError("Input data must be a non-empty list.")
        filtered_results = {"Accounts": [], "Stores": []}
        try:
            account_data = data[0]
            for account in account_data["Accounts"]:
                if account.get("MailboxEmail") is not None:
                    filtered_results["Accounts"].append(account)
            for store in account_data["Stores"]:
                if store.get("MailboxEmail") is not None:
                    filtered_results["Stores"].append(store)
        except KeyError as exc:
            raise ValueError("Incomplete Outlook account configuration.") from exc
        return [filtered_results]

    def _get_default_account(self):
        """
        Retrieve the default Outlook account as a dictionary containing its display name and COM instance.

        This method compares each account's DeliveryStore ID with that of the default store.
        
        :return: A dictionary with keys 'MailboxName' and 'MailboxObject' if a match is found; otherwise, a dictionary with None values.
        """
        empty = {"MailboxName": None, "MailboxObject": None}
        default_id = self.mapi_namespace.Session.DefaultStore.StoreID
        if not isinstance(default_id, str) or not default_id.strip():
            return empty
        match = None
        for entry in self.account_configurations[0]["Accounts"]:
            account = entry["MailboxObject"]
            try:
                store = account.DeliveryStore
                if store is None:
                    continue
                store_id = store.StoreID
            except (AttributeError, com_error):
                # An incomplete comparison cannot establish a unique sender.
                return empty
            if not isinstance(store_id, str) or not store_id.strip():
                return empty
            if _identity(store_id) == _identity(default_id):
                if match is not None:
                    return empty
                match = entry
        if match is None:
            return empty
        return {"MailboxName": match["MailboxName"], "MailboxObject": match["MailboxObject"]}
