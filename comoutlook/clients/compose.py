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

from comoutlook._core.folders import _label
from comoutlook.clients.base import OutlookClientBase


class ComposeClient(OutlookClientBase):
    """
    Outlook client for composing and sending emails.
    """
    def __init__(self, account_name=None):
        """
        Initialize a ComposeClient instance for composing and sending emails.

        :param account_name: (Optional) Display name or email address of the Outlook account 
                             to be used for sending emails. If omitted, the default account is used.
        """
        if account_name is not None and not isinstance(account_name, str):
            raise RuntimeError("account_name must be a string or None.")
        super().__init__(include_stores=False)
        try:
            self.mode = "compose"
            self.account_name = account_name
            self.account_instance = None
            self.mail = None

            if not self._initialize_compose_client():
                raise RuntimeError("Failed to initialize ComposeClient.") from getattr(self, "_compose_error", None)
        except BaseException:
            self.release()
            raise

    def _initialize_compose_client(self):
        """
        Select and initialize the appropriate Outlook account for composing emails.

        If self.account_name is provided, locate the corresponding Outlook account;
        otherwise, use the default. Once found, create a new MailItem and set its 
        'SendUsingAccount' to the chosen Outlook account.
        """
        try:
            self.account_instance = self._locate_account(self.account_name)
            if self.account_instance is None:
                raise ValueError("No unique sending account.")
            self.mail = self.outlook_app.CreateItem(0)
            self.mail._oleobj_.Invoke(64209, 0, 8, 0, self.account_instance)
            assigned = self.mail.SendUsingAccount
            if assigned is not self.account_instance:
                # Outlook can return a distinct COM wrapper for the same account.
                # Only accept a fresh wrapper if its SMTP identity is unique.
                expected = _label((getattr(self.account_instance, "SmtpAddress", None) or "").strip())
                actual = _label((getattr(assigned, "SmtpAddress", None) or "").strip())
                accounts = self.account_configurations[0]["Accounts"]
                if not expected or actual != expected or sum(
                        _label((entry["MailboxEmail"] or "").strip()) == expected
                        for entry in accounts) != 1:
                    raise RuntimeError("Outlook did not retain the requested sending account.")
            return True
        except Exception as exc:
            self._compose_error = exc.with_traceback(None)
            return False

    def _locate_account(self, account_name):
        """
        Return the COM instance for the specified account name (display name or email address).
        Match the complete address or label before interpreting a folder path.
        If account_name is None or empty, return the default account instance.
        """
        if account_name is not None and not isinstance(account_name, str):
            raise TypeError("account_name must be a string or None.")
        if not account_name:
            return self.default_outlook_account_obj

        if not self.resolvable_mailboxes:
            return None

        configured = (getattr(self, "account_configurations", None) or self.resolvable_mailboxes)[0].get("Accounts", [])
        exact = _label(account_name.strip())
        first = exact.replace("/", "\\").strip("\\").split("\\", 1)[0].strip()
        # A slash can be part of an address or display name.
        for target in dict.fromkeys((exact, first)):
            if target != exact:
                path = exact.replace("/", "\\").lstrip("\\")
                if "\\\\" in path or "@" in path.partition("\\")[2]:
                    raise ValueError("Invalid or ambiguous sending account path.")
                self._reject_path_collision(account_name, configured)
            if not target:
                continue
            for field in ("MailboxEmail", "MailboxName"):
                matches = [acct for acct in configured
                           if _label((acct.get(field) or "").strip()) == target]
                if len(matches) > 1:
                    raise ValueError(f"Ambiguous sending account ({field}).")
                if matches:
                    if field == "MailboxName" and "@" in target and any(
                            not acct.get("MailboxEmail") for acct in configured):
                        raise ValueError("Incomplete SMTP identity.")
                    if not (matches[0].get("MailboxEmail") or "").strip():
                        return None
                    return matches[0]["MailboxObject"]
        return None
        
    @property
    def compose(self):
        """
        Read-only property returning the MailItem COM object for composing an email.
        """
        self._require_active()
        return self.mail

    def __dir__(self):
        """
        Return a sorted list of attribute names for this ComposeClient instance.
        """
        default_attrs = [f for f in super().__dir__() if f.startswith("__") and f.endswith("__")]
        public_attrs = [
            "mode", 
            "account_name",
            "default_outlook_account_name", 
            "release",
        ]
        if self.account_instance:
            public_attrs.append("compose")
        return sorted(set(default_attrs + public_attrs))
