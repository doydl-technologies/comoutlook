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

from threading import current_thread
import threading
import warnings
import weakref

from pywintypes import com_error

from comoutlook._core.accounts import AccountMixin
from comoutlook._core.connection import ConnectionMixin, _ole32
from comoutlook._core.folders import FolderMixin


class OutlookClientBase(ConnectionMixin, AccountMixin, FolderMixin):
    """
    Provides common Outlook functionality: initializes COM, retrieves
    the list of configured accounts, and handles cleanup.
    """
    def __init__(self, *, include_stores=True):
        """
        Initialize COM and snapshot the configured accounts.
        Resolve the default account when its metadata is available.
        """
        if self.__dict__.get("_com_initialized"):
            raise RuntimeError("Cannot reinitialize an active client.")
        self.outlook_app = None
        self.mapi_namespace = None
        self._com_initialized = False
        self._com_thread_id = None
        self._context_depth = 0
        
        self.account_configurations = None
        self.configured_accounts = None
        self.resolvable_mailboxes = None        
        
        self.default_outlook_account_obj = None
        self.default_outlook_account_name = None

        try:
            self._initialize_outlook_with_retry()
            self.account_configurations = self._list_account_configurations(include_stores=include_stores)
            
            self.resolvable_mailboxes = self._smtp_primary(self.account_configurations)               
            
            try:
                default_account_info = self._get_default_account()
            except (AttributeError, OSError, RuntimeError, com_error):
                # Optional metadata must not block an explicit mailbox.
                default_account_info = {"MailboxName": None, "MailboxObject": None}
            self.default_outlook_account_obj = default_account_info["MailboxObject"]
            self.default_outlook_account_name = default_account_info["MailboxName"]
            # Never release COM from a finalizer. It may run on another thread.
            self._warning = weakref.finalize(
                self, warnings.warn,
                f"Unreleased {type(self).__name__}. Use a context manager or release() on the owning thread.",
                ResourceWarning)
            self._warning.atexit = False

        except BaseException:
            self.release()
            raise

    def __copy__(self):
        raise TypeError("Outlook clients cannot be copied.")

    def __deepcopy__(self, memo):
        raise TypeError("Outlook clients cannot be copied.")

    def release(self):
        """Drop owned references and balance COM initialization on the same thread.

        Repeated release is harmless. References returned to callers must be
        released by those callers on the owning thread. Outlook is never quit.
        """
        if not self._com_initialized:
            return
        self._require_active()
        self._com_initialized = False
        self._owner_thread = None
        warning = self.__dict__.pop("_warning", None)
        if warning is not None:
            warning.detach()
        if "initialized" in self.__dict__:
            self.initialized = False
        for name in (
            "mail", "account_instance", "calendar_folder", "target_folder_instance",
            "default_outlook_account_obj", "account_configurations",
            "configured_accounts", "resolvable_mailboxes", "mapi_namespace", "outlook_app",
        ):
            if name in self.__dict__:
                setattr(self, name, None)
        self._context_depth = 0
        self._com_thread_id = None
        _ole32.CoUninitialize()

    def _require_active(self):
        if getattr(self, "_com_initialized", None) is False:
            raise RuntimeError("This Outlook client has been released. Create a new client.")
        owner = getattr(self, "_com_thread_id", None)
        if owner is not None and (owner != threading.get_ident() or
                                  getattr(self, "_owner_thread", None) not in (None, current_thread())):
            raise RuntimeError("Use the Outlook client on its creating thread.")

    def __enter__(self):
        self._require_active()
        self._context_depth += 1
        return self

    def __exit__(self, exc_type, exc_val, exc_tb):
        if not self._com_initialized:
            return
        self._require_active()
        if self._context_depth <= 0:
            raise RuntimeError("Cannot exit an Outlook client context without entering it.")
        self._context_depth -= 1
        if self._context_depth == 0:
            self.release()




