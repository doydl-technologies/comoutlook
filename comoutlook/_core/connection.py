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
import ctypes
import threading
import time

import win32com.client

from comoutlook.exceptions import OutlookConnectionError, activation_error


_ole32 = ctypes.WinDLL("ole32")
_ole32.CoInitializeEx.argtypes = (ctypes.c_void_p, ctypes.c_ulong)
_ole32.CoInitializeEx.restype = ctypes.c_long
_ole32.CoUninitialize.argtypes = ()
_ole32.CoUninitialize.restype = None
_COINIT_APARTMENTTHREADED = 2


class _ApartmentConflict(RuntimeError):
    pass


class ConnectionMixin:
    def _initialize_outlook(self):
        """
        Initialize the Outlook application and MAPI namespace.

        This method initializes a COM apartment, creates the Outlook application object,
        and then gets the MAPI namespace which is required to interact with Outlook data.
        
        :return: True if initialization is successful; False otherwise.
        """
        if self._com_initialized:
            if self._com_thread_id != threading.get_ident():
                raise RuntimeError("Outlook clients must be used on their creating thread.")
            return True
        try:
            # Native COM counts each success, including nested clients on the same thread.
            result = _ole32.CoInitializeEx(None, _COINIT_APARTMENTTHREADED)
            if result in (-2147417850, 0x80010106):
                raise _ApartmentConflict("Outlook requires a single-threaded COM apartment.")
            if result < 0:
                raise ctypes.WinError(result)
            self._com_initialized = True
            self._com_thread_id = threading.get_ident()
            self._owner_thread = current_thread()
            try:
                self.outlook_app = win32com.client.gencache.EnsureDispatch("Outlook.Application")
            except (AttributeError, ImportError, TypeError):
                # Generated wrappers may be unavailable even when Outlook COM works.
                # Late binding bypasses the shared pywin32 cache.
                self.outlook_app = win32com.client.dynamic.Dispatch("Outlook.Application")
            self.mapi_namespace = self.outlook_app.GetNamespace('MAPI')
            if self.mapi_namespace is None:
                raise RuntimeError("Outlook returned no MAPI namespace.")
            return True
        except _ApartmentConflict:
            raise
        except Exception as exc:
            self.release()
            self._activation_error = exc
            return False
        except BaseException:
            self.release()
            raise

    def _initialize_outlook_with_retry(self, *, max_attempts = 3):
        """
        Try to initialize Outlook up to `max_attempts` times, using an exponential
        back-off between attempts. Shared COM caches and Outlook settings are
        never repaired or deleted automatically.

        Returns
        -------
        bool
            True on success. Exhausted retries raise a RuntimeError subclass.
        """
        backoff     = 1           # seconds

        for attempt in range(1, max_attempts + 1):
            try:
                if self._initialize_outlook():
                    self._activation_error = None
                    return True
            except _ApartmentConflict as exc:
                raise OutlookConnectionError(str(exc)) from exc
            except Exception as exc:
                self._activation_error = exc
            if attempt < max_attempts:
                time.sleep(backoff)
                backoff *= 2       # exponential back‑off
            else:
                break

        cause = getattr(self, "_activation_error", None)
        raise activation_error(cause, max_attempts) from cause

    def _clear_com_cache(self):
        """Refuse shared cache repair; it requires a separate operator decision."""
        raise RuntimeError("COM cache repair is not performed by comoutlook.")
