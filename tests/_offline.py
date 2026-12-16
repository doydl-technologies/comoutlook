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

"""Fake COM imports must be installed before importing the public package."""
from contextlib import ExitStack
import ctypes
from datetime import datetime
import importlib
import socket
import sys
from types import ModuleType, SimpleNamespace
import unittest
from unittest.mock import Mock, patch
import warnings


def forbidden(*args, **kwargs):
    raise AssertionError("Real COM dispatch and network access are forbidden in offline tests.")


pythoncom = ModuleType("pythoncom")
ole32 = SimpleNamespace(CoInitializeEx=Mock(return_value=0), CoUninitialize=Mock())
win32com = ModuleType("win32com")
win32com.__path__ = []
winclient = ModuleType("win32com.client")
winclient.gencache = SimpleNamespace(EnsureDispatch=Mock(side_effect=forbidden),
                                    Rebuild=Mock(side_effect=forbidden))
winclient.Dispatch = winclient.DispatchEx = winclient.GetActiveObject = forbidden
winclient.dynamic = SimpleNamespace(Dispatch=forbidden)
win32com.client = winclient
pywintypes = ModuleType("pywintypes")
pywintypes.TimeType = type("TimeType", (datetime,), {})
pywintypes.com_error = type("com_error", (Exception,), {})

# This test process uses fake modules for its entire lifetime, including tests
# against an installed wheel. It never imports the real pywin32 COM bindings.
sys.modules.update({"pythoncom": pythoncom, "win32com": win32com,
                    "win32com.client": winclient, "pywintypes": pywintypes})
with warnings.catch_warnings(), patch.object(ctypes, "WinDLL", return_value=ole32, create=True):
    warnings.simplefilter("ignore", UserWarning)
    client = importlib.import_module("comoutlook.client")
    connection = importlib.import_module("comoutlook._core.connection")
    collection = importlib.import_module("comoutlook._mail.collection")
    exports = importlib.import_module("comoutlook._mail.exports")
    readonly = importlib.import_module("comoutlook._readonly")


class OfflineTest(unittest.TestCase):
    def setUp(self):
        self.stack = ExitStack()
        self.addCleanup(self.stack.close)
        self.stack.enter_context(patch.object(socket.socket, "connect", side_effect=forbidden))
        self.stack.enter_context(patch.object(socket, "create_connection", side_effect=forbidden))
        self.stack.enter_context(patch.object(connection.time, "sleep"))
        ole32.CoInitializeEx.reset_mock(side_effect=True)
        ole32.CoUninitialize.reset_mock(side_effect=True)
        winclient.gencache.EnsureDispatch.reset_mock()
        winclient.gencache.EnsureDispatch.side_effect = forbidden
        winclient.gencache.Rebuild.reset_mock()
