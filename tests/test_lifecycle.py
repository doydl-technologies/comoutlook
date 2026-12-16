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

"""COM ownership, failed construction, and cache safety with fake bindings."""
from types import SimpleNamespace
from unittest.mock import Mock, patch

from _offline import connection, OfflineTest, client, ole32, winclient


class LifecycleTests(OfflineTest):
    def setUp(self):
        super().setUp()
        self.app = Mock()
        self.namespace = Mock()
        self.app.GetNamespace.return_value = self.namespace
        winclient.gencache.EnsureDispatch.side_effect = None
        winclient.gencache.EnsureDispatch.return_value = self.app
        self.stack.enter_context(patch.object(client.OutlookClientBase, "_list_account_configurations",
                                             return_value=[{"Accounts": [], "Stores": []}]))
        self.stack.enter_context(patch.object(client.OutlookClientBase, "_get_default_account",
                                             return_value={"MailboxObject": None, "MailboxName": "fixture"}))

    def bare(self):
        value = object.__new__(client.OutlookClientBase)
        value._com_initialized = False
        value._com_thread_id = None
        value.outlook_app = value.mapi_namespace = None
        return value

    def test_success_balances_once_and_never_quits_outlook(self):
        value = client.OutlookClientBase()
        self.assertTrue(value._com_initialized)
        value.release()
        value.release()
        ole32.CoInitializeEx.assert_called_once()
        ole32.CoUninitialize.assert_called_once()
        self.app.Quit.assert_not_called()
        self.assertIsNone(value.outlook_app)
        self.assertIsNone(value.mapi_namespace)

    def test_context_exception_balances_com(self):
        with self.assertRaisesRegex(ValueError, "Synthetic"):
            with client.OutlookClientBase():
                raise ValueError("Synthetic")
        ole32.CoUninitialize.assert_called_once()

    def test_dispatch_failure_is_balanced_per_retry_without_cache_repair(self):
        winclient.gencache.EnsureDispatch.side_effect = OSError("Synthetic dispatch failure")
        with patch.object(client.OutlookClientBase, "_clear_com_cache") as repair:
            with self.assertRaisesRegex(RuntimeError, "3 attempts"):
                client.OutlookClientBase()
        repair.assert_not_called()
        winclient.gencache.Rebuild.assert_not_called()
        self.assertEqual(ole32.CoInitializeEx.call_count, 3)
        self.assertEqual(ole32.CoUninitialize.call_count, 3)
        self.assertEqual([c.args[0] for c in connection.time.sleep.call_args_list], [1, 2])

    def test_namespace_failure_discards_application_reference(self):
        self.app.GetNamespace.side_effect = RuntimeError("Synthetic namespace failure")
        value = self.bare()
        self.assertFalse(value._initialize_outlook())
        self.assertIsNone(value.outlook_app)
        self.assertIsNone(value.mapi_namespace)
        self.assertFalse(value._com_initialized)
        ole32.CoUninitialize.assert_called_once()

    def test_unusable_generated_wrapper_falls_back_to_late_binding(self):
        winclient.gencache.EnsureDispatch.side_effect = AttributeError("Missing CLSIDToClassMap")
        with patch.object(winclient.dynamic, "Dispatch", return_value=self.app) as dispatch:
            with client.OutlookClientBase() as value:
                self.assertIs(value.mapi_namespace, self.namespace)
            dispatch.assert_called_once_with("Outlook.Application")
        winclient.gencache.Rebuild.assert_not_called()
        ole32.CoInitializeEx.assert_called_once()
        ole32.CoUninitialize.assert_called_once()

    def test_recovered_retry_keeps_only_successful_com_initialization(self):
        winclient.gencache.EnsureDispatch.side_effect = [OSError("Synthetic"), self.app]
        value = client.OutlookClientBase()
        self.assertEqual(ole32.CoInitializeEx.call_count, 2)
        self.assertEqual(ole32.CoUninitialize.call_count, 1)
        value.release()
        self.assertEqual(ole32.CoUninitialize.call_count, 2)

    def test_failed_coinitialize_does_not_uninitialize_unowned_apartment(self):
        ole32.CoInitializeEx.side_effect = OSError("Synthetic apartment error")
        with self.assertRaises(RuntimeError):
            client.OutlookClientBase()
        ole32.CoUninitialize.assert_not_called()

    def test_account_setup_failure_releases_successful_initialization(self):
        with patch.object(client.OutlookClientBase, "_get_default_account",
                          side_effect=ValueError("Synthetic account failure")):
            with self.assertRaisesRegex(ValueError, "Synthetic account failure"):
                client.OutlookClientBase()
        ole32.CoUninitialize.assert_called_once()

    def test_read_constructor_failure_cleans_up(self):
        with patch.object(client.ReadClient, "_initialize_read_client",
                          side_effect=ValueError("Synthetic folder failure")):
            with self.assertRaisesRegex(ValueError, "Synthetic folder failure"):
                client.ReadClient("fixture/Inbox")
        ole32.CoUninitialize.assert_called_once()

    def test_compose_constructor_failure_cleans_up(self):
        with patch.object(client.ComposeClient, "_initialize_compose_client", return_value=False):
            with self.assertRaisesRegex(RuntimeError, "ComposeClient"):
                client.ComposeClient()
        ole32.CoUninitialize.assert_called_once()
        self.app.CreateItem.assert_not_called()

    def test_calendar_constructor_failure_cleans_up(self):
        with patch.object(client.CalendarClient, "_initialize_calendar_client", return_value=False):
            with self.assertRaisesRegex(RuntimeError, "CalendarClient"):
                client.CalendarClient()
        ole32.CoUninitialize.assert_called_once()

    def test_release_drops_client_held_child_objects_before_uninitialize(self):
        value = client.OutlookClientBase()
        names = ("mail", "account_instance", "calendar_folder", "target_folder_instance",
                 "default_outlook_account_obj", "account_configurations", "configured_accounts",
                 "resolvable_mailboxes")
        for name in names:
            setattr(value, name, Mock())
        def check():
            self.assertTrue(all(getattr(value, name) is None for name in names))
            self.assertIsNone(value.outlook_app)
        ole32.CoUninitialize.side_effect = check
        value.release()
        ole32.CoUninitialize.assert_called_once()

    def test_wrong_thread_release_fails_without_dropping_references(self):
        value = client.OutlookClientBase()
        self.addCleanup(value.release)
        original = value.outlook_app
        with patch.object(connection.threading, "get_ident", return_value=-1):
            with self.assertRaisesRegex(RuntimeError, "creating thread"):
                value.release()
        self.assertIs(value.outlook_app, original)
        ole32.CoUninitialize.assert_not_called()

    def test_reinitializing_owned_client_does_not_nest_coinitialize(self):
        value = client.OutlookClientBase()
        self.addCleanup(value.release)
        self.assertTrue(value._initialize_outlook())
        ole32.CoInitializeEx.assert_called_once()

    def test_private_cache_repair_refuses_without_rebuild_or_delete(self):
        import shutil
        with patch.object(shutil, "rmtree") as remove:
            with self.assertRaisesRegex(RuntimeError, "not performed"):
                self.bare()._clear_com_cache()
        remove.assert_not_called()
        winclient.gencache.Rebuild.assert_not_called()

    def test_interrupted_initialization_also_balances_com(self):
        winclient.gencache.EnsureDispatch.side_effect = KeyboardInterrupt
        with self.assertRaises(KeyboardInterrupt):
            client.OutlookClientBase()
        ole32.CoUninitialize.assert_called_once()
