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

import os
import re

from pywintypes import com_error


def _checked(collection):
    """Do not infer uniqueness from a truncated COM enumerator."""
    count = getattr(collection, "Count", None)
    rows = list(collection)
    if isinstance(count, int) and (count != len(rows) or collection.Count != count):
        raise RuntimeError("Outlook collection changed during enumeration.")
    return rows


def _label(value):
    """Case-insensitive matching without expanding a character into several."""
    return "".join(lower if len(lower := ch.lower()) == 1 else ch for ch in value)


def _identity(value):
    if not isinstance(value, str) or not value.strip():
        raise ValueError("Cannot verify Outlook identity.")
    return value.upper() if re.fullmatch("[0-9a-fA-F]+", value) else value


def _distinct_folders(matches):
    """Collapse aliases only when both identifiers establish the same folder."""
    if len(matches) < 2:
        return matches
    unique = {}
    for folder in matches:
        key = (_identity(getattr(folder, "StoreID", None)),
               _identity(getattr(folder, "EntryID", None)))
        unique.setdefault(key, folder)
    return list(unique.values())


def _verify_store(folder, store):
    actual = getattr(folder, "StoreID", None)
    expected = getattr(store, "StoreID", None)
    if actual is not None and expected is not None and _identity(actual) != _identity(expected):
        raise ValueError("Outlook returned a folder from another store.")
    return folder


class _NoMailbox(FileNotFoundError):
    """Only a completed search can authorize a root-only fallback."""


class FolderMixin:
    def _reject_path_collision(self, path, accounts=None):
        """A slash-bearing identity must not silently become a shorter mailbox."""
        text = path.strip("\\/").replace("\\", "/").lower()
        if "/" not in text:
            return
        if accounts is None:
            accounts = getattr(self, "account_configurations", None)
            if not accounts:
                return
            accounts = accounts[0]["Accounts"] + [
                {"MailboxName": store.DisplayName} for store in _checked(self.mapi_namespace.Stores)
            ]
        for row in accounts:
            for field in ("MailboxName", "MailboxEmail"):
                label = (row.get(field) or "").lower().replace("\\", "/")
                if "/" in label and (text == label or text.startswith(label + "/")):
                    raise ValueError("Ambiguous mailbox path. Use a unique mailbox identifier.")

    def _resolve_mailbox_store(self, mailbox):
        key = _label(mailbox)
        if not key.strip():
            raise ValueError("Mailbox cannot be blank.")
        matches = []
        for entry in self.account_configurations[0]["Accounts"]:
            if key in (_label(entry["MailboxName"] or ""), _label(entry["MailboxEmail"] or "")):
                store = entry["MailboxObject"].DeliveryStore
                matches.append(store)
        for store in _checked(self.mapi_namespace.Stores):
            if _label(store.DisplayName) == key:
                matches.append(store)
        if not matches and mailbox.strip() != mailbox and "@" in mailbox:
            return self._resolve_mailbox_store(mailbox.strip())
        if not matches:
            raise _NoMailbox("Mailbox not found in Outlook.")
        return self._verified_store(matches)

    @staticmethod
    def _verified_store(matches):
        """Validate separate wrappers before treating them as one mailbox."""
        stores = {id(store): store for store in matches}
        keys = {_identity(getattr(store, "StoreID", None)) for store in stores.values()}
        if len(keys) != 1:
            raise ValueError("Mailbox is ambiguous.")
        if len(stores) > 1:
            key = keys.pop()
            roots = set()
            for store in stores.values():
                root = store.GetRootFolder()
                if _identity(getattr(root, "StoreID", None)) != key:
                    raise ValueError("Store and root folder identities conflict.")
                entry = getattr(root, "EntryID", None)
                if entry is not None:
                    roots.add(_identity(entry))
            if len(roots) > 1:
                raise ValueError("Matching stores have conflicting root folders.")
        return next(iter(stores.values()))

    def _checked_root(self, mailbox, store):
        roots = [f for f in _checked(getattr(self.mapi_namespace, "Folders", ()))
                 if _label(f.Name or "") == _label(mailbox)]
        roots = _distinct_folders(roots)
        if len(roots) > 1:
            raise ValueError("Mailbox is ambiguous.")
        if roots and store is not None:
            if _identity(getattr(roots[0], "StoreID", None)) != _identity(store.StoreID):
                raise ValueError("Mailbox conflicts with an Outlook root folder.")
        return roots[0] if roots else None

    def _get_mailbox_root(self, mailbox):
        try:
            store = self._resolve_mailbox_store(mailbox)
        except _NoMailbox:
            root = self._checked_root(mailbox, None)
            if root is None:
                raise
            return root
        self._checked_root(mailbox, store)
        return _verify_store(store.GetRootFolder(), store)

    def _default_folder(self, kind, mailbox=None):
        if mailbox is None:
            folder = self.mapi_namespace.GetDefaultFolder(kind)
            try:
                store = self.mapi_namespace.Session.DefaultStore
            except (AttributeError, com_error):
                return folder
        else:
            try:
                store = self._resolve_mailbox_store(mailbox)
            except _NoMailbox:
                if kind != 9:
                    raise
                root = self._checked_root(mailbox, None)
                if root is None:
                    raise
                key = _identity(getattr(root, "StoreID", None))
                stores = [candidate for candidate in _checked(self.mapi_namespace.Stores)
                          if _identity(candidate.StoreID) == key]
                store = self._verified_store(stores)
            self._checked_root(mailbox, store)
            folder = store.GetDefaultFolder(kind)
        return _verify_store(folder, store)

    @staticmethod
    def _unique_child(folder, name, remaining=()):
        children = _checked(folder.Folders)
        key = _label(name)
        if remaining:
            path = _label("/".join((name, *remaining)))
            for child in children:
                label = _label(child.Name)
                if "/" in label and (path == label or path.startswith(label + "/")):
                    raise ValueError("Ambiguous Outlook subfolder path.")
        matches = [child for child in children if _label(child.Name) == key]
        if not matches:
            raise FileNotFoundError("Outlook subfolder not found.")
        matches = _distinct_folders(matches)
        if len(matches) != 1:
            raise ValueError("Ambiguous Outlook subfolder.")
        child = _verify_store(matches[0], folder)
        parent_id = getattr(folder, "EntryID", None)
        if isinstance(parent_id, str):
            actual = getattr(getattr(child, "Parent", None), "EntryID", None)
            if actual is not None and _identity(actual) != _identity(parent_id):
                raise ValueError("Outlook folder changed parents.")
        return child

    @staticmethod
    def _text_path(value):
        path = os.fspath(value)
        if not isinstance(path, str):
            raise TypeError("Outlook folder paths must be text.")
        return path

    def _to_posix_path(self, path_str):
        """
        Replace all backslashes with forward slashes and merge multiple slashes 
        into one.
        """
        path_str = str(path_str)
        replaced = path_str.replace('\\', '/')
        chars = ''
        previous_char = ''
        for i in replaced:
            if i == '/' and previous_char == '/':
                continue
            else:
                chars += i
                previous_char = i
        return chars
       
    def _to_nt_path(self, path_str):
        """
        Normalize the path string by replacing forward slashes with backslashes,
        collapsing multiple backslashes, and ensuring a double-backslash prefix.
        """
        path_str = self._text_path(path_str)
        replaced = path_str.replace("/", "\\")
        chars = ""
        previous_char = ""
        for i in replaced:
            if i == "\\" and previous_char == "\\":
                continue
            else:
                chars += i
                previous_char = i
        return "\\\\" + chars.lstrip("\\")

    def _parse_full_path(self, path_str):
        """
        Parse a full folder path string into its components.

        For example, given a path like:
            '\\mailboxName\\SomeFolder\\NestedFolder'
        the method returns a tuple with:
            - mailbox_name: 'mailboxName'
            - final_folder_name: 'NestedFolder'
            - parent_folder_reconstructed: '\\mailboxName\\SomeFolder'

        If the path has only one segment, it is treated as the mailbox name and "Inbox" is assumed.
        
        :param path_str: The full path string.
        :return: A tuple (mailbox_name, final_folder_name, parent_folder_path)
        :raises ValueError: If the path string cannot be parsed.
        """
        path_str = self._to_nt_path(path_str).strip()
        segments = [seg for seg in path_str.split("\\") if seg.strip()]

        if not segments:
            raise ValueError(f"Cannot parse mailbox/folder from empty path '{path_str}'.")

        mailbox_name = segments[0]
        if len(segments) == 1:
            return mailbox_name, "Inbox", None
        else:
            final_folder = segments[-1]
            middle_segments = segments[:-1]
            parent_path = "\\" + "\\".join(middle_segments)
            return mailbox_name, final_folder, parent_path

