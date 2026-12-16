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

import re

from comoutlook._mail.recipients import _string_property
from comoutlook._mail.validation import _bounds, _nonnegative, _require_booleans


def filter_attachments_in_messages(
    mail_items,
    min_attachments=None,
    max_attachments=None,
    file_name=None,
    partial_name_match=False,
    file_extension=None,
    min_size=None,
    max_size=None,
    mime_type=None,
    return_mode="both",
    limit=None,
):
    """
    Filter Outlook mail items for attachments that meet various criteria.

    This function iterates over all items in a given Outlook Items collection and applies several
    filters to the attachments:
      - Attachment count limits (min_attachments, max_attachments) at the message level.
      - File name filtering (exact or partial match).
      - File extension filtering.
      - File size limits (in bytes).
      - MIME/Content Type filtering (using the MAPI property PR_ATTACH_MIME_TAG, if available).

    The return_mode argument controls the result type.
      - "both": Returns a list of tuples (message, attachment).
      - "attachment": Returns a list of attachments only.
      - "mail": Return each matching message once. Count-only filters can match zero attachments.

    :param mail_items: 
        An Outlook Items collection (e.g., folder.Items) containing MailItem objects.
    :param min_attachments: 
        (Optional) Minimum number of attachments a message must have to be considered.
    :param max_attachments: 
        (Optional) Maximum number of attachments a message can have to be considered.
    :param file_name: 
        (Optional) A string to filter attachment file names by. If partial_name_match is True, the file
        name must contain this substring; otherwise, it must match exactly.
    :param partial_name_match: 
        (Optional) Boolean indicating whether to perform a partial (True) or exact (False) match for file_name.
        Defaults to False.
    :param file_extension: 
        (Optional) A string specifying the file extension to match (e.g., ".pdf").
    :param min_size: 
        (Optional) Minimum file size in bytes.
    :param max_size: 
        (Optional) Maximum file size in bytes.
    :param mime_type: 
        (Optional) A string specifying the MIME/Content Type to match. Uses the MAPI property 
        "http://schemas.microsoft.com/mapi/proptag/0x370E001E" if available.
    :param return_mode: 
        (Optional) Determines the return type:
          - "both": (default) Return a list of (message, attachment) tuples.
          - "attachment": Return a list of attachments only.
          - "mail": Return a list of unique mail items (each mail item appears only once even if
                    multiple attachments match).
    :return: 
        A list filtered according to the specified criteria.
    :raises ValueError:
        If mail_items is invalid or if return_mode is not one of "both", "attachment", or "mail".
    """
    if mail_items is None or not (hasattr(mail_items, "__iter__") or hasattr(mail_items, "__getitem__")):
        raise ValueError("Invalid mail_items provided. Must be an Outlook Items collection.")

    if not isinstance(return_mode, str) or return_mode not in {"both", "attachment", "mail"}:
        raise ValueError("Invalid return_mode. Must be 'both', 'attachment', or 'mail'.")

    _require_booleans(partial_name_match=partial_name_match)
    limit = _nonnegative(limit, "limit")
    min_attachments, max_attachments = _bounds(min_attachments, max_attachments, "attachment count")
    min_size, max_size = _bounds(min_size, max_size, "attachment size")
    for name, value in (("file_name", file_name), ("file_extension", file_extension),
                        ("mime_type", mime_type)):
        if value is not None and (not isinstance(value, str) or not value.strip()):
            raise ValueError(f"{name} must be a nonempty string.")

    if file_extension is not None:
        file_extension = file_extension.strip()
        if not file_extension.startswith("."):
            file_extension = "." + file_extension

    results = []
    seen = set()
    if limit == 0:
        return results
    for message in mail_items:
        # Reports may have useful attachments, but cannot be returned as mail.
        if return_mode == "mail" and type(message).__name__ != "_MailItem":
            if getattr(message, "Class", None) != 43:
                continue
        attachments = getattr(message, "Attachments", None)
        attachment_count = getattr(attachments, "Count", None)
        if attachment_count is None:
            continue

        if min_attachments is not None and attachment_count < min_attachments:
            continue
        if max_attachments is not None and attachment_count > max_attachments:
            continue

        # Verify one message at a time before exposing any of its matches.
        parts = list(attachments)
        if len(parts) != attachment_count:
            raise RuntimeError("Incomplete Outlook attachment collection.")
        if (return_mode == "mail" and (min_attachments is not None or max_attachments is not None)
                and all(x is None for x in (file_name, file_extension, min_size, max_size, mime_type))):
            candidates = (None,)  # Count-only mail queries include zero-part messages.
        else:
            candidates = parts
        for attachment in candidates:
            if file_name is not None or file_extension is not None:
                attach_filename = str(getattr(attachment, "FileName", "") or "")
            
            if file_name is not None:
                if partial_name_match:
                    if file_name.lower() not in attach_filename.lower():
                        continue
                else:
                    if file_name.lower() != attach_filename.lower():
                        continue
            
            if file_extension is not None:
                if not attach_filename.lower().endswith(file_extension.lower()):
                    continue
            
            if min_size is not None or max_size is not None:
                attach_size = getattr(attachment, "Size", None)
                if type(attach_size) is not int or attach_size < 0:
                    continue
                if min_size is not None and attach_size < min_size:
                    continue
                if max_size is not None and attach_size > max_size:
                    continue
            
            if mime_type is not None:
                attachment_mime = _string_property(attachment, "370E")
                expected = mime_type.strip().lower()
                actual = (attachment_mime or "").strip().lower()
                if ";" not in expected:
                    actual = actual.partition(";")[0].strip()
                if actual != expected:
                    continue
            
            if return_mode == "mail":
                entry_id = getattr(message, "EntryID", None)
                key = id(message)
                if isinstance(entry_id, str) and entry_id.strip():
                    parent = getattr(message, "Parent", None)
                    store_id = getattr(parent, "StoreID", None)
                    if not store_id:
                        store_id = getattr(getattr(parent, "Store", None), "StoreID", None)
                    if isinstance(store_id, str) and store_id.strip():
                        key = tuple(x.upper() if re.fullmatch("[a-fA-F0-9]+", x) else x
                                    for x in (store_id, entry_id))
                if key not in seen:
                    seen.add(key)
                    results.append(message)
            elif return_mode == "attachment":
                results.append(attachment)
            else:
                results.append((message, attachment))
            if limit is not None and len(results) >= limit:
                return results
            if return_mode == "mail":
                break
    return results
