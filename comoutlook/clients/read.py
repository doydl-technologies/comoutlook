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

from comoutlook._core import dates as _dates
from comoutlook._core.dates import range_boundary
from comoutlook._mail.collection import collect
from comoutlook._mail.results import olookFiltered
from comoutlook.clients.base import OutlookClientBase


class ReadClient(OutlookClientBase):
    """
    Read the default Inbox or select a mailbox and folder by path.
    Example path: account@example.com/Sent Items
    """
    def __init__(self, parent_folder_path=None):
        if parent_folder_path is not None:
            parent_folder_path = self._text_path(parent_folder_path)
        super().__init__(include_stores=True)
        try:
            self.mode = "read"

            self.parent_folder_path = (
                self._to_nt_path(parent_folder_path) if parent_folder_path is not None else None
            )

            self.mailbox_name = None
            self.target_folder = None
            self.target_folder_instance = None
            self.initialized = False        

            self._initialize_read_client()
        except BaseException:
            self.release()
            raise

    def _initialize_read_client(self):
        """
        Parse the parent_folder_path into mailbox + final folder,
        then retrieve that folder (and only that folder).
        """
        try:
            if self.parent_folder_path is None:
                folder = self._default_folder(6)
                self.parent_folder_path = folder.FolderPath
            else:
                folder = self._get_folder_from_path(self.parent_folder_path)
            self.mailbox_name, self.target_folder, _ = self._parse_full_path(folder.FolderPath)
            self.target_folder_instance = folder
            self.initialized = True
        except Exception:
            self.initialized = False
            raise

    def _get_folder_from_path(self, path_str):
        """
        Given a full path (like '/sample.dude@outlook.com/Sent Items/SubFolder'),
        step through each folder, retrieving only the final one.

        Returns a COM object for the requested Outlook folder or raises FileNotFoundError.
        """
        path_str = self._to_nt_path(path_str).strip("\\/")
        segments = path_str.split("\\")
        if any(not part.strip() for part in segments):
            raise ValueError("Empty path segments.")

        mailbox_name, *subfolders = segments
        if not subfolders:
            return self._default_folder(6, mailbox_name)

        self._reject_path_collision(path_str)
        current_folder = self._get_mailbox_root(mailbox_name)
        for index, sub_name in enumerate(subfolders):
            current_folder = self._unique_child(current_folder, sub_name, subfolders[index + 1:])
        return current_folder

    @property
    def email_items(self):
        """Return the target folder COM instance's Items representing the email messages.

        This property provides access to the collection of email items from the configured folder.
        """
        self._require_active()
        return self.target_folder_instance.Items

    def collect(self, **kwargs):
        """
        Collect messages or attachments from the selected Outlook folder.

        ### How It Works:
        1. **Sorting (Optional)** - If sorting is needed, it must be applied first.
        2. **Restrict Filters (Optional)** - These filters reduce the number of messages using Outlook's built-in `Restrict` method.
        3. **Advanced Filters (Optional)** - More flexible filtering methods applied after restriction.

        ---
        ### Parameters:
        #### Sorting Options:
        - **`sort_field` (str, optional):** Field to sort by, such as `"ReceivedTime"`, `"SentOn"`, `"Subject"`, etc.
        - **`sort_order` (str, optional):** `"asc"` (ascending) or `"desc"` (descending).

        #### Restrict Filters (Optional):
        - **`date_field` (str, optional):** Field to filter by, like `"ReceivedTime"` (default), `"LastModificationTime"`, or `"CreationTime"`.
        - **`start_date` (str, datetime, optional):** Lower bound for date filtering (e.g., `"2023-01-01"`).
        - **`end_date` (str, datetime, optional):** Upper bound for date filtering (e.g., `"2025-01-01"`).
        - **`has_attachments` (bool, optional):** `True` (messages with attachments) or `False` (messages without attachments).
        - **`is_read` (bool, optional):** `True` (only read messages) or `False` (only unread messages).
        - **`importance_level` (int, optional):** Filter by importance (`0` = Low, `1` = Normal, `2` = High).
        - **`subject_filter` (str | list, optional):** Keyword(s) to match in the subject.
        - **`categories_filter` (str | list, optional):** Filter by assigned categories.
        - **`message_class` (str, optional):** Filter by Outlook message type (e.g., `"IPM.Note"` for emails).
        - **`body_keywords` (str | list, optional):** Keyword(s) to search for in the email body.

        #### Advanced Filters (Optional):
        ##### **Filter by Email Addresses:**
        - **`filter_by_addresses` (bool, optional):** Enable filtering by email addresses.
        - **`to_addresses` (str | list, optional):** Match emails sent to specific addresses.
        - **`cc_addresses` (str | list, optional):** Match emails CC'd to specific addresses.
        - **`bcc_addresses` (str | list, optional):** Match emails BCC'd to specific addresses.
        - **`sender_addresses` (str | list, optional):** Match emails sent from specific addresses.
        - **`partial_email_match` (bool, optional):** If `True`, checks if addresses contain the filter string (instead of an exact match).

        ##### **Filter by Names (Sender, Received By, etc.):**
        - **`filter_by_names` (bool, optional):** Enable filtering by display names.
        - **`sender_name` (str, optional):** Match emails sent by a specific sender.
        - **`received_by_name` (str, optional):** Match emails received by a specific recipient.
        - **`received_on_behalf_of_name` (str, optional):** Match emails received on behalf of another user.
        - **`sent_on_behalf_of_name` (str, optional):** Match emails sent on behalf of another user.
        - **`partial_name_match` (bool, optional):** If `True`, checks if names contain the filter string.

        ##### **Filter by Attachments:**
        - **`filter_attachments` (bool, optional):** Enable filtering based on attachment properties.
        - **`min_attachments` (int, optional):** Minimum number of attachments a message must have.
        - **`max_attachments` (int, optional):** Maximum number of attachments a message can have.
        - **`attachment_file_name` (str, optional):** Filter attachments by file name.
        - **`attachment_partial_name_match` (bool, optional):** If `True`, matches attachments containing the file name instead of an exact match.
        - **`attachment_extension` (str, optional):** Filter by file extension (e.g., `".pdf"`).
        - **`attachment_min_size` (int, optional):** Minimum attachment size (in bytes).
        - **`attachment_max_size` (int, optional):** Maximum attachment size (in bytes).
        - **`attachment_mime_type` (str, optional):** Filter by MIME type (e.g., `"application/pdf"`).
        - **`attachment_return_mode` (str, optional):** Determines what is returned:  
          - `"both"` (default) - Returns `(MailItem, Attachment)` pairs.  
          - `"attachment"` - Returns a list of attachments only.  
          - `"mail"` - Returns matching messages once each. Count-only criteria can include messages without attachments.

        ---
        ### Returns:
        - If `filter_attachments = False`:  
          Returns a materialized olookFiltered list wrapper. It does not expose COM Restrict.
        - If `filter_attachments = True`:  
          - `"both"` → A list of tuples `(MailItem, Attachment)`.
          - `"attachment"` → A list of attachments.
          - `"mail"` → A list of MailItems.

        ---
        ### Example Usage:
        #### 1) Retrieve all emails sorted by received time (newest first):
        messages = read_client.collect(sort_field="ReceivedTime", sort_order="desc")
        """
        self._require_active()
        # Freeze relative bounds before querying so later deletion uses the same dates.
        anchor = _dates.datetime.now() if any(isinstance(kwargs.get(k), str) for k in ("start_date", "end_date")) else None
        for field in ("start_date", "end_date"):
            if field in kwargs:
                kwargs[field] = range_boundary(kwargs[field], end=field == "end_date", anchor=anchor)
        result = collect(self.email_items, **kwargs)
        attachment_results = kwargs.get("filter_attachments") and kwargs.get(
            "attachment_return_mode", "both"
        ) != "mail"
        wrapped = olookFiltered(
            result,
            start_date=kwargs.get('start_date'),
            end_date=kwargs.get('end_date'),
            date_field=kwargs.get('date_field'),
            empty_result_type="attachment" if attachment_results else "mail",
        )
        setattr(wrapped, "owner", self)
        return wrapped

    def __dir__(self):
        default_attrs = [f for f in super().__dir__() if f.startswith("__") and f.endswith("__")]
        public_attrs = [
            "mode", "default_outlook_account_name",
            "parent_folder_path", "mailbox_name", "target_folder", 
            "release",
        ]
        if self.initialized:
            public_attrs.append("email_items")
            public_attrs.append("collect")              
        return sorted(set(default_attrs + public_attrs))
