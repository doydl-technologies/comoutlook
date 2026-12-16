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

from itertools import islice
import sys

from comoutlook._core.dates import DateWindow
from comoutlook._mail.attachments import filter_attachments_in_messages
from comoutlook._mail.filters import (
    _date_field,
    _iter_messages_by_addresses,
    _iter_messages_by_name,
    _message_class_filter,
    _restriction_text,
    restrict_messages_by_attachments,
    restrict_messages_by_body,
    restrict_messages_by_categories,
    restrict_messages_by_date,
    restrict_messages_by_importance,
    restrict_messages_by_messageClass,
    restrict_messages_by_read_status,
    restrict_messages_by_subject,
    sort_mail_items,
)
from comoutlook._mail.recipients import _normalize_filter
from comoutlook._mail.validation import _nonnegative, _require_booleans, _require_criteria


def collect(
    mail_items,
    # --- Sorting options ---
    sort_field=None,
    sort_order=None,
    
    # --- Restrict options ---
    date_field=None,
    start_date=None,
    end_date=None,
    has_attachments=None,
    is_read=None,
    importance_level=None,
    subject_filter=None,
    categories_filter=None,
    message_class=None,
    body_keywords=None,
    
    # --- Client-side / additional filters ---
    filter_by_addresses=False,
    to_addresses=None,
    cc_addresses=None,
    bcc_addresses=None,
    sender_addresses=None,
    partial_email_match=False,
    
    filter_by_names=False,
    sender_name=None,
    received_by_name=None,
    received_on_behalf_of_name=None,
    sent_on_behalf_of_name=None,
    partial_name_match=False,
    
    filter_attachments=False,
    min_attachments=None,
    max_attachments=None,
    attachment_file_name=None,
    attachment_partial_name_match=False,
    attachment_extension=None,
    attachment_min_size=None,
    attachment_max_size=None,
    attachment_mime_type=None,
    attachment_return_mode="both",
    
    limit=None
):
    """
    Sort and filter an Outlook Items collection, then materialize matching results.

    STEPS:
      1. SORT (if sort_field and sort_order are provided).
      2. APPLY RESTRICTIONS (optional):
         - Date range (ReceivedTime, CreationTime, etc.).
         - Attachments (has_attachments).
         - Read/Unread status.
         - Importance level.
         - Subject filter (DASL).
         - Categories filter.
         - MessageClass filter.
         - Body keywords (DASL).
      3. ADDITIONAL/CLIENT-SIDE FILTERS (optional):
         - Filter by addresses (To, CC, BCC, Sender).
         - Filter by names (SenderName, ReceivedByName, etc.).
         - Filter by attachments with complex criteria (file name, extension, size, etc.).

    :param mail_items: 
        An Outlook Items collection (e.g., folder.Items).
    :param sort_field: 
        (Optional) Sort field such as "ReceivedTime", "SentOn", "Subject", etc.
        If None, sorting is skipped.
    :param sort_order: 
        (Optional) "asc" or "desc". If None, sorting is skipped.
    
    :param date_field:
        (Optional) e.g. "ReceivedTime" (default), "LastModificationTime", or "CreationTime".
        Used by restrict_messages_by_date if start_date or end_date is provided.
    :param start_date:
        (Optional) Lower bound for date filtering.
    :param end_date:
        (Optional) Upper bound for date filtering.
    :param has_attachments:
        (Optional) Boolean indicating whether to restrict to messages that have attachments (True)
        or do NOT have attachments (False). If None, skip this filter.
    :param is_read:
        (Optional) Boolean indicating read/unread filter. If None, skip.
    :param importance_level:
        (Optional) Integer 0=Low, 1=Normal, 2=High. If None, skip.
    :param subject_filter:
        (Optional) String or list of strings to filter by subject. If None, skip.
    :param categories_filter:
        (Optional) String or list of strings to filter by categories. If None, skip.
    :param message_class:
        (Optional) A valid MessageClass ID (e.g., "IPM.Note"). If None, skip.
    :param body_keywords:
        (Optional) A string or list of strings for body keyword filtering. If None, skip.
    
    :param filter_by_addresses:
        (Optional) Boolean to decide whether to apply filter_messages_by_addresses.
    :param to_addresses:
        (Optional) A string or list of strings for To recipients.
    :param cc_addresses:
        (Optional) A string or list of strings for CC recipients.
    :param bcc_addresses:
        (Optional) A string or list of strings for BCC recipients.
    :param sender_addresses:
        (Optional) A string or list of strings for Sender addresses.
    :param partial_email_match:
        (Optional) If True, do partial substring matching for addresses. Default False = exact match.
    
    :param filter_by_names:
        (Optional) Boolean to decide whether to apply filter_messages_by_name.
    :param sender_name:
        (Optional) Filter for SenderName property.
    :param received_by_name:
        (Optional) Filter for ReceivedByName property.
    :param received_on_behalf_of_name:
        (Optional) Filter for ReceivedOnBehalfOfName property.
    :param sent_on_behalf_of_name:
        (Optional) Filter for SentOnBehalfOfName property.
    :param partial_name_match:
        (Optional) If True, do partial substring matching for name fields. Default False = exact match.
    
    :param filter_attachments:
        (Optional) Boolean to decide whether to apply filter_attachments_in_messages.
    :param min_attachments:
        (Optional) Minimum number of attachments per message.
    :param max_attachments:
        (Optional) Maximum number of attachments per message.
    :param attachment_file_name:
        (Optional) Filter for attachment file name. 
    :param attachment_partial_name_match:
        (Optional) Whether to do partial substring matching on attachment file name. Default False = exact.
    :param attachment_extension:
        (Optional) Restrict to attachments with this file extension.
    :param attachment_min_size:
        (Optional) Minimum file size in bytes.
    :param attachment_max_size:
        (Optional) Maximum file size in bytes.
    :param attachment_mime_type:
        (Optional) MIME/Content Type for attachments.
    :param attachment_return_mode:
        (Optional) "both", "attachment", or "mail". Default is "both".

    :return:
        A list of the Outlook items that match the requested filters.

        With filter_attachments=True, attachment_return_mode selects message and
        attachment pairs ("both"), attachments ("attachment"), or messages ("mail").

    :raises:
        ValueError for invalid filter arguments or a reversed date range.
    """

    limit = _nonnegative(limit, "limit")

    _require_booleans(
        filter_by_addresses=filter_by_addresses, partial_email_match=partial_email_match,
        filter_by_names=filter_by_names, partial_name_match=partial_name_match,
        filter_attachments=filter_attachments,
        attachment_partial_name_match=attachment_partial_name_match,
    )
    if filter_by_addresses:
        _require_criteria("address", to_addresses, cc_addresses, bcc_addresses, sender_addresses)
    if filter_by_names:
        _require_criteria("name", sender_name, received_by_name, received_on_behalf_of_name,
                          sent_on_behalf_of_name)

    # Sort mutates Outlook Items. Validate criteria before that side effect.
    if sort_field is not None or sort_order is not None:
        for text in (subject_filter, categories_filter, body_keywords):
            if text is not None:
                _restriction_text(text)
        if filter_by_names:
            _iter_messages_by_name((), sender_name=sender_name, received_by_name=received_by_name,
                                   received_on_behalf_of_name=received_on_behalf_of_name,
                                   sent_on_behalf_of_name=sent_on_behalf_of_name)
        if filter_by_addresses:
            for addresses in (to_addresses, cc_addresses, bcc_addresses, sender_addresses):
                _normalize_filter(addresses)
        if filter_attachments:
            filter_attachments_in_messages(
                (), min_attachments=min_attachments, max_attachments=max_attachments,
                file_name=attachment_file_name, file_extension=attachment_extension,
                min_size=attachment_min_size, max_size=attachment_max_size,
                mime_type=attachment_mime_type, return_mode=attachment_return_mode, limit=0)
        if start_date is not None or end_date is not None:
            _date_field(date_field)
            DateWindow(start_date, end_date)
        if importance_level is not None and _nonnegative(importance_level, "importance_level") not in (0, 1, 2):
            raise ValueError("Invalid importance level.")
        for flag in (has_attachments, is_read):
            if flag is not None:
                _require_booleans(flag=flag)
        if message_class is not None:
            _message_class_filter(message_class)

    mail_items = sort_mail_items(mail_items, sort_field=sort_field, order=sort_order)
    

    
    if has_attachments is not None:
        mail_items = restrict_messages_by_attachments(mail_items, attachments=has_attachments)
    
    if is_read is not None:
        mail_items = restrict_messages_by_read_status(mail_items, is_read=is_read)
    
    if importance_level is not None:
        mail_items = restrict_messages_by_importance(mail_items, importance_level=importance_level)

    if subject_filter is not None:
        mail_items = restrict_messages_by_subject(mail_items, subject_filter)

    if categories_filter is not None:
        mail_items = restrict_messages_by_categories(mail_items, categories_filter)

    if message_class is not None:
        mail_items = restrict_messages_by_messageClass(mail_items, message_class)

    if body_keywords is not None:
        mail_items = restrict_messages_by_body(mail_items, body_keywords)

    # Apply the date restriction last because exact bounds can yield an iterator.
    if start_date is not None or end_date is not None:
        mail_items = restrict_messages_by_date(mail_items, field=date_field, start=start_date, end=end_date)

    # Client-side filters remain lazy so limits stop Outlook enumeration.
    mail_list = mail_items

    if filter_by_addresses:
        mail_list = _iter_messages_by_addresses(
            mail_list,
            to_addresses=to_addresses,
            cc_addresses=cc_addresses,
            bcc_addresses=bcc_addresses,
            sender_addresses=sender_addresses,
            partial_match=partial_email_match
        )

    if filter_by_names:
        mail_list = _iter_messages_by_name(
            mail_list,
            sender_name=sender_name,
            received_by_name=received_by_name,
            received_on_behalf_of_name=received_on_behalf_of_name,
            sent_on_behalf_of_name=sent_on_behalf_of_name,
            partial_match=partial_name_match
        )

    if filter_attachments:
        return filter_attachments_in_messages(
            mail_list,
            min_attachments=min_attachments,
            max_attachments=max_attachments,
            file_name=attachment_file_name,
            partial_name_match=attachment_partial_name_match,
            file_extension=attachment_extension,
            min_size=attachment_min_size,
            max_size=attachment_max_size,
            mime_type=attachment_mime_type,
            return_mode=attachment_return_mode,
            limit=limit,
        )
    if limit is None or limit > sys.maxsize:
        return list(mail_list)
    return list(islice(mail_list, limit))
