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

from datetime import datetime as dt, timedelta
import re

from comoutlook._core.dates import DateWindow
from comoutlook._mail.recipients import (
    _get_sender_email,
    _match_any_email_in_list,
    _match_any_string,
    _normalize_filter,
    _recipient_groups,
    _to_lower_list,
)
from comoutlook._mail.validation import _nonnegative, _require_booleans, _require_criteria


def _toggle_brackets(text, brackets=False):
    """
    Modify the given text by either adding or removing square brackets.

    This function normalizes the whitespace in the input text and then, based on
    the 'brackets' flag, either ensures the text is enclosed in square brackets
    or removes the outer square brackets if they are present.

    Parameters:
        text (str): The input string to be modified.
        brackets (bool): If True, ensure that the text starts with '[' and ends
                         with ']'. If False, remove the outer brackets if they exist.

    Returns:
        str: The modified text with added or removed square brackets as specified.
    """
    def add(s):
        """
        Ensure that the text starts with '[' and ends with ']'.
        If either bracket is missing, add it.
        """
        s = re.sub(r'^(?!\[)', '[', s)
        s = re.sub(r'(?<!\])$', ']', s)
        return s

    def remove(s):
        """
        If the input text starts with '[' and ends with ']', remove them.
        Otherwise, return the original text.
        """
        match = re.match(r'^\[(.*)\]$', s)
        if match:
            return match.group(1)
        return s
       
    if not isinstance(text, str):
        raise ValueError("Field name must be a string.")
    text = " ".join(text.split())
    if brackets:
        return add(text)
    else:
        return remove(text)


def sort_mail_items(mail_items, sort_field=None, order=None):
    """
    Sort an Outlook Items collection based on a specified property, by default [ReceivedTime].

    This function sorts mail items by the provided sort_field in either descending order
    (newest first) or ascending order (oldest first), depending on the order parameter.

    If either sort_field or order is None, sorting is skipped and the original collection is returned.

    Features:
      - Validates that mail_items is not None and supports the 'Sort' method.
      - Accepts an optional sort_field parameter, allowing sorting on other fields.
      - Normalizes the order parameter (removing extra spaces and converting to lowercase).
      - Raises a ValueError if an invalid sort_field or order is provided.

    Valid sort_field values (without brackets) are:
      - ReceivedTime
      - SentOn
      - Subject
      - Importance
      - Size
      - LastModificationTime
      - CreationTime

    :param mail_items: An Outlook Items collection (e.g., folder.Items) to be sorted.
    :param sort_field: A string representing the field to sort by (e.g., "ReceivedTime", "SentOn").
                       If None, no sorting is performed.
    :param order:      A string indicating the sort order. Acceptable values are:
                       - Descending: "desc", "d", "descending" (default)
                       - Ascending: "asc", "a", "ascending"
                       If None, no sorting is performed.
    :return: The sorted Outlook Items collection, or the original collection if sorting is skipped.
    :raises ValueError: If mail_items is invalid, or if sort_field or order are not recognized.
    """
    if sort_field is None or order is None:
        return mail_items    
    
    valid_fields = ["ReceivedTime", "SentOn", "Subject", "Importance", "Size", "LastModificationTime", "CreationTime"]

    if mail_items is None or not hasattr(mail_items, "Sort"):
        raise ValueError("Invalid mail_items collection provided; it must support the 'Sort' method.")

    try:
        order_lower = order.lower().strip()
    except Exception as e:
        raise ValueError(f"Invalid order parameter: {order}") from e

    if order_lower in {"desc", "d", "descending"}:
        sort_descending = True
    elif order_lower in {"asc", "a", "ascending"}:
        sort_descending = False
    else:
        raise ValueError("Invalid sort order. Use 'asc' for ascending or 'desc' for descending.")

    sort_field_normalized = _toggle_brackets(sort_field, brackets=False)
    field_match = next((f for f in valid_fields if f.lower() == sort_field_normalized.lower()), None)
    if not field_match:
        raise ValueError(f"Invalid sort field: '{sort_field}'. Valid fields are: {', '.join(valid_fields)}")
    sort_field_formatted = _toggle_brackets(sort_field_normalized, brackets=True)

    mail_items.Sort(sort_field_formatted, sort_descending)
    return mail_items


def _date_field(field):
    requested = _toggle_brackets("ReceivedTime" if field is None else field)
    fields = ("ReceivedTime", "LastModificationTime", "CreationTime")
    field = next((name for name in fields if name.lower() == requested.lower()), None)
    if field is None:
        raise ValueError(f"Invalid field: '{requested}'. Valid fields are: {', '.join(fields)}")
    return field


def restrict_messages_by_date(mail_items, field="ReceivedTime", start=None, end=None):
    """Restrict Outlook items by local time, refining sub-minute bounds lazily."""
    if start is None and end is None:
        return mail_items

    field = _date_field(field)
    window = DateWindow(start, end)
    lower, upper = window.query_start, window.query_end
    # Jet can return an empty set for valid 1601 boundaries. Keep any
    # supported opposite bound and refine the historical side in Python.
    historical = any(x is not None and x.year <= 1601 for x in (lower, upper))
    if lower is not None and lower.year <= 1601:
        lower = None
    if upper is not None and upper.year <= 1601:
        upper = None
    clauses = []
    # Jet date literals have minute precision. Keep the entire boundary minute
    # whenever truncation would otherwise discard a valid result.
    if lower is not None:
        clauses.append(f"[{field}] >= '{lower:%m/%d/%Y %I:%M %p}'")
    if upper is not None:
        if upper.second or upper.microsecond:
            if upper < dt.max.replace(second=0, microsecond=0):
                next_minute = upper.replace(second=0, microsecond=0) + timedelta(minutes=1)
                clauses.append(f"[{field}] < '{next_minute:%m/%d/%Y %I:%M %p}'")
        else:
            clauses.append(f"[{field}] <= '{upper:%m/%d/%Y %I:%M %p}'")

    candidates = mail_items.Restrict(" AND ".join(clauses)) if clauses else mail_items
    precise_start = lower is not None and (lower.second or lower.microsecond)
    precise_end = upper is not None and upper.time() != dt.max.time() and (upper.second or upper.microsecond)
    if not historical and not window.refine and not precise_start and not precise_end:
        return candidates

    return (item for item in candidates if window.matches(item, field))


def restrict_messages_by_attachments(mail_items, attachments=True):
    """
    Filter an Outlook Items collection based on the presence or absence of attachments.

    This function applies a DASL filter using the MAPI property
    "urn:schemas:httpmail:hasattachment", which indicates whether a message has attachments.
    
    - If attachments is True, only messages with attachments are returned.
    - If attachments is False, only messages without attachments are returned.

    The filter is applied using the Restrict method of the provided mail_items collection.

    :param mail_items: An Outlook Items collection (e.g., from folder.Items).
    :param attachments: Boolean flag indicating the desired attachment state:
                        True for messages with attachments,
                        False for messages without attachments.
    :return: A restricted Outlook Items collection filtered by the attachments criterion.
    """
    _require_booleans(attachments=attachments)
    if attachments:
        filter_str = '@SQL="urn:schemas:httpmail:hasattachment" = true'
    else:
        filter_str = '@SQL="urn:schemas:httpmail:hasattachment" = false'
    return mail_items.Restrict(filter_str)


def restrict_messages_by_read_status(mail_items, is_read=True):
    """
    Restrict an Outlook Items collection based on read/unread status.

    This function applies a filter on the "UnRead" property of mail items:
      - If is_read=True, it returns messages that have been read (i.e., UnRead = false).
      - If is_read=False, it returns messages that are unread (i.e., UnRead = true).

    :param mail_items: An Outlook Items collection (e.g., folder.Items).
    :param is_read:       Boolean flag indicating the desired status:
                       True for read messages,
                       False for unread messages.
    :return:           A restricted Outlook Items collection matching the specified read/unread status.
    """
    _require_booleans(is_read=is_read)
    if is_read:
        return mail_items.Restrict("[UnRead] = false")
    else:
        return mail_items.Restrict("[UnRead] = true")


def restrict_messages_by_importance(mail_items, importance_level=0):
    """
    Restrict an Outlook Items collection based on message importance.

    This function applies a DASL filter to an Outlook Items collection to return only
    those messages that match the specified importance level. It uses the MAPI property
    "http://schemas.microsoft.com/mapi/proptag/0x00170003" to determine the importance.

    Accepted importance levels:
      - Low    = 0
      - Normal = 1
      - High   = 2

    :param mail_items: An Outlook Items collection (e.g., folder.Items).
    :param importance_level: Integer indicating the importance level (default is 0 for Low).
                             Use 1 for Normal and 2 for High.
    :return: A restricted Outlook Items collection containing messages with the specified importance level.
    """
    importance_level = _nonnegative(importance_level, "importance_level")
    if importance_level not in (0, 1, 2):
        raise ValueError("importance_level must be 0, 1 or 2.")
    filter_string = f"@SQL=\"http://schemas.microsoft.com/mapi/proptag/0x00170003\" = {importance_level}"
    return mail_items.Restrict(filter_string)


def _restriction_text(value):
    values = value if isinstance(value, list) else [value]
    if not values or any(not isinstance(text, str) or "\x00" in text or not text.strip() for text in values):
        raise ValueError("Search filters require a nonempty string or list of nonempty strings.")
    return [text.replace("'", "''") for text in values]


def restrict_messages_by_subject(mail_items, subject_filter):
    """Match any supplied subject keyword using Outlook's DASL restriction."""
    parts = [f'"urn:schemas:httpmail:subject" LIKE \'%{text}%\''
             for text in _restriction_text(subject_filter)]
    return mail_items.Restrict("@SQL=" + " OR ".join(parts))


def restrict_messages_by_categories(mail_items, categories):
    """Match any supplied category using Outlook's Jet restriction."""
    parts = [f"[Categories] = '{text}'" for text in _restriction_text(categories)]
    return mail_items.Restrict(" OR ".join(parts))


def restrict_messages_by_messageClass(mail_items, msgClassID):
    return mail_items.Restrict(_message_class_filter(msgClassID))


def _message_class_filter(msgClassID):
    """
    Restrict an Outlook Items collection based on the MessageClass property.

    The MessageClass property determines the form used to display an item.
    This function filters mail items by checking if their MessageClass matches the specified msgClassID.
    It uses a predefined set of valid MessageClass IDs. If the provided msgClassID is not found in the
    valid set, a ValueError is raised.

    Valid MessageClass IDs include:
      - IPM.Activity:                         Journal entries
      - IPM.Appointment:                      Appointments
      - IPM.Contact:                          Contacts
      - IPM.DistList:                         Distribution lists
      - IPM.Document:                         Documents
      - IPM.OLE.Class:                        Exception item of a recurrence series
      - IPM:                                  Items for which the specified form cannot be found
      - IPM.Note:                             Email messages
      - IPM.Note.IMC.Notification:            Reports from the Internet Mail Connect (the Exchange Server gateway to the Internet)
      - IPM.Note.Rules.OofTemplate.Microsoft: Out-of-office templates
      - IPM.Post:                             Posting notes in a folder
      - IPM.StickyNote:                       Creating notes
      - IPM.Recall.Report:                    Message recall reports
      - IPM.Outlook.Recall:                   Recalling sent messages from recipient Inboxes
      - IPM.Remote:                           Remote Mail message headers
      - IPM.Note.Rules.ReplyTemplate.Microsoft: Editing rule reply templates
      - IPM.Report:                           Reporting item status
      - IPM.Resend:                           Resending a failed message
      - IPM.Schedule.Meeting.Canceled:        Meeting cancellations
      - IPM.Schedule.Meeting.Request:         Meeting requests
      - IPM.Schedule.Meeting.Resp.Neg:        Responses to decline meeting requests
      - IPM.Schedule.Meeting.Resp.Pos:        Responses to accept meeting requests
      - IPM.Schedule.Meeting.Resp.Tent:       Responses to tentatively accept meeting requests
      - IPM.Note.Secure:                      Encrypted notes to other people
      - IPM.Note.Secure.Sign:                 Digitally signed notes to other people
      - IPM.Task:                             Tasks
      - IPM.TaskRequest.Accept:               Responses to accept task requests
      - IPM.TaskRequest.Decline:              Responses to decline task requests
      - IPM.TaskRequest:                      Task requests
      - IPM.TaskRequest.Update:               Updates to requested tasks

    :param mail_items: An Outlook Items collection (e.g., folder.Items).
    :param msgClassID: A string representing the MessageClass ID (e.g., "IPM.Note").
    :return: A restricted Outlook Items collection containing only items matching the specified MessageClass.
    :raises ValueError: If msgClassID is not found in the set of valid MessageClass IDs.
    """
    message_class_dict = {
        "IPM.Activity":                       {"description": "Journal entries"},
        "IPM.Appointment":                    {"description": "Appointments"},
        "IPM.Contact":                        {"description": "Contacts"},
        "IPM.DistList":                       {"description": "Distribution lists"},
        "IPM.Document":                       {"description": "Documents"},
        "IPM.OLE.Class":                      {"description": "Exception item of a recurrence series"},
        "IPM":                                {"description": "Items for which the specified form cannot be found"},
        "IPM.Note":                           {"description": "Email messages"},
        "REPORT.IPM.Note.NDR":                {"description": "Non-delivery reports"},
        "IPM.Note.IMC.Notification":          {"description": "Reports from the Internet Mail Connect (the Exchange Server gateway to the Internet)"},
        "IPM.Note.Rules.OofTemplate.Microsoft": {"description": "Out-of-office templates"},
        "IPM.Post":                           {"description": "Posting notes in a folder"},
        "IPM.StickyNote":                     {"description": "Creating notes"},
        "IPM.Recall.Report":                  {"description": "Message recall reports"},
        "IPM.Outlook.Recall":                 {"description": "Recalling sent messages from recipient Inboxes"},
        "IPM.Remote":                         {"description": "Remote Mail message headers"},
        "IPM.Note.Rules.ReplyTemplate.Microsoft": {"description": "Editing rule reply templates"},
        "IPM.Report":                         {"description": "Reporting item status"},
        "IPM.Resend":                         {"description": "Resending a failed message"},
        "IPM.Schedule.Meeting.Canceled":      {"description": "Meeting cancellations"},
        "IPM.Schedule.Meeting.Request":       {"description": "Meeting requests"},
        "IPM.Schedule.Meeting.Resp.Neg":      {"description": "Responses to decline meeting requests"},
        "IPM.Schedule.Meeting.Resp.Pos":      {"description": "Responses to accept meeting requests"},
        "IPM.Schedule.Meeting.Resp.Tent":     {"description": "Responses to tentatively accept meeting requests"},
        "IPM.Note.Secure":                    {"description": "Encrypted notes to other people"},
        "IPM.Note.Secure.Sign":               {"description": "Digitally signed notes to other people"},
        "IPM.Task":                           {"description": "Tasks"},
        "IPM.TaskRequest.Accept":             {"description": "Responses to accept task requests"},
        "IPM.TaskRequest.Decline":            {"description": "Responses to decline task requests"},
        "IPM.TaskRequest":                    {"description": "Task requests"},
        "IPM.TaskRequest.Update":             {"description": "Updates to requested tasks"}
    }
    if not isinstance(msgClassID, str):
        raise ValueError("MessageClass ID must be a string.")
    valid_class_ids = list(message_class_dict.keys())
    classID_match = next((msgID for msgID in valid_class_ids if msgID.lower() == msgClassID.lower()), None)
    if not classID_match:
        raise ValueError(f"Invalid MessageClass ID: {msgClassID}. Valid values are: {', '.join(valid_class_ids)}")
    filter_string = f"[MessageClass] = '{msgClassID}'"
    return filter_string


def restrict_messages_by_body(mail_items, body_keywords):
    """Match any supplied body keyword using Outlook's DASL restriction."""
    parts = [f'"urn:schemas:httpmail:textdescription" LIKE \'%{text}%\''
             for text in _restriction_text(body_keywords)]
    return mail_items.Restrict("@SQL=" + " OR ".join(parts))


def filter_messages_by_addresses(
    messages, to_addresses=None, cc_addresses=None, bcc_addresses=None,
    sender_addresses=None, partial_match=False
):
    _require_booleans(partial_match=partial_match)
    _require_criteria("address", to_addresses, cc_addresses, bcc_addresses, sender_addresses)
    return list(_iter_messages_by_addresses(
        messages, to_addresses, cc_addresses, bcc_addresses, sender_addresses, partial_match
    ))


def _iter_messages_by_addresses(
    messages,
    to_addresses=None,
    cc_addresses=None,
    bcc_addresses=None,
    sender_addresses=None,
    partial_match=False
):
    """
    Filter an Outlook Items collection (MailItem objects) by matching To, CC, BCC, 
    and/or Sender email addresses. Uses helper functions to resolve Exchange (EX) addresses
    into actual SMTP addresses.

    :param messages: 
        An Outlook Items collection of MailItem objects (e.g., folder.Items).
    :param to_addresses: 
        (Optional) A string or list of strings to match against the 'To' recipients (SMTP addresses).
    :param cc_addresses:
        (Optional) A string or list of strings to match against the 'CC' recipients (SMTP addresses).
    :param bcc_addresses:
        (Optional) A string or list of strings to match against the 'BCC' recipients (SMTP addresses).
    :param sender_addresses:
        (Optional) A string or list of strings to match against the Sender's SMTP address.
    :param partial_match: 
        (Optional) Boolean indicating whether to do partial substring matching (True)
        or exact matching (False). Matching is case-insensitive in either case.
        Defaults to False (exact match).

    :return:
        A list of MailItem objects that match all specified filters. 
        If no messages match, returns an empty list.
    """
    if messages is None or not (hasattr(messages, "__iter__") or hasattr(messages, "__getitem__")):
        raise ValueError("Invalid messages collection. Must be an Outlook Items collection.")
    
    to_filters = _normalize_filter(to_addresses)
    cc_filters = _normalize_filter(cc_addresses)
    bcc_filters = _normalize_filter(bcc_addresses)
    sender_filters = _normalize_filter(sender_addresses)

    return _matching_addresses(messages, to_filters, cc_filters, bcc_filters, sender_filters, partial_match)


def _matching_addresses(messages, to_filters, cc_filters, bcc_filters, sender_filters, partial_match):
    for message in messages:
        if not hasattr(message, "Class") or message.Class != 43:  # 43 == olMail
            continue
        
        wanted = [i for i, filters in enumerate((to_filters, cc_filters, bcc_filters), 1) if filters]
        groups = _recipient_groups(message, wanted) if wanted else {}
        if to_filters and not _match_any_email_in_list(
            _to_lower_list(groups[1]), to_filters, partial_match
        ):
            continue
        if cc_filters and not _match_any_email_in_list(
            _to_lower_list(groups[2]), cc_filters, partial_match
        ):
            continue
        if bcc_filters and not _match_any_email_in_list(
            _to_lower_list(groups[3]), bcc_filters, partial_match
        ):
            continue
        if sender_filters:
            sender_email = (_get_sender_email(message) or "").lower()
            if not _match_any_string(sender_email, sender_filters, partial_match):
                continue
        yield message


def filter_messages_by_name(
    mail_items, sender_name=None, received_by_name=None,
    received_on_behalf_of_name=None, sent_on_behalf_of_name=None, partial_match=False
):
    _require_booleans(partial_match=partial_match)
    _require_criteria("name", sender_name, received_by_name, received_on_behalf_of_name,
                      sent_on_behalf_of_name)
    return list(_iter_messages_by_name(
        mail_items, sender_name, received_by_name, received_on_behalf_of_name,
        sent_on_behalf_of_name, partial_match
    ))


def _iter_messages_by_name(
    mail_items,
    sender_name=None,
    received_by_name=None,
    received_on_behalf_of_name=None,
    sent_on_behalf_of_name=None,
    partial_match=False
):
    """
    Filter Outlook MailItem objects based on various name-related properties:
      - SenderName
      - ReceivedByName
      - ReceivedOnBehalfOfName
      - SentOnBehalfOfName

    This function iterates through an Outlook Items collection, looking at each
    MailItem's name properties. If any of the specified filters are provided,
    the MailItem must match all active filters to be included in the result.

    By default, matching is case-insensitive and can be either exact or partial,
    depending on the 'partial_match' parameter.

    :param mail_items:
        An Outlook Items collection (e.g., folder.Items) containing MailItem objects.
    :param sender_name:
        (Optional) A string to filter by message.SenderName.
    :param received_by_name:
        (Optional) A string to filter by message.ReceivedByName.
    :param received_on_behalf_of_name:
        (Optional) A string to filter by message.ReceivedOnBehalfOfName.
    :param sent_on_behalf_of_name:
        (Optional) A string to filter by message.SentOnBehalfOfName.
    :param partial_match:
        (Optional) A boolean indicating whether to do partial (True) or exact (False) matching.
        Defaults to False (exact match).

    :return:
        A list of MailItem objects that match all the specified name filters.
        If no messages match, returns an empty list.

    :raises ValueError:
        If mail_items is invalid or not an Outlook Items collection.
    """
    if mail_items is None or not (hasattr(mail_items, "__iter__") or hasattr(mail_items, "__getitem__")):
        raise ValueError("Invalid mail_items provided. Must be an Outlook Items collection.")

    def normalize(value):
        return " ".join(value.lower().split()) if isinstance(value, str) else ""

    criteria = {}
    for key, value in (("SenderName", sender_name), ("ReceivedByName", received_by_name),
                       ("ReceivedOnBehalfOfName", received_on_behalf_of_name),
                       ("SentOnBehalfOfName", sent_on_behalf_of_name)):
        if value is not None:
            if not normalize(value):
                raise ValueError("Name filters require a nonempty string.")
            criteria[key] = normalize(value)

    def matches(message):
        if type(message).__name__ != "_MailItem" and getattr(message, "Class", None) != 43:
            return False
        for key, expected in criteria.items():
            actual = normalize(getattr(message, key, None))
            if not _match_any_string(actual, [expected], partial_match):
                return False
        return True

    return (message for message in mail_items if matches(message))
