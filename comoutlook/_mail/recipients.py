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

from pywintypes import com_error

from comoutlook._mail.deletion import _mapi_not_found


def _normalize_filter(value):
    """
    Convert a potential string or list of strings into a list of lowercase strings.
    If value is None, returns an empty list (meaning no filter).
    """
    if value is None:
        return []
    if isinstance(value, str):
        values = [value]
    elif isinstance(value, (list, tuple, set, frozenset)):
        values = value
    else:
        raise ValueError("Email filters require a string or a collection of strings.")
    if not values or any(not isinstance(entry, str) or not entry.strip() for entry in values):
        raise ValueError("Email filters must contain nonempty strings.")
    return [entry.lower().strip() for entry in values]


def _to_lower_list(emails):
    """
    Convert either a single string or list of strings into a lowercase list.
    """
    if isinstance(emails, str):
        return [emails.lower()]
    return [e.lower() for e in emails]


def _match_any_email_in_list(email_list, filters, partial_match):
    """
    Check if any email in email_list matches any filter in filters.
    Set partial_match=True to match substrings.
    """
    for email in email_list:
        if _match_any_string(email, filters, partial_match):
            return True
    return False


def _match_any_string(target, filters, partial_match):
    """
    Returns True if `target` matches any string in `filters`.
    If partial_match is True, substring match (case-insensitive).
    Otherwise, exact match.
    """
    for f in filters:
        if partial_match:
            if f in target:
                return True
        else:
            if target == f:
                return True
    return False


def _get_recipient_emails(message, recipient_type):
    """
    Retrieve the email addresses for recipients of a specified type (To, CC, or BCC)
    from an Outlook message item.

    Outlook message properties such as message.To, message.CC, and message.BCC often 
    return the display names of recipients rather than their actual email addresses. This 
    can occur when the recipient is a contact or part of the user's organization (e.g., 
    "Samuel Doeseph" or "Doeseph, Samuel [USA]") instead of a direct email address.

    This function iterates over the Recipients collection and extracts the actual email 
    addresses for each recipient by checking if they are an Exchange (EX) type recipient or 
    not. For Exchange recipients, it uses the GetExchangeUser() method or falls back to 
    PropertyAccessor to obtain the primary SMTP address.

    Additionally, the function cleans the resulting list by removing entries that do not
    contain any alphanumeric characters (i.e., entries that are only punctuation or spaces).

    :param message: The Outlook MailItem object from which to extract recipient information.
    :param recipient_type: An integer (1 = To, 2 = CC, 3 = BCC) or a string ("To", "CC", "BCC")
                           indicating the type of recipient to extract.
    :return: A single email address (string) if only one is found, otherwise a list of email addresses.
    """
    type_map = {"to": 1, "cc": 2, "bcc": 3}
    if isinstance(recipient_type, str):
        recipient_type = type_map.get(recipient_type.lower())
        if recipient_type is None:
            raise ValueError("Invalid recipient type. Use 1, 2, 3 or 'To', 'CC', 'BCC'.")

    emails = _recipient_groups(message, {recipient_type})[recipient_type]
    return emails[0] if len(emails) == 1 else emails


def _recipient_groups(message, wanted):
    groups = {key: [] for key in wanted}
    for recipient in message.Recipients:
        kind = recipient.Type
        if kind not in groups:
            continue
        errors = []
        try:
            entry = recipient.AddressEntry
        except (AttributeError, com_error) as exc:
            _remember_lookup_error(errors, exc)
            entry = None
        address = _entry_address(entry, errors)
        if not address:
            address = _string_property(recipient, "39FE", errors)
        if not address:
            address = _address_field(recipient, "Address", errors)
        if errors and (not address or "@" not in address):
            raise RuntimeError("Cannot resolve Outlook recipient.") from errors[0]
        if address and any(ch.isalnum() for ch in address):
            groups[kind].append(address)
    return groups


def _remember_lookup_error(errors, exc):
    if errors is not None and isinstance(exc, com_error) and not _mapi_not_found(exc):
        errors.append(exc)


def _address_field(obj, name, errors=None):
    try:
        value = getattr(obj, name, None)
    except com_error as exc:
        _remember_lookup_error(errors, exc)
        return None
    return value.strip() if isinstance(value, str) and value.strip() else None


def _string_property(obj, tag, errors=None):
    for suffix in ("001E", "001F"):
        try:
            value = obj.PropertyAccessor.GetProperty(
                "http://schemas.microsoft.com/mapi/proptag/0x" + tag + suffix)
        except AttributeError:
            return None
        except com_error as exc:
            if errors is None and not _mapi_not_found(exc):
                raise
            _remember_lookup_error(errors, exc)
            continue
        if isinstance(value, str) and value.strip():
            return value.strip()
    return None


def _entry_address(entry, errors=None):
    if entry is None:
        return None
    kind = (_address_field(entry, "Type", errors) or "").upper()
    if kind == "EX":
        for getter in ("GetExchangeUser", "GetExchangeDistributionList"):
            try:
                primary = _address_field(getattr(entry, getter)(), "PrimarySmtpAddress", errors)
                if primary:
                    return primary
            except (AttributeError, com_error) as exc:
                _remember_lookup_error(errors, exc)
    address = _address_field(entry, "Address", errors)
    if address and "@" in address:
        return address
    return _string_property(entry, "39FE", errors)


def _get_sender_email(message):
    """Keep valid fallback addresses, surface unresolved provider failures."""
    errors = []
    try:
        sender = message.Sender
    except (AttributeError, com_error) as exc:
        _remember_lookup_error(errors, exc)
        sender = None
    address = _entry_address(sender, errors)
    if (not address or errors) and (_address_field(message, "SenderEmailType", errors) or "").upper() == "SMTP":
        address = _address_field(message, "SenderEmailAddress", errors) or address
    if not address and errors:
        raise RuntimeError("Cannot resolve the sender address via Outlook.") from errors[0]
    return address or _address_field(sender, "Address")
