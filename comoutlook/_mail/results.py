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

from comoutlook._core.types import is_mail_attachment, is_mail_item
from comoutlook._mail.deletion import DeletionMixin
from comoutlook._mail.exports import ExportMixin
from comoutlook._mail.filters import _date_field


class olookFiltered(ExportMixin, DeletionMixin, list):
    """
    A custom list subclass that carries additional metadata (identifier) and helper methods.
    """
    def __init__(self, items, identifier="olookfilter", start_date=None, end_date=None, *, empty_result_type=None, date_field=None):
        super().__init__(items)
        self.identifier = identifier
        self.start_date = start_date
        self.end_date = end_date
        self.date_field = _date_field(date_field) if start_date is not None and end_date is not None else "ReceivedTime"
        
        self._empty_result_type = empty_result_type

    @property
    def _result_type(self):
        if not self:
            return self._empty_result_type
        if is_mail_attachment(self):
            return "attachment"
        if is_mail_item(self):
            return "mail"
        return None

    def __repr__(self):
        return f"{self.__class__.__name__}({super().__repr__()})"

    def __dir__(self):
        if self._result_type == 'attachment':
            allowed = {"saveAttachment"}
        elif self._result_type == 'mail':
            allowed = {"saveMessageItem", "saveBody", "deleteMessageItem"}
        else:
            allowed = set()
        return sorted({attr for attr in allowed})  


