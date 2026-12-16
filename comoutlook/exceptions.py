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

"""Public errors for desktop compatibility and connection problems."""

class ComOutlookError(RuntimeError):
    """Base class for comoutlook environment errors."""


class OutlookPlatformError(ComOutlookError):
    """The operating system cannot provide Windows COM."""


class OutlookDependencyError(ComOutlookError):
    """A required Python dependency could not load."""


class OutlookCompatibilityError(ComOutlookError):
    """Classic Outlook automation is unavailable."""


class OutlookConnectionError(ComOutlookError):
    """Outlook or its MAPI session could not be reached."""


class OutlookProfileError(ComOutlookError):
    """The Outlook account configuration is unavailable."""


class OutlookTimeoutError(OutlookConnectionError, TimeoutError):
    """The diagnostic worker exceeded its time limit."""


def activation_error(cause, attempts):
    code = (getattr(cause, "hresult", 0) or 0) & 0xffffffff
    if code in (0x80040154, 0x800401F3):
        return OutlookCompatibilityError(
            "Classic Outlook COM registration is unavailable. Install or repair "
            "classic Outlook for Windows. New Outlook alone cannot provide COM.")
    if code in (0x800705B4, 0x8001011F):
        return OutlookTimeoutError("Outlook timed out. Check for pending desktop prompts.")
    return OutlookConnectionError(
        f"Outlook failed to initialize after {attempts} attempts. Open classic Outlook, check for prompts "
        "and run python -m comoutlook doctor.")
