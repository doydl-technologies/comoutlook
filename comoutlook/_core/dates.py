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

"""Date parsing for Outlook's local-time restrictions."""
from datetime import date, datetime, timezone
from datetime import datetime as _DatetimeType
import warnings
import re

from dateutil.parser import UnknownTimezoneWarning, parse
from pywintypes import TimeType, com_error


def _parse_string(value, **kwargs):
    if re.search(r"[+-]\d{1,2}:?[6-9]\d\s*$", value) and ":" in value:
        raise ValueError("Invalid timezone offset minutes.")
    # dateutil otherwise drops an unknown zone and returns a naive clock.
    with warnings.catch_warnings():
        warnings.simplefilter("error", UnknownTimezoneWarning)
        try:
            return parse(value, **kwargs)
        except UnknownTimezoneWarning as exc:
            raise ValueError("Unknown timezone. Supply an explicit UTC offset.") from exc


def parse_datetime(value):
    """Accept datetime, date, or a nonempty date string without fuzzy parsing."""
    if isinstance(value, _DatetimeType):
        return value
    if isinstance(value, date):
        return datetime.combine(value, datetime.min.time())
    if not isinstance(value, str) or not value.strip():
        raise ValueError("A date, datetime, or nonempty date string is required.")
    return _parse_string(value)


def range_boundary(value, *, end=False, anchor=None):
    """Expand date-only bounds; retain explicitly supplied times, including midnight."""
    if value is None:
        return None
    parsed = None if isinstance(value, str) else parse_datetime(value)
    date_only = isinstance(value, date) and not isinstance(value, _DatetimeType)
    if isinstance(value, str):
        # Changing only the default hour identifies strings without an explicit
        # time while retaining dateutil's date/year parsing conventions.
        default = (anchor or datetime.now()).replace(hour=0, minute=0, second=0, microsecond=0)
        early = _parse_string(value, default=default)
        late = _parse_string(value, default=default.replace(hour=12))
        date_only = early.hour != late.hour
        parsed = early
    if date_only:
        parsed = datetime.combine(parsed.date(), datetime.max.time() if end else datetime.min.time())
    return parsed


def _as_local(value):
    try:
        return value.astimezone().replace(tzinfo=None)
    except (OSError, OverflowError):
        # Windows CRT timestamp conversion excludes some valid Outlook dates.
        from dateutil.tz import tzwinlocal
        if tzwinlocal is None:
            raise
        return value.astimezone(tzwinlocal()).replace(tzinfo=None)


def local_wall_time(value):
    """Interpret Outlook object-model clocks as local, and convert ordinary aware inputs."""
    if isinstance(value, TimeType):
        # Outlook already supplies local wall time. Automation adds a UTC label.
        return value.replace(tzinfo=None)
    if value.utcoffset() is not None:
        return _as_local(value)
    return value


_TIME_TAGS = {
    "ReceivedTime": "0x0E060040",
    "CreationTime": "0x30070040",
    "LastModificationTime": "0x30080040",
}


def _mapi_utc(item, field):
    # PT_SYSTIME from PropertyAccessor is UTC, unlike the object-model clock.
    prop = "http://schemas.microsoft.com/mapi/proptag/" + _TIME_TAGS[field]
    try:
        value = item.PropertyAccessor.GetProperty(prop)
    except (AttributeError, com_error) as exc:
        raise RuntimeError(f"Cannot verify {field} via MAPI.") from exc
    if not isinstance(value, _DatetimeType):
        raise ValueError(f"Invalid MAPI timestamp for {field}.")
    return value.replace(tzinfo=timezone.utc)


def _utc_bound(value):
    if value is None or isinstance(value, TimeType) or value.utcoffset() is None:
        return None
    return value.astimezone(timezone.utc)


def _offset_changes(wall):
    if wall is None or wall.year in (1, 9999):
        return False
    first = datetime.combine(wall.date(), datetime.min.time())
    last = datetime.combine(wall.date(), datetime.max.time())
    try:
        return first.astimezone().utcoffset() != last.astimezone().utcoffset()
    except (OSError, OverflowError, ValueError):
        # An unknown offset needs the same conservative refinement as a DST fold.
        return True


class DateWindow:
    """Inclusive Outlook bounds with a conservative local query on DST changes."""

    def __init__(self, start, end):
        start = range_boundary(start)
        end = range_boundary(end, end=True)
        self.lower = local_wall_time(start) if start is not None else None
        self.upper = local_wall_time(end) if end is not None else None
        self.start_utc = _utc_bound(start)
        self.end_utc = _utc_bound(end)
        if self.start_utc is not None and self.end_utc is not None:
            reversed_range = self.start_utc > self.end_utc
        else:
            reversed_range = start is not None and end is not None and self.lower > self.upper
            if reversed_range and (self.start_utc or self.end_utc) and self.lower.date() == self.upper.date():
                # A naive wall time can denote either instant in a repeated hour.
                def instants(wall):
                    return [wall.replace(fold=f).astimezone(timezone.utc) for f in (0, 1)]
                reversed_range = (self.start_utc or min(instants(self.lower))) > (
                    self.end_utc or max(instants(self.upper)))
        if reversed_range:
            raise ValueError("Start date cannot be later than end date.")

        # Jet cannot disambiguate repeated local times. Include the entire
        # boundary day and refine it before limits or destructive operations.
        first = _offset_changes(self.lower)
        last = _offset_changes(self.upper)
        self.query_start = datetime.combine(self.lower.date(), datetime.min.time()) if first else self.lower
        self.query_end = datetime.combine(self.upper.date(), datetime.max.time()) if last else self.upper
        self.refine = first or last
        self.use_utc = (first and self.start_utc is not None) or (last and self.end_utc is not None)

    def matches(self, item, field="ReceivedTime"):
        if self.use_utc:
            instant = _mapi_utc(item, field)
            if self.start_utc is not None and instant < self.start_utc:
                return False
            if self.end_utc is not None and instant > self.end_utc:
                return False
            # Any remaining naive bound still refers to the local wall clock.
            wall = _as_local(instant)
            return ((self.start_utc is not None or self.lower is None or wall >= self.lower)
                    and (self.end_utc is not None or self.upper is None or wall <= self.upper))

        try:
            stamp = getattr(item, field)
        except (AttributeError, com_error):
            # Reports can expose the requested field only through MAPI.
            wall = _as_local(_mapi_utc(item, field))
        else:
            wall = (_as_local(_mapi_utc(item, field)) if stamp is None or isinstance(stamp, bool) or
                    (isinstance(stamp, str) and not stamp.strip()) else
                    parse_datetime(stamp).replace(tzinfo=None))
        return (self.lower is None or wall >= self.lower) and (self.upper is None or wall <= self.upper)
