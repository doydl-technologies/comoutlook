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

"""Read-only Outlook controls for attachment and size checks in future audits."""
import json
import os
from pathlib import Path
import platform
import sys
from collections import Counter


def attachment_result(native, actual, raw, explained):
    """A known raw-only difference never excuses a library mismatch."""
    delta = set(native) ^ raw
    if Counter(native) != Counter(actual):
        return "fail"
    if not delta:
        return "pass"
    return "info" if delta <= explained else "review"


def size_result(native, actual, descending):
    if native != actual:
        return "fail"
    values = [size for _, size in native]
    return "pass" if values == sorted(values, reverse=descending) else "info"


def hidden_or_cid(part):
    from pywintypes import com_error

    for tag in ("7FFE000B", "3712001F"):
        try:
            if part.PropertyAccessor.GetProperty("http://schemas.microsoft.com/mapi/proptag/0x" + tag):
                return True
        except com_error:
            # Optional properties may be absent. Require positive evidence.
            continue
    return False


def snapshot(folder):
    return {m.EntryID: (m.UnRead, m.Class, m.LastModificationTime.timestamp()) for m in folder.Items}


def check_attachments(folder, client, rows):
    raw = {}
    for item in folder.Items:
        raw[item.EntryID] = bool(item.PropertyAccessor.GetProperty(
            "http://schemas.microsoft.com/mapi/proptag/0x0E1B000B"))
    native = {}
    for flag in (True, False):
        query = '@SQL="urn:schemas:httpmail:hasattachment" = ' + str(flag).lower()
        native[flag] = [m.EntryID for m in folder.Items.Restrict(query)]
    positive, negative = set(native[True]), set(native[False])
    if positive & negative or positive | negative != set(raw):
        raise RuntimeError("Inconsistent native attachment selections")
    omitted = {key for key, value in raw.items() if value} - positive
    explained = set()
    for item in folder.Items:
        if item.EntryID in omitted:
            parts = list(item.Attachments)
            if parts and all(hidden_or_cid(part) for part in parts):
                explained.add(item.EntryID)
    for flag in (True, False):
        actual = [m.EntryID for m in client.collect(has_attachments=flag)]
        expected = {key for key, value in raw.items() if value == flag}
        rows.append(dict(check="live-has" + str(flag), native=len(native[flag]),
                         library=len(actual), raw=len(expected), explained=len(explained),
                         status=attachment_result(native[flag], actual, expected, explained)))


def check_sizes(folder, client, rows):
    for trial in range(3):
        for desc in (True, False):
            direct = folder.Items
            direct.Sort("[Size]", desc)
            order = "desc" if desc else "asc"
            native = [(m.EntryID, m.Size) for m in direct]
            actual = [(m.EntryID, m.Size) for m in client.collect(sort_field="Size", sort_order=order)]
            rows.append(dict(check="native-size" + str(trial) + str(desc), items=len(actual),
                             status=size_result(native, actual, desc)))
            if trial == 0:
                limited = [(m.EntryID, m.Size) for m in client.collect(
                    sort_field="Size", sort_order=order, limit=15)]
                rows.append(dict(check="size-first15-" + order, items=len(limited),
                                 status=size_result(native[:15], limited, desc)))


def run(report):
    root = Path(__file__).resolve().parents[1]
    sys.path.insert(0, str(root))
    import comoutlook
    import win32com.client as win

    if Path(comoutlook.__file__).resolve() != root / "comoutlook" / "__init__.py":
        raise RuntimeError("Unexpected source")
    target = os.environ["AUDIT_MAILBOX"].strip()
    if not target:
        raise ValueError("Missing mailbox")
    app = win.Dispatch("Outlook.Application")
    report["outlook"] = app.Version
    namespace = app.GetNamespace("MAPI")
    account, = [a for a in namespace.Accounts if a.SmtpAddress.casefold() == target.casefold()]
    folder = account.DeliveryStore.GetDefaultFolder(6)
    before = snapshot(folder)
    report["items"] = len(before)
    try:
        with comoutlook.ReadClient(target) as client:
            selected = client.target_folder_instance
            if (selected.StoreID, selected.EntryID) != (folder.StoreID, folder.EntryID):
                report["folder_mismatch"] = True
                return
            del selected
            check_attachments(folder, client, report["checks"])
            check_sizes(folder, client, report["checks"])
    finally:
        report["unchanged"] = before == snapshot(folder)


def main():
    from contextlib import redirect_stdout
    from io import StringIO

    report = dict(python=platform.python_version(), checks=[])
    try:
        with redirect_stdout(StringIO()):
            run(report)
    except Exception as exc:
        report["error"] = type(exc).__name__
    statuses = {row["status"] for row in report["checks"]}
    if "error" in report or report.get("unchanged") is False:
        outcome = "incomplete"
    elif "fail" in statuses or report.get("folder_mismatch"):
        outcome = "fail"
    elif "review" in statuses or len(report["checks"]) != 10 or not report.get("items"):
        outcome = "review"
    else:
        outcome = "pass"
    report["outcome"] = outcome
    print(json.dumps(report, indent=2))
    return {"pass": 0, "fail": 1, "review": 2, "incomplete": 2}[outcome]


if __name__ == "__main__":
    sys.exit(main())
