<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="https://raw.githubusercontent.com/doydl-technologies/comoutlook/main/assets/png/comoutlook-endorsed-brandmark-light-989x256-384dpi.png">
    <source media="(prefers-color-scheme: light)" srcset="https://raw.githubusercontent.com/doydl-technologies/comoutlook/main/assets/png/comoutlook-endorsed-brandmark-dark-989x256-384dpi.png">
    <img src="https://raw.githubusercontent.com/doydl-technologies/comoutlook/main/assets/png/comoutlook-endorsed-brandmark-dark-989x256-384dpi.png" alt="comoutlook — powered by DOYDL Technologies" width="700">
  </picture>
</p>

<p align="center">
  <a href="https://pypi.org/project/comoutlook/"><img src="https://img.shields.io/pypi/v/comoutlook" alt="PyPI version"></a>
  <a href="https://pypi.org/project/comoutlook/"><img src="https://img.shields.io/pypi/pyversions/comoutlook" alt="Supported Python versions"></a>
  <!-- <a href="https://pepy.tech/project/comoutlook"><img src="https://static.pepy.tech/badge/comoutlook" alt="Downloads"></a> -->
  <a href="https://github.com/doydl-technologies/comoutlook/actions/workflows/release-build.yml"><img src="https://github.com/doydl-technologies/comoutlook/actions/workflows/release-build.yml/badge.svg" alt="Release build status"></a>
  <a href="LICENSE"><img src="https://img.shields.io/github/license/doydl-technologies/comoutlook" alt="License"></a>
  <a href="https://doydl.studio"><img src="https://img.shields.io/badge/Powered%20by-DOYDL%20Technologies-blue" alt="Powered by DOYDL Technologies"></a>
</p>

# 📬 comoutlook — Classic Outlook Automation for Python

Automate **classic Outlook for Windows** from Python using the Outlook Object
Model through pywin32. Read and filter messages, prepare mail items, and access
calendar folders.

<a id="contents"></a>

## 🧭 Contents

- [🖥️ Outlook compatibility](#outlook-compatibility)
- [📦 Installation](#installation)
- [🩺 Check your environment](#check-your-environment)
- [♻️ Client lifetime](#client-lifetime)
- [🗺️ API at a glance](#api-at-a-glance)
- [🚀 Quick start](#quick-start)
- [📎 Attachment filters and message size](#attachment-filters-and-message-size)
- [📬 Client selection and results](#client-selection-and-results)
- [🛡️ Selection and filtering safeguards](#selection-and-filtering-safeguards)
- [🔧 API Behavior and Edge Cases](#api-behavior-and-edge-cases)
- [🧪 Offline tests](#offline-tests)
- [🔍 Live audit expectations](#live-audit-expectations)
- [🏗️ Build distributions](#build-distributions)

> [!IMPORTANT]
> **Classic Outlook for Windows only.** This package uses local COM automation through pywin32. It does not support New Outlook, Outlook on the web, macOS, Linux, WSL, or unattended Office automation.

## 🖥️ Outlook compatibility

### ✅ Supported environments

Use Python 3.12 or later in an interactive Windows desktop session with
**classic Outlook for Windows** and a configured Outlook profile. If both
Outlook applications are installed, comoutlook uses classic Outlook.

New Outlook for Windows, Outlook for Mac, Outlook on the web, and unattended
Office automation are unsupported.
See [Microsoft's Outlook feature comparison](https://support.microsoft.com/en-us/outlook/getstarted/feature-comparison-between-new-outlook-and-classic-outlook).

### 🧪 Verified environments

Live testing used **Windows 11 and classic Outlook build 16.0.0.20625**
with one Outlook profile containing six accounts. We tested with 64-bit
CPython 3.12 and 3.13 and pywin32 312. Delivery and calendar tests used
a dedicated Hotmail account.

This coverage does not establish compatibility with every classic Outlook
build or configuration. We have not independently verified 32-bit Outlook,
multiple Outlook profiles, or shared and delegated mailboxes in live testing.

Run `python -m comoutlook doctor` after installation to check your local
connection and default folders. This check does not test sending or writing.

## 📦 Installation

Installation itself does not start Outlook,
probe the registry, rebuild shared COM caches, or run pywin32 post-install scripts.
Dependencies are pywin32 on Windows and python-dateutil.

After publication, install from PyPI with:

```powershell
python -m pip install comoutlook
```

Pip installs the required dependencies automatically. Use an interactive Windows
desktop session. macOS, Linux and WSL cannot run this COM client. Classic Outlook
can coexist with new Outlook. Installation does not check for either application.

## 🩺 Check your environment

```powershell
python -m comoutlook doctor --passive
python -m comoutlook doctor --timeout 45
```

Passive mode checks Python dependencies and reads COM registration without
starting Outlook. It cannot establish readiness. A missing registry entry is
inconclusive. The active check may launch classic Outlook and checks MAPI,
accounts and default Inbox and Calendar access. It does not send mail or change
items. No addresses or message details are printed. Exit code 0 means the
requested checks completed without errors, 1 means a failed check, and 2
indicates invalid arguments. Review warnings even on success.

```python
import comoutlook

result = comoutlook.diagnose(timeout=30)
print(result.ready, result.checks, result.errors, result.warnings)
```

Only the diagnostic worker has a hard timeout (default 30 seconds, maximum
3600). It stops the worker, leaving Outlook alone. Client calls are synchronous
and may still block. A failed default folder check does not rule out access
to another mailbox. A successful check cannot guarantee delivery or permissions
for writes.

If pywin32 cannot load, confirm you are using the intended virtual environment.
Repair it with `python -m pip install --upgrade --force-reinstall pywin32` and
restart Python. Do not run pywin32 post-install scripts in a virtual environment.
If COM registration is unavailable, install or repair classic Outlook. For
connection or profile failures, open classic Outlook manually, finish sign-in,
dismiss pending prompts and retry with a fresh client.

Import `ComOutlookError` from `comoutlook.exceptions` to handle environment
errors around both client imports and construction. Subclasses include
`OutlookPlatformError`, `OutlookDependencyError`, `OutlookCompatibilityError`,
`OutlookProfileError`, `OutlookConnectionError` and `OutlookTimeoutError`.
Diagnostics return errors in the result. Existing mailbox selection and argument
errors retain their own exception types.

## ♻️ Client lifetime

Use each client, its returned COM objects, and its `release()` method on the
same thread, which must support a single-threaded COM apartment. Prefer the
context manager to balance COM initialization, including when clients are
nested. Nesting the same instance keeps it active through the outermost block.
Explicit release ends the client immediately. Repeated release is harmless.
Reentering a released client or accessing its `email_items`, `create` or
`compose` property raises `RuntimeError`. Create a new instance for another
session. Outlook stays open when a client exits. Drop any returned COM
references before leaving their client context.

## 🗺️ API at a glance

| Component | Purpose | Typical entry point |
| --- | --- | --- |
| 📥 **ReadClient** | Inspect Outlook items, collect filtered results, and work with message exports | `ReadClient()` / `client.collect(...)` |
| ✍️ **ComposeClient** | Create and prepare messages using a selected Outlook account | `ComposeClient()` / `client.compose` |
| 📅 **CalendarClient** | Access the default calendar or a selected calendar folder | `CalendarClient()` / `client.create` |
| 🩺 **Diagnostics** | Check local dependencies, registration, Outlook profile, and default folders | `python -m comoutlook doctor` / `comoutlook.diagnose(...)` |

> [!NOTE]
> These are local, synchronous Outlook Object Model operations. They require a compatible interactive Windows desktop session and are not Microsoft Graph API calls.

## 🚀 Quick start

```python
from comoutlook import CalendarClient, ComposeClient, ReadClient

# Read from the default Inbox.
with ReadClient() as client:
    print(client.email_items.Count)
    messages = client.collect(start_date="2026-01-01", has_attachments=True)
    try:
        print(len(messages))
    finally:
        del messages

# Prepare an unsaved message.
with ComposeClient() as client:
    client.compose.Subject = "Example"
    client.compose.Body = "Prepared from Python."

# Access the default calendar.
with CalendarClient() as client:
    print(client.create.Items.Count)
```

## 📎 Attachment filters and message size

Use `has_attachments=True` to select messages that Outlook flags as having
attachments. Use `False` for the complementary filter. Outlook can leave a
message out of the positive selection even when its raw MAPI attachment flag
is set. Hidden parts and inline images with content IDs can account for this
difference.

Use `filter_attachments=True` to inspect the attachment objects themselves.
This can include inline content such as a signature logo. The default result
contains message–attachment pairs. Choose `attachment_return_mode="mail"` to
get each matching MailItem once, excluding reports. Leave `has_attachments`
unset when you need to inspect every part. Combining the two filters applies
Outlook's restriction first.

```python
with ReadClient() as client:
    flagged = client.collect(has_attachments=True)
    with_parts = client.collect(filter_attachments=True, attachment_return_mode="mail")
    print(len(flagged), len(with_parts))
    del flagged, with_parts
```

`collect(sort_field="Size", sort_order="desc")` follows Outlook's native
`Items.Sort` order. The values you read from each item's `Size` property can
occasionally appear out of numerical order in either direction. If you need
the largest 15 items by that property, sort the full selection before slicing.
This reads every matching item and uses more memory than `limit=15`.

```python
with ReadClient() as client:
    largest = sorted(client.collect(), key=lambda item: item.Size, reverse=True)[:15]
    print([item.Size for item in largest])
    del largest
```

## 📬 Client selection and results

Use a separate client for each session. Copying a client or calling its
initializer again while it owns COM resources raises an error. Each client
must be released on its original thread, even if Windows later reuses that
thread's numeric ID. Use a context manager for deterministic cleanup.
An unmatched context exit raises RuntimeError without changing the depth.
Discarding an active client can emit ResourceWarning. Garbage collection
does not balance COM initialization. Enable Python warnings during testing.
When multiple stores claim the same identifier, conflicting root folder
identities stop selection.

For a mailbox with a slash in its name, use a unique SMTP address without
slashes for folder traversal. ReadClient and CalendarClient reject paths
that could also identify a slash-bearing mailbox or child. CalendarClient
converts text path objects once and rejects empty interior components.
A conflicting named root or a change detected during lookup stops selection.
These checks cannot prevent subsequent server-side changes.

ReadClient.collect returns a materialized olookFiltered list wrapper even
when Outlook performs the initial restriction. Use email_items for the raw
Outlook Items interface. With filter_attachments=True and
attachment_return_mode="mail", an explicit count range that includes zero
can return mail with no attachments when no individual attachment criteria
are requested. Other projections require a matching part.

ComposeClient preserves the underlying creation or sender-assignment error
as the exception cause. A full, unique SMTP address is the safest selector.
Verify compose.SendUsingAccount before sending when the profile can change.

## 🛡️ Selection and filtering safeguards

ComposeClient checks SendUsingAccount immediately after assignment. When
Outlook returns a different wrapper, the SMTP address must uniquely identify
the intended account. An unresolved address-shaped suffix or an empty
interior path component cannot select a shorter sender label. Check the
sender again if other code or an add-in edits the draft later.

CalendarClient accepts a bare root alias when it maps to one verified
store. Repeated folder references are consolidated only when both StoreID
and EntryID match. Conflicting identities still cause an error.

ReadClient rejects embedded null characters in subject, body and category
filters. Invalid filter options are checked before sorting. Attachment
filtering verifies each examined message's full attachment count before
returning its matches. This can require reading more parts within one
message even when the result limit is small. A bare MIME type such as
text/plain matches values with parameters. A parameterized query compares
the full value case-insensitively. REPORT.IPM.Note.NDR is supported for
message class filtering. Date bounds in 1601 or earlier are checked in
Python to avoid Outlook silently dropping results. This can cost a full
scan when other restrictions do not narrow the candidates.

> [!CAUTION]
> **Mailbox modifications and exports require care.** Sending, deleting, and exporting items may have effects outside Python. Review the relevant method options, verify account and store selection, and test against an authorized mailbox before using these workflows on important data.

## 🔧 API Behavior and Edge Cases

### Account selection

- Incomplete account enumeration stops initialization. With a mailbox path,
  a conflicting root folder and account store raise an error. Omit the
  sender only when one account matches the default store. When accounts share
  that store, pass a unique SMTP address to `ComposeClient`. Implicit selection
  fails before message creation. After release, a ReadClient
  reports `initialized=False`.
- `ComposeClient` looks for an exact SMTP address first, then a display
  name. Both checks use the complete selector before trying a path prefix,
  so an address or label can include a slash. An ambiguous match stops
  initialization before a message is created.
- The default Inbox uses Outlook's folder ID, including on localized installs.
  Calendar selection requires a matching mailbox or folder. Invalid names,
  ambiguous names, and paths to mail folders raise an exception. Read and
  calendar paths require text or a text path object. Blank segments, duplicate
  child labels and an unverifiable matched account store raise an error.
- If generated pywin32 wrappers are unavailable, initialization can fall back
  to late-bound COM without deleting or repairing the shared cache.

### Exports

- `saveBody` and `saveAttachment` return lists of absolute paths, even for a
  single result. Body exports preserve URLs and markup, including tracking
  content. When replacing an existing attachment or body file, the library
  stages the output on the same volume and replaces the previous file only
  after the write succeeds. Message and attachment exports check that Outlook
  created the expected file. A provider that creates no file causes an error.
  Empty attachments are valid. File existence alone cannot prove content fidelity.
- `saveMessageItem` accepts TXT, RTF, Template, MSG, Doc, HTML, MSGUnicode and
  MHTML, including their numeric codes and optional `ol` prefixes. VCard,
  VCal, ICal and Boolean codes raise `ValueError` for mail.
- Attachment, body, and message exports process every item before clearing the
  result container. A failure raises and keeps the container for inspection.
  Earlier successful files remain on disk. For `saveBody` and `saveMessageItem`,
  a batch containing non-mail items raises `AttributeError` before writing.
  Select mail items first when working with a mixed folder.
- Existing local exports get numeric suffixes by default. For attachments and
  bodies, `override=True` allows replacing the requested file. Duplicate paths
  in one call still get separate, unused names. The library shortens long
  stems to fit the extension and suffix within classic Windows path limits.
  A shortened name cannot overwrite an existing file. Use a shorter directory
  if the filename cannot fit. Concurrent writers can race.
- Pass Python booleans for `override` and `html`. Strings such as `"false"`
  raise `ValueError`.

### Filters

- Pass Python booleans for filter switches. Strings such as `"false"` raise
  `ValueError`. Leave `is_read` and `has_attachments` at `None` to omit those
  restrictions.
- An attachment filter with no matches returns an empty result. Omit filename,
  extension and MIME criteria or supply nonblank strings. Extensions such as
  `pdf` and `.PDF` both match `report.pdf` and exclude `notapdf`. Only MailItems appear
  in `attachment_return_mode="mail"`. The other modes can include attachments
  from reports.
- Importance must be 0, 1 or 2. Use nonnegative integer attachment counts
  and sizes, with minimum no greater than maximum. Enabled address and name
  criteria are validated even at `limit=0`. Name filters apply to mail only.
- Each enabled address or name filter requires at least one criterion.
  Use nonblank strings for names and a nonblank address or a nonempty list
  of addresses for recipients and senders. Invalid criteria raise `ValueError`.
- Dates accept datetime/date objects and ordinary date strings through
  python-dateutil (non-fuzzy parsing). Date-only restriction bounds expand to
  the start/end of the day. An explicit time, including midnight, is retained.
  A time-only string uses the local date at collection, even on a later retry.
  When Windows cannot check the offset for a historical date, the library
  retrieves the boundary day and checks the exact range in Python.
  Outlook object-model timestamps such as `message.ReceivedTime` already
  represent local time. Pass them directly. Ordinary timezone-aware Python
  datetimes are converted to Windows local time. For raw UTC values from
  MAPI PropertyAccessor, pass a standard Python UTC datetime, for example
  `datetime.fromtimestamp(raw.timestamp(), timezone.utc)` using `datetime`
  and `timezone` from Python's datetime module. Python checks precise bounds
  before applying the result limit. Reports missing an Outlook clock property
  use the corresponding MAPI timestamp.
- To distinguish two occurrences of a repeated local hour, supply timezone-aware
  Python bounds or strings with explicit UTC offsets. On clock-change days
  Outlook retrieves a wider range and Python checks the UTC timestamps for
  such bounds. A missing required UTC timestamp raises an error and prevents
  deletion of that item. Local clock bounds can match both occurrences.
- Sender filters try alternative SMTP metadata if Outlook cannot resolve the
  sender. A failed provider lookup with no usable fallback raises `RuntimeError`.
  A genuinely absent address remains a nonmatch.
- `collect(limit=n)` stops once it has enough results. A nonnegative integer
  above `sys.maxsize` allows all available results. For attachment filters,
  the selected return mode determines whether the limit counts messages,
  attachments, or message-attachment pairs. Only name and extension filters
  need the filename. Missing MIME tags are skipped. Other COM failures while
  checking a MIME tag propagate to the caller.
- Deletion with two stored bounds reuses the collected `date_field`, including
  `CreationTime` and `LastModificationTime`, and rechecks that field on retry.
  Two explicit deletion bounds use `ReceivedTime` when no complete range was
  stored. Date-only bounds include whole days. Explicit times restrict deletion to that inclusive
  interval, and reversed bounds raise `ValueError`. Each distinct message
  moves to its own store's Deleted Items folder once per batch. Direct deletion
  requires `allow_hard_delete=True` and a Deleted Items lookup that returns
  no folder or reports `MAPI_E_NOT_FOUND`. Other lookup failures retain the
  affected item and raise a batch error. A saved message needs a usable store ID.
  Successful operations remove all wrappers with the same verified store and
  entry IDs, even if one timestamp was unreadable. Remaining failures trigger a
  batch error and remain available for inspection along with out-of-range items.
  Unknown timezone labels raise `ValueError`. If a later move is interrupted,
  already confirmed moves leave the result. Check the interrupted item in
  Outlook before retrying when its move may have completed without a response.

Legacy examples in `comoutlook/__archive__` are not distributed.
No company, mailbox, tenant, folder, or scheduled job is selected by the package.

## 🧪 Offline tests

Run `python -B -m unittest discover -s tests -v`. Tests install fake COM
modules before importing comoutlook and block real dispatch and network calls.
They use only synthetic objects and temporary local files. No real Outlook
session, profile, mailbox, messages, or settings are used.

## 🔍 Live audit expectations

From the source checkout, set `AUDIT_MAILBOX` to the SMTP address of the
authorized Outlook account and run `python -B tools/run_outlook_parity.py`.
This read-only check prints JSON without message IDs. Use it in future audits
in place of treating raw MAPI flag differences or nonmonotonic sizes alone as
failures. Preserve the original audit records.

- Compare both attachment selections with direct Outlook restrictions.
  A difference from the raw flag is informational only when the native
  selection matches and the difference is explained by hidden or content-ID
  parts. Investigate unexplained differences.
- Compare the full size order and the first 15 items with native Outlook in
  both directions. A numerical inversion is informational when the native
  order matches. A different selection or order fails the check.
- Missing evidence or a changing Inbox requires a rerun. An incomplete check
  cannot establish parity.

Exit code `0` means native parity passed, including any `info` observations.
Code `1` signals a mismatch. Code `2` signals an incomplete check or a result
that needs review. Run `python -B tools/test_outlook_parity.py` to test the
audit rules offline.

## 🏗️ Build distributions

```powershell
python -m pip install build twine
python -m build
python -m twine check --strict dist/*
```

---

[⬆️ Back to contents](#contents)
