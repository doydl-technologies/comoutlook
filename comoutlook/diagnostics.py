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

"""Read-only preflight checks. Importing this module needs only Python."""
from dataclasses import dataclass, field, asdict
import importlib
from importlib.metadata import PackageNotFoundError, version
import json
import math
from pathlib import Path
import subprocess
import sys

from .exceptions import (ComOutlookError, OutlookConnectionError, OutlookDependencyError,
                         OutlookPlatformError, OutlookProfileError, OutlookTimeoutError)


@dataclass
class DiagnosticResult:
    ready: bool = False
    checks: dict = field(default_factory=dict)
    errors: list = field(default_factory=list)
    warnings: list = field(default_factory=list)


def check_dependencies():
    if sys.platform != "win32":
        raise OutlookPlatformError("comoutlook requires Windows and classic Outlook. "
                                   "macOS and Linux are unsupported.")
    for module in ("pythoncom", "pywintypes", "win32com.client", "dateutil.parser"):
        try:
            importlib.import_module(module)
        except (ImportError, OSError) as exc:
            package = "python-dateutil" if module == "dateutil.parser" else "pywin32"
            raise OutlookDependencyError(
                f"Cannot load {module}. In this environment run "
                f"python -m pip install --upgrade --force-reinstall {package} "
                "and restart Python.") from exc


def _registered():
    import winreg
    with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"Outlook.Application\CLSID") as key:
        return bool(winreg.QueryValueEx(key, None)[0])


def _active(result):
    from .client import OutlookClientBase
    with OutlookClientBase(include_stores=False) as client:
        result.checks["Classic Outlook and MAPI"] = "available"
        count = len(client.account_configurations[0]["Accounts"])
        if not count:
            raise OutlookProfileError("Configure an account in classic Outlook first.")
        result.checks["Accounts"] = str(count)
        for name, number in (("Inbox", 6), ("Calendar", 9)):
            try:
                if client.mapi_namespace.GetDefaultFolder(number) is None:
                    raise OutlookConnectionError()
                result.checks[name] = "available"
            except Exception:
                result.errors.append(f"Default {name} inaccessible. Check the profile and permissions.")


def _probe(passive):
    result = DiagnosticResult()
    result.checks["Python"] = sys.version.split()[0]
    try:
        check_dependencies()
        result.checks["Windows and dependencies"] = "available"
        for package in ("comoutlook", "pywin32", "python-dateutil"):
            try:
                result.checks[package] = version(package)
            except PackageNotFoundError:
                result.checks[package] = "metadata unavailable"
        try:
            registered = _registered()
        except OSError:
            registered = False
        result.checks["Classic Outlook registration"] = "found" if registered else "unverified"
        if not registered:
            result.warnings.append("Could not confirm registration. New Outlook alone is unsupported.")
        if passive:
            result.checks["Live Outlook session"] = "skipped"
        else:
            _active(result)
            result.ready = not result.errors
    except ComOutlookError as exc:
        result.errors.append(f"{type(exc).__name__}: {exc}")
    except Exception:
        result.errors.append("Outlook check failed. Open classic Outlook and verify the profile.")
    return result


def diagnose(*, passive=False, timeout=30):
    """Return a diagnostic result. Only an active check can establish readiness."""
    if not isinstance(passive, bool):
        raise TypeError("passive must be a boolean")
    if (type(timeout) not in (int, float) or not 0 < timeout <= 3600
            or not math.isfinite(timeout)):
        raise ValueError("timeout must be positive and at most 3600 seconds")
    # COM can block indefinitely. Keep the apartment and all its objects in the worker.
    code = ("import sys,json; sys.path[:]=json.loads(sys.argv[1]); "
            "from comoutlook.diagnostics import _probe,asdict,json; "
            "print(json.dumps(asdict(_probe(sys.argv[2]=='1'))))")
    try:
        proc = subprocess.run(
            [sys.executable, "-I", "-B", "-c", code, json.dumps([str(Path(__file__).resolve().parents[1]), *sys.path]),
             str(int(passive))], capture_output=True, timeout=timeout, check=True)
        return DiagnosticResult(**json.loads(proc.stdout.splitlines()[-1]))
    except subprocess.TimeoutExpired:
        return DiagnosticResult(errors=[f"{OutlookTimeoutError.__name__}: Check exceeded "
            f"{timeout}s. Check for Outlook prompts or increase --timeout."])
    except (OSError, subprocess.CalledProcessError, ValueError, IndexError, TypeError):
        return DiagnosticResult(errors=["Diagnostic worker failed. Check the Python installation."])

