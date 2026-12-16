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

"""Run source or installed-package regressions with a saved, auditable receipt."""
import argparse
import json
import os
from pathlib import Path
import platform
import socket
import sys
import unittest
from unittest.mock import patch


def main():
    arguments = argparse.ArgumentParser()
    arguments.add_argument("--installed", action="store_true")
    arguments.add_argument("--output", type=Path, required=True)
    arguments.add_argument("--distribution-dir", type=Path)
    args = arguments.parse_args()
    root = Path(__file__).resolve().parents[1]
    if not args.installed:
        sys.path.insert(0, str(root))
    args.output.mkdir(parents=True, exist_ok=True)
    if args.distribution_dir:
        os.environ["COMOUTLOOK_DISTRIBUTION_DIR"] = str(args.distribution_dir.resolve())
    network_attempts = []

    def forbidden(*unused, **ignored):
        network_attempts.append(True)
        raise AssertionError("Network access is forbidden in offline regression tests.")

    with patch.object(socket.socket, "connect", side_effect=forbidden), \
            patch.object(socket, "create_connection", side_effect=forbidden):
        suite = unittest.defaultTestLoader.discover(str(root / "tests"))
        with (args.output / "tests.log").open("w", encoding="utf-8") as logfile:
            result = unittest.TextTestRunner(stream=logfile, verbosity=2).run(suite)
    import comoutlook
    import pythoncom
    summary = {
        "mode": "installed" if args.installed else "source",
        "package": comoutlook.__file__,
        "python": sys.version,
        "platform": platform.platform(),
        "tests": result.testsRun,
        "passed": result.testsRun - len(result.skipped) - len(result.errors) - len(result.failures),
        "failed": len(result.failures),
        "skipped": len(result.skipped),
        "errors": len(result.errors),
        "network_attempts": len(network_attempts),
        "fake_com_only": not hasattr(pythoncom, "__file__"),
    }
    (args.output / "results.json").write_text(json.dumps(summary, indent=2), encoding="utf-8")
    print(json.dumps(summary, indent=2))
    return 0 if result.wasSuccessful() and not network_attempts and summary["fake_com_only"] else 1


if __name__ == "__main__":
    sys.exit(main())
