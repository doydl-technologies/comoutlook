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

from datetime import datetime as dt
import os
import re
import tempfile

from comoutlook._mail.validation import _require_booleans


class _ExportPaths:
    """Track batch reservations and resume suffix searches per requested path."""

    def __init__(self):
        self.reserved = set()
        self.next_suffix = {}

    def allocate(self, path, override=False):
        path = os.path.abspath(path)
        key = os.path.normcase(path)
        directory, leaf = os.path.split(path)
        stem, ext = os.path.splitext(leaf)
        suffix = self.next_suffix.get(key, 0)
        # Classic Outlook accepts legacy Windows paths. Leave space for
        # the terminator, directory separator, extension and numeric suffix.
        budget = min(255, 259 - len(os.path.join(directory, "").encode("utf-16-le")) // 2)
        stem_bytes = stem.encode("utf-16-le")
        while True:
            tail = (f"_{suffix}" if suffix else "") + ext
            available = budget * 2 - len(tail.encode("utf-16-le"))
            if available <= 0:
                raise ValueError("Export directory leaves no room for a file name.")
            # A cut between surrogate pairs must drop the incomplete character.
            name = stem_bytes[:available].decode("utf-16-le", errors="ignore")
            if not name:
                raise ValueError("Export directory leaves no room for a file name.")
            candidate = os.path.join(directory, name + tail)
            normalized = os.path.normcase(candidate)
            replace = override and candidate == path and suffix == 0
            if normalized not in self.reserved and (replace or not os.path.exists(candidate)):
                self.reserved.add(normalized)
                self.next_suffix[key] = suffix + 1
                return candidate, replace
            suffix += 1


def _save_attachment(attachment, path, replace):
    """Require provider-created output, including for legitimate empty parts."""
    if not replace or not os.path.exists(path):
        attachment.SaveAsFile(path)
        if not os.path.isfile(path):
            raise OSError("Outlook returned without saving the attachment.")
        return
    # The staging filename must not exist before SaveAsFile. A pre-created
    # empty file would turn a silent no-op into a destructive replacement.
    with tempfile.TemporaryDirectory(dir=os.path.dirname(path), prefix="") as folder:
        staging = os.path.join(folder, "a" + os.path.splitext(path)[1])
        attachment.SaveAsFile(staging)
        if not os.path.isfile(staging):
            raise OSError("Outlook returned without saving the attachment.")
        os.replace(staging, path)


def _write_body(path, content, override):
    """Write in the destination directory so replacement stays on one volume."""
    data = content.encode("utf-8")
    if not override:
        with open(path, "xb") as output:
            output.write(data)
        return
    temp_path = None
    try:
        with tempfile.NamedTemporaryFile(dir=os.path.dirname(path), delete=False) as output:
            temp_path = output.name
            output.write(data)
        os.replace(temp_path, path)
        temp_path = None
    finally:
        if temp_path is not None:
            try:
                os.unlink(temp_path)
            except FileNotFoundError:
                pass


class ExportMixin:
    def saveAttachment(self, output_dir=None, override=False):
        """
        Save email attachments from a filtered container. The container can be either:
          - A list of attachment objects, or
          - A list of tuples (message, attachment)

        If an attachment's file name is missing or set to a default value (e.g., "attachment")
        and the attachment comes with a message (i.e. a tuple), then a default file name is generated
        using the message's ReceivedTime.

        Parameters:
            output_dir (str, optional): The directory where attachments should be saved.
                                        If not provided, the current working directory is used.
            override (bool, optional): If True, existing files will be overwritten.
                                       If False, a numeric suffix is appended to avoid overwriting.

        Returns:
            list: A list of full file paths for the saved attachments.

        Raises:
            Exception: If an attachment fails to save.
        """
        _require_booleans(override=override)
        if not self:
            return []
        if output_dir is not None:
            output_dir = os.fspath(output_dir)
        if self._result_type != 'attachment':
            raise AttributeError("saveAttachment is only available for attachment results.")          
        
        if not hasattr(self, "identifier"):
            raise ValueError("This container is not a valid collect result.")

        if output_dir is None:
            output_dir = os.getcwd()
        elif not os.path.isdir(output_dir):
            os.makedirs(output_dir, exist_ok=True)

        saved_files = []
        paths = _ExportPaths()

        def default_file_name(message, fallback_ext=".dat"):
            if hasattr(message, "ReceivedTime") and message.ReceivedTime:
                timestamp = message.ReceivedTime.strftime("%Y.%m.%d_%H.%M.%S")
            else:
                timestamp = dt.now().strftime("%Y.%m.%d_%H.%M.%S")
            return f"{timestamp}{fallback_ext}"

        for item in self:
            if isinstance(item, tuple) and len(item) == 2:
                message, attachment = item
            else:
                attachment = item
                message = None

            original_name = getattr(attachment, "FileName", None) or "attachment"
            # If the file name is empty or equals the generic "attachment", try to generate one from ReceivedTime.
            if (not original_name or original_name.lower() == "attachment") and message is not None:
                _, ext = os.path.splitext(original_name)
                if not ext:
                    ext = ".dat"
                original_name = default_file_name(message, fallback_ext=ext)

            sanitized_name = re.sub(r'[\\/*?:"<>|]', "", original_name)
            if not sanitized_name.strip(" ."):
                sanitized_name = default_file_name(message)
            file_path = os.path.join(output_dir, sanitized_name)

            final_path, replace = paths.allocate(file_path, override)

            try:
                _save_attachment(attachment, final_path, replace)
                saved_files.append(final_path)
            except Exception as e:
                raise Exception(f"Failed to save attachment '{sanitized_name}': {e}")
               
        self.clear()

        return saved_files

    def _validate_mail_export(self, method):
        # Validate the entire batch before the first filesystem operation.
        if self._result_type != "mail" or any(
            type(item).__name__ != "_MailItem" and getattr(item, "Class", None) != 43
            for item in self
        ):
            raise AttributeError(f"{method} is only available for mail item results.")

    def saveBody(self, file_path=None, override=False, html=False):
        """
        Save the message body (or HTMLBody) of an Outlook MailItem as a local file.
        
        If only a directory or a file name without an extension is provided,
        a default file name is generated using the message's ReceivedTime (formatted as "%Y.%m.%d_%H.%M.%S").
        If ReceivedTime is not available, the current time is used.
        The appropriate extension is appended (".html" if saving HTMLBody, ".txt" otherwise).
        
        Parameters:
            file_path (str, optional): The full path or directory where the file should be saved.
                                       If a directory is provided, a default file name is generated.
                                       If omitted, the file is saved in the current working directory.
            override (bool, optional): If True, an existing file at the target path will be overwritten.
                                       If False, a numeric suffix is appended to avoid overwriting.
            html (bool, optional): If True, use message.HTMLBody and save as an HTML file.
                                   Otherwise, use message.Body and save as a text file.
        
        Returns:
            list: Absolute paths of the saved bodies, in input order.
        
        Raises:
            ValueError: If the message does not have the expected body attribute or if the content is empty.
            Exception: If an error occurs during file writing.
        """
        _require_booleans(override=override, html=html)
        if not self:
            return []
        if file_path is not None:
            file_path = os.fspath(file_path)
        saved_paths = []
        paths = _ExportPaths()

        self._validate_mail_export("saveBody")

        for message in self:
            if html:
                if not hasattr(message, "HTMLBody"):
                    raise ValueError("Provided message does not have an 'HTMLBody' attribute.")
                content = message.HTMLBody
            else:
                if not hasattr(message, "Body"):
                    raise ValueError("Provided message does not have a 'Body' attribute.")
                content = message.Body

            if not content:
                raise ValueError("Content is empty.")

            # Export the source verbatim, including URLs and visible anchor text.
            default_ext = ".html" if html else ".txt"

            def default_file_name():
                if hasattr(message, "ReceivedTime") and message.ReceivedTime:
                    timestamp = message.ReceivedTime.strftime("%Y.%m.%d_%H.%M.%S")
                else:
                    timestamp = dt.now().strftime("%Y.%m.%d_%H.%M.%S")
                return f"{timestamp}{default_ext}"

            current_file_path = file_path
            if not current_file_path:
                current_file_path = os.path.join(os.getcwd(), default_file_name())
            else:
                if os.path.isdir(current_file_path) or current_file_path.endswith(os.sep) or (os.altsep and current_file_path.endswith(os.altsep)):
                    current_file_path = os.path.join(current_file_path, default_file_name())
                else:
                    base, ext = os.path.splitext(current_file_path)
                    if not ext:
                        current_file_path = current_file_path + default_ext

            directory = os.path.dirname(current_file_path)
            if directory and not os.path.exists(directory):
                os.makedirs(directory, exist_ok=True)

            final_path, replace = paths.allocate(current_file_path, override)

            try:
                _write_body(final_path, content, replace)
            except Exception as e:
                raise Exception(f"Failed to save content: {e}")

            saved_paths.append(final_path)
        self.clear()
        return saved_paths

    def saveMessageItem(self, file_path, file_format="HTML"):
        """
        Save an Outlook message item in one of several supported formats.

        Supported formats (Name, Value, Extension, Description):
          - Doc         → 4  →  .doc     → Microsoft Office Word format (olDoc)
          - HTML        → 5  →  .html    → HTML format (olHTML)
          - MHTML       → 10 →  .mht     → MIME HTML format (olMHTML)
          - MSG         → 3  →  .msg     → Outlook message format (olMSG)
          - MSGUnicode  → 9  →  .msg     → Outlook Unicode message format (olMSGUnicode)
          - RTF         → 1  →  .rtf     → Rich Text format (olRTF)
          - Template    → 2  →  .oft     → Microsoft Outlook template (olTemplate)
          - TXT         → 0  →  .txt     → Text format (olTXT)

        This function ensures that:
          - The provided message_item supports the SaveAs method.
          - The file_format parameter is validated and handled case-insensitively.
          - An optional "ol" prefix is removed from file_format if present.
          - If file_path is a directory or missing the proper extension, a default file name is generated.

        :param file_path: The destination file path (without or with extension) where the item should be saved.
                          If a directory is provided, a default file name is generated.
        :param file_format: The desired format, specified as either a string (e.g., "HTML", "olHTML")
                            or an integer value. Default is "HTML".
        :return: A list of paths to the saved messages, in input order.
        :raises ValueError: If message_item is invalid, file_format is unsupported, or file_path is not provided.
        """
        if not self:
            return []
        if file_path is not None:
            file_path = os.fspath(file_path)
        supported_formats = {
            "Doc":         {"value": 4,  "extension": ".doc",  "description": "Microsoft Office Word format"},			  # olDoc
            "HTML":        {"value": 5,  "extension": ".html", "description": "HTML format"},			  									# olHTML
            "MHTML":       {"value": 10, "extension": ".mht",  "description": "MIME HTML format"},										# olMHTML
            "MSG":         {"value": 3,  "extension": ".msg",  "description": "Outlook message format"},							# olMSG
            "MSGUnicode":  {"value": 9,  "extension": ".msg",  "description": "Outlook Unicode message format"},			# olMSGUnicode
            "RTF":         {"value": 1,  "extension": ".rtf",  "description": "Rich Text format"},										# olRTF
            "Template":    {"value": 2,  "extension": ".oft",  "description": "Microsoft Outlook template"},					# olTemplate
            "TXT":         {"value": 0,  "extension": ".txt",  "description": "Text format"}, 												# olTXT
        }
        saved_paths = []
        paths = _ExportPaths()

        self._validate_mail_export("saveMessageItem")

        for message_item in self:
            if message_item is None or not hasattr(message_item, "SaveAs"):
                raise ValueError("Invalid message_item provided; it must support the 'SaveAs' method.")

            if not file_path or not isinstance(file_path, str):
                raise ValueError("A valid file_path must be provided as a string.")

            if isinstance(file_format, bool):
                raise ValueError("file_format must be a format name or integer code.")
            if isinstance(file_format, int):
                matches = [fmt for fmt, props in supported_formats.items() if props["value"] == file_format]
                if not matches:
                    raise ValueError(f"Unsupported file format value: {file_format}.")
                key = matches[0]
                format_value = supported_formats[key]["value"]
                default_extension = supported_formats[key]["extension"]
            elif isinstance(file_format, str):
                fmt_normalized = file_format.strip().lower()
                if fmt_normalized.startswith("ol"):
                    fmt_normalized = fmt_normalized[2:]
                matches = [key for key in supported_formats if key.lower() == fmt_normalized]
                if not matches:
                    raise ValueError(
                        f"Unsupported file format string: {file_format}. "
                        f"Supported formats are: {list(supported_formats.keys())}"
                    )
                key = matches[0]
                format_value = supported_formats[key]["value"]
                default_extension = supported_formats[key]["extension"]
            else:
                raise ValueError("file_format must be either a string (e.g., 'HTML') or an integer.")

            def default_file_name():
                if hasattr(message_item, "ReceivedTime") and message_item.ReceivedTime:
                    timestamp = message_item.ReceivedTime.strftime("%Y.%m.%d_%H.%M.%S")
                else:
                    timestamp = dt.now().strftime("%Y.%m.%d_%H.%M.%S")
                return f"{timestamp}{default_extension}"

            current_file_path = file_path
            if os.path.isdir(current_file_path) or current_file_path.endswith(os.sep) or (os.altsep and current_file_path.endswith(os.altsep)):
                current_file_path = os.path.join(current_file_path, default_file_name())
            else:
                base, ext = os.path.splitext(current_file_path)
                if ext.lower() != default_extension and not (key == "HTML" and ext.lower() == ".htm"):
                    current_file_path = base + default_extension

            directory = os.path.dirname(current_file_path)
            if directory and not os.path.exists(directory):
                os.makedirs(directory, exist_ok=True)

            final_path, _ = paths.allocate(current_file_path)
            try:
                message_item.SaveAs(Path=final_path, Type=format_value)
                if not os.path.isfile(final_path):
                    raise OSError("Outlook returned without saving the message.")
            except Exception as e:
                raise Exception(f"Error saving message: {e}") from e

            saved_paths.append(final_path)
        self.clear()
        return saved_paths
