"""Audit log: one JSON object per line. Records actions, file names, sizes and hashes; never content."""

import datetime
import getpass
import json
import os
import socket

from . import __version__

FORBIDDEN_KEYS = {"text", "content", "pii", "matches", "page_text", "value"}


class AuditLog:
    def __init__(self, path=None):
        self.path = os.fspath(path) if path else None
        if self.path:
            os.makedirs(os.path.dirname(os.path.abspath(self.path)), exist_ok=True)

    def write(self, action, **fields):
        bad = FORBIDDEN_KEYS.intersection(fields)
        if bad:                                   # Guard against accidentally logging document content.
            raise ValueError(f"refusing to log content fields: {sorted(bad)}")
        entry = {"time": datetime.datetime.now(datetime.timezone.utc).isoformat(timespec="seconds"),
                 "tool": f"pdfguard {__version__}", "user": _user(), "host": socket.gethostname(),
                 "action": action, **fields}
        if self.path:
            with open(self.path, "a", encoding="utf-8") as handle:
                handle.write(json.dumps(entry, default=str) + "\n")
        return entry


def _user():
    try:
        return getpass.getuser()
    except Exception:
        return "unknown"
