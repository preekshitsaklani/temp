"""pdfguard: local, read-only diagnostics, integrity checks and permanent redaction for PDFs.

Nothing here decrypts Microsoft Purview content, removes protection, prints to a virtual printer
or talks to a network service. Modules:

    detect      What state a PDF is in (corrupt vs. access-blocked vs. fine), with evidence.
    integrity   SHA-256 baselines, verified backup copies, atomic publishing, readiness checks.
    redact      Permanent redaction of readable PDFs, driven by your own PII detector (a hook).
    perf        Timings and process snapshots for the "it is slow" investigation.
    audit       JSON-lines audit log that never contains document content.
"""

__version__ = "1.0.0"
