# Purview-protected PDFs: reliability, "corruption" and presentation readiness

**Diagnostic report and technical design.** It covers `pdf_doctor.py` and the `pdfguard` package in this folder.

Each statement here is marked with how much it is worth:

- **[Documented]** Microsoft or Adobe documentation states it.
- **[Tested]** The test suite in this repository checks it, on synthetic files and on Linux.
- **[Hypothesis]** A plausible explanation. It is not proven until the checks in section 4 have been run on your laptop.

**Not tested anywhere yet:** Windows, Adobe Acrobat Reader, Microsoft Purview, OneDrive, and your `test.pdf`. This container has none of them. Every conclusion about *your* file depends on running the steps in section 7.

---

## 1. Summary for management

1. **"Corrupted" usually means one of three different things, and each has a different fix.**
   - The bytes really are damaged.
   - The bytes are fine but access is blocked: a licence, sign-in, network, file lock or online-only copy.
   - The viewer can't handle the file: Chrome and Edge show only the cover page of a protected PDF.

   `pdf_doctor.py diagnose` tells these apart with read-only checks and prints its evidence.
2. **The "Ctrl+P → Save as PDF" copy that opens in Chrome is not a fixed copy of the document. It is an unprotected copy.** Microsoft documents that printing a labeled document to PDF loses the label's protection and encryption [Documented]. A missing protection notice means the protection is gone. It does not mean the label was legitimately changed. **This route should not be used, and the tool does not automate it.**
3. **For the presentation**, the risk drops to a known level with:
   - a pinned local copy;
   - a SHA-256 baseline;
   - a verified backup;
   - a readiness check the day before;
   - one test open in Acrobat Reader on the presentation laptop.

   `pdf_doctor.py` automates everything except the Acrobat open, which only a person with rights can do.
4. **Nothing here weakens a control.** The tool:
   - decrypts nothing;
   - uses no virtual printer;
   - changes no security settings;
   - uploads nothing;
   - never writes to the original.

   Reports contain file names, sizes and hashes, never document text.

---

## 2. What happens with the "Save as PDF" printer

**Observation (yours).** In Acrobat Reader, Ctrl+P with the "Save as PDF" printer produces a file. Chrome opens that file without the Purview notice.

**Explanation.**
- Acrobat decrypts the pages so you can view them, which your print right allows.
- It sends the rendered pages to a printer driver.
- The driver writes a brand-new PDF from what it received. It never receives the label or the encryption, so the new file has neither. That is why Chrome opens it.

**Documented position.** Microsoft's sensitivity-label PDF documentation says:
- "Print to PDF" isn't supported;
- users are warned that it loses the label and the protection.

Supported routes are *File > Save As / Export > PDF*, where the label and encryption are inherited. For Word, `ExportAsFixedFormat(..., KeepIRM=True)` "also specifies whether to copy labels to the PDF" [Documented].

**Why the tool doesn't do it.**
- A print right lets you print. It does not authorize producing an unprotected electronic copy for other uses.
- Automating this would remove protection at scale.
- It may also be recorded as print activity in audit logs.

**How to confirm on your laptop (read-only).** Run `diagnose` on the printed copy:
- you should see `OK` or `PERMISSIONS_RESTRICTED`;
- you should see **no** Microsoft protection markers;
- usually no `MSIP_Label_` IDs.

Run it on `test.pdf`:
- you should see `PURVIEW_PROTECTED` with an intact embedded payload.

The difference is the evidence. Don't keep or circulate the printed copy. Delete it according to your data-handling policy.

**Supported ways to get a usable copy.**
1. The owner (or you, if your label policy allows it with a justification) exports a new PDF from the **Office original**. `relabel.py` already does this for Restricted → Public, with a justification.
2. The Purview client in File Explorer (*Sensitivity* menu), if IT has deployed it.
3. SharePoint/OneDrive labeling (see README section 8), which needs IT set-up.
4. Ask the data owner for an approved, non-confidential presentation version.

---

## 3. How Purview-protected PDFs work (why browsers show a notice)

- A protected PDF is an **unencrypted wrapper**. Its first page says the document is protected. The real document is **embedded as an encrypted payload**, named by the `MicrosoftIRMServices` handler and an `/EncryptedPayload` dictionary.
- Chrome, Edge and VS Code show only the wrapper page, which is the notice you see. Acrobat Reader recognises the payload, gets a **use licence** for your account from the Microsoft service, and decrypts the payload in memory.
- Label settings can limit access over time [Documented: Microsoft Purview label encryption settings]:
  - "User access to content expires" (the default is *Never*);
  - "Allow offline access" (*Never*, *Always*, or *only for a number of days*). After that period the user must re-authenticate, and the access is logged.
  - Use licences have a validity period (30 days by default).

  So a file can open several times and then stop opening while its bytes are unchanged.
- PDF libraries (PyMuPDF, pypdf, pdfplumber) can't decrypt the payload. `pdfguard` only **measures and hashes** it, to check it is present and complete.

---

## 4. Problem B: "corrupts after 2–3 opens": ranked hypotheses and how to test each

| # | Hypothesis | Category | Why it fits | Evidence that confirms or rules it out (all read-only) |
|---|---|---|---|---|
| 1 | Licence, offline access or sign-in fails on a later open (expired offline window, token refresh fails off-network, wrong account signed in to Acrobat) | Access | Bytes unchanged but it stops opening; often time- or network-dependent | `reproduce` and `verify` show **UNCHANGED** bytes and status `PURVIEW_PROTECTED` while Acrobat fails. Retry on the corporate network after signing in again |
| 2 | OneDrive Files On-Demand: the file became online-only (Storage Sense) or was mid-sync when opened | Access / transient | Failures depend on connectivity; Explorer shows a cloud icon | `diagnose` prints `CLOUD_ONLY` with the Windows attributes. `watch` shows the attributes change |
| 3 | A sync conflict or another program replaced the file (a newer server version, or a conflict copy merged back) | Real change | "Different after opening it a few times" | `watch` during 2–3 Acrobat opens: any line after the first means the bytes changed, and you get the time. `verify` against the baseline gives **CHANGED** |
| 4 | File locked by another process (preview pane, Outlook preview, scanner, sync) | Access | Fails intermittently, "can't open" | `diagnose` prints `LOCKED` (Windows error 32). Close Explorer's preview pane and retry |
| 5 | Endpoint DLP/antivirus scanning on open delays or blocks access | Access / performance | Slow first, then fails intermittently | `perf`: local read/hash time is small, but the Acrobat open is slow. Process snapshot shows Defender CPU. Ask IT for the endpoint logs |
| 6 | Re-downloaded copy is actually an HTML sign-in or error page saved as `.pdf` | Wrong content | "Suddenly corrupt" after a fresh download | `diagnose` prints `NOT_PDF` with "HTML web page" |
| 7 | Incomplete copy (USB, network share, interrupted download or sync) | Damage | Can't be fixed by reopening | `TRUNCATED`, `ZEROED`, `EMPTY` or `PURVIEW_PAYLOAD_DAMAGED`, and the hash differs from the backup |
| 8 | Acrobat profile or cache problem (the viewer is broken, the file is fine) | Viewer | Other protected files fail too | Open the verified backup copy, or the same file on another laptop. If it opens there, the file is fine |
| 9 | Acrobat saved changes to the file (Reader normally can't edit a protected file; if it ever saves, the bytes change) | Real change | Changed after opening | `watch` while opening and closing in Acrobat |
| 10 | Genuine storage corruption | Damage | Rare | Hash differs from the baseline **and** no program wrote to the file during `watch` sessions; check the disk with IT |

**The key test.**
1. Record a baseline.
2. Run `watch` while you open and close the file in Acrobat 2–3 times.
3. Run `reproduce`.

What the results mean:
- **Bytes never change but Acrobat stops opening it:** an access, licence or viewer problem (hypotheses 1, 2, 4, 5, 8). It is not corruption.
- **Bytes change:** `watch` shows when, and you can match that to what you did (sync, save, copy).

**Done here [Tested]:**
- opening the same file six times read-only leaves its hash and modified time unchanged;
- `watch` catches a write by another program;
- truncated, zero-filled, empty, HTML-renamed, OLE-renamed, garbage-after-header and damaged-xref files are each classified as damage or wrong content, not as access problems.

---

## 5. Problem A: slowdowns

**Likely factors [Hypothesis]**, each measurable:
- licence acquisition over the network on every open;
- OneDrive hydration of online-only files;
- endpoint scanning;
- Acrobat start-up and plug-ins;
- large files on a synced folder.

`pdf_doctor.py perf` separates them:
- Stat, read+hash and parse are timed locally, three times each. If these take milliseconds while Acrobat takes many seconds, the delay is in the viewer, the licence or scanning, not the disk.
- The file's OneDrive state is printed. An online-only file isn't read, so measuring doesn't start a download.
- A CPU and memory snapshot (with `psutil`) of Acrobat, OneDrive, Defender, the Purview client and browsers is taken. Run it once while idle and once while Acrobat is opening the file.

**Mitigations that need no security change:**
- keep the file "Always keep on this device";
- open it once while online before travelling;
- close the preview pane;
- present from the local pinned copy.

---

## 6. Architecture

```
Protected PDF ──► detect (integrity + access state) ──┬─► PURVIEW / PASSWORD / LOCKED / CLOUD_ONLY ─► stop, explain, advise
                                                      ├─► damaged / not a PDF ─► stop, point to the verified backup
                                                      └─► OK (readable, unencrypted, editable)
                                                             │
                     your detector (hook) ◄── page text ◄────┘   (in memory only)
                             │ substrings / offsets
                             ▼
               redact: annotations ► apply_redactions (text, pixels, vector art removed)
                       ► scrub (metadata, XMP, attachments, JavaScript, hidden text)
                       ► save to private staging file ► validate ► exclusive publish (never overwrites)
                       ► original re-hashed: must be unchanged ► audit entry (no content)
                             │
                             ▼
               classification: output is UNLABELED; apply the approved label through a supported route
```

| Module | Responsibility |
|---|---|
| `pdfguard/detect.py` | Classify a file into 16 statuses with evidence. Reads once, read-only, and parses from memory. |
| `pdfguard/integrity.py` | SHA-256 snapshots, baseline manifest (written atomically), verify, verified read-only backups, restore to a new path, exclusive publish, readiness, change watcher. |
| `pdfguard/redact.py` | The detector hook, permanent redaction, fail-closed validation. |
| `pdfguard/perf.py` | Timings and process snapshots. |
| `pdfguard/audit.py` | JSON-lines audit log. Refuses fields such as `text` or `content`. |
| `pdf_doctor.py` | IDE entry point (`RUN_CONFIG`) and CLI. Writes a JSON report for every run. |
| `relabel.py` (existing) | Supported label change on Office originals, plus a labeled PDF export (`KeepIRM`). |

**Statuses** (from `detect.STATUSES`):

| Category | Statuses |
|---|---|
| ok | `OK`, `PERMISSIONS_RESTRICTED` |
| access | `PURVIEW_PROTECTED`, `PASSWORD_PROTECTED`, `LOCKED`, `ACCESS_DENIED`, `CLOUD_ONLY`, `MISSING`, `UNREADABLE` |
| damaged | `EMPTY`, `ZEROED`, `TRUNCATED`, `MALFORMED`, `OK_REPAIRED`, `PURVIEW_PAYLOAD_DAMAGED` |
| wrong content | `NOT_PDF` |

**Integrity safeguards:**
- the original is read-only, always;
- SHA-256 before and after every redaction;
- page counts are compared;
- redacted strings are searched for in the extracted text, every decompressed stream and every object;
- the detector is re-run on the output;
- unapplied redaction annotations are rejected;
- output goes to a private staging file, is validated, then published with exclusive create and verified by hash;
- staging files are removed even on failure.

**Interpreting hashes (as you asked):**
- Same hash: the bytes didn't change. It does not prove the file will open (a licence is still needed).
- Different hash: the bytes changed. It does not prove corruption (a legitimate save changes them too).

So every result pairs the hash verdict with the detect status.

**Your masker integration.** Write one function in your own module. It isn't copied into this repository:

```python
def find_pii(page_text: str):
    return ["900-12-3456", (start, end), ...]   # substrings and/or offsets into page_text
```

Then set `"masker": "my_masker:find_pii"` and `"masker_path": r"C:\path\to\folder"`. Redaction fails closed when:
- an item can't be located on the page;
- offsets are invalid;
- a page is image-only (scanned) and `allow_image_pages` is off;
- the detector still finds anything in the output.

Error messages identify an item by a short hash, never by its text.

**Scope.** Redaction applies only to PDFs you can already read and edit (status `OK`). Protected files are refused. To redact a protected document:
1. obtain an authorized readable version through a supported route (section 2);
2. redact that version;
3. label the result through a supported route.

---

## 7. Running it on the laptop (no shell)

1. Install `requirements-pdf.txt` into your IDE's interpreter (README section 10). That installs pypdf, cryptography and psutil. If PyMuPDF is allowed, install it as well, for redaction. Every step below except redaction works without PyMuPDF.
2. Open `pdf_doctor.py`, set `RUN_CONFIG["paths"]` to the PDF, and set `mode`, running these one at a time:
   1. `diagnose` on `test.pdf`. Expect `PURVIEW_PROTECTED`, "embedded encrypted payload present".
   2. `baseline`, then `backup`. A verified read-only copy goes into `%LOCALAPPDATA%\PdfGuard\vault`. It keeps its encryption. Confirm your data policy allows a local copy there.
   3. `watch` with `watch_seconds` at 300: open and close the file in Acrobat 2–3 times during the watch.
   4. `reproduce` and `verify`.
   5. When Acrobat next refuses the file: run `diagnose` and `verify` immediately. "UNCHANGED + PURVIEW_PROTECTED" means an access problem, not corruption.
   6. `perf` once while idle and once while Acrobat is opening the file.
   7. The day before the presentation: `readiness`. Then open the file once in Acrobat Reader on that laptop.
3. Reports go to `%LOCALAPPDATA%\PdfGuard\reports\*.json`, and the audit log to `audit.jsonl`. Send the reports, not the PDF, if IT needs evidence.

---

## 8. Technologies evaluated

| Technology | Verdict |
|---|---|
| **PyMuPDF** | **Used.** Structural parse, repair detection, embedded-payload measurement, redaction (`apply_redactions` removes text, image pixels and vector art), scrub. Can't decrypt Purview payloads. |
| **hashlib, tempfile, pathlib/os** | **Used.** Hashes, private staging, exclusive create. |
| **psutil** | **Used (optional).** Process snapshots. |
| **pywin32** | **Used** by `relabel.py` for Office's documented label and export APIs. File attributes come from `os.stat` (no pywin32 needed). |
| **pypdf** | **Used as the fallback parser** when PyMuPDF is blocked: strict/lenient parse (to detect repairs), encryption and permissions, page count, embedded payload. It can't permanently redact, so redaction stays PyMuPDF-only. |
| pdfplumber | Not needed. Extraction only, built on pdfminer. Neither it nor pypdf decrypts Purview content. |
| **Adobe interfaces** | Acrobat Reader "does not support OLE automation, except for the PDF browser controls provided in the AcroPDF object" [Documented, Adobe]. The `AcroExch` objects need paid Acrobat. Not used. |
| pywinauto / pyautogui / UI Automation | Rejected. Driving Acrobat's UI would mainly serve to automate print or export, which is the circumvention in section 2. UI scripting is also brittle for a presentation-critical flow. |
| MIP SDK | Not used, as you preferred. It is the supported programmatic decryption route (C++/.NET/Java; needs an app registration and rights such as EXTRACT/OWNER). Only relevant if IT approves a headless decrypt workflow. |
| Microsoft Graph `assignSensitivityLabel` | Documented for files in SharePoint/OneDrive. Needs `Files.ReadWrite.All`, is metered, and needs PDF labeling enabled by IT. See README section 8. Not built. |

---

## 9. Answers to the investigation questions

- **Is the file corrupted?** Unknown until `diagnose`, `verify` and `watch` have run on it. "Won't open" alone is not evidence of corruption.
- **Is Purview responsible?** Not established. Protection explains the browser notice [Documented]. Licence or offline expiry *could* explain later failures [Hypothesis 1]. The tests in section 4 decide it.
- **Does the printed copy keep the label or encryption?** No. Microsoft documents that print to PDF loses them, and `diagnose` on the copy shows it.
- **Is that a legitimate label change?** No. No labeling action happened; the protection was lost.
- **Can Python remove the protection?** Not with PDF libraries, and this tool doesn't try. The supported decryption route is the MIP SDK, with rights.
- **Can Acrobat Reader be automated?** Not via COM (Reader has no OLE automation beyond the AcroPDF browser control). Its UI could be scripted, but that isn't appropriate here.
- **Can the presentation be made safe?** Yes, for the parts under your control: a pinned local copy, baseline, verified backup, readiness check, and one test open on the presentation laptop. Licence availability is outside local control: open the file once while online beforehand.
- **Can masking be integrated?** Yes, for readable PDFs, through the detector hook with permanent redaction and validation. Protected PDFs first need an authorized readable version.
- **Will the tool ever corrupt a file?** It never opens an original for writing (tested: hashes and modified times are unchanged after repeated runs). Outputs are created exclusively, validated and hash-checked. On any failure they are removed.

---

## 10. Limits and prerequisites

- Windows behaviour (attributes, sharing violations) follows the Windows SDK and Python documentation. It was exercised here with simulated values, not on Windows.
- The Purview sample in the tests is a **synthetic look-alike**: the marker names plus an embedded payload of random bytes. A real protected PDF may differ in details. Run `diagnose` on `test.pdf` and send me the evidence lines (they contain no document text) if anything looks wrong.
- Image-only (scanned) pages can't be checked for PII from text. They are blocked unless you allow them explicitly.
- The redacted output is unlabeled, because metadata is scrubbed so no PII survives there. Apply the approved label through a supported route before sharing.
