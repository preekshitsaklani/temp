# AMEX Restricted → AMEX Public relabel tool (Excel, Word and their PDFs)

Give it a **file**, a **folder** or a **.zip**. For every Excel and Word file it finds, it reads the sensitivity label. If the file is **AMEX Restricted**, it saves a copy labeled **AMEX Public** named `<name>_SB<ext>`. For a PDF that was made from one of those files, Word or Excel also saves the Public copy as `<name>_SB.pdf` (§1.1). Your masking app then processes the copies.

| Script | What it does |
|---|---|
| `relabel.py` | The tool: `inspect` (show labels, read-only) and `relabel` (Restricted → Public) |
| `diagnose.py` | Environment checks if something doesn't work: Python, pywin32, Excel/Word labeling support |
| `make_synthetic.py` | Test files with fictional data only (`.xlsx`, `.docx`) |
| `pdf_doctor.py` | Protected-PDF diagnostics, integrity baselines, verified backups, readiness check, redaction hook (§10) |

Everything runs inside one Python process: no CMD, PowerShell, batch files or child processes. You can use your IDE's **Run** button.

## 1. What happens to each file

1. **A `.zip`** is extracted into a new folder next to it (`Batch.zip` → `Batch\`, or `Batch (2)\` if `Batch\` already exists). The zip itself is only read. Subfolders and zips inside the zip (up to 3 levels) are included.
2. **Excel or Word is chosen per file** from its type:
   - Excel: `.xlsx .xlsm .xlsb .xltx .xltm`
   - Word: `.docx .docm .dotx .dotm`
3. **The label is read** in a hidden Excel or Word instance, signed in as you:

   | File's label | Result |
   |---|---|
   | **AMEX Restricted** | A copy gets **AMEX Public**, is verified, and is saved as **`<name>_SB<ext>`** next to the file (or in `--output-dir`). Summary: **OK** |
   | **AMEX Internal** or **AMEX Public** | Nothing to do: your masker can read these already. No copy. Summary: **SKIPPED** |
   | Another label, or none | Summary: **FAILED**, with the label IDs found |

4. **Other files:**
   - legacy `.xls`/`.doc` are reported (they can't carry labels; save them as `.xlsx`/`.docx` first);
   - PDFs: see §1.1;
   - anything else is ignored.

**Checked first:** before any file is copied, the tool starts each Office app the batch needs once, opens a new blank file (closed without saving) and reads its label. A missing pywin32, or an Office build without built-in labeling, then gives one clear error instead of the same failure on every file.

**Source files are never changed.** Each file is copied to a local staging folder, relabeled there, checked, and only then published. Existing files are never overwritten. Files whose names already end in `_SB` are outputs of earlier runs and are not processed again.

### 1.1 PDFs

Microsoft offers no API that Python or Office can call to change the label of an **existing** PDF, so the tool never edits a PDF. Instead, the PDF is made again from its Word or Excel original:

1. **A PDF is matched to its original by name**, in the same folder: `Report.pdf` ↔ `Report.docx` (or `Report.xlsx`, etc.; case doesn't matter).
2. When that original is Restricted and gets its `_SB` copy, Word or Excel saves the **verified Public copy** as **`Report_SB.pdf`**, using its own PDF export (`ExportAsFixedFormat`, the same feature as File > Export > PDF). The original PDF is not changed.
3. **The new PDF is checked before it is published:**
   - It must not name the Restricted label, or any label other than Public. Otherwise it isn't published.
   - It must not be encrypted. Otherwise it isn't published, unless you use `--allow-encrypted-output`.
   - The tool reports whether the Public label ID was found in the PDF's metadata:
     - **"Public label found in the PDF"**: confirmed.
     - **"no label found in the PDF's metadata"**: the PDF was still published (its content comes from the Public copy), but check its label in Edge or File Explorer.

   What Microsoft documents:
   - PDFs made with File > Save As / Export > PDF inherit the label ([Microsoft Learn: PDF support](https://learn.microsoft.com/purview/sensitivity-labels-office-apps#pdf-support)).
   - **Word's scripting call:** [`Document.ExportAsFixedFormat`](https://learn.microsoft.com/office/vba/api/word.document.exportasfixedformat) says its `KeepIRM` argument "also specifies whether to copy labels to the PDF". The tool sets it to True.
   - **Excel's scripting call:** [`Workbook.ExportAsFixedFormat`](https://learn.microsoft.com/office/vba/api/excel.workbook.exportasfixedformat) has no such argument, and its page doesn't say whether the label is copied.

   That's why the tool checks every PDF instead of assuming. For Excel especially, the check is what confirms the label.
4. A PDF problem never stops the Word/Excel copy. It is reported on its own line.

Summary statuses for PDFs:
- **PDF OK**: `Report_SB.pdf` was made from `Report.docx`.
- **MANUAL**: no new PDF could be made. The message says why:
  - no Word/Excel file with the same name next to it;
  - two possible originals (`Report.docx` and `Report.xlsx`);
  - the original was skipped (already Public/Internal) or failed.

  For these, put the original next to the PDF and run again, or use the Purview client in File Explorer.

`pdf_copies` in `RUN_CONFIG` (or `--pdf-copies`) chooses when PDFs are made:
- `"matching"` (default): only for originals that have a PDF next to them;
- `"all"`: for every relabeled file;
- `"none"`: never.

`inspect` on an unprotected PDF shows the label IDs named in its metadata, and which configured label they are.

**Zip safety:**
- Not extracted, and reported: entries whose names point outside the folder, links, and password-protected entries.
- Limits: 10,000 files and 4 GB unpacked. For anything larger, unzip it yourself and give the folder.

## 2. What it needs (Purview rules are enforced by Office)

Excel and Word make the label change themselves, through Microsoft's documented object model (`SensitivityLabel.GetLabel` / `CreateLabelInfo` / `SetLabel`), under **your** Office identity. Nothing edits file XML, removes encryption by itself or works around a policy. You need:
- **Microsoft 365 Apps** desktop Excel and Word with built-in sensitivity labeling, signed in with your work account. The legacy AIP add-in doesn't expose `SensitivityLabel`.
- Usage rights on the Restricted files ([Microsoft Learn: Configure usage rights](https://learn.microsoft.com/purview/rights-management-usage-rights)):
  - **Allow Macros (OBJMODEL)**, for programmatic access;
  - **Edit** and **Save**;
  - the right to remove encryption when AMEX Public has none (**Full Control/OWNER** includes it).
- A label policy that allows the downgrade. The justification you enter is recorded by Purview.

## 3. Install (no shell needed)

You need Windows and Python 3.9+. Install into **the interpreter your IDE uses**, either with the IDE's package manager or by pasting this into its Python console:

```python
import subprocess, sys
base = r"C:\path\to\amex-relabel"
subprocess.check_call([sys.executable, "-m", "pip", "install", "-r", base + r"\requirements.txt"])      # pywin32
subprocess.check_call([sys.executable, "-m", "pip", "install", "-r", base + r"\requirements-dev.txt"])  # optional: test files
```

## 4. Configure `labels.json`

Copy `labels.example.json` to `labels.json` and fill in the GUIDs:
- All labels share **one tenant ID** (`site_id`).
- **Each label has its own label ID** (`label_id`).
- A label is the same in Excel and Word, so one entry covers both.

| Entry | Required | Used for |
|---|---|---|
| `restricted` | yes | Files to relabel |
| `public` | yes | The label they get; files that already have it are skipped |
| `internal` | optional | Files that already have it are skipped. Also possible as the target with `--target internal` |

To read the IDs, run `python relabel.py inspect <file>` on one file of each label. Once `labels.json` exists, `inspect` also prints `Configured: Restricted / Internal / Public`, or `NOT one of the labels in labels.json`.

Other notes:
- Leave out `internal`, or keep its placeholder, if you don't need it.
- If one label shows more than one ID, list the extra ones in `"other_label_ids": [...]` for that entry.
- Only the GUIDs are checked. Label names are just for display.

## 5. Run

**IDE:** open `relabel.py`, fill in `RUN_CONFIG` at the top, and click **Run**:

```python
RUN_CONFIG = {
    "mode": "relabel",                          # or "inspect" to only look
    "paths": [r"C:\Work\Batch.zip"],            # files, folders and/or .zip files
    "recursive": False,                         # for folders: include subfolders (zips always do)
    "justification": "Approved by ... for masking",
    "target": "public",
    "output_dir": "",                           # empty: next to each file
    "output_suffix": "_SB",                     # Book.xlsx -> Book_SB.xlsx
    "pdf_copies": "matching",                   # "matching", "all" or "none" (§1.1)
    ...
}
```

**Python console / run configuration:**

```text
python relabel.py inspect  "C:\Work\Batch.zip"
python relabel.py relabel  "C:\Work\Batch.zip" --justification "Approved by …"
python relabel.py relabel  "C:\Work\Folder" --recursive --justification "…"
python relabel.py relabel  "C:\Work\Book.xlsx" "C:\Work\Letter.docx" --justification "…"
       [--output-dir D:\Local\Out] [--output-suffix _SB] [--pdf-copies matching|all|none]
       [--target public|internal] [--config labels.json] [--timeout 300]
```

The summary lists every file as **OK** (with a `+ PDF` line when a PDF was made), **PDF OK**, **SKIPPED**, **MANUAL** (PDF) or **FAILED**.
- Exit codes: `0` done, `1` a failure, `2` no failures but a PDF needs a manual step or wasn't made, `130` canceled.
- A log is written to `logs\relabel_YYYYMMDD.log`.
- An audit report (paths, hashes, label IDs, no file content) goes to `logs\reports\`.

The `_SB` copies are unencrypted and still contain PII until your masking app has run. Keep them in a local, non-synced folder, and delete them after masking.

## 6. Messages

| Message (start) | Cause | Fix |
|---|---|---|
| `opened the staging copy read-only. Check your permissions` | No Edit/Save right on the Restricted file | Owner or Purview admin grants Edit |
| Office can't open the file / `0x80070005` | No View or Allow Macros (OBJMODEL) right, or not signed in | Rights including OBJMODEL; sign in to Office |
| `Office did not accept the Public label` | Label policy forbids the downgrade, or Public isn't published to you | Purview admin changes the label policy |
| `applied the Public label, but the saved file is still an encrypted …` | AMEX Public encrypts, or you can't remove encryption | Full Control (OWNER), or a Public label without encryption |
| `0x80020006` on `SensitivityLabel` | No built-in labeling in this Office build | Microsoft 365 Apps with built-in labeling |
| `Expected the configured Restricted label, but … reports …` | The file's label isn't one in `labels.json` | Check the IDs with `inspect` |
| `Output already exists` | An `_SB` file is already there | Delete or move it, or use `--output-dir` |
| `password-protected in the zip` | The zip entry needs a password | Unzip it yourself, then give the folder |
| `could not save the Public copy as PDF` | Office's PDF export failed. Microsoft documents one cause for Excel: the PDF add-in isn't installed. The full Office error is in the message | The `_SB` Word/Excel copy is fine; make the PDF from it in Office (File > Export > PDF) |
| `PDF not published: it still names the Restricted label` | Office put the old label in the PDF | Report it; make the PDF in Office from the `_SB` copy and check its label |
| `The PDF Office saved is … encrypted` | AMEX Public encrypts, or your rights keep the PDF encrypted | Same as for still-encrypted Office copies |
| `no Word or Excel file named … next to it` | The PDF's original isn't in the folder or zip | Put the original next to it with the same name, or use the Purview client |

For anything else, run `python diagnose.py --file <file>`. It prints each step's exact error and saves the output to `logs\diagnose_<pid>.txt`, with no file content.

## 7. Testing

`python -m unittest discover -s tests -v`

`tests/test_relabel.py` uses fake Excel/Word objects that mirror the Office object model, so it runs on any OS. It covers:
- Restricted → Public, verified, and saved as `_SB`;
- Internal and Public files skipped;
- wrong label, read-only open, still-encrypted output;
- no overwrite, and source unchanged;
- timeouts and the watchdog;
- `.zip` input: nested zips, names pointing outside the folder, links, password-protected entries, size and count limits, damaged zips;
- PDFs: Word and Excel export arguments; export only after the Public label is confirmed; label found in plain or compressed PDF metadata; PDFs naming Restricted or another label not published; encrypted PDFs; export failures; no overwrite; matching by name (case-insensitive), two possible originals, original skipped or failed; a zip with a Word file and its PDF;
- the check before the batch (runs once per Office app, stops everything if pywin32 or labeling is missing, skipped for PDF-only runs);
- the command line and `RUN_CONFIG`.

**What was tested where:**
- **Here (Linux):** all 178 tests pass (125 for `relabel.py`, 53 for `pdfguard`). The command line was also run on a synthetic `.zip` and on PDFs (`inspect` and `relabel`).
- **Not tested here: real Excel, Word or Purview**, including whether Office's PDF export carries the label when called from a script. No Windows or Office is available in this environment. Do the checks below.

**Before real data, on Windows with fictional data only:**
1. Make the test files:
   - `python make_synthetic.py C:\Temp\T\book.xlsx` and `python make_synthetic.py C:\Temp\T\letter.docx`. Open each, apply **AMEX Restricted**, and save.
   - In Word, use File > Save As > PDF on the Restricted `letter.docx`, to get `letter.pdf`.
   - Make one more file labeled AMEX Public or Internal, for example `done.docx`.
2. `python diagnose.py --file C:\Temp\T\book.xlsx --file C:\Temp\T\letter.docx`: every step should be OK.
3. Zip the four files into `C:\Temp\Batch.zip` (File Explorer → Send to → Compressed folder).
4. Run `python relabel.py relabel C:\Temp\Batch.zip --justification "Synthetic test"`.
5. Expect:
   - `C:\Temp\Batch\book_SB.xlsx` and `letter_SB.docx`, which open with **AMEX Public**;
   - `letter_SB.pdf`, shown as **PDF OK**. Open it in Edge and check that it shows **AMEX Public**. Note whether the summary said "Public label found in the PDF". If it said "no label found", the scripting call doesn't carry the label in your Office build; use File > Export > PDF on `letter_SB.docx` instead;
   - `letter.pdf` unchanged (still Restricted);
   - `done.docx` shown as SKIPPED;
   - no leftover `EXCEL.EXE`/`WINWORD.EXE` processes;
   - nothing left in `%LOCALAPPDATA%\AmexRelabel\staging`.
6. Run it again on the folder `C:\Temp\Batch`. The `_SB` files are not picked up again.

## 8. PDFs without a Word/Excel original: Microsoft Graph (needs IT authorization; not built)

For a PDF whose original isn't available, the only documented API that changes its label is Microsoft Graph [`driveItem: assignSensitivityLabel`](https://learn.microsoft.com/graph/api/driveitem-assignsensitivitylabel). It works on files **stored in SharePoint or OneDrive**, not on files on your laptop. It isn't built into this tool, because every prerequisite below needs your IT/Purview administrators:

| Prerequisite (from Microsoft's documentation) | Who |
|---|---|
| The PDFs are in SharePoint/OneDrive, with [sensitivity labels and PDF support enabled](https://learn.microsoft.com/purview/sensitivity-labels-sharepoint-onedrive-files#adding-support-for-pdf) for the tenant | SharePoint/Purview admin |
| An Entra ID app registration with the **Files.ReadWrite.All** permission (delegated: acts as you, with your rights), plus admin consent | Entra admin |
| Approval to use this **protected API** ("more validations, beyond permission and consent") | Microsoft, requested by IT |
| **Metered API** billing [set up](https://learn.microsoft.com/graph/metered-api-setup) (an Azure subscription); charges may apply | IT / Azure owner |
| The global Microsoft cloud (not US Government or 21Vianet) | — |

What the call needs, per the documentation:
- the label ID (`sensitivityLabelId`, the same `label_id` as in `labels.json`);
- `justificationText`, which is **required when downgrading** (Restricted → Public);
- an access token for your account.

The call returns `202 Accepted`, and the label change completes in the background; the response includes a URL to check its progress. Documented failures include `423 Locked` and, for some encrypted labels, `Not Supported` in app-only mode. Once IT has set these up, this route can be added to the tool as a separate, opt-in step.

## 9. Earlier issue: `CreateJobObject` traceback

The first version ran Excel through a hidden worker process and created a Windows Job Object (`relabel.py:185`). That call is unnecessary for labeling, and it is the kind of process-control call that endpoint security watches. It was removed, along with process enumeration and terminate/quota handles. The tool now runs a dedicated hidden Office instance in a thread, with a watchdog that can stop only that instance. `python diagnose.py --probe-job-object` reproduces the old call with full error codes.

## 10. Protected PDFs: `pdf_doctor.py` (diagnose, protect, redact)

This is for "the PDF corrupts after a few opens", slow opening, and getting a protected PDF ready for a presentation. The full investigation, the ranked hypotheses and the design are in [`docs/PDF_RELIABILITY_REPORT.md`](docs/PDF_RELIABILITY_REPORT.md).

The tool:
- reads originals read-only;
- never decrypts Purview content;
- never uses a virtual printer;
- never sends anything over the network.

**Install** (all optional; the byte-level checks work with no packages at all):

| Package | Gives you | Licence |
|---|---|---|
| none | Every mode except `redact`. Detects empty, zero-filled, truncated, HTML/Office-renamed and Purview-wrapped files, plus locks and online-only files. Hashes, baselines, backups, readiness, watch. | — |
| `pypdf` + `cryptography` | Adds structural checks: parse errors, repaired files, password vs. permissions, page count, payload present | BSD / Apache-BSD |
| `pymupdf` | The same checks, plus **redaction** | AGPL-3.0 or commercial (check with your organization) |
| `psutil` | Process snapshots in `perf` | BSD |

`requirements-pdf.txt` installs the pypdf option. If your office proxy blocks PyMuPDF, use that one:

```python
import subprocess, sys
subprocess.check_call([sys.executable, "-m", "pip", "install", "-r", r"C:\path\to\amex-relabel\requirements-pdf.txt"])
```

The parser is chosen automatically: PyMuPDF if installed, otherwise pypdf, otherwise byte checks only. `diagnose` prints which one was used. If pip can't reach any package index, ask IT whether there is an approved internal mirror. Don't route around the proxy.

Redaction needs PyMuPDF. pypdf can't remove text from a page; it could only draw a box over the text, which leaves it underneath, so it isn't used for redaction.

**Run:** open `pdf_doctor.py`, edit `RUN_CONFIG` (`mode` and `paths`), and press Run.

| `mode` | What it does | Writes |
|---|---|---|
| `diagnose` | Status and evidence: damaged, access-blocked (Purview, password, lock, online-only) or fine | report only |
| `reproduce` | Reads and parses the file `repeat` times and confirms the bytes never change | report only |
| `watch` | Lists every change to the file while you open it in Acrobat | report only |
| `baseline` / `verify` | Records SHA-256 hashes, or compares files with them | `baseline.json` |
| `backup` | Byte-for-byte copy into the vault, verified and read-only (stays encrypted) | vault copy |
| `readiness` | Pre-presentation check: intact, unchanged, local, unlocked, backed up | report only |
| `perf` | Times read, hash and parse, and snapshots the viewer, sync and antivirus processes | report only |
| `redact` | Permanent redaction of **readable** PDFs with your own detector (`masker` = `"module:function"`) to `<name>_REDACTED.pdf` | new file only |

Everything goes under `work_dir` (default `%LOCALAPPDATA%\PdfGuard`): reports, the audit log, the manifest, the vault and staging. Exit code 0 means everything is fine; 1 means at least one file needs attention.

**Your masker:** a function `find_pii(page_text) -> list of substrings or (start, end) offsets`, kept in your own module. Redaction is refused for protected, encrypted or permission-restricted PDFs. It fails closed when an item can't be located, when a page is image-only (unless `allow_image_pages`), or when anything detected is still present after redaction. The output is unlabeled: apply the approved label through a supported route.

**Testing:** 53 tests in `tests/test_pdfguard.py` (detection tests run under both PyMuPDF and pypdf) use synthetic files only. They cover good, password, permission-restricted, Purview look-alike, truncated, zero-filled, empty, HTML-renamed, OLE-renamed, malformed and damaged-xref files; repeated-open stability; watch; baseline, backup and restore; readiness; redaction; and the CLI. The Purview sample is a look-alike, not a real protected file. Nothing has been run on Windows, Acrobat or Purview yet: §7 of the report lists the steps for your laptop.
