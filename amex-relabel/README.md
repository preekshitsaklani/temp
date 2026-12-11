# AMEX Restricted → mask PII → AMEX Public (Excel, Word, PDF)

Version 3 adds **PII masking** to the existing relabel tool. Supported files are masked **while they are still Restricted**, validated, and only then given the **AMEX Public** label.

| Script | What it does |
|---|---|
| `sanitize.py` (**new, main tool**) | Identify → check protection and rights → mask → validate → classify → publish → audit, for Excel, Word and PDF |
| `relabel.py` (v2, kept) | Label change only (no masking). `sanitize.py` reuses its Office runner, label and publishing code |
| `diagnose.py` | Environment checks: Python, pywin32, Excel/Word labeling, PyMuPDF, file format and protection |
| `make_synthetic.py` | Fictional-PII test files (`.xlsx`, `.docx`, `.pdf`) |

Everything runs inside one Python process: no CMD, PowerShell, batch files or child processes. You can use your IDE's **Run** button.

---

## 1. Feasibility summary

| Format | Mask PII | Apply Public after validation | How |
|---|---|---|---|
| Excel `.xlsx .xlsm .xlsb .xltx .xltm` (Restricted, Purview-encrypted) | **Yes** | **Yes** | Desktop Excel (COM), your identity and rights |
| Word `.docx .docm .dotx .dotm` (Restricted, Purview-encrypted) | **Yes** | **Yes** | Desktop Word (COM), your identity and rights |
| PDF, unprotected | **Yes** (true redaction) | **No**: Python can't label PDFs; output is reported as *needs label* | PyMuPDF |
| PDF, standard encryption (password/permission flags) | Only if its flags allow Modify + Copy, or you have the owner password | No | PyMuPDF, flags enforced by this tool |
| PDF, Purview/RMS-protected (your case) | **No: blocked**, with the exact requirements | No | Needs rights or an IT-built MIP SDK service (see §3) |
| Office file with a password (not a label) | No (blocked) | No | Remove the password in Office if you're allowed to |
| Legacy `.xls .doc` | No | No | Save as `.xlsx`/`.docx` first |

**Why Excel and Word work:** desktop Office opens a Purview-encrypted file with the signed-in user's license. The Office object model can then read and change the content and the label, inside Office. Purview enforces your usage rights the whole time. You need these rights on the Restricted files ([Microsoft Learn: Configure usage rights](https://learn.microsoft.com/purview/rights-management-usage-rights)):
- **Allow Macros (OBJMODEL)** for programmatic access;
- **Edit** and **Save** to write the masked copy;
- the right to remove encryption when the Public label has none (**Full Control/OWNER** includes it).

Your label policy must also allow the downgrade, usually with a justification.

**Why your PDFs can't be processed automatically:** see §3. In short, the content is encrypted for the Rights Management service. Python has no supported way to decrypt it. Microsoft's own SDK only lets an unattended program extract content when the user holds **OWNER or EXTRACT**, and your PDFs grant neither.

---

## 2. Architecture (`sanitize.py`)

```
input files / folders / .zip files (a .zip is extracted to a new folder next to it, nested zips too)
  │
  ├─ 1 Identify (detect.py, read-only bytes)
  │     ZIP + [Content_Types].xml → Excel/Word, unencrypted
  │     OLE + DRMEncryptedDataSpace → Office, Purview/RMS     OLE + StrongEncryptionDataSpace → Office, password
  │     %PDF + MicrosoftIRMServices → PDF, Purview/RMS        %PDF + /Encrypt → PDF, standard encryption
  │     extension ≠ content, legacy binary, unknown → BLOCKED
  │
  ├─ Excel/Word ───────────────────────────────────────────────────────────────────────────
  │   2 copy to %LOCALAPPDATA%\AmexRelabel\staging (copy stays Restricted + encrypted)
  │   3 dedicated hidden Excel/Word (STA thread, own process, watchdog) opens it as YOU
  │       read-only open → BLOCKED (no Edit right) · label ≠ Restricted GUID → FAILED
  │   4 preflight: protection, tracked changes, pivot caches, data model, connections,
  │       embedded objects, macros → BLOCKED per policy (nothing changed)
  │   5 mask via object model (engine_excel.py / engine_word.py) → Save   [still Restricted]
  │   6 reopen → full rescan (Office) → any finding → BLOCKED, Public never applied
  │   7 SetLabel(AMEX Public, justification) → confirm → Save
  │   8 reopen read-only → verify label GUIDs → rescan again → optional Save-as-PDF export
  │   9 output unencrypted? → independent package scan of every XML part (package_scan.py)
  │      still encrypted under Public → FAILED (unless --allow-encrypted-output)
  │  10 publish <name>_SB<ext> (never overwrites, hash-verified), delete staging copy
  │
  ├─ PDF ──────────────────────────────────────────────────────────────────────────────────
  │   Purview → BLOCKED (never opened) · standard encryption → flags/passwords enforced
  │   redact (PyMuPDF) → remove annotations/forms/links/attachments/JS/metadata/bookmarks
  │   → save unencrypted to staging → reopen → rescan text + every PDF object string
  │   → publish <name>_SB.pdf, status NEEDS LABEL
  │
  └─ 11 audit report logs\reports\*.json and log logs\relabel_YYYYMMDD.log
        (counts, locations, label GUIDs, hashes, rights decisions; never PII values)
```

**Data-protection properties**
- The source file is never opened for writing; its SHA-256 is checked before and after.
- Unmasked content never exists unencrypted. Masking happens in Office's memory and is saved into the still-Restricted staging copy. The Public label is applied only after validation. PDFs are redacted in memory.
- If anything fails, nothing is published and the staging copy is deleted. A source either gets all of its outputs or none.
- Logs and reports contain PII kinds and locations (sheet position + cell address, story number, page number, XML part name), never the values. Sheet names aren't logged.
- The tool never edits file XML, never removes encryption itself, and never removes sheet, document or PDF protection.

**Modules**

| File | Role |
|---|---|
| `detect.py` | Real format + protection from file signatures ([MS-OFFCRYPTO] data-space names, PDF security handler) |
| `pii_rules.py` | Detection rules (email, SSN format, Luhn-valid cards, phone, column headers, custom patterns, plug-in detector), masking tokens, policies |
| `engine_excel.py` | Excel masking + validation through COM |
| `engine_word.py` | Word masking + validation through COM |
| `engine_pdf.py` | PDF rights decision, redaction and validation (PyMuPDF) |
| `package_scan.py` | Independent, read-only scan of unencrypted Office output packages |
| `sanitize.py` | Pipeline, CLI/IDE entry point, audit |
| `relabel.py` | Shared Office runner (watchdog, dedicated instance), label read/apply, publishing; also the v2 relabel-only CLI |

---

## 3. PDF investigation

### Standard PDF encryption vs Purview/RMS protection

| | Standard PDF security (ISO 32000) | Purview / RMS-protected PDF |
|---|---|---|
| Marker in the file | `/Encrypt` dictionary, `/Filter /Standard` | Security handler `MicrosoftIRMServices` ("Microsoft IRM Protection for PDF"); the real document is an encrypted payload inside a wrapper PDF |
| Key | Derived from a user/owner password (the user password is often empty) | Issued per user by the Azure Rights Management service after sign-in |
| Permissions | `/P` flags (print, modify, copy, annotate, forms, accessibility …). Honoring them is up to each reader | Usage rights (VIEW, EDIT, PRINT, EXTRACT, OWNER …) in a signed license, enforced by Microsoft-aware apps |
| Who can open it | Any PDF library, given the password | Edge, Adobe Acrobat/Reader with MIP support, the Purview client, MIP SDK apps, after you sign in |
| Python (PyMuPDF/pypdf/pdfplumber) | Can open with the password | **Can't** decrypt: unknown security handler, and the key comes from the RMS service |

The viewer message *"This file is protected by Microsoft Purview Information Protection"* means a Purview/RMS PDF. `inspect` reports it as `protection: purview`.

**Your viewer's allowed/restricted list.** It shows allowed: content copying for accessibility, printing; restricted: commenting, editing, form filling, signing. These are PDF permission flags as your viewer presents them. For a protected PDF they reflect the restrictions the viewer enforces from the protection (or the wrapper). They are **not** extra rights for a program. Either way, the list contains **no Edit and no Copy/Extract**. Microsoft's MIP SDK guidance says an application without a user interface must check that **OWNER or EXTRACT** is present before it exposes decrypted content, and "it's the responsibility of application developers to both check and enforce rights" ([MIP SDK: access checks](https://learn.microsoft.com/information-protection/develop/concept-accesscheck)). **Printing permission doesn't authorize extracting, rewriting or unprotecting the content**, so this tool doesn't treat it as if it did.

### Why "Print to PDF" and "Save as PDF" behave differently

Microsoft documents PDF support for labeled Office files ([Use sensitivity labels in Office apps, PDF support](https://learn.microsoft.com/purview/sensitivity-labels-office-apps#pdf-support)):
- **Save As / Export / Send a copy as PDF** is the supported path. The PDF **inherits the label**, and on Windows also its **encryption**. Opening it then needs a MIP-aware viewer.
- **Print to PDF** goes through a printer driver. It is **not supported** for keeping labels. Office warns that the result loses protection, can require a justification, and can block it when a label is mandatory.

So Save-as-PDF gives a labeled (and, for Restricted, encrypted) PDF, while Print-to-PDF gives an unlabeled copy or is refused, depending on policy. That is the inconsistency you saw. This tool uses only the supported path: `--export-pdf` calls Office's `ExportAsFixedFormat` on the **sanitized, Public-labeled** document. The audit report then states whether the Public label GUID is present in the PDF's metadata (best-effort check). Confirm the label in Edge or Acrobat.

### Technology evaluation

| Technology | Recognizes Purview protection | Authenticated access | Reads label | Processes content within existing rights | App registration / admin approval | Sanitized output with classification | Usable here |
|---|---|---|---|---|---|---|---|
| **Office COM (Excel/Word), used here** | Yes, opens transparently | Your Office sign-in | Yes, `SensitivityLabel.GetLabel` | Yes; needs OBJMODEL + Edit; Office enforces rights | No | **Yes**, `SetLabel` after masking | **Yes, Office files only** |
| **MIP SDK** (C++, .NET, Java preview) | Yes (Office files and PDF) | Yes (Entra ID/MSAL, user or service) | Yes | Yes, and the app must check OWNER/EXTRACT for headless decryption | **Yes**: app registration with *Azure Rights Management Services, user_impersonation* and *Microsoft Information Protection Sync Service, UnifiedPolicy.User.Read*, **admin consent** | Yes; can label/protect PDFs | Not from Python; an IT-built .NET/C++ service |
| **Purview Information Protection client** (File Explorer labeler, `Set-FileLabel`, `Get-FileStatus`) | Yes | Your sign-in | Yes | Labels/protects only; doesn't mask | IT installs the client; cmdlets need PowerShell | Can label the PDF you produced | File Explorer: **yes, manual**; PowerShell is blocked on your laptop |
| **Microsoft Graph** (`extractSensitivityLabels` with `Files.Read.All`, `assignSensitivityLabel`) for SharePoint/OneDrive files | Server-side | App/delegated token | Yes | Doesn't mask content | **Yes**: app registration and consent; `assignSensitivityLabel` is a protected, metered API that needs approval | Assigns labels; PDF support isn't stated in the API docs, so verify it | Needs IT |
| **Azure RMS directly** (legacy RMS SDKs) | Yes | Yes | Template info | Same rights model | Yes | Superseded by the MIP SDK | No |
| **Adobe Acrobat/Reader + MIP integration** | Yes (opens MIP-protected PDFs after sign-in) | Your sign-in | Shows the label | Acrobat enforces your rights. Redaction needs Edit, which your PDFs deny | Acrobat Pro licence; Adobe MIP setup by IT | Not documented for automated relabeling of a redacted output | Manual only; automating protected PDFs through Acrobat is not documented, so not used |
| **PyMuPDF** (used here) | **No.** This tool detects the handler itself and blocks | PDF passwords only | No | Reads `/P` flags but doesn't enforce them; **this tool enforces them** | No (AGPL licence review needed) | True redaction; **no label** | Yes, for unprotected/standard-encrypted PDFs |
| **pypdf** | No | PDF passwords only | No | Reads flags; no true redaction | No | No | Not used |
| **pdfplumber / pdfminer.six** | No | PDF passwords only | No | Text extraction only, can't write | No | No | Not used (could be an extra validator) |
| **Python.NET** hosting the MIP .NET SDK | Through the SDK | Through the SDK | Through the SDK | Same OWNER/EXTRACT rule | Same app registration + admin consent | Through the SDK | Technically possible, but Microsoft doesn't support it with Python. A small C# service owned by IT is the supported shape |
| **Native SDK via ctypes/cffi** | Through the SDK | Through the SDK | Through the SDK | Same | Same | Same | Unsupported glue; not recommended |

### What is needed to process your Purview-protected PDFs (pick one)

1. **Best: start from the source.** Mask the Word/Excel original with `sanitize.py --export-pdf`, which gives a validated `_SB.pdf` made by Office's Save-as-PDF.
2. **Rights:** the document owner or Purview admin grants you **EXTRACT (Copy)** or **OWNER (Full Control)**, or relabels the PDF. Then use the Purview client to remove the protection *if the policy allows it*, and run `sanitize.py` on the resulting unprotected PDF.
3. **Automation at scale:** IT builds a .NET/C++ service on the MIP SDK. It needs the app registration above with admin consent, runs under identities that hold OWNER/EXTRACT, and either redacts or calls this tool on the decrypted copy inside a controlled environment. It then labels the output with the SDK.

---

## 4. What gets masked

Masking tokens: `[EMAIL] [SSN] [CARD] [PHONE] [NAME] [ADDRESS] [DOB] [ACCOUNT]`, configurable. Cards can be configured as `[CARD-0005]`.

**Detection** (`pii_rules.py`):
- **Rule-based:** email addresses; SSN-format numbers `123-45-6789`, plus unformatted 9-digit ones as an option; 13–19 digit card numbers that pass the Luhn check; North-American phone formats.
- **Excel columns by header:** *Full Name, Email, Phone, SSN, Card Number, Account Number, Address, Date of Birth …*, in the sheet's first used row and in Excel table headers. Every value below the header is masked.
- **Your own rules:** `custom_patterns` (regular expressions) and `custom_detector`, a `module:function` that returns `(start, end, kind)`. This is where you plug in your existing masking logic. **Names and addresses inside free text can't be found reliably by rules.** Use the custom detector for them.

**Excel:**
- **Masked:**
  - cell values and formulas on every sheet, including hidden and very hidden ones. A formula with PII in its text, or whose recalculated result contains PII, is replaced by its masked value. Formulas that only reference masked cells stay formulas.
  - header-defined columns
  - notes: removed by default, or masked. Threaded comments are removed.
  - hyperlinks containing PII (removed; the cell text is masked)
  - text boxes, shapes, SmartArt, alt text, chart titles
  - page headers and footers (including first/even page)
  - sheet names, defined names
  - document properties and custom properties (`MSIP_Label_*` label metadata is never touched)
  - "remove personal information on save" is set
- **Blocked by default:**
  - pivot caches (policy `refresh` rebuilds them from the masked cells and drops old items)
  - Power Pivot data model
  - connections, queries and external links (a refresh could bring PII back)
  - pictures and embedded objects (policy `remove` or `allow`)
  - protected sheets

**Word:**
- **Masked:**
  - every story range, following `NextStoryRange`: body, tables, all section headers and footers (first/odd/even), footnotes, endnotes, text frames and linked text boxes, comments (when kept)
  - text boxes in the body and in headers/footers
  - shapes and inline-shape alt text
  - hyperlinks
  - fields whose code or result contains PII (unlinked to plain text, then masked)
  - hidden text (searched with hidden text shown)
  - document properties and document variables
  - comments: removed by default
  - **Track Changes is switched off before masking**, so no deleted PII is left in a revision

  Masking uses Word's Find/Replace, which keeps the surrounding formatting.
- **Blocked by default:**
  - editing restrictions
  - existing tracked changes (policy `accept` accepts them)
  - pictures, charts (their embedded workbook) and embedded objects
  - macros

**PDF (unprotected or permitted):**
- PII found in the page text is **removed from the content stream** (true redaction, not a black box over text).
- Annotations, form fields, links, attachments, JavaScript, metadata, XMP, bookmarks and hidden text are removed.
- Images are blocked by default, because text in an image needs OCR. Set policy `pdf_images` to `remove` (removes all images) or to `allow` (after you review them).

**Validation layers:**
1. Office rescan after masking. It must find nothing, or the Public label is never applied.
2. Office rescan after labeling, from a read-only reopen.
3. Package scan of the unencrypted output. It reads every XML part and attribute, including shared strings, comments, chart caches, pivot records, custom XML, docProps and relationship targets. This catches anything the object model didn't reach.
4. PDFs: page text in two extractions, plus every string in every PDF object.

Binary parts (pictures, embedded objects, VBA) can't be scanned. They block publishing unless policy `embedded_content` is `allow`.

---

## 5. Install (no shell needed)

Requirements:
- Windows
- Microsoft 365 Apps desktop Excel and Word with built-in sensitivity labeling, signed in with your work account
- Python 3.9+

Install into **the interpreter your IDE uses**, either with the IDE's package manager or by pasting this into its Python console:

```python
import subprocess, sys
base = r"C:\path\to\amex-relabel"
subprocess.check_call([sys.executable, "-m", "pip", "install", "-r", base + r"\requirements.txt"])
# Optional:
subprocess.check_call([sys.executable, "-m", "pip", "install", "-r", base + r"\requirements-pdf.txt"])  # PDF redaction
subprocess.check_call([sys.executable, "-m", "pip", "install", "-r", base + r"\requirements-dev.txt"])  # test files
```

| Package | Needed for | Notes |
|---|---|---|
| `pywin32` | Excel/Word (required) | |
| `pymupdf` | PDF redaction (optional) | **AGPL-3.0** or a commercial licence from Artifex: get approval first. Without it, PDFs are reported as blocked and Office files are unaffected |
| `openpyxl`, `python-docx` | `make_synthetic.py`, tests (optional) | |
| `pandas` | not used | |

## 6. Configure

1. `labels.json`: copy `labels.example.json` and fill in the GUIDs. All labels share **one tenant ID** (`site_id`), and **each label has its own label ID**:

   | Entry | Required | Used for |
   |---|---|---|
   | `restricted` | yes | Files that must be masked/relabeled |
   | `internal` | optional | Files your masker can already read; also a possible target (`--classification internal`, `relabel.py --target internal`) |
   | `public` | yes | Default target; files your masker can already read |

   A label is the same in Excel and Word, so one entry covers both. Run `python sanitize.py inspect <files>` on one file of each label to read the IDs. Once `labels.json` exists, `inspect` also prints `Configured: Restricted / Internal / Public`, or `NOT one of the labels in labels.json`. Leave out `internal`, or keep its placeholder, if you don't need it. If one label ever shows more than one ID, list the extra IDs in `"other_label_ids": [...]` for that entry. They are used for recognition only; `label_id` is the one that gets applied. Only GUIDs are enforced; names are informational.
2. `masking.json` (optional): copy `masking.example.json`. It contains tokens, header rules, `custom_patterns`, `custom_detector` and these **policies**:

| Policy | Default | Options |
|---|---|---|
| `comments` | `remove` | `mask` |
| `embedded_content` | `fail` | `remove`, `allow` |
| `tracked_changes` | `fail` | `accept` |
| `pivot_caches` | `fail` | `refresh` |
| `data_model` | `fail` | `allow` |
| `external_connections` | `fail` | `warn` |
| `pdf_images` | `fail` | `remove`, `allow` |
| `remove_personal_information` | `true` | `false` |

## 7. Run

**IDE:** open `sanitize.py`, fill in `RUN_CONFIG` (`mode`, `paths`, `justification`, `classification` …), and click **Run**.

**Python console / run configuration:**

```text
python sanitize.py inspect "C:\Work\Incoming" [--recursive]
python sanitize.py run "C:\Work\Incoming" --justification "Masked per ticket <id>"
       [--classification public|keep] [--export-pdf] [--output-dir D:\Local\Out]
       [--masking-config masking.json] [--config labels.json] [--pdf-password-prompt] [--timeout 600] [--debug]
```

- Source files may have any configured label: **Restricted, Internal or Public**. All of them are masked.
- Outputs are named `<name>_SB<ext>` (`Book.xlsx` → `Book_SB.xlsx`). Change the ending with `--output-suffix` or `"output_suffix"` in `RUN_CONFIG`.
- `--classification public` (the default) gives AMEX Public. A file that is already Public keeps its label; no label change and no justification prompt in Purview.
- `internal` gives AMEX Internal.
- `keep` keeps the file's own label (Restricted stays Restricted), for when a downgrade isn't permitted yet.
- `--export-pdf` also writes `<name>_SB.pdf` from the sanitized Office file.
- Statuses in the summary and report:
  - **OK**: published and labeled
  - **NEEDS LABEL**: redacted PDF without a label
  - **BLOCKED**: not permitted or not safe; the message says exactly what is needed
  - **FAILED**: an error
- Exit codes: `0` all OK, `1` a failure, `2` some files blocked or needing a label, `130` canceled.
- Redacted PDFs need a label: use the Purview client (File Explorer → Sensitivity), SharePoint/OneDrive, or produce them with `--export-pdf` instead.

### `relabel.py`: label change only (Restricted → Public), e.g. for a whole .zip

```text
python relabel.py relabel "C:\Work\Batch.zip" --justification "Approved by …"
       [--target public|internal] [--output-suffix _SB] [--output-dir D:\Local\Out]
```

Or in the IDE: set `RUN_CONFIG` in `relabel.py` (`"mode": "relabel"`, `"paths": [r"C:\Work\Batch.zip"]`, `"justification": "…"`) and click **Run**.

What happens:
1. **A `.zip`** is extracted into a new folder next to it (`Batch.zip` → `Batch\`; `Batch (2)\` if `Batch\` exists). The zip itself is only read. Subfolders and `.zip` files inside it (up to 3 levels) are included. Not extracted, and reported: entries whose names point outside the folder, links, and password-protected entries. Limits: 10,000 files and 4 GB.
2. **Every file is checked.** Excel files (`.xlsx .xlsm .xlsb .xltx .xltm`) are opened in Excel, Word files (`.docx .docm .dotx .dotm`) in Word, chosen per file. Legacy `.xls`/`.doc` files are reported (they can't carry labels). Other files are ignored.
3. **The label is read from each file**:
   - **AMEX Restricted**: changed to AMEX Public (or `--target internal`), verified, and saved as **`<name>_SB<ext>`** next to the extracted file (or in `--output-dir`). The extracted original is not changed.
   - **AMEX Internal or Public**: **SKIPPED**, because your masker can read them as they are; no copy is made.
   - Any other label, or no label: **FAILED**, with the IDs found.
4. PDFs are listed as **MANUAL**: no supported API changes an existing PDF's label (§3).

Files whose names already end in `_SB` (or `_Public`, `_Internal`, `_Masked`) are outputs of earlier runs and are not processed again. `inspect` also accepts a `.zip`.

## 8. Permission and configuration messages

| Message | Limitation | Enterprise permission / configuration needed |
|---|---|---|
| `opened the file read-only: your usage rights don't include Edit/Save` | No EDIT/SAVE right on the Restricted file | Owner or Purview admin grants Edit (Co-Author/Co-Owner) |
| Office can't open the file / `0x80070005` | No VIEW or OBJMODEL right, or not signed in | Usage rights including **Allow Macros (OBJMODEL)**; sign in to Office |
| `did not accept the Public label` | Label policy forbids the downgrade, or Public isn't published to you | Label policy change by the Purview admin |
| `saved file is still encrypted` | The Public label encrypts, or you can't remove encryption | **Full Control (OWNER)**, or a Public label without encryption |
| `SensitivityLabel` `0x80020006` | No built-in labeling in this Office build | Microsoft 365 Apps with built-in labeling (not the legacy AIP add-in) |
| `protected by Microsoft Purview` (PDF) | RMS decryption isn't available to Python; no EXTRACT/OWNER | See §3: the source document, rights, or a MIP SDK service with app registration + admin consent |
| `security settings don't allow MODIFY and COPY` (PDF) | PDF permission flags | The PDF's owner password or an unprotected copy from the owner |
| `editing restrictions` / `Sheet n is protected` | Document/sheet protection | The owner removes the protection |
| `pivot cache`, `data model`, `connections`, `picture`, `tracked change`, `macros` | Content the tool can't safely mask | Change the policy in `masking.json` (where safe), or fix it in a copy |
| `Validation failed … (n findings)` | PII left in the locations listed | Review those locations; extend the rules or the custom detector |
| `PDF redaction needs PyMuPDF` | Library not installed | Install `requirements-pdf.txt` (after the licence review) |

Other Office errors (timeouts, `0x800706BA`, `already in use`, Word process lookup) are explained by the hint text in each message. Start with `python diagnose.py --file <file> …`. It saves its output to `logs\diagnose_<pid>.txt`.

## 9. Not possible with Python alone

- Decrypting or redacting **Purview/RMS-protected PDFs**. This needs the RMS service through Microsoft clients or the MIP SDK, plus OWNER/EXTRACT rights.
- **Reading or applying sensitivity labels on PDFs.** Use the Purview client, SharePoint/OneDrive, the MIP SDK, or Office's Save-as-PDF from a labeled document.
- Reading Office content or labels **without desktop Office** for encrypted files.
- Finding PII **inside images or scans** (needs OCR), and reliably finding **free-text names and addresses** (needs your detector or an NER model).
- Masking inside **pivot caches, the Power Pivot data model, embedded OLE objects and macros**. These are blocked instead.

## 10. Testing

`python -m unittest discover -s tests -v`

- `tests/test_sanitize.py` runs the whole Excel and Word pipelines against fake object models (`tests/fakes_office.py`), on any OS. The fakes write a real encrypted stand-in while the file is Restricted, and a real OOXML package once it's Public, so the independent package scan checks what was "saved". Covered:
  - every masked area
  - Public applied only after validation (a write that Office "ignores" blocks the file, and the label is never changed)
  - the `keep` classification
  - policy blocks: pivot cache, pictures, protected sheet, connections, tracked changes, editing restrictions, inline pictures
  - wrong label, read-only open, still-encrypted output, no overwrite
  - Word PDF export
  - Purview PDF, extension mismatch, password-encrypted Office files
  - batches that continue after a failure
  - a check that the audit report contains no PII
- `tests/test_components.py` uses **real libraries on real synthetic files**:
  - rules
  - format detection
  - package scan of real `.xlsx`/`.docx`
  - **real PyMuPDF redaction**: PII gone from the text and the bytes, annotations, forms and bookmarks removed
  - permission enforcement: print-only blocked, wrong owner password blocked, owner password accepted, user password
  - image policy
- `tests/test_relabel.py`: the relabel tests, including `.zip` input (nested zips, names that point outside the folder, links, password-protected entries, size/count limits, damaged zips, only Restricted files changed) and `_SB` output names.

**What was tested where:**
- In this build environment (Linux), all **136 tests pass** with PyMuPDF 2.2, openpyxl and python-docx installed. Without PyMuPDF, 131 pass and 5 are skipped. The CLIs were also run on a synthetic `.zip` (extraction, file discovery, `_SB` naming of a redacted PDF).
- **Not tested here: real Excel, Word or Purview.** No Windows or Office is available in this environment. The COM calls follow Microsoft's documented object model, but run the steps below before using real data.

**Windows end-to-end, with fictional data only:**
1. `python make_synthetic.py C:\Temp\T\syn.xlsx`, `… syn.docx`, `… syn.pdf`. In Word, also add a text box and a footnote containing an email address. Apply **AMEX Restricted** to the `.xlsx`/`.docx` and save.
2. `python diagnose.py --file C:\Temp\T\syn.xlsx --file C:\Temp\T\syn.docx --file C:\Temp\T\syn.pdf`
3. `python sanitize.py inspect C:\Temp\T`: Office files show `purview` and the Restricted GUIDs.
4. `python sanitize.py run C:\Temp\T --justification "Synthetic test" --export-pdf --output-dir C:\Temp\Out`
5. Check:
   - the `_SB` Office files open with AMEX Public and contain only tokens where PII was;
   - `syn_SB.pdf` is redacted and reported as NEEDS LABEL;
   - the report shows `package_scan: passed`.
6. In Word, use Save as PDF on the *Restricted* `syn.docx`, then run `sanitize.py run` on that PDF. It must be **BLOCKED** with the Purview requirements.
7. Negative checks:
   - add a picture, add a tracked change, protect a sheet (each → BLOCKED);
   - run twice (outputs exist → FAILED, no overwrite);
   - use wrong GUIDs in `labels.json`.

   Afterwards there should be no leftover `EXCEL.EXE`/`WINWORD.EXE` processes and nothing in `%LOCALAPPDATA%\AmexRelabel\staging`.
8. Zip input: put the Restricted `syn.xlsx` and `syn.docx`, plus an Internal or Public file, into `C:\Temp\Batch.zip` (File Explorer → Send to → Compressed folder). Run `python relabel.py relabel C:\Temp\Batch.zip --justification "Synthetic test"`. Expect `C:\Temp\Batch\syn_SB.xlsx` and `syn_SB.docx` with AMEX Public, and the Internal/Public file reported as SKIPPED.

## 11. Earlier issue: `CreateJobObject` traceback (v2)

The v1 tool ran Excel through a hidden worker process and created a Windows Job Object (`relabel.py:185`). That call is unnecessary for labeling, and it is the kind of process-control call that endpoint security watches. Version 2 removed the worker process, the Job Object, process enumeration and terminate/quota handles. It runs a dedicated hidden Office instance in an STA thread, with a watchdog that can stop only that instance. The last line of the original traceback identifies the exact exception. `python diagnose.py --probe-job-object` reproduces the old call with full error codes.
