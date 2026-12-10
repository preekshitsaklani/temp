# AMEX Restricted → AMEX Public relabeler (Excel, Word, PDF check)

This tool saves **verified AMEX Public copies** of AMEX Restricted **Excel and Word** files so your existing PII-masking app can process them. It also **inspects PDFs** read-only and tells you which ones need a label change, but it can't change a PDF's label (see [PDF files](#pdf-files)).

| File type | Inspect (label + protection) | Relabel Restricted → Public |
|---|---|---|
| Excel `.xlsx .xlsm .xlsb .xltx .xltm` | Yes | Yes, by desktop Excel |
| Word `.docx .docm .dotx .dotm` | Yes | Yes, by desktop Word |
| PDF `.pdf` | Protection state only | No supported API: the tool lists them with the supported manual routes |
| Legacy `.xls .doc` | No | No: save as `.xlsx`/`.docx` first (built-in labels need the modern formats) |

Excel and Word make the label change themselves, through the documented Office object model (`Workbook.SensitivityLabel` / `Document.SensitivityLabel` → `GetLabel`, `CreateLabelInfo`, `SetLabel`), under the work account signed in to Office. Your Microsoft Purview policy is enforced as usual: downgrade justification, usage rights and encryption. The tool never edits file XML or removes encryption itself.

- Source files are never opened for writing. A staging copy in `%LOCALAPPDATA%\AmexRelabel\staging` is relabeled, saved, reopened and verified. Only then is it published as `<name>_Public<ext>`.
- It needs no CMD, PowerShell, batch files or child processes. Everything runs inside one Python process, so it works from an IDE's **Run** button.
- It checks each result three ways: label ID and tenant ID after the change, the persisted label after reopening, and the file's own state (unencrypted ZIP package vs encrypted container). It also confirms with a SHA-256 hash that the source is unchanged.
- You can give it several files and folders at once. One failing file doesn't stop the others.

## What was wrong with the previous version

**Confirmed from the code:**

- `--inspect` ran inside a hidden worker process (`subprocess` → `relabel.py --excel-worker`). Your traceback (lines 360 → 220 → 185) is that worker's stderr, passed on by the parent. It failed at `win32job.CreateJobObject(None, None)`.
- A normal Win32 failure there (`pywintypes.error`) would have been caught at old line 208 and shown as a one-line message. So the exception that got out was either a different type, or the first half of a chained traceback, where a second error happened during cleanup (`excel.Quit()`, `CoUninitialize`). **The last line of that traceback (`SomeError: message`) identifies it.** Run `diagnose.py --probe-job-object` to reproduce it with full codes.
- The Job Object was **not needed** for labeling. It existed only so the parent could kill Excel after a timeout. The same goes for the other process-control calls: enumerating every process, and opening Excel's process with terminate and quota rights. Endpoint-security products monitor exactly this kind of call from script interpreters. All of it is gone.
- Label display names were hard-coded (`amex/axp restricted`), and a name mismatch stopped the run. Only GUIDs are enforced now; a name difference is logged as a warning.
- The staging copy was written next to the source, which may be a OneDrive or SharePoint-synced folder. It's now written to a local folder.
- The code never checked that the "Public" copy was actually unencrypted, which is what openpyxl and pandas need.

**Likely causes (not confirmed, ranked):**
1. Endpoint protection or application control (EDR, Defender ASR, WDAC, AppLocker) blocks job-object or process-handle operations on Office processes.
2. Your IDE or packaged Python (e.g. the Microsoft Store build) runs Python inside a restrictive job or sandbox. `diagnose.py` prints `IsProcessInJob`.
3. pywin32 isn't installed for the interpreter that `sys.executable` pointed to in the worker.

## How it works now

1. For each file, a dedicated thread initializes COM (single-threaded apartment). This avoids apartment conflicts with IDE consoles such as Spyder or Jupyter. The thread starts its **own hidden Excel or Word** (`DispatchEx`), with macros, alerts and link updates disabled.
2. If automation connects to an Excel or Word instance that is already in use, the tool stops and never closes or kills that instance.
3. If the app doesn't finish within the timeout (for example, a hidden sign-in or permission dialog), only the process the tool started is terminated. For Excel the tool finds it from `Application.Hwnd`. Word has no `Hwnd`, so the tool gives its hidden window a unique caption and looks that up.
4. Every Office or Windows error is reported with its HRESULT/winerror in hex, Office's description and a hint. Full tracebacks go to `logs\relabel_YYYYMMDD.log`.

## Install (no shell needed)

You need Windows, Microsoft 365 Apps desktop Excel and Word with built-in sensitivity labels, signed in with your work account, and Python 3.9 or later.

Install the packages into **the same interpreter your IDE uses**. Use one of these:

- your IDE's package manager (PyCharm: *Settings → Python Interpreter → +*; VS Code / Spyder: their package panels), or
- this, pasted into the IDE's Python console:
  ```python
  import subprocess, sys
  subprocess.check_call([sys.executable, "-m", "pip", "install", "-r", r"C:\path\to\amex-relabel\requirements-dev.txt"])
  ```
  (This runs pip directly, without CMD or PowerShell. If your company has a Python package mirror, pip uses its normal configuration.)

| Package | Needed? | Why |
|---|---|---|
| `pywin32` | **Yes** | Excel and Word COM automation |
| `openpyxl` | Optional | Synthetic Excel files; checks that a Public `.xlsx` is readable |
| `python-docx` | Optional | Synthetic Word files; checks that a Public `.docx` is readable |
| `pandas` | No | Not used by this tool (your masking app may still use it) |

PDF inspection needs no extra package.

## Configure once

1. Run `inspect` on one Restricted and one Public Excel or Word file (below) to read their label and tenant GUIDs, or ask your Purview administrator for them. The same labels apply to Excel and Word.
2. Copy `labels.example.json` to `labels.json` and fill in the GUIDs. `name` is informational only.

## Run

**From an IDE:** open `relabel.py`, fill in `RUN_CONFIG` at the top (`mode`, `paths`, `justification` …), or leave the fields empty to be prompted, and click **Run**. `paths` can list files and folders.

**From any Python console or run configuration:**

```text
python relabel.py inspect "C:\Work\Book.xlsx" "C:\Work\Letter.docx" "C:\Work\Scan.pdf"
python relabel.py inspect "C:\Work\Incoming" [--recursive]
python relabel.py relabel "C:\Work\Incoming" --justification "Approved by <manager>, ticket <id>"
    [--recursive] [--output-dir D:\LocalWork] [--timeout 300] [--config labels.json] [--debug]
```

The old forms `relabel.py --inspect PATH` and `relabel.py PATH` still work.

- **Folders** expand to their Excel, Word and PDF files. Earlier `*_Public.*` outputs and Office lock files (`~$…`) are skipped.
- `inspect` prints, for each file: its type, the label name, label ID and tenant ID (Excel/Word), and whether the file is encrypted.
- `relabel` asks for the justification once, processes every Excel and Word file, and lists PDFs as **MANUAL**. At the end it prints a summary (OK / FAILED / MANUAL) and writes a JSON audit report to `logs\reports\`. The report contains paths, hashes, labels, the justification and timestamps, and no file content.
- **Exit codes:** `0` all done, `1` at least one file failed, `2` no failures but some PDFs still need the manual step.

If Office applies the Public label but the saved file is **still encrypted**, nothing is published for that file. This happens when the Public label itself encrypts, or when your account can't remove encryption. Use `--allow-encrypted-output` only if that is expected.

> The `_Public` copies are unencrypted and still contain PII until your masking app has run. Keep them in a local, non-synced folder (`--output-dir`) and delete them once the masked output exists.

## PDF files

**This tool can't change a PDF's label, and no Python script can do it in a supported way on your laptop.** Microsoft's Office object model (`SensitivityLabel`) exists only for Word, Excel and PowerPoint files. There's no Excel/Word COM call or official Python library for the label on an existing PDF. Changing the label or encryption bytes inside the PDF directly would bypass Purview, so the tool doesn't do it.

What the tool *does* for PDFs: `inspect` reads the file's bytes (nothing is decrypted or changed) and reports one of these states:

| State | Meaning for your masking app |
|---|---|
| `PDF, not encrypted` | PDF libraries can read it. If its label doesn't encrypt, you may not need a label change before masking. |
| `PDF protected by Microsoft Purview / Rights Management` | Encrypted by a label (Microsoft's `MicrosoftIRMServices` protection). PDF libraries can't read it until the label is changed by a supported tool. |
| `PDF with encryption (for example a password)` | Not a Purview label. The PDF's password or its owner is needed. |

The PDF's label *name* can't be read without Microsoft's SDK. Check it in Microsoft Edge, which opens protected PDFs, or in the Purview File Explorer labeler.

**Supported ways to change a PDF from Restricted to Public**. Use whichever your company provides:

1. **File Explorer + Microsoft Purview Information Protection client** (if IT installed it). Microsoft lists `.pdf` among the file types the client labels and protects. Select one or several PDFs, right-click, and use the sensitivity labeling option. It asks for the justification and enforces the same policy.
2. **SharePoint / OneDrive in the browser**, if your tenant has enabled PDF support for sensitivity labels. Open the PDF in the browser and use **Sensitivity**.
3. **Re-create the PDF from its Word or Excel source**, if you have it. Relabel the source with this tool, open the `_Public` file in Office, and use **File > Save As > PDF**. Microsoft documents that a PDF created this way inherits the document's label, and its encryption, if any. Check the PDF afterwards with `inspect`.

After changing a PDF with any of these, run `python relabel.py inspect <file.pdf>`. It should show `PDF, not encrypted` before you give it to your masking app.

If your company wants PDF relabeling fully automated, the official options need IT: the Purview client's `Set-FileLabel` PowerShell cmdlet (PowerShell is blocked on your laptop), the Microsoft Information Protection (MIP) SDK (C++/.NET, with an Entra ID app registration), or SharePoint auto-labeling policies.

## Troubleshooting

Start with `python diagnose.py --file "C:\Work\Book.xlsx" --file "C:\Work\Letter.docx" --file "C:\Work\Scan.pdf"`. Add `--probe-job-object` to capture the old error. Excel and Word are checked separately. Each step prints its own result and full exception details, and the output is saved to `logs\diagnose_<pid>.txt`.

| Message contains | Meaning / action |
|---|---|
| `pywin32 is not installed for this Python interpreter` | Install it into the interpreter path shown |
| `0x80020006` (DISP_E_UNKNOWNNAME) on SensitivityLabel | This Office build or labeling mode has no `SensitivityLabel` API. Update Microsoft 365 Apps, and ask IT whether built-in labeling is enabled (the legacy AIP add-in doesn't expose it). |
| `did not accept the Public label`, scode `0x80070005` | Policy or usage rights refuse the downgrade, or the Public label isn't published to you |
| `Expected the configured Restricted label` | `labels.json` GUIDs don't match. Run `inspect`. |
| `did not confirm the Public label` | Office didn't apply the change, e.g. a required justification or a mandatory-label policy. Try the same change manually in Excel or Word. |
| `still an encrypted container` | Your account lacks Full Control (OWNER) to remove encryption, or the Public label encrypts |
| `did not finish within N seconds` | A hidden prompt (sign-in, permissions) appeared. Open the file in desktop Excel/Word once, sign in, retry. |
| `Could not identify the background Word process` | The tool couldn't find Word's hidden window. Labeling still works, but a timeout can't stop Word: end `WINWORD.EXE` in Task Manager if needed. |
| `0x800706BA` / `0x800706BE` | The Office app stopped or crashed during the call |
| `already in use` | Close all Excel (or Word) windows and retry |
| `legacy .doc files can't carry built-in sensitivity labels` | Save it as `.docx` (or `.xls` as `.xlsx`) first |
| winerror `5` (Access is denied) | Endpoint or application-control policy. Send the `diagnose.py` output to IT. |

## Microsoft Purview and Office limitations

- A downgrade succeeds only if your label policy allows it (often with a justification). Removing encryption needs the **Full Control (OWNER)** usage right or Rights Management owner status. Programmatic (object model) access to encrypted content needs **Allow Macros (OBJMODEL)**. See Microsoft Learn: *Configure usage rights for Azure Rights Management*.
- Downgrades are audited by Purview, with your justification.
- Only Microsoft 365 Apps with built-in labeling expose `SensitivityLabel`. Legacy `.doc`/`.xls` files aren't supported for built-in labels.
- Python libraries (openpyxl, python-docx, pandas, PDF libraries) can't read encrypted Restricted files. `inspect` shows this as "encrypted container" or "PDF protected …".
- Labels on PDFs can't be changed through Office automation (see [PDF files](#pdf-files)).

## Testing

**Automated tests (any OS, no Office):** `python -m unittest discover -s tests -v`

Fake COM objects for Excel and Word exercise the full flow:
- label checks: label mismatch, already Public, no label, policy rejection with codes, unconfirmed label, name-only mismatch
- output safety: still-encrypted output, no-overwrite publishing, source change detection
- process handling: the timeout watchdog (including finding Word by caption), never touching a user's Excel or Word
- PDFs and batches: PDF protection detection (plain, password, Purview), PDF relabel guidance, mixed batches that continue after a failure, and folder expansion
- entry points: the CLI and `RUN_CONFIG`

The read checks also run against real synthetic `.xlsx` and `.docx` files.

**End-to-end on Windows, with fictional data only:**

1. `python make_synthetic.py C:\Temp\T\syn.xlsx` and `python make_synthetic.py C:\Temp\T\syn.docx`. Open each in Excel/Word, apply **AMEX Restricted**, save, close.
2. For a PDF: open the labeled `syn.docx` in Word, use **File > Save As > PDF** to make `syn.pdf` (it inherits the Restricted label).
3. `python diagnose.py --file C:\Temp\T\syn.xlsx --file C:\Temp\T\syn.docx --file C:\Temp\T\syn.pdf`: every step should be `OK`.
4. `python relabel.py inspect C:\Temp\T`: shows the Restricted GUIDs for the Excel and Word files, and the protection state of all three.
5. `python relabel.py relabel C:\Temp\T --justification "Synthetic test"`: `syn_Public.xlsx` and `syn_Public.docx` are created, and `syn.pdf` is listed as MANUAL. Exit code `2`. The report shows the Public GUIDs, `output_container: zip` and `source_unchanged: true`.
6. Open the `_Public` files in Excel and Word: the label shows AMEX Public. Change `syn.pdf` with one of the [PDF routes](#pdf-files), then `inspect` it again.
7. Run your masking app on the Public files.
8. Negative checks: run step 5 again (outputs exist, and `_Public` files are skipped as inputs), use wrong GUIDs in `labels.json`, give an empty justification, and try an unlabeled file, a Public file and a `.doc` file. Each should fail with a clear message while the other files are still processed. Afterwards, check Task Manager for leftover `EXCEL.EXE`/`WINWORD.EXE` processes and `%LOCALAPPDATA%\AmexRelabel\staging` for leftover files; there should be none.

## Supported alternatives if Office COM is blocked

- **Purview Information Protection client**: File Explorer labeler (manual, supports Office files and PDFs), or `Set-FileLabel` (needs PowerShell, which is blocked on your laptop).
- **Microsoft Graph `driveItem: assignSensitivityLabel`** for files in SharePoint or OneDrive. Needs an Entra ID app registration and admin consent; it's a protected, metered API.
- **Microsoft Information Protection (MIP) SDK** (C++/.NET) File API. Needs an app registration.
- A manual relabel in Excel or Word by an authorized user, which is your current workflow.
