# AMEX Restricted → AMEX Public relabel tool (Excel and Word)

Give it a **file**, a **folder** or a **.zip**. For every Excel and Word file it finds, it reads the sensitivity label. If the file is **AMEX Restricted**, it saves a copy labeled **AMEX Public** named `<name>_SB<ext>`. Your masking app then processes that copy.

| Script | What it does |
|---|---|
| `relabel.py` | The tool: `inspect` (show labels, read-only) and `relabel` (Restricted → Public) |
| `diagnose.py` | Environment checks if something doesn't work: Python, pywin32, Excel/Word labeling support |
| `make_synthetic.py` | Test files with fictional data only (`.xlsx`, `.docx`) |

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
   - PDFs are listed as **MANUAL** (no supported API changes an existing PDF's label);
   - anything else is ignored.

**Source files are never changed.** Each file is copied to a local staging folder, relabeled there, checked, and only then published. Existing files are never overwritten. Files whose names already end in `_SB` are outputs of earlier runs and are not processed again.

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
    ...
}
```

**Python console / run configuration:**

```text
python relabel.py inspect  "C:\Work\Batch.zip"
python relabel.py relabel  "C:\Work\Batch.zip" --justification "Approved by …"
python relabel.py relabel  "C:\Work\Folder" --recursive --justification "…"
python relabel.py relabel  "C:\Work\Book.xlsx" "C:\Work\Letter.docx" --justification "…"
       [--output-dir D:\Local\Out] [--output-suffix _SB] [--target public|internal] [--config labels.json] [--timeout 300]
```

The summary lists every file as **OK**, **SKIPPED**, **MANUAL** (PDF) or **FAILED**.
- Exit codes: `0` done, `1` a failure, `2` no failures but PDFs were listed, `130` canceled.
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
- the command line and `RUN_CONFIG`.

**What was tested where:**
- **Here (Linux):** all 88 tests pass. The command line was also run on a synthetic `.zip`.
- **Not tested here: real Excel, Word or Purview.** No Windows or Office is available in this environment.

**Before real data, on Windows with fictional data only:**
1. `python make_synthetic.py C:\Temp\T\syn.xlsx` and `python make_synthetic.py C:\Temp\T\syn.docx`. Open each, apply **AMEX Restricted**, and save. Make a third file labeled AMEX Public or Internal.
2. `python diagnose.py --file C:\Temp\T\syn.xlsx --file C:\Temp\T\syn.docx`: every step should be OK.
3. Zip the three files into `C:\Temp\Batch.zip` (File Explorer → Send to → Compressed folder).
4. Run `python relabel.py relabel C:\Temp\Batch.zip --justification "Synthetic test"`.
5. Expect:
   - `C:\Temp\Batch\syn_SB.xlsx` and `syn_SB.docx`, which open with **AMEX Public**;
   - the Public/Internal file shown as SKIPPED;
   - no leftover `EXCEL.EXE`/`WINWORD.EXE` processes;
   - nothing left in `%LOCALAPPDATA%\AmexRelabel\staging`.
6. Run it again on the folder `C:\Temp\Batch`. The `_SB` files are not picked up again.

## 8. Earlier issue: `CreateJobObject` traceback

The first version ran Excel through a hidden worker process and created a Windows Job Object (`relabel.py:185`). That call is unnecessary for labeling, and it is the kind of process-control call that endpoint security watches. It was removed, along with process enumeration and terminate/quota handles. The tool now runs a dedicated hidden Office instance in a thread, with a watchdog that can stop only that instance. `python diagnose.py --probe-job-object` reproduces the old call with full error codes.
