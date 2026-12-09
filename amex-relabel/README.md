# AMEX Restricted → AMEX Public relabeler (desktop Excel, Python)

This tool saves a **verified AMEX Public copy** of an AMEX Restricted workbook so your existing PII-masking app can process it. Excel itself makes the label change through the documented Office object model (`Workbook.SensitivityLabel` → `GetLabel`, `CreateLabelInfo`, `SetLabel`), under the work account signed in to Excel. Your Microsoft Purview policy is enforced as usual: downgrade justification, usage rights and encryption. The tool never edits workbook XML or removes encryption itself.

- The source workbook is never opened for writing. A staging copy in `%LOCALAPPDATA%\AmexRelabel\staging` is relabeled, saved, reopened and verified. Only then is it published as `<name>_Public<ext>`.
- It needs no CMD, PowerShell, batch files or child processes. Everything runs inside one Python process, so it works from an IDE's **Run** button.
- It checks the result three ways: label ID and tenant ID after the change, the persisted label after reopening, and the file's own state (unencrypted ZIP package vs encrypted container). It also confirms with a SHA-256 hash that the source is unchanged.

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

1. A dedicated thread initializes COM (single-threaded apartment). This avoids apartment conflicts with IDE consoles such as Spyder or Jupyter. The thread starts its **own hidden Excel** (`DispatchEx`), with macros, events, alerts and link updates disabled.
2. If automation connects to an Excel instance that is already in use, the tool stops and never closes or kills that instance.
3. If Excel doesn't finish within the timeout (for example, a hidden sign-in or permission dialog), only the PID of the Excel instance the tool started is terminated. Nothing else is touched.
4. Every Excel or Windows error is reported with its HRESULT/winerror in hex, Excel's description and a hint. Full tracebacks go to `logs\relabel_YYYYMMDD.log`.

## Install (no shell needed)

You need Windows, Microsoft 365 Apps desktop Excel with built-in sensitivity labels, signed in with your work account, and Python 3.9 or later.

Install `pywin32` into **the same interpreter your IDE uses**. Use one of these:

- your IDE's package manager (PyCharm: *Settings → Python Interpreter → +*; VS Code / Spyder: their package panels), or
- this, pasted into the IDE's Python console:
  ```python
  import subprocess, sys
  subprocess.check_call([sys.executable, "-m", "pip", "install", "-r", r"C:\path\to\amex-relabel\requirements-dev.txt"])
  ```
  (This runs pip directly, without CMD or PowerShell. If your company has a Python package mirror, pip uses its normal configuration.)

| Package | Needed? | Why |
|---|---|---|
| `pywin32` | **Yes** | Excel COM automation |
| `openpyxl` | Optional | `make_synthetic.py` and a check that the Public copy is readable |
| `pandas` | No | Not used by this tool (your masking app may still use it) |

## Configure once

1. Run `inspect` on one Restricted and one Public workbook (below) to read their label and tenant GUIDs, or ask your Purview administrator for them.
2. Copy `labels.example.json` to `labels.json` and fill in the GUIDs. `name` is informational only.

## Run

**From an IDE:** open `relabel.py`, fill in `RUN_CONFIG` at the top (or leave the fields empty to be prompted), and click **Run**.

**From any Python console or run configuration:**

```text
python relabel.py inspect "C:\Work\Book.xlsx"
python relabel.py relabel "C:\Work\Book.xlsx" --justification "Approved by <manager>, ticket <id>"
    [--output-dir D:\LocalWork] [--timeout 300] [--config labels.json] [--debug]
```

The old forms `relabel.py --inspect PATH` and `relabel.py PATH` still work.

`inspect` prints the label name, label ID, tenant ID and whether the file is an encrypted container. A successful `relabel` prints the verified label, the output path and a JSON audit report in `logs\reports\`. The report contains paths, hashes, labels, the justification and timestamps, and no cell content.

If Excel applies the Public label but the saved file is **still encrypted**, nothing is published. This happens when the Public label itself encrypts, or when your account can't remove encryption. Use `--allow-encrypted-output` only if that is expected.

> The `_Public` copy is unencrypted and still contains PII until your masking app has run. Keep it in a local, non-synced folder (`--output-dir`) and delete it once the masked output exists.

## Troubleshooting

Start with `python diagnose.py --workbook "C:\Work\Book.xlsx"`. Add `--probe-job-object` to capture the old error. Each step prints its own result and full exception details, and the output is saved to `logs\diagnose_<pid>.txt`.

| Message contains | Meaning / action |
|---|---|
| `pywin32 is not installed for this Python interpreter` | Install it into the interpreter path shown |
| `0x80020006` (DISP_E_UNKNOWNNAME) on SensitivityLabel | This Excel build or labeling mode has no `SensitivityLabel` API. Update Microsoft 365 Apps, and ask IT whether built-in labeling is enabled (the legacy AIP add-in doesn't expose it). |
| `did not accept the Public label`, scode `0x80070005` | Policy or usage rights refuse the downgrade, or the Public label isn't published to you |
| `Expected the configured Restricted label` | `labels.json` GUIDs don't match. Run `inspect`. |
| `did not confirm the Public label` | Excel didn't apply the change, e.g. a required justification or a mandatory-label policy. Try the same change manually in Excel. |
| `still an encrypted container` | Your account lacks Full Control (OWNER) to remove encryption, or the Public label encrypts |
| `did not finish within N seconds` | A hidden prompt (sign-in, permissions) appeared. Open the file in desktop Excel once, sign in, retry. |
| `0x800706BA` / `0x800706BE` | Excel stopped or crashed during the call |
| `already in use` | Close all Excel windows and retry |
| winerror `5` (Access is denied) | Endpoint or application-control policy. Send the `diagnose.py` output to IT. |

## Microsoft Purview and Excel limitations

- A downgrade succeeds only if your label policy allows it (often with a justification). Removing encryption needs the **Full Control (OWNER)** usage right or Rights Management owner status. Programmatic (object model) access to encrypted content needs **Allow Macros (OBJMODEL)**. See Microsoft Learn: *Configure usage rights for Azure Rights Management*.
- Downgrades are audited by Purview, with your justification.
- Only Microsoft 365 Apps with built-in labeling expose `SensitivityLabel`.
- openpyxl and pandas can't read encrypted (Restricted) files. `inspect` shows this as "encrypted container".

## Testing

**Automated tests (any OS, no Excel):** `python -m unittest discover -s tests -v`

Fake COM objects exercise the full flow: label mismatch, already Public, no label, policy rejection with codes, unconfirmed label, still-encrypted output, name-only mismatch, no-overwrite publishing, source change detection, the timeout watchdog, never touching a user's Excel, and the CLI and `RUN_CONFIG` entry points.

**End-to-end on Windows, with fictional data only:**

1. `python make_synthetic.py C:\Temp\syn.xlsx`. Open it in Excel, apply **AMEX Restricted**, save, close.
2. `python diagnose.py --workbook C:\Temp\syn.xlsx`: every step should be `OK`.
3. `python relabel.py inspect C:\Temp\syn.xlsx`: shows the Restricted GUIDs and "encrypted container" (if Restricted encrypts).
4. `python relabel.py relabel C:\Temp\syn.xlsx --justification "Synthetic test"`: produces `syn_Public.xlsx`. The report shows the Public GUIDs, `output_container: zip` and `source_unchanged: true`.
5. Open `syn_Public.xlsx` in Excel: the label shows AMEX Public. Run your masking app on it.
6. Negative checks: run step 4 again (output exists), use wrong GUIDs in `labels.json`, give an empty justification, and run on an unlabeled file and on a Public file. Each should fail with a clear message. Afterwards, check Task Manager for leftover `EXCEL.EXE` processes and `%LOCALAPPDATA%\AmexRelabel\staging` for leftover files; there should be none.

## Supported alternatives if Excel COM is blocked

- **Microsoft Graph `driveItem: assignSensitivityLabel`** for files in SharePoint or OneDrive. Needs an Entra ID app registration and admin consent; it's a metered API.
- **Microsoft Information Protection (MIP) SDK** (C++/.NET) File API. Needs an app registration.
- **Purview Information Protection client `Set-FileLabel`**. Needs PowerShell, which is blocked on your laptop.
- A manual relabel in Excel by an authorized user, which is your current workflow.
