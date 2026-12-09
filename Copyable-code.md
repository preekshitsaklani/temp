# Excel sensitivity relabeler source code

Save each code block under the filename shown. Keep each version in its own folder.

## Version 1 · Python and PowerShell

Run `Run.cmd` on Windows, or use `py -3 .\relabel.py --setup` in PowerShell.

### `relabel.py`

```python
"""Change a workbook's configured Restricted label to Public using desktop Excel."""

import argparse
from dataclasses import asdict, dataclass
import json
import os
from pathlib import Path
import subprocess
import sys
import uuid


HERE = Path(__file__).resolve().parent
PROFILE = HERE / "labels.json"
FORMATS = {".xlsx", ".xlsm", ".xlsb", ".xltx", ".xltm"}


class RelabelError(Exception):
    pass


@dataclass(frozen=True)
class Label:
    name: str
    label_id: str
    site_id: str

    @classmethod
    def from_record(cls, record):
        try:
            name = record["name"].strip()
            label_id = uuid.UUID(record["label_id"])
            site_id = uuid.UUID(record["site_id"])
            if not name or label_id.int == 0 or site_id.int == 0:
                raise ValueError
        except (AttributeError, KeyError, TypeError, ValueError) as error:
            raise RelabelError("Excel did not provide a complete sensitivity label.") from error
        return cls(name, str(label_id), str(site_id))

    def matches(self, other):
        return (self.label_id, self.site_id) == (other.label_id, other.site_id)


def workbook_path(value):
    path = Path(value.strip().strip('"')).expanduser().resolve()
    if path.suffix.lower() not in FORMATS or path.name.startswith("~$"):
        raise RelabelError("Enter an Excel file ending in .xlsx, .xlsm, .xlsb, .xltx, or .xltm.")
    if not path.is_file():
        raise RelabelError(f"Workbook does not exist: {path}")
    return path


def call_excel(request):
    if os.name != "nt":
        raise RelabelError("Live relabeling requires Windows and desktop Excel.")
    powershell = (
        Path(os.environ["SystemRoot"])
        / "System32" / "WindowsPowerShell" / "v1.0" / "powershell.exe"
    )
    result = subprocess.run(
        [
            str(powershell), "-NoLogo", "-NoProfile", "-NonInteractive", "-STA",
            "-File", str(HERE / "excel_bridge.ps1"),
        ],
        input=json.dumps(request).encode("ascii"),
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        check=False,
    )
    if result.returncode != 0:
        detail = result.stderr.decode("utf-8-sig", errors="replace").strip()
        raise RelabelError(detail or f"Windows PowerShell returned {result.returncode}.")
    try:
        response = json.loads(result.stdout.decode("utf-8-sig"))
        if not isinstance(response, dict) or "ok" not in response:
            raise ValueError
    except (UnicodeError, ValueError) as error:
        raise RelabelError("Windows PowerShell returned an invalid Excel response.") from error
    if response["ok"] is not True:
        raise RelabelError(response.get("error") or "Excel did not complete the request.")
    return response


def validate_profile(restricted, public):
    for label, level in ((restricted, "restricted"), (public, "public")):
        normalized = " ".join(label.name.casefold().split())
        if normalized not in {level, f"amex {level}", f"axp {level}"}:
            raise RelabelError(f"Expected the {level} label. Excel reported {label.name!r}.")
    if restricted.site_id != public.site_id or restricted.matches(public):
        raise RelabelError("The samples must have different labels from the same Office tenant.")
    return restricted, public


def configure(request_excel=call_excel):
    print("Use blank or synthetic examples saved with the Restricted and Public labels.")
    restricted_path = workbook_path(input("Restricted sample path: "))
    public_path = workbook_path(input("Public sample path: "))
    print("Reading the samples in Excel. Check Excel if it opens a prompt.", flush=True)
    response = request_excel({
        "action": "inspect",
        "paths": [str(restricted_path), str(public_path)],
    })
    restricted, public = validate_profile(*(Label.from_record(x) for x in response["labels"]))
    PROFILE.write_text(
        json.dumps({"restricted": asdict(restricted), "public": asdict(public)}, indent=2) + "\n",
        encoding="utf-8",
    )
    print(f"Configured {restricted.name} to {public.name}.")
    return restricted, public


def load_profile():
    try:
        record = json.loads(PROFILE.read_text(encoding="utf-8"))
        return validate_profile(
            Label.from_record(record["restricted"]),
            Label.from_record(record["public"]),
        )
    except (KeyError, TypeError, ValueError, RelabelError) as error:
        raise RelabelError(f"The label configuration is invalid. Run setup again. {error}") from error


def relabel(source, restricted, public, justification, request_excel=call_excel):
    justification = justification.strip()
    if not justification:
        raise RelabelError("Enter the justification for the Office label change.")
    destination = source.with_name(f"{source.stem}_Public{source.suffix}")
    if os.path.lexists(destination):
        raise RelabelError(f"Output already exists: {destination}")

    staging_file = source.with_name(f"axp-{uuid.uuid4().hex}{source.suffix}")
    try:
        response = request_excel({
            "action": "relabel",
            "source": str(source),
            "staging_file": str(staging_file),
            "restricted": asdict(restricted),
            "public": asdict(public),
            "justification": justification,
        })
        persisted = Label.from_record(response.get("label"))
        if not persisted.matches(public) or not staging_file.is_file():
            raise RelabelError("The saved copy did not verify as the configured Public label.")

        try:
            if os.name == "nt":
                staging_file.rename(destination)  # Windows rename fails if the target exists.
            else:
                os.link(staging_file, destination)  # Same no-overwrite behavior for local tests.
        except FileExistsError as error:
            raise RelabelError(f"Output already exists: {destination}") from error
        return destination
    finally:
        try:
            staging_file.unlink(missing_ok=True)
        except OSError as error:
            print(f"Excel could not release the staging file: {staging_file}\n{error}", file=sys.stderr)


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("path", nargs="?", help="Path to the Restricted workbook")
    parser.add_argument("--setup", action="store_true", help="Read label IDs from two example workbooks")
    args = parser.parse_args(argv)
    if args.path and args.setup:
        parser.error("Run setup separately from relabeling.")

    try:
        if os.name != "nt":
            raise RelabelError("Live relabeling requires Windows and desktop Excel.")
        if args.setup:
            configure()
            return 0
        if args.path:
            source = workbook_path(args.path)
        restricted, public = load_profile() if PROFILE.exists() else configure()
        if not args.path:
            source = workbook_path(input("Restricted workbook path: "))
        justification = input("Office downgrade justification: ")
        print("Relabeling a copy in Excel. Check Excel if it opens a prompt.", flush=True)
        destination = relabel(source, restricted, public, justification)
        print(f"Verified {public.name} and saved: {destination}")
    except (RelabelError, OSError, EOFError) as error:
        print(f"Relabeling failed: {error or 'Input was closed.'}", file=sys.stderr)
        return 1
    except KeyboardInterrupt:
        print("\nRelabeling canceled.", file=sys.stderr)
        return 130
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
```

### `excel_bridge.ps1`

```powershell
# PowerShell 5.1-compatible bridge to the signed-in desktop Excel instance.
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

function Open-ExcelWorkbook($Excel, [string]$Path, [bool]$ReadOnly) {
    $missing = [System.Type]::Missing
    # Editable=True opens a template itself instead of creating a new workbook.
    $Excel.Workbooks.Open($Path, 0, $ReadOnly, $missing, $missing, $missing, $true, $missing, $true)
}

function Read-ExcelLabel($Book) {
    $label = $Book.SensitivityLabel.GetLabel()
    if ($null -eq $label -or [string]::IsNullOrWhiteSpace([string]$label.LabelId)) {
        throw 'Excel reports that this workbook has no sensitivity label.'
    }
    [pscustomobject]@{
        name = [string]$label.LabelName
        label_id = [string]$label.LabelId
        site_id = [string]$label.SiteId
    }
}

function Test-ExcelLabel($Actual, $Expected) {
    return ([guid]$Actual.label_id -eq [guid]$Expected.label_id) -and
           ([guid]$Actual.site_id -eq [guid]$Expected.site_id)
}

function Read-SavedExcelLabel($Excel, [string]$Path) {
    $book = Open-ExcelWorkbook $Excel $Path $true
    try {
        Read-ExcelLabel $book
    } finally {
        $book.Close($false)
    }
}

function Invoke-ExcelRequest($Excel, $Request) {
    if ($Request.action -eq 'inspect') {
        $labels = @(
            foreach ($path in $Request.paths) {
                Read-SavedExcelLabel $Excel $path
            }
        )
        return @{ ok = $true; labels = $labels }
    }

    if ($Request.action -ne 'relabel') {
        throw 'Unrecognized Excel request.'
    }
    # Native Windows file copy retains the existing workbook format and protection.
    [System.IO.File]::Copy($Request.source, $Request.staging_file, $false)
    $book = Open-ExcelWorkbook $Excel $Request.staging_file $false
    try {
        if ($book.ReadOnly) {
            throw 'Excel opened the copy read-only. Check Office permissions or write protection.'
        }
        $current = Read-ExcelLabel $book
        if (-not (Test-ExcelLabel $current $Request.restricted)) {
            throw "Expected the configured Restricted label. Excel reported '$($current.name)'."
        }

        $sensitivity = $book.SensitivityLabel
        $target = $sensitivity.CreateLabelInfo()
        $target.AssignmentMethod = 1 # MsoAssignmentMethod.PRIVILEGED
        $target.IsEnabled = $true
        $target.LabelId = $Request.public.label_id
        $target.LabelName = $Request.public.name
        $target.SiteId = $Request.public.site_id
        $target.Justification = $Request.justification
        $sensitivity.SetLabel($target, $target)

        $deadline = [DateTime]::UtcNow.AddSeconds(30)
        do {
            if (Test-ExcelLabel (Read-ExcelLabel $book) $Request.public) {
                break
            }
            Start-Sleep -Milliseconds 250
        } while ([DateTime]::UtcNow -lt $deadline)
        if (-not (Test-ExcelLabel (Read-ExcelLabel $book) $Request.public)) {
            throw 'Excel did not confirm the Public label. Check the applied Purview policy and permissions.'
        }
        $book.Save()
        if (-not $book.Saved) {
            throw 'Excel did not confirm that the workbook was saved.'
        }
    } finally {
        $book.Close($false)
    }

    $saved = Read-SavedExcelLabel $Excel $Request.staging_file
    if (-not (Test-ExcelLabel $saved $Request.public)) {
        throw 'The Public label was missing when the saved copy was reopened.'
    }
    return @{ ok = $true; label = $saved }
}

# Tests dot-source the functions and use a synthetic Excel object.
if ($MyInvocation.InvocationName -ne '.') {
    [Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)
    $excel = $null
    try {
        $request = [Console]::In.ReadToEnd() | ConvertFrom-Json
        $excel = New-Object -ComObject Excel.Application
        $excel.Visible = $true
        $excel.DisplayAlerts = $true
        $excel.AutomationSecurity = 3 # msoAutomationSecurityForceDisable
        $response = Invoke-ExcelRequest $excel $request
    } catch {
        $response = @{ ok = $false; error = $_.Exception.Message }
    } finally {
        if ($null -ne $excel) {
            try {
                $excel.Quit()
            } catch {
                if ($response.ok) {
                    $response = @{ ok = $false; error = "Excel did not close cleanly. $($_.Exception.Message)" }
                }
            }
        }
    }
    [Console]::WriteLine(($response | ConvertTo-Json -Depth 5 -Compress))
}
```

### `Run.cmd`

```bat
@echo off
setlocal DisableDelayedExpansion
where py.exe >nul 2>&1
if errorlevel 1 goto UsePython
py -3 --version >nul 2>&1
if errorlevel 1 goto UsePython
py -3 "%~dp0relabel.py" %*
goto Done

:UsePython
where python.exe >nul 2>&1
if errorlevel 1 goto NoPython
python "%~dp0relabel.py" %*
goto Done

:NoPython
echo Python 3.9 or newer must be available on this laptop.
cmd /c exit 1

:Done
set "RELABEL_EXIT_CODE=%ERRORLEVEL%"
pause
exit /b %RELABEL_EXIT_CODE%
```

## Version 2 · pywin32, pandas, and openpyxl

Run `py -3 -m pip install -r requirements.txt` in PowerShell, then run `Run.cmd`. Use `--show-sheets` to list the worksheets in a verified Public copy.

### `relabel.py`

```python
"""Ask desktop Excel to save a verified Public copy of a Restricted workbook."""

import argparse
from dataclasses import asdict, dataclass
import json
import os
from pathlib import Path
import sys
import time
import uuid


HERE = Path(__file__).resolve().parent
PROFILE = HERE / "labels.json"
FORMATS = {".xlsx", ".xlsm", ".xlsb", ".xltx", ".xltm"}
OPENPYXL_FORMATS = FORMATS - {".xlsb"}


class RelabelError(Exception):
    pass


@dataclass(frozen=True)
class Label:
    name: str
    label_id: str
    site_id: str

    @classmethod
    def from_record(cls, record):
        try:
            name = record["name"].strip()
            label_id = uuid.UUID(record["label_id"])
            site_id = uuid.UUID(record["site_id"])
            if not name or label_id.int == 0 or site_id.int == 0:
                raise ValueError
        except (AttributeError, KeyError, TypeError, ValueError) as error:
            raise RelabelError("Excel did not provide a complete sensitivity label.") from error
        return cls(name, str(label_id), str(site_id))

    def matches(self, other):
        return (self.label_id, self.site_id) == (other.label_id, other.site_id)


def workbook_path(value):
    path = Path(value.strip().strip('"')).expanduser().resolve()
    if path.suffix.lower() not in FORMATS or path.name.startswith("~$"):
        raise RelabelError("Enter an Excel file ending in .xlsx, .xlsm, .xlsb, .xltx, or .xltm.")
    if not path.is_file():
        raise RelabelError(f"Workbook does not exist: {path}")
    return path


def open_workbook(excel, path, read_only, missing):
    return excel.Workbooks.Open(
        path,         # Filename
        0,            # UpdateLinks
        read_only,    # ReadOnly
        missing,      # Format
        missing,      # Password
        missing,      # WriteResPassword
        True,         # IgnoreReadOnlyRecommended
        missing,      # Origin
        missing,      # Delimiter
        True,         # Editable (open templates as templates)
    )


def read_label(book):
    info = book.SensitivityLabel.GetLabel()
    if info is None or not info.LabelId:
        raise RelabelError("Excel reports that this workbook has no sensitivity label.")
    return Label.from_record({
        "name": info.LabelName,
        "label_id": info.LabelId,
        "site_id": info.SiteId,
    })


def read_saved_label(excel, path, missing):
    book = open_workbook(excel, path, True, missing)
    try:
        return read_label(book)
    finally:
        book.Close(False)


def run_excel_request(excel, request, missing, pump_messages, copy_file):
    if request["action"] == "inspect":
        return {
            "labels": [
                asdict(read_saved_label(excel, path, missing)) for path in request["paths"]
            ],
        }
    if request["action"] != "relabel":
        raise RelabelError("Unrecognized Excel request.")

    restricted = Label.from_record(request["restricted"])
    public = Label.from_record(request["public"])
    staging_file = request["staging_file"]
    # The Windows copy preserves file attributes and alternate data streams.
    copy_file(request["source"], staging_file, True)

    book = open_workbook(excel, staging_file, False, missing)
    try:
        if book.ReadOnly:
            raise RelabelError("Excel opened the copy read-only. Check Office permissions.")
        current = read_label(book)
        if not current.matches(restricted):
            raise RelabelError(f"Expected the configured Restricted label. Excel reported {current.name!r}.")

        sensitivity = book.SensitivityLabel
        target = sensitivity.CreateLabelInfo()
        target.AssignmentMethod = 1  # msoAssignmentMethodPrivileged
        target.IsEnabled = True
        target.LabelId = public.label_id
        target.LabelName = public.name
        target.SiteId = public.site_id
        target.Justification = request["justification"]
        sensitivity.SetLabel(target, target)

        deadline = time.monotonic() + 30
        while not read_label(book).matches(public):
            if time.monotonic() >= deadline:
                raise RelabelError("Excel did not confirm the Public label. Check your Purview policy and permissions.")
            pump_messages()
            time.sleep(0.25)

        book.Save()
        if not book.Saved:
            raise RelabelError("Excel did not confirm that the workbook was saved.")
    finally:
        book.Close(False)

    saved = read_saved_label(excel, staging_file, missing)
    if not saved.matches(public):
        raise RelabelError("The Public label was missing when the saved copy was reopened.")
    return {"label": asdict(saved)}


def call_excel(request):
    if os.name != "nt":
        raise RelabelError("Live relabeling requires Windows and desktop Excel.")
    try:
        import pythoncom
        import win32file
        from pywintypes import error as win32_error
        from win32com.client import DispatchEx
    except ImportError as error:
        raise RelabelError("Install pywin32 using the same Python you use to run this script.") from error

    pythoncom.CoInitialize()
    excel = None
    try:
        excel = DispatchEx("Excel.Application")
        try:
            excel.Visible = True
            excel.DisplayAlerts = True
            excel.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
            return run_excel_request(
                excel, request, pythoncom.Missing, pythoncom.PumpWaitingMessages, win32file.CopyFile,
            )
        finally:
            excel.Quit()
    except pythoncom.com_error as error:
        detail = error.excepinfo[2] if error.excepinfo else None
        raise RelabelError(f"Excel could not complete the request: {detail or error.strerror}") from error
    except win32_error as error:
        raise RelabelError(f"Windows could not copy the workbook: {error.strerror}") from error
    finally:
        excel = None
        pythoncom.CoUninitialize()


def show_sheet_names(path):
    if path.suffix.lower() not in OPENPYXL_FORMATS:
        print(f"Sheet listing is unavailable for {path.suffix} files.", file=sys.stderr)
        return

    try:
        import pandas as pd

        with pd.ExcelFile(path, engine="openpyxl") as workbook:
            print("Sheets in the verified copy:")
            for name in workbook.sheet_names:
                print(f"  {name}")
    except Exception as error:
        # The optional preview runs after Excel has verified and published the copy.
        print(f"Could not list sheets in the verified copy: {error}", file=sys.stderr)


def validate_profile(restricted, public):
    for label, level in ((restricted, "restricted"), (public, "public")):
        normalized = " ".join(label.name.casefold().split())
        if normalized not in {level, f"amex {level}", f"axp {level}"}:
            raise RelabelError(f"Expected the {level} label. Excel reported {label.name!r}.")
    if restricted.site_id != public.site_id or restricted.matches(public):
        raise RelabelError("The samples must have different labels from the same Office tenant.")
    return restricted, public


def configure(request_excel=call_excel):
    print("Use blank or synthetic examples saved with the Restricted and Public labels.")
    restricted_path = workbook_path(input("Restricted sample path: "))
    public_path = workbook_path(input("Public sample path: "))
    print("Reading the samples in Excel. Check Excel if it opens a prompt.", flush=True)
    response = request_excel({
        "action": "inspect",
        "paths": [str(restricted_path), str(public_path)],
    })
    restricted, public = validate_profile(*(Label.from_record(x) for x in response["labels"]))
    PROFILE.write_text(
        json.dumps({"restricted": asdict(restricted), "public": asdict(public)}, indent=2) + "\n",
        encoding="utf-8",
    )
    print(f"Configured {restricted.name} to {public.name}.")
    return restricted, public


def load_profile():
    try:
        record = json.loads(PROFILE.read_text(encoding="utf-8"))
        return validate_profile(
            Label.from_record(record["restricted"]),
            Label.from_record(record["public"]),
        )
    except (KeyError, TypeError, ValueError, RelabelError) as error:
        raise RelabelError(f"The label configuration is invalid. Run setup again. {error}") from error


def relabel(source, restricted, public, justification, request_excel=call_excel):
    justification = justification.strip()
    if not justification:
        raise RelabelError("Enter the justification for the Office label change.")
    destination = source.with_name(f"{source.stem}_Public{source.suffix}")
    if os.path.lexists(destination):
        raise RelabelError(f"Output already exists: {destination}")

    staging_file = source.with_name(f"axp-{uuid.uuid4().hex}{source.suffix}")
    try:
        response = request_excel({
            "action": "relabel",
            "source": str(source),
            "staging_file": str(staging_file),
            "restricted": asdict(restricted),
            "public": asdict(public),
            "justification": justification,
        })
        persisted = Label.from_record(response.get("label"))
        if not persisted.matches(public) or not staging_file.is_file():
            raise RelabelError("The saved copy did not verify as the configured Public label.")

        try:
            if os.name == "nt":
                staging_file.rename(destination)  # Windows rename fails if the target exists.
            else:
                os.link(staging_file, destination)  # Same no-overwrite behavior for local tests.
        except FileExistsError as error:
            raise RelabelError(f"Output already exists: {destination}") from error
        return destination
    finally:
        try:
            staging_file.unlink(missing_ok=True)
        except OSError as error:
            print(f"Excel could not release the staging file: {staging_file}\n{error}", file=sys.stderr)


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("path", nargs="?", help="Path to the Restricted workbook")
    parser.add_argument("--setup", action="store_true", help="Read label IDs from two example workbooks")
    parser.add_argument("--show-sheets", action="store_true", help="List sheet names after Excel verifies the copy")
    args = parser.parse_args(argv)
    if args.setup and (args.path or args.show_sheets):
        parser.error("Run setup separately from relabeling.")

    try:
        if os.name != "nt":
            raise RelabelError("Live relabeling requires Windows and desktop Excel.")
        if args.setup:
            configure()
            return 0
        if args.path:
            source = workbook_path(args.path)
        restricted, public = load_profile() if PROFILE.exists() else configure()
        if not args.path:
            source = workbook_path(input("Restricted workbook path: "))
        justification = input("Office downgrade justification: ")
        print("Relabeling a copy in Excel. Check Excel if it opens a prompt.", flush=True)
        destination = relabel(source, restricted, public, justification)
        print(f"Verified {public.name} and saved: {destination}")
        if args.show_sheets:
            show_sheet_names(destination)
    except (RelabelError, OSError, EOFError) as error:
        print(f"Relabeling failed: {error or 'Input was closed.'}", file=sys.stderr)
        return 1
    except KeyboardInterrupt:
        print("\nRelabeling canceled.", file=sys.stderr)
        return 130
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
```

### `requirements.txt`

```text
pywin32
pandas
openpyxl>=3.1.5
```

### `Run.cmd`

```bat
@echo off
setlocal DisableDelayedExpansion
where py.exe >nul 2>&1
if errorlevel 1 goto UsePython
py -3 --version >nul 2>&1
if errorlevel 1 goto UsePython
py -3 "%~dp0relabel.py" %*
goto Done

:UsePython
where python.exe >nul 2>&1
if errorlevel 1 goto NoPython
python "%~dp0relabel.py" %*
goto Done

:NoPython
echo Python 3.9 or newer must be available on this laptop.
cmd /c exit 1

:Done
set "RELABEL_EXIT_CODE=%ERRORLEVEL%"
pause
exit /b %RELABEL_EXIT_CODE%
```
