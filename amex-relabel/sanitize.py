"""Mask PII in AMEX Restricted Excel, Word and PDF files, validate the result, then classify it.

Pipeline for each file (see README, "Sanitize pipeline"):

  1. Identify the real format and protection from the bytes (detect.py): Office or PDF,
     Purview/RMS, password, or none. Mismatched extensions and legacy files are rejected.
  2. Excel/Word: copy the file to a local staging folder (the copy stays Restricted and encrypted).
     Desktop Excel/Word open the copy under your Office identity, so Purview checks your rights.
     Read and verify the Restricted label.
  3. Preflight: stop if the file holds content the policy doesn't allow (protection, tracked
     changes, pivot caches, embedded objects, ...).
  4. Mask through the Office object model (engine_excel.py / engine_word.py) and save. The copy
     is still Restricted, so no unmasked or partly masked file ever exists unencrypted.
  5. Reopen and validate: rescan everything, and require zero findings.
  6. Only then apply the AMEX Public label (or keep Restricted with classification="keep"), save,
     reopen, and verify the label.
  7. If the output is unencrypted, scan its package independently (package_scan.py).
  8. Publish <name>_SB<ext> (suffix configurable) without overwriting, and delete the staging copy.
     Optionally export a PDF from the sanitized Office file (Office's Save as PDF keeps the label).
  9. Write an audit report with counts, locations, label IDs and hashes. No PII is in it.

PDFs: Purview-protected PDFs are reported as blocked, with what is needed. Other PDFs are
redacted with PyMuPDF only if their own security settings allow it (engine_pdf.py). Redacted
PDFs need their label applied with a Purview tool.

Run from an IDE (fill in RUN_CONFIG) or a Python console:

    python sanitize.py inspect "C:\\Work\\Folder"
    python sanitize.py run "C:\\Work\\Folder" --justification "Masked per ticket 123"
"""

from __future__ import annotations

import argparse
import copy
from dataclasses import asdict
from datetime import datetime, timezone
import getpass
import logging
import os
from pathlib import Path
import shutil
import sys
import traceback
import uuid

import detect
from engine_excel import Blocked, ExcelEngine
from engine_word import WordEngine
import engine_pdf
import package_scan
from pii_rules import PiiRules
import relabel as core
from relabel import (EXCEL, WORD, RelabelError, apply_label, close_quietly, open_document, read_label,
                     wait_for_label, warn_if_name_differs)

# ---------------------------------------------------------------------------
# IDE settings: used only when the script runs with no command-line arguments.
# ---------------------------------------------------------------------------
RUN_CONFIG = {
    "mode": "",                  # "inspect" or "run"
    "paths": [],                 # Files, folders and/or .zip files
    "recursive": False,
    "justification": "",         # Recorded with the label downgrade
    "classification": "public",  # After validation: "public" (AMEX Public), "internal" (AMEX Internal), or
                                 # "keep" (the file keeps its own label: Restricted stays Restricted)
    "masking_config": "",        # Empty: masking.json next to this script if present, else built-in rules
    "output_dir": "",            # Empty: next to each source file
    "output_suffix": "_SB",      # Added to output file names: Book.xlsx -> Book_SB.xlsx
    "export_pdf": False,         # Also save a PDF of each sanitized Word/Excel file
    "pdf_password_prompt": False,  # Ask for PDF passwords (for PDFs with standard encryption)
    "timeout_seconds": 600,
}

TOOL_VERSION = "3.0.0"
HERE = Path(__file__).resolve().parent
DEFAULT_MASKING_CONFIG = HERE / "masking.json"
WD_EXPORT_FORMAT_PDF = 17
WD_EXPORT_OPTIMIZE_PRINT = 0
WD_EXPORT_ALL_DOCUMENT = 0
WD_EXPORT_DOCUMENT_CONTENT = 0
WD_EXPORT_CREATE_NO_BOOKMARKS = 0
XL_TYPE_PDF = 0
XL_QUALITY_STANDARD = 0

log = logging.getLogger("relabel.sanitize")


class ValidationFailed(RelabelError):
    """PII (or content that can't be checked) is still present. Nothing is published."""

    def __init__(self, stage, problems):
        self.problems = list(problems)
        shown = "; ".join(self.problems[:15]) + (f"; ... {len(self.problems) - 15} more" if len(problems) > 15 else "")
        super().__init__(f"Validation failed after {stage} ({len(self.problems)} finding(s)): {shown}")


class BlockedError(RelabelError):
    """Processing isn't permitted or not possible automatically. The message says what is needed."""


# ---------------------------------------------------------------------------
# Office task (runs in the dedicated Excel/Word STA thread from relabel.run_in_office)
# ---------------------------------------------------------------------------
def engine_for(office_app, rules):
    return ExcelEngine(rules) if office_app is EXCEL else WordEngine(rules)


def export_pdf(office_app, document, path, missing):
    if office_app is WORD:
        document.ExportAsFixedFormat(
            str(path), WD_EXPORT_FORMAT_PDF, False, WD_EXPORT_OPTIMIZE_PRINT, WD_EXPORT_ALL_DOCUMENT, 1, 1,
            WD_EXPORT_DOCUMENT_CONTENT,  # Content only: no comments or tracked-change markup
            True,                        # IncludeDocProps (already masked)
            True,                        # KeepIRM
            WD_EXPORT_CREATE_NO_BOOKMARKS, True, True, False,
        )
    else:
        document.ExportAsFixedFormat(XL_TYPE_PDF, str(path), XL_QUALITY_STANDARD, True, False,
                                     missing, missing, False)


def sanitize_task(office_app, staging_file, sources, target, justification, rules, pdf_path=None):
    """sources: labels a file may have (Restricted, Internal, Public). target: label to apply after
    validation, or None to keep the file's own label."""

    def task(app, backend):
        engine = engine_for(office_app, rules)
        result = {"warnings": []}

        # Pass 1: verify the label, check the policy, mask and save (still Restricted).
        document = open_document(office_app, app, staging_file, False, backend.missing)
        try:
            if document.ReadOnly:
                raise BlockedError(f"{office_app.name} opened the file read-only: your usage rights don't include "
                                   "Edit/Save for it. Ask the owner or your Purview administrator for edit rights.")
            before = read_label(document, "The source file's sensitivity label")
            configured = next((label for label in sources if before.matches(label)), None)
            if configured is None:
                names = ", ".join(label.name or label.label_id for label in sources)
                raise RelabelError(f"Expected one of the configured labels ({names}), but {office_app.name} reports "
                                   f"{before.describe()}. Check labels.json or run 'inspect'.")
            warn_if_name_differs(before, configured)
            try:
                engine.preflight(document)
            except Blocked as error:
                raise BlockedError(str(error)) from None
            mask_report = engine.mask(app, document)
            document.Save()
            if not document.Saved:
                raise RelabelError(f"{office_app.name} did not confirm that the masked copy was saved.")
        finally:
            close_quietly(office_app, document)
            document = None
        result["mask"] = mask_report.to_dict()

        # Pass 2: reopen, validate, then classify.
        document = open_document(office_app, app, staging_file, False, backend.missing)
        try:
            problems, warnings = engine.validate(document)
            result["warnings"] += warnings
            if problems:
                raise ValidationFailed("masking", problems)
            if target is not None and not before.matches(target):
                log.info("Validation passed. Requesting label change: %s -> %s", before.describe(), target.describe())
                apply_label(document, target, justification)
                wait_for_label(document, target, backend.pump, core.LABEL_CONFIRM_SECONDS)
                document.Save()
                if not document.Saved:
                    raise RelabelError(f"{office_app.name} did not confirm that the labeled copy was saved.")
        finally:
            close_quietly(office_app, document)
            document = None

        # Pass 3: reopen read-only; verify the label and validate once more; optional PDF.
        document = open_document(office_app, app, staging_file, True, backend.missing)
        try:
            after = read_label(document, "The reopened copy's sensitivity label")
            expected = target or configured
            if not after.matches(expected):
                raise RelabelError(f"After saving and reopening, {office_app.name} reports {after.describe()}, "
                                   f"not the expected label {expected.describe()}.")
            warn_if_name_differs(after, expected)
            problems, _ = engine.validate(document)
            if problems:
                raise ValidationFailed("labeling", problems)
            if pdf_path:
                export_pdf(office_app, document, pdf_path, backend.missing)
        finally:
            close_quietly(office_app, document)
            document = None
        result.update(before=asdict(before), after=asdict(after))
        return result
    return task


# ---------------------------------------------------------------------------
# One file
# ---------------------------------------------------------------------------
def _destination(source, output_dir, output_suffix, suffix=None):
    output_dir = Path(output_dir) if output_dir else source.parent
    if not output_dir.is_dir():
        raise RelabelError(f"Output folder does not exist: {output_dir}")
    name_suffix = core.check_output_suffix(output_suffix)
    destination = output_dir / f"{source.stem}{name_suffix}{suffix or source.suffix}"
    if os.path.lexists(destination):
        raise RelabelError(f"Output already exists: {destination}")
    return destination


def _staging(staging_dir, suffix):
    folder = Path(staging_dir) if staging_dir else core.default_staging_dir()
    folder.mkdir(parents=True, exist_ok=True)
    return folder / f"sanitize-{uuid.uuid4().hex}{suffix}"


def resolve_target(classification, restricted, public, internal=None):
    """Label to apply after validation: AMEX Public, AMEX Internal, or None ('keep' the file's label)."""
    if classification == "keep":
        return None
    if classification == "public":
        return public
    if classification == "internal":
        if internal is None:
            raise RelabelError("classification 'internal' needs the Internal label in labels.json.")
        return internal
    raise RelabelError(f"Unknown classification {classification!r}: use public, internal or keep.")


def sanitize_office(source, state, restricted, public, justification, rules, *, classification="public",
                    internal=None, output_dir=None, staging_dir=None, timeout=core.DEFAULT_TIMEOUT_SECONDS,
                    export_pdf_copy=False, allow_encrypted_output=False, run_office=core.run_in_office,
                    output_suffix=core.DEFAULT_OUTPUT_SUFFIX):
    office_app = EXCEL if state.family == "excel" else WORD
    if state.protection == "password":
        raise BlockedError("The file is encrypted with a password (not a sensitivity label). Remove the password "
                           "in Office (File > Info > Protect) if you're allowed to, or ask the owner.")
    target = resolve_target(classification, restricted, public, internal)
    sources = [label for label in (restricted, internal, public) if label is not None]
    justification = (justification or "").strip()
    if target is not None and not justification:
        raise RelabelError("Enter the justification for the label change.")
    destination = _destination(source, output_dir, output_suffix)
    pdf_destination = _destination(source, output_dir, output_suffix, ".pdf") if export_pdf_copy else None
    if pdf_destination and target is None:
        raise RelabelError("PDF export is only offered for Public or Internal outputs.")

    started = datetime.now(timezone.utc)
    source_hash = core.sha256(source)
    staging_file = _staging(staging_dir, source.suffix)
    staging_pdf = staging_file.with_suffix(".pdf") if pdf_destination else None
    published = []
    try:
        shutil.copy2(source, staging_file)
        log.info("Staging copy: %s", staging_file)
        task = sanitize_task(office_app, str(staging_file), sources, target, justification, rules,
                             str(staging_pdf) if staging_pdf else None)
        result = run_office(task, office_app, timeout)
        output_state = detect.identify(staging_file)

        package = None
        if output_state.container == "zip":
            package = package_scan.scan_package(staging_file, rules)
            problems = package_scan.summarize(package, rules)
            if problems:
                raise ValidationFailed("the package scan", problems)
        elif target is not None:
            message = (f"{office_app.name} applied the {target.name or classification} label, but the saved file is "
                       "still encrypted. Either that label applies encryption, or your account lacks the right to "
                       "remove it (Full Control/OWNER). Ask your Purview administrator.")
            if not allow_encrypted_output:
                raise RelabelError(message + " Nothing was published.")
            result["warnings"].append(message)

        pdf_result = None
        if staging_pdf:
            pdf_result = _check_exported_pdf(staging_pdf, rules, target)

        core.publish(staging_file, destination)
        published.append(destination)
        if staging_pdf:
            core.publish(staging_pdf, pdf_destination)
            published.append(pdf_destination)
    except BaseException:
        for path in published:  # All or nothing for one source.
            path.unlink(missing_ok=True)
        raise
    finally:
        for path in (staging_file, staging_pdf):
            if path is not None:
                try:
                    path.unlink(missing_ok=True)
                except OSError as error:
                    log.error("Could not delete the staging file %s: %s", path, error)
        if core.sha256(source) != source_hash:
            log.critical("The source file changed during processing: %s", source)
            raise RelabelError(f"The source file changed during processing: {source}. Review it before use.")

    return {
        "tool_version": TOOL_VERSION,
        "app": office_app.name,
        "started_utc": started.isoformat(),
        "finished_utc": datetime.now(timezone.utc).isoformat(),
        "user": os.environ.get("USERNAME") or os.environ.get("USER") or "",
        "source": str(source),
        "source_sha256": source_hash,
        "source_state": state.to_dict(),
        "source_unchanged": True,
        "classification": classification,
        "output": str(destination),
        "output_sha256": core.sha256(destination),
        "output_state": output_state.to_dict(),
        "label_before": result["before"],
        "label_after": result["after"],
        "justification": justification if target is not None else "",
        "masked": result["mask"]["masked"],
        "actions": result["mask"]["actions"],
        "warnings": result["mask"]["warnings"] + result["warnings"],
        "validation": {
            "office_rescan": "passed (twice: after masking and after labeling)",
            "package_scan": "passed" if package is not None else "not possible (output is encrypted)",
            "package_binary_parts": package["binary_parts"] if package else [],
        },
        "pdf": pdf_result,
    }


def _check_exported_pdf(path, rules, public):
    state = detect.identify(path)
    result = {"state": state.to_dict()}
    if state.protection == "purview":
        result["validation"] = "not possible (Office protected the PDF)"
        return result
    try:
        pymupdf = engine_pdf.require_pymupdf()
    except engine_pdf.PdfBlocked:
        result["validation"] = "skipped (PyMuPDF not installed)"
    else:
        document = pymupdf.open(str(path))
        try:
            problems = engine_pdf.validate_document(pymupdf, document, _pdf_export_rules(rules))
        finally:
            document.close()
        if problems:
            raise ValidationFailed("the PDF export", problems)
        result["validation"] = "passed"
    result["label_metadata"] = engine_pdf.pdf_label_metadata(path, public.label_id)
    return result


def _pdf_export_rules(rules):
    """Images in an Office-exported PDF come from the (already checked) document; only PII matters there."""
    clone = copy.copy(rules)
    clone.policies = dict(rules.policies, pdf_images="allow")
    return clone


def sanitize_pdf_file(source, state, rules, *, output_dir=None, staging_dir=None, user_password=None,
                      owner_password=None, output_suffix=core.DEFAULT_OUTPUT_SUFFIX):
    destination = _destination(source, output_dir, output_suffix)
    source_hash = core.sha256(source)
    staging_file = _staging(staging_dir, ".pdf")
    started = datetime.now(timezone.utc)
    try:
        try:
            result = engine_pdf.sanitize_pdf(source, staging_file, state.protection, rules,
                                             user_password, owner_password)
        except engine_pdf.PdfBlocked as error:
            raise BlockedError(str(error)) from None
        if result["problems"]:
            raise ValidationFailed("PDF redaction", result["problems"])
        core.publish(staging_file, destination)
    finally:
        staging_file.unlink(missing_ok=True)
        if core.sha256(source) != source_hash:
            raise RelabelError(f"The source file changed during processing: {source}.")
    return {
        "tool_version": TOOL_VERSION, "app": "PyMuPDF",
        "started_utc": started.isoformat(), "finished_utc": datetime.now(timezone.utc).isoformat(),
        "source": str(source), "source_sha256": source_hash, "source_state": state.to_dict(),
        "source_unchanged": True, "output": str(destination), "output_sha256": core.sha256(destination),
        "access": result["access"], "masked": result["masked"], "actions": result["actions"],
        "pages": result["pages"], "validation": "passed",
        "classification": "none: apply the label with the Purview client, SharePoint/OneDrive, or create the PDF "
                          "from the sanitized Office file",
    }


# ---------------------------------------------------------------------------
# Many files
# ---------------------------------------------------------------------------
def process(paths, rules, restricted, public, justification, *, classification="public", internal=None,
            pdf_passwords=None, **options):
    """Returns one result per file: status ok | needs-label | blocked | failed."""
    results = []
    pdf_passwords = pdf_passwords or {}
    for index, source in enumerate(paths, 1):
        print(f"[{index}/{len(paths)}] {source.name}", flush=True)
        entry = {"source": str(source)}
        try:
            state = detect.identify(source)
            entry["state"] = state.to_dict()
            problem = detect.mismatch_message(state)
            if problem:
                raise BlockedError(problem)
            if state.family == "pdf":
                pdf_options = {k: v for k, v in options.items() if k in {"output_dir", "staging_dir", "output_suffix"}}
                user_pw, owner_pw = pdf_passwords.get(str(source), (None, None))
                entry["report"] = sanitize_pdf_file(source, state, rules, user_password=user_pw,
                                                    owner_password=owner_pw, **pdf_options)
                entry["status"] = "needs-label"
            else:
                entry["report"] = sanitize_office(source, state, restricted, public, justification, rules,
                                                  classification=classification, internal=internal, **options)
                entry["status"] = "ok"
        except BlockedError as error:
            log.warning("%s: BLOCKED: %s", source.name, error)
            entry.update(status="blocked", message=str(error))
        except ValidationFailed as error:
            log.error("%s: %s", source.name, error)
            entry.update(status="blocked", message=str(error), findings=error.problems)
        except RelabelError as error:
            log.error("%s: %s", source.name, error)
            entry.update(status="failed", message=str(error))
        except OSError as error:
            log.error("%s: %s", source.name, error)
            entry.update(status="failed", message=f"{type(error).__name__}: {error}")
        except Exception as error:  # Unexpected: keep going with the next file, keep the details in the log.
            log.error("%s: unexpected %s\n%s", source.name, core.describe_exception(error), traceback.format_exc())
            entry.update(status="failed", message=core.describe_exception(error))
        results.append(entry)
    return results


def inspect_paths(paths, timeout, labels=None):
    """Read-only overview: format, protection, label (Office files only) and which configured label it is."""
    rows = []
    for path in paths:
        state = detect.identify(path)
        row = {"path": str(path), "state": state.to_dict(), "label": None,
               "problem": detect.mismatch_message(state)}
        if state.family in {"excel", "word"} and not row["problem"] and state.protection in {"none", "purview"}:
            try:
                core.require_windows()
                row["label"] = core.inspect(path, timeout=timeout)["label"]
                if row["label"] and labels is not None:
                    row["configured_as"] = labels.kind_of(core.Label.from_record(row["label"], "The file's label"))
            except (RelabelError, OSError) as error:
                row["problem"] = str(error)
        rows.append(row)
    return rows


# ---------------------------------------------------------------------------
# Command line / IDE
# ---------------------------------------------------------------------------
def build_parser():
    parser = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    parser.add_argument("--debug", action="store_true")
    commands = parser.add_subparsers(dest="mode")
    inspect_cmd = commands.add_parser("inspect", help="Show format, protection and label (read-only)")
    run_cmd = commands.add_parser("run", help="Mask, validate, classify and publish")
    for command in (inspect_cmd, run_cmd):
        command.add_argument("paths", nargs="+")
        command.add_argument("--recursive", action="store_true")
        command.add_argument("--timeout", type=int, default=RUN_CONFIG["timeout_seconds"])
        command.add_argument("--config", help="labels.json (default: next to this script)")
    run_cmd.add_argument("--justification")
    run_cmd.add_argument("--classification", choices=["public", "internal", "keep"], default="public",
                         help="Label after validation: public (default), internal, or keep the file's own label")
    run_cmd.add_argument("--masking-config", help="masking.json (default: next to this script, if present)")
    run_cmd.add_argument("--output-dir")
    run_cmd.add_argument("--output-suffix", default=core.DEFAULT_OUTPUT_SUFFIX,
                         help="Added to output file names (default: _SB, so Book.xlsx -> Book_SB.xlsx)")
    run_cmd.add_argument("--staging-dir")
    run_cmd.add_argument("--export-pdf", action="store_true", help="Also save a PDF of each sanitized Office file")
    run_cmd.add_argument("--pdf-password-prompt", action="store_true", help="Ask for passwords of encrypted PDFs")
    run_cmd.add_argument("--allow-encrypted-output", action="store_true")
    return parser


def _args_from_run_config():
    mode = (RUN_CONFIG.get("mode") or input("Mode (inspect/run): ")).strip().lower()
    if mode not in {"inspect", "run"}:
        raise RelabelError("Mode must be 'inspect' or 'run'.")
    paths = RUN_CONFIG.get("paths") or []
    if isinstance(paths, (str, Path)):
        paths = [paths]
    if not paths:
        paths = [input("File, folder or .zip path: ")]
    return argparse.Namespace(
        mode=mode, paths=[str(p) for p in paths], recursive=bool(RUN_CONFIG.get("recursive")),
        justification=RUN_CONFIG.get("justification") or None,
        classification=RUN_CONFIG.get("classification") or "public",
        masking_config=RUN_CONFIG.get("masking_config") or None, config=None,
        output_dir=RUN_CONFIG.get("output_dir") or None, staging_dir=None,
        output_suffix=RUN_CONFIG.get("output_suffix") or core.DEFAULT_OUTPUT_SUFFIX,
        export_pdf=bool(RUN_CONFIG.get("export_pdf")), pdf_password_prompt=bool(RUN_CONFIG.get("pdf_password_prompt")),
        allow_encrypted_output=False, timeout=int(RUN_CONFIG.get("timeout_seconds") or 600), debug=False,
    )


def load_rules(path=None):
    if path:
        return PiiRules.load(path)
    if DEFAULT_MASKING_CONFIG.is_file():
        return PiiRules.load(DEFAULT_MASKING_CONFIG)
    log.info("No masking.json found: using the built-in rules.")
    return PiiRules()


def _ask_pdf_passwords(paths):
    passwords = {}
    for path in paths:
        if path.suffix.lower() == ".pdf" and detect.identify(path).protection == "password":
            print(f"{path.name} uses standard PDF encryption.")
            user_pw = getpass.getpass("  Open password (Enter if none): ") or None
            owner_pw = getpass.getpass("  Owner password, if you were given it (Enter to skip): ") or None
            passwords[str(path)] = (user_pw, owner_pw)
    return passwords


def run(paths, args):
    output_suffix = core.check_output_suffix(getattr(args, "output_suffix", None))  # Fail before any work.
    rules = load_rules(args.masking_config)
    office = [p for p in paths if p.suffix.lower() != ".pdf"]
    restricted = public = internal = None
    justification = args.justification
    if office:
        core.require_windows()
        labels = core.load_labels(args.config)
        restricted, public, internal = labels.restricted, labels.public, labels.internal
        resolve_target(args.classification, restricted, public, internal)  # Fail early if not configured.
        if args.classification != "keep" and not (justification or "").strip():
            justification = input("Justification for the label change: ")
    passwords = _ask_pdf_passwords(paths) if args.pdf_password_prompt else {}
    results = process(paths, rules, restricted, public, justification, classification=args.classification,
                      internal=internal, pdf_passwords=passwords, output_dir=args.output_dir, staging_dir=args.staging_dir,
                      timeout=args.timeout, export_pdf_copy=args.export_pdf,
                      allow_encrypted_output=args.allow_encrypted_output, output_suffix=output_suffix)
    report_path = core.write_report({"tool_version": TOOL_VERSION, "kind": "sanitize", "results": results})
    print("\nSummary")
    labels = {"ok": "OK         ", "needs-label": "NEEDS LABEL", "blocked": "BLOCKED    ", "failed": "FAILED     "}
    for result in results:
        name = Path(result["source"]).name
        status = result["status"]
        if status in {"ok", "needs-label"}:
            masked = result["report"]["masked"]
            summary = ", ".join(f"{k} {v}" for k, v in masked.items()) or "no PII found"
            print(f"  {labels[status]} {name} -> {result['report']['output']} (masked: {summary})")
        else:
            message = result["message"]
            if len(message) > 220:  # The full text is in the log above and in the audit report.
                message = message.split(". ")[0] + ". (Details above and in the audit report.)"
            print(f"  {labels[status]} {name}: {message}")
    if any(r["status"] == "needs-label" for r in results):
        print("\nRedacted PDFs have no sensitivity label. Apply AMEX Public with the Purview client "
              "(File Explorer > Sensitivity), in SharePoint/OneDrive, or create them from the sanitized Office file.")
    print(f"\nAudit report: {report_path}")
    if any(r["status"] == "failed" for r in results):
        return 1
    return 2 if any(r["status"] in {"blocked", "needs-label"} for r in results) else 0


def print_inspection(rows):
    for row in rows:
        state = row["state"]
        print(f"\n{row['path']}")
        print(f"  Format:     {state['family']} ({state['detail']})")
        print(f"  Protection: {state['protection']}")
        if row["label"]:
            label = row["label"]
            print(f"  Label:      {label['name'] or '(no name)'}  id={label['label_id']}  tenant={label['site_id']}")
            if "configured_as" in row:
                kind = row["configured_as"]
                print(f"  Configured: {kind.capitalize() if kind else 'NOT one of the labels in labels.json'}")
        elif state["family"] == "pdf":
            print("  Label:      not readable from Python (check in Edge or with the Purview client)")
        if row["problem"]:
            print(f"  Note:       {row['problem']}")


def main(argv=None):
    """Exit codes: 0 all done, 1 a failure, 2 some files blocked or need a label, 130 canceled."""
    argv = sys.argv[1:] if argv is None else list(argv)
    try:
        args = build_parser().parse_args(argv) if argv else None
        core.setup_logging(console_level=logging.DEBUG if args and args.debug else logging.INFO)
        if args is None or args.mode is None:
            args = _args_from_run_config()
        paths, errors = core.expand_paths(args.paths, args.recursive)
        for message in errors.values():
            log.error("%s", message)
        if not paths:
            raise RelabelError("No files to process.")
        if args.mode == "inspect":
            labels = core._labels_if_configured(getattr(args, "config", None))
            print_inspection(inspect_paths(paths, args.timeout, labels))
            code = 0
        else:
            code = run(paths, args)
        return 1 if errors else code
    except (RelabelError, OSError, EOFError, ValueError) as error:
        log.error("Failed: %s", error or "Input was closed.")
        log.debug("Details:\n%s", traceback.format_exc())
        return 1
    except KeyboardInterrupt:
        log.error("Canceled.")
        return 130


if __name__ == "__main__":
    raise SystemExit(main())
