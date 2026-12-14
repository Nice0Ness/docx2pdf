#!/usr/bin/env python3
"""docx2pdf - convert DOCX (and DOC/ODT/RTF) to PDF with LibreOffice headless.

Why another converter wrapper? The plain `soffice --convert-to pdf` command
silently loses work in real batch jobs: one bad file aborts the rest, a
running LibreOffice instance locks the user profile, spaces or non-ASCII
file names get mangled, and a "successful" run can still emit a 0-byte PDF.
This wrapper adds the missing safety rails:

- one isolated LibreOffice profile per run, so a busy desktop session never
  hijacks the conversion
- every input converted individually, so one failure does not sink the batch
- output verified: exists, non-empty, starts with %PDF, has >= 1 page
- a JSON report with per-file status, page count, size and elapsed time
- clear exit codes: 0 all converted, 1 some failed, 2 bad usage

Usage:
  python3 docx2pdf.py report.docx                 # -> report.pdf
  python3 docx2pdf.py a.docx b.doc c.odt -o out   # -> out/a.pdf ...
  python3 docx2pdf.py ./docs -o ./pdfs            # whole directory
  python3 docx2pdf.py report.docx --report run.json

Requires: LibreOffice (`soffice`), Python 3.8+, and pdftotext/pdfinfo
(poppler-utils) for the page-count check. If pdfinfo is missing the tool
still converts, it just records page_count as null.
"""
import argparse
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time

SOFFICE = os.environ.get("SOFFICE_BIN") or shutil.which("soffice") or shutil.which("libreoffice")
PDFINFO = shutil.which("pdfinfo")
CONVERTIBLE = {".docx", ".doc", ".odt", ".rtf", ".txt"}


def find_inputs(paths):
    """Expand files and directories into a list of convertible files."""
    out = []
    for p in paths:
        if os.path.isdir(p):
            for name in sorted(os.listdir(p)):
                full = os.path.join(p, name)
                if os.path.isfile(full) and os.path.splitext(name)[1].lower() in CONVERTIBLE:
                    out.append(full)
        elif os.path.isfile(p):
            out.append(p)
        else:
            raise SystemExit(f"input not found: {p}")
    return out


def pdf_page_count(path):
    """Return the number of pages, or None if pdfinfo is unavailable."""
    if not PDFINFO:
        return None
    try:
        out = subprocess.run(
            [PDFINFO, path], capture_output=True, text=True, timeout=30
        ).stdout
    except (OSError, subprocess.TimeoutExpired):
        return None
    m = re.search(r"^Pages:\s+(\d+)", out, re.MULTILINE)
    return int(m.group(1)) if m else None


def verify_pdf(path):
    """Return (ok, reason). A PDF is ok if non-empty, has the %PDF magic, and
    (when pdfinfo is available) reports at least one page."""
    if not os.path.exists(path):
        return False, "output missing"
    size = os.path.getsize(path)
    if size == 0:
        return False, "output is 0 bytes"
    with open(path, "rb") as f:
        magic = f.read(5)
    if magic != b"%PDF-":
        return False, f"bad magic {magic!r}"
    pages = pdf_page_count(path)
    if pages is not None and pages < 1:
        return False, f"reported {pages} pages"
    return True, "ok"


def convert_one(src, outdir, profile, timeout):
    """Convert a single file. Returns a result dict; never raises for a file
    that LibreOffice merely refuses to convert."""
    base = os.path.splitext(os.path.basename(src))[0]
    expected = os.path.join(outdir, base + ".pdf")
    # A stale PDF from an earlier run must not masquerade as this run's output.
    if os.path.exists(expected):
        os.remove(expected)
    cmd = [
        SOFFICE,
        f"-env:UserInstallation=file://{profile}",
        "--headless",
        "--norestore",
        "--convert-to",
        "pdf",
        "--outdir",
        outdir,
        src,
    ]
    started = time.time()
    try:
        proc = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout)
    except subprocess.TimeoutExpired:
        return {
            "source": src,
            "output": expected,
            "ok": False,
            "reason": f"timed out after {timeout}s",
            "seconds": round(time.time() - started, 2),
        }
    except OSError as e:
        return {
            "source": src,
            "output": expected,
            "ok": False,
            "reason": f"could not run soffice: {e}",
            "seconds": round(time.time() - started, 2),
        }
    ok, reason = verify_pdf(expected)
    size = os.path.getsize(expected) if os.path.exists(expected) else 0
    return {
        "source": src,
        "output": expected,
        "ok": ok,
        "reason": reason if not ok else "ok",
        "bytes": size,
        "page_count": pdf_page_count(expected) if ok else None,
        "seconds": round(time.time() - started, 2),
        "soffice_rc": proc.returncode,
    }


def main(argv=None):
    ap = argparse.ArgumentParser(description="Convert DOCX/DOC/ODT/RTF to PDF.")
    ap.add_argument("inputs", nargs="+", help="files and/or directories")
    ap.add_argument("-o", "--outdir", default=None, help="output directory (default: next to each file)")
    ap.add_argument("--report", default=None, help="write a JSON report to this path")
    ap.add_argument("--timeout", type=int, default=180, help="per-file timeout in seconds")
    args = ap.parse_args(argv)

    if not SOFFICE:
        print("LibreOffice not found; install it or set SOFFICE_BIN", file=sys.stderr)
        return 2

    try:
        sources = find_inputs(args.inputs)
    except SystemExit as e:
        print(e, file=sys.stderr)
        return 2
    if not sources:
        print("no convertible files found", file=sys.stderr)
        return 2

    if args.outdir:
        os.makedirs(args.outdir, exist_ok=True)

    # One private profile for the whole run keeps concurrent LibreOffice
    # sessions from fighting over ~/.config/libreoffice.
    with tempfile.TemporaryDirectory(prefix="docx2pdf-profile-") as profile_dir:
        profile = os.path.abspath(profile_dir)
        results = []
        for src in sources:
            src = os.path.abspath(src)
            outdir = os.path.abspath(args.outdir) if args.outdir else os.path.dirname(src)
            r = convert_one(src, outdir, profile, args.timeout)
            results.append(r)
            status = "OK" if r["ok"] else "FAIL"
            pages = f", {r['page_count']}p" if r.get("page_count") else ""
            print(f"[{status}] {os.path.basename(src)} -> {os.path.basename(r['output'])}"
                  f" ({r.get('bytes', 0)} bytes{pages}, {r['seconds']}s)"
                  + ("" if r["ok"] else f"  reason: {r['reason']}"))

    if args.report:
        os.makedirs(os.path.dirname(os.path.abspath(args.report)) or ".", exist_ok=True)
        with open(args.report, "w", encoding="utf-8") as f:
            json.dump(
                {
                    "converted": sum(1 for r in results if r["ok"]),
                    "failed": sum(1 for r in results if not r["ok"]),
                    "files": results,
                },
                f,
                indent=2,
            )

    failures = [r for r in results if not r["ok"]]
    return 0 if not failures else 1


if __name__ == "__main__":
    sys.exit(main())
