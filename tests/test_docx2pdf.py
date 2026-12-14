"""docx2pdf self-tests: generate real DOCX files, convert them, verify the PDFs.

Run:  python3 tests/test_docx2pdf.py
"""
import json
import os
import random
import shutil
import subprocess
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
TOOL = os.path.join(HERE, "..", "docx2pdf.py")
PY = sys.executable

from docx import Document  # noqa: E402

passed = failed = 0


def check(name, cond, detail=""):
    global passed, failed
    if cond:
        print(f"PASS {name}")
        passed += 1
    else:
        print(f"FAIL {name} {detail}")
        failed += 1


def make_docx(path, title="Test", rows=3, bullets=3, long_text=False):
    d = Document()
    d.add_heading(title, 0)
    d.add_paragraph("A paragraph of body text for the conversion test.")
    if long_text:
        d.add_paragraph("Lorem ipsum dolor sit amet. " * 300)
    if rows:
        t = d.add_table(rows=rows + 1, cols=2)
        t.rows[0].cells[0].text = "Key"
        t.rows[0].cells[1].text = "Value"
        for i in range(1, rows + 1):
            t.rows[i].cells[0].text = f"row{i}"
            t.rows[i].cells[1].text = str(i * 100)
    for b in range(bullets):
        d.add_paragraph(f"Bullet {b}", style="List Bullet")
    d.save(path)


def pdftotext(path):
    try:
        return subprocess.check_output(["pdftotext", "-layout", path, "-"], text=True)
    except (OSError, subprocess.CalledProcessError):
        return ""


def run_tool(args):
    return subprocess.run([PY, TOOL] + args, capture_output=True, text=True, timeout=300)


def main():
    if not shutil.which("soffice"):
        print("SKIP: LibreOffice not installed")
        return 0

    # 1-2: single file, content and table preserved
    with tempfile.TemporaryDirectory() as td:
        src = os.path.join(td, "report.docx")
        make_docx(src, title="Quarterly Report")
        r = run_tool([src, "-o", os.path.join(td, "out")])
        out = os.path.join(td, "out", "report.pdf")
        check("single-file exit 0", r.returncode == 0, r.stderr[-300:])
        check("single-file pdf exists", os.path.exists(out))
        text = pdftotext(out) if os.path.exists(out) else ""
        check("title preserved", "Quarterly Report" in text, text[:100])
        check("table cell preserved", "row1" in text and "100" in text, text[:200])
        check("bullets preserved", "Bullet 0" in text, text[:200])
        check("pdf magic", open(out, "rb").read(5) == b"%PDF-" if os.path.exists(out) else False)

    # 3: default output goes next to the source
    with tempfile.TemporaryDirectory() as td:
        src = os.path.join(td, "inline.docx")
        make_docx(src, rows=0, bullets=0)
        r = run_tool([src])
        check("default outdir is source dir", os.path.exists(os.path.join(td, "inline.pdf")) and r.returncode == 0)

    # 4: multiple files in one call all converted
    with tempfile.TemporaryDirectory() as td:
        files = []
        for i in range(3):
            p = os.path.join(td, f"doc{i}.docx")
            make_docx(p, title=f"Document {i}", rows=1, bullets=1)
            files.append(p)
        r = run_tool(files + ["-o", os.path.join(td, "out")])
        got = [f"doc{i}.pdf" for i in range(3)]
        check("batch converts all 3", r.returncode == 0 and all(os.path.exists(os.path.join(td, "out", g)) for g in got), r.stdout[-300:])

    # 5: good file survives a bad neighbour
    with tempfile.TemporaryDirectory() as td:
        good = os.path.join(td, "good.docx")
        make_docx(good, rows=0, bullets=0)
        bad = os.path.join(td, "bad.docx")
        # A zip header followed by garbage: LibreOffice refuses to load it,
        # unlike a plain-text file which it would silently convert as text.
        with open(bad, "wb") as f:
            f.write(b"PK\x03\x04" + bytes(range(256)) * 4)
        r = run_tool([bad, good, "-o", os.path.join(td, "out")])
        check("bad neighbour exit 1", r.returncode == 1, str(r.returncode))
        check("bad neighbour: good still converted", os.path.exists(os.path.join(td, "out", "good.pdf")))
        check("bad neighbour: no phantom bad.pdf", not os.path.exists(os.path.join(td, "out", "bad.pdf")))

    # 6: report JSON structure
    with tempfile.TemporaryDirectory() as td:
        src = os.path.join(td, "rep.docx")
        make_docx(src, rows=0, bullets=0)
        rep = os.path.join(td, "run.json")
        r = run_tool([src, "-o", os.path.join(td, "out"), "--report", rep])
        data = json.load(open(rep, encoding="utf-8")) if os.path.exists(rep) else {}
        check("report written", r.returncode == 0 and data.get("converted") == 1 and data.get("failed") == 0, str(data)[:200])
        entry = (data.get("files") or [{}])[0]
        check("report has page count", entry.get("page_count", 0) >= 1, str(entry)[:200])
        check("report has bytes", entry.get("bytes", 0) > 1000, str(entry)[:200])

    # 7: directory input
    with tempfile.TemporaryDirectory() as td:
        inbox = os.path.join(td, "inbox")
        os.makedirs(inbox)
        for i in range(2):
            make_docx(os.path.join(inbox, f"d{i}.docx"), rows=0, bullets=0)
        open(os.path.join(inbox, "notes.md"), "w").write("ignore me")
        r = run_tool([inbox, "-o", os.path.join(td, "out")])
        check("directory input converts docx only",
              r.returncode == 0
              and os.path.exists(os.path.join(td, "out", "d0.pdf"))
              and os.path.exists(os.path.join(td, "out", "d1.pdf"))
              and not os.path.exists(os.path.join(td, "out", "notes.pdf")))

    # 8: unicode and spaced filename
    with tempfile.TemporaryDirectory() as td:
        src = os.path.join(td, "季度 报告 final.docx")
        make_docx(src, rows=0, bullets=0)
        r = run_tool([src, "-o", os.path.join(td, "out")])
        check("unicode filename converted", r.returncode == 0 and os.path.exists(os.path.join(td, "out", "季度 报告 final.pdf")), r.stderr[-300:])

    # 9: multi-page document reports >1 page
    with tempfile.TemporaryDirectory() as td:
        src = os.path.join(td, "long.docx")
        make_docx(src, rows=0, bullets=0, long_text=True)
        rep = os.path.join(td, "run.json")
        r = run_tool([src, "-o", os.path.join(td, "out"), "--report", rep])
        data = json.load(open(rep, encoding="utf-8")) if os.path.exists(rep) else {}
        pages = (data.get("files") or [{}])[0].get("page_count")
        check("long doc is multi-page", r.returncode == 0 and pages is not None and pages > 1, f"pages={pages}")

    # 10: missing output directory is created
    with tempfile.TemporaryDirectory() as td:
        src = os.path.join(td, "x.docx")
        make_docx(src, rows=0, bullets=0)
        deep = os.path.join(td, "a", "b", "c")
        r = run_tool([src, "-o", deep])
        check("creates nested outdir", r.returncode == 0 and os.path.exists(os.path.join(deep, "x.pdf")))

    # 11: stale PDF is not reused
    with tempfile.TemporaryDirectory() as td:
        src = os.path.join(td, "s.docx")
        make_docx(src, rows=0, bullets=0)
        outdir = os.path.join(td, "out")
        os.makedirs(outdir)
        with open(os.path.join(outdir, "s.pdf"), "wb") as f:
            f.write(b"%PDF-1.4 stale")
        r = run_tool([src, "-o", outdir])
        content = open(os.path.join(outdir, "s.pdf"), "rb").read()
        check("stale pdf overwritten", r.returncode == 0 and b"stale" not in content)

    # 12: unknown input path exits 2
    with tempfile.TemporaryDirectory() as td:
        r = run_tool([os.path.join(td, "missing.docx")])
        check("missing input exit 2", r.returncode == 2, str(r.returncode))

    print(f"\n{passed}/{passed + failed} passed")
    return 0 if failed == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
