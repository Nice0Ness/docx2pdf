# docx2pdf

Convert DOCX / DOC / ODT / RTF to PDF with LibreOffice headless — without the
usual batch-conversion failures.

```
python3 docx2pdf.py report.docx                  # -> report.pdf next to it
python3 docx2pdf.py a.docx b.doc c.odt -o out    # -> out/a.pdf, out/b.pdf ...
python3 docx2pdf.py ./inbox -o ./pdfs            # every convertible file
python3 docx2pdf.py report.docx --report run.json
```

Requires: LibreOffice (`soffice`), Python 3.8+, and poppler-utils
(`pdfinfo`, `pdftotext`) for the page-count check.

## What it fixes over plain `soffice --convert-to pdf`

| Plain soffice | docx2pdf |
|---|---|
| A running LibreOffice session can hijack the conversion | a private throwaway profile per run |
| One unreadable file aborts the whole batch | every file converted independently |
| "convert ... as a Writer document" is printed even when nothing usable came out | output verified: non-empty, `%PDF-` magic, >= 1 page |
| A stale PDF from a previous run looks like success | target PDF is deleted before each attempt |
| Exit code tells you nothing | `0` all converted, `1` some failed, `2` bad usage |
| No record of what happened | optional JSON report: status, bytes, pages, seconds |

## Report

```json
{
  "converted": 2,
  "failed": 1,
  "files": [
    {"source": "...", "output": "...", "ok": true, "reason": "ok",
     "bytes": 27861, "page_count": 1, "seconds": 0.36, "soffice_rc": 0}
  ]
}
```

## Tests

```
python3 tests/test_docx2pdf.py
```

20 checks, all green: title/table/bullet text preserved, default output
location, 3-file batch, a corrupt file does not sink its neighbours,
report fields, directory input filtering, unicode + spaced filenames,
multi-page page counts, nested output dir creation, stale-PDF replacement,
missing-input exit code.

## Notes

- Conversion fidelity is LibreOffice's: fonts, tables, headings, lists and
  page setup come through as Writer renders them. This is the same engine
  behind LibreOffice's own "Export as PDF".
- Encrypted or DRM-protected documents are refused by LibreOffice and are
  reported as failures rather than retried.
