---
name: snapgrid
description: Generates aligned image grids on A4 paper (PDF/Word) and converts PDF to DOCX or DOCX to PDF offline, with automatic text-versus-scan handling.

---
# SnapGrid

Use this skill when a user wants to organize multiple images into uniform grids on a printable layout, convert a PDF into Word, or convert a Word document back to PDF.

## Execution Model

Execute commands by invoking the Python script via the system shell. The entry point is located at `{baseDir}/SnapGrid.py`.

---

## 1. Image Grid Generation (PDF or Word)

### Command

```bash
python {baseDir}/SnapGrid.py --mode [pdf|word] --grid [cols]x[rows] --input [image_paths...]
```

### Rules

- Default to `--grid 2x2` if the user does not specify a layout.
- Default to `--dim 100` if dimensions are not provided.
- Supports printable A4-aligned layouts.
- Accepts multiple image inputs.

### Example

```bash
python {baseDir}/SnapGrid.py --mode pdf --grid 3x3 --input img1.jpg img2.jpg img3.jpg
```

---

## 2. PDF to Word Conversion

### Command

```bash
python {baseDir}/SnapGrid.py --mode pdf2docx --input sample.pdf
```

Writes `sample.docx` next to the input unless `--output` is given.

### Rules

- Pass exactly one input PDF.
- The default `--engine auto` reconstructs editable text/tables for text-based PDFs and uses page snapshots for scans or image-only PDFs.
- Use `--engine layout` to force editable reconstruction, or `--engine snapshot` to force visual fidelity.
- Snapshot mode does **not** perform OCR. A scanned PDF becomes one full-page picture per Word page, not editable text. Tell the user this when they ask for editable text from a scan.
- Use `--dpi` to control snapshot resolution: 72-600, default 200. Use 150 for smaller files and 300 for print or archival scans.
- Password-protected PDFs must be unlocked before conversion.
- If layout reconstruction fails, the tool automatically falls back to page snapshots and reports the fallback.
- If the user reports shifted layout or missing details after `--engine layout`, rerun with `--engine snapshot` instead of trying to repair the DOCX manually.

### Examples

```bash
python {baseDir}/SnapGrid.py --mode pdf2docx --input report.pdf
python {baseDir}/SnapGrid.py --mode pdf2docx --input scan.pdf --engine snapshot --dpi 300
python {baseDir}/SnapGrid.py --mode pdf2docx --input report.pdf --engine layout --output report_editable.docx
```

---

## 3. Word to PDF Conversion

### Command

```bash
python {baseDir}/SnapGrid.py --mode docx2pdf --input sample.docx
```

Writes `sample.pdf` next to the input unless `--output` is given.

### Purpose

Converts Word documents back into clean printable PDF files.

### Rules

- Pass exactly one input DOCX.
- Uses Microsoft Word on Windows and LibreOffice on Linux/macOS, or when Word is unavailable.
- The conversion is fully offline; no cloud API is used.
- If no engine is installed, the command fails with guidance to install Microsoft Word or LibreOffice.
- Password-protected or corrupt DOCX files are rejected before conversion.
- Word and LibreOffice may render the same DOCX slightly differently. Do not promise pixel-identical output across machines.

---

## Features

- A4 print-ready layouts
- Uniform image alignment
- Editable PDF-to-DOCX reconstruction for text PDFs
- Page-faithful snapshots for scanned or image-heavy PDFs
- Classic DOCX-to-PDF export through Word or LibreOffice
- Offline processing
- Python-powered workflow
- Supports custom grid sizes
