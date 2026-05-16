---
name: snapgrid
description: Generates perfectly aligned image grids on A4 paper (PDF/Word) and handles offline conversions.
metadata:
  openclaw:
    requires:
      bins: ["python"]
---

# SnapGrid

Use this skill when a user wants to organize multiple images into uniform grids on a printable layout, convert image-heavy PDFs into clean Word documents, or convert Word files back to PDFs.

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

### Purpose

Converts image-heavy or printable PDFs into editable Word documents while preserving layout structure as much as possible.

---

## 3. Word to PDF Conversion

### Command

```bash
python {baseDir}/SnapGrid.py --mode docx2pdf --input sample.docx
```

### Purpose

Converts Word documents back into clean printable PDF files.

---

## Features

- A4 print-ready layouts
- Uniform image alignment
- PDF ↔ DOCX conversion
- Offline processing
- Python-powered workflow
- Supports custom grid sizes

```
