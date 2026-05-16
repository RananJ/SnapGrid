---
name: SnapGrid
description: Generates perfectly aligned image grids on A4 paper (PDF/Word) and handles offline conversions.
metadata:
  openclaw:
    requires:
      bins: ["python"]
---
# PrintReady Grid Engine

Use this skill when a user wants to organize multiple images into uniform grids on a printable layout, convert image-heavy PDFs into clean Word documents, or convert Word files back to PDFs.

## Execution Model

Execute commands by invoking the Python script via the system shell. The entry point is located at `{baseDir}/PrintReady.py`.

### 1. Image Grid Generation (PDF or Word)

- Command: `python {baseDir}/PrintReady.py --mode [pdf|word] --grid [cols]x[rows] --input [image_paths...]`
- Rule: Default to `--grid 2x2` and `--dim 100` if the user does not specify formatting.

### 2. PDF to Word Conversion

- Command: `python {baseDir}/PrintReady.py --mode pdf2docx --input [path_to_pdf.pdf]`

### 3. Word to PDF Conversion

- Command: `python {baseDir}/PrintReady.py --mode docx2pdf --input [path_to_docx.docx]`
