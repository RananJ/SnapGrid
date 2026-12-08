# SnapGrid

This project started out of pure real-world frustration. I frequently found myself needing to get photo printouts or bundle a specific set of images to send to someone. Every single time, I had to open a heavy photo editing tool just to manually resize and align everything onto a canvas.

Tired of fighting clunky image editors and unpredictable print formats, I built this fun side project to automate the headache away.

How it works now: Zero Manual Editing. Drop a folder of photos into the terminal, and it perfectly snaps them into a clean, uniform grid with exact borders every single time.

Agent-Ready: It can be integrated directly as an AI agent skill so an LLM assistant can orchestrate and execute the layouts for you.

SnapGrid is a command-line utility designed for automated image grid generation and high-fidelity document conversion. It streamlines the process of preparing images for print and facilitates intelligent transitions between PDF and Word formats.

## Core Features

- **Automated Grid Layouts**: Arrange multiple images into customizable grid structures (e.g., 2x2, 2x3) with precise control over margins and scaling. Create grids for both PDF and Word documents.
- **Smart Aspect Ratio Scaling**: Automatically scales images to fit grid cells while maintaining original proportions and centering content.
- **Intelligent PDF to DOCX Conversion**: Uses a dual-engine approach:
  - **Layout reconstruction** (`pdf2docx`): best for digitally generated, text-based PDFs. Produces editable paragraphs, tables, and images.
  - **Page snapshots**: best for scans, photos, and image-heavy PDFs. Renders each page to a JPEG and places it on a Word page with the exact same dimensions as the source PDF, including mixed A4, Letter, portrait, and landscape pages. No OCR is performed, so scanned text remains a picture rather than editable text.
  - **Automatic selection**: the default `--engine auto` picks the right engine based on how much text the PDF contains, and falls back to snapshots if layout reconstruction fails.
- **Bidirectional Conversion**: Convert documents between `.pdf` and `.docx` formats offline.
- **Cross-Platform Word to PDF**: Uses Microsoft Word on Windows for maximum fidelity, or LibreOffice on Linux/macOS and as a Windows fallback.

## What It Can Do

| Task | What SnapGrid produces | Editable text? |
| --- | --- | --- |
| Text-based PDF → DOCX | Reconstructed paragraphs, tables, and images via `pdf2docx` | Yes, best-effort |
| Scanned/image-only PDF → DOCX | One full-page JPEG per Word page, with the source page size and orientation | No |
| Mixed PDF → DOCX | Automatically uses snapshots when most pages are scans, otherwise layout reconstruction | Depends on the selected engine |
| DOCX → PDF | PDF rendered by Microsoft Word or LibreOffice | Not applicable |
| Images → PDF/Word grid | A4 grid with uniform cells and centered images | Not applicable |

Additional behavior:

- A4, Letter, portrait, landscape, and mixed-size PDF pages are supported.
- Snapshot pages keep their exact source dimensions and do not overflow onto extra blank pages.
- Existing output files are replaced only after the conversion succeeds.
- All processing is offline. No API key or cloud service is used.

## Limitations and Expectations

SnapGrid is intentionally a focused, offline utility. It is not a full PDF editor, OCR suite, or print-production tool.

### PDF → DOCX

- **No OCR.** If a PDF has no text layer, the DOCX contains page images, not editable or searchable text. Run an OCR tool first if you need editable text from a scan.
- **Layout reconstruction is best-effort.** Straightforward text documents usually convert well, but complex multi-column layouts, floating text boxes, equations, forms, charts, footnotes, headers/footers, right-to-left text, and unusual fonts may shift, simplify, or be re-created as images.
- **Not all PDF features survive.** Annotations, comments, form fields, embedded files, digital signatures, and document-level metadata are not guaranteed to round-trip.
- **Fonts depend on the machine.** Substituted fonts can change line breaks and page flow.
- **Password-protected PDFs must be unlocked first.** SnapGrid does not remove passwords or bypass permissions/DRM.
- **Very large pages are scaled.** Word supports pages up to 22 inches; larger PDF pages are scaled down proportionally.
- **Snapshot files can be large.** Use a lower `--dpi` (for example 150) for smaller files. The default is 200 DPI.
- **One PDF per command.** The conversion modes accept exactly one input file.

### DOCX → PDF

- **An external PDF engine is required.** Use Microsoft Word on Windows, or LibreOffice on Linux/macOS or as a fallback. SnapGrid does not bundle either application.
- **Fidelity depends on the engine and installed fonts.** Word and LibreOffice can render the same DOCX slightly differently. Macros, embedded objects, form fields, tracked changes, and externally linked content may render differently or not at all.
- **Password-protected and corrupt DOCX files are rejected** before an engine is started.
- **Word automation is Windows-only.** Linux and macOS use LibreOffice.
- **One DOCX per command.** Directory-wide batch conversion is not included.

### Image Grids

- Grids use a fixed A4 page size and a 10 mm default margin.
- Custom paper sizes, bleed, crop marks, ICC color management, and printer-specific imposition are not supported.
- Grid modes accept images, not PDF pages.
- `--dim` limits the image width; height is always adjusted proportionally to preserve the aspect ratio.

### Platform and Licensing

- PDF → DOCX works on Windows, Linux, and macOS through Python libraries.
- DOCX → PDF requires Word (Windows) or LibreOffice (Linux/macOS and Windows fallback).
- PyMuPDF, which SnapGrid uses for PDF rendering, is available under AGPL-3.0 or a commercial license. If you redistribute SnapGrid as a binary or network service, review PyMuPDF's license terms. `pdf2docx` is MIT-licensed, `fpdf2` is LGPL-licensed, and Microsoft Word/LibreOffice have their own licenses.
- This section is a practical summary, not legal advice.

## Getting Started

### 1. Clone the Repository

```bash
git clone https://github.com/RananJ/SnapGrid.git
cd SnapGrid
```

### 2. Environment Setup

It is recommended to use a Python virtual environment to avoid dependency conflicts:

```bash
python -m venv .venv
source .venv/bin/activate  # On Windows: .venv\Scripts\activate
```

### 3. Install Dependencies

```bash
pip install -r requirements.txt
```

DOCX-to-PDF conversion also needs one of these external applications:

- **Microsoft Word** on Windows (recommended for the best fidelity), or
- **LibreOffice** on Linux/macOS or as a Windows fallback. Make sure `soffice` is on `PATH`, or set the `SNAPGRID_SOFFICE` environment variable to the executable path.

PDF-to-DOCX conversion is fully self-contained and only uses the Python dependencies.

## Usage

The tool operates via a Command Line Interface (CLI) with four primary modes.

### 1. Generate Image PDF Grid (`--mode pdf`)

Organize multiple images into a structured PDF document.

```bash
python SnapGrid.py --mode pdf --input img1.png img2.png --grid 2x2 --output my_grid.pdf
```

- `--grid`: Specify columns x rows (default: `1x1`).
- `--dim`: Set maximum image width in millimeters (default: `100.0`).

### 2. Generate Image Word Grid (`--mode word`)

Organize multiple images into a structured Word document (`.docx`).

```bash
python SnapGrid.py --mode word --input img1.png img2.png --grid 2x2 --output my_grid.docx
```

### 3. PDF to Word Conversion (`--mode pdf2docx`)

Convert a PDF document to a Word file. By default the output is written next to the input file with the `.docx` extension.

```bash
python SnapGrid.py --mode pdf2docx --input document.pdf
```

Force a specific engine when the automatic choice is not what you need:

```bash
# Editable reconstruction for a text-based PDF
python SnapGrid.py --mode pdf2docx --input document.pdf --engine layout

# Page images for a scan (no OCR, but exact visual fidelity)
python SnapGrid.py --mode pdf2docx --input scan.pdf --engine snapshot --dpi 300
```

Options:

- `--engine auto|layout|snapshot`: Conversion strategy (default: `auto`).
- `--dpi 72-600`: Snapshot resolution (default: `200`). Lower values create smaller files; higher values are better for print and archival scans.
- `--output`: Output path. Defaults to the input filename with `.docx`.

Text-based PDFs are converted with `pdf2docx`, which preserves editable text, tables, and images. Scans and image-only PDFs are rendered page by page. Snapshot pages keep the source page size and orientation, so A4 and Letter documents, as well as mixed portrait/landscape pages, do not overflow or get resized to the wrong paper size.

**Note:** SnapGrid does not perform OCR. If a PDF has no text layer, the resulting DOCX contains page images, not editable text. Use an OCR tool first if you need editable text from a scan.

Password-protected PDFs must be unlocked before conversion. Corrupt files and unsupported inputs are rejected with a clear error instead of leaving a partial output file.

### 4. Word to PDF Conversion (`--mode docx2pdf`)

Convert a Word document back to PDF. By default the output is written next to the input file with the `.pdf` extension.

```bash
python SnapGrid.py --mode docx2pdf --input document.docx
```

The conversion is offline and uses Microsoft Word on Windows (through COM automation) or LibreOffice elsewhere. If no compatible engine is installed, the command explains what to install. The generated PDF is validated before it replaces the destination file, so a failed conversion never leaves a broken PDF behind.

## Technical Overview

- **Print Optimization**: Uses A4 standard dimensions (210x297mm) with a default 10mm safety margin suitable for most home and professional printers.
- **PDF Engine Selection**: The conversion engine counts pages with meaningful text. If at least half of the pages contain text, it uses `pdf2docx` layout reconstruction; otherwise it uses page snapshots. If reconstruction raises an error or produces an invalid document, the converter automatically falls back to snapshots.
- **Snapshot Fidelity**: Each source page is rendered at the requested DPI as a JPEG and anchored to a Word page of the exact source dimensions. Per-page sections handle mixed page sizes and orientations, and zero margins plus page-anchored images prevent the classic "image spills onto an extra blank page" problem.
- **Word Compatibility**: Snapshot images use page-anchored drawings that Word and LibreOffice both render correctly. The generated DOCX is reopened with `python-docx` to verify that it is valid and contains content.
- **Word to PDF**: On Windows, SnapGrid drives Word directly through COM, opening a temporary copy of the document so files downloaded from the internet do not get stuck in Protected View. Word alerts are disabled and the Word process is always closed. If Word fails, LibreOffice is tried. On Linux/macOS, LibreOffice is used directly with an isolated temporary profile.
- **Atomic Outputs**: Conversions write to a temporary file in the destination directory, validate the result, and only then replace the final path.

## Project Structure

- `SnapGrid.py`: Main entry point and CLI handler. Contains the logic for grid generation.
- `conversion_engine.py`: Logic for PDF and Word conversions, including engine selection, snapshots, and output validation.
- `requirements.txt`: List of required Python packages (`Pillow`, `fpdf2`, `PyMuPDF`, `pdf2docx`, `python-docx`, and `pywin32` on Windows).
- `tests/`: Unit tests for conversion behavior, page geometry, fallback logic, and output naming.
- `SKILL.md`: Instructions for using SnapGrid as an AI agent skill.
- `LICENSE`: Project licensing information.

## Testing

Run the test suite with:

```bash
python -m unittest discover -s tests -v
```

Set `SNAPGRID_TEST_WORD=1` to also run the Microsoft Word integration test on Windows.

## Troubleshooting

- **"PDF is password-protected"**: Remove the PDF password with your PDF viewer or an appropriate tool, then retry.
- **"No PDF conversion engine is available"**: Install Microsoft Word (Windows) or LibreOffice (Linux/macOS), then retry. For LibreOffice, ensure `soffice` is on `PATH` or set `SNAPGRID_SOFFICE` to its full path.
- **The DOCX from a scan is not editable**: This is expected. SnapGrid preserves the scanned page as an image and does not perform OCR.
- **The DOCX is very large**: Lower the snapshot resolution, for example `--dpi 150`. The default is 200 DPI.
- **The reconstructed DOCX has shifted layout or missing details**: This can happen with complex PDFs. Rerun with `--engine snapshot` to preserve the exact page appearance, even though the result is not editable.
- **The output file is open in another application**: Close it and retry. SnapGrid replaces the destination only after a successful conversion, but Windows will not let it overwrite a file that another program has locked.
- **Word is open and conversion fails**: Close any open Word windows or documents and retry. SnapGrid always attempts to quit the Word instance it creates.

## License

This project is licensed under the [MIT License](LICENSE).
