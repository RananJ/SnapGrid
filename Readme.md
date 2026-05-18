# SnapGrid

This project started out of pure real-world frustration. I frequently found myself needing to get photo printouts or bundle a specific set of images to send to someone. Every single time, I had to open a heavy photo editing tool just to manually resize and align everything onto a canvas.

Tired of fighting clunky image editors and unpredictable print formats, I built this fun side project to automate the headache away.

How it works now: Zero Manual Editing.Drop a folder of photos into the terminal, and it perfectly snaps them into a clean, uniform grid with exact borders every single time.

Agent-Ready: It can be integrated directly as an AI agent skill so an LLM assistant can orchestrate and execute the layouts for you.

SnapGrid is a command-line utility designed for automated image grid generation and high-fidelity document conversion. It streamlines the process of preparing images for print and facilitates intelligent transitions between PDF and Word formats.

## Core Features

- **Automated Grid Layouts**: Arrange multiple images into customizable grid structures (e.g., 2x2, 2x3) with precise control over margins and scaling. Create grids for both PDF and Word documents.
- **Smart Aspect Ratio Scaling**: Automatically scales images to fit grid cells while maintaining original proportions and centering content.
- **Intelligent PDF to DOCX Conversion**: Employs a dual-engine approach:
  - **Standard Reconstruction**: Best for text-based PDFs to maintain editable layouts.
  - **High-Speed Snapshot Extraction**: Optimized for image-heavy or grid-based PDFs to ensure visual parity without relying on OCR or text extraction.
- **Bidirectional Conversion**: Seamlessly convert documents between `.pdf` and `.docx` formats.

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

Convert a PDF document to an editable Word file using the intelligent engine switch.

```bash
python SnapGrid.py --mode pdf2docx --input document.pdf --output document.docx
```

### 4. Word to PDF Conversion (`--mode docx2pdf`)

Convert a Word document back to a PDF format.

```bash
python SnapGrid.py --mode docx2pdf --input document.docx --output document.pdf
```

## Technical Overview

- **Print Optimization**: Uses A4 standard dimensions (210x297mm) with a default 10mm safety margin suitable for most home and professional printers.
- **Engine Logic**: The conversion engine automatically analyzes the structure of the input PDF. If textual content is detected, it performs a layout reconstruction. Otherwise, it captures high-resolution (300 DPI) snapshots to preserve the visual integrity of image-only documents.

## Project Structure

- `SnapGrid.py`: Main entry point and CLI handler. Contains the logic for grid generation.
- `conversion_engine.py`: Logic for intelligent PDF and Word conversions.
- `requirements.txt`: List of required Python packages (`Pillow`, `fpdf`, `pymupdf`, `pdf2docx`, `docx2pdf`, `python-docx`).
- `LICENSE`: Project licensing information.

## License

This project is licensed under the [MIT License](LICENSE).
