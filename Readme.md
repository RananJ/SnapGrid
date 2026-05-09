# PrintReady

PrintReady is a command-line utility designed for automated image grid generation and high-fidelity document conversion. It streamlines the process of preparing images for print and facilitates intelligent transitions between PDF and Word formats.

## Core Features

- **Automated Grid Layouts**: Arrange multiple images into customizable grid structures (e.g., 2x2, 2x3) with precise control over margins and scaling.
- **Smart Aspect Ratio Scaling**: Automatically scales images to fit grid cells while maintaining original proportions and centering content.
- **Intelligent PDF to DOCX Conversion**: Employs a dual-engine approach:
  - **Heavy Reconstruction**: Best for text-based PDFs to maintain editable layouts.
  - **High-Speed Snapshot**: Optimized for image-heavy or grid-based PDFs to ensure visual parity.
- **Bidirectional Conversion**: Seamlessly convert documents between `.pdf` and `.docx` formats.

## Getting Started

### 1. Clone the Repository
```bash
git clone https://github.com/RananJ/SnapGrid.git
cd SnapGrid
```

### 2. Environment Setup
It is recommended to use a virtual environment:
```bash
python -m venv .venv
source .venv/bin/activate  # On Windows: .venv\Scripts\activate
```

### 3. Install Dependencies
```bash
pip install -r requirements.txt
```

## Usage

The tool operates via a Command Line Interface (CLI) with three primary modes.

### 1. Generate Image PDF Grid
Organize multiple images into a structured PDF document.
```bash
python PrintReady.py --mode pdf --input img1.png img2.png --grid 2x2 --output my_grid.pdf
```
- `--grid`: Specify columns x rows (default: 1x1).
- `--dim`: Set maximum image width in mm (default: 100).

### 2. PDF to Word Conversion
Convert a PDF document to an editable Word file using the intelligent engine switch.
```bash
python PrintReady.py --mode pdf2docx --input document.pdf --output document.docx
```

### 3. Word to PDF Conversion
Convert a Word document back to PDF format.
```bash
python PrintReady.py --mode docx2pdf --input document.docx --output document.pdf
```

## Technical Overview

- **Print Optimization**: Uses A4 standard dimensions (210x297mm) with a default 10mm safety margin suitable for most home and professional printers.
- **Engine Logic**: The conversion engine analyzes the PDF structure. If text content is detected, it performs a layout reconstruction; otherwise, it captures high-resolution (300 DPI) snapshots to preserve the visual integrity of image-only documents.

## Project Structure

- `PrintReady.py`: Main entry point and CLI handler.
- `conversion_engine.py`: Logic for intelligent PDF/Word conversions.
- `requirements.txt`: List of Python dependencies.
- `LICENSE`: Project licensing information.

## License

This project is licensed under the [MIT License](LICENSE).
