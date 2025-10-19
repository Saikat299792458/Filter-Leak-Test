# Filter-Leak-Test

Filter-Leak-Test is a small utilities project for generating HEPA Filter leakage test certificates and updating tracker workbooks used by the validation team at Incepta Pharmaceuticals Ltd., Bangladesh.

This repository contains Python scripts that read a master input workbook, extract filter/test data, update Excel trackers, and generate Word certificate documents based on a template.

## Contents

- `edoc.py` - Main driver script. Reads raw test data from `Motherbook.xlsx`, maps each row to the correct tracker, updates trackers and generates certificate `.docx` files using `template.docx`.
- `utils.py` - Core helper classes and functions used by `edoc.py`:
	- `editor` class: reads the input workbook (`Motherbook.xlsx`), looks up previous tracker data, prepares document content and writes certificate fields.
	- `uptrack` class: selects and updates tracker Excel files, copies formulas/styles when creating new rows, and saves modified trackers.
- `Motherbook.xlsx` - Expected input workbook used by the scripts. The code expects it to exist in the repository root.
- `template.docx` - Word template used by `edoc.py` to create certificates (expected in repo root).
- `Transparent.png` - Small transparent image used when saving trackers (expected in repo root).
- `Certificates/` - Output directory (created automatically) where generated certificate `.docx` files are saved into subfolders named by date.

### Sandbox/
The `Sandbox/` folder contains helper scripts and experiments used during development (for image manipulation, temporary tests, or utilities). Files you may find useful while exploring or debugging include `image.py`, `reverse_rand.py`, and `test.py`.

### VBA/
The `VBA/` folder contains Microsoft Office macros, Word templates and Visual Basic files related to project automation and reporting. It already contains its own README (`VBA/README.md`) describing the VBA assets — please consult that file for details about the macros, templates and usage notes.

## Requirements

- Python 3.8+ (the code uses f-strings and common libraries compatible with modern Python versions)
- Python packages used (install via pip):
	- python-docx
	- openpyxl
	- python-dateutil

You can install dependencies with:

```powershell
pip install python-docx openpyxl python-dateutil
```

## Usage

1. Place `Motherbook.xlsx`, `template.docx`, and `Transparent.png` in the repository root.
2. Configure tracker paths in the edoc.py file if necessary.

3. Run the main script from the repository root:

```powershell
python edoc.py
```

The script will:
- Read rows from `Motherbook.xlsx`.
- For each filter entry it will choose the correct tracker workbook (based on filter ID prefixes), update the tracker, generate an Issue Number, and create a certificate `.docx` in `Certificates/<date>/`.

## Notes and assumptions

- The scripts expect specific column headers and worksheets in the tracker workbooks. For 2024-style trackers the code searches by header name; for 2025-style trackers it assumes a regular column layout.
- The code makes a timestamped backup copy of each tracker into `Tracker_DB/` before modifying it. Ensure the script has write permissions to write into that folder.
- This project manipulates Excel (openpyxl) and Word (python-docx) files; complex formatting and images are carried over by copying cell styles or inserting a small transparent image to preserve layout.
