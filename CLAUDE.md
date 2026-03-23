# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Overview

A Python script that extracts tabular data from PDF receipts and exports the results to an Excel spreadsheet.

## Running the script

```bash
python index.py
```

Place PDF files in the `./pdfs/` directory before running. Output is written to `output.xlsx`.

## Dependencies

- `pdfplumber` — PDF parsing and table extraction
- `pandas` — DataFrame manipulation
- `openpyxl` — Excel export engine

Install with:
```bash
pip install pdfplumber pandas openpyxl
```

## Key configuration

The column names in `index.py` are placeholders — adjust them to match the actual headers in your PDFs:

```python
df = pd.DataFrame(records, columns=["col1", "col2", "col3"])
```

The script skips the first row of each extracted table (assumed to be a header row). If PDFs have no header row, remove `[1:]` from `table[1:]`.
