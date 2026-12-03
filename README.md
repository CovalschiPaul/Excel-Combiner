# Excel Combiner

A small Python desktop and command-line utility for combining multiple \`.xlsx\` workbooks into one output workbook using a template's column order.

The project has two interfaces:

- **Desktop / CLI application** — the Python implementation in this repository. It reads a folder of source workbooks, validates them against a template and writes the combined workbook.
- **Browser companion** — [Excel Combiner V2](https://github.com/CovalschiPaul/Excel-Combiner-V2-Concept-UX), a browser-based implementation of the same template-mapping workflow. It accepts manually selected files because browsers do not provide unrestricted access to local folders.

## Desktop application

### Requirements

- Python 3.10 or newer
- Windows: Tkinter is included with the standard Python installer. On Linux, install the system \`python3-tk\` package if it is missing.

### Install and launch

\`\`\`bash
python -m pip install -r requirements.txt
python excel_combiner_gui.py
\`\`\`

The desktop workflow asks for:

1. **Input folder** — source \`.xlsx\` files. Only files directly inside this folder are included; subfolders are not scanned.
2. **Template XLSX** — the first worksheet's first row defines the output headers and their order. The template is not included in the merge, even if it is inside the input folder.
3. **Output XLSX** — the destination workbook.

The GUI includes separate folder/file pickers, overwrite confirmation, progress feedback, a run log, and clear validation errors. The current operation cannot be cancelled; closing the window waits for it to finish.

### Command-line mode

\`\`\`bash
python excel_combiner_gui.py --input-dir ./inputs --template ./template.xlsx --output ./combined.xlsx
\`\`\`

To replace an existing output, add \`--overwrite\`:

\`\`\`bash
python excel_combiner_gui.py --input-dir ./inputs --template ./template.xlsx --output ./combined.xlsx --overwrite
\`\`\`

Use \`--log path/to/run.log\` to choose a log file. The log's parent directory must already exist.

## Data handling rules

- Only \`.xlsx\` files are supported. Only the **first worksheet** of each workbook is read.
- Headers match after trimming outer whitespace, collapsing repeated whitespace and ignoring case. Output columns follow the template's original header order.
- Blank headers, duplicate headers, missing columns, unexpected columns, or data beyond the declared headers reject the batch. If any input is rejected, no new output is finalized.
- Completely empty rows are skipped. Duplicate data rows are intentionally retained.
- Text identifiers such as \`00123\` remain text. Numeric cells remain numeric. Leading zeros already lost because a value was stored as a number cannot be recovered from display formatting.
- Formula expressions are written as literal text. Formulas are not recalculated, and workbook styles, charts, merged cells, and additional worksheets are not copied.
- Source workbooks are never modified. The destination is prepared in a temporary workbook and finalized atomically. Existing output is protected unless overwrite is explicitly enabled.
- Data is streamed to the output workbook after a validation pass, avoiding the previous approach of holding every merged row in memory. The Excel worksheet data-row limit is enforced.

## Tests

\`\`\`bash
python -m unittest discover -s tests -v
\`\`\`

GitHub Actions runs the unit suite on Windows and Ubuntu with Python 3.10 and 3.13. The tests cover header mapping, text/formula safety, empty/corrupt/mismatched inputs, output protection, first-sheet-only behavior, progress reporting and a 10,000-row batch. Interactive desktop testing is still recommended on a real Windows machine.

## Scope

This tool is a value-only workbook merger, not a full-fidelity Excel workbook copier. It is intended for structured tabular exports where a template defines the output column layout.
