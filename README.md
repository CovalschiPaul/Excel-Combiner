# Excel Combiner

Merge the first worksheet of multiple XLSX files into one workbook using a template's column order. Includes a desktop window and command-line mode.

```sh
python -m pip install -r requirements.txt
python excel_combiner_gui.py
```

Python 3.10+; Windows Python includes Tkinter. Linux GUI users may need their system's `python3-tk` package.

## Batch mode

```sh
python excel_combiner_gui.py --input-dir inputs --template template.xlsx --output combined.xlsx
python -m unittest discover -s tests -v
```

Use `--overwrite` only to replace an existing output. `--log path/to/run.log` sets the log location (its parent folder must exist).

## Data rules

- Headers match ignoring case, repeated whitespace and surrounding whitespace; output follows the template's headers/order.
- Missing, extra, blank or duplicate headers cause a clear error. Any rejected input aborts the whole export; an existing output remains unchanged.
- The template, chosen output and Excel lock files are excluded from folder discovery. Only immediate-folder XLSX files are processed.
- Text identifiers such as `00123` remain text. Numeric cells remain numeric: zeros already lost in Excel, or shown only through a number format, cannot be recovered.
- Formula cells are exported as literal formula text, not recalculated. This is a value/text merger, not a workbook-formatting or formula-preservation tool.
- Original files are untouched. Styles, charts, merged cells and additional worksheets are not copied. Duplicate data rows are intentionally retained.
- Export is prepared in a temporary file before finalization. Creation without overwrite uses a hard link and requires a filesystem supporting hard links (such as NTFS); an unsupported target fails without replacing an existing file.
- Closing the GUI waits for the active operation to finish. No cancellation is currently provided.

## Validation

Tests cover identifier preservation, formula-text safety, header reordering, rejected/corrupt inputs, overwrite protection, repeated runs and a 10,000-row batch. Automated tests run on Linux and Windows. Interactive desktop acceptance testing is still required.
