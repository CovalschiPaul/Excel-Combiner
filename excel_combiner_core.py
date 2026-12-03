"""Validated, streaming, value-only XLSX merging independent of the UI."""
from pathlib import Path
import os
import tempfile

from openpyxl import Workbook, load_workbook
from openpyxl.cell import WriteOnlyCell

EXCEL_MAX_DATA_ROWS = 1_048_575  # One row is reserved for the output header.
EXCEL_MAX_CELL_TEXT = 32_767


def key(value):
    """Normalize headers without treating valid values such as 0 as blank."""
    return ' '.join(str('' if value is None else value).split()).casefold()


def _open_first_sheet(path):
    book = load_workbook(path, read_only=True, data_only=False)
    if not book.worksheets:
        book.close()
        raise ValueError('Workbook does not contain a worksheet.')
    return book, book.worksheets[0]


def read_header(path):
    """Return the first worksheet's original headers and normalized keys."""
    book, sheet = _open_first_sheet(path)
    try:
        values = list(next(sheet.iter_rows(min_row=1, max_row=1, values_only=True), ()))
        while values and values[-1] is None:
            values.pop()
        names = [key(value) for value in values]
        if not names or any(not name for name in names) or len(set(names)) != len(names):
            raise ValueError('Headers must be nonempty and unique (ignoring case/spacing).')
        return values, names
    finally:
        book.close()


def iter_data_rows(path, header_width):
    """Yield nonempty rows from the first sheet; reject data beyond its header."""
    book, sheet = _open_first_sheet(path)
    try:
        for number, row in enumerate(sheet.iter_rows(min_row=2, values_only=True), 2):
            if not any(value is not None for value in row):
                continue
            if any(value is not None for value in row[header_width:]):
                raise ValueError(f'Row {number} contains data beyond the header.')
            yield list(row[:header_width])
    finally:
        book.close()


def _write_row(sheet, row):
    cells = []
    for value in row:
        if isinstance(value, str) and len(value) > EXCEL_MAX_CELL_TEXT:
            raise ValueError('A cell exceeds the Excel text limit (32,767 characters).')
        cell = WriteOnlyCell(sheet, value=value)
        # Formula-looking source text must remain literal text in the output.
        if isinstance(value, str):
            cell.data_type = 's'
        cells.append(cell)
    sheet.append(cells)


def combine(input_dir, template, output, overwrite=False, progress=None):
    """Merge input workbooks in template column order, writing atomically.

    All source files are validated before an output workbook is created. Data is
    then streamed to a temporary workbook so large batches do not accumulate in
    memory. Only the first worksheet's values are exported; styles and formulas
    are not preserved (formula expressions are written as literal text).
    """
    folder, template, output = (Path(p).expanduser().resolve() for p in (input_dir, template, output))
    if not folder.is_dir():
        raise ValueError('Choose an existing input folder.')
    if not template.is_file():
        raise ValueError('Choose an existing template XLSX file.')
    if output == template:
        raise ValueError('Output cannot replace the template.')
    if output.suffix.lower() != '.xlsx':
        raise ValueError('Output must end in .xlsx.')
    if output.exists() and not overwrite:
        raise FileExistsError('Output already exists; choose another filename.')

    headers, expected = read_header(template)
    files = sorted(
        path for path in folder.iterdir()
        if path.is_file() and path.suffix.lower() == '.xlsx'
        and not path.name.startswith(('~$', '.combiner-'))
        and path.resolve() not in (template, output)
    )
    if not files:
        raise ValueError('No input XLSX files remain after excluding template/output/temporary files.')

    # First pass validates every workbook before writing anything to the target.
    total_rows = 0
    file_orders = []
    errors = []
    for path in files:
        try:
            _, names = read_header(path)
            missing, extra = set(expected) - set(names), set(names) - set(expected)
            if missing or extra:
                raise ValueError(f'Header mismatch. Missing: {sorted(missing)}; unexpected: {sorted(extra)}')
            order = [names.index(name) for name in expected]
            row_count = sum(1 for _ in iter_data_rows(path, len(names)))
            total_rows += row_count
            if total_rows > EXCEL_MAX_DATA_ROWS:
                raise ValueError('Combined rows exceed the Excel limit; split the batch.')
            file_orders.append(order)
        except Exception as exc:
            errors.append(f'{path.name}: {exc}')
    if errors:
        raise ValueError('No output written. Fix these files and retry:\n' + '\n'.join(errors))
    if total_rows == 0:
        raise ValueError('The input files contain no data rows.')

    output.parent.mkdir(parents=True, exist_ok=True)
    fd, temporary = tempfile.mkstemp(prefix='.combiner-', suffix='.xlsx', dir=output.parent)
    os.close(fd)
    try:
        book = Workbook(write_only=True)
        try:
            sheet = book.create_sheet('Combined')
            sheet.freeze_panes = 'A2'
            _write_row(sheet, headers)
            for index, (path, order) in enumerate(zip(files, file_orders), 1):
                # Recheck headers in case a source workbook changed after validation.
                _, current_names = read_header(path)
                if set(current_names) != set(expected) or [current_names.index(name) for name in expected] != order:
                    raise ValueError(f'{path.name}: headers changed after validation; no output was finalized.')
                for row in iter_data_rows(path, len(order)):
                    _write_row(sheet, [row[position] for position in order])
                if progress:
                    progress(index, len(files), path.name)
            book.save(temporary)
        except Exception:
            book.close()
            raise
        if overwrite:
            os.replace(temporary, output)
        else:
            # Atomic create-if-absent: never clobber a file created concurrently.
            os.link(temporary, output)
            os.unlink(temporary)
    finally:
        if os.path.exists(temporary):
            os.unlink(temporary)
    return {'output': str(output), 'files': len(files), 'rows': total_rows}
