"""Validated value-only XLSX merging, independent of the desktop UI."""
from pathlib import Path
import os
import tempfile
from openpyxl import load_workbook, Workbook
from openpyxl.cell import WriteOnlyCell


def key(value):
    return ' '.join(str(value or '').split()).casefold()


def read_rows(path):
    book = load_workbook(path, read_only=True, data_only=False)
    try:
        sheet = book.worksheets[0]
        rows = sheet.iter_rows(values_only=True)
        header = next(rows, ())
        # Ignore trailing empty columns caused by spreadsheet formatting.
        header = list(header)
        while header and header[-1] is None:
            header.pop()
        names = [key(v) for v in header]
        if not names or any(not n for n in names) or len(set(names)) != len(names):
            raise ValueError('Headers must be nonempty and unique (ignoring case/spacing).')
        values = []
        for number, row in enumerate(rows, 2):
            if not any(v is not None for v in row):
                continue
            if any(v is not None for v in row[len(header):]):
                raise ValueError(f'Row {number} contains data beyond the header.')
            values.append(list(row[:len(header)]))
        return header, names, values
    finally:
        book.close()


def combine(input_dir, template, output, overwrite=False, progress=None):
    folder, template, output = (Path(p).expanduser().resolve() for p in (input_dir, template, output))
    if not folder.is_dir():
        raise ValueError('Choose an existing input folder.')
    if output == template:
        raise ValueError('Output cannot replace the template.')
    if output.suffix.lower() != '.xlsx':
        raise ValueError('Output must end in .xlsx.')
    if output.exists() and not overwrite:
        raise FileExistsError('Output already exists; choose another filename.')
    headers, expected, _ = read_rows(template)
    files = sorted(p for p in folder.iterdir() if p.is_file() and p.suffix.lower() == '.xlsx'
                   and not p.name.startswith(('~$', '.combiner-')) and p.resolve() not in (template, output))
    if not files:
        raise ValueError('No input XLSX files remain after excluding template/output/temporary files.')
    merged, errors = [], []
    for index, path in enumerate(files, 1):
        try:
            _, names, rows = read_rows(path)
            missing, extra = set(expected)-set(names), set(names)-set(expected)
            if missing or extra:
                raise ValueError(f'Header mismatch. Missing: {sorted(missing)}; unexpected: {sorted(extra)}')
            order = [names.index(n) for n in expected]
            merged.extend([[row[i] for i in order] for row in rows])
        except Exception as exc:
            errors.append(f'{path.name}: {exc}')
        if progress:
            progress(index, len(files), path.name)
    if errors:
        raise ValueError('No output written. Fix these files and retry:\n'+'\n'.join(errors))
    if not merged:
        raise ValueError('The input files contain no data rows.')
    if len(merged) > 1_048_575:
        raise ValueError('Combined rows exceed the Excel limit; split the batch.')
    output.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp = tempfile.mkstemp(prefix='.combiner-', suffix='.xlsx', dir=output.parent)
    os.close(fd)
    try:
        book = Workbook(write_only=True)
        sheet = book.create_sheet('Combined')
        sheet.freeze_panes = 'A2'
        for row in [headers, *merged]:
            cells = []
            for value in row:
                if isinstance(value, str) and len(value) > 32767:
                    raise ValueError('A cell exceeds the Excel text limit.')
                cell = WriteOnlyCell(sheet, value=value)
                if isinstance(value, str):
                    cell.data_type = 's'
                cells.append(cell)
            sheet.append(cells)
        book.save(tmp)
        book.close()
        if overwrite:
            os.replace(tmp, output)
        else:
            os.link(tmp, output)
            os.unlink(tmp)
    finally:
        if os.path.exists(tmp):
            os.unlink(tmp)
    return {'output': str(output), 'files': len(files), 'rows': len(merged)}
