"""Compare worksheet cells in two Excel workbooks."""
from contextlib import ExitStack
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile


def worksheet_cells(sheet, formula_types):
    cells = {}
    for row in sheet.iter_rows():
        for cell in row:
            if cell.value is None:
                continue
            value = cell.value
            # Array and data-table formulas are objects in openpyxl.
            if isinstance(value, formula_types):
                value = (type(value).__name__, tuple(sorted(vars(value).items())))
            cells[cell.row, cell.column] = (cell.data_type, type(value), value)
    return cells


def describe(cell):
    if cell is None:
        return "(blank)"
    kind, _, value = cell
    if kind == "f":
        return f"formula {value!r}"
    if kind == "e":
        return f"error {value!r}"
    return repr(value)


def compare_workbooks(before_path, after_path):
    try:
        from openpyxl import load_workbook
        from openpyxl.utils import get_column_letter
        from openpyxl.utils.exceptions import InvalidFileException
        from openpyxl.worksheet.formula import ArrayFormula, DataTableFormula
    except ImportError as error:
        raise ValueError('XLSX support requires python3 -m pip install "openpyxl>=3.1,<4"') from error

    try:
        with ExitStack() as stack:
            before, after = [
                load_xlsx(stack, load_workbook, path) for path in (before_path, after_path)
            ]
            old_sheets = {sheet.title: sheet for sheet in before.worksheets}
            new_sheets = {sheet.title: sheet for sheet in after.worksheets}
            changes = 0
            for name in sorted(old_sheets.keys() | new_sheets.keys()):
                if name not in old_sheets:
                    print(f"SHEET ADDED    {name!r}")
                    changes += 1
                    continue
                if name not in new_sheets:
                    print(f"SHEET REMOVED  {name!r}")
                    changes += 1
                    continue
                formula_types = (ArrayFormula, DataTableFormula)
                old_cells = worksheet_cells(old_sheets[name], formula_types)
                new_cells = worksheet_cells(new_sheets[name], formula_types)
                for row, column in sorted(old_cells.keys() | new_cells.keys()):
                    key = (row, column)
                    old, new = old_cells.get(key), new_cells.get(key)
                    if old != new:
                        address = f"{get_column_letter(column)}{row}"
                        print(f"CELL CHANGED   {name!r}!{address}: {describe(old)} -> {describe(new)}")
                        changes += 1
    except (BadZipFile, InvalidFileException, KeyError, ParseError, TypeError) as error:
        raise ValueError(f"invalid XLSX workbook: {error}") from error
    print(f"{changes} workbook changes" if changes else "No workbook changes")
    return 0


def load_xlsx(stack, load_workbook, path):
    workbook = load_workbook(path, read_only=True, data_only=False)
    stack.callback(workbook.close)
    # Some spreadsheet writers save inaccurate worksheet dimensions.
    for sheet in workbook.worksheets:
        sheet.reset_dimensions()
    return workbook
