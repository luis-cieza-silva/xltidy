"""Read a report in any of the forms that it has had.

Written by driftmend. The script next to this file needs it, so keep them together.
Each form says where the names are in a new file, and how to give its table with the
names and the places that the script was written for. A file with a form that is not
here is read as pandas does. The rows and the columns are counted from 0.
"""

import os
import re

import pandas as pd

FORMS = []

_TOP = 60
_found = {}


def read_known(io, sheet_name=0, *, header=0, **options):
    found = _find_form(io, sheet_name)
    if found is None:
        return pd.read_excel(io, sheet_name=sheet_name, header=header, **options)
    form, sheet = found
    return _read_as_before(io, sheet, header, options, form)


def _find_form(path, sheet_name):
    if not isinstance(path, str | os.PathLike) or not isinstance(sheet_name, str | int):
        return None
    info = os.stat(path)
    key = os.fspath(path), info.st_mtime_ns, info.st_size, sheet_name
    if key not in _found:
        _found[key] = _look_for_form(path, sheet_name)
    return _found[key]


def _look_for_form(path, sheet_name):
    with pd.ExcelFile(path) as book:
        sheets = list(book.sheet_names)
    if isinstance(sheet_name, int):
        if sheet_name >= len(sheets):
            return None
        sheet_name = sheets[sheet_name]
    for form in FORMS:
        sheet = sheet_name
        if sheet == form["old_sheet"] and sheet not in sheets:
            sheet = form["sheet"]
        if sheet != form["sheet"] or sheet not in sheets:
            continue
        top = pd.read_excel(path, sheet_name=sheet, header=None, nrows=_TOP)
        if _has_names(top, form["names_at"]):
            is_old = sheet == sheet_name and _has_names(top, form["old_names_at"], str)
            return None if is_old else (form, sheet)
    return None


def _hide_year(value):
    return re.sub(r"(19|20)\d\d", "#", str(value))


def _has_names(top, names, read=_hide_year):
    rows, columns = top.shape
    return all(
        row < rows and column < columns and read(top.iat[row, column]) == read(name)
        for row, column, name in names
    )


def _read_as_before(path, sheet, header, options, form):
    more = form["more_rows"]
    names_row = header
    new_names = {old: new for _, new, old in form["renamed"]}
    for key in ("dtype", "converters"):
        if isinstance(options.get(key), dict):
            options[key] = {new_names.get(k, k): v for k, v in options[key].items()}
    skipped = options.get("skiprows") or 0
    if skipped:
        options["skiprows"] = skipped + more
    elif header is not None:
        header += more
    elif options.get("nrows"):
        options["nrows"] += more
    table = pd.read_excel(path, sheet_name=sheet, header=header, **options)
    if header is None:
        first_row = form["first_data_row"]
        if skipped:
            first_row -= options["skiprows"]
        table = _rename_cells(table, form["renamed"], first_row)
        if not skipped:
            table = _move_rows(table, more)
    else:
        table.columns = _rename(list(table.columns), form["renamed"])
    table = _move_columns(table, form["columns"], has_names=header is not None)
    return _write_names(table, form, skipped, names_row)


def _write_names(table, form, skipped, names_row):
    if names_row is not None:
        names, seen = list(table.columns), {}
        for row, column, name in form["names"]:
            if row == names_row + skipped and column < len(names):
                # pandas calls "Sales.1" the second column with the name "Sales".
                times = seen[name] = seen.get(name, -1) + 1
                names[column] = f"{name}.{times}" if times else name
        table.columns = names
        return table
    for row in form["name_rows"]:
        if 0 <= row - skipped < len(table):
            for column in range(table.shape[1]):
                if isinstance(table.iat[row - skipped, column], str):
                    table.iat[row - skipped, column] = None
    for row, column, name in form["names"]:
        if 0 <= row - skipped < len(table) and column < table.shape[1]:
            if table[column].dtype != object:
                table[column] = table[column].astype(object)
            table.iat[row - skipped, column] = name
    return table


def _rename(names, renamed):
    for column, new, old in renamed:
        if column < len(names) and _hide_year(names[column]) == _hide_year(new):
            names[column] = old
    return names


def _rename_cells(table, renamed, first_row):
    for column, new, old in renamed:
        if column < table.shape[1]:
            for row in range(min(first_row, len(table))):
                if _hide_year(table.iat[row, column]) == _hide_year(new):
                    table.iat[row, column] = old
    return table


def _move_rows(table, more):
    if more > 0:
        return table.iloc[more:].reset_index(drop=True)
    if more < 0:
        table.index -= more
        return table.reindex(range(len(table) - more))
    return table


def _move_columns(table, columns, has_names):
    order = [c for c in columns if c is None or c < table.shape[1]]
    order += [c for c in range(table.shape[1]) if c not in order]
    parts = [
        pd.Series(None, table.index, object, f"gone {number}")
        if column is None
        else table.iloc[:, column]
        for number, column in enumerate(order)
    ]
    result = pd.concat(parts, axis=1)
    if not has_names:
        result.columns = range(result.shape[1])
    return result
