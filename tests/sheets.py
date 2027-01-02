from driftmend.book import Cell, CellType, Sheet


def make_sheet(rows, name="Data", **options):
    sheet = Sheet(name, 1, **options)
    for row, values in enumerate(rows, start=1):
        for column, value in enumerate(values, start=1):
            if value is not None:
                kind = CellType.TEXT if isinstance(value, str) else CellType.NUMBER
                sheet.cells[row, column] = Cell(row, column, value, kind)
    return sheet
