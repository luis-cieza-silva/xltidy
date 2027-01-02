from datetime import date

import xlsxwriter

PLACES = ["Amazonas", "Ancash", "Cusco", "Lima", "Piura", "Puno", "Tacna", "Ucayali"]
HEADER = ["Department", "Sales", "Cost"]
BY_NAME = """
import pandas as pd


def transform(path):
    df = pd.read_excel(path, sheet_name="Data")
    df = df[["Department", "Sales"]]
    return df.groupby("Department", as_index=False).sum()
"""
BY_PLACE = """
import pandas as pd


def transform(path):
    df = pd.read_excel(path)
    return pd.DataFrame({"place": df.iloc[:, 0], "sales": df.iloc[:, 1]})
"""

ONLY_NUMBERS = """
import pandas as pd


def transform(path):
    df = pd.read_excel(path, header=None)
    df = df[df[1].map(lambda value: isinstance(value, (int, float)))]
    return pd.DataFrame({"place": df[0], "sales": df[1].astype(float)})
"""


def make_rows(header=HEADER, places=PLACES, more=0):
    rows = [
        [place, *((n + 2) * 10**c + more for c in range(1, len(header)))]
        for n, place in enumerate(places)
    ]
    return [header, *rows]


def write(path, rows, sheet="Data"):
    with xlsxwriter.Workbook(path) as book:
        dates = book.add_format({"num_format": "yyyy-mm-dd"})
        page = book.add_worksheet(sheet)
        for r, row in enumerate(rows):
            for c, value in enumerate(row):
                if isinstance(value, date):
                    page.write_datetime(r, c, value, dates)
                elif value is not None:
                    page.write(r, c, value)


def move_sales(rows):
    return [[row[0], "Region" if not n else n, *row[1:]] for n, row in enumerate(rows)]


def save_as_text(rows, *places, how=str):
    rows = [list(row) for row in rows]
    for row, column in places:
        rows[row][column] = how(rows[row][column])
    return rows
