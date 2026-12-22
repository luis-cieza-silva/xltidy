# xltidy

A harness that helps an AI agent turn hard-to-read Excel files into tidy tables. The output is Python code that transforms the file without AI.

**Status:** early development. It can show what an Excel file contains, but it cannot transform it yet.

## Inspect a file

```
xltidy inspect report.xlsx
```

Prints a summary of an `.xlsx` or `.xls` file: its sheets, a sample of the cells with their formatting, and warnings about anything that could lead to wrong data, such as hidden rows or numbers that Excel shows divided by 1,000. The summary has a size limit, so it fits in the context of an AI agent.

To see only how many sheets it has, all the cells of a sheet, or some of them:

```
xltidy inspect report.xlsx --list-sheets
xltidy inspect report.xlsx --sheet "Table 1"
xltidy inspect report.xlsx --sheet "Table 1" --range A1:F40
```

`--sheet` takes a name or a position, counting hidden sheets: `1` or `sheet1` is the first, and `-1` or `sheet-1` is the last. If a sheet has a name such as `2005`, the name wins.

It shows up to 500 cells; use `--limit` to change it. Add `--json` to any of these to get JSON. If the file cannot be read, the exit code is not zero.

## Recipes

A recipe is a Python file with one function that turns one kind of Excel file into tables, without AI. For a sheet like this:

| Region | 2023 | 2024 |
|---|---|---|
| Lima | 10 | 12 |
| Cusco | 5 | 6 |
| Total | 15 | 18 |
| Source: made up | | |

the recipe is:

```python
from xltidy.recipe import Discard, Result, Table, Total, Value


def transform(book):
    sheet = book.find_sheet("Population")
    header = sheet.find("Region")
    total = sheet.find("Total")
    source = sheet.find("Source:", match="start")
    years = [cell for cell in sheet.row(header.row) if cell != header]
    regions = [
        cell
        for cell in sheet.column(header.column)
        if header.row < cell.row < total.row
    ]

    rows = [
        {
            "region": Value(region.text, region),
            "year": Value(int(year.text), year),
            "population": sheet.value(region.row, year.column),
        }
        for region in regions
        for year in years
    ]
    totals = [
        Total(
            sheet.cell(total.row, year.column),
            [sheet.cell(region.row, year.column) for region in regions],
        )
        for year in years
    ]
    return Result(
        tables=[Table("population", rows)],
        discarded=[
            Discard(sheet.name, f"A{total.row}:C{total.row}", "total"),
            Discard(sheet.name, f"A{source.row}", "source"),
        ],
        totals=totals,
    )
```

Every value says which cell it came from, so it can be checked against the file. Searches fail if the text is missing or appears more than once, and they skip hidden content.

To run it:

```
xltidy check report.xlsx --recipe recipe.py
```

The recipe runs on your computer, in a separate process that does not receive your environment variables and stops after 2 minutes. This is not isolation: a recipe can do anything you can do. Before running it, xltidy warns about code that recipes do not usually need, such as `import os` or `open`. The warning does not stop the recipe and can miss things, so the decision is yours.

If the file or the recipe comes from someone you do not know, run it isolated in [Docker](https://docs.docker.com/get-started/get-docker/):

```
xltidy check report.xlsx --recipe recipe.py --docker
```

The container has no network, cannot see your folders, and has limits on time, memory (2 GB) and processes. The first time, xltidy builds a Docker image, which downloads Python and takes longer.

Then `check` reads the file again, outside the recipe, and compares each value with the cells it cites:

- **Accepted:** text to number or date, joined line breaks and cells, part of a text (`2026A` into `2026` and `A`), and the number format of the cell.
- **Rejected:** figures that are not in the file, such as sums, rounded numbers, filled gaps, or `n.d.` as zero.
- **Warned:** numbers and dates that can be read in two ways, codes that lose zeros, and numbers that Excel shows in another unit.

If any value fails, the exit code is not zero.

**Known limits:** a value can cite the right cell under the wrong label, such as the figure of another region, and `check` does not detect it. It does not tell you yet if the recipe left rows out.

> **Security warning:** xltidy runs code written by an AI model that has read your file. A crafted file could try to manipulate the model. By default, recipes run without isolation. `--docker` reduces the risk and does not remove it. Small local models may be easier to manipulate. Review a recipe before trusting it.

## Español

Harness que ayuda a un agente de IA a convertir Excel difíciles en tablas tidy. El resultado es código Python que transforma el archivo sin IA.

**Estado:** desarrollo inicial. Ya muestra qué contiene un Excel, pero todavía no lo transforma.

### Inspeccionar un archivo

```
xltidy inspect reporte.xlsx
xltidy inspect reporte.xlsx --sheet "Cuadro 1" --range A1:F40
```

El primer comando resume un `.xlsx` o `.xls`: hojas, una muestra de las celdas y avisos sobre lo que podría llevar a datos incorrectos, como filas ocultas o cifras que Excel muestra divididas entre mil. El segundo muestra las celdas de una hoja o un rango. La hoja se elige por nombre o por posición: `1` o `sheet1` es la primera y `-1` o `sheet-1`, la última. Con `--list-sheets` solo se ve cuántas hojas hay y cuáles son. Agrega `--json` para obtener JSON.

### Recetas

Una receta es un archivo de Python con una función que convierte un tipo de Excel en tablas, sin IA. Cada valor dice de qué celda salió, para poder compararlo con el archivo. Hay un ejemplo en la sección [Recipes](#recipes).

Para ejecutar una receta, usa `xltidy check report.xlsx --recipe recipe.py`. La receta se ejecuta en tu computadora sin aislamiento, así que puede hacer lo mismo que tú. Antes de ejecutarla, xltidy avisa si contiene código que una receta no suele necesitar. El aviso no la detiene y puede no detectar todo: la decisión es tuya.

Si el archivo o la receta vienen de alguien que no conoces, agrega `--docker`. Así se ejecuta en un contenedor sin red y sin acceso a tus carpetas. La primera vez construye una imagen de Docker y tarda más.

Después, `check` vuelve a leer el archivo por su cuenta y compara cada valor con las celdas que cita. Rechaza cifras que no están en el archivo, como sumas, redondeos o un `n.d.` convertido en cero, y avisa cuando algo es ambiguo.

**Límites conocidos:** `check` no detecta un valor correcto puesto bajo la etiqueta equivocada, como la cifra de otra región. Todavía no avisa si la receta dejó filas fuera.

> **Aviso de seguridad:** las recetas son código escrito por un modelo de IA que leyó tu archivo. Por defecto se ejecutan sin aislamiento; `--docker` reduce el riesgo, pero no lo elimina. Revisa una receta antes de confiar en ella.

> **Aviso de seguridad:** xltidy ejecuta código escrito por un modelo de IA que leyó tu archivo. Un archivo preparado podría intentar manipular al modelo. Las recetas corren dentro de Docker para limitar el daño, pero eso reduce el riesgo y no lo elimina. Los modelos locales pequeños pueden ser más fáciles de manipular. Revisa una receta antes de confiar en ella.
