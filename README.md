# xltidy

Turns hard-to-read Excel files into tidy tables, and checks every figure against the file.

- `inspect` shows what an Excel file contains and warns about what could lead to wrong data.
- `compare` says which files of a recurring report changed their form, and what changed.
- `check` compares the tables with the file and says what is missing or does not match.
- `convert` saves the tables as CSV or Excel files.

The tables come from a recipe: a Python file that says how to read one kind of Excel file. Write it as you prefer, by hand or [with an AI agent](#use-it-with-an-ai-agent).

**Status:** early development.

## Inspect a file

```
xltidy inspect report.xlsx
```

Shows the sheets of an `.xlsx` or `.xls` file, the first and last rows of one of them placed as in Excel, and warnings about anything that could lead to wrong data, such as hidden rows, text with the color of its background, or numbers that Excel shows divided by 1,000.

If a sheet has a print area, `inspect` takes those rows from its columns and says how much content is outside: auxiliary calculations, notes, or data, such as newer years, if nobody updated the area. If there is content right next to it, `inspect` says in which columns the table may continue. Use `--range` to see them, because only the first cells of each row are shown. The area is only a hint: the recipe still has to use or discard everything. Recipes can read it with `sheet.print_areas`.

To see only how many sheets it has, all the cells of a sheet, or some of them:

```
xltidy inspect report.xlsx --list-sheets
xltidy inspect report.xlsx --sheet "Table 1"
xltidy inspect report.xlsx --sheet "Table 1" --range A1:F40
```

`--sheet` takes a name or a position, counting hidden sheets: `1` or `sheet1` is the first, and `-1` or `sheet-1` is the last. If a sheet has a name such as `2005`, the name wins.

It shows up to 1,000 cells, or fewer if they are long, and says how to see the rest; use `--limit` to change it. If the file cannot be read, the exit code is not zero.

Reports often repeat a table in many sheets, such as one for each year. `inspect` says which sheets have the same layout, and this shows only what changes between them:

```
xltidy inspect report.xlsx --differences
xltidy inspect report.xlsx --differences --sheet "Table 2"
```

It shows the titles, units, labels, periods, formats and hidden or merged cells that are not the same. Of the figures, it only says in which ranges they change. What it does not mention is the same in both sheets, and if something does not fit, it says it and how to see it. Two sheets have the same layout if up to about a quarter of the content changes, without counting the figures, and each cell is compared with the one in the same place: if a sheet has one more row in the middle, everything below counts as a change.

xltidy reads `.xlsx` and `.xls` files. If a file is an `.xlsm`, `.xlsb` or `.ods`, or has a password, the error says so and how to get a copy that it can read. It looks at the content, so a wrong extension does not matter.

## Compare many files

A report that comes out every month or every year sometimes changes: a new column moves the others, a name is not the same, or the unit is another one. A script or a formula that worked then fails, or takes other figures without an error.

```
xltidy compare reports/
xltidy compare 2023.xlsx 2024.xlsx
```

Give it versions of the same report, as you download them, before cleaning them. It does not need a recipe, and it does not compare a file with its clean table.

It puts the files in order, compares each one with the one before, and says which are read in the same way:

```
3 files compared: 2 different forms
In the order of their dates, each one with the file before.

  Form 1: sales_2022.xlsx, sales_2023.xlsx
  Form 2: sales_2024.xlsx

What changed in sales_2024.xlsx (before: sales_2023.xlsx)
  Sheet "Sales"
    New: 2 columns
      D:E  "Central": Units, Amount
    Moved: 4 columns
      D:G is now F:I, 2 columns to the right: from "South › Units" to "East › Amount"
    Careful if you read by letter: 4 letters now have other data
      D:E was "South", and now it is "Central"
      F:G was "East", and now it is "South"
```

- **Changes:** columns that are new, gone, moved or have another name, the unit, the sheets, the type of file, and the row where the header or the data starts.
- **Not changes:** other figures, dates, notes and rows. A table with the last five years, each time others, has the same form.
- **Not compared:** a file that cannot be read appears with the reason. If a sheet has no header, or another table below with its own header, it says so.

Columns are found by their names, with all the lines of the header, and not by their letters. The order comes from the dates in the names or the titles of the files; if one has none, it is the order of the names.

The exit code is 0 if all the files have the same form, 1 if something changed, and 2 if a file could not be compared. Use `--json` to get every column in a program.

## Output for people and for AI agents

By default, every command prints a view for people: it shortens texts, rounds long numbers and leaves out details. An AI agent should add `--ai` to any command:

```
xltidy inspect report.xlsx --ai
xltidy check report.xlsx --recipe recipe.py --ai
```

It prints exact values in plain text, with the format of each cell. If a row has many numbers together, `inspect` shows only the first and the last one and says how many there are, because the recipe copies them and `check` compares each one with the file. Add `--all-numbers` to see them all. The summary of `inspect` has a size limit, so it fits in the context of the agent, and shows only what changes in the sheets with the same layout as another one. For programs, `inspect` also has `--json`.

## Use it with an AI agent

Give your agent the Excel file and [AGENT_GUIDE.md](AGENT_GUIDE.md), and ask it to follow the guide. It explains how to inspect the file, write a recipe, check it and fix it, and when to stop and ask you. It works with any agent that can read files and run commands. Review its doubts and some figures: `check` cannot tell if a figure is under the wrong label.

## Recipes

A recipe is a Python file with one function that turns one kind of Excel file into tables. For a sheet like this:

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
            Discard(sheet.name, f"A{header.row}", "header"),
            Discard(sheet.name, f"A{total.row}:C{total.row}", "total"),
            Discard(sheet.name, f"A{source.row}", "source"),
        ],
        totals=totals,
    )
```

Every value says which cell it came from, so it can be checked against the file. Searches fail if the text is missing or appears more than once, and they skip hidden content unless the recipe asks for it.

### Names

The recipe chooses the names of the tables, which become the sheets of the saved file, and of their columns:

- **In the language of the file:** `exportaciones` if it is in Spanish, because its readers know those words.
- **About the content**, taken from the title: not `table1` or `data`.
- **Short and simple:** lowercase letters without accents, numbers and `_`, such as `public_sector`. They also work in databases and code. xltidy warns about names that do not follow this, and still saves them.
- **Stable:** without the year or the name of the file, so the next edition of a report gives the same table.

If a text ends with a mark, such as `2024 (e)` or `April P/`, the recipe should put it in its own column, because it often says that the figure is estimated or preliminary. If a row uses that text and loses the mark, `check` says that some figures or labels may be wrong.

If a unit applies to the whole column, add it to the name, such as `value_usd`.

Some files save 1,234,567 dollars and show 1,235 under a title that says "thousands of US$". Give the number that the file saves, with its own unit: `value_usd`, not `value_thousands_usd`. `check` fails if a table has the saved number and still says "thousands", in its unit or in the name of the column, because the figure would be wrong by 1,000 times. It also fails if a table has the number divided, and its unit does not say "thousands". If that unit is right, or the table does not say it, it only warns. If it does not recognize the unit, it asks you to check it. For percentages, both 25 and 0.25 are accepted, and only 0.25 gives a warning.

Other files save 1,235 under the same title, and Excel does not divide anything. Then the figure is in thousands because the file says so, and nothing can prove that it is not. Keep the unit as it is, `value_thousands_usd`: `check` fails if the table takes "dollars" from "thousands of dollars".

In both cases, the table has to say the unit. `check` looks for it in the row of the figure, the headings between the rows, the header, the title and the notes below, and says that some figures or labels may be wrong if the table lost it.

### Hidden content

Reports often hide earlier periods of the same table, only to print less. They also hide auxiliary calculations, copies and old figures. xltidy cannot know which one it is, so the recipe has to decide. `xltidy inspect` says where the hidden content is, how many cells it has, and if it is similar to the visible table next to it. That is only a hint: look at the cells with `--range`.

- **Include it** if it continues the visible table, such as earlier years. Use `book.with_hidden()` instead of `book`: it gives the same workbook with its hidden content.
- **Discard it** with a reason if it is an auxiliary calculation, a copy or a draft.
- **Ask** whoever needs the tables if it is not clear.

If the recipe does neither, the check fails. If it discards hidden numbers that are next to similar ones of a table, the check passes, but it says that some figures may be missing or wrong. When a table has rows that use hidden cells, xltidy adds a column `hidden_in_excel` with true or false, so you can filter them. To have its name in another language, use `Table(name, rows, hidden_column="oculto_en_excel")`.

The preview of macOS (Quick Look, the space bar in Finder) shows true and false cells as empty. The values are in the file: open it in Excel to see them.

If only part of a merged range is hidden, Excel still shows its value, so it does not count as hidden.

Text with the color of its background, such as white on white, does not count as hidden either, because a conditional format or a table style can make it visible. `inspect` warns about it and marks it, and `check` warns if a table uses it. They do the same with a value that its number format hides, such as `;;;`, or rounds to nothing, such as 0.2 with `#,###`. A color that is only similar gives no warning. Zeros that Excel shows as empty cells, because of their format or an option of the sheet, have their own warning in `inspect`, because they may be missing data.

### Damaged characters

Some files have letters damaged by an old conversion, such as `CA¥A` instead of `CAÑA`. `check` rejects any change in a text, unless the recipe declares it:

```
fix = Correction("¥", "Ñ")
Value(fix.apply(cell.text), cell)
Result(tables, discarded, totals, corrections=[fix])
```

`check` then accepts only that change, and warns with the original and the corrected text. The summary sheet lists the corrections. The damaged characters cannot have digits, spaces or the letters A to Z, and nothing changes next to a number. Read the warning: xltidy cannot tell if a correction is right. Two corrections cannot have the same damaged characters, so a file where `?` stands for several letters is not supported yet.

### Run a recipe

To run it and save the tables:

```
xltidy convert report.xlsx --recipe recipe.py
```

This creates `report_tidy.xlsx` next to the original file. To only test the recipe, without saving anything, use `xltidy check` with the same options.

The recipe runs on your computer, in a separate process that does not receive your environment variables and stops after 2 minutes. This is not isolation: a recipe can do anything you can do. Before running it, xltidy warns about code that recipes do not usually need, such as `import os` or `open`. The warning does not stop the recipe and can miss things, so the decision is yours.

If the file or the recipe comes from someone you do not know, run it isolated in [Docker](https://docs.docker.com/get-started/get-docker/):

```
xltidy convert report.xlsx --recipe recipe.py --docker
```

The container has no network, cannot see your folders, and has limits on time, memory (2 GB) and processes. The first time, xltidy builds a Docker image, which downloads Python and takes longer.

Then, with both `convert` and `check`, xltidy reads the file again, outside the recipe, and compares each value with the cells it cites:

- **Accepted:** text to number or date, joined line breaks and cells, part of a text (`2026A` into `2026` and `A`), and the number format of the cell.
- **Rejected:** figures that are not in the file, such as sums, rounded numbers, filled gaps, or `n.d.` as zero.
- **Warned:** numbers and dates that can be read in two ways, codes that lose zeros, numbers that Excel shows in another unit, and numbers that may stand for missing data.

Some files have a number such as `-999999.999` where a figure is missing. `inspect` and `check` warn about negative numbers made only of nines, from `-99`, that appear more than once in the file, and about their sums. The recipe can leave them empty with `Value(None, cell)`, and `check` says how many there are. Any other number that is left empty fails. A total with one of them in its place is not compared, and `check` says how many there are. A sum of one of them with real figures, or one written as text, is not detected.

It also looks for content that the recipe left out. Every cell with content must be in a table or discarded with a reason:

- **Left out:** if a row, a note or a whole sheet is missing, it fails and lists the ranges, such as `'Table 1', A12:F14`.
- **Discarded:** it shows how many numbers of the file are in the tables, how many are totals, and how many were discarded for each reason, with their cells. All of them add up. Read the reasons, which are in quotes: the recipe writes them, and xltidy does not judge if they are right.
- **Discarded data:** if the recipe discards more figures of a sheet than it puts in the tables, xltidy says that some figures may be missing. If the tables have no figures at all, it fails. It does not count totals, zeros or numbers that stand for missing data. A single column, such as the pages of an index, only gives this warning if the tables have no figures.
- **Hidden:** hidden sheets, rows and columns follow the same rule. It also warns if the tables use them.

Finally, it adds up the parts of each total that the recipe declares and compares them with the file:

- **Failed:** the parts do not add up. It shows the total, the sum and the difference, and never corrects the figures. If rounding explains the difference, it says which tolerance to use.
- **Warned:** some parts have no number, such as `n.d.`, so the total cannot be verified; the recipe accepted a difference that rounding cannot explain, with the largest ones first; or the recipe declares no totals.
- **Missing figures:** a total only adds up with a number that no table has, such as a month that the recipe discards as a copy. xltidy also looks for the totals that the recipe does not declare. This is a warning, and it says that some figures or labels may be wrong.
- **Totals in a table:** a row is the sum of other rows of its table, such as a region in the column of the cities. Its figure is right, but adding up the column counts it twice, so xltidy says the same. If the recipe declares that total, it is only a note.

A figure can be right and have a wrong label, or none. `check` says that some figures or labels may be wrong if:

- **Periods:** the columns of a table are periods, such as `sales_january` and `sales_february`, and the recipe discards their headers. Use one row for each period instead: then `check` compares the period with the file.
- **Drafts:** a label is a number that Excel hides, and the others of its column are texts or years.
- **Figures as labels:** two columns of a table take the same numbers of the file, so one of them does not have what its name says.
- **Joined sheets:** a table joins several sheets, and what their titles say, such as the measure or the unit, changes and is in no row. For example, one is in soles and the other in dollars.
- **Lost units:** the file says that the figures are in thousands, or in another scale, and the table does not. If Excel divides the numbers, the table has to say the unit without the scale.
- **Lost groups:** the rows are the parts of a total, such as the cities of a region, and no column says of which one. xltidy knows it from the indent of the names, or because they are in the next column.
- **Repeated labels:** several rows have the same labels and other figures, and the file has a text that tells them apart: a header, such as the year, another label of the row, its group or the name of the sheet. xltidy shows two of those rows and the cells with the text.

If anything fails, nothing is saved and the exit code is not zero. If nothing fails but it ends with `Some figures or labels may be wrong`, the tables have accepted differences, numbers that may stand for missing data, figures of the file that may be missing, or labels like those. Read those warnings before using the tables.

**Known limits:** a value can cite the right cell under the wrong label, such as the figure of another region, and xltidy does not detect it, unless it makes a total fail. If a table loses a text that is the same for all its rows, such as its date, a percentage or a unit without "thousands" or another scale, xltidy does not detect it either. It does not detect a lost scale if only some columns of the table say it, or if another table of the sheet is between the unit and the headers of this one. If the rows repeat their labels, and only a number tells them apart, such as the code of a product, or a text after the figures, xltidy says nothing. xltidy finds undeclared totals only if they are next to their parts, in the same row or column. If a total is a row of a table, its figures must also be large enough, or in enough rows, to know that the sum is not by chance, and a total that differs from the sum by rounding is not detected.

### Saved files

The `.xlsx` file has one sheet per table, with the name of the table. Excel accepts up to 31 characters, so `check` fails if a name is longer. With `--format csv` it can be. The last sheet, "Generated with xltidy", says where the tables come from, what was checked, the warnings and what was discarded.

| Option | What it does |
|---|---|
| `--no-summary` | Leaves out the last sheet |
| `--format csv` | Saves one CSV file per table, such as `report_population.csv`, without a summary |
| `--overwrite` | Replaces files that already exist. Without it, xltidy stops |

xltidy never changes or cuts a value to make it fit. If Excel cannot hold a table, such as one with more than 1,048,575 rows or with dates before 1900, it stops and suggests CSV. Text that starts with `=` is saved as text in `.xlsx`, but Excel may read it as a formula if you open the CSV file.

> **Security warning:** a recipe is code that runs on your computer. If an AI model wrote it after reading your file, a crafted file could have tried to manipulate the model. By default, recipes run without isolation. `--docker` reduces the risk and does not remove it. Small local models may be easier to manipulate. Review a recipe before trusting it.

## Benchmark

`check` cannot tell if a figure is under the wrong label. The programs in [benchmark](benchmark/README.md) compare the result of a recipe with one that a person reviewed, to measure how well an AI writes recipes. They are for the development of xltidy and are not installed with it.

## License

[MIT](LICENSE).

## Español

Convierte archivos Excel difíciles de leer en tablas tidy y compara cada cifra con el archivo.

- `inspect` muestra qué contiene un Excel y avisa sobre lo que podría llevar a datos incorrectos.
- `compare` dice qué archivos de un reporte periódico cambiaron de forma y qué cambió.
- `check` compara las tablas con el archivo y dice qué falta o qué no coincide.
- `convert` guarda las tablas en archivos CSV o Excel.

Las tablas salen de una receta: un archivo de Python que dice cómo leer un tipo de Excel. Escríbela como prefieras, a mano o [con un agente de IA](#usarlo-con-un-agente-de-ia).

**Estado:** desarrollo inicial.

### Inspeccionar un archivo

```
xltidy inspect reporte.xlsx
xltidy inspect reporte.xlsx --sheet "Cuadro 1" --range A1:F40
```

El primer comando resume un `.xlsx` o `.xls`: las hojas, las primeras y últimas filas de una de ellas y avisos sobre lo que podría llevar a datos incorrectos, como filas ocultas, texto del color de su fondo o cifras que Excel muestra divididas entre mil. El segundo muestra las celdas de una hoja o un rango. La hoja se elige por nombre o por posición: `1` o `sheet1` es la primera y `-1` o `sheet-1`, la última. Con `--list-sheets` solo se ve cuántas hojas hay y cuáles son.

Los reportes suelen repetir una tabla en muchas hojas, como una por año. `inspect` dice qué hojas tienen la misma estructura, y con `--differences` muestra solo lo que cambia entre ellas: títulos, unidades, etiquetas, periodos, formatos y celdas ocultas o combinadas. De las cifras, solo dice en qué rangos cambian. Lo que no menciona es igual en las dos hojas.

xltidy lee archivos `.xlsx` y `.xls`. Si el archivo es `.xlsm`, `.xlsb` u `.ods`, o tiene contraseña, el error lo dice y explica cómo obtener una copia que sí pueda leer. Mira el contenido, así que no importa si la extensión está mal.

Todos los comandos muestran por defecto una vista para personas, que acorta textos y redondea números largos. Un agente de IA debe agregar `--ai`, que muestra los valores exactos en texto simple, con el formato de cada celda. Si una fila tiene muchos números seguidos, `inspect` muestra solo el primero y el último y dice cuántos hay, porque la receta los copia y `check` compara cada uno con el archivo. Con `--all-numbers` se ven todos. `inspect` también tiene `--json`, para programas.

Si una hoja tiene un área de impresión, `inspect` toma esas filas de sus columnas y dice cuánto contenido queda fuera: cálculos auxiliares, notas o datos, como los años más recientes, si nadie actualizó el área. Si hay contenido justo al lado, `inspect` avisa en qué columnas puede continuar la tabla. Para verlas usa `--range`, porque solo se muestran las primeras celdas de cada fila. El área es solo una pista: la receta igual debe usar o descartar todo. Las recetas pueden leerla con `sheet.print_areas`.

### Comparar muchos archivos

```
xltidy compare reportes/
xltidy compare 2023.xlsx 2024.xlsx
```

Dale versiones del mismo reporte, tal como las descargas, antes de limpiarlas. No necesita una receta, y no compara un archivo con su tabla limpia.

Un reporte que sale cada mes o cada año a veces cambia: una columna nueva mueve a las demás, un nombre ya no es el mismo o la unidad es otra. `compare` ordena los archivos, compara cada uno con el anterior y dice cuáles se leen de la misma manera, cuáles no y qué cambió, con la letra de cada columna antes y ahora. También avisa qué letras tienen ahora otro dato, porque quien lee por letra tomaría otras cifras sin ver ningún error.

- **Son cambios:** columnas nuevas, quitadas, movidas o con otro nombre, la unidad, las hojas, el tipo de archivo y la fila donde empiezan el encabezado o los datos.
- **No son cambios:** otras cifras, fechas, notas y filas.
- **Sin comparar:** un archivo que no se puede leer aparece con el motivo. Si una hoja no tiene encabezado, o tiene otra tabla debajo con su propio encabezado, lo dice.

El código de salida es 0 si todos tienen la misma forma, 1 si algo cambió y 2 si algún archivo no se pudo comparar. Con `--json`, un programa recibe el detalle de cada columna.

### Usarlo con un agente de IA

Dale a tu agente el Excel y [AGENT_GUIDE.md](AGENT_GUIDE.md), y pídele que siga la guía, que está en inglés. Explica cómo inspeccionar el archivo, escribir una receta, comprobarla y corregirla, y cuándo detenerse a preguntarte. Sirve para cualquier agente que pueda leer archivos y ejecutar comandos. Revisa sus dudas y algunas cifras: `check` no puede saber si una cifra está bajo la etiqueta equivocada.

### Recetas

Una receta es un archivo de Python con una función que convierte un tipo de Excel en tablas. Cada valor dice de qué celda salió, para poder compararlo con el archivo. Hay un ejemplo en la sección [Recipes](#recipes).

Si un texto termina con una marca, como `2024 (e)` o `Abril P/`, la receta debe ponerla en su propia columna, porque suele decir que la cifra es estimada o preliminar. Si una fila usa ese texto y pierde la marca, `check` avisa que puede haber cifras equivocadas.

La receta elige los nombres de las tablas, que son las hojas del archivo guardado, y de sus columnas. Deben estar en el idioma del archivo, describir el contenido y no llevar el año: `exportaciones`, no `tabla1` ni `exportaciones_2024`. Usa minúsculas sin tildes ni ñ (`anio`), números y `_`. xltidy avisa si un nombre no cumple esto último, pero lo guarda igual.

Algunos archivos guardan 1,234,567 dólares y muestran 1,235 bajo un título que dice "miles de US$". La receta debe entregar el número que guarda el archivo, con su propia unidad: `valor_usd`, no `valor_miles_usd`. `check` falla si una tabla tiene el número guardado y todavía dice "miles", en su unidad o en el nombre de la columna, porque la cifra estaría mal por mil veces. También falla si una tabla tiene el número dividido y su unidad no dice "miles". Si esa unidad está bien, o la tabla no la dice, solo avisa. Si no reconoce la unidad, pide revisarla. En los porcentajes se aceptan 25 y 0.25, y solo 0.25 da un aviso.

Otros archivos guardan 1,235 bajo el mismo título, y Excel no divide nada. Entonces la cifra está en miles porque el archivo lo dice, y nada puede probar que no sea así. Deja la unidad como está, `valor_miles_usd`: `check` falla si la tabla toma "dólares" de "miles de dólares".

En los dos casos, la tabla tiene que decir la unidad. `check` la busca en la fila de la cifra, los subtítulos entre las filas, el encabezado, el título y las notas de abajo, y avisa que puede haber cifras o etiquetas equivocadas si la tabla la perdió.

Los reportes suelen ocultar años anteriores de la misma tabla, pero también cálculos auxiliares y copias. xltidy no puede saber cuál es el caso, así que la receta debe decidir. `xltidy inspect` dice dónde está lo oculto, cuántas celdas tiene y si se parece a la tabla visible de al lado. Si continúa la tabla visible, la receta lo incluye con `book.with_hidden()`. Si no, lo descarta con un motivo. Si no hace ninguna de las dos cosas, la comprobación falla. Si descarta números ocultos que están junto a otros parecidos de una tabla, `check` pasa, pero avisa que puede haber cifras faltantes o equivocadas. Cuando una tabla tiene filas que usan celdas ocultas, xltidy agrega una columna con verdadero o falso para poder filtrarlas. Se llama `hidden_in_excel`, y la receta puede cambiarle el nombre: `Table(nombre, filas, hidden_column="oculto_en_excel")`. La vista previa de macOS (la barra espaciadora en Finder) muestra vacías las celdas de verdadero y falso, pero los valores están en el archivo: ábrelo en Excel para verlos.

El texto del color de su fondo, como blanco sobre blanco, no cuenta como oculto, porque un formato condicional o un estilo de tabla puede hacerlo visible. `inspect` avisa y lo marca, y `check` avisa si una tabla lo usa. Hacen lo mismo con un valor que su formato de número oculta, como `;;;`, o que redondea hasta no mostrar nada, como 0.2 con `#,###`. Si los colores solo se parecen, no hay aviso. Los ceros que Excel muestra como celdas vacías, por su formato o por una opción de la hoja, tienen su propio aviso en `inspect`, porque podrían ser datos que faltan.

Para ejecutar una receta y guardar las tablas:

```
xltidy convert reporte.xlsx --recipe receta.py
```

Esto crea `reporte_tidy.xlsx` junto al archivo original. Para solo probar la receta, sin guardar nada, usa `xltidy check` con las mismas opciones.

La receta se ejecuta en tu computadora sin aislamiento, así que puede hacer lo mismo que tú. Antes de ejecutarla, xltidy avisa si contiene código que una receta no suele necesitar. El aviso no la detiene y puede no detectar todo: la decisión es tuya.

Si el archivo o la receta vienen de alguien que no conoces, agrega `--docker`. Así se ejecuta en un contenedor sin red y sin acceso a tus carpetas. La primera vez construye una imagen de Docker y tarda más.

Después, tanto con `convert` como con `check`, xltidy vuelve a leer el archivo por su cuenta y compara cada valor con las celdas que cita. Rechaza cifras que no están en el archivo, como sumas, redondeos o un `n.d.` convertido en cero, y avisa cuando algo es ambiguo.

Algunos archivos ponen un número como `-999999.999` donde falta una cifra. `inspect` y `check` avisan de los números negativos hechos solo de nueves, desde `-99`, que aparecen más de una vez en el archivo, y de sus sumas. La receta puede dejarlos vacíos con `Value(None, celda)`, y `check` dice cuántos son. Cualquier otro número que quede vacío falla. Un total que tiene uno de ellos en su lugar no se compara, y `check` dice cuántos son. No detectan una suma que los mezcla con cifras reales, ni los que están escritos como texto.

También busca contenido que la receta dejó fuera. Cada celda con contenido debe estar en una tabla o descartada con un motivo. Si falta una fila, una nota o una hoja, falla y dice qué rangos son. Muestra cuántos números del archivo están en las tablas, cuántos son totales y cuántos se descartaron por cada motivo, con sus celdas. Las cuentas cuadran. Lee los motivos, que están entre comillas: los escribe la receta, y xltidy no juzga si son correctos. Si la receta descarta más cifras de una hoja de las que pone en las tablas, avisa que pueden faltar datos; si las tablas no tienen ninguna cifra, falla.

Por último, suma las partes de cada total que declara la receta y compara el resultado con el archivo. Si no cuadra, falla y muestra la diferencia, pero nunca corrige las cifras. Si a una parte le falta el número, como `n.d.`, avisa que no se puede verificar. También avisa si la receta no declara totales. Además, busca por su cuenta los totales del archivo, y avisa que puede haber cifras o etiquetas equivocadas si uno solo cuadra con un número que no está en ninguna tabla, como un mes que la receta descartó como copia, o si la receta no declaró ninguno.

Una cifra puede estar bien y tener una etiqueta equivocada, o ninguna. `check` avisa que puede haber cifras o etiquetas equivocadas si:

- **Periodos:** las columnas de una tabla son periodos, como `ventas_enero` y `ventas_febrero`, y la receta descarta sus encabezados. Es mejor una fila por periodo: así `check` compara el periodo con el archivo.
- **Borradores:** una etiqueta es un número oculto y las demás de su columna son textos o años.
- **Cifras como etiquetas:** dos columnas de una tabla toman los mismos números del archivo, así que una de ellas no tiene lo que dice su nombre.
- **Hojas unidas:** una tabla une varias hojas, y lo que cambia en sus títulos, como la medida o la unidad, no está en ninguna fila. Por ejemplo, una está en soles y la otra en dólares.
- **Unidades perdidas:** el archivo dice que las cifras están en miles, o en otra escala, y la tabla no. Si Excel divide los números, la tabla tiene que decir la unidad sin la escala.
- **Grupos perdidos:** las filas son las partes de un total, como las ciudades de una región, y ninguna columna dice de cuál. xltidy lo sabe por la sangría de los nombres, o porque están en la columna siguiente.
- **Etiquetas repetidas:** varias filas tienen las mismas etiquetas y cifras distintas, y el archivo tiene un texto que las distingue: un encabezado, como el año, otra etiqueta de la fila, su grupo o el nombre de la hoja. xltidy muestra dos de esas filas y las celdas con el texto.

No detecta si una tabla pierde un texto que es igual en todas sus filas, como su fecha, un porcentaje o una unidad sin "miles" ni otra escala. Tampoco detecta una escala perdida si solo algunas columnas de la tabla la dicen, o si otra tabla de la hoja está entre la unidad y los encabezados de esta. Si las filas repiten sus etiquetas y solo las distingue un número, como el código de un producto, o un texto que está después de las cifras, tampoco avisa.

Si algo falla, no se guarda nada. Si nada falla pero al final dice `Some figures or labels may be wrong`, las tablas tienen diferencias aceptadas, números que pueden significar que falta el dato, cifras del archivo que pueden faltar, o etiquetas como esas: lee esos avisos antes de usarlas.

El `.xlsx` tiene una hoja por tabla y, al final, la hoja "Generated with xltidy", que dice de dónde salieron las tablas, qué se comprobó, los avisos y lo descartado. Para quitarla, usa `--no-summary`. Con `--format csv` se guarda un CSV por tabla, sin resumen. Si el archivo ya existe, xltidy se detiene, salvo que uses `--overwrite`. Si una tabla no cabe en Excel, tampoco la recorta: se detiene y sugiere CSV.

Algunos archivos tienen letras dañadas por una conversión antigua, como `CA¥A` en lugar de `CAÑA`. La receta puede declarar la corrección con `Correction("¥", "Ñ")`, como se ve en [Damaged characters](#damaged-characters). `check` acepta solo ese cambio y avisa con el texto original y el corregido. Los caracteres dañados no pueden tener cifras, espacios ni letras de la A a la Z, y nada cambia junto a un número. Lee el aviso: xltidy no puede saber si una corrección es correcta. Todavía no sirven si un mismo símbolo, como `?`, reemplaza a varias letras distintas.

**Límites conocidos:** xltidy no detecta un valor correcto puesto bajo la etiqueta equivocada, como la cifra de otra región, salvo que haga fallar un total. xltidy encuentra los totales no declarados solo si están junto a sus partes, en la misma fila o columna.

> **Aviso de seguridad:** una receta es código que se ejecuta en tu computadora. Si la escribió un modelo de IA después de leer tu archivo, un archivo malicioso pudo intentar manipularlo. Por defecto se ejecutan sin aislamiento; `--docker` reduce el riesgo, pero no lo elimina. Revisa una receta antes de confiar en ella.

### Benchmark

`check` no puede saber si una cifra está bajo la etiqueta equivocada. Los programas de [benchmark](benchmark/README.md) comparan el resultado de una receta con otro que revisó una persona, para medir qué tan bien escribe recetas una IA. Sirven para desarrollar xltidy y no se instalan con él.

### Licencia

[MIT](LICENSE).
