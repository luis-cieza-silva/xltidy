# Benchmark

Compares the result of a recipe with one that is known to be right. It runs from a copy of this repository and is not installed with xltidy.

## Save the expected result

```
uv run python -m benchmark save report.xlsx --recipe right.py --to expected.json --figures gdp.value
```

`--figures` names the column with the figures, one for each table that you want to compare. The type does not tell which one it is, because years and codes are numbers too. The recipe must pass `xltidy check`, and a person must review its tables: a mistake here would be rewarded later.

If the unit is only in the name of the column, such as `value_usd`, add it with `--unit "gdp=US$"`. Without it, a result with no unit loses no points.

## Score a recipe

```
uv run python -m benchmark score report.xlsx --recipe other.py --expected expected.json
```

The recipes run on your computer without isolation. Add `--docker` to run one that you do not trust.

## How it compares

Each expected figure is found by the cell it cites, so names of columns, order and how the tables are split do not matter. Its number and its labels, such as the region, the year and the unit, must be the expected ones. The score is the percentage of expected figures with everything right.

| Outcome | Meaning |
|---|---|
| Right | The number and every label are the expected ones |
| To review by a person | A label is written in another way, is not in its usual column, or may be only in the name of a table or column. It does not count as right |
| Without a label | A label is not in the row |
| With a wrong label | The row has another value, such as another region |
| Divided or multiplied | The number is right in another unit, such as thousands |
| With another number | The number is different |
| Not in the result | No row cites the cell |

A date is the same as its year and month in two columns. Each figure counts once, with its worst problem. If there are figures to review, the output also says how high the score can be.

These do not change the score, so read them too:

- **Labels in columns with another name.** Names are not compared, so two columns with their names exchanged in the whole table, such as the first and the last month, are only seen here.
- **Numbers that are not expected**, such as totals mixed with the figures.
- **Figures in more than one row.** If one of the rows is wrong, the figure is wrong.
- **The result of `xltidy check`.** A recipe can have every figure right and fail, for example because it does not say what it left out.
- **Extra labels.** A column that is not in the expected result is not compared.
