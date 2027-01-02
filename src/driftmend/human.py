"""What people see in the terminal."""

import shlex
from collections.abc import Collection, Sequence
from datetime import datetime, time

from openpyxl.utils import get_column_letter, range_boundaries
from rich.cells import cell_len, set_cell_size
from rich.console import Console
from rich.padding import Padding
from rich.table import Table as Grid
from rich.text import Text

from driftmend.book import Book, BookWarning, CellType, CellValue, Visibility
from driftmend.fillers import is_all_nines
from driftmend.inspect_view import (
    SheetGroup,
    find_notes,
    group_sheets,
    pick_example,
)
from driftmend.inspection import describe_cell
from driftmend.notes import Note, Page, Row

_MAX_GROUPS = 12
_LABEL_WIDTH = 14
_ROW_WIDTH = 10
_MAX_CELL_WIDTH = 24
_MIN_CELL_WIDTH = 3
_SYMBOLS = {"…": "..."}


class Screen:
    def __init__(self, console: Console | None = None):
        self._console = console or Console(highlight=False)
        self._shortened_numbers = False

    def show_page(self, page: Page) -> None:
        self._print()
        self._title(_one_line(page.answer), style=page.style)
        for text in page.lines:
            self._show_line(text)
        for part in page.parts:
            self._print()
            if part.title:
                self._title(_one_line(part.title), style=part.style)
            style = "" if part.title else part.style.replace("bold", "")
            before: str | Row = ""
            for text in part.lines:
                if _is_action(text) and isinstance(before, Row):
                    if not _is_action(before) or before.label == "Fix":
                        self._print()
                self._show_line(text, style)
                before = text
            if part.notes:
                self._print()
                self._show_items(part.notes, has_end=False)
        self._print()

    def _show_line(self, text: str | Row, style: str = "") -> None:
        if isinstance(text, Row):
            line = self._text(f"  {text.label + ':':<{_ROW_WIDTH}}", "dim")
            color = "green" if text.label == "Fix" else ""
            line.append(self._text(_make_printable(text.text), color))
            self._console.print(line, soft_wrap=True)
            return
        if not text:
            self._print()
            return
        line = self._text(_one_line(text), style)
        self._console.print(Padding(line, (0, 0, 0, 2), expand=False))

    def show_summary(self, book: Book, path: str) -> None:
        notes = find_notes(book)
        self._show_file(book.name, len(book.sheets))
        self._show_notes(notes)
        self._show_groups(group_sheets(book))
        if example := pick_example(book, notes):
            sheet, cells = example
            name = (
                f' of sheet "{_one_line(sheet.name)}"' if len(book.sheets) > 1 else ""
            )
            self._title(f"Example of the data: first rows{name}")
            hidden = sheet.hidden_rows if sheet.visibility is Visibility.VISIBLE else ()
            self._show_cells([describe_cell(cell) for cell in cells], hidden)
            command = ["drm", "inspect", path, "--sheet", sheet.name]
            self._print("To see all its cells:", style="dim")
            self._print_whole(f"  {_one_line(shlex.join(command))}", style="dim")
            self._print()
        self._note_numbers()

    def show_sheets(self, sheets: dict) -> None:
        self._show_file(sheets["file"], sheets["count"])
        self._title("All the sheets in this file")
        self._show_sheets(sheets["sheets"])

    def show_text(self, text: str) -> None:
        self._print()
        for line in text.split("\n"):
            self._print_whole(_make_printable(line), style="")
        self._print()

    def show_sheet(self, data: dict, book: Book) -> None:
        name = data["sheets"][0]["name"]
        sheet = next(sheet for sheet in book.sheets if sheet.name == name)
        known = {warning.message for warning in book.warnings}
        more = [w["message"] for w in data["warnings"] if w["message"] not in known]
        self._show_file(book.name, len(book.sheets))
        self._show_notes(find_notes(book, sheet, [BookWarning(m) for m in more]))
        where = f", {data['range']}" if data["range"] else ""
        self._title(f'Cells of sheet "{_one_line(name)}"{where}')
        if data["cells"]:
            self._show_cells(data["cells"])
            if hidden := sum("hidden" in cell for cell in data["cells"]):
                text = f"Cells here that Excel hides, shown in gray: {hidden:,}."
                self._print(text, style="yellow")
            invisible = sum(
                "invisible" in cell and "hidden" not in cell for cell in data["cells"]
            )
            if invisible:
                text = "Cells here that look empty in Excel, shown in gray"
                self._print(f"{text}: {invisible:,}.", style="yellow")
        else:
            self._print("  There are none.\n")
        if "omitted" in data:
            self._print(data["omitted"], style="yellow")
        self._note_numbers()

    def _show_file(self, name: str, sheets: int) -> None:
        line = Text(_one_line(name), style="bold")
        line.append(f": {_count(sheets, 'sheet')}", style="dim")
        self._print()
        self._console.print(line)

    def _show_notes(self, notes: Sequence[Note]) -> None:
        if not notes:
            self._print("Nothing to review", style="green")
            self._print("  It does not check if the values are right.", style="dim")
            self._print()
            return
        self._title(f"{_count(len(notes), 'thing')} to review", style="bold yellow")
        self._print()
        self._show_items(notes)

    def _show_items(self, notes: Sequence[Note], has_end: bool = True) -> None:
        width = len(str(len(notes))) + 1
        for number, note in enumerate(notes, start=1):
            lines = [("", note.title, "bold" if not note.is_minor else "")]
            lines += [
                (label, text, "")
                for label, text in (
                    *(
                        ("" if n else "Which", text)
                        for n, text in enumerate(note.which)
                    ),
                    ("Example", note.example),
                    ("Where", note.where),
                    ("Why it matters", note.why),
                    ("What to do", note.to_do),
                )
                if text
            ]
            for index, (label, text, style) in enumerate(lines):
                mark = f"{number}." if index == 0 else ""
                grid = Grid.grid(padding=(0, 2, 0, 0))
                grid.add_column(width=width + 2, justify="right")
                if index:
                    grid.add_column(width=_LABEL_WIDTH)
                grid.add_column(overflow="fold")
                cells = [self._text(mark, "yellow")]
                cells += [self._text(label, "dim")] if index else []
                grid.add_row(*cells, self._text(_one_line(text), style))
                self._console.print(grid)
            if has_end or number < len(notes):
                self._print()

    def _show_groups(self, groups: Sequence[SheetGroup]) -> None:
        self._title("Sheets in this file")
        grid = Grid.grid(padding=(0, 2, 0, 0))
        grid.add_column(max_width=self._console.width // 2, overflow="fold")
        grid.add_column()
        for group in groups[:_MAX_GROUPS]:
            sheet = group.sheets[0]
            count = len(group.sheets)
            note = f"{count:,} sheets with the same layout" if count > 1 else ""
            if sheet.is_chart:
                note = "chart"
            elif not sheet.cells:
                note = "empty"
            elif count == 1:
                note = _count(len(sheet.cells), "cell")
            if sheet.visibility is not Visibility.VISIBLE:
                note += f", {sheet.visibility}"
            label = self._text(f"  {_one_line(group.label)}")
            grid.add_row(label, self._text(note, "dim"))
        self._console.print(grid)
        if (more := len(groups) - _MAX_GROUPS) > 0:
            self._print(f"  … {more:,} more. Use --list-sheets to see all.", "dim")
        self._print()

    def _show_sheets(self, sheets: list[dict]) -> None:
        grid = Grid(box=None, padding=(0, 2, 0, 0), header_style="bold cyan")
        grid.add_column("  #", justify="right")
        grid.add_column("Sheet", overflow="fold")
        grid.add_column("Cells", justify="right")
        grid.add_column("Range")
        grid.add_column("")
        for sheet in sheets:
            notes = []
            if sheet["visibility"] != "visible":
                notes.append(sheet["visibility"])
            if sheet["is_chart"]:
                notes.append("chart")
            elif not sheet["used_range"]:
                notes.append("empty")
            if "hidden_rows" in sheet:
                notes.append("has hidden rows")
            if "hidden_columns" in sheet:
                notes.append("has hidden columns")
            if "same_layout_as" in sheet:
                notes.append(f"same layout as {_one_line(sheet['same_layout_as'])}")
            grid.add_row(
                str(sheet["position"]),
                self._text(_one_line(sheet["name"]), "bold"),
                f"{sheet['cells_with_content']:,}",
                sheet["used_range"] or "",
                self._text(", ".join(notes), "yellow"),
            )
        self._console.print(grid)
        self._print()

    def _show_cells(
        self, cells: Sequence[dict], hidden_rows: Collection[int] = ()
    ) -> None:
        rows: dict[int, dict[int, dict]] = {}
        for cell in cells:
            column, row, _, _ = range_boundaries(cell["cell"])
            rows.setdefault(row, {})[column] = cell
        columns = sorted({column for row in rows.values() for column in row})
        texts = {
            (number, column): self._format_cell(cell)
            for number, row in rows.items()
            for column, cell in row.items()
        }

        widths = {}
        for index, column in enumerate(columns):
            after = columns[index + 1] if index + 1 < len(columns) else None
            sizes = [
                cell_len(texts[number, column])
                for number, row in rows.items()
                if column in row
                and not (row[column]["type"] == CellType.TEXT and after not in row)
            ]
            letters = len(get_column_letter(column))
            widest = max(sizes, default=0)
            widths[column] = max(min(widest, _MAX_CELL_WIDTH), _MIN_CELL_WIDTH, letters)
        side = max(len(str(number)) for number in rows) + 2
        shown, used = [], side
        for column in columns:
            if shown and used + widths[column] + 2 > self._console.width - 1:
                break
            shown.append(column)
            used += widths[column] + 2

        header = Text(" " * side)
        for column in shown:
            name = set_cell_size(get_column_letter(column), widths[column])
            header.append(f"  {name}", style="bold cyan")
        header.rstrip()
        self._print_line(header)
        previous = None
        for number, row in rows.items():
            if previous is not None and number > previous + 1:
                skipped = range(previous + 1, number)
                hidden = sum(row in hidden_rows for row in skipped)
                text = f"{' ' * side}  … {_count(hidden, 'row')} hidden in Excel"
                self._print(text if hidden else "", style="yellow")
            previous = number
            self._print_line(self._place(number, row, shown, widths, side, texts))
        if more := len(columns) - len(shown):
            self._print(
                f"  … {_count(more, 'more column')} on the right. "
                "Make the window wider or use --range.",
                style="dim",
            )
        self._print()

    def _place(self, number, row, shown, widths, side, texts) -> Text:
        line = Text(f"{number:>{side}}", style="dim")
        index = 0
        while index < len(shown):
            column = shown[index]
            cell = row.get(column)
            width = widths[column]
            index += 1
            if cell is None:
                line.append(" " * (width + 2))
                continue
            text = texts[number, column]
            is_text = cell["type"] == CellType.TEXT
            if is_text:
                while index < len(shown) and shown[index] not in row:
                    width += widths[shown[index]] + 2
                    index += 1
                if index == len(shown):
                    width = max(width, self._console.width - 1 - line.cell_len - 2)
            if cell_len(text) > width:
                text = set_cell_size(text, width - 1) + self._symbols("…")[:1]
            space = " " * (width - cell_len(text))
            style = "bold" if cell.get("bold") else ""
            if cell.get("hidden") or cell.get("invisible"):
                style += " dim italic"
            line.append("  ")
            line.append(text + space if is_text else space + text, style=style.strip())
        line.rstrip()
        return line

    def _format_cell(self, cell: dict) -> str:
        if cell["type"] == CellType.NOT_CALCULATED:
            return "(not calculated)"
        text = self._format(cell["value"])
        if cell["type"] == CellType.DATE:
            text = text.removesuffix("T00:00:00").replace("T", " ")
        indent = "  " * cell.get("indent", 0)
        end = "…" if "characters_left_out" in cell else ""
        return self._symbols(indent + text + end)

    def _format(self, value: CellValue) -> str:
        if value is None:
            return ""
        if isinstance(value, bool):
            return str(value).upper()
        if isinstance(value, int):
            return f"{value:,}" if abs(value) >= 10_000 else str(value)
        if isinstance(value, float):
            if is_all_nines(value):
                return f"{value:,}"
            decimals = 2 if abs(value) >= 100 else 4
            text = f"{value:,.{decimals}f}"
            if float(text.replace(",", "")) != value:
                self._shortened_numbers = True
                if value and not float(text.replace(",", "")):
                    return f"{value:.3g}"
            return text.rstrip("0").rstrip(".") if decimals == 4 else text
        if isinstance(value, datetime) and value.time() == time():
            return str(value.date())
        return _one_line(str(value))

    def _note_numbers(self) -> None:
        if self._shortened_numbers:
            self._print(
                "Some numbers are rounded here to be easy to read, not in the file.",
                style="dim",
            )
            self._shortened_numbers = False

    def _title(self, text: str, style: str = "bold") -> None:
        self._print(text, style=style)

    def _print(self, text: str = "", style: str = "") -> None:
        self._console.print(self._text(text, style))

    def _print_whole(self, text: str, style: str) -> None:
        self._console.print(self._text(text, style), soft_wrap=True)

    def _print_line(self, line: Text) -> None:
        self._console.print(line, no_wrap=True, overflow="ellipsis", crop=True)

    def _text(self, text: str, style: str = "") -> Text:
        return Text(self._symbols(text), style=style)

    def _symbols(self, text: str) -> str:
        try:
            text.encode(self._console.encoding)
        except (UnicodeEncodeError, LookupError):
            for symbol, plain in _SYMBOLS.items():
                text = text.replace(symbol, plain)
            return text.encode("ascii", "replace").decode()
        return text


def _one_line(text: str) -> str:
    return _make_printable(" ".join(text.split()))


def _make_printable(text: str) -> str:
    return "".join(c if c.isprintable() else ascii(c)[1:-1] for c in text)


def _count(count: int, name: str) -> str:
    return f"{count:,} {name}" + ("" if count == 1 else "s")


def _is_action(text: str | Row) -> bool:
    return isinstance(text, Row) and text.label not in ("Where", "Error")
