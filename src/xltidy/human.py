"""What people see in the terminal.

It leaves out details to be easy to read. AI agents get everything, in plain text or
JSON, from `Checked.render` and `inspection`.
"""

import shlex
from collections.abc import Sequence
from datetime import datetime, time

from openpyxl.utils import get_column_letter, range_boundaries
from rich.cells import cell_len, set_cell_size
from rich.console import Console
from rich.padding import Padding
from rich.table import Table as Grid
from rich.text import Text

from xltidy._shared import HIDDEN_WARNING
from xltidy.accounting import Accounting
from xltidy.book import CellType, CellValue
from xltidy.checks import Checked
from xltidy.compare_view import Line
from xltidy.coverage_check import NUMBERS_WARNING
from xltidy.fillers import is_all_nines
from xltidy.hidden import HiddenBlock
from xltidy.report import Finding
from xltidy.result import Table

_PREVIEW_ROWS = 5
_PREVIEW_COLUMNS = 8
_PREVIEW_WIDTH = 30
_MIN_PREVIEW_WIDTH = 10
_MAX_TABLES = 5
_MAX_SHEETS = 40
_MAX_REASONS = 8
_MAX_HIDDEN = 8
_MAX_OUTSIDE = 3
_MAX_TEXT_REASONS = 4
_MAX_RANGES = 3
_MAX_REASON = 60
_NOTE_EXAMPLES = 1
_DOUBTFUL_EXAMPLES = 3
_MAX_CELL_WIDTH = 24
_MIN_CELL_WIDTH = 3
# Not every terminal can show these.
_SYMBOLS = {"✓": "OK", "✗": "X", "…": "...", "·": "-"}


class Screen:
    """Prints to the terminal, with colors only if it has them."""

    def __init__(self, console: Console | None = None):
        self._console = console or Console(highlight=False)
        self._shortened_numbers = False

    # compare

    def show_lines(self, lines: Sequence[Line]) -> None:
        self._print()
        for line in lines:
            text = self._text(line.text, line.style)
            self._console.print(Padding(text, (0, 0, 0, 2 * line.level)))
        self._print()

    # check and convert

    def show_checked(self, checked: Checked) -> None:
        """Show the result first, then what to review, and the details at the end."""
        report = checked.report
        doubts = {m: f for m, f in report.warnings.items() if f.is_doubtful}
        # The section of the numbers says more about the discarded ones.
        notes = {
            message: finding
            for message, finding in report.warnings.items()
            if not finding.is_doubtful and message != NUMBERS_WARNING
        }
        self._print()
        if report.failures:
            count = _count(len(report.failures), "problem")
            self.show_end(False, f"Do not use these tables: {count} to correct.")
        elif doubts:
            count = _count(len(doubts), "warning")
            text = "Some figures or labels may be wrong: "
            text += f"review {count} before using them."
            self.show_end(True, text, has_doubts=True)
        else:
            self.show_end(True, checked.summary)
        self._print()
        if report.failures:
            self._title("What is wrong", style="bold red")
            self._show_findings(report.failures, "✗", "red", None)
        if doubts:
            self._title("Please review", style="bold yellow")
            self._show_findings(doubts, "!", "yellow", _DOUBTFUL_EXAMPLES)

        self._show_numbers(checked.accounting)
        self._title("Tables")
        for table in checked.result.tables[:_MAX_TABLES]:
            self._show_table(table)
        if len(checked.result.tables) > _MAX_TABLES:
            more = _count(len(checked.result.tables) - _MAX_TABLES, "more table")
            self._print(f"  … {more}\n", style="dim")

        if notes:
            self._title("Good to know")
            self._show_findings(notes, "·", "dim", _NOTE_EXAMPLES)

        self._title("Checks")
        grid = Grid.grid(padding=(0, 2))
        for name, outcome in report.checks.items():
            status, _, detail = outcome.partition(": ")
            mark, style = {
                "Passed": ("✓", "green"),
                "Failed": ("✗", "red"),
            }.get(status, ("!", "yellow"))
            text = detail if status == "Passed" else outcome
            grid.add_row(self._text(f"  {mark}", style), name, self._text(text, "dim"))
        self._console.print(grid)
        self._print()
        self._note_numbers()

    def show_end(self, passed: bool, message: str, *, has_doubts: bool = False) -> None:
        mark, style = ("✓", "bold green") if passed else ("✗", "bold red")
        if passed and has_doubts:
            mark, style = "!", "bold yellow"
        self._print_whole(f"{mark} {message}", style=style)

    def _show_table(self, table: Table) -> None:
        columns = table.columns[:_PREVIEW_COLUMNS]
        rows = [[row[name].value for name in columns] for row in table.rows]
        rows = rows[:_PREVIEW_ROWS]
        widths = self._fit_columns(columns, rows)
        columns = columns[: len(widths)]

        grid = Grid(box=None, padding=(0, 2, 0, 0), header_style="bold cyan")
        for index, (name, width) in enumerate(zip(columns, widths, strict=True)):
            is_number = any(_is_number(row[index]) for row in rows)
            grid.add_column(
                self._text(_one_line(name)),
                justify="right" if is_number else "left",
                no_wrap=True,
                overflow="ellipsis",
                width=width,
            )
        for row in rows:
            cells = (self._text(self._format(value)) for value in row[: len(widths)])
            grid.add_row(*cells)

        name = Text.assemble("  ", (_one_line(table.name), "bold"))
        name.append(f"  {_count(len(table.rows), 'row')}", style="dim")
        self._console.print(name)
        self._console.print(Padding(grid, (0, 0, 0, 4)))
        more = []
        if len(table.rows) > len(rows):
            more.append(_count(len(table.rows) - len(rows), "more row"))
        if len(table.columns) > len(columns):
            more.append(_count(len(table.columns) - len(columns), "more column"))
        if more:
            self._print(f"    … {' and '.join(more)}", style="dim")
        self._print()

    def _fit_columns(self, columns: list[str], rows: list[list]) -> list[int]:
        """Return the width of the columns that fit in the terminal.

        Only texts get shorter: a part of a number would look like another number.
        """
        widths, can_shrink = [], []
        for index, name in enumerate(columns):
            values = [row[index] for row in rows]
            sizes = [cell_len(self._format(value)) for value in values]
            is_text = any(isinstance(value, str) for value in values)
            widest = max(cell_len(_one_line(name)), *sizes)
            widths.append(min(widest, _PREVIEW_WIDTH) if is_text else widest)
            can_shrink.append(is_text)

        while widths:
            # Each column has two spaces after it, and the table starts at the fourth.
            excess = sum(widths) + 2 * len(widths) + 4 - self._console.width
            if excess <= 0:
                break
            longest = max(
                (index for index, is_text in enumerate(can_shrink) if is_text),
                key=lambda index: widths[index],
                default=None,
            )
            if longest is not None and widths[longest] > _MIN_PREVIEW_WIDTH:
                widths[longest] -= 1
            elif len(widths) == 1:
                break
            else:
                widths.pop()
                can_shrink.pop()
        return widths

    def _show_numbers(self, accounting: Accounting) -> None:
        """Say where the numbers of the file are, so that the counts add up."""
        self._title("Numbers of the file")
        grid = Grid.grid(padding=(0, 2))
        grid.add_column(justify="right")
        grid.add_row(f"  {accounting.numbers:,}", "in total")
        grid.add_row(f"  {accounting.in_tables:,}", "in the tables")
        if accounting.totals:
            text = "totals: they add up other numbers, so they are not in the tables"
            grid.add_row(f"  {accounting.totals:,}", text)
        if accounting.left_out.numbers:
            text = self._text(
                "not in the tables, and the recipe does not say why", "red"
            )
            text.append(f"  {_join_ranges(accounting.left_out.ranges)}", style="dim")
            grid.add_row(f"  {accounting.left_out.numbers:,}", text)
        # The ones that may be data go first.
        groups = sorted(
            accounting.discarded.items(),
            key=lambda item: (not item[1].is_suspicious, -item[1].numbers),
        )
        for reason, group in groups[:_MAX_REASONS]:
            text = self._text(f"discarded as {_quote(reason)}")
            if group.is_suspicious:
                text = self._text(f"! discarded as {_quote(reason)}", "yellow")
            text.append(f"  {_join_ranges(group.ranges)}", style="dim")
            grid.add_row(f"  {group.numbers:,}", text)
        self._console.print(grid)
        if len(groups) > _MAX_REASONS:
            more = _count(len(groups) - _MAX_REASONS, "more reason")
            self._print(f"  … {more}", style="dim")
        if groups or accounting.texts:
            self._print()
        if groups:
            text = "The recipe wrote the reasons in quotes. Check that they are right."
            self._print_detail(text, indent=2)
        if accounting.texts:
            count = _count(sum(accounting.texts.values()), "cell")
            reasons = sorted(accounting.texts, key=accounting.texts.get, reverse=True)
            shown = ", ".join(_quote(reason) for reason in reasons[:_MAX_TEXT_REASONS])
            more = ", …" if len(reasons) > _MAX_TEXT_REASONS else "."
            self._print_detail(f"Discarded texts: {count}, as {shown}{more}", indent=2)
        self._print()

    def _show_findings(
        self, findings: dict[str, Finding], mark: str, style: str, limit: int | None
    ) -> None:
        for message, finding in findings.items():
            self._print_item(mark, style, self._text(message))
            examples = finding.examples[:limit]
            for example in examples:
                # It is already in one line and without control characters.
                self._print_detail(example, indent=6)
            if examples and finding.count > len(examples):
                more = f"… {finding.count - len(examples):,} more"
                self._print(f"      {more}", style="dim")
        self._print()

    # inspect

    def show_summary(self, summary: dict, sheets: dict, path: str) -> None:
        """Show every sheet, and the first rows of the first one with content."""
        self._show_file(summary)
        self._show_sheets(sheets["sheets"])
        self._show_review(summary)
        for sheet in summary["sheets"]:
            if sample := sheet.get("sample"):
                self._title(f"First rows of {_one_line(sheet['name'])}")
                left_out = sample["cells_left_out"]
                self._show_cells(sample["cells"], max(left_out.values(), default=0))
                command = ["xltidy", "inspect", path, "--sheet", sheet["name"]]
                self._print("To see all its cells:", style="dim")
                self._print_whole(f"  {_one_line(shlex.join(command))}", style="dim")
                self._print()
                break
        self._note_numbers()

    def show_sheets(self, sheets: dict) -> None:
        self._show_file(sheets)
        self._show_sheets(sheets["sheets"], limit=None)

    def show_text(self, text: str) -> None:
        """Print a text that is already short, without cutting its lines."""
        self._print()
        for line in text.split("\n"):
            self._print_whole(_make_printable(line), style="")
        self._print()

    def show_sheet(self, data: dict) -> None:
        """Show the cells of one sheet, placed as in Excel."""
        self._show_file(data)
        self._show_sheets(data["sheets"])
        self._show_review(data)
        where = f" {data['range']}" if data["range"] else ""
        self._title(f"Cells{where}")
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

    def _show_file(self, data: dict) -> None:
        line = Text(_one_line(data["file"]), style="bold")
        line.append(f"  {data['type']}", style="dim")
        self._print()
        self._console.print(line)
        self._print()

    def _show_sheets(self, sheets: list[dict], limit: int | None = _MAX_SHEETS) -> None:
        grid = Grid(box=None, padding=(0, 2, 0, 0), header_style="bold cyan")
        grid.add_column("  #", justify="right")
        grid.add_column("Sheet", overflow="fold")
        grid.add_column("Cells", justify="right")
        grid.add_column("Range")
        grid.add_column("")
        for sheet in sheets[:limit]:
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
        if limit and len(sheets) > limit:
            self._print(
                f"  … {len(sheets) - limit:,} more. Use --list-sheets to see all.",
                style="dim",
            )
        self._print()

    def _show_review(self, data: dict) -> None:
        self._show_hidden(data["sheets"])
        self._show_outside(data["sheets"])
        warnings = data["warnings"]
        # The section of the hidden content says more. With too many sheets there is
        # none, and then the warning is the only thing that mentions it.
        if any("hidden_content" in sheet for sheet in data["sheets"]):
            warnings = [w for w in warnings if w["message"] != HIDDEN_WARNING]
        self._show_warnings(warnings)

    def _show_hidden(self, sheets: list[dict]) -> None:
        lines, more = [], 0
        for sheet in sheets:
            hidden = sheet.get("hidden_content", {"shown": [], "left_out": 0})
            more += hidden["left_out"]
            for block in hidden["shown"]:
                lines.append((_one_line(sheet["name"]), HiddenBlock(**block)))
        if not lines:
            return
        self._title("Hidden in Excel", style="bold yellow")
        for name, block in lines[:_MAX_HIDDEN]:
            line = self._text(name, "bold")
            line.append(f": {block.where}, {_count(block.cells, 'cell')}.")
            if block.looks_like_table:
                line.append(" Similar to the visible table next to it.")
            self._print_item("!", "yellow", line)
        if more := more + max(0, len(lines) - _MAX_HIDDEN):
            self._print(f"  … {_count(more, 'more block')}", style="dim")
        self._print()

    def _show_outside(self, sheets: list[dict]) -> None:
        """Say how much content is outside of the print area of each sheet."""
        found = [
            (sheet["name"], sheet["print_area"])
            for sheet in sheets
            if sheet.get("print_area", {}).get("cells_outside")
        ]
        if not found:
            return
        found.sort(
            key=lambda item: (not item[1]["next_columns"], -item[1]["cells_outside"])
        )
        self._title("Outside of the print area", style="bold yellow")
        for name, area in found[:_MAX_OUTSIDE]:
            line = self._text(_one_line(name), "bold")
            count = _count(area["cells_outside"], "cell")
            line.append(
                f": {count} outside of {', '.join(area['ranges'])}, "
                f"from {area['first_outside']}."
            )
            if area["next_columns"]:
                columns = ", ".join(area["next_columns"])
                line.append(f" The table may continue in {columns}.")
            self._print_item("!", "yellow", line)
        if (more := len(found) - _MAX_OUTSIDE) > 0:
            self._print(f"  … {_count(more, 'more sheet')}", style="dim")
        self._print()

    def _show_warnings(self, warnings: list[dict]) -> None:
        if not warnings:
            return
        self._title("Please review", style="bold yellow")
        for warning in warnings:
            self._print_item("!", "yellow", self._text(_one_line(warning["message"])))
            details = []
            if "cells" in warning:
                shown = ", ".join(warning["examples"]["shown"][:3])
                details.append(f"{_count(warning['cells'], 'cell')}, such as {shown}")
            if "sheets" in warning:
                sheets = warning["sheets"]
                count = len(sheets["shown"]) + sheets["left_out"]
                first = _one_line(sheets["shown"][0])
                details.append(
                    f"in {first}" if count == 1 else f"in {_count(count, 'sheet')}"
                )
            if details:
                self._print(f"      {' '.join(details)}", style="dim")
        self._print()

    def _show_cells(self, cells: Sequence[dict], left_out: int = 0) -> None:
        """Place the cells as in Excel: a long text uses the empty cells next to it."""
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
                self._print()
            previous = number
            self._print_line(self._place(number, row, shown, widths, side, texts))
        more = len(columns) - len(shown) + left_out
        if more:
            self._print(
                f"  … {_count(more, 'more column')} on the right. "
                "Make the window wider or use --range.",
                style="dim",
            )
        self._print()

    def _place(self, number, row, shown, widths, side, texts) -> Text:
        """Return a row as a line with the width of the terminal."""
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
            # It comes as "2026-08-31T00:00:00". Write it as in the view of check.
            text = text.removesuffix("T00:00:00").replace("T", " ")
        indent = "  " * cell.get("indent", 0)
        return indent + text + ("…" if "characters_left_out" in cell else "")

    # Common

    def _format(self, value: CellValue) -> str:
        """Return a value as a person writes it. Long decimals are rounded."""
        if value is None:
            return ""
        if isinstance(value, bool):
            return str(value).upper()
        if isinstance(value, int):
            # Without separators in short ones, which can be years.
            return f"{value:,}" if abs(value) >= 10_000 else str(value)
        if isinstance(value, float):
            if is_all_nines(value):
                # Rounded to -1,000,000.00 it would look like a normal figure.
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
        """Print without adding line breaks, so a path or a command can be copied."""
        self._console.print(self._text(text, style), soft_wrap=True)

    def _print_item(self, mark: str, style: str, line: Text) -> None:
        """Print a paragraph with a mark on its left."""
        grid = Grid.grid(padding=(0, 1))
        grid.add_row(self._text(f"  {mark}", style), line)
        self._console.print(grid)

    def _print_detail(self, text: str, indent: int) -> None:
        """Print a paragraph where every line has the same indentation."""
        self._console.print(Padding(self._text(text, "dim"), (0, 0, 0, indent)))

    def _print_line(self, line: Text) -> None:
        self._console.print(line, no_wrap=True, overflow="ellipsis", crop=True)

    def _text(self, text: str, style: str = "") -> Text:
        """Return text that is never read as styles, such as "[red]"."""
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
    """Return a text without line breaks or characters that alter the terminal."""
    return _make_printable(" ".join(text.split()))


def _make_printable(text: str) -> str:
    return "".join(c if c.isprintable() else ascii(c)[1:-1] for c in text)


def _quote(reason: str) -> str:
    """Return a reason that the recipe wrote, without letting it look like ours."""
    reason = _one_line(reason).replace('"', "'")
    if len(reason) > _MAX_REASON:
        reason = reason[:_MAX_REASON] + "…"
    return f'"{reason}"'


def _join_ranges(ranges: list[str]) -> str:
    text = ", ".join(_one_line(place) for place in ranges[:_MAX_RANGES])
    more = len(ranges) - _MAX_RANGES
    return f"{text} and {more:,} more" if more > 0 else text


def _is_number(value: CellValue) -> bool:
    return isinstance(value, int | float) and not isinstance(value, bool)


def _count(count: int, name: str) -> str:
    return f"{count:,} {name}" + ("" if count == 1 else "s")
