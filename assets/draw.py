from pathlib import Path
from xml.sax.saxutils import escape

SANS = "-apple-system, Segoe UI, Helvetica, Arial, sans-serif"
MONO = "SFMono-Regular, Menlo, Consolas, monospace"
INK, GRAY, LINE = "#1f2933", "#64748b", "#cbd5e1"
GREEN, RED, BLUE = "#15803d", "#b91c1c", "#4338ca"
LIGHT_GREEN, LIGHT_RED, LIGHT_BLUE = "#e8f5ec", "#fde8e8", "#eef2ff"

TEXTS = {
    "en": {
        "months": ("january.xlsx", "february.xlsx"),
        "columns": ("Product", "Products", "Total"),
        "products": ("Coffee", "Bread", "Milk"),
        "later": ("one month", "later"),
        "works": "Your script makes the table",
        "problem": "In January the column is called Product and the script makes the "
        "table. In February it is called Products and the script fails.",
        "new": "New Excel file",
        "drm": ("compares it with the", "last Excel file and", "runs your script"),
        "good": ("Your script runs well", "The table is created"),
        "bad": (
            "A change affects your script",
            "No table. It tells you what",
            "changed and how to fix it",
        ),
        "how": "drm compares the new Excel file with the last one and runs your "
        "script. If it runs well, the table is created. If a change affects it, drm "
        "tells you what changed and how to fix it.",
        "table": "february_table.csv",
    },
    "es": {
        "months": ("enero.xlsx", "febrero.xlsx"),
        "columns": ("Producto", "Productos", "Total"),
        "products": ("Café", "Pan", "Leche"),
        "later": ("un mes", "después"),
        "works": "Tu script genera la tabla",
        "problem": "En enero la columna se llama Producto y el script genera la "
        "tabla. En febrero se llama Productos y el script falla.",
        "new": "Excel nuevo",
        "drm": ("lo compara con el", "Excel anterior y", "ejecuta tu script"),
        "good": ("Tu script se ejecuta bien", "Se genera la tabla"),
        "bad": (
            "Un cambio afecta a tu script",
            "No crea la tabla y te dice",
            "qué cambió y cómo corregirlo",
        ),
        "how": "drm compara el Excel nuevo con el anterior y ejecuta tu script. Si "
        "se ejecuta bien, se genera la tabla. Si un cambio lo afecta, drm te dice qué "
        "cambió y cómo corregirlo.",
        "table": "febrero_tabla.csv",
    },
}

MESSAGE = """{table} was not created: in {after}, \
the column "{old}" is now called "{new}".
  Where:    quickstart.py, line 15

  Fix:      df = df.rename(columns={{"{new}": "{old}"}})"""


def write(x, y, text, size=15, color=INK, weight=400, anchor="middle", font=SANS):
    return (
        f'<text x="{x}" y="{y}" font-family="{font}" font-size="{size}" '
        f'font-weight="{weight}" fill="{color}" text-anchor="{anchor}" '
        f'xml:space="preserve">{escape(text)}</text>'
    )


def box(x, y, width, height, fill="#ffffff", line=LINE, stroke=1.5, radius=8):
    return (
        f'<rect x="{x}" y="{y}" width="{width}" height="{height}" rx="{radius}" '
        f'fill="{fill}" stroke="{line}" stroke-width="{stroke}"/>'
    )


def arrow(path, color=GRAY):
    return (
        f'<path d="{path}" fill="none" stroke="{color}" stroke-width="2.5" '
        f'marker-end="url(#{color[1:]})"/>'
    )


def sheet(x, y, name, heads, rows, is_changed=False):
    parts = [
        box(x, y, 250, 176),
        f'<path d="M{x} {y + 36} v-28 a8 8 0 0 1 8 -8 h234 a8 8 0 0 1 8 8 v28 z" '
        'fill="#1d7a46"/>',
        write(x + 14, y + 24, name, 15, "#ffffff", 600, "start"),
    ]
    if is_changed:
        parts.append(box(x + 4, y + 40, 117, 28, LIGHT_RED, "#dc2626", 2, 5))
    for index, head in enumerate(heads):
        color = RED if is_changed and index == 0 else INK
        parts.append(write(x + 14 + 125 * index, y + 60, head, 16, color, 700, "start"))
    for number, row in enumerate(rows):
        top = y + 72 + 34 * number
        parts.append(f'<path d="M{x} {top} h250" stroke="#e2e8f0"/>')
        for index, value in enumerate(row):
            left = x + 14 + 125 * index
            parts.append(write(left, top + 23, value, 16, anchor="start"))
    return "".join(parts)


def draw(width, height, parts, title, fill="#f8fafc"):
    heads = "".join(
        f'<marker id="{color[1:]}" viewBox="0 0 10 10" refX="8" refY="5" '
        'markerWidth="7" markerHeight="7" orient="auto">'
        f'<path d="M0 0L10 5L0 10z" fill="{color}"/></marker>'
        for color in (GRAY, GREEN, RED)
    )
    return (
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {width} {height}" '
        f'width="{width}" height="{height}" role="img">'
        f"<title>{escape(title)}</title><defs>{heads}</defs>"
        f"{box(1, 1, width - 2, height - 2, fill, radius=14)}{''.join(parts)}</svg>\n"
    )


def draw_problem(texts):
    before, after = texts["months"]
    old, new, total = texts["columns"]
    first = list(zip(texts["products"], ("120", "150", "180"), strict=True))
    second = list(zip(texts["products"], ("135", "165", "195"), strict=True))
    parts = [
        sheet(30, 30, before, (old, total), first),
        sheet(440, 30, after, (new, total), second, is_changed=True),
        write(360, 102, texts["later"][0], 14, GRAY),
        write(360, 120, texts["later"][1], 14, GRAY),
        arrow("M300 134 H420"),
        box(30, 232, 250, 44, LIGHT_GREEN, GREEN),
        write(155, 260, texts["works"], 16, GREEN, 600),
        box(440, 232, 250, 44, LIGHT_RED, RED),
        write(565, 260, f"KeyError: '{old}'", 16, RED, 600, font=MONO),
    ]
    return draw(720, 304, parts, texts["problem"])


def draw_how(texts):
    parts = [
        box(30, 88, 170, 84),
        write(115, 124, texts["new"], 17, weight=600),
        write(115, 148, texts["months"][1], 14, GRAY, font=MONO),
        arrow("M204 130 H262"),
        box(268, 58, 210, 144, LIGHT_BLUE, "#4f46e5", 2, 10),
        write(373, 96, "drm", 22, BLUE, 700, font=MONO),
        *(write(373, 128 + 20 * n, text) for n, text in enumerate(texts["drm"])),
        arrow("M482 100 C520 100 510 64 548 64", GREEN),
        arrow("M482 160 C520 160 510 196 548 196", RED),
        box(554, 26, 236, 78, LIGHT_GREEN, GREEN),
        write(672, 58, texts["good"][0], 16, GREEN, 600),
        write(672, 82, texts["good"][1]),
        box(554, 156, 236, 84, LIGHT_RED, RED),
        write(672, 184, texts["bad"][0], 16, RED, 600),
        write(672, 207, texts["bad"][1]),
        write(672, 226, texts["bad"][2]),
    ]
    return draw(820, 264, parts, texts["how"])


def make_message(texts):
    after = texts["months"][1]
    old, new, _ = texts["columns"]
    return MESSAGE.format(
        table=texts["table"],
        after=after,
        old=old,
        new=new,
    )


def draw_message(texts):
    lines = make_message(texts).split("\n")
    parts = [
        f'<circle cx="{24 + 20 * n}" cy="24" r="6" fill="{color}"/>'
        for n, color in enumerate(("#f87171", "#fbbf24", "#4ade80"))
    ]
    for number, line in enumerate(lines):
        color = "#e2e8f0"
        if number == 0:
            color = "#fca5a5"
        elif line.startswith("  Fix:"):
            color = "#86efac"
        elif line and not line.startswith(" "):
            color = "#ffffff"
        weight = 700 if line and not line.startswith(" ") else 400
        y = 62 + 21 * number
        parts.append(write(24, y, line, 14, color, weight, "start", MONO))
    title = make_message(texts)
    return draw(920, 62 + 21 * len(lines), parts, title, fill="#0f172a")


def main():
    folder = Path(__file__).parent
    for language, texts in TEXTS.items():
        for name, image in (
            ("problem", draw_problem),
            ("how-it-works", draw_how),
            ("message", draw_message),
        ):
            (folder / f"{name}.{language}.svg").write_text(image(texts), "utf-8")


if __name__ == "__main__":
    main()
