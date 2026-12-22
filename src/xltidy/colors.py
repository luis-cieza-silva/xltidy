"""Tell whether a text has the color of its background, so nobody can read it.

Files save a color in several ways: its value, a position in a palette, or a color of
the theme made lighter or darker. A color that is not understood is never the same as
another: a wrong warning is worse than none.
"""

import re
from collections.abc import Sequence
from colorsys import hls_to_rgb, rgb_to_hls

RGB = tuple[int, int, int]

BLACK: RGB = (0, 0, 0)
WHITE: RGB = (255, 255, 255)

# Rounding the color of a theme can move it a little.
_MAX_DIFFERENCE = 2
# Positions of the palette that mean the text and the background of Windows.
_SYSTEM_COLORS = {64: BLACK, 65: WHITE}
# The order in which cells count them, which is not the one of the file.
_THEME_ORDER = ["lt1", "dk1", "lt2", "dk2", *(f"accent{n}" for n in range(1, 7))]
_THEME_COLOR = re.compile(
    rb"<(?:\w+:)?(lt1|dk1|lt2|dk2|accent[1-6])>\s*"
    rb'<[^>]*?\b(?:lastClr|srgbClr\s+val)="([0-9A-Fa-f]{6})"'
)


def is_same_color(text: RGB | None, background: RGB | None) -> bool:
    if text is None or background is None:
        return False
    pairs = zip(text, background, strict=True)
    return all(abs(one - other) <= _MAX_DIFFERENCE for one, other in pairs)


def read_theme(theme: bytes | None) -> list[RGB | None]:
    """Return the colors of the theme of an .xlsx file, in the order cells use."""
    found = {b"lt1": WHITE, b"dk1": BLACK}
    for name, color in _THEME_COLOR.findall(theme or b""):
        found[name] = _parse(color.decode())
    return [found.get(name.encode()) for name in _THEME_ORDER]


class XlsxColors:
    """The colors of the cells of one .xlsx file."""

    def __init__(self, theme: bytes | None, palette: Sequence[str]):
        self._theme = read_theme(theme)
        self._palette = palette

    def hides_text(self, font, fill) -> bool:
        text = BLACK if font.color is None else self._read(font.color, automatic=BLACK)
        return is_same_color(text, self._read_background(fill))

    def _read_background(self, fill) -> RGB | None:
        kind = getattr(fill, "fill_type", "gradient")
        if kind is None:
            return WHITE
        # Other patterns mix two colors.
        return self._read(fill.fgColor) if kind == "solid" else None

    def _read(self, color, automatic: RGB | None = None) -> RGB | None:
        if color.type == "auto":
            return automatic
        if color.type == "theme":
            known = color.theme < len(self._theme)
            base = self._theme[color.theme] if known else None
        elif color.type == "indexed":
            position = color.indexed
            if position in _SYSTEM_COLORS:
                return _SYSTEM_COLORS[position]
            known = position < len(self._palette)
            base = _parse(self._palette[position]) if known else None
        else:
            base = _parse(color.rgb)
        return _tint(base, color.tint) if base and color.tint else base


def xls_hides_text(font_index: int, pattern: int, fill_index: int, palette) -> bool:
    """The same for an .xls file, where every color is a position in a palette."""

    def read(position: int) -> RGB | None:
        return _SYSTEM_COLORS.get(position) or palette.get(position)

    # The automatic color of a text.
    text = BLACK if font_index == 0x7FFF else read(font_index)
    # No pattern, and a pattern that covers all.
    background = {0: WHITE, 1: read(fill_index)}.get(pattern)
    return is_same_color(text, background)


def _parse(color: str) -> RGB | None:
    """Read "RRGGBB", or "AARRGGBB", where Excel ignores the first two."""
    try:
        red, green, blue = bytes.fromhex(color[-6:])
    except (TypeError, ValueError):
        return None
    return red, green, blue


def _tint(color: RGB, tint: float) -> RGB:
    """Make a color darker, down to -1, or lighter, up to 1."""
    hue, light, saturation = rgb_to_hls(*(part / 255 for part in color))
    light = light * (1 + tint) if tint < 0 else light + (1 - light) * tint
    light = min(max(light, 0), 1)
    red, green, blue = hls_to_rgb(hue, light, saturation)
    return round(red * 255), round(green * 255), round(blue * 255)
