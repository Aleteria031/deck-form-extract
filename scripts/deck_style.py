"""Shared style settings: colors, fonts and text width estimates, read from a JSON file.

Every key is optional; missing keys use DEFAULT. See examples/parts/style.json.
"""
import functools
import json
import pathlib
import re
import unicodedata

from PIL import ImageFont

DEFAULT = {
    "colors": {
        "primary": "1F6F78",         # headings, table headers, emphasis
        "primary_dark": "134A50",
        "secondary": "3D5A80",
        "text": "22282B",
        "muted": "6B7075",
        "line": "BDC4C8",
        "surface": "F2F5F6",         # light card or band
        "white": "FFFFFF",
        "highlight_on_dark": "F2D492",  # *emphasis* inside dark shapes
    },
    "fonts": {"latin": "Arial", "east_asian": "Arial"},
    "font_files": {"regular": None, "bold": None},
    "language": "en-US",
}


class Style:
    def __init__(self, data=None, base="."):
        data = data or {}
        unknown = [k for k in data if k not in DEFAULT]
        for group in ("colors", "fonts", "font_files"):
            if not isinstance(data.get(group, {}), dict):
                raise ValueError(f"style: {group} must be an object")
            unknown += [f"{group}.{k}" for k in data.get(group, {}) if k not in DEFAULT[group]]
        if unknown:
            raise ValueError(f"style: unknown keys {', '.join(unknown)}")
        self.colors = {**DEFAULT["colors"], **data.get("colors", {})}
        self.fonts = {**DEFAULT["fonts"], **data.get("fonts", {})}
        self.language = data.get("language", DEFAULT["language"])
        for name, value in self.colors.items():
            if not re.fullmatch(r"[0-9A-Fa-f]{6}", str(value)):
                raise ValueError(f"style: colors.{name} must be six hex digits, got {value!r}")
        for name, value in self.fonts.items():
            if not isinstance(value, str) or not value.strip():
                raise ValueError(f"style: fonts.{name} must be a font name")
        self.files = {}
        for name, value in data.get("font_files", {}).items():
            if value:
                path = pathlib.Path(base, value)
                if not path.is_file():
                    raise ValueError(f"style: font_files.{name} not found: {value}")
                self.files[name] = str(path)

    def color(self, name):
        """A role name from the style, or six hex digits used as they are."""
        value = self.colors.get(name, name)
        if not re.fullmatch(r"[0-9A-Fa-f]{6}", value):
            raise ValueError(f"unknown color {name!r}: use a style role or six hex digits")
        return value.upper()

    def dark(self, name):
        r, g, b = (int(self.color(name)[i:i+2], 16) for i in (0, 2, 4))
        return .299*r + .587*g + .114*b < 140

    @functools.lru_cache(None)
    def _font(self, bold):
        path = (self.files.get("bold") if bold else None) or self.files.get("regular")
        return (ImageFont.truetype(path, 100), True) if path else (ImageFont.load_default(100), False)

    def width(self, text, size, bold=False):
        """Estimated width in points.

        Without font files the built-in Pillow font is used for narrow characters and one em for
        East Asian wide characters. Set font_files for a closer estimate.
        """
        font, exact = self._font(bool(bold))
        total = 0
        for ch in text:
            if not exact and unicodedata.east_asian_width(ch) in "WF":
                total += 100
            else:
                total += font.getlength(ch) * (1.06 if bold and not exact else 1)
        return total * size / 100


def load(path=None):
    if not path:
        return Style()
    path = pathlib.Path(path)
    return Style(json.loads(path.read_text("utf-8-sig")), path.parent)
