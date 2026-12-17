"""Custom layout hook for sample_profile.json.

The engine clones the blank layout once per entry in LAYOUTS, calls the builder
with the shapes of a scratch slide, and moves what it drew into the new layout.
`ENGINE` is set by the engine before LAYOUTS is used, so builders can borrow its
helpers (`_solid`, `_text`).

Use a hook for covers and section dividers whose original background had words
baked into a picture: such text cannot be removed, so the page is redrawn here.
"""
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches

ENGINE = None  # set by deck_form_extract.py

INK, WARM = "1F2A44", "E07A3F"


def build_cover(shapes):
    band = shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, Inches(2.2), Inches(13.333), Inches(2.4))
    ENGINE._solid(band, INK)
    accent = shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.6), Inches(4.75), Inches(1.6),
                              Inches(0.08))
    ENGINE._solid(accent, WARM)
    ENGINE._text(shapes, 0.6, 2.75, 11.5, 0.9, "Presentation title", 36, "FFFFFF", bold=True)
    ENGINE._text(shapes, 0.6, 3.75, 11.5, 0.5, "Subtitle or date", 16, "FFFFFF")


LAYOUTS = [("Cover", build_cover)]
