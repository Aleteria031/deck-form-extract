---
name: deck-form-extract
description: 'Turn an existing .pptx into a reusable template that keeps only the design: layouts, master chrome and body shapes harvested onto palette slides, optionally moved from 4:3 to 16:9. Triggers: "extract the template from this deck", "keep the design, drop the content", "make this deck widescreen", "pull the layouts out of this PPT". Also converts PDF tables to PowerPoint tables, builds copy-ready parts libraries, and checks decks for missing text, layout faults and reopening. Not for writing a new deck or reviewing slide content.'
---

# deck-form-extract: keep a deck's design, drop its content

Tools (paths relative to this folder): `scripts/survey_deck.py` measures a deck, `scripts/deck_form_extract.py` runs the extraction from a JSON profile. The README explains every profile key and rule.

## 1. The one ordering rule

The design lives in two places. Layouts and the master hold the chrome and survive slide deletion. Slides hold the cards, chips, tables and diagrams, and disappear with them. **Harvest body shapes before deleting slides**; the engine does this in that order, so the only thing to get right is the `harvest` list.

## 2. Procedure

1. Measure: `python scripts/survey_deck.py deck.pptx --clusters --profile draft.json`. Do not guess sizes, colors or fonts; a wrong value spreads through the whole template.
2. Decide the parts. Cluster boxes are candidates only. Keep a group if it repeats at least twice or has structural reuse value (table, process row, comparison, callout, timeline, hub diagram). Drop boxes that are only text.
   - For each kept box, check in Python that it contains every intended shape and no neighbour's shape.
   - Note whether the shapes reference pictures (`r:embed`, `r:id`); those are replaced by placeholders.
   - For a large deck, this review can be split across helpers by slide range; ask each for one table of `name, slide, box, shapes, picture refs`, not for slide text.
3. Fill the profile: theme colors, fonts, `office_remap`, `layout_text` for chrome text that must go, `forbidden_strings` with the source's own names, `swatches`, `type_ladder`.
4. Covers and dividers whose wording is baked into a background picture cannot be cleaned; redraw them in a `custom_layouts` hook (see `examples/sample_layouts.py`).
5. Run: `python scripts/deck_form_extract.py profile.json --sample`.

## 3. Verify (all four; each catches what the others miss)

1. **Export each part alone**: place one harvested part on a slide and export it from PowerPoint. Broken relationships and duplicate ids show up only here (`Illegal value`).
2. **Your own deck checks**, if you have any. Note which ones actually read layouts: on a template with no slides, checks that iterate slide text find nothing and pass vacuously.
3. **Render every slide and look.** Overlaps, clipping and broken spacing are invisible to XML checks.
4. **Engine checks**: `python scripts/deck_form_extract.py profile.json --selftest` (slide size, shape sizes, right edge, theme leftovers, source text, document properties).

Decks saved later by other scripts need `python scripts/deck_form_extract.py --docprops <file>` again: document properties are off-screen, so steps 1 to 3 cannot see them.

## 4. Rebuild against a PDF reference

For an editable PPTX with a matching PDF, follow the
[faithful workflow](README.md#source-faithful-rebuild-faithful) and
[profile reference](docs/faithful_profile.md). Run `faithful-extract`, `faithful-aspect`,
`faithful-check` and `faithful-report` in sequence. The visual check uses a 960 × 540 canvas and
requires LibreOffice for a fresh render.

## 5. Single tools

- Tables in a PDF: `python scripts/pdf_tables.py source.pdf --pages 1,3 --out tables.pptx --map tables.json`, then
  `python scripts/deck_check.py text --source source.pdf --deck tables.pptx --map tables.json`. Read the printed notes; they name the cells to compare by eye.
- A library of copy-ready parts: write a parts file like `examples/parts/sample_parts.py`, then `deck_parts.py build` and `deck_parts.py check`.
  Colors and fonts belong in the style JSON, not in the parts file.
- Any deck: `deck_check.py layout`, and `deck_check.py reopen` on Windows with PowerPoint.

## 6. Not covered

- PDF-only recovery of a PowerPoint master, photos, editable text from outlines or table semantics.
- Height changes: vertical coordinates are not adjusted; the engine warns.
