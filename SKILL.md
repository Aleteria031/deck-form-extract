---
name: deck-form-extract
description: 'Turn an existing .pptx into a reusable template that keeps only the design: layouts, master chrome and body shapes harvested onto palette slides, optionally moved from 4:3 to 16:9. Triggers: "extract the template from this deck", "keep the design, drop the content", "make this deck widescreen", "pull the layouts out of this PPT". Not for writing a new deck or reviewing slide content.'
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

## 4. Not covered

- PDF input: a converted PDF has no layouts, mostly free-form shapes and no shape names. Read colors and fonts from it at most.
- Height changes: vertical coordinates are not adjusted; the engine warns.
