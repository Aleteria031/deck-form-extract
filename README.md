# deck-form-extract

Turn a finished PowerPoint deck into a reusable template: keep the design, drop the content, and optionally move it from 4:3 to 16:9.

A designed deck keeps its look in two places. The layouts and master hold the chrome (header bands, footers, title placeholders, page badges, backgrounds). The slides hold everything else: cards, chips, tables, diagrams. Deleting the slides keeps only the first half, so you get a shell that is hard to reuse. This tool harvests the body shapes first, then deletes the slides, then widens the layouts and lays the harvested shapes out on "shape palette" slides you can copy from.

What it does, in order:

1. Harvests the shapes inside the boxes you name on given slides, before any slide is deleted
2. Deletes all slides and changes the slide size
3. Moves or stretches layout and master shapes to the new width (see [How the width change works](#how-the-width-change-works))
4. Replaces layout text you name (for example a footer with a company name) with neutral tokens
5. Widens layout background pictures, optionally keeping a corner region untouched
6. Sets theme colors and fonts and replaces Office default colors in every theme part
7. Runs an optional hook that draws custom layouts (covers, section dividers)
8. Lays out the harvested shapes on palette slides, with a color token and type scale page
9. Resets document properties (title, author, keywords, the saved slide-title list, the thumbnail)
10. Checks its own output

While harvesting, it also removes what would break or leak in a copied shape: shadows, picture bullets, picture fills and pictures (replaced by light grey placeholders, because copied shapes lose their image relationships), Office default colors, and the original text (replaced by length-based labels such as `Label` or `One line of body text`).

Unlike tools that only strip slides and keep masters and layouts (for example the `extract-template` skill in pptx-skills), this one also moves the design to a new slide size and keeps the body shapes as a palette.

## Install

Python 3.11 or later (tested on 3.11 and 3.14, Windows and Linux).

```bash
git clone https://github.com/Aleteria031/deck-form-extract.git
cd deck-form-extract
python -m pip install -r requirements.txt
```

The dependencies are python-pptx, lxml and Pillow.

## Quick start

The `examples` folder builds a synthetic 4:3 deck and extracts a 16:9 template from it:

```bash
cd examples
python make_sample_deck.py
python ../scripts/deck_form_extract.py sample_profile.json --sample
```

Expected output ends with:

```
Saved sample_template.pptx (0.0 MB, slides 3)
Saved sample_template_sample.pptx (15 slides)
...
PASS all six checks - slide size, shape size, right edge, theme, text removal, document properties
```

`out/sample_template.pptx` holds the layouts and three palette slides. `out/sample_template_sample.pptx` adds one slide per layout so you can see each layout at a glance. Open both in PowerPoint and look at every slide (see [Limitations](#limitations)).

For your own deck:

```bash
python scripts/survey_deck.py your_deck.pptx --clusters --profile draft.json
```

`survey_deck.py` measures the deck (size, layouts, theme colors and fonts, colors and font sizes in use, shape types, tables, groups, pictures, effects, layout backgrounds) and writes a draft profile with candidate boxes for the `harvest` list. The candidates come from spatial clustering and are only a starting point: decide yourself which groups of shapes are worth keeping (repeated at least twice, or structurally reusable such as tables, process rows, comparisons, timelines), and check each box contains exactly the shapes you want. Then run:

```bash
python scripts/deck_form_extract.py draft.json --sample
```

The source deck is only read; the engine copies it to `out` first.

## Profile

The profile is a JSON file. Paths are relative to the profile.

| Key | Meaning |
|---|---|
| `source`, `out` | Source deck and output template |
| `target` | New slide size `[cx, cy]` in EMU. Standard widescreen 13.333 x 7.5 in is `[12192000, 6858000]` (the default) |
| `title_names` | Names of title placeholder shapes, which are stretched with the page (default `["Title 1"]`) |
| `blank_layout` | Name of the empty layout used for palette slides and custom layouts (default: the last layout) |
| `custom_layouts` | Python file exporting `LAYOUTS = [("Name", builder), ...]`; see `examples/sample_layouts.py` |
| `fonts` | `{"major": ..., "minor": ...}` written into the theme font scheme |
| `theme` | Theme color slots, for example `{"dk2": "1F2A44", "accent1": ...}` |
| `office_remap` | Office default hex color to your color, applied to layouts, master, every theme part and harvested shapes |
| `layout_text` | `{shape name: token text}` for layout text that must not survive |
| `background_keep_px` | `[w, h]`: keep this top-left pixel region of background pictures unchanged (for angled corner art) |
| `forbidden_strings` | Source strings that the self-check must not find in the master, layouts or theme |
| `banned_colors` | Hex colors that must not appear in the master, layouts or theme (default none) |
| `labels` | Replacement text by length: `{"short": ..., "medium": ..., "long": ...}` for up to 6, 7 to 15, and 16 or more characters. Defaults `Label`, `One-line subtitle`, `One line of body text` |
| `swatches`, `type_ladder` | Material for the color token and type scale page: `[["hex", "label"], ...]` and font sizes in pt |
| `harvest` | `[["part name", slide number, [x0, y0, x1, y1]], ...]`: box in inches on the source slide. Top-level shapes lying completely inside the box are taken |

Text that is only a symbol is kept as is: one or two capital letters, one or two digits, or a single Hangul syllable (badges such as `A`, `01`).

## How the width change works

Layout chrome and body shapes follow different rules, because they are built differently.

**Layout and master shapes are tied to the slide edges**, so each one is classified by where it sits:

| Anchor | Test | Action |
|---|---|---|
| Title placeholder | name is in `title_names` (checked first) | width grows by the width change |
| Full-bleed | left edge within 20000 EMU of 0 and width within 20000 EMU of the old slide width | width becomes the new slide width |
| Right-anchored | right edge within 200000 EMU (about 0.22 in) of the old right edge | moves right by the width change |
| Left-anchored | everything else | unchanged |

**Harvested body shapes were laid out relative to each other**, so a group is scaled as a whole: every x coordinate is multiplied by the width ratio. Only shapes that still look right when stretched get wider: `rect`, `roundRect`, `parallelogram`, `trapezoid`, `homePlate`, `round2SameRect`, `round2DiagRect`, `frame`, `chevron`, `bracketPair`, and tables. Everything else (circles, triangles, stars, braces, free-form shapes, groups, picture placeholders) keeps its size and only moves its centre, because a stretched circle is an ellipse and no longer the original design. A table's real width is the sum of its column widths (`gridCol`), so those are scaled too.

Vertical coordinates are not changed. That is lossless when the height stays the same, as it does from 4:3 (10 x 7.5 in) to standard widescreen (13.333 x 7.5 in). If the height changes, the engine prints a warning and leaves the vertical layout to you.

## Self-test

```bash
python tests/selftest.py
```

Expected: the last line is `SELFTEST cases=25 failed=0` and the exit code is 0. The test builds the synthetic deck in a temporary folder, runs the engine and checks the result: slide size; the full-bleed band, right-anchored badge, left-anchored mark and title width; the widened background and replaced footer; the custom layout; every harvested part on the palette; circles still round; table columns widened; source text replaced by labels and absent from every part of the file; no pictures, picture bullets, picture fills, shadows, broken relationship ids or duplicate shape ids on palette slides; Office default colors remapped; document properties reset; the engine's own checks (`--selftest`, `--docprops-selftest`); a banned color making `--selftest` fail; custom labels; and the source deck left unchanged.

The engine's own checks can be run on any output:

```bash
python scripts/deck_form_extract.py profile.json --selftest     # six checks on the template
python scripts/deck_form_extract.py --docprops-selftest         # document property reset, positive and negative case
python scripts/deck_form_extract.py --docprops a.pptx b.pptx    # reset properties of decks saved by other scripts
```

## Limitations

These all fail silently, without an error message:

- **Look at every slide after extraction.** Overlaps, clipping and broken spacing cannot be found by checking the XML; render the deck (PowerPoint export, or LibreOffice to PDF) and look.
- **Text baked into background pictures stays.** A cover whose title is part of the background image cannot be cleaned; redraw it with a `custom_layouts` hook.
- **Copied shapes lose their relationships.** Picture bullets, picture fills and pictures are replaced on harvest; if any relationship reference survived (the engine warns), PowerPoint refuses to export that slide with `Illegal value`.
- **Duplicate shape ids** also make PowerPoint reject a slide; the engine renumbers ids on every slide it builds.
- **Theme effect styles are not removed.** Shapes that reference a theme effect style (`a:effectRef`) can still show a soft shadow in some renderers; only explicit shadows are removed.
- **Height changes are not handled** (see above).
- **PDF input is not supported.** A PDF converted to PPTX has no layouts or masters, mostly free-form shapes, no tables and no shape names, so there is nothing for the rules above to act on; at most colors and fonts can be read from it.
- **Document properties live outside the slides.** The engine resets them on what it saves; decks you save later with other scripts need `--docprops` again.
- `forbidden_strings` and `banned_colors` are checked in the master, layouts and theme. Harvested palette text is replaced by labels, so it is not searched separately.

## License

MIT, see [LICENSE](LICENSE).
