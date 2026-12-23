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

Tools that build a template by deleting the slides keep only the masters and layouts (for example the [`extract-template` skill in pptx-skills](https://github.com/jiandong01/pptx-skills)). This one also keeps the body shapes as a palette and moves the design to a new slide size.

The repository also has three smaller tools that work on their own:

| Tool | What it does | Needs PowerPoint |
|---|---|---|
| [`pdf_tables.py`](#pdf-tables-to-powerpoint-tables) | Turns tables in a PDF into editable PowerPoint tables | no |
| [`deck_parts.py`](#parts-library) | Builds a library of copy-ready parts from your own definitions, and checks it | only for `paste` and `chart` |
| [`deck_check.py`](#deck-checks) | Finds missing characters, layout faults, and decks that do not survive an edit and a reopen | only for `reopen` |

Terms used below: *chrome* is the fixed decoration on layouts and the master; a *full-bleed* shape spans the whole slide width; to *harvest* is to copy shapes out of a slide before it is deleted; an *EMU* is PowerPoint's length unit, 914400 EMU = 1 inch.

## Example

Rendered with LibreOffice from the synthetic example deck built in [Quick start](#quick-start) (no real deck is involved).

Before: a 4:3 content slide from `examples/sample_4x3.pptx`.

![4:3 source slide with a top band, a chip, three cards, and a corner badge](docs/images/before_4x3.png)

After: a 16:9 layout from `sample_template_sample.pptx`. The top band is now full width and the corner badge moved to the new right edge.

![16:9 layout with a full-width band and the badge on the right edge](docs/images/after_layout_16x9.png)

After: the first palette slide of `sample_template.pptx`. The same chip and cards were harvested, widened, and relabelled; the numbered circles (from another source slide) kept their round shape.

![16:9 palette slide with the widened cards and round numbered circles](docs/images/after_palette_16x9.png)

## Install

Python 3.11 or later (tested on 3.11 and 3.14, Windows and Linux).

```bash
git clone https://github.com/Aleteria031/deck-form-extract.git
cd deck-form-extract
python -m pip install -r requirements.txt
```

The Python dependencies are python-pptx, lxml, Pillow, PyMuPDF, NumPy and openpyxl.
PyMuPDF has its own license terms, see [PyMuPDF license](#pymupdf-license).
Install **LibreOffice with Impress** separately for the faithful example, fresh renders and full self-test.
Put `soffice` on PATH. On Windows the tools also check the standard LibreOffice installation under Program Files.

### Windows and PowerPoint

Three commands drive Microsoft PowerPoint itself: `deck_check.py reopen`, `deck_parts.py paste` and `deck_parts.py chart`.
They need Windows, a desktop installation of PowerPoint (and Excel for `chart`), a signed-in desktop session, and pywin32:

```bash
python -m pip install -r requirements-powerpoint.txt
```

They open temporary copies, never your files, and close only what they opened. `paste` replaces the clipboard.
Run one at a time and do not use PowerPoint meanwhile. Without these programs the commands exit 2 with the reason.
Everything else in the repository runs without PowerPoint.

## Quick start

All commands are run from the repository folder. The example builds a synthetic 4:3 deck and extracts a 16:9 template from it:

```bash
python examples/make_sample_deck.py
python scripts/deck_form_extract.py examples/sample_profile.json --sample
```

The first command writes `examples/sample_4x3.pptx`. The second reads `examples/sample_profile.json` (whose paths are relative to the profile) and writes two files into `examples/out/`. `--sample` asks for the second file. Expected output ends with:

```
Saved sample_template.pptx (0.0 MB, slides 3)
Saved sample_template_sample.pptx (15 slides)
...
PASS all six checks - slide size, shape size, right edge, theme, text removal, document properties
```

(`0.0 MB` is the file size rounded to one decimal; the example is a few kilobytes.)

- `examples/out/sample_template.pptx` holds the layouts and three palette slides.
- `examples/out/sample_template_sample.pptx` adds one slide per layout so you can see each layout at a glance.

Open both in PowerPoint and look at every slide (see [Limitations](#limitations)).

For your own deck, measure it first:

```bash
python scripts/survey_deck.py your_deck.pptx --clusters --profile draft.json
```

`survey_deck.py` prints what it measured (size, layouts, theme colors and fonts, colors and font sizes in use, shape types, tables, groups, pictures, effects, layout backgrounds). `--clusters` also lists groups of nearby shapes as candidate boxes, and `--profile` writes all of it as a draft profile.

Before running the engine, edit the draft:

- Replace every `TODO` (Office default colors found in the deck, and swatch labels) with a color or label of your own.
- Set `fonts` to the fonts you want; the draft copies the deck's theme fonts, and Office defaults such as Calibri fail the engine's theme check.
- Fill `theme`, `layout_text` and `forbidden_strings`; see [Profile](#profile).
- Decide which candidate boxes to keep in `harvest`. They come from spatial clustering and are only a starting point. Keep groups that repeat at least twice or are structurally reusable (tables, process rows, comparisons, timelines), and check that each box contains exactly the shapes you want.

Then run:

```bash
python scripts/deck_form_extract.py draft.json --sample
```

The source deck is only read: the engine copies it to the path in the profile's `out` key and works on the copy. The draft puts that copy next to the source as `<name>_template.pptx`.

## Profile

The profile is a JSON file. Paths are relative to the profile. Only `source` and `out` are required; every other key is optional. Colors are six hex digits without `#` (`"1F2A44"`). `examples/sample_profile.json` uses every key.

| Key | Meaning |
|---|---|
| `source`, `out` | Source deck (read only) and output template. Required |
| `target` | New slide size `[cx, cy]` in EMU. Standard widescreen 13.333 x 7.5 in is `[12192000, 6858000]` (the default). To keep the original size, give the source size here (4:3 is `[9144000, 6858000]`); `survey_deck.py` prints it |
| `title_names` | Names of title placeholder shapes, which are stretched with the page (default `["Title 1"]`) |
| `blank_layout` | Name of the empty layout used for palette slides and custom layouts (default: the last layout) |
| `custom_layouts` | Python file exporting `LAYOUTS = [("Name", builder), ...]`; see `examples/sample_layouts.py` |
| `fonts` | `{"major": ..., "minor": ...}` written into the theme font scheme |
| `theme` | Theme color slots, for example `{"dk2": "1F2A44", "accent1": ...}` |
| `office_remap` | Office default hex color to your color, applied to layouts, master, every theme part and harvested shapes |
| `layout_text` | `{shape name: token text}` for layout text that must not survive. Shape names are shown in PowerPoint's Selection Pane with the layout open in Slide Master view |
| `background_keep_px` | `[w, h]`: keep this top-left pixel region of background pictures unchanged (for angled corner art) |
| `forbidden_strings` | Source strings that the self-check must not find in the master, layouts or theme |
| `banned_colors` | Hex colors that must not appear in the master, layouts or theme (default none) |
| `labels` | Replacement text by length: `{"short": ..., "medium": ..., "long": ...}` for up to 6, 7 to 15, and 16 or more characters. Defaults `Label`, `One-line subtitle`, `One line of body text` |
| `swatches`, `type_ladder` | Material for the color token and type scale page: `[["hex", "label"], ...]` and a list of font sizes in pt such as `[28, 20, 14, 11]` |
| `harvest` | `[["part name", slide number, [x0, y0, x1, y1]], ...]`: slide numbers start at 1; the box is left, top, right, bottom in inches on the source slide. Top-level shapes lying completely inside the box are taken |

When harvested shapes are relabelled, text that is only a symbol is kept as is: one or two capital letters, one or two digits, or a single Hangul syllable (badges such as `A`, `01`). Layout text is changed only through `layout_text`.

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

Vertical coordinates are not changed. When the height stays the same, as it does from 4:3 (10 x 7.5 in) to standard widescreen (13.333 x 7.5 in), every shape keeps its vertical position; text in widened shapes can still wrap differently, so look at the result. If the height changes, the engine prints a warning and leaves the vertical layout to you.

## Source-faithful rebuild (faithful)

Use this workflow when you have a PPTX and a reference PDF and want to preserve the original proportions
and stacking order on a widescreen slide. It copies supported PDF paths into editable PowerPoint shapes,
corrects aspect ratios and compares the result with the source page. A prepared PPTX can supply editable
text and tables.

Run the [synthetic example](examples/faithful/make_synthetic.py) from the repository root with a fresh
output directory. It creates both inputs, fills in their hashes in a copy of the
[profile](examples/faithful/profile.json), runs all four commands and checks three deliberate edits.

```bash
python -X utf8 examples/faithful/make_synthetic.py examples/out/faithful
```

Open `examples/out/faithful/normal.pptx` for the editable result and `report.md` in the same directory for the normal check. The example exits 0 when the control passes and all three defects are caught. Its top-level `result.json` records the individual results.

| Reference PDF (4:3) | Rebuild (16:9) | Reversed overlap (rejected) |
|---|---|---|
| ![Orange rectangle in front of blue in the reference](docs/images/faithful_source.png) | ![Centered shapes with the original overlap and a round green circle](docs/images/faithful_rebuilt.png) | ![Blue rectangle now covers the orange one](docs/images/faithful_order.png) |

| Single edit | Check that catches it | Check exit code |
|---|---|---|
| None | All four checks pass | 0 |
| Widen the frame stroke from 1 to 10 pt | Visual score falls below the baseline | 1 |
| Reverse the two overlapping rectangles | Stacking order and visual score | 1 |
| Widen the circle by 15% | Aspect ratio and visual score | 1 |

To run each command yourself, use the inputs and baseline from that example. These commands write a second set of files, so they can run immediately after the example. Choose new output names for subsequent runs.

```bash
cd examples/out/faithful
python ../../../scripts/deck_form_extract.py faithful-extract profile.json --out rebuilt.pptx --manifest map.json
python ../../../scripts/deck_form_extract.py faithful-aspect profile.json --deck rebuilt.pptx --manifest map.json --out fixed.pptx --log ratios.json
python ../../../scripts/deck_form_extract.py faithful-check profile.json --deck fixed.pptx --out checks --axes score,aspect,shape,type --baseline baseline
python ../../../scripts/deck_form_extract.py faithful-report --result checks/result.json --out checks.md --json checks.json
cd ../../..
```

1. `faithful-extract` maps source paths to PowerPoint shape IDs in the manifest.
2. `faithful-aspect` uses that map to correct eligible shapes and logs the changes.
3. `faithful-check` compares visual similarity, proportions, shape order and effects, and text size and weight. Omit `--baseline` on the first run. A check exits 1 on a failed comparison and 2 on invalid input or an execution error.
4. `faithful-report` verifies the linked check files and summarizes them in Markdown and optional JSON.

In the [faithful profile](docs/faithful_profile.md), set `source` and `out` at the root.
Under `faithful`, set `version` to 1, point `pdf` to the reference and map slide numbers to PDF pages in `pages`.
Choose `content` (`blank` or `prepared`), exclude regions with `masks`, and tune `aspect`, `layouts`,
`colors`, text `roles` and `thresholds` as needed.

The visual metric uses a fixed **960 × 540** canvas. PDF paths cannot recover a slide master, photos,
table structure or editable text from outlined letters. Outlines can appear as ordinary shapes. Supply
content in the PPTX and inspect the rendered slides, especially near clipping paths and blended fills.

## PDF tables to PowerPoint tables

```bash
python examples/tables/make_sample_pdf.py examples/out/tables.pdf
python scripts/pdf_tables.py examples/out/tables.pdf --pages 1-3 --out examples/out/tables.pptx --map examples/out/tables.json
python scripts/deck_check.py text --source examples/out/tables.pdf --deck examples/out/tables.pptx --map examples/out/tables.json
```

The example PDF holds invented library figures in a ruled table, a table with merged cells, and a table without borders.
Each page becomes one 960 x 540 pt slide with the table in the same place. Cell text, merged ranges, fills, text size, color,
weight and alignment are kept. Only tables are converted; headings and body text around them stay behind.

![A page with a merged-cell table on the left, the editable PowerPoint table on the right](docs/images/table_before_after.png)

- `--map` records where each table came from, so the last command compares only the tables, not the page headings,
  and also reports characters that the slide has too many.
- `--style` takes a [style file](#style-file). Only its fonts are used here.
- Borders become a thin grid in one color. A gradient fill becomes its most common color.
- A table without borders needs at least three columns, because two columns look the same as a list of terms.
- The tool prints a note for cells without borders, for table grids without readable text (scans, outlined letters), and for
  empty cells that show a drawing. It does not recognise characters in images. Compare those pages by eye.

## Parts library

A parts library is a deck with one reusable part per slide: a table, a chart, a process row. Each part is one named group
(or one table), so a click, copy and paste moves it into another deck. All parts stay editable.

```bash
python scripts/deck_parts.py build examples/parts/sample_parts.py examples/out/parts.pptx --style examples/parts/style.json
python scripts/deck_parts.py check examples/out/parts.pptx --style examples/parts/style.json
```

![Six of the seven example parts: table, two charts, comparison, process and list](docs/images/parts_library.png)

Parts are short Python functions in a file you pass to `build`. The file runs as code, so only use files you trust.
Copy [`examples/parts/sample_parts.py`](examples/parts/sample_parts.py) and change it; the drawing methods and the text markup
are described at the top of [`scripts/parts_kit.py`](scripts/parts_kit.py).

`check` reports slides without exactly one named part, duplicate names, pictures, text boxes that do not wrap, lines that lost
their shapes, chart sheets that differ from the drawn values, totals that differ from their formula, and the layout faults listed
under [Deck checks](#deck-checks). Two more commands use PowerPoint:

```bash
python scripts/deck_parts.py paste examples/out/parts.pptx your_deck.pptx
python scripts/deck_parts.py chart examples/out/parts.pptx
```

`paste` copies every part into a temporary copy of your deck and checks its size and text fit there. `chart` edits the first value of
each chart sheet and checks that the chart and its totals follow.

### Style file

Colors and fonts are not written in the code. Every key is optional, unknown keys are rejected, and
[`examples/parts/style.json`](examples/parts/style.json) shows all of them.

| Key | Meaning |
|---|---|
| `colors` | Six hex digits per role: `primary`, `primary_dark`, `secondary`, `text`, `muted`, `line`, `surface`, `white`, `highlight_on_dark` |
| `fonts` | `latin` and `east_asian` font names. They must be installed where the deck is opened |
| `font_files` | `regular` and `bold` font file paths, relative to the style file, used to estimate text width. Without them the estimate uses a built-in font |
| `language` | Proofing language of the text, for example `en-US` |

![The same part with two style files](docs/images/parts_restyled.png)

## Deck checks

`deck_check.py` works on any .pptx file. Each command exits 0 without defects, 1 with defects, and 2 on invalid input or an error.

```bash
python scripts/deck_check.py text --source source.pdf --deck result.pptx
python scripts/deck_check.py layout result.pptx
python scripts/deck_check.py reopen result.pptx
```

- `text` counts the characters of a source PDF or PPTX and lists those missing in the deck, plus characters that show as empty boxes.
  Pages and slides are compared one to one when their numbers match; choose them with `--pages` and `--slides`. Use `--ignore` for marks
  such as typed bullets. Reordered characters give a note only. Text inside pictures or drawn as outlines cannot be read; a source with no
  readable text at all exits 2. Numbers in charts are not compared.
- `layout` finds shapes and text outside the slide, overlapping text, and straight lines crossing text. Text size is an estimate.
  Rotated text and text that inherits its size are counted as not measured. Table cells, chart contents and bent lines are not checked.
- `reopen` changes one text in a copy with PowerPoint, saves it, opens it again, and compares slides, shapes and the edit.

None of these replaces looking at every slide.

## Self-test

```bash
python tests/selftest.py
```

The last line should read `SELFTEST cases=37 failed=0` with exit code 0. The first 25 cases cover the
original template workflow, including geometry, harvested shapes, text replacement, Office colors,
custom labels, document properties and source preservation. The remaining cases cover the four faithful
commands, profile validation, the normal control, three defects, renderer cleanup and the report.
Missing LibreOffice makes the rendering cases fail with an explanation.

The table, parts and deck check tools have their own tests:

```bash
python tests/selftest_tools.py        # no PowerPoint or LibreOffice needed, ends with SELFTEST cases=54 failed=0
python tests/selftest_powerpoint.py   # Windows with PowerPoint and Excel, ends with SELFTEST cases=7 failed=0
```

Both show that good input passes and that each deliberate defect is caught.

The engine's own checks can be run on any output:

```bash
python scripts/deck_form_extract.py profile.json --selftest     # six checks on the template
python scripts/deck_form_extract.py --docprops-selftest         # document property reset, positive and negative case
python scripts/deck_form_extract.py --docprops a.pptx b.pptx    # reset properties of decks saved by other scripts
```

## Limitations

Found only by looking (no error, no warning):

- **Look at every slide after extraction.** Overlaps, clipping, changed text wrapping and broken spacing cannot be found by checking the XML; render the deck (PowerPoint export, or LibreOffice to PDF) and look.
- **Text baked into background pictures stays.** A cover whose title is part of the background image cannot be cleaned; redraw it with a `custom_layouts` hook.
- **Theme effect styles are not removed.** Shapes that reference a theme effect style (`a:effectRef`) can still show a soft shadow in some renderers; only explicit shadows are removed.
- **Palette slides are not searched** by `forbidden_strings` and `banned_colors`, which check the master, layouts and theme only. Harvested text is replaced by labels, but a harvested shape keeps its own colors.
- **Document properties live outside the slides.** The engine resets them on what it saves; decks you save later with other scripts need `--docprops` again.

Reported, or refused by PowerPoint:

- **Copied shapes lose their relationships.** Picture bullets, picture fills and pictures are replaced on harvest. If a relationship reference still survives, the engine prints a warning, and PowerPoint refuses to export that slide with `Illegal value`. (Duplicate shape ids cause the same refusal; the engine renumbers ids on every slide it builds.)
- **Height changes are not handled**: the engine prints a warning (see above).

Not supported:

- **Rebuilding whole PDF pages as slides.** `pdf_tables.py` converts tables only.
- **PDF-only template extraction.** The palette workflow needs native PowerPoint layouts and shape
  names. The faithful workflow uses a PDF as a visual reference alongside a PPTX. It cannot infer master
  slides, original photos, table semantics or the wording of outlined text.

## Support scope

This tool is provided as is, without warranty (see [LICENSE](LICENSE)). Real decks vary widely, so problems with individual real-world decks are not debugged or supported. Issues are accepted only when they include a synthetic deck that reproduces the problem (for example, built with python-pptx like `examples/make_sample_deck.py`), the profile, and the command used. Do not attach real or confidential decks.

## License

The code in this repository is MIT, see [LICENSE](LICENSE).

### PyMuPDF license

PyMuPDF is not part of this repository; pip installs it separately. It is dual-licensed by Artifex: GNU AGPL 3.0, or a commercial
license (see the [PyMuPDF license page](https://pymupdf.readthedocs.io/en/latest/about.html#license-and-copyright)).
The MIT license of this repository does not change those terms. If you distribute a program that includes PyMuPDF, or offer one over a
network, check whether the AGPL conditions fit your project or whether you need the commercial license. This is a pointer, not legal advice.

`requirements.txt` stays on PyMuPDF 1.x. Version 2 changed how tables are found, and it also installs `pymupdf_layout` and
`pymupdf4llm`, whose terms you would have to check as well.

These scripts import PyMuPDF: `pdf_tables.py`, `deck_check.py text` when the source is a PDF, and all `faithful-*` commands.
These work without it: template extraction, `survey_deck.py`, `deck_parts.py`, `deck_check.py layout`, `deck_check.py reopen`, and
`deck_check.py text` with a PPTX source. To avoid it, install the other packages from `requirements.txt` by name.

### Credit

The layout check was written for this repository after studying the diagram verifier of
[ppt-master](https://github.com/hugohe3/ppt-master) (MIT).
