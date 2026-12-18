# Source-faithful rebuild profile

Use a UTF-8 JSON file. At the root, `source` names a read-only PPTX and `out` names a new PPTX. Resolve
paths in the profile relative to its directory and command-line paths relative to the current working
directory. The root `name` defaults to the profile filename without its extension. The default `target`
is `[12192000, 6858000]` EMU (960 × 540 pt). Use six-digit RGB values in the root `theme`. Coordinates
below are in points. The original `harvest` boxes use inches.

For a working example, follow the [README](../README.md#source-faithful-rebuild-faithful). The [example generator](../examples/faithful/make_synthetic.py) creates the PPTX and PDF and adds their hashes to the [example profile](../examples/faithful/profile.json).

## Fields

All keys below belong to `faithful`. Required fields have no default. Omitting an optional object
applies the defaults for its children. Use finite numbers and one-based integer slide and page numbers.
In the tables, `*` denotes a user-defined name and `[]` denotes each array entry. The validator rejects
unknown fields.

| Key | Type | Required | Default | Meaning or example |
|---|---|---|---|---|
| `version` | integer | yes | — | Use `1`. |
| `id` | string | no | root name | Stable identifier such as `sample`. It does not select special behavior. |
| `kind` | enum | no | `template` | Also accepts `example`. |
| `pdf` | path | yes | — | `input/reference.pdf` supplies the document named `main`. |
| `pdf_sha256` | 64 hex digits | for a pinned run | computed on read | Must match the reference PDF. |
| `documents` | object | no | `{}` | Each entry requires `pdf` and accepts `pdf_sha256`. Example `{"alt":{"pdf":"extra.pdf"}}`. The name `main` is reserved. |
| `content` | enum | no | `blank` | Create new slides on a blank layout, or use `prepared` to preserve slide numbering and selected content. |
| `source_sha256` | 64 hex digits | for text replacement | — | Pin the prepared PPTX to its exact bytes. |
| `pages` | array of objects | yes | — | At least one mapping, e.g. `[{"slide":1,"page":1}]`. |
| `pages[].slide` | positive integer | yes | — | Actual output slide number. |
| `pages[].page` | positive integer or null | yes | — | Source page for direct comparison. |
| `pages[].doc` | string | no | `main` | Select a document, e.g. `alt`. |
| `pages[].label` | string | no | slide number as text | A descriptive label such as `header`. |
| `pages[].mapped` | boolean | no | true for a numbered page | Set to false for an adapted slide. |
| `pages[].fallback` | positive integer or null | no | `null` | A page supplying common decoration for an unmapped slide. |
| `pages[].check` | boolean | no | value of `mapped` | False builds the slide without checking it. |
| `pages[].layout` | string or null | no | `null` | Key in `layouts`, e.g. `panel`. |
| `masks` | array of objects | no | `[]` | Exclude regions such as logos, photos and outlined text. |
| `masks[].doc`, `masks[].page` | string, positive integer | page only | `main`, page required | The document and page containing the region. |
| `masks[].box` | four numbers | yes | — | PDF coordinates `[left, top, right, bottom]`, e.g. `[20,15,110,54]`. |
| `masks[].reason` | string | yes | — | A reason such as `logo` or `photo`. |
| `masks[].scope` | enum | no | `extract` | `extract` excludes paths during construction. `both` also excludes the region from visual scoring. |
| `aspect` | object | no | `{}` | Select shapes for ratio correction. |
| `aspect.mode` | enum | no | `height-center` | Fit uniformly to the slide height and center horizontally. |
| `aspect.min_short_pt` | nonnegative number | no | 1 | Minimum short side in points. |
| `aspect.max_short_fraction`, `aspect.max_long_fraction` | numbers in [0,1] | no | 0.15, 0.48 | Limits relative to the normalized source width. |
| `aspect.ratio_range` | two positive numbers | no | `[0.08333333333333333,12]` | Lower and upper ratios, from 1/12 to 12 by default. |
| `aspect.tolerance` | nonnegative number | no | 0.03 | ±3% by default, with a 1e-9 numerical allowance. |
| `aspect.lock`, `aspect.stretch` | arrays of references | no | `[]` each | `["1:V2"]` refers to source vector V2 on output slide 1. Mark full-width strips explicitly for stretching. |
| `colors` | object | no | `{}` | Unmapped colors keep their original values. |
| `colors.tokens` | RGB to theme slot | no | `{}` | `{"336699":"accent1"}` looks up the replacement RGB in the root theme. |
| `colors.stops` | name to slot array | no | `{}` | Use at least two slots, e.g. `{"band":["accent1","accent2"]}`. |
| `colors.curves` | slide number string to object | no | `{}` | `{"2":{"points":[[0,0],[1,1]],"neutral":false}}`. Each curve needs `points`. |
| `roles` | name to object | no | `{}` | `{"title":{"page":1,"at":[72,90],"min_pt":12}}`. Supply `page` and `at`. Defaults are `main` for `doc` and 12 for `min_pt`. |
| `layouts` | name to object | no | `{}` | Example `{"panel":{"vectors":[{"id":"V2","anchor":"right"}]}}`. |
| `layouts.*.vectors` | array of objects | no | all eligible unmasked paths | Supply `id`. The default `anchor` is `center`. Alternatives are `left`, `right` and `band`. The slide supplies `doc` and `page` by default. Optional `box` sets output coordinates, `fill` sets RGB and `stops` names a ramp. |
| `layouts.*.vectors[].order` | integer | no | source `seqno` | Override stacking order for selected paths. The manifest also records the source order. |
| `layouts.*.vectors[].gradient`, `dash` | object, enum | no | source styling | A gradient needs at least two `rgb` entries and an `angle` from 0 up to but excluding 360 degrees. Choose only one of `gradient`, `stops` and `fill`. Dash options are `dot`, `dash` and `sysDot`. |
| `layouts.*.objects` | array of objects | no | `[]` | Each entry needs a prepared shape ID, e.g. `{"id":7,"box":[90,80,300,115],"role":"title"}`. Omit `box` or `role` to retain the corresponding values. |
| `layouts.*.objects[].columns`, `row_heights` | arrays of positive numbers | no | existing table | Column weights such as `[1,2,1]` and row heights in points such as `[20,30,30]` must match the table dimensions. |
| `layouts.*.objects[].leading_pt` | positive number | no | measured for the role | Line spacing in points, e.g. 12.4. |
| `layouts.*.samples` | array of objects | no | `[]` | `{"box":[0,0,120,20],"test":[["b","r",24],["b","g",12]]}` keeps pixels meeting both channel-difference limits. The second operand may be an integer. |
| `type.bold_markers` | array of strings | no | `["bold","black","heavy"]` | Supply the font name markers used to detect bold text. |
| `text_font` | string | no | unspecified | Typeface for text and table elements. |
| `cell_styles` | array of objects | no | `[]` | Indexed table cell formats described below. |
| `layouts.*.elements`, `replace_text` | arrays | no | `[]` each | Explicit shapes, text or tables and the prepared text IDs they replace. |
| `metric` | string | no | `v1-960-540-ssim11-sobel80-ciede2000-20` | Select the fixed visual calculation. See the separate masked variant below. |
| `baseline` | check name to path | for comparisons | `{}` | Example `{"score":"refs/score.json"}`. A command-line baseline directory can also supply these files. |
| `thresholds` | object | no | `{}` | Only the following settings can be adjusted. |

## Thresholds

All fields under `faithful.thresholds` are optional.

| Key | Type | Default | Effect |
|---|---|---|---|
| `score_mode` | enum | `available` without a baseline | With a baseline, choose `per_slide` or `mean_drop`. |
| `score_min` | number or null | `null` | An additional floor for each slide, e.g. 0.90. |
| `mean_drop` | nonnegative number | 0 | Maximum allowed decrease in mean score by kind, e.g. 0.01. |
| `check_raster_colors` | boolean | false | Compare color differences for each reference image. |
| `coverage_warn` | number in [0,1] | 0.05 | Warn when fewer than 5% of eligible items match. |
| `min_matched_fraction` | number in [0,1] | 0.8 | Minimum match count relative to the baseline count. |
| `shape_order` | enum | `all` | Use `overlap` to assess only intersecting pairs. |
| `order_min`, `effect_errors_max` | number in [0,1], nonnegative integer | 1, 0 | Minimum order agreement and maximum count of missing, extra or unmatched effects. |
| `type_floor_pt`, `type_error_pt` | positive number, nonnegative number | 12, 1 | Minimum font size and maximum absolute size error in points. |
| `type_mean_increase_pt`, `bold_rate_increase` | nonnegative number, number in [0,1] | 0.5, 0 | Maximum increase in mean absolute size error and bold mismatch rate relative to the baseline. |

## Validation and placement

Unknown document, slot, layout or object references, reversed boxes, out-of-range pages, duplicate slide
numbers and conflicting locks and stretches are errors. Blank slides must be consecutive starting at 1.
A prepared deck keeps its slide count and order. Omitted slides are not scored.

For `page: null`, both `mapped` and `check` must be false. Without a fallback, only an unchanged prepared slide without a layout is allowed. Include at least one slide to check. All output paths must be new and distinct from the inputs.

Select the document and page in `pages`. Vector IDs start at `V1` in the order returned by
`get_drawings()`. The source stacking order comes from `seqno`. Multiple placements of a path are
distinguished by their position in the placement list. Use `order` for exceptions.

When replacing decoration in a prepared slide, the engine retains nonempty text boxes, tables, charts
and groups. Name other top-level shapes in `objects` to keep them. The manifest lists discarded shape
IDs in `removed`. Use a null page for a slide without a direct match and supply a fallback only when
needed.

### Masks

The engine accounts for page rotation before transforming top-left PDF coordinates. Even a partial
intersection excludes the whole path by default. The manifest records the vector ID, reason and overlap.
If that removes a needed outline, separate the source paths and select the required vectors. Explicit
selection cannot override an exclusion.

With `scope` set to `both`, select `v1-960-540-ssim11-sobel80-ciede2000-20-masked`. This removes the
same normalized pixels on both sides, including in the auxiliary calculation. The ordinary metric
rejects bilateral masks. Keep baselines separate by metric and mask hash.

### Shapes and colors

After rotation correction, the page scales uniformly to the target height. The left, center and right
anchors allocate none, half or all of the spare horizontal space to the left margin. Use `band` or
`stretch` to adjust strips. Small closed shapes and locked shapes keep their proportions. Free-form
paths retain line segments and Bezier control points.

Map source colors to theme slots with `tokens`. Named `stops` create evenly spaced gradients in slot
order. For a luminance curve, input values must increase strictly and output values must never decrease.
Both are in [0,1]. Setting `neutral` to true adds neutral colors as interpolation candidates. Sampling
records the outline and median color of pixels satisfying every test at 300 dpi.

### Explicit text and tables

Each element needs `kind`, a point `box` and an integer `order`. For `text`, supply `role`, `value`,
`color` and `align` (left, center or right). Optional settings include `pt`, `leading_pt`, `bold` and
`vertical`. For `rect` and `oval`, supply `fill` and optionally a gradient. A rectangle can also specify
a polygon of at least three points.

To replace prepared text, pin `source_sha256` and list the shape IDs in `replace_text`. These IDs must
be unique and separate from `objects`. A value can be a string or a reference such as
`{"id":7,"span":[0,5]}`. A span uses zero-based offsets and excludes its end. Omit it for the full text.

A `table` element takes positive `columns` and `row_heights`, a `styles` matrix and either a prepared
table `id` or a `values` matrix. Both matrices must match the table size. Each style index starts at
zero. Use null for a spanned cell. Each cell style requires `fill`, `color`, `pt`, `bold`, `leading_pt`,
a pair of nonnegative `margin` values and two `edges` entries (vertical and horizontal). Each edge is
`[width, RGB, dotted]`.

## Scores and baselines

The fixed 960 × 540 score averages structural similarity (SSIM), a similarity derived from color
difference, and edge intersection over union when the edge union is nonempty. The primary calculation
excludes text and images. Only when it lacks support does the auxiliary calculation restore image
regions. Any bilateral exclusions still apply.

Use the individual check files such as `score.json` as baselines. Match the ID, kind, slide number,
reference PDF hash and page, metric, masks and scoring basis. For older records, the source PDF must be
available to verify a missing hash and the comparison keys must agree. When the profile and `--baseline`
specify the same check, they must resolve to the same file. With a score baseline, omitting `score_mode`
selects `per_slide` and explicitly choosing `available` is an error. The `mean_drop` mode also records
individual changes and declines.

A fresh render produces `render.pdf` and `render.render.json`. Reusing `--render name.pdf` requires a
sibling `name.render.json` with matching `deck_sha256`, `pdf_sha256` and `pages`. For a deck without
text, select `--axes score,aspect,shape`. A selected comparison that needs matched pairs fails if none
are available.

## Synthetic profile

This example shows where the settings go. Supply a synthetic `blank.pptx` with a blank layout and a matching reference PDF for this configuration.

```json
{
  "name": "sample",
  "source": "blank.pptx",
  "out": "out/vector.pptx",
  "target": [12192000, 6858000],
  "theme": {"accent1": "336699"},
  "harvest": [],
  "faithful": {
    "version": 1,
    "pdf": "input/reference.pdf",
    "kind": "template",
    "pages": [{"slide": 1, "page": 1, "label": "panel"}],
    "masks": [{"page": 1, "box": [20, 15, 110, 54], "reason": "logo"}],
    "aspect": {"mode": "height-center", "tolerance": 0.03},
    "colors": {"tokens": {"336699": "accent1"}},
    "thresholds": {"score_mode": "available", "shape_order": "all"}
  }
}
```
