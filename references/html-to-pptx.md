# HTML to PPTX

Use `scripts/html-to-pptx.js` when HTML authoring is faster than hand-writing native PptxGenJS slides.
The converter renders HTML in a browser, preserves object types where possible, then overlays editable
text using the computed HTML position, color, font, size, weight, effects, and alignment.

Object-type preservation is mandatory by default:

- CSS boxes, cards, panels, dividers, callouts, ovals/circles, and thin lines become native PPT shapes.
- HTML `<table>` elements become native PPT tables.
- HTML `<img>` elements become PPT picture objects.
- Inline SVG line icons become native PPT icon shapes.
- DOM text becomes editable PPT text.
- Screenshot layers are only for explicitly marked complex visual modules or backgrounds.
- Simple rounded/shadow/bordered shapes stay native even if old HTML mistakenly marked them with
  `data-ppt-component`; use `data-ppt-force-snapshot` only for intentional raster modules.

## Command

```bash
npm --prefix scripts run html-to-pptx -- --html path/to/deck.html --out output/deck.pptx --width 1280 --height 720
```

For a multi-file HTML deck, pass the slide directory instead of the iframe/index page:

```bash
npm --prefix scripts run html-to-pptx -- --slides-dir path/to/slides --out output/deck.pptx --width 1280 --height 720
```

If Playwright is not installed yet:

```bash
npm --prefix scripts install
npx --prefix scripts playwright install chromium
```

## Markup

Slides are discovered with this default selector:

```css
[data-slide], .slide, .ppt-slide, section
```

Visual modules are screenshotted with this default selector:

```css
[data-ppt-snapshot], [data-ppt-component], [data-ppt-module],
.ppt-snapshot, .ppt-component, .ppt-module
```

Native shape candidates are detected automatically from simple CSS backgrounds, borders, radii, and
thin lines. Use this optional selector only when auto-detection misses a simple shape:

```css
[data-ppt-shape], .ppt-shape
```

Optional non-editable backgrounds are screenshotted only when explicitly marked with this selector:

```css
[data-ppt-background], .ppt-background, .slide-bg, .background-layer
```

Recommended structure:

```html
<section class="slide" data-slide>
  <div class="kpi-card">
    <h2>87%</h2>
    <p>Customers finished onboarding faster</p>
  </div>
</section>
```

The card above becomes a native PPT shape plus editable text. Its fill, line, border transparency, simple
outer shadow, radius approximation, and rotation are mapped to native PPT properties when possible.
Do not add `data-ppt-component` to ordinary cards or panels.

The converter must not use a full-slide content screenshot as the final result. By default it does not create
a full-slide screenshot layer. If a page background or decorative band must be rasterized, mark only that
background element with `data-ppt-background`; content modules are captured separately or recreated as native
PPT objects. HTML tables are converted to native PPT tables by default.

Unmarked visual divs are not auto-captured as screenshots by default. Simple visual divs become native PPT
shapes; pure layout wrappers are skipped. Use `data-ppt-no-shape` when a visual element should not become a
native PPT shape. Use `data-ppt-component`, `data-ppt-module`, or `data-ppt-snapshot` only when a complex
module must be rasterized.
Large snapshot modules are blocked by native-object safety by default when they cover most of a slide.
Add `data-ppt-allow-large-snapshot` or pass `--allow-large-snapshots` only when a large raster module is
intentional.

## Layer Order

PPT layer order follows insertion order: lower visual objects are written first, higher objects later. For
PPTX-bound HTML, keep stacked visuals as sibling elements on the slide, use DOM order from bottom to top,
and add a numeric `data-ppt-layer` when the visual order must be explicit.

```html
<div class="bgy-card" data-ppt-layer="10"></div>
<img class="bgy-image" src="photo.jpg" data-ppt-layer="20" alt="">
<svg class="bgy-icon" data-ppt-layer="30" aria-hidden="true">...</svg>
```

The converter sorts native shapes, native pictures, native icons, SVG fallback images, and explicit snapshot
modules, native tables, and editable text by `data-ppt-layer`, then `data-ppt-z`, then `data-ppt-z-index`,
then numeric CSS `z-index`, and finally DOM order. Child text/icons/tables inherit the nearest ancestor's
explicit `data-ppt-layer`, so a card wrapper can keep its internal content on the same PPT layer while the
parent shape still draws before its child text. Avoid relying on complex browser stacking contexts such as
nested transforms, `isolation:isolate`, `mix-blend-mode`, sticky/fixed positioning, 3D transforms, or
pseudo-element layers.

## Text Controls

- Add `data-ppt-text` to force an element to become editable PPT text.
- Add `data-ppt-no-edit` or `data-ppt-no-text` to exclude an element from editable overlays.
- Use inline SVG icons built from `line`, `polyline`, `polygon`, `rect`, `circle`, `ellipse`, or common stroked `path` elements when icon editability matters. The converter routes these as `native-icon` by default.
- Add `data-ppt-no-icon` only when an inline SVG should not be decomposed into native icon shapes.
- Add explicit line arrow attributes when a CSS line or simple SVG line needs arrowheads: `data-ppt-line-start="triangle"` and `data-ppt-line-end="triangle"`. Supported values are `none`, `arrow`, `triangle`, `stealth`, `diamond`, and `oval`. Use `data-ppt-line-dash="dash|dot|dashDot|lgDash"` for explicit dash style.
- Add `data-pptx-merge="true"` to a wrapper when multiple child paragraphs/headings should become one editable PPT text box. The converter uses the wrapper box and merges descendant `h1`-`h6`, `p`, `li`, `blockquote`, `figcaption`, and `small` text into one rich-text frame with line breaks.
- Use `data-ppt-component`, `data-ppt-module`, or `data-ppt-snapshot` on any div/card/chart/icon cluster
  that should intentionally become a separate image layer in PPT.
- Use `data-ppt-force-snapshot` only when a simple-looking wrapper must still be rasterized. Without it,
  a mis-tagged simple card/panel/divider is bypassed and recreated as a native PPT shape.
- Use `data-ppt-shape` or `.ppt-shape` for a simple visual wrapper that must become a native PPT shape.
- Use normal `<table>` markup for tabular content. The converter reads rows, cells, approximate column widths,
  row heights, font styles, fills, and alignment, then outputs a native PPT table.
- Add `.placeholder` or `data-ppt-placeholder="name"` to mark chart/data insertion slots when no source data is available. The converter logs each placeholder's PPT coordinates and writes them into the manifest so a follow-up native PPT pass can add charts or other objects at the same location.
- Add `data-ppt-chart="bar|line|pie"` plus explicit JSON in `data-ppt-chart-data` or an inner `<script type="application/json">` when the chart should become a native PPT chart. The converter does not infer data from canvas/SVG pixels.
- Use semantic `<ul>/<ol><li>...</li></ul/ol>` for lists. Standalone `<li>` elements are exported with native PPT bullet or numbering options. Do not type manual bullet characters such as `•`, `-`, or `*`; `--strict-authoring` rejects those outside real `<li>` elements.
- CSS `text-transform: uppercase | lowercase | capitalize` is applied to editable text overlays, including inline rich-text runs and native table text.
- Basic rotated text is supported for `transform: rotate(...)`, CSS matrix transforms, and `writing-mode: vertical-rl | vertical-lr`; the converter maps the computed angle to the PPT text box `rotate` option. Keep rotated text blocks simple and verify alignment after export.

## Options

```bash
node scripts/html-to-pptx.js --html deck.html --out output/deck.pptx \
  --slide-selector ".slide" \
  --snapshot-selector "[data-ppt-component]" \
  --shape-selector "[data-ppt-shape]" \
  --background-selector "[data-ppt-background]" \
  --template-pptx monthly-report-template.pptx \
  --width 1280 --height 720 \
  --screenshot-scale 1 \
  --text-width-buffer 0.35 \
  --strict-authoring

# Or, for a multi-file deck:
node scripts/html-to-pptx.js --slides-dir slides --out output/deck.pptx \
  --width 1280 --height 720 \
  --screenshot-scale 1 \
  --text-width-buffer 0.35 \
  --strict-authoring
```

Useful flags:

- `--html <file>`: convert a single HTML file containing one or more slide elements.
- `--slides-dir <dir>` / `--slides <dir>`: convert each `.html`/`.htm` file in a directory as one or more slides, sorted by filename. Use this for BGY-style `slides/01-*.html` decks; do not pass an iframe-based `index.html` overview.
- `--wait-until <load|domcontentloaded|networkidle>`: page load gate. Default `domcontentloaded`; use `load` or `networkidle`
  only for pages with late network-rendered content.
- `--image-decode-timeout <ms>`: wait for `<img>` decode after load. Default `3000`.
- `--screenshot-scale <n>`: Playwright device scale factor for screenshots. Default `1`; use
  `1.25` or `1.5` only for high-fidelity raster exceptions.
- `--no-module-screenshots`: legacy full-slide visual layer. It fails unless paired with
  `--allow-full-slide-image`.
- `--allow-full-slide-image`: permit one full-slide image layer for intentional raster exports only.
- `--allow-large-snapshots`: permit explicit snapshot modules that cover most of a slide.
- `--no-native-safety`: disable large-snapshot/native-object safety checks; avoid for deliverables.
- `--auto-snapshots`: legacy fallback that also screenshots unmarked visual divs/SVG/canvas. Avoid it for editable deliverables.
- `--fast-images` / `--no-fast-images`: by default simple local/data `<img>` elements are embedded
  directly instead of screenshotted. Simple raster images with `object-fit: cover`, `contain`, or
  `scale-down` use PptxGenJS native image sizing when there is no radius, border, filter, mask, or
  clip-path. Use `--no-fast-images` only when CSS crop/filter/radius fidelity matters more than speed.
- `--visual-tables`: keep HTML tables as visual screenshots; use only when exact CSS styling matters more than editability.
- `--template-pptx <path>`: read the target deck's slide size and export with the same canvas, preventing PowerPoint/WPS from shrinking copied content.
- `--text-width-buffer <ratio>`: expand editable text boxes horizontally to reduce unexpected WPS/PowerPoint wrapping from font metric differences. Default: `0.35`.
- `--force-font-face <name>`: override all editable text and native table fonts. By default the converter follows the HTML computed `font-family`.
- `--no-text`: export visual screenshots only.
- `--browser-channel msedge`: use an installed Edge browser if Playwright's bundled Chromium is unavailable.
- `--keep-assets`: keep temporary screenshot PNG assets beside the output for inspection.
- `--debug-overlay`: write per-slide color-coded diagnostic PNGs beside the output. Each element is boxed by its decision: editable text (green), native shape (cyan), native image (teal), native icon (olive), SVG fallback image (amber), snapshot module (orange), background (blue), native table (purple), skipped `data-ppt-no-edit`/`aria-hidden` (red). Use it to see exactly which DOM element became which PPT layer.
- `--no-validate`: skip post-export PPTX validation.
- `--strict-authoring`: fail early when HTML contains authoring patterns that do not convert cleanly, including slide overflow, unwrapped text in layout containers, visual styling directly on text tags, manual bullet symbols, gradients/filters/masks/pseudo-elements that are not explicit snapshots, complex stacking contexts, `background-image` on layout divs, unstable table grids, invalid chart data, invalid nested `data-pptx-merge`, or empty merge containers.

## Node API

The converter can also be composed from another build script:

```js
const { convert } = require("./scripts/html-to-pptx");

await convert({
  slidesDir: "slides",
  out: "output/deck.pptx",
  width: 960,
  height: 540,
  strictAuthoring: true,
});
```

`convert()` keeps the same defaults as the CLI and returns a summary with slide, native shape, native image, native chart, snapshot module, table, text, placeholder, font, output path, file-size, `manifestPath`, `textLiftRatio`, and `diagnosticsDir` fields.

## Performance Defaults

The slow path is Playwright element screenshots. Keep exports fast by reducing screenshot work:

- Prefer `1280 x 720` authoring for PPTX-bound HTML.
- Leave `--fast-images` enabled; simple local/data `<img>` sources embed directly and skip element screenshots.
- Avoid `--debug-overlay`, `--keep-assets`, `--no-fast-images`, `--auto-snapshots`, and `--wait-until networkidle`
  during normal delivery exports.
- The normal CLI defaults are tuned for speed: `domcontentloaded`, `--image-decode-timeout 3000`,
  `--settle 0`, and `--screenshot-scale 1`. Use higher wait/scale values only for final review of
  pages with late-loading remote assets or intentional raster modules.
- Mark only true complex visuals as snapshots; every `snapshot` creates at least one browser screenshot.

## Decision Manifest And Editability

Every conversion writes `<output>.manifest.json` beside the PPTX. It is the reproducible record of how each element was routed, and it carries the editability metric:

- `summary.textLiftRatio` — fraction of PPTX-bound visible source text that was lifted as editable PPT text (`editableChars / totalChars`). Text intentionally excluded via `data-ppt-no-edit`/`data-ppt-no-text` is removed from `totalChars`, so the ratio measures "of the text that should be editable, how much actually became editable". A ratio near `1.0` is good; a low ratio means text is trapped in screenshot/background layers and will not be editable in PowerPoint.
- `summary.byDecision` — element counts per decision: `editable-text`, `native-shape`, `native-icon`, `native-image`, `native-chart`, `svg-fallback-image`, `snapshot`, `snapshot-bypassed`, `background`, `native-table`, `placeholder`, `skipped`.
- `summary.maxSnapshotCoverage`, `summary.largeSnapshots`, and `summary.bypassedSnapshots` — guardrails
  for finding full-slide or mistaken screenshot markers.
- `summary.directImages` and `summary.screenshotImages` — image performance route counts.
- `slides[].elements[]` — one entry per element with `decision`, `source` (short DOM descriptor), `locator` (relocatable `data-pptx-*` attribute), `reason`, source-px `rect`, and PPT-inch `pptRect`.

`audit-pptx` reads this manifest automatically: it prints the authoritative text-lift ratio and warns when it falls below `--min-text-lift` (default `0.85`). It also flags large image coverage, high snapshot coverage, icon fallbacks, and raster-heavy slides. When no manifest is present (e.g. a hand-authored or compile-generated PPTX), the audit falls back to PPTX-side editable-character and image-coverage heuristics. See [references/quality-gates-huashu.md](quality-gates-huashu.md).

## Image Weight And Copy-Paste Bloat

Only explicitly screenshotted visual modules/backgrounds become raster images inside `ppt/media`. Two things
make image weight matter far more than the source file size suggests:

- **Copying an element into another PPTX carries its media verbatim.** PowerPoint/WPS do not recompress
  PNGs on paste, so a single 700KB full-slide background screenshot lands in the target deck as 700KB —
  and a full-slide background is exactly what gets selected by accident when copying any element above it.
- **Deleting the pasted element does not always delete the media.** "Keep source formatting" paste can
  anchor the image (and the source slide layout/master it rode in on) so it survives even after the
  visible element is removed, leaving the target file permanently bloated. This is the "copied one slide,
  file grew dozens of times" symptom.

The converter therefore keeps every explicit screenshot small by default, so copying any element can never drag a
large image — or its leftover media — into another deck:

- Default capture uses `deviceScaleFactor: 1` for speed and acceptable screen/projector fidelity. Use
  `1.25` or `1.5` only for intentional raster modules that need extra fidelity, and avoid 2× captures.
- Background/full-slide layers are flattened onto the slide background color and re-encoded as JPEG
  (quality 85). They never need transparency, so PNG→JPEG cuts them roughly 8× with no visible loss.
- Module layers keep PNG transparency (they overlay other layers) but are recompressed and capped at a
  2000px longest edge so no single module screenshot can balloon.
- Resizing uses `fit: inside` with `withoutEnlargement`, so geometry is never changed — the `x/y/w/h`
  passed to `addImage` stays exact; only pixel dimensions shrink.

This processing needs the optional `sharp` dependency. Without it, `optimizeScreenshot` is a no-op and
the converter emits the original PNGs (still correct, just larger). Install it with:

```bash
npm --prefix scripts install sharp
```

`audit-pptx` flags regressions here: after export it reports oversized images (`--max-image-kb`, default
`300`) and excess pixel density (`--max-image-ppi`, default `200`) so a heavy screenshot never reaches a
real deck unnoticed.

## Practical Rules

- Build PPTX-bound HTML slides at a stable `1280x720` 16:9 size by default. This maps
  CSS pixels to PowerPoint points cleanly on the default standard wide `13.333 x 7.5`
  inch canvas: `20px` becomes about `15pt`, `16px` becomes about `12pt`, and `14px`
  becomes about `10.5pt`.
- Larger preview canvases are acceptable only if font sizes are scaled with the canvas:
  on `1920x1080`, multiply the `1280x720` CSS font sizes by `1.5` or export with
  `--font-scale 1.5`. Otherwise editable PPT text will export with smaller point
  sizes even if the browser preview looks correct.
- The exported PPTX defaults to a standard wide `13.333 x 7.5` inch 16:9 canvas. When copying into a non-standard existing deck,
  pass `--template-pptx <target.pptx>` so the output matches that deck's exact slide size and avoids
  PowerPoint/WPS scaling copied content smaller.
- Font handling defaults to the source HTML: the converter reads each element's computed `font-family` and writes that font into PPTX text/table runs. Do not use `--force-font-face` unless the user explicitly wants to override the HTML fonts.
- Font color, fill color/transparency, border line color/width/dash, basic outer shadow, text shadow/glow, and simple rotations should remain native PPT properties where the PptxGenJS API supports them. Do not rasterize a shape only to preserve a basic line, shadow, or font color.
- Thin CSS lines and simple SVG lines support native arrowheads through `data-ppt-line-start`, `data-ppt-line-end`, and `data-ppt-line-dash`. Prefer these explicit attributes over drawing arrowheads as images or SVG markers.
- Reflection, complex glow, masks, filters, clip paths, pseudo-elements, multiple stacked shadows, SVG gradients, embedded SVG images, and complex filled SVG artwork do not have a reliable general native mapping. Use an editable approximation first; add an explicit screenshot marker only when visual fidelity is more important than editability.
- Editable text boxes default to a small horizontal width buffer. Browser DOM widths are exact to browser font metrics,
  while WPS/PowerPoint may use different fallback fonts and wrap text earlier. Keep this buffer enabled unless a
  deliberately tight label must align to a boundary.
- The converter writes paragraph line spacing as multiple line spacing, not fixed point spacing. This keeps WPS line
  spacing controls editable without first resetting the paragraph to `1.0`.
- Pass `--width` and `--height` that match the CSS slide size. Font sizes are scaled from the slide's
  measured pixel size to this PPTX canvas, so mismatched viewport sizes will cause
  editable text to drift from the screenshot layer.
- Avoid `transform: scale(...)`, CSS `zoom`, viewport-relative font sizes, and root
  font-size hacks for text that must remain editable in PPTX. Use explicit `px`
  values that correspond to the intended final PPT point size.
- Keep final converted text within PPT-readable ranges: body `14-16pt`, captions
  `10-12pt`, section headings `18-24pt`, page titles `28-36pt`. The converter prints
  a per-slide font range and warns when text exports below `10pt` or `12pt`.
- Temporary screenshot assets are deleted by default after success or failure. Use `--keep-assets`
  when debugging visual layer alignment or a failed export.
- Screenshot images are auto-slimmed (backgrounds -> JPEG, modules -> compressed PNG, 1x default capture, 2000px
  cap) so copying any element into another deck cannot drag a huge image or its leftover media along.
  Install `sharp` to enable this (see [Image Weight And Copy-Paste Bloat](#image-weight-and-copy-paste-bloat)),
  and run `audit-pptx` to confirm no image exceeds the size/ppi thresholds.
- Keep content in cards, panels, image blocks, charts, or tables. This helps the converter split the page into
  native shapes, native images, editable text, native tables, and any explicitly marked screenshot layers.
- Do not put `data-ppt-component` on ordinary cards, metric boxes, dividers, or panels. Put it only on charts,
  icon groups, complex SVG/canvas visuals, pseudo-element-heavy decorations, or modules that the user accepts
  as image layers.
- Keep important text in normal DOM text elements (`h1`, `p`, `span`, `li`, etc.) so it can be recreated as editable PPT text.
- For exact text grouping, mark the preferred element with `data-ppt-text`.
- For editable multi-paragraph cards, mark the card body with `data-pptx-merge="true"` and keep text in semantic child tags:

```html
<div class="summary-card">
  <div class="summary-copy" data-pptx-merge="true">
    <h2>维修资金使用保持可控</h2>
    <p>5月完成3项审批，重点风险集中在材料补充。</p>
    <p><strong>下一步：</strong>推动2个项目进入公示。</p>
  </div>
</div>
```

- Use placeholders when a visual HTML layout reserves space for a later native chart and the source data is not yet available:

```html
<div class="chart-frame placeholder" id="completion-trend"></div>
```

The export log prints the placeholder id and `x/y/w/h` in PPT inches.
The sibling manifest also records each placeholder as `decision: "placeholder"` with source-px and PPT-inch coordinates, which is the stable hand-off for a later native chart insertion pass.

Use native charts when source data is available:

```html
<div
  class="chart-frame"
  data-ppt-chart="bar"
  data-ppt-chart-data='{"labels":["Jan","Feb","Mar"],"series":[{"name":"Completion","values":[82,91,96]}],"colors":["006D9A"]}'>
</div>
```

Supported native chart types are `bar`, `line`, and `pie`. Complex canvas/SVG charts should either provide
this explicit data contract or remain an intentional `data-ppt-snapshot`.
