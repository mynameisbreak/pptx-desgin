# HTML to PPTX

Use `scripts/html-to-pptx.js` when the visual quality of native PptxGenJS shapes is not enough.
The converter renders HTML in a browser, screenshots visual modules, then overlays editable text using
the computed HTML position, color, font, size, weight, and alignment.

## Command

```bash
npm --prefix scripts run html-to-pptx -- --html path/to/deck.html --out output/deck.pptx --width 1280 --height 720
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

Optional non-editable backgrounds are screenshotted only when explicitly marked with this selector:

```css
[data-ppt-background], .ppt-background, .slide-bg, .background-layer
```

Recommended structure:

```html
<section class="slide" data-slide>
  <div class="kpi-card" data-ppt-component>
    <h2>87%</h2>
    <p>Customers finished onboarding faster</p>
  </div>
</section>
```

The module screenshot keeps CSS backgrounds, borders, icons, SVGs, shadows, and images. Text is hidden in
the screenshot and recreated as editable PPT text boxes above the visual layer.

The converter must not use a full-slide content screenshot as the final result. By default it does not create
a full-slide screenshot layer. If a page background or decorative band must be rasterized, mark only that
background element with `data-ppt-background`; content modules are captured separately or recreated as native
PPT objects. HTML tables are converted to native PPT tables by default.

Unmarked visual divs are also auto-captured when they have their own background, border, shadow, border radius,
pseudo-element decoration, image, SVG, or canvas. Pure layout wrappers are skipped. Use `data-ppt-no-snapshot`
on any visual element that should not become a screenshot layer.

## Text Controls

- Add `data-ppt-text` to force an element to become editable PPT text.
- Add `data-ppt-no-edit` or `data-ppt-no-text` to exclude an element from editable overlays.
- Add `data-pptx-merge="true"` to a wrapper when multiple child paragraphs/headings should become one editable PPT text box. The converter uses the wrapper box and merges descendant `h1`-`h6`, `p`, `li`, `blockquote`, `figcaption`, and `small` text into one rich-text frame with line breaks.
- Use `data-ppt-component`, `data-ppt-module`, or `data-ppt-snapshot` on any div/card/chart/icon cluster
  that should become a separate image layer in PPT.
- Use normal `<table>` markup for tabular content. The converter reads rows, cells, approximate column widths,
  row heights, font styles, fills, and alignment, then outputs a native PPT table.
- Add `.placeholder` or `data-ppt-placeholder="name"` to mark chart/data insertion slots. The converter logs each placeholder's PPT coordinates during export so a follow-up native PPT pass can add charts or other objects at the same location.
- Use semantic `<ul>/<ol><li>...</li></ul/ol>` for lists. Standalone `<li>` elements are exported with native PPT bullet or numbering options. Do not type manual bullet characters such as `•`, `-`, or `*`; `--strict-authoring` rejects those outside real `<li>` elements.
- CSS `text-transform: uppercase | lowercase | capitalize` is applied to editable text overlays, including inline rich-text runs and native table text.
- Basic rotated text is supported for `transform: rotate(...)`, CSS matrix transforms, and `writing-mode: vertical-rl | vertical-lr`; the converter maps the computed angle to the PPT text box `rotate` option. Keep rotated text blocks simple and verify alignment after export.

## Options

```bash
node scripts/html-to-pptx.js --html deck.html --out output/deck.pptx \
  --slide-selector ".slide" \
  --snapshot-selector "[data-ppt-component]" \
  --background-selector "[data-ppt-background]" \
  --template-pptx monthly-report-template.pptx \
  --width 1280 --height 720 \
  --text-width-buffer 0.35 \
  --strict-authoring
```

Useful flags:

- `--no-module-screenshots`: intentionally use a single full-slide visual layer.
- `--visual-tables`: keep HTML tables as visual screenshots; use only when exact CSS styling matters more than editability.
- `--template-pptx <path>`: read the target deck's slide size and export with the same canvas, preventing PowerPoint/WPS from shrinking copied content.
- `--text-width-buffer <ratio>`: expand editable text boxes horizontally to reduce unexpected WPS/PowerPoint wrapping from font metric differences. Default: `0.35`.
- `--force-font-face <name>`: override all editable text and native table fonts. By default the converter follows the HTML computed `font-family`.
- `--no-text`: export visual screenshots only.
- `--browser-channel msedge`: use an installed Edge browser if Playwright's bundled Chromium is unavailable.
- `--keep-assets`: keep temporary screenshot PNG assets beside the output for inspection.
- `--debug-overlay`: write per-slide color-coded diagnostic PNGs beside the output. Each element is boxed by its decision: editable text (green), snapshot module (orange), background (blue), native table (purple), skipped `data-ppt-no-edit`/`aria-hidden` (red). Use it to see exactly which DOM element became which PPT layer.
- `--no-validate`: skip post-export PPTX validation.
- `--strict-authoring`: fail early when HTML contains authoring patterns that do not convert cleanly, including slide overflow, unwrapped text in layout containers, visual styling directly on text tags, manual bullet symbols, `background-image` on layout divs, invalid nested `data-pptx-merge`, or empty merge containers.

## Node API

The converter can also be composed from another build script:

```js
const { convert } = require("./scripts/html-to-pptx");

await convert({
  html: "deck.html",
  out: "output/deck.pptx",
  width: 960,
  height: 540,
  strictAuthoring: true,
});
```

`convert()` keeps the same defaults as the CLI and returns a summary with slide, module, table, text, placeholder, font, output path, file-size, `manifestPath`, `textLiftRatio`, and `diagnosticsDir` fields.

## Decision Manifest And Editability

Every conversion writes `<output>.manifest.json` beside the PPTX. It is the reproducible record of how each element was routed, and it carries the editability metric:

- `summary.textLiftRatio` — fraction of visible source text that was lifted as editable PPT text (`editableChars / (totalChars - skippedChars)`). Text intentionally excluded via `data-ppt-no-edit`/`data-ppt-no-text` is removed from the denominator, so the ratio measures "of the text that should be editable, how much actually became editable". A ratio near `1.0` is good; a low ratio means text is trapped in screenshot/background layers and will not be editable in PowerPoint.
- `summary.byDecision` — element counts per decision: `editable-text`, `snapshot`, `background`, `native-table`, `skipped`.
- `slides[].elements[]` — one entry per element with `decision`, `source` (short DOM descriptor), `locator` (relocatable `data-pptx-*` attribute), `reason`, source-px `rect`, and PPT-inch `pptRect`.

`audit-pptx` reads this manifest automatically: it prints the authoritative text-lift ratio and warns when it falls below `--min-text-lift` (default `0.45`). When no manifest is present (e.g. a hand-authored or compile-generated PPTX), the audit falls back to a PPTX-side editable-character count and a `--raster-heavy-*` heuristic. See [references/quality-gates-huashu.md](quality-gates-huashu.md).

## Image Weight And Copy-Paste Bloat

Every visual module/background becomes a raster image inside `ppt/media`. Two things make image weight
matter far more than the source file size suggests:

- **Copying an element into another PPTX carries its media verbatim.** PowerPoint/WPS do not recompress
  PNGs on paste, so a single 700KB full-slide background screenshot lands in the target deck as 700KB —
  and a full-slide background is exactly what gets selected by accident when copying any element above it.
- **Deleting the pasted element does not always delete the media.** "Keep source formatting" paste can
  anchor the image (and the source slide layout/master it rode in on) so it survives even after the
  visible element is removed, leaving the target file permanently bloated. This is the "copied one slide,
  file grew dozens of times" symptom.

The converter therefore keeps every screenshot small by default, so copying any element can never drag a
large image — or its leftover media — into another deck:

- Capture at `deviceScaleFactor: 1.5` (~144ppi on the default 13.333in canvas) — enough for screens and
  projectors, far below the 300+ppi a 2× capture produced.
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
- Temporary screenshot assets are deleted after a successful export by default. Use `--keep-assets`
  when debugging visual layer alignment.
- Screenshot images are auto-slimmed (backgrounds → JPEG, modules → compressed PNG, 1.5× capture, 2000px
  cap) so copying any element into another deck cannot drag a huge image or its leftover media along.
  Install `sharp` to enable this (see [Image Weight And Copy-Paste Bloat](#image-weight-and-copy-paste-bloat)),
  and run `audit-pptx` to confirm no image exceeds the size/ppi thresholds.
- Keep content in cards, panels, image blocks, charts, or tables. This helps automatic component detection
  split the page into editable text, native tables, and separate visual screenshot layers.
- Put `data-ppt-component` on cards, charts, icon groups, complex shapes, and decorative modules.
- Keep important text in normal DOM text elements (`h1`, `p`, `span`, `li`, etc.) so it can be recreated as editable PPT text.
- For exact text grouping, mark the preferred element with `data-ppt-text`.
- For editable multi-paragraph cards, mark the card body with `data-pptx-merge="true"` and keep text in semantic child tags:

```html
<div class="summary-card" data-ppt-component>
  <div class="summary-copy" data-pptx-merge="true">
    <h2>维修资金使用保持可控</h2>
    <p>5月完成3项审批，重点风险集中在材料补充。</p>
    <p><strong>下一步：</strong>推动2个项目进入公示。</p>
  </div>
</div>
```

- Use placeholders when a visual HTML layout reserves space for a later native chart:

```html
<div class="chart-frame placeholder" id="completion-trend"></div>
```

The export log prints the placeholder id and `x/y/w/h` in PPT inches.
