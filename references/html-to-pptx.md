# HTML to PPTX

Use `scripts/html-to-pptx.js` when the visual quality of native PptxGenJS shapes is not enough.
The converter renders HTML in a browser, screenshots visual modules, then overlays editable text using
the computed HTML position, color, font, size, weight, and alignment.

## Command

```bash
npm --prefix scripts run html-to-pptx -- --html path/to/deck.html --out output/deck.pptx --width 960 --height 540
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
- Use `data-ppt-component`, `data-ppt-module`, or `data-ppt-snapshot` on any div/card/chart/icon cluster
  that should become a separate image layer in PPT.
- Use normal `<table>` markup for tabular content. The converter reads rows, cells, approximate column widths,
  row heights, font styles, fills, and alignment, then outputs a native PPT table.

## Options

```bash
node scripts/html-to-pptx.js --html deck.html --out output/deck.pptx \
  --slide-selector ".slide" \
  --snapshot-selector "[data-ppt-component]" \
  --background-selector "[data-ppt-background]" \
  --template-pptx monthly-report-template.pptx \
  --width 960 --height 540
```

Useful flags:

- `--no-module-screenshots`: intentionally use a single full-slide visual layer.
- `--visual-tables`: keep HTML tables as visual screenshots; use only when exact CSS styling matters more than editability.
- `--template-pptx <path>`: read the target deck's slide size and export with the same canvas, preventing PowerPoint/WPS from shrinking copied content.
- `--no-text`: export visual screenshots only.
- `--browser-channel msedge`: use an installed Edge browser if Playwright's bundled Chromium is unavailable.
- `--keep-assets`: keep temporary screenshot PNG assets beside the output for inspection.
- `--no-validate`: skip post-export PPTX validation.

## Practical Rules

- Build PPTX-bound HTML slides at a stable `960x540` 16:9 size by default. This maps
  CSS pixels to PowerPoint points cleanly on the default `10 x 5.625` inch canvas:
  `20px` becomes about `15pt`, `16px` becomes about `12pt`, and `14px` becomes about
  `10.5pt`.
- Larger preview canvases are acceptable only if font sizes are scaled with the canvas:
  on `1280x720`, multiply the `960x540` CSS font sizes by `1.333`; on `1600x900`,
  multiply by `1.667`; on `1920x1080`, multiply by `2`. Otherwise editable PPT text
  will export with smaller point sizes even if the browser preview looks correct.
- The exported PPTX defaults to a `10 x 5.625` inch 16:9 canvas. When copying into an existing deck,
  pass `--template-pptx <target.pptx>` so the output matches that deck's exact slide size and avoids
  PowerPoint/WPS scaling copied content smaller.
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
- Keep content in cards, panels, image blocks, charts, or tables. This helps automatic component detection
  split the page into editable text, native tables, and separate visual screenshot layers.
- Put `data-ppt-component` on cards, charts, icon groups, complex shapes, and decorative modules.
- Keep important text in normal DOM text elements (`h1`, `p`, `span`, `li`, etc.) so it can be recreated as editable PPT text.
- For exact text grouping, mark the preferred element with `data-ppt-text`.
