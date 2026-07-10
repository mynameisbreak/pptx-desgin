---
name: pptx-design
description: Create, plan, design, and export presentation decks as HTML previews or editable PPTX files. Use when the user asks for PPT, PowerPoint, slides, slide decks, pitch decks, report decks, training decks, business presentations, presentation content planning, visual slide design, HTML slide previews, or high-fidelity HTML-to-PPTX conversion with editable text.
---

# PPTX Design

Use this skill to turn a presentation request into a structured, visually consistent deck. Prefer a compact workflow: clarify only blocking requirements, create the deck files, compile or preview, then verify the result.

For management reports, operating reviews, proposals, cost-reduction reports,
quality reports, and other logic-heavy business decks, use a template-first
workflow: choose the report archetype and logic pattern before writing slide
copy. Read [references/template-selection-workflow.md](references/template-selection-workflow.md),
[references/report-logic-patterns.md](references/report-logic-patterns.md), and
[references/template-slot-schema.md](references/template-slot-schema.md) when the
deck needs pyramid, funnel, fishbone, PDCA, SWOT, matrix, roadmap, dashboard,
heatmap, closed-loop, or similar business-report diagrams.

## Output Modes

Choose one mode from the user's intent:

| Intent | Mode |
|---|---|
| "PPTX", "PowerPoint", "editable", "deliver", "send to client" | Editable PPTX |
| "preview", "HTML", "web version", "quick visual" | HTML preview |
| Complex CSS/visual design that native PptxGenJS cannot reproduce | HTML-to-PPTX |
| Unspecified presentation planning | Produce a content plan first, then ask whether to export HTML or PPTX |

## File Output Rules

Always create user-facing artifacts inside a project folder, never in the skill root.

Recommended project structure:

```text
<project-name>/
  deck.json
  slides/
    theme.js
    slide_01.js
    slide_02.js
  html/
    deck.html
  output/
    <project-name>.pptx
    <project-name>.html
```

Rules:

- Use `deck.json` as the content source of truth.
- For logic-heavy slides, include `logicPattern`, `slotProfile`, and `slots`
  from [references/template-slot-schema.md](references/template-slot-schema.md).
- Use `slides/` only for editable PPTX source files.
- Use `html/` only for HTML preview or HTML-to-PPTX source files.
- Use `output/` only for final user-facing files.
- Do not place generated PPTX, HTML, screenshots, or test files in the skill root.
- Do not include `node_modules/`, browser caches, temporary screenshots, or `~$*.pptx` lock files in uploaded skill packages.
- Name final outputs with a stable project slug, for example `output/quarterly-review.pptx`.

## Setup

Install Node dependencies once from the skill root:

```bash
npm --prefix scripts install
```

If HTML-to-PPTX cannot launch a browser, install Playwright Chromium or pass an installed browser channel:

```bash
npx --prefix scripts playwright install chromium
npm --prefix scripts run html-to-pptx -- --browser-channel msedge --html html/deck.html --out output/deck.pptx
```

## Editable PPTX Workflow

1. Create or choose a project folder outside the skill root.
2. Initialize the PPTX source structure:

```bash
node scripts/init_project.js <project-name>
```

3. Write `deck.json` with slide ids, labels, types, `layoutVariant`, and concise content.
   For report diagrams, first choose an entry from [templates/INDEX.md](templates/INDEX.md)
   or a pattern from [references/report-logic-patterns.md](references/report-logic-patterns.md),
   then fill slots according to [references/template-slot-schema.md](references/template-slot-schema.md).
4. Choose `slides/theme.js` values from [references/design-system-pptx.md](references/design-system-pptx.md).
5. Generate one `slides/slide_NN.js` file per slide.
6. Compile:

```bash
node scripts/compile.js --dir <project-name>/slides --out <project-name>/output/<project-name>.pptx
```

7. Verify content and layout with [references/qa-checklist.md](references/qa-checklist.md).
8. Audit both `deck.json` and the generated PPTX before delivery:

```bash
npm --prefix scripts run audit-deck-json -- <project-name>/deck.json
npm --prefix scripts run audit-pptx -- <project-name>/output/<project-name>.pptx
```

Slide file contract:

```javascript
module.exports = function createSlide(pres, theme) {
  const slide = pres.addSlide();
  slide.background = { color: theme.bg };
  return slide;
};
```

Required PPTX rules:

- Source slide files use legacy `10 x 5.625` authoring coordinates for compatibility, but the compiler outputs standard wide `13.333 x 7.5` inch PPTX and scales objects automatically.
- Keep content inside safe margins: left/right `0.5`, top `0.5`, bottom `0.4`.
- Use colors without `#` in PptxGenJS options.
- Use `theme` for colors, fonts, corner radius, and spacing.
- Create new option objects for repeated shapes or shadows.
- Do not use gradients, 8-digit hex colors, negative shadow offsets, or Unicode bullets as fake bullets.
- Keep body text regular weight; reserve bold for titles, key labels, and numbers.

## HTML Preview Workflow

Use HTML when the user wants a fast visual preview or web-style deck.

1. Create `deck.json`.
2. Create `html/deck.html` using the fixed 16:9 canvas.
3. Use the built-in base template assets when needed:
   - `assets/ppt-base-template/PPT基础模版.html`
   - `assets/ppt-base-template/模版底图/image1.png`
   - `assets/ppt-base-template/模版底图/image5.png`
4. Save the final preview as `output/<project-name>.html`.

HTML canvas rule:

- Use a fixed 16:9 slide size. For HTML that will be converted to editable PPTX, prefer
  `1280 x 720` because `20px` maps to about `15pt` on a standard wide
  `13.333 x 7.5` inch PPT slide.
  `1920 x 1080` is acceptable for preview-only HTML, but CSS font sizes must be
  increased by `1.5x` before PPTX conversion or exported with `--font-scale 1.5`.
- Keep each slide in a visible `.slide`, `.ppt-slide`, `section`, or `[data-slide]` element.

HTML-to-PPTX typography rule:

- Treat CSS pixels as final PPT typography, not web typography. On a standard wide
  `13.333 x 7.5` inch slide, `font-size: 20px` becomes `15pt` when the HTML slide
  is `1280 x 720`.
- Keep converted body text at `14-16pt`, captions at `10-12pt`, page titles at
  `28-36pt`, and section headings at `18-24pt`. Do not rely on browser zoom or CSS
  transforms to make text look larger.
- Do not use `transform: scale(...)`, `zoom`, viewport-relative font sizes, or root
  `font-size` tricks on slide content that needs editable PPT text. Use explicit px
  sizes on text elements.

## HTML-to-PPTX Workflow

Use this path when CSS cards, shadows, icons, SVGs, images, or complex layouts look better in HTML than native PptxGenJS. The converter screenshots visual layers and overlays editable PPT text.

Read [references/html-to-pptx.md](references/html-to-pptx.md) before using this path.

Command:

```bash
npm --prefix scripts run html-to-pptx -- --html <project-name>/html/deck.html --out <project-name>/output/<project-name>.pptx --width 1280 --height 720
```

Important:

- The exported PPTX defaults to a standard wide `13.333 x 7.5` inch 16:9 canvas. When content will be copied into a non-standard existing deck, pass `--template-pptx <target.pptx>` so the output canvas exactly matches the target and PowerPoint/WPS does not shrink copied objects.
- Pass `--width` and `--height` that match the CSS slide size. Prefer `1280 x 720`
  for PPTX-bound HTML unless there is a specific reason to use a higher pixel canvas.
- Do not export content as a full-slide screenshot. By default the converter does not create a full-slide screenshot layer; content cards, panels, charts, image blocks, and other visual modules are captured as separate layers or recreated with native PPT objects.
- If a non-editable page background must be screenshotted, mark only that background element with `data-ppt-background`, `.ppt-background`, `.slide-bg`, or `.background-layer`.
- Screenshots must not contain text. The converter hides DOM text before capturing background and module images, then redraws text as editable PPT text boxes.
- HTML `table` elements must be converted to native PPT tables by default. Use `--visual-tables` only for exceptional cases where exact CSS styling matters more than table editability.
- Mark visual modules with `data-ppt-component`, `data-ppt-module`, or `data-ppt-snapshot` when automatic component detection is not enough.
- Visual divs with their own background, border, shadow, radius, pseudo-element decoration, image, SVG, or canvas are auto-captured as component layers. Use `data-ppt-no-snapshot` to exclude a visual element.
- Mark non-editable text/icons with `data-ppt-no-edit`.
- Use `data-ppt-text` when a specific text container should become one editable PPT text box.
- Temporary screenshot assets are written beside the output during export and deleted after success by default. Use `--keep-assets` only for debugging.

## Content And Design Rules

- For report-style decks, choose the communication logic first. Prefer
  `pyramid-conclusion`, `issue-tree`, `fishbone`, `pdca-cycle`, `gap-bridge`,
  `risk-heatmap`, `priority-matrix`, `roadmap`, `kpi-dashboard`, or another
  pattern from [references/report-logic-patterns.md](references/report-logic-patterns.md).
- Use pyramid structure: conclusion first, then grouped support points.
- Use slot capacity limits. Do not fix overflow by shrinking a single text box;
  shorten the wording, split the slide, or choose a simpler pattern.
- Keep same-level diagram nodes typographically consistent.
- Follow [references/quality-gates-huashu.md](references/quality-gates-huashu.md) for copy compatibility, brand/component discipline, anti-slop checks, and delivery review.
- Make every slide title a claim, not a generic label.
- Keep one slide to one message.
- Keep bullets to 5 or fewer; keep each bullet short.
- Split dense content across slides instead of shrinking font below readable sizes.
- Use visual evidence: chart, diagram, table, icon group, process, quote, or image.
- Avoid decorative clutter and mixed icon libraries.
- Do not invent fake stats, fake quotes, fake screenshots, fake project photos, or CSS/SVG stand-ins for real products and logos. Use real assets or honest placeholders.
- Use no more than 2 font families and 3 supporting colors.

Typography defaults:

| Element | Size |
|---|---:|
| Cover title | 44-60 pt |
| Page title | 28-36 pt |
| Section heading | 18-24 pt |
| Body | 14-16 pt |
| Caption/source | 10-12 pt |
| Big number | 60-96 pt |

## References

Load only the files needed for the current task:

- [references/design-system-pptx.md](references/design-system-pptx.md): palettes, type, spacing, and style recipes.
- [references/basic-layout-variants.md](references/basic-layout-variants.md): base slide type variants.
- [templates/INDEX.md](templates/INDEX.md): internal reusable report structures and logic-page index.
- [templates/external-gorden-index.md](templates/external-gorden-index.md): local external-reference mapping for GordenPPTSkill-style template packs.
- [references/template-selection-workflow.md](references/template-selection-workflow.md): template-first workflow for report decks.
- [references/report-logic-patterns.md](references/report-logic-patterns.md): business-report diagram catalog.
- [references/template-slot-schema.md](references/template-slot-schema.md): slot metadata and capacity rules.
- [references/external-template-adapter.md](references/external-template-adapter.md): local adapter for external template packs under ignored directories.
- [references/slide-types-pptx.md](references/slide-types-pptx.md): PptxGenJS patterns for common slide types.
- [references/pptxgenjs-guide.md](references/pptxgenjs-guide.md): API details and pitfalls.
- [references/components.md](references/components.md): `deck.json` component schema examples.
- [references/layouts.md](references/layouts.md): extended web-style layout catalog.
- [references/animations.md](references/animations.md): HTML preview animation catalog.
- [references/html-to-pptx.md](references/html-to-pptx.md): browser-rendered PPTX conversion.
- [references/qa-checklist.md](references/qa-checklist.md): final verification checklist.
- [references/quality-gates-huashu.md](references/quality-gates-huashu.md): Huashu-style A/C/D gates for copy compatibility, brand components, and delivery review.

## Validation

Use the smallest verification path that matches the output:

- PPTX: run the compile/export command, confirm the file exists with non-trivial size, then run `npm --prefix scripts run audit-pptx -- <output.pptx>`.
- Logic-heavy decks: also run `npm --prefix scripts run audit-deck-json -- <project>/deck.json`.
- HTML preview: open the HTML or run the available browser/screenshot check once; confirm slides render, assets load, and the canvas is 16:9.
- HTML-to-PPTX: rely on the converter validation plus `audit-pptx`; inspect the sibling manifest only if audit reports low text lift or raster-heavy slides.
- Read [references/qa-checklist.md](references/qa-checklist.md) only for formal delivery, complex decks, visible layout risk, or user-requested review.
- Report only verification that was skipped because the tool/environment was unavailable.
