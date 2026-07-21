# Huashu Quality Gates for PPTX

This checklist adapts huashu-design principles to editable PPTX delivery.
Use it for three upgrade areas:

- A: copy compatibility and quality detection
- C: brand templates and component library
- D: delivery review and repair

## A. Copy Compatibility Gate

Run this gate only when the output will be copied into another deck or when `audit-pptx` reports copy/editability risk.

Required:

- Canvas must be standard wide `13.333 x 7.5` inches unless a target template is explicitly provided.
- HTML-to-PPTX source should use `1280 x 720`; `20px` should export as about `15pt`.
- Editable text must remain editable text, not baked into a full-slide screenshot.
- Editable shapes must remain native PPT shapes whenever they are simple boxes, lines, circles, callouts, or panels. Do not accept a deck where ordinary shapes have become picture layers.
- Images should remain PPT picture objects, and tables should remain native PPT tables. Use screenshot layers only for explicitly accepted complex visuals.
- Preserve native styling where supported: line color/width/dash, fill color/transparency, font color, basic shadow, text shadow/glow, and simple rotation.
- HTML-to-PPTX output should keep a high text-lift ratio. Each export writes a sibling `<name>.manifest.json` whose `summary.textLiftRatio` measures how much visible source text became editable PPT text (`1.0` = fully editable). Keep it above `0.85`; a low ratio means text is trapped in screenshot/background layers.
- `audit-pptx` reads that manifest and reports the authoritative ratio, snapshot coverage, large image coverage, icon fallbacks, and native-object routing. When no manifest is present it falls back to a PPTX-side editable-character count plus `--raster-heavy-pics` / `--raster-heavy-min-chars` heuristics.
- Body text should stay at `14-16pt`; captions should stay at `10-12pt`; hard minimum is `10pt`.
- Text boxes should use `noAutofit`; PowerPoint/WPS must not silently shrink text.
- Editable text boxes should keep enough horizontal slack to avoid unexpected wrapping after WPS/PowerPoint font substitution.
- Paragraph line spacing should be multiple line spacing, not fixed point spacing, so WPS line spacing controls remain editable.
- Tables should be native PPT tables unless exact CSS styling is more important than editability.

Command:

```bash
npm --prefix scripts run audit-pptx -- <project>/output/<deck>.pptx
```

Failure examples:

- Output is `10 x 5.625` inches.
- Any text run is below `10pt`.
- A slide is picture-only but should be editable.
- Ordinary cards, dividers, circles, or panels appear only as images instead of native shapes.
- Tables appear as screenshots when native tables would be editable enough.
- `normAutofit` or `spAutoFit` appears in slide XML.
- Fixed line spacing appears in slide XML as `<a:spcPts>`.
- Audit reports potentially narrow single-line text boxes.
- The sibling manifest reports `textLiftRatio` below `0.85`, high `maxSnapshotCoverage`, large snapshot modules, icon fallback images, or audit flags a raster-heavy slide with many pictures but few editable characters.

## C. Brand And Component Gate

Follow huashu-design's asset-first rule: real brand assets beat invented styling.

Required:

- Create or verify a project-level `brand-spec.md` when a real brand, product, partner, venue, or object is named.
- Use official or user-provided logos, product images, UI screenshots, and brand colors.
- If assets are missing, use an honest placeholder and mark what is missing; do not redraw a logo or product with CSS/SVG.
- Reuse component types from `references/components.md` before inventing new structures.
- Every reusable component needs a real job: comparison, evidence, status, trend, risk, action, or decision.
- Avoid decorative icon grids. Icons are allowed only when they carry distinct meaning.

Recommended `brand-spec.md` fields:

```markdown
# Brand Spec

- Brand/product:
- Asset source:
- Logo files:
- Product/site/UI images:
- Primary colors:
- Font guidance:
- Forbidden uses:
- Open asset gaps:
```

Component rules:

- Prefer native `table`, `chart`, `metric-card`, `status-tag`, `timeline`, and `comparison` patterns.
- Do not create fake data, fake quotes, fake customer names, or fake metrics to fill space.
- Split dense content into more slides instead of compressing the component.
- Keep cards purposeful; avoid repeated card grids where every card looks identical.

## D. Delivery Review And Repair Gate

Review as a bug hunt, not as a taste check.

Score each deck from 1-10:

| Dimension | What To Check |
|---|---|
| Philosophy alignment | Does the deck follow the chosen brand/reporting style instead of generic AI visuals? |
| Visual hierarchy | Can the audience immediately see title, key number, evidence, and next action? |
| Craft quality | Are alignment, spacing, table rhythm, color, and type consistent? |
| Functionality | Does every element help the message? Can any decoration be deleted? |
| Originality | Does the page avoid tired AI tropes and template sameness? |

Any score below `7` requires a fix pass.

Anti-slop checks:

- No purple/blue AI gradients unless the brand requires them.
- No emoji bullets or decorative emoji labels.
- No fake SVG hero illustrations for real products, places, people, or equipment.
- No made-up stats, quotes, project photos, or dashboard screenshots.
- No decorative icon on every bullet.
- No card grid used only to fill empty space.
- No generic dark SaaS palette unless the brand context justifies it.

Repair order:

1. Fix factual/asset problems.
2. Fix copy compatibility failures from `audit-pptx`.
3. Fix text overflow, unreadable tables, and low contrast.
4. Remove filler content and decorative slop.
5. Tighten alignment, spacing, and repeated component rhythm.

Report format:

```markdown
Overall: deliverable / minor fixes / major fixes

Scores:
- Philosophy alignment: X/10
- Visual hierarchy: X/10
- Craft quality: X/10
- Functionality: X/10
- Originality: X/10

Blocking issues:
1. [severity] issue - repair

Quick wins:
- [ ] ...
- [ ] ...
```
