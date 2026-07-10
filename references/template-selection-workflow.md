# Template Selection Workflow

Use this workflow for management reports, operating reviews, project proposals,
and any deck where logic diagrams matter more than decoration.

## 1. Classify The Request

Choose one deck archetype:

| Archetype | Typical Output |
|---|---|
| `operation-review` | KPI readout, exceptions, root causes, next actions |
| `project-proposal` | problem, solution, roadmap, resources, risk |
| `cost-reduction` | baseline, savings, actions, dependencies |
| `quality-improvement` | issue, cause, measure, result, sustainment |
| `strategy-briefing` | situation, choices, strategic pillars, initiatives |
| `training-deck` | concept, process, examples, practice |
| `client-report` | result, evidence, comparison, recommendation |

## 2. Choose Logic Patterns Before Visual Style

For each slide, choose:

1. `slide.type`
2. `layoutVariant`
3. `logicPattern` from `references/report-logic-patterns.md`
4. `slotProfile`

Do this before writing slide copy. The pattern decides how much content the
slide can safely hold.

## 3. Prefer Existing Structures

Selection order:

1. Internal reusable pattern listed in `templates/INDEX.md`.
2. Existing project template with a matching `slotProfile`.
3. External local reference listed in `templates/external-gorden-index.md`.
4. Fresh PptxGenJS or HTML implementation.

## 4. Fill Slots

Write slide data into `deck.json` using `references/template-slot-schema.md`.

Rules:

- Fill the claim first.
- Fill diagram nodes second.
- Fill evidence and source notes last.
- Keep every slot below capacity.
- If a slot needs too much text, revise the narrative or split the page.

## 5. Generate And Audit

For editable PPTX:

```bash
node scripts/compile.js --dir <project>/slides --out <project>/output/<project>.pptx
npm --prefix scripts run audit-deck-json -- <project>/deck.json
npm --prefix scripts run audit-pptx -- <project>/output/<project>.pptx
```

For HTML-to-PPTX:

```bash
npm --prefix scripts run html-to-pptx -- --html <project>/html/deck.html --out <project>/output/<project>.pptx --width 1280 --height 720
npm --prefix scripts run audit-deck-json -- <project>/deck.json
npm --prefix scripts run audit-pptx -- <project>/output/<project>.pptx
```

## 6. Review Fit

Before delivery, answer:

- Does the page title make a clear claim?
- Does the chosen diagram express the claim directly?
- Are same-level nodes visually and typographically consistent?
- Are long explanations moved to speaker notes or supporting slides?
- Is all critical text editable in the final PPTX?

