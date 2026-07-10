# Internal Template And Logic Index

This is the committed index of project-owned reusable report structures. It
does not include external template assets.

## Index Fields

| Field | Meaning |
|---|---|
| `id` | stable template or pattern id |
| `archetype` | report scenario |
| `logicPattern` | pattern from `references/report-logic-patterns.md` |
| `slideType` | deck slide type |
| `layoutVariant` | concrete layout variant |
| `slotProfile` | default capacity profile |
| `status` | `ready`, `schema-only`, or `planned` |

## Ready To Use Structures

| id | archetype | logicPattern | slideType | layoutVariant | slotProfile | status |
|---|---|---|---|---|---|---|
| `logic-kpi-dashboard-4` | operation-review | `kpi-dashboard` | chart | headline-data | dense-report | schema-only |
| `logic-gap-bridge` | operation-review | `gap-bridge` | comparison | before-after-cards | diagram-body | schema-only |
| `logic-fishbone-6` | quality-improvement | `fishbone` | logic-diagram | fishbone | diagram-body | schema-only |
| `logic-pdca-cycle` | quality-improvement | `pdca-cycle` | timeline | step-cards | diagram-body | schema-only |
| `logic-waterfall-cost` | cost-reduction | `waterfall` | chart | headline-data | dense-report | schema-only |
| `logic-priority-matrix` | cost-reduction | `priority-matrix` | comparison | matrix-2x2 | diagram-body | schema-only |
| `logic-risk-heatmap` | project-proposal | `risk-heatmap` | chart | heatmap | dense-report | schema-only |
| `logic-roadmap-5` | project-proposal | `roadmap` | timeline | milestone-ribbon | diagram-body | schema-only |
| `logic-raci-grid` | project-proposal | `raci-grid` | table | executive-grid | table-cell | schema-only |
| `logic-strategy-map` | strategy-briefing | `strategy-map` | two-column | narrative-split | diagram-body | schema-only |
| `logic-issue-tree` | strategy-briefing | `issue-tree` | logic-diagram | tree | diagram-body | schema-only |
| `logic-problem-solution-impact` | client-report | `problem-solution-impact` | comparison | card-contrast | diagram-body | schema-only |

## Planned Internal Assets

- `templates/pptx/`: reusable PptxGenJS slide factories.
- `templates/html/`: reusable HTML modules for HTML-to-PPTX.
- `templates/slots/`: normalized slot metadata for internal templates.

Do not add third-party PPTX, preview images, or copied template artwork here.

