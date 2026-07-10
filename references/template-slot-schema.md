# Template Slot Schema

This schema makes complex report pages reusable. A template page is a stable
visual structure with named slots. The deck author fills slots; the template
keeps layout, hierarchy, and diagram logic consistent.

## deck.json Fields

At slide level:

```json
{
  "id": "slide-03",
  "label": "Root-cause analysis",
  "type": "logic-diagram",
  "layoutVariant": "fishbone",
  "logicPattern": "fishbone",
  "templateRef": "internal://logic/fishbone-6",
  "slotProfile": "dense-report",
  "slots": []
}
```

At slot level:

```json
{
  "id": "cause-01",
  "role": "cause-group",
  "label": "Staffing",
  "text": "Peak-hour coverage is below service demand",
  "x": 1.1,
  "y": 2.0,
  "w": 2.2,
  "h": 0.6,
  "capacity": {
    "maxCharsZh": 24,
    "maxWordsEn": 12,
    "fontSize": 14,
    "lines": 2
  }
}
```

## Required Slide Fields

- `id`
- `type`
- `layoutVariant`
- `logicPattern` when a business-report diagram is used
- `slots` when a page is template-driven

## Required Slot Fields

- `id`
- `role`
- `text`
- `x`
- `y`
- `w`
- `h`
- `capacity`

## Slot Roles

| Role | Meaning |
|---|---|
| `claim` | the page conclusion |
| `section-label` | chapter or group label |
| `node-title` | short label inside a diagram node |
| `node-body` | supporting text inside a diagram node |
| `metric-label` | KPI name |
| `metric-value` | KPI value |
| `metric-note` | KPI explanation |
| `axis-label` | matrix axis label |
| `quadrant-label` | matrix quadrant label |
| `step` | timeline, process, roadmap, or loop step |
| `cause-group` | fishbone or issue-tree group |
| `risk-item` | heatmap or risk list item |
| `action-item` | next action or task |
| `source-note` | footnote, data source, or caveat |

## Capacity Profiles

Use explicit capacity on every slot. These profiles are defaults, not excuses
to skip the slot-level limits.

| Profile | Font Size | Lines | Max Chinese Chars | Max English Words |
|---|---:|---:|---:|---:|
| `headline` | 28-36 | 1-2 | 32 | 14 |
| `diagram-label` | 16-20 | 1 | 10 | 5 |
| `diagram-body` | 13-16 | 2 | 28 | 14 |
| `dense-report` | 12-14 | 2-3 | 36 | 18 |
| `table-cell` | 10-12 | 1-2 | 16 | 8 |
| `caption` | 9-11 | 1-2 | 28 | 14 |

## Authoring Rules

- Do not silently shrink one slot when it overflows; shorten text or split the
  slide.
- Slots of the same role on the same page should use the same font size.
- Slot text must not end with an ellipsis unless the source content itself has
  one.
- A template page may include visual assets, but text should remain editable
  whenever the output is PPTX.
- Keep `deck.json` as the source of truth. Do not let hand-edited slide text
  drift from the slot data.

## Validation Targets

Run:

```bash
npm --prefix scripts run audit-deck-json -- <project-name>/deck.json
```

The audit checks:

- slide and slot identity
- known `logicPattern` values
- slot coordinates
- slot capacity fields
- over-capacity text
- repeated slot roles with inconsistent font sizes
- components missing explicit coordinates

