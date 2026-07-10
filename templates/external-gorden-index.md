# External Reference: GordenPPTSkill

Source: https://github.com/GordenSun/GordenPPTSkill

This file records the reusable engineering ideas and local reference entry
points for GordenPPTSkill-style templates. It intentionally avoids committing
external assets.

## Borrowed Concepts

- Template-first workflow: choose a high-quality page structure before writing
  slide copy.
- Slot metadata: describe editable text areas, role, capacity, and hierarchy.
- Preview-driven selection: compare candidate pages by scene, color, style, and
  slide count.
- Conservative editing: preserve layout, hierarchy, and visual logic; replace
  content through slots.
- Overflow discipline: shorten or split content instead of shrinking individual
  text boxes.

## Local Mount Point

Expected local path:

```text
vendor-local/GordenPPTSkill/
```

If the local reference exists, use it only as an input to choose or normalize
templates. Committed project files should point to internal ids from
`templates/INDEX.md` unless the user explicitly asks to use a local external
template for a one-off deck.

## Mapping To This Project

| GordenPPTSkill Idea | Local Equivalent |
|---|---|
| template index | `templates/INDEX.md` |
| template detail / slot metadata | `references/template-slot-schema.md` |
| workflow docs | `references/template-selection-workflow.md` |
| page category and scene matching | `references/report-logic-patterns.md` |
| overflow and copy checks | `scripts/audit-deck-json.js`, `scripts/audit-pptx.js` |

## Suggested Local Categories

When normalizing a local copy, tag each page with:

- `archetype`
- `logicPattern`
- `slideCount`
- `primaryColor`
- `style`
- `slotProfile`
- `editableTextCoverage`
- `bestFor`
- `avoidWhen`

