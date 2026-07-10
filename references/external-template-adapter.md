# External Template Adapter

This project can reference external PPT template libraries without committing
their assets. Put local copies under `vendor-local/` or `external-assets/`; both
paths are ignored by Git.

## Local Layout

```text
vendor-local/
  GordenPPTSkill/
    templates/
    detail/
    previews/
```

Recommended normalized structure for any imported template pack:

```text
vendor-local/<pack-name>/
  raw/                 # original files
  templates/           # PPTX or HTML templates
  previews/            # preview images
  slots/               # normalized slot metadata
  INDEX.md             # local index, not committed
```

## Normalized Template Record

```json
{
  "id": "gorden-business-001",
  "source": "GordenPPTSkill",
  "sourcePath": "vendor-local/GordenPPTSkill/templates/...",
  "previewPath": "vendor-local/GordenPPTSkill/previews/...",
  "archetypes": ["operation-review", "project-proposal"],
  "logicPatterns": ["pyramid-conclusion", "timeline", "comparison-cards"],
  "slideCount": 12,
  "primaryColor": "blue",
  "style": "business-report",
  "slots": []
}
```

## Usage Rules

- Treat external packs as reference libraries unless the user confirms the pack
  is approved for the current use.
- Do not commit `vendor-local/` or `external-assets/`.
- Do not depend on an external template path in a committed test.
- When a reusable pattern is broadly useful, recreate the structure as an
  internal template or schema instead of copying source assets.

## Adaptation Steps

1. Inspect the template and identify slide roles.
2. Map each useful slide to a `logicPattern`.
3. Create slot metadata with `references/template-slot-schema.md`.
4. Add the normalized record to a local `vendor-local/<pack>/INDEX.md`.
5. If the pattern should become part of this repo, add a clean-room entry to
   `templates/INDEX.md` and implement it with project-owned assets.

