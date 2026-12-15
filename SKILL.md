---
name: template-faithful-slides
description: Adapt scientific content into a supplied PPTX template using its actual masters, named layouts and slide dimensions; remove example slides without flattening the design, preserve source evidence and notes, and validate editable PPTX, PDF and every rendered page. Use for PPT模板套用, 格式适配, template-based presentation generation, slide-style migration and academic deck adaptation.
---

Read the actual scientific content and template. The native Agent selects source-backed content and appropriate existing layouts; deterministic code loads the template, retains its master/layout objects, creates editable slides and verifies the result. Do not imitate a template with screenshots or replace it with a generic design.

## Workflow

1. Read `/input/case.json`, `/input/task.md`, all content/template attachments and resources. Preserve `case_id`, `output_contract`, language, slide size, required filenames and source content. Inputs are immutable; use `/app/work`, `/app/output` and the installed Skill path (normally `/skills/weekly-skill`).
2. Run `python /skills/weekly-skill/run.py prepare --case /input/case.json --work /app/work --out /app/output`. Inspect `deck_inventories.json`: master count, slide dimensions, actual layout names, existing shapes and notes. Open template pages visually when necessary; filenames do not establish layout semantics.
3. Read [rules/ir.md](rules/ir.md). Write `/app/work/presentation_ir.json` with `mode: adapt`, `template.source_id`, source hashes, evidence-linked slide content, notes and exact existing layout names. Non-synthetic adaptation requires an actual supplied template. `allow_default_template` is only an explicit default-design or synthetic exception, not a substitute for a required template.
4. Run `python /skills/weekly-skill/run.py build --case /input/case.json --ir /app/work/presentation_ir.json --work /app/work --out /app/output`. The engine removes template example slides while retaining masters/layouts/theme and slide size, then adds slides through the selected real layout objects. It records template provenance and rejects missing layout names, hash mismatches and content overflow.
5. Open the contact sheet and every full-size rendered page. Compare with the actual template: theme/master decorations, page dimensions, layout assignment, typography, content bounds and removal of example slides. Check scientific claims and notes separately. Follow [rules/review.md](rules/review.md) and write `/app/work/review.json` with current hashes and per-page observations.
6. Run `python /skills/weekly-skill/run.py verify --case /input/case.json --work /app/work --out /app/output --review /app/work/review.json`. Repair the named layout/content issue and re-review all affected artifacts. Deliver editable PPTX, PDF, previews, template report, IR and `result.json`; preserve an honest partial if a template feature cannot be rendered faithfully.

No runtime installation or network access. Development examples do not establish official Harness performance or fidelity for every proprietary template feature.
