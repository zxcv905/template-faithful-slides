# Template-adaptation IR

Use `mode: adapt` with `template.source_id` resolving to a hash-bound PPTX source. Inventory its real layouts before writing slide IR. Every slide names an existing `layout`; stable IDs, source evidence, key message, bullets and notes follow the common schema.

The engine retains template masters/layouts/theme and slide size, removes only existing example slides, and adds new editable slides through the selected layout objects. `template_report.json` records prior master count, layout names and dimensions; verification compares the delivered deck. It does not infer a template from a screenshot.

`allow_default_template: true` is reserved for an explicitly default-design task or synthetic text-only example. It never excuses a missing template in non-synthetic adaptation. `style.enforce_font_sizes` may be disabled to preserve inherited template typography; native rendered review then carries particular weight.

Scientific content must remain evidence-linked and within source claim strength. Template fidelity does not license invented content, nor does scientific fidelity license replacing the requested design. Missing layouts, unsupported masters/effects, overflow and renderer differences remain explicit.
