# Template-Faithful-Slides

Offline template/format adaptation for academic PPTX. It loads a real template, inventories and reuses its actual masters/layouts, removes example slides, creates evidence-linked editable content and notes, verifies master count and slide dimensions, and renders PDF/per-slide PNG for native fidelity review.

```bash
python run.py prepare --case /input/case.json --work /app/work --out /app/output
python run.py build --case /input/case.json --ir /app/work/presentation_ir.json --work /app/work --out /app/output
python run.py verify --case /input/case.json --work /app/work --out /app/output --review /app/work/review.json
```

`adapt` requires `template.source_id` outside explicit synthetic/default-design cases. Layout names must exist exactly. The candidate contains no binary template; the development suite creates a real custom template outside `submission/` and tests named layouts and master decorations. The text-only example explicitly permits the host default template.

Host requirements: Python 3, `python-pptx` 1.x/lxml/Pillow, Matplotlib/fontTools, LibreOffice and Poppler. No runtime network installation. All paths are configurable; production normally uses `/input`, `/app/work`, `/app/output`.

Arbitrary proprietary animations, SmartArt conversion, font embedding/license changes and pixel-identical rendering across different office suites are not claimed. Unsupported template features must be disclosed rather than flattened silently.
