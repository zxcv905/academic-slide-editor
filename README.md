# Academic-Slide-Editor

Offline academic PPT generation and local editing. Native-Agent IR supplies scientific claims and authorized edits. Generation uses actual template masters/layouts and speaker notes. Edit mode patches only targeted slide XML inside the OOXML package, enforces exact text preconditions or unique geometry targets, copies all other members, and produces before/after evidence.

```bash
python run.py prepare --case /input/case.json --work /app/work --out /app/output
python run.py build --case /input/case.json --ir /app/work/presentation_ir.json --work /app/work --out /app/output
python run.py verify --case /input/case.json --work /app/work --out /app/output --review /app/work/review.json
```

Use the installed Skill's absolute path in production. `examples/` is a text-only synthetic generation case; the development-only edit test uses a real generated starting PPTX outside the candidate because binaries are forbidden in the submission.

Host requirements: Python 3, `python-pptx` 1.x/lxml/Pillow, Matplotlib/fontTools, LibreOffice and Poppler. No runtime network installation. `build` exit 1 can mean review is pending; exit 2 means a real input/IR/edit/render blocker.

Unsupported transformations (unsupported SmartArt, equations, animations, arbitrary grouped-vector geometry) must remain explicit rather than being flattened or silently regenerated. Native before/after review is mandatory even when ZIP-member checks pass.
