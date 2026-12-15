---
name: academic-slide-editor
description: Generate and locally edit academic PPTX from real sources and templates with evidence-linked slide IR, speaker notes, actual master/layout reuse, exact edit preconditions, non-target OOXML preservation, before/after PDF and per-slide visual verification. Use for 学术PPT生成与修改, presentation revision, targeted slide text edits, layout-preserving deck updates and academic slide production.
---

Read the actual scientific sources, task and starting deck/template. The native Agent decides what to say and which objects may change; deterministic code creates slides or applies bounded local OOXML edits, renders and verifies. Do not regenerate an entire deck when a local edit was requested.

## Workflow

1. Read `/input/case.json`, `/input/task.md`, all sources/template/starting PPTX and resources. Preserve `case_id`, `output_contract`, requested filenames, language, dimensions and non-target content. Inputs are immutable; use `/app/work`, `/app/output` and the installed Skill path (normally `/skills/weekly-skill`).
2. Run `python /skills/weekly-skill/run.py prepare --case /input/case.json --work /app/work --out /app/output`. Read source inventories and `deck_inventories.json`; resolve actual slide numbers, shape names/IDs, layouts and notes. A screenshot is not an editable starting deck.
3. Read [rules/ir.md](rules/ir.md). For generation/adaptation, write evidence-linked slide IR with actual layout names and notes. For local edits, use `mode: edit`, hash-bound `edit_source_id`, and explicit target slide plus unique shape name/ID. `set_text` requires exact `expected_text`; `move_shape`/`resize_shape` use EMU coordinates. Every edit needs source/task evidence and a reason.
4. Run `python /skills/weekly-skill/run.py build --case /input/case.json --ir /app/work/presentation_ir.json --work /app/work --out /app/output`. Edit mode copies every ZIP member and serializes only targeted slide XML. It writes `original.pptx`, before/after PDFs and previews, and `edit_audit.json` listing changed parts and non-target preservation. A failed target precondition or ambiguous shape is blocking; never substitute another shape.
5. Open the before/after contact sheets and every current full-size page. Check that the requested change occurred exactly once, scientific meaning remains supported, and all non-target text, values, notes, layouts, masters and unrelated slides remain intact. Follow [rules/review.md](rules/review.md) and write hash-bound `/app/work/review.json`.
6. Run `python /skills/weekly-skill/run.py verify --case /input/case.json --work /app/work --out /app/output --review /app/work/review.json`. Reinspect after every rebuild. Deliver real editable PPTX, PDF, per-slide previews, IR, audit and `result.json`; retain an honest partial if any edit or export cannot be verified.

Runtime dependencies are declared and probed; never install packages or access the network during execution. Do not describe development tests as official Harness results.
