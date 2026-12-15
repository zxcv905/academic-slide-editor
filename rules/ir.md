# IR for generation and local edits

Common sources/evidence and generated-slide fields follow the schema: source hashes, physical locators, exact quotes, bounded claims, stable slide IDs, actual layout names, notes and evidence-linked bullets.

For `mode: edit`:

- `edit_source_id` identifies the immutable starting PPTX.
- Each edit declares `slide`, exactly resolving `shape_name` or `shape_id`, `operation`, `reason`, and `evidence_ids`.
- `set_text` also declares exact `expected_text` and `new_text`. The joined current text must match before any write. Only the target shape's text runs change; its other objects and non-target ZIP members remain untouched.
- `move_shape` and `resize_shape` change only declared EMU fields on the target transform. Check slide bounds and visual collisions afterward.
- Do not target a whole slide when the request names one object. Do not change notes, master, theme, layout, media, comments or unrelated slide parts unless the IR explicitly authorizes that operation and the engine supports it.

`edit_audit.json` records before/after values and changed ZIP members. Byte/member preservation is necessary but does not prove scientific or visual correctness. Unsupported objects or ambiguous targets produce a partial/blocked result.
