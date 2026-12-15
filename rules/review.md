# Before/after native review

For generation, open every current full-size page and contact sheet. For edits, also open original/before renderings and compare each corresponding page. Check the authorized target, exact old/new text or geometry, scientific support, line wrapping, and every non-target title/value/footer/note/layout. Verify that the number of changed slide XML parts matches the requested target slides.

Write `review.json` with current presentation/IR/PDF/contact-sheet hashes, one supported semantic item per generated slide or edit target, and visual observations for every slide. Identify same-Agent review honestly; it is not independent human approval. Any rebuild requires reinspection and new hashes.

A passing ZIP diff cannot establish that the new sentence is scientifically supported or visually readable. `complete` requires both native reviews and all structural/export checks. Preserve failed preconditions, unsupported objects and partial exports in `result.json`/`diagnostics.json`.
