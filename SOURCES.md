# Sources and provenance

- Official task/reference prompts define requirements and are not bundled as candidate content.
- `lib/core.py` derives from the author's own task utilities. The PPT engine, IR, rules and examples are self-authored for the Task 06–09 engine and copied into this independent Skill; no runtime cross-task import exists.
- Installed `python-pptx`, lxml, Pillow, Matplotlib/fontTools, LibreOffice and Poppler provide PPTX and rendering primitives. No third-party deck, template, credential, official case or expected answer is embedded.
- Bundled scientific text and values are synthetic development material, not research findings. Real starting PPTX files used in edit tests remain outside the text-only candidate.
