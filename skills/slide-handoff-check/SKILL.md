---
name: slide-handoff-check
description: Audit an existing PPTX before handoff for native objects, picture-only slides, hidden slides and speaker notes. Use for editable PowerPoint acceptance or delivery QA by slide number.
---

# Slide handoff check

Run [the inspector](scripts/slide_handoff.py) with Python 3.10+ using the real path to the delivered PPTX. It reads the Office package locally and keeps the original intact.

```sh
python /path/to/slide-handoff-check/scripts/slide_handoff.py deck.pptx --format json
```

Add `--require-editable` for native content, `--require-notes` for speaker notes, `--no-hidden` for hidden slides, and `--min-slides N` for a minimum deck size when the requested acceptance criteria call for them. The first two checks cover visible slides. Without flags, give the requester a neutral inventory.

Use the returned slide order, including hidden slides, when citing evidence. Summarize exact slide numbers and stored object types. Distinguish fully picture-only slides from slides with a mixture of photos and native content. `--require-editable` proves the presence of at least one typed text shape, table, chart or diagram per visible slide. For requests such as “all text is editable”, inspect mixed slides and verify the content against the original separately. Chart and diagram frames do not prove their data sources or editing environments are available.

Report the scope as a native package inspection. Check rendering, layout and actual editing in the target viewer when the requested delivery criteria involve those behaviors. If the file cannot be inspected, report the error and leave the affected checks unverified.
