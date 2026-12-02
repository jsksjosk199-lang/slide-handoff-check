# Slide Handoff Check

Check whether a PowerPoint handoff contains editable slide content, speaker notes and hidden slides. The report gives you slide numbers you can take back to the editor.

The sample deck has two slides that look almost the same in presentation mode. Slide 1 stores editable text, a table and speaker notes. Slide 2 stores a single picture. Slide 3 is a hidden appendix.

## Try it locally

From a checkout, run this with Python 3.10 or newer. The checker uses the standard library and opens the file read-only.

```sh
python skills/slide-handoff-check/scripts/slide_handoff.py examples/field-report.pptx --require-editable --require-notes --no-hidden
```

| Slide | Native content | Speaker notes | Visible by default |
| --- | --- | --- | --- |
| 1 | 2 text shapes and 1 table | Yes | Yes |
| 2 | 1 picture | No | Yes |
| 3 | 2 text shapes | No | No |

The command exits `1` with two findings on slide 2 and one on slide 3. See the [complete sample report](examples/sample-report.md).

## Use it on a deck

```sh
python skills/slide-handoff-check/scripts/slide_handoff.py closing-deck.pptx --format json --min-slides 10
```

Run without `--require-editable`, `--require-notes`, `--no-hidden` and `--min-slides` for an inventory. The first two checks apply to visible slides. The minimum slide count includes the whole deck. Exit codes are `0` for a successful inventory or satisfied checks, `1` for findings from requested checks, and `2` for an unreadable or unsupported input. JSON includes per-slide object counts and a schema version. Reports omit text and notes contents.

For an Agent Skills client, add [the `slide-handoff-check` folder](skills/slide-handoff-check/) to its skills directory. Ask, “Check that this deck has editable content and speaker notes on every visible slide. Report the exact slide numbers.”

## What the report measures

Slide numbers follow the order stored in the presentation. Editable content counts typed text shapes, native tables, charts and diagrams. The inventory also counts groups, connectors, pictures, media markers and other frames. A native chart or diagram frame is package evidence. Confirm that any linked data and its editor are available when editing matters.

Picture-only means all counted content objects are pictures. The check skips unused placeholders and group containers. A slide with a native text label and a screenshot can pass the editable-content check. For “every word must be editable”, inspect the pictures and compare against the approved wording. Slide masters, layout objects and picture backgrounds are outside the object inventory. The speaker notes check reads the notes body placeholder. Open the deck to check clipping, missing fonts, rendering and presentation behavior.

Native format reference on [Microsoft Learn](https://learn.microsoft.com/en-us/office/open-xml/presentation/structure-of-a-presentationml-document).

## 中文速览

用于交付前确认 PPTX 是否保留原生文字、表格、图表或关系图，并定位纯图片页、隐藏页和缺少讲稿的页面。命令在本地读取文件，可输出供人查看的 Markdown 或供其他工具读取的 JSON。可编辑对象计数适合快速筛查，整页文字能否逐字修改仍要结合画面核对。

## Tests

```sh
python -m unittest discover -s tests -v
```
