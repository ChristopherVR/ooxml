---
title: Object Model
description: A headless object model for PowerPoint files. Queue changes on slides, shapes, text, tables, tags and custom XML, and apply them as one undoable step.
---

# Object Model

`ooxml-core/pptx/automation/object-model` lets a script edit a presentation through objects: slides, shapes, text ranges, table cells, tags and custom XML parts. It runs without a browser and without PowerPoint. Its members are named as in Microsoft's public [PowerPoint JavaScript API reference](https://learn.microsoft.com/en-us/javascript/api/powerpoint), so code written against those pages reads the same. The code is our own, and it covers part of that API: see [What is not covered](#what-is-not-covered).

For single edits by an AI agent, the [MCP tools](/packages/mcp) are simpler.

## Run a script

```ts
import { PresentationSession, createPowerPointApi } from 'ooxml-core/pptx/automation/object-model';

const session = new PresentationSession(bytes);
const PowerPoint = createPowerPointApi(session);

await PowerPoint.run(async (context) => {
	const slide = context.presentation.slides.getItemAt(0);
	const box = slide.shapes.addTextBox('Quarterly results', { left: 40, top: 30, width: 400 });
	box.textFrame.textRange.font.bold = true;
	box.tags.add('SOURCE', 'report');

	slide.shapes.load('items/name, items/type');
	await context.sync();
	for (const shape of slide.shapes.items) console.log(shape.name, shape.type);
});

const saved = session.bytes;
```

`runPowerPoint(bytes, batch)` does the same for one script and returns `{ result, bytes }`.

- Calls and property changes are queued. `context.sync()` runs them in order; `run` syncs once more at the end.
- Load a property before you read it. Lengths are in points, colours are `#RRGGBB`, and a value that differs within a range is `null`.
- Each sync that changed something is one undo step: `session.undo()` and `session.redo()`.
- When a call fails, nothing of that sync is applied. The `PowerPointApiError` has a `code`, and `call` names the call that failed, such as `presentation.slides.getItemAt(9)`.
- A member that does not exist here throws `NotSupported` when you touch it.

## What is covered

| Object                       | Members                                                                                                                                                                                            |
| ---------------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `Presentation`               | `title`, `properties`, `slides`, `slideMasters`, `tags`, `customXmlParts`, `insertSlidesFromBase64`                                                                                                |
| `Slide`                      | `id`, `index`, `layout`, `slideMaster`, `shapes`, `hyperlinks`, `tags`, `customXmlParts`, `applyLayout`, `moveTo`, `delete`, `exportAsBase64`                                                      |
| `SlideMaster`, `SlideLayout` | `id`, `name`, `shapes`, `customXmlParts`, and the `layouts` of a master                                                                                                                            |
| `Shape`                      | name, position, size, rotation, visibility, alt text, `fill`, `lineFormat`, `adjustments`, `tags`, `textFrame`, `getTable`, `setHyperlink`, `setZOrder`, `delete`, `level`, `group`, `parentGroup` |
| `ShapeCollection`            | `addGeometricShape`, `addTextBox`, `addLine`, `addTable` (with `values`), `addGroup`                                                                                                               |
| `ShapeGroup`                 | `id`, `shape`, `shapes`, `ungroup`                                                                                                                                                                 |
| `TextFrame`, `TextRange`     | margins, auto size, anchor, wrap; `text`, `start`, `length`, `getSubstring`, `font`, `paragraphFormat` (alignment, bullets on or off), `hyperlinks`, `setHyperlink`                                |
| `Table`, `TableCell`         | `values`, `getCellOrNullObject`, `mergeCells`, `getMergedAreas`; `text`, `font`, `fill`, `borders`, `margins`, alignment, `split`, `resize`                                                        |
| `HyperlinkCollection`        | `add` (a shape or a text range), `getCount`, `getItemAt`, `items`                                                                                                                                  |
| `Hyperlink`                  | `address`, `screenTip`, `type`, `delete`, `getLinkedShapeOrNullObject`, `getLinkedTextRangeOrNullObject`                                                                                           |
| `CustomXmlPart`              | `getXml`, `setXml`, `delete`, `getByNamespace`                                                                                                                                                     |

Details that are worth knowing:

- **Adjustments:** `adjustments.get(index)` and `set(index, value)` use a fraction of the shape for a length and degrees for an angle. The MCP tool `set_shape_adjustments` takes the raw guide values instead.
- **Cell borders:** a line between two cells is set on both. A border property is `null` while the table style decides it.
- **Groups:** `addGroup` takes two or more shapes of the slide, layout or master, as objects or ids, and puts the group in the place of the lowest one. Placeholders, tables and shapes locked against grouping are refused. `left` and `top` of a shape in a group are measured from the edge of the slide, before the group is turned or flipped, and its stacking order is that within the group. `ungroup` leaves every shape where it is seen, with the turn and flips of the group. After you set the size of a group, sync before you use the shapes in it. A shape you reached through `group.shapes` is gone with the group: get it again from the slide by its `id`, which stays the same.
- **Merged cells:** `mergeCells` keeps the text of every cell, one paragraph after another, and refuses an area that cuts through a merged cell. `split` makes parts of the same size: the other cells of the table span the new grid lines, and a merged cell split into as many rows and columns as it spans gets those cells back. `resize(1, 1)` takes a merged cell apart. A `TableCell` stands for a position, so get it again after rows or columns were added before it. How PowerPoint sizes and fills the new cells was not measured.
- **Links:** `setHyperlink` and `hyperlinks.add` take an `address` with its scheme, such as `https://example.com` or `mailto:help@example.com`, and an optional `screenTip`, and replace the links the shape or text has. An address that can run a script or a program is refused. `slide.hyperlinks` lists the shapes in stacking order, those in groups too, each with its own link first and then those in its text. A link over several paragraphs is one per paragraph. A link to a slide of the presentation is listed with an empty `address`; give it an address to turn it into a web link. Links in table cells, links on hover, and shapes that play, run a macro or start a program are not listed. A link in text is found by where it starts, so get it again after you changed the text before it.
- **Ids:** a slide id is its number in the file. Layout and master ids are part names; treat them as opaque.
- **Custom XML:** changing a part that another slide uses too gives this slide a copy with a new `id`. The object you hold still works. Load its `id` again in the next sync: one loaded in the sync that makes the copy is still the old one.
- **Exporting a slide:** `slide.exportAsBase64()` gives a `.pptx` with that slide alone, readable as `value` after the sync, and is no change of the presentation. It keeps the masters, notes, comments, media, fonts and table styles, and holds nothing of the other slides: links to them and to custom shows are removed, and a zoom becomes its picture. Macros, signatures, sections and view settings are left out.
- **Inserting slides:** slides of another size are scaled by one factor and centred (Ensure Fit), with their layouts and masters. PowerPoint's own placement was not compared. The table styles, comments and embedded fonts they use come along. A font stays behind when its licence does not allow it to be embedded, when the fonts are over 64 MiB together, or when this presentation has its own version of it. The call does not report that; `importSlidePackage` of the core lists such fonts in `leftOut`.

## What is not covered

Selection, events, images of slides and shapes, exporting several slides at once, bindings, backgrounds, theme colours, page setup, custom XML of a shape, border transparency, and double or wavy underlines in a table. The Office.js script from Microsoft's CDN is not used or needed.

`PowerPoint.isSetSupported('PowerPointApi', '1.1')` is true when the host passes `createPresentation`, which is all that set holds. Every member of sets 1.2 to 1.4 exists, but the sets are not reported as supported because of the limits on inserting slides.

## Untrusted scripts

The object model never evaluates code and makes no network requests. Running a script is up to the host: use a sandbox for code you do not trust. The object model bounds what a script can ask for, by default 10,000 calls, 10 million characters of text, 140 million characters of Base64 presentations in and as many out, 100,000 created table cells, 500,000 values read and 500 saves of the working file per sync (each `insertSlidesFromBase64` and `exportAsBase64` is one, and so is reading the id of a new slide), 1,000 syncs per run and 20 undo steps. A presentation that lists two slides with the same id is refused. Pass `limits` to `PresentationSession` to change them. A batch over a limit is dropped as a whole.

An edit that would change macros, custom ribbons or a signed file is refused.

## Offer a script as a tool

`objectModelTool` turns a function you wrote into an automation tool, for an MCP server, the assistant or your backend:

```ts
import { objectModelTool } from 'ooxml-core/pptx/automation/object-model';
import { z } from 'zod';

export const stampDraft = objectModelTool({
	name: 'stamp_draft',
	description: 'Add a DRAFT text box to the first slide',
	input: { label: z.string().max(40) },
	run: async (context, { label }) => {
		context.presentation.slides.getItemAt(0).shapes.addTextBox(label, { left: 20, top: 20 });
	},
});
```
