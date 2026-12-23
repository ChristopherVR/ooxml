# Content control templates

`fillContentControls`, `readContentControls` and `flattenContentControls` fill a `.docx` template
whose variable parts are tagged content controls (`w:sdt` with a `w:tag`), read the values back
after a person edited the result in Word, and fill the same document again with new data. They
work on a `DocumentModel` in Node or a worker, without a DOM or an editor. They are the content
control counterpart of the MERGEFIELD merge (`docs/docx/dev/mail-merge.md`), and sit next to
`listFormFields` and `fillFormFields`, which set single controls and legacy form fields by id.

In the editor, leaving a legacy text field applies its format after a local text edit.
For a date, type `2026-12-13` or a numeric date with a four-digit year in the order
shown by the field. Number formats include grouping, decimal places, leading zeros,
percentages and a separate format for negative values. A regular text field can
request uppercase, lowercase, first capital or title case.

Opening the form leaves saved results alone. The editor keeps the typed text if
formatting would exceed the length limit, the input cannot be interpreted or the
result contains multiple differently formatted runs. It skips locked fields and
tracked revisions. In a form protected for filling in, the macros
a field names for entry and exit run as the user moves between fields, once macros are enabled for
the document. Until then nothing runs and nothing is queued. They never run in a shared document.
A macro name that a co-author writes into a field is saved with the file, so it can run later, when
the file is opened outside the room and its macros are enabled.

With [Calculate on exit](https://learn.microsoft.com/en-us/office/vba/api/word.formfield.calculateonexit)
enabled on an input, the editor and `fillFormFields` refresh supported calculated text
fields after a change. For example, `=Price*Quantity` reads the two named inputs and
uses the calculated field's own number format. A calculation can refer to another
calculation. Ambiguous names, circular references, nonnumeric inputs and unsupported
expressions leave the saved result in place. A name that no field has reads the first number in the
text of the bookmark with that name, when the bookmark is inside one paragraph and holds only text.
The editor resolves names in its current story, `fillFormFields` in the body, headers and footers.
Bookmarks over several paragraphs and nested results still need Word.

`ooxml-core/docx/content-controls` exports the three functions synchronously. `ooxml-core/docx`
(and `docx-core`) exports the same functions loaded on first use, so there they return
promises; the main entry carries only the loaders, which import `ooxml-core/docx/content-controls`
by name. What a fill records for the writer (the source of each repeated block and row) is shared
between the entries' bundles, so any pairing of entries, ESM or CommonJS, saves the copies with
their source formatting.

```ts
import { loadDocx } from 'ooxml-core/docx';
import { fillContentControls, readContentControls } from 'ooxml-core/docx/content-controls';

const template = await loadDocx(templateBytes);
const { model, results, htmlIssues } = fillContentControls(
	template.model,
	{
		values: { customer: 'Ada Lovelace', notes: '<p>Paid <b>in full</b></p>', note_optional: '' },
		html: ['notes'],
		repeat: {
			items: [
				{ desc: 'Pen', qty: '2' },
				{ desc: 'Ink', qty: '5', discount: '10%' },
			],
		},
	},
	{ optionalSuffix: '_optional', lock: { customer: 'sdtContentLocked' } },
);
const bytes = await template.save(model);

// Later, after the document was edited in Word:
const filled = await loadDocx(bytes);
const values = readContentControls(filled.model, { as: 'html' });
const again = fillContentControls(filled.model, newData, { template: template.model });
```

## Values

`values` are by tag. Each control with that tag is filled, in every story: the body, headers,
footers, footnotes and endnotes, table cells and tables nested in cells. Text boxes are not
filled.

- A rich text control takes the value as plain text, or as HTML when its tag is in `html`. A
  plain text value's lines become paragraphs in a block or cell control and line breaks in an
  inline one.
- HTML is read through the merge's allow-list (`mail-merge/html-content.ts`): paragraphs and
  headings, bold, italic, underline, strikethrough, super- and subscript, colour, line breaks,
  links (http, https, mailto and anchors), lists and tables. Every other element gives its text;
  scripts, styles, comments and pictures are dropped and nothing is fetched. HTML that is not
  well formed is read as far as it goes and falls back to its text, never failing the fill.
  `htmlIssues` says what was refused or flattened (a table in a cell or in an inline control
  becomes one paragraph or line per row).
- The control's own typography wins: new runs take the font, size and other run properties of
  the control's first text run (the Placeholder Text style is dropped), and the HTML adds only
  emphasis, colour, links and structure. `font-family` and `font-size` in the HTML are ignored.
  New paragraphs of a block control keep the paragraph formatting of its first paragraph
  (alignment, spacing, indents, style), unless the HTML sets an alignment, a heading or a list.
- In an inline control, several HTML paragraphs become one run sequence separated by line breaks.
- An empty value (only spaces, `&nbsp;`, or tags without text) clears the control to one empty
  paragraph or run, and the control stops showing its placeholder.
- A plain text control (`w:text`) takes text only: HTML gives it its text, and the result says so.
- Check boxes take `true`/`false` (also `1`, `0`, `yes`, `no`, `x`), drop-down lists and combo
  boxes an entry's value or display text (a combo box also other text), dates a day as
  `YYYY-MM-DD`, shown with the control's date format. A value that does not fit is not written,
  and its result says why.
- A control bound to a custom XML part (`w:dataBinding`) is kept as it is. A control whose content
  is locked (`contentLocked`, `sdtContentLocked`) is filled only when `options.lock` names its tag
  (it is locked again after). A temporary control (`w:temporary`) is removed once filled, as Word
  does, leaving its new content. Group, picture, citation, equation and building-block controls
  are not filled with a value; the controls inside a group are.

A control around other controls reads through to them: when its own tag has no value, the
controls inside it are filled.

## Repeating

`repeat` is by tag of the control to repeat, one record per copy. A record's keys are the inner
controls' tags as they are in the template (`item_template_qty`), or what follows the `template`
part of the tag (`qty`); a tag a record lacks falls back to `values`.

- Word's repeating section (`w15:repeatingSection`, at block or row level) gives one copy of its
  first item (`w15:repeatingSectionItem`) per record, inside the section. Later items (the copies
  of an earlier fill) are replaced.
- A plain block control, or a row control, named in `repeat` is copied whole per record. A block
  control without inner controls takes its own tag as a record key. For a tag ending in `template`,
  the record can also use the tag without that final part (`recipient` for `recipient_template`).
  The `html` list uses the original tag. These copies are numbered (`recipient_1`, `recipient_2`).
  A block control with inner controls and a row control keep their outer tag.
- A table row is repeated when a control in one of its cells has the repeat's tag, or a tag
  `<key>_template_...` (with `_`, `.` or `-` between the parts). The rows right after it whose
  tagged controls are all `<key>_template_...` are its sub-rows (a discount, a subtotal): a copy
  includes a sub-row only when its record fills one of the sub-row's controls.
- The controls inside each copy are retagged with its number (`item_template_qty` becomes
  `item_1_qty`, `item_2_qty`; a tag without a `template` part gets `_1`, `_2`), so each copy is
  addressable when reading back. Every copy's controls get new ids.
- Copies in a story or of a table row keep their source formatting: the writer copies the source
  paragraph, table or row (`w:trPr`, borders, shading, heights, fonts) and writes only what the
  fill changed. Copies inside table cells (a repeated block control in a cell) are written from
  the model.
- An empty record list removes the repeated control and leaves a valid table (a table left
  without rows is removed).
- Rows of a table nested in a cell are not repeated or removed (the result says so).

## Optional controls

With `optionalSuffix`, a control whose tag ends with it stays only when its own value, or a
control inside it, shows a value (not its placeholder, not blank, a checked box). Otherwise it is
removed with its content: a block control with its paragraphs, an inline control with its runs, a
row control with its rows, a cell control's content (the cell stays, empty). A plain row emptied
this way (no text and no control left) is removed, and a cell or story always keeps a paragraph.

## Locks

`options.lock` sets locks by tag after filling: `sdtLocked` (the control cannot be deleted),
`contentLocked` (its content cannot be edited), `sdtContentLocked` (both) or `none`. It applies to
every control with the tag at any level, copies included.

## Filling an already filled document

Pass the template the document was filled from as `options.template`. In each story (the body,
each header and footer), every top-level block that holds a content control comes from the
template, and every block without one comes from the document: an optional block a previous fill
removed is back at its place, repeated copies are replaced by the new items, and the paragraphs
the user typed outside the controls stay between the controlled blocks they followed (a block the
document lost comes back after the text typed before the next block both have). The result is the
one filling the template with the same data gives, plus that text. The template's blocks are
written from the model, so XML the model does not hold of those blocks (unmodeled paragraph or
table properties) comes from neither file; text edited inside a controlled block is replaced too.
Without `template`, copies are retagged and cannot be matched to the records again.

With `keepControlFormatting: true` as well, a control filled again keeps the run formatting its
whole value has in the document instead of taking the template's again. The runs with text of the
value are compared (runs of spaces do not count), and the template's run, which gives the font,
the size and every other property, changes in two ways:

- a property every one of them has alike is set: a value made bold throughout stays bold, and a
  value red throughout with one bold word keeps the red only;
- a property of the template's run that none of them has any more is dropped: italic the user
  removed from the whole value does not come back.

A property only part of the value has, such as a first word alone in bold, is neither kept nor
dropped. Nothing is kept for a control whose new value is HTML (named in `data.html`), as that
value brings its own formatting. A plain text value filled after an HTML one keeps the formatting
the HTML gave the whole value as if the user had applied it. Controls are matched by id, as the
blocks are: a control the document lacks, one whose id is not the template's, one showing its
placeholder and one without text take the template's formatting. The copies of a repeated control
or row are formatted like its first copy, which keeps the template's ids.

```ts
const again = fillContentControls(filled.model, newData, {
	template: template.model,
	keepControlFormatting: true,
});
```

## In the editor

A host that shows the filled document in `<docx-editor>` and fills it again whenever a form
beside it changes passes the model on screen and the template, then applies the result in place:

```ts
const { model } = fillContentControls(editor.documentModel, data, {
	template: template.model,
	optionalSuffix: '_optional',
	lock: { invoice_number: 'sdtContentLocked' },
});
editor.applyDocumentModel(model);
```

Text the user typed outside the controls stays (see above), and so do the selection, the scroll
position, the page shown and the user's undo history; locked controls are filled too.
Assigning `documentModel` instead would rebuild the editor. See
[Applying a model in place](../api.md#apply-document-model).

## Repeating sections and pictures in the editor

With the caret in an item of a repeating section, the context menu has Insert Item Before, Insert
Item After and Delete Item (named by the section's `w15:sectionTitle` when it has one), and a plus
button at the end of the item adds one after it. The button is drawn on the editing surface only,
not in Print Layout or Read Mode. Nested sections act on the innermost item. The commands work in
the body, headers, footers and notes, for sections around paragraphs, in a cell and around rows.

`content-controls/section-items.ts` makes the edit on the model, and what a new item holds was
measured in Word 16 (the header of `section-items.test.ts` lists it):

- The text outside the controls is copied. The innermost controls are emptied: they show their
  placeholder, a check box is cleared, a picture control shows the placeholder picture. A control
  that holds another keeps its text, and a nested section keeps its first item.
- Every copied control has a new id. Bookmarks and permission ranges stay with the source item only.
  A comment that is on the item alone is copied with its replies, as Word does; one that also covers
  text outside the item stays off the copy. Drawings get new ids on save, and a footnote or endnote is
  copied as a note of its own. Pending revisions are taken as accepted in the copy.
- Nothing changes, and a message says why, when the section has
  `w15:doNotAllowInsertDeleteSection`, a control around it is content-locked, the item to delete is
  the last one, content-locked or holds a control that cannot be deleted, a merged cell runs past
  the rows, the table's structure cannot be edited, the item is in a table cell that also holds a
  nested table, or every change must be recorded (tracked changes protection, `forceTrackChanges`).
- While Track Changes is on, no revision of an added or deleted item is recorded, as in Word 16.

A section bound to custom XML (`w15:dataBinding` or `w:dataBinding`) is kept in step when the
document is saved (`section-binding.ts`): the item's node is added as an empty copy of the one
beside it (the same elements, without text or attribute values, as Word does) or removed, and the
`w:xpath` of the controls in the later items is renumbered. An edit whose data could not follow is
refused: an XPath that is not a plain path, a bound section inside another, or a control outside the
section that shows the same data. Items changed in other ways are checked again on save. An item
deleted as text takes its node with it. Items moved whole (one dragged above another) are written in
their new order, and their nodes move with them; what Word does with the data then was not measured.
An item split by another (one of its paragraphs dragged into the other item) makes the save of a
bound section fail with the reason, before any data is changed.

While Track Changes is on, an edit of a control around a cell or a paragraph records its text as
revisions. What the control stores beside the text (a check box's tick, a date, whether it shows its
placeholder) has no revision in a file, so the control keeps what it was in `pendingEdit`
(`content-control-pending.ts`), with the ids of those revisions. Once the last of them is resolved,
rejecting gives that state back, and accepting a deletion shows the placeholder. It is not saved: in a
document opened again, rejecting brings back the text alone.

Insert > Content control > Repeating section puts one item around the selected paragraphs, or
around the rows when the selection spans cells, as Word 16 does. Picture inserts a 200 pixel square
placeholder with `w:showingPlcHdr`; a click on it, or Enter while it is selected, opens the file
chooser, and Choose Picture in the context menu replaces the picture of a filled control. Both run
Change Picture (`picture-change.ts`), so the new picture is fitted into the control's frame and the
rest of the drawing stays. With a picture selected, Picture puts the control around it, inside the
controls the picture is in; a picture that has a picture control is replaced instead, unless a lock
forbids deleting that control.

Building block gallery inserts a control that lists Quick Parts (`w:docPartList`). A click in its
prompt, or Choose Building Block in the context menu, lists the entries of the gallery and category
the control names: those of the document's glossary part, then the host's shared ones
(`buildingBlocksStore`). Developer > Properties changes the gallery and category. Word's own templates are not available to the editor, so their entries are
not listed. An entry of one paragraph goes in as text. One of several paragraphs or a table goes in
as blocks, with the control around them, when the control fills its paragraph; otherwise a message
says why not, as it does while Track Changes is on. An entry of the document's glossary part
that has pictures, links, notes or comments (`partial` on the entry) is read again from the package
when it is inserted (`readGlossaryEntryContent`, loaded on demand), with the glossary's own
relationships and parts. Its embedded pictures get parts of their own, its links their targets, and
its notes and comments new ids, and its lists become new lists with the same levels, all in the undo step that inserts the text. Linked pictures, objects,
charts, pictures inside groups and links the editor would not follow stay behind; so do notes in a
header, footer or note, and comments there, in a shared document and while Track Changes is on. Every
copy gets field ids of its own and loses editing exceptions and bookmarks whose name is in use, and a
field that reaches outside the document (`fieldFromOutside`) leaves only its result, as in a paste. A
notice says so whenever something was left out, from the control and from Quick Parts. Around a cell, the entry's tables
are saved among its paragraphs; in a cell of a merged or nested table, a control takes one paragraph
only, and a message says that the rows cannot change.

A picture or other object in a line keeps its controls in its run properties, where text has a mark
(`controlsOf` in `content-control-spans.ts` reads both). Locks, ids, wrapping, replacing and pasting
treat them alike.

An inline control goes inside the inline control around the caret, unless that one holds only text
or a value, or is locked. Filling and reading act on every level: a control filled as a whole
replaces the controls in it.

## Reading back

`readContentControls(model, { prefix, as })` returns each tagged control's content by tag: the
body first, then headers, footers and notes, in reading order; the first control of a tag wins
(copies of a repeated container share its tag; their inner controls are numbered). A control
around others reads through to them, table cells included. `as: 'html'` writes paragraphs, headings,
emphasis, colour, links, line breaks, lists and tables, without fonts, so reading and filling
again keeps the template's typography; an inline control reads as runs without a paragraph. A
control showing its placeholder reads as empty; check boxes read as `true` or `false`, dates as
`YYYY-MM-DD`, list controls as the chosen entry's value.

## Flattening

`flattenContentControls(model, { removeHiddenParagraphs })` replaces every control (inline, block,
row and cell, nested ones too) by its content, which keeps its formatting; a control showing its
placeholder leaves the placeholder text, as Word does. With `removeHiddenParagraphs`, paragraphs
whose paragraph mark is hidden text and whose runs are all hidden go too (a paragraph with visible
text is kept), before an export to PDF.

## Results

`results` has one entry per control acted on: `tag`, `status` (`filled`, `cleared`, `repeated`,
`removed`, `kept`, `locked`, `skipped`, `missing`), the `story` and header or footer `slot`,
`items` for a repeat, `item` inside a copy (its number) and a `reason` for `skipped` (bound,
locked, the kind, a value that does not fit) and `missing` (a tag in the data that no control
has).

## Not supported

- Controls in DrawingML text boxes are not filled.
- Pictures in HTML values, `rowspan`, and nested HTML tables (flattened).
- A refill without `template`.
- Data-bound controls are not synchronized with their custom XML part.
