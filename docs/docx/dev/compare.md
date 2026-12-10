# Comparing documents (`ooxml-core/docx`)

`compareDocuments(original, revised, options)` is Word's Review > Compare: it returns a new DOCX
package whose content is the revised document, with everything that changed since the original
recorded as tracked changes by one author. Accepting every change gives the revised body text;
rejecting every change gives the original body text. Supported changes in headers, footers, notes
and formatting are also tracked. See [Not compared](#not-compared) for what may not be restored.
The code is in `src/core/docx/compare/`; it is DOM-free and changes neither input.

```ts
import { compareDocuments, listRevisions } from 'ooxml-core/docx';

const result = await compareDocuments(v1Bytes, v2Bytes, {
	author: 'Reviewer',
	granularity: 'word', // or 'character'
	// Each part is on by default, as in Word's Compare dialog:
	compareFormatting: true, // CompareFormatting
	compareHeaders: true, // CompareHeaders
	compareFootnotes: true, // CompareFootnotes (footnotes and endnotes)
	compareTextBoxes: true, // CompareTextboxes
	compareComments: true, // CompareComments
	compareMoves: true, // CompareMoves
	allTextMoves: false, // also record text moved between paragraph middles (Word does not)
});
await writeFile('compared.docx', result.bytes);
console.log(result.summary); // { insertions, deletions, formatChanges }
listRevisions(result.model); // the same changes, as the editor lists them
```

`result.model` is the saved package loaded again, so the model and the bytes agree. `warnings`
names content the comparison could not carry over, and `notCompared` lists every part it did not
compare in full (see below).

## Options

The part options follow `Application.CompareDocuments` and default to on, as Word's do. A part
turned off keeps the revised document's content without tracked changes and is always listed in
`notCompared`:

| Option              | Word option         | When off                                                                                                                   |
| ------------------- | ------------------- | -------------------------------------------------------------------------------------------------------------------------- |
| `compareFormatting` | `CompareFormatting` | No `w:rPrChange`, `w:pPrChange`, table or section property changes (`paragraphFormatting`, `tableFormatting`, `sections`). |
| `compareHeaders`    | `CompareHeaders`    | Headers and footers stay as revised (`headersAndFooters`).                                                                 |
| `compareFootnotes`  | `CompareFootnotes`  | Paired footnotes and endnotes keep the revised text; added and deleted references and their notes stay tracked (`notes`).  |
| `compareTextBoxes`  | `CompareTextboxes`  | Text boxes are compared as whole objects (`textBoxes`).                                                                    |
| `compareComments`   | `CompareComments`   | The result holds the revised document's comments only (`comments`).                                                        |
| `compareMoves`      | `CompareMoves`      | Moved paragraphs show as a deletion and an insertion (`moves`).                                                            |

## How it compares

The rules follow Word 16's observable output (`Application.CompareDocuments`, new document):

- **Tracked changes in either input are accepted first**, as Word does by default ("Word will
  consider these changes accepted for the purpose of the comparison").
- **Paragraphs with the same text are aligned first** (Myers' O(ND) difference over the
  paragraphs). The paragraphs between two aligned ones are compared as one stream of words (or
  characters), paragraph marks included, so a changed paragraph shows only its changed words, a
  removed paragraph is deleted with its mark, and text merged from two paragraphs shows the
  deleted mark between them.
- **The last paragraph mark of the body or a table cell is never marked**: a paragraph added at
  the end marks the previous paragraph's mark as inserted, as Word does.
- **Word granularity** splits text into words, single spaces and punctuation; spaces left between
  two changes join them (`Alpha [BETA gamma][beta GAMMA].`, not two replacements around a kept
  space), and an insertion or deletion that could sit in several places is placed with its edges
  at paragraph marks, then at the start of a sentence, then at spaces. **Character granularity** marks single characters
  (`colo[u]r`).
- Deletions come before insertions in a replaced span. Each contiguous span is one revision; ids
  are numbered on save by the same allocator the editor uses.
- **Formatting changes** of unchanged text are recorded as `w:rPrChange` with the original run
  properties (direct run formatting is compared; `compareFormatting: false` turns this off).
- **Tables** are compared row by row: rows with the same text pair, the rows of a changed stretch
  pair by their words, paired rows are compared cell by cell, and the rest are tracked row
  insertions and deletions (`w:trPr/w:ins`, `w:trPr/w:del`) with their content marked. Rows
  whose cells hold nested tables pair when their own text is the same; each cell's paragraphs
  and nested tables are then compared in place as in the body (text, run and paragraph
  formatting, rows, table, row and cell properties), and `listRevisions`, accepting and
  rejecting reach into nested tables too. A table the result cannot be saved over is shown deleted and inserted
  whole, merged cells included: one whose rows the writer cannot restructure (merged cells,
  nested tables, tracked changes inside its cells in the source), one that gained or lost a
  column, or one whose rows of the same text are merged differently. Rejecting gives the original
  table back and accepting the revised one.
- **Table properties** are tracked as `w:tblPrChange`, `w:trPrChange` and `w:tcPrChange` with the
  original values, and a changed grid as `w:tblGridChange`. The fields compared are the table's
  width, layout, floating position, alignment, indent, borders, style, look, cell margins,
  shading, cell spacing, caption and description; the row's height, keep-together and header
  flags, alignment, cell spacing and hidden flag; the cell's width, alignment, text direction,
  no-wrap, hide-mark and fit-text flags, shading, borders and margins. Word 16 recognises a
  table's property change only when its cells carry `w:tcPrChange` as well (its own Compare
  writes one on every cell), so every cell of a table with a property change gets one, recording
  its unchanged properties; it still counts as the table's one revision. A table style that only
  the original defines is copied into the result so rejecting can restore it. Word 16 does not
  restore a table's caption or description when it rejects a table property change (its own
  Compare's results included): rejecting in this library restores them, rejecting in Word keeps
  the revised ones.
- Pictures, field markers, breaks and other non-text runs are compared whole, never split. A
  simple field (`w:fldSimple`) is marked through its result runs only: rejecting its insertion
  in Word removes the result text but keeps the field, which Word then updates.
  A drawing deleted from the main story of the original (a picture, text box, shape, group or
  WordArt) is carried into the result as the original wrote it, its pictures copied under new
  part names; one whose relationships name anything but pictures (a chart, diagram, embedded
  object or link), or one deleted from a header, footer or note, is not carried (a warning says
  so, and `textBoxes` is listed when it held a box). A drawing whose box or shape text changed
  is shown deleted and inserted whole unless the box is compared in place. Deleted text keeps its direct formatting and any style or list the revised
  document also defines. A revised paragraph whose runs carry formatting the writer cannot split
  (and, when the writer refuses a picture, every paragraph with a picture) is shown inserted
  whole with the original text deleted, so the result still saves; a warning says so.

Comments are not revisions in OOXML, so the result holds the comments of both inputs, as Word 16's
does: each comment of the original stays on the same characters wherever they are unchanged or
deleted (repeated paragraphs, edited paragraphs, tables and notes included), with its replies,
its resolved state and its formatting, which is copied from the original's `w:comment` as
written. An edited comment appears as the original and revised comment, not a tracked change.
Accepting or rejecting text revisions does not resolve those comments, as in Word. A thread both
documents have unchanged at the same characters is not repeated (dates are not compared).

## Headers, footers, notes, text boxes and moves

Matched headers and footers track text changes in their own parts. The match uses the section
position and the default, first-page or even-page slot, not the file name. A shared part is
compared once when its corresponding original references agree. In a single section, a plain
header or footer added or removed is compared with an empty story. First-page and even-page
slots require the corresponding page mode to be active in both documents. Accepting or rejecting
can leave an empty referenced part, as in Word. When an enabled slot in a later section
switches between inherited and explicit plain text, comparison tracks the two effective stories
in an independent part. As in Word, that section retains the explicit override after accepting
or rejecting, while subsequent inheriting sections follow it. Unrelated slots keep their links.
When both effective stories are a single paragraph with one plain HTTP(S) hyperlink, comparison
tracks changes to its label or destination as a whole field. An unchanged plain text run on either
side stays outside the revisions. If the destination changes and a plain run on one side is edited,
the text edit tracks separately when the link label and a plain run on the other side still match.
At word granularity, one replacement on each side also tracks separately when both runs retain
their surrounding text and spacing. Other neighbouring edits keep the override as revised.
This does not copy other relationships or change the link in earlier sections.
If several explicit slots share a revised part but used different plain parts before, the comparison
makes one independently revisable copy per original story; each copy starts from the shared part,
its relationships included. Slots that shared the same story in both inputs stay shared.

Sections pair by their section-break marks, as in Word 16, so the documents may have different
numbers of sections; the final sections pair with each other. A break only the revised document has
ends a paragraph shown inserted, and its section keeps its headers and footers untracked: rejecting
the paragraph removes the break, and the text before it joins the following section, as in Word. A
break only the original has ends a paragraph shown deleted that carries the original's section
properties and its headers and footers, copied into new parts. A paragraph that gained or lost a
break while its text matched is shown deleted and inserted whole, since paragraph properties cannot
track a section. Original headers and footers with their own relationships cannot be copied that
way and are reported.

Footnotes and endnotes pair at a unique position in unchanged paragraph text, even when Word
renumbers the references. A plain note can also stay paired when the same-position paragraph
is edited, if its single reference still has a unique unchanged beginning or ending with at
least two words. This also applies to corresponding cells in a single ordinary rectangular table
when its rows remain aligned in place. Ordinary main-body paragraphs can shift after a paragraph
insertion or deletion if one note anchor stays between the same two uniquely unchanged paragraphs.
Other references and their available note text are shown as inserted or deleted instead of guessing a match.
A reference whose note is missing from the notes part is compared as a reference to an empty note,
which is how Word repairs such a file, so the result gives it an empty note and rejecting a deleted
one restores it.

Uniquely matched DrawingML and standalone legacy VML text boxes in the main body and in paired
table cells keep the revised drawing and track text changes inside it. A table row must stay in
place and have unique, unchanged text outside the text box. Existing individually matched header and footer parts also track nested text changes. An identical standalone VML fallback tracks the same edits. If the fallback differs from the primary story, comparison keeps the revised header or footer unchanged and reports the omission. The first box of a linked chain is compared in place like any other (the chain's text lives in it; Word 16 records nothing for such a change). Grouped boxes and WordArt are compared as whole objects, as Word 16 does: a changed one is shown deleted and inserted whole, and accepting or rejecting gives either document exactly.

A paragraph moved elsewhere is recorded as `w:moveFrom` and `w:moveTo` with linked move ranges.
Paragraphs whose text repeats pair in order, and a moved paragraph that was also reformatted
keeps `w:rPrChange` and `w:pPrChange` on its moved-to side, as Word records it. Text of at least
three words moved within a paragraph is recorded the same way (Word 16 does this too). Text moved
to another paragraph is recorded where Word 16 records it: when the moved-to text starts its
paragraph (or is a whole new paragraph), or ends it while the moved-from text started its own
paragraph. Text moved between the middles of two paragraphs, or from the end of one paragraph to
the end of another, stays a deletion and an insertion, as in Word; `allTextMoves: true` records
those as moves too. Spacing at the edges of the moved text stays a plain deletion or insertion.
`listRevisions` reports both halves under one move name; accepting gives the new position,
rejecting the old one.

## Not compared

`notCompared` lists parts that the comparison did not cover in full, besides those turned off:

| Part                  | What the result shows                                                                                                                                                                                                                |
| --------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| `headersAndFooters`   | A slot whose page mode or link to the previous section cannot be tracked, a shared part whose original stories are not plain, or a section only the original has whose headers have relationships.                                   |
| `notes`               | Only when `compareFootnotes` is off, or a deleted reference sits in a story whose note could not be located.                                                                                                                         |
| `comments`            | An original comment whose body refers to the comments part's relationships (a link or picture) keeps only its text, or a comment anchored on a deleted picture is dropped.                                                           |
| `textBoxes`           | Only when `compareTextBoxes` is off, or a box could be neither compared in place nor shown deleted and inserted whole (a box deleted from a header, footer or note, or one whose drawing names a chart, diagram or embedded object). |
| `moves`               | Only when `compareMoves` is off: moved text then shows as a deletion and an insertion.                                                                                                                                               |
| `paragraphFormatting` | Formatting disabled, or original properties refer to a style, list or relationship that cannot safely be restored.                                                                                                                   |
| `tableFormatting`     | Formatting disabled, or a cell whose nested tables could not be compared in place (it gained or lost a nested table, or a nested table would be shown replaced).                                                                     |
| `sections`            | Formatting disabled, a section break that ends on a table, or the even and odd headers setting differs (see below).                                                                                                                  |

**Not representable:** different odd and even pages (`w:evenAndOddHeaders`) is a document setting
in `settings.xml`, and OOXML has no tracked-change markup for settings. Word 16 keeps the
original's setting in its result without a revision, so neither accepting nor rejecting gives
both documents there; the comparison keeps the revised setting and lists `sections`.

Tracked page setup includes first-page and subsequent-page printer tray choices. Rejecting the
change restores the original choices or removes an override if no tray was specified before.
Rejecting a document grid change restores its earlier line and character spacing, or removes a
grid added to a section that had none. When a changed section break originally started on the
next page, rejecting restores that default even when
the original document did not specify a break type explicitly.

A single otherwise unchanged move to or from the final body paragraph keeps the separate
tracked paragraph breaks that Word uses.

## Checking against Word

`src/core/docx/__fixtures__/compare/generate-word-compare.ps1` (Windows, Word 16, manual) builds
original and revised pairs with Word and saves Word's own comparison of each (`*-word.docx`).
`compare.word.test.ts` checks that `compareDocuments` marks the same inserted, deleted and
reformatted spans (`revisionSpans`) as Word for eight pairs: word edits with paragraphs added
and removed, formatting changes, inputs with their own tracked changes, character granularity,
table rows, a paragraph split in two, an inserted sentence that repeats the words around it and
a deleted last paragraph.
The pairs were compared with Word's moves detection off (`CompareMoves` false), since moves are
not fully compared here. The results also open in Word with the same revision count, and rejecting
them all in Word gives the original text. Each fixture result's accept-all and reject-all in the
model give the revised and original body text (`compare.test.ts`).
