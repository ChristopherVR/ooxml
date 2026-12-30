# Comparing documents (`ooxml-core/docx`)

## In the editor

Open **Review > Compare**. Use the open document as the original or revised version, or choose
two unencrypted DOCX files. The open document includes unsaved edits. Enter a reviewer name,
select word or character level and choose which parts to compare. The dialog shows the tracked
body text, counts of changes and any parts the engine could only compare in part.

**Download comparison** creates a separate `Comparison.docx`. Open that file to review, accept
or reject changes. Existing revisions in the inputs are accepted in the comparison copy. The
two inputs remain unchanged. Hosts can cancel the `openComparedDocument` file command to open
the returned bytes in a separate editor session. Disabling any of the `review`, `open` or
`export` capabilities hides Compare.

The preview shows body text only. Inspect the downloaded document for headers, notes, drawings
and other stories. Word may group neighbouring letters differently at character level.

**Review > Combine** merges two reviewed copies of one document, as Word's Combine does. The same
dialog opens: pick the original and the revised copy, choose the name for changes neither copy
tracked and which copy's formatting wins, then download `Combined.docx`. The result lists how many
changes each reviewer made and how many places both copies changed.

## In code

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
  rejecting reach into nested tables too. A cell that gained or lost a nested table shows it
  inserted or deleted whole, and a deleted row keeps the tables nested in its cells, shown
  deleted.
- **Column changes** in plain rectangular tables keep one table when a single column was
  added or removed and the other cells still match by text across all rows. With formatting
  comparison enabled and both grids defined, each changed cell gets a `w:cellIns` or
  `w:cellDel` and counts once in `summary.insertions` or `summary.deletions`. A
  `w:tblGridChange` records the previous grid. Changes to cell widths count as formatting.
  If the column position is ambiguous, the grid cannot be tracked, or the writer cannot
  restructure the table, Compare shows the whole table deleted and inserted. This also
  applies to rows with the same text merged differently. Rejecting restores the original
  table and accepting gives the revised one. Desktop Word can redistribute column widths
  when it removes the marked cells, including when it accepts a deletion in its own
  comparison output.
- **Table properties** are tracked as `w:tblPrChange`, `w:trPrChange` and `w:tcPrChange` with the
  original values, and a changed grid as `w:tblGridChange`. The fields compared are the table's
  width, layout, floating position, alignment, indent, borders, style, look, cell margins,
  shading, cell spacing, caption and description; the row's height, keep-together and header
  flags, alignment, cell spacing and hidden flag; the cell's width, alignment, text direction,
  no-wrap, hide-mark and fit-text flags, shading, borders and margins. Word 16 recognises a
  table's property change only when its cells carry `w:tcPrChange` as well (its own Compare
  writes one on every cell), so every retained cell of a table with a property change gets one, recording
  its unchanged properties; it still counts as the table's one revision. A table style that only
  the original defines is copied into the result so rejecting can restore it. Word 16 does not
  restore a table's caption or description when it rejects a table property change (its own
  Compare's results included): rejecting in this library restores them, rejecting in Word keeps
  the revised ones. Likewise, rejecting a row height change in Word restores the height as a
  minimum (`atLeast`) even when it was exact, its own Compare's results included.
- **Hyperlinks**: text that gained, lost or changed its link is shown deleted and inserted, as
  Word 16 records it (OOXML has no tracked change for a link itself). A link shown wholly
  inserted or deleted is written as a `HYPERLINK` field inside the change, as Word writes it,
  since a `w:ins` or `w:del` cannot hold a `w:hyperlink`; a changed label inside an unchanged link
  stays in its `w:hyperlink`, and the reader keeps tracked changes there.
- Pictures, field markers, breaks and other non-text runs are compared whole, never split. A
  simple field (`w:fldSimple`) is marked through its result runs only: rejecting its insertion
  in Word removes the result text but keeps the field, which Word then updates.
  A drawing deleted from the original (a picture, text box, shape, group, WordArt, chart,
  diagram or embedded object, in the body, a header, a footer or a note) is carried into the
  result as the original wrote it: every part it relates to (pictures, the chart and its
  workbook, the diagram's parts, the embedded object) is copied under a new name with the parts
  those relate to in turn, and its links are kept as written. Only a drawing the reader could not
  line up with the original's XML is not carried (a warning says so, and `textBoxes` is listed
  when it held a box). A drawing whose box or shape text changed
  is shown deleted and inserted whole unless the box is compared in place. Deleted text keeps its direct formatting and any style or list the revised
  document also defines. A revised paragraph whose runs carry formatting the writer cannot split
  (and, when the writer refuses a picture, every paragraph with a picture) is shown inserted
  whole with the original text deleted, so the result still saves; a warning says so.

Comments are not revisions in OOXML, so the result holds the comments of both inputs, as Word 16's
does: each comment of the original stays on the same characters wherever they are unchanged or
deleted (repeated paragraphs, edited paragraphs, tables and notes included), with its replies,
its resolved state and its formatting, which is copied from the original's `w:comment` as
written, with its links and pictures (their parts copied under new names). An edited comment appears as the original and revised comment, not a tracked change.
Accepting or rejecting text revisions does not resolve those comments, as in Word. A thread both
documents have unchanged at the same characters is not repeated (dates are not compared).

## Headers, footers, notes, text boxes and moves

Matched headers and footers track text changes in their own parts. The match uses the section
position and the default, first-page or even-page slot, not the file name. A shared part is
compared once when its corresponding original references agree. A header or footer added where
no section showed one before, or removed where none shows one after, is compared with an empty
story. First-page and even-page slots require the corresponding page mode to be active in both
documents; a story the original lacks in a slot that neither document shows anywhere is kept as
revised, since no page shows it either way. Stories with pictures, charts, links or other
content are compared like plain ones: what the original shows deleted is carried over with its
parts as in the body. Accepting or rejecting
can leave an empty referenced part, as in Word. When an enabled slot in a later section
switches between inherited and explicit text (link to previous turned off or on), comparison
tracks the two effective stories in an independent part. As in Word, that section retains the explicit override after accepting
or rejecting, while subsequent inheriting sections follow it. Unrelated slots keep their links.
When both effective stories are a single paragraph with one plain HTTP(S) hyperlink, comparison
tracks changes to its label or destination as a whole field. An unchanged plain text run on either
side stays outside the revisions. If the destination changes and a plain run on one side is edited,
the text edit tracks separately when the link label and a plain run on the other side still match.
At word granularity, one replacement on each side also tracks separately when both runs retain
their surrounding text and spacing. Other link edits are compared as text, each changed link shown deleted and inserted whole.
This does not change the link in earlier sections.
If several explicit slots share a revised part but used different parts before, the comparison
makes one independently revisable copy per original story; each copy starts from the shared part,
its relationships included. Slots that shared the same story in both inputs stay shared.

Sections pair by their section-break marks, as in Word 16, so the documents may have different
numbers of sections; the final sections pair with each other. A break only the revised document has
ends a paragraph shown inserted, and its section keeps its headers and footers untracked: rejecting
the paragraph removes the break, and the text before it joins the following section, as in Word. A
break only the original has ends a paragraph shown deleted that carries the original's section
properties and its headers and footers, copied into new parts with the parts they relate to. A
paragraph that gained or lost a break while its text matched is shown deleted and inserted whole,
since paragraph properties cannot track a section. A break next to a table (after one, or ending a
section that holds only a table) pairs the same way.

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
table cells keep the revised drawing and track text changes inside it. A box is matched by its
anchor paragraph's text and its look (size, shape, fill, wrapping), not by its position: a box
that only moved, as an anchored box does when a margin or the text above it changes, is still
compared in place, its revised position is kept (OOXML has no tracked change for a drawing's
position) and a warning says so. A box whose look changed is shown deleted and inserted whole.
A table row must stay in
place and have unique, unchanged text outside the text box. Existing individually matched header and footer parts also track nested text changes. An identical standalone VML fallback tracks the same edits (identical apart from the bookmark, paragraph and relationship ids Word gives that copy, where the relationships point at the same targets). If the fallback differs from the primary story, comparison keeps the revised header or footer unchanged and reports the omission. The first box of a linked chain is compared in place like any other (the chain's text lives in it; Word 16 records nothing for such a change). Grouped boxes and WordArt are compared as whole objects, as Word 16 does: a changed one is shown deleted and inserted whole, and accepting or rejecting gives either document exactly.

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

| Part                  | What the result shows                                                                                                                                                                                                                                                      |
| --------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `headersAndFooters`   | Sections whose breaks could not be paired, a header or footer whose drawing compatibility fallback has different text (kept as revised), a part shared by a header and a footer slot that needs splitting, or a drawing in a deleted story that could not be carried over. |
| `notes`               | Only when `compareFootnotes` is off, or a deleted reference sits in a story whose note could not be located.                                                                                                                                                               |
| `comments`            | Only when `compareComments` is off, or an original comment's body names a relationship the comparison could not copy (it keeps only its text) or its anchor could not be carried over.                                                                                     |
| `textBoxes`           | Only when `compareTextBoxes` is off, or a box could be neither compared in place nor carried over (its story's drawings did not line up with the original's XML).                                                                                                          |
| `moves`               | Only when `compareMoves` is off, or moved text Word 16 records as a move could not be recorded (see Moves above).                                                                                                                                                          |
| `paragraphFormatting` | Formatting disabled, or original properties refer to a style, list or relationship that cannot safely be restored.                                                                                                                                                         |
| `tableFormatting`     | Formatting disabled, or a row whose cells do not line up with the original's while their nested tables differ, or a cell whose nested tables would be shown replaced rather than compared in place or inserted and deleted whole.                                          |
| `sections`            | Formatting disabled, section breaks that could not be paired, a property change without a stable section boundary, or the even and odd headers setting differs (see below).                                                                                                |

**Not representable:** different odd and even pages (`w:evenAndOddHeaders`) is a document setting
in `settings.xml`, and OOXML has no tracked-change markup for settings. Word 16 keeps the
original's setting in its result without a revision, so neither accepting nor rejecting gives
both documents there; the comparison keeps the revised setting and lists `sections`.

**Where Word differs:** a section's different first page (`w:titlePg`) is a section property and
is tracked in `w:sectPrChange`, so accepting and rejecting here give either document. Word 16
keeps the setting on when it accepts a change that turned it off (its own Compare's results
included), so accepting in Word keeps the original's first-page header there. A link to the
previous section's header (a missing `w:headerReference`) cannot be tracked either: as Word
does, the comparison gives the section its own part showing both stories, so accepting or
rejecting gives the right text and the section keeps its own (unlinked) header.

Tracked page setup includes first-page and subsequent-page printer tray choices. Rejecting the
change restores the original choices or removes an override if no tray was specified before.
Rejecting a document grid change restores its earlier line and character spacing, or removes a
grid added to a section that had none. When a changed section break originally started on the
next page, rejecting restores that default even when
the original document did not specify a break type explicitly.

A single otherwise unchanged move to or from the final body paragraph keeps the separate
tracked paragraph breaks that Word uses.

## Combining two reviewed copies

`combineDocuments(original, revised, options)` keeps the tracked changes of both copies under their
own authors and dates, where Compare accepts them first. It takes Compare's options and
`keepFormattingFrom` (`'original'` by default), and returns Compare's result with `reviewers` (the
changes per author) and `conflicts`. The code is in `src/core/docx/compare/combine/` and runs on
the same engine:

- The text both copies started from (everything except tracked insertions) is aligned first. A
  deletion by either copy is kept on that text, and both copies' insertions are kept at their place,
  the original's first. A change both copies hold alike is shown once.
- An insertion both copies hold (a third reviewer's, sent on with them) is found by its author and
  date and by its words, so what either reviewer typed into it, deleted from it or formatted in it
  since stays a change inside that one insertion. Rows inserted in both copies pair the same way.
- An insertion one copy still tracks and the other has accepted stays an insertion. If the other
  copy then deleted it, the text, paragraph mark or row carries both changes (`insertion` beside a
  `delete` revision; `w:ins` and `w:del`): accepting all removes it, and so does rejecting all. An
  accepted insertion that was edited without tracking is recognized while more than half of its
  words are left.
- Text that differs without a tracked change in either copy is marked as a change by
  `options.author`, as Compare marks it.
- Moves keep their linked halves. A move whose other half could not be kept becomes a plain deletion
  or insertion.
- Text takes one formatting change. When both copies formatted the same text differently, the copy
  named by `keepFormattingFrom` wins and `conflicts.formatting` counts the place.
  `conflicts.text` counts the places where both copies inserted their own text, and moves that came
  apart; both versions stay in the result, for the reader to accept or reject.
- Comments of both copies are kept; one both copies hold is not repeated.

- Tables whose cells hold tracked changes, links, bookmarks or merges combine row by row like plain
  ones. A table that still cannot be merged is shown twice, the original's rows marked deleted and
  the revised copy's inserted; rows a reviewer added stay tracked insertions in the copy they were
  added to, `conflicts.text` counts the table and a warning says to check both before accepting.

- Text one reviewer typed into a passage the other moved, or deleted from it, is shown at the
  passage's new place, in the body and in each header, footer, note and text box, and
  `conflicts.text` counts the move. It also counts a move whose two sides hold different text, where
  those changes stay at the place the text left, and two moves that take some of the same words,
  which are then at both new places. Rejecting only the move then leaves the
  typed text at that new place.
- If one reviewer moves a passage and another changes its character formatting with Track Changes,
  the formatting follows the same characters. Each side must have the same ordinary text in a
  single paragraph. Run boundaries can differ. The two sides share a formatting revision id so
  accepting or rejecting that change works before or after deciding on the move. Where tracked
  formats differ, `keepFormattingFrom` selects the winner for the overlap.
- A column only one copy has stays in the one table, tracked as inserted or deleted cells under the
  name of the reviewer who changed it, or `options.author` where the copy does not track it.

Paragraph formatting and paragraph splits still stay where the passage began. When the moved text
differs, spans several paragraphs or contains fields, controls, page breaks or objects, tracked
character formatting stays there too and `conflicts.formatting` counts the move.
One-sided columns need a rectangular table with a grid and no merged cells; any other table
with a different column count, or whose copies track changes to different cells, is shown twice. A deletion inside a paragraph the writer cannot
split (which is shown whole) is not marked there; `conflicts.text` counts it. An inserted table one
copy edited without tracking is shown as two tables. With `compareHeaders: false` the result has the revised copy's headers
only. Text both copies deleted carries one reviewer's name, the revised copy's. Placement has not
been measured against Word's own Combine.

## Checking against Word

`src/core/docx/__fixtures__/compare/generate-word-compare.ps1` (Windows, Word 16, manual) builds
original and revised pairs with Word and saves Word's own comparison of each (`*-word.docx`).
`compare.word.test.ts` checks that `compareDocuments` marks the same inserted, deleted and
reformatted spans (`revisionSpans`) as Word for eight pairs: word edits with paragraphs added
and removed, formatting changes, inputs with their own tracked changes, character granularity,
table rows, a paragraph split in two, an inserted sentence that repeats the words around it and
a deleted last paragraph.
The pairs were compared with Word's moves detection off (`CompareMoves` false). The results also
open in Word with the same revision count, and rejecting them all in Word gives the original text.
Each fixture result's accept-all and reject-all in the model give the revised and original body
text (`compare.test.ts`).

The edge cases (nested tables, table properties, section breaks next to tables, moves, deleted
charts, diagrams, embedded objects and pictures in every story, comments with links and pictures,
headers unlinked, relinked, added or removed in any section, and hyperlink changes) were also
checked by hand against Word 16 through its automation interface: pairs saved by Word, compared
here, then each result opened in Word and accepted and rejected whole (`AcceptAllRevisions`,
`RejectAllRevisions`), comparing the text, sections, headers, tables, shapes, comments and links
Word reports with Word's own open of the revised and the original. Where Word's own Compare
behaves differently (row height rules, captions, the different first page) the sections above say
so.
