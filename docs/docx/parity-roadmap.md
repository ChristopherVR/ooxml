# Word parity milestones

Status reviewed against the current model, shared editor and regression tests on
2026-10-03. Reviewed 2026-10-15 for footnote continuation, nested tables, Update Fields,
chart painting and editable Print Layout pages. Microsoft Word equivalence is the target, not a capability claim for
this release. Import, visual layout, editing, export, preservation and accessibility
must each be demonstrated independently. Keeping XML does not prove that it renders
or recalculates correctly.

## Current foundation

One `<docx-editor>` implements the UI for six lifecycle adapters: React, Vue,
Angular, Svelte, Solid and Vanilla. All document logic belongs in `ooxml-core/docx`
and its layout/load subpaths; `docx-core` is a thin re-export. Shared drawing,
diagram, maths and collaboration logic belongs in the corresponding core areas.
`ole2` owns the legacy binary codecs. Fix a behavior once in the shared editor,
then exercise it through each adapter.

The current implemented subset includes:

| Area                   | Available behavior                                                                                                                                                                             | Evidence and remaining boundary                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                              |
| ---------------------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Text and formatting    | Editing, undo/redo, paragraph and character styles, theme fonts/colors, direct formatting, direction/language metadata, font scale/spacing/position/kerning and ligatures                      | `editor.spec.ts`, `advanced-font-preservation.spec.ts`, `font-advanced-controls.spec.ts`, core style/theme/toggle tests. Browser shaping and Word glyph metrics can differ.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                  |
| Lists                  | Bullets, numbering, multilevel definitions, heading-linked outlines, restart rules and marker alignment                                                                                        | `numbering-restart.spec.ts`, `heading-numbering.spec.ts`, `multilevel-list-dialog.spec.ts`, core numbering tests. Some style-linked and custom numbering remains limited.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                    |
| Tables                 | Rectangular row/column commands, row height/repeat/split properties, default and selected-cell margins, cell borders and Cell/Table solid shading                                              | `table-properties.spec.ts`, `table-borders.spec.ts`, `table-shading.spec.ts`, `table-cell-margins.spec.ts`, core table preservation tests. Merged and nested tables take row, column, merge and split commands (see [preservation](/preservation)); a column inserted or deleted beside a merged cell leaves the rows as Word does; tables with tracked row changes or inline markup in cells stay protected. No per-side border pens or pattern-fill editor.                                                                                                                                                                                                                                                                                |
| Sections and stories   | Per-section page setup and breaks, editable headers/footers/notes, first/even/default variants, Link to Previous, page-number fields                                                           | Header/footer context, variants, link and history browser contracts, core story creation/editing tests. Decorative galleries and full Word story layout remain missing.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                      |
| References and review  | Editable field results, TOC/table of figures, captions/cross-references, explicit Update Fields, comments and tracked-change commands                                                          | `fields.spec.ts` and shared-editor/core field, caption, comment and revision tests. Unsupported field switches and automatic recalculation remain limited.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   |
| Pictures and objects   | Pictures, supported floating-picture layout, hyperlinks/bookmarks, simple inline text boxes, SmartArt display/insert/node/text/layout/style/colour editing, chart and admitted ChartEx editing | Shared chart/diagram core and product browser tests cover history and save/reopen across six bindings. The Format pane exposes supported effects, shape 3D, text, pattern fill, analysis, markers and axis titles; picture media allocation, wider combo cases and native typography/effect fidelity remain limited. SmartArt uses the neutral interpreter with explicit fallback and conservatively generated 2D caches; Styles/Change Colors retain node overrides. Wider native styles, complex 3D/rich-text authoring and drawings in page stories remain incomplete. Native Word/Excel semantic reopen checks are scoped in the [shared delivery ledger](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/parity-done.md). |
| File and preferences   | File Home, Info/properties, New/Open/Save/Save As/Export/Print; display language, theme, review author, spelling/ruler/marks/thumbnails preferences                                            | `file-tab.spec.ts`, `document-properties.spec.ts`, backstage/chrome tests. Preferences apply to this editor session; recent files and account/cloud sharing are missing. Forms, read-only, comments-only and tracked-changes-only protection are enforced (`form-fields.spec.ts`); formatting restrictions refuse direct character and paragraph formatting and locked styles (`formatting-protection.spec.ts`), but which styles are locked cannot be chosen.                                                                                                                                                                                                                                                                               |
| Search and coauthoring | Unicode-aware find and replace with wildcards and Format criteria, authority-based step synchronization and peer cursors                                                                       | Search/controller and collaboration tests plus the local coauthoring demo. Find covers the body and the other stories, but not yet comments, text boxes inside stories, or the host Find dialog (body only). Networking, permissions, persistence and shared-save coordination belong to the host.                                                                                                                                                                                                                                                                                                                                                                                                                                           |

Charts inside drawing groups appear in the editor, Print Layout and exported PDFs.

Seven display locales are available: English, French, German, Spanish,
Simplified Chinese, Japanese and Korean. This is interface localization, separate from document
language and spelling. Spelling uses the browser service; there is no bundled
Word-equivalent grammar or proofing engine.

Imported inline and display equations now render through native MathML using
`ooxml-core/math`. Insert > Equation adds new equations from LaTeX or the gallery, and the
selected equation can be edited. An imported equation that is not edited keeps its original
OMML when surrounding text is edited and saved. Unsupported equation previews show a visible
notice. Print Layout draws equations as SVG from the shared `ooxml-core/math` box model
(the `[Equation]` placeholder appears only when no drawn object is available); this does
not reproduce Word's equation layout.

Print Layout and PDF also draw legacy EQ fields without a saved result. They support
the documented switches: fractions, roots, arrays with alignment and spacing, brackets,
integrals, sums and products, shifts, stacked scripts, lists, boxes and overstrikes, which can nest
within each other or follow each other in one field. Saving retains the field codes. Mixed operand
fonts, sizes and colours remain limited.

The editor's `clockDefaults` supplies DATE and TIME formats for Print Layout, Update Fields
and PDF export. A field with its own picture keeps it. The editor and PDF export also
refresh numeric and relative page references in headers and footers to body bookmarks.
A relative reference names the target's page even when printed on that page. The display
language controls these words, with English as the fallback.

Text-only Word phonetic guides (`w:ruby`) stay together when editing the paragraph.
The `editRubyText` API updates the reading or the base across styled runs. Print Layout
and PDF honor the reading's raise and all five horizontal alignments, distributing
characters across the narrower tier when requested. Side readings (`rightVertical`)
appear to the right of the base, with upright kana and Bopomofo and clockwise Latin
text. Guides with fields or drawings remain unsupported. Print Layout also combines
and rotates East Asian runs, fits grouped text to a specified width and reserves
space for emphasis marks.

When a footnote splits across pages, its opening paragraph's widow control determines
how much text must fit beside the reference. A single line can stay when widow control
is off. The last line travels with the paragraph's space after it.

Print Layout already paginates through `ooxml-core/docx/layout`, including
sections/columns, keep rules, table row fragmentation, repeating table headers,
footnotes, headers/footers, page fields and supported floating pictures. The main
editing surface remains continuous, and Print Layout pages are editable too: the caret,
selection and IME run through the editor's ProseMirror input and are painted on the pages
(`print-editing.spec.ts`, `print-cursor.spec.ts`). Headers, footers, footnotes and endnotes
are edited in place on the pages (double-click a header or footer; press a note's text),
and floating pictures are selectable there (see the [finished parity list](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/parity-done.md)).
Horizontal and vertical merges accept edits, including in repeated table headers and cells
continued across pages (`print-table-editing.spec.ts`). Caret placement at line and page
boundaries is heuristic. Pagination is approximate.

Inspect Document finds [hidden floating VML pictures](/preservation#hidden-floating-pictures)
in the body, headers, footers and notes. It keeps inline pictures that Word displays even with
`visibility:hidden`. Hidden members of groups, VML text boxes and picture fills still need
inspection support. The editor can display a hidden object before removal.

Table Design and Table Layout appear when the selection enters a table. On rectangular
body tables, the tabs offer built-in styles, document styles, style look options,
cell shading and borders, row and column sizing, AutoFit, cell alignment, margins,
repeat headers, positional formulas, text and numeric sort, and conversion to text.
The style previews approximate Word's gallery. Border Painter applies the pen to
existing edges. Freeform Draw Table and the Eraser are unavailable. Formula results
are cached on insertion. See `table-tabs.spec.ts`,
`table-cell-alignment.spec.ts`, and the core table edit tests.

In a [Yjs room](/collaboration), a new row can follow a simultaneous column insertion or
deletion even after its author leaves. The editor keeps occupied cells in the new row, which can
leave an extra cell if its column was deleted. See `collaboration-table-crossings.test.ts`.
If two people delete different rows or columns and together empty a body table, each can
undo their own deletion. This requires updated editors throughout the room.
See `collaboration-table-deletions.test.ts`.

Print Layout and PDF use Word's AutoFit rules for leading and trailing gaps (twips,
percentages and gaps without a width), for merged cells whose preferred width differs from
that of their columns, and for percentage columns beside others. A left-aligned automatic
table in compatibility mode 15 can use the extra room from a negative indent. Automatic and
percentage columns of a table nested in a fixed table still need work. Cell spacing (`w:tblCellSpacing`) is sized
and drawn as Word saves and exports it, and Table Properties sets it.

Toolbar/context-menu clipboard commands retain
supported HTML formatting and tables in the body and stories (`formatted-clipboard.spec.ts`);
plain-text-only browser APIs still work. External HTML does not guarantee preservation
of unsupported OOXML properties or objects. A pasted table keeps its borders, column widths, row
heights, cell margins, spacing, shading and alignment, from this editor, Word, a web page or a
spreadsheet; a pattern becomes a plain colour and a floating position is not taken.
After a Word paste, Ctrl then K, M or T re-applies the original formatting, merges formatting
or keeps text only. Paste Special can also use RTF. Word 16 reopened browser samples with the
selected paragraph styles, a footnote and an embedded picture (`word-paste.spec.ts`). A whole
Word field stays a field; fields that fetch files or run commands, form fields and fields the
selection cuts paste their result. An INCLUDETEXT, USERNAME, MACROBUTTON or EMBED field copied or
dragged within the open document stays a field there; between the body and a header, footer or note
it leaves its result as text. Merge Formatting follows Microsoft's description: it keeps
emphasis that is on a part of the text and takes the formatting before the caret. Text copied in
one document brings its notes, comments, bookmarks, styles, lists and drawings into another, also in
another browser tab. Ribbon and context-menu Paste can use the editor's custom format when the
browser makes it available alongside the HTML (`copied-notes.spec.ts`, `copied-between-windows.spec.ts`,
`paste-clipboard.test.ts`, and [Copy text to another document](/editing#copy-text-to-another-document)
for the limits). Headers, footers and notes take the styles and pictures too; the notes of Word's own
HTML stay text there, and those of text copied in this editor are left out, as in Word. Paste
Special offers a copied PNG or SVG picture. Pictures Word refers to by local path only cannot be
recovered.

## Next implementation priorities

This is the one live list of open work. The [finished parity list](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/parity-done.md) records the
detail and limits of each feature already built.

1. **Reliable layout.** Print Layout pages are editable (caret, selection, IME and
   stories). Work remains on caret placement at line
   and page boundaries, hyphenation (smart-hyphenation pages still differ in glyph positions),
   text between multiple pictures on one line, table autofit, floats inside table cells,
   text-box layout, vertical and East Asian text, complex scripts and font substitution
   against Word-rendered references.
2. **Document preservation under richer edits.** Merge and split cells and row and
   column commands exist. Table Properties sets left, center and right table alignment, and edits
   the left indent for rectangular left-aligned tables. Work remains on contextual formatting for merged or nested tables, and modelled table-structure revisions (`cellIns`, `cellDel`,
   `cellMerge`, `tblPrChange`, `trPrChange`, `tcPrChange`), the tables that stay
   refused (`gridBefore`/`gridAfter`, `hMerge`, row SDTs, inline markup in cells),
   identity-aware undo and save/reopen tests, and formatted clipboard coverage across
   paragraphs, cells and stories. Legacy `.doc` import is main-body text only and needs
   tables, headers, images, fields and formatting.
3. **Drawing and embedded objects.** SmartArt, classic charts and admitted ChartEx editing
   run on the format-neutral core and shared `ooxml-ui` elements. SmartArt style/colour galleries
   and admitted generated 2D caches are implemented. In desktop Word, a Basic Block List keeps
   the edited order on open, resize and reopen. Next are wider native styles, complex
   typography/3D, picture relationship authoring and shapes beyond preset geometry. Add each only after model, parser, layout and
   serializer contracts preserve the source package. Keep UI controls in `ooxml-ui`
   and framework adapters in the viewer.
4. **Word authoring breadth.** Word can create and modify styles from the Home ribbon, and
   DOCX export writes style catalogues, latent styles and theme edits. Design offers a shared
   catalogue of current and historical theme names, named custom colour and font schemes with
   host-managed reuse, paragraph spacing controls, and defaults for new blank documents. Browse
   for Themes imports self-contained `.thmx` palettes, fonts and style matrices, including files
   saved by PowerPoint 16. PowerPoint 16 applied a Save Current Theme export through COM and
   returned the expected accent colour.
   The Effects gallery shows DrawingML effect styles and Word shapes paint ordinary outer and
   inner shadows, glows and soft edges. Exact historical theme values, theme variants and related
   assets, and rendering of reflection, effect DAGs and 3D styles remain open. The built-in names
   follow the [Word Design gallery](https://support.microsoft.com/en-gb/word/training/design-and-edit-in-word)
   and [documented historical catalogue](https://learn.microsoft.com/en-us/answers/questions/4838663/office-2013-themes-missing).
   Mailings supports letters, directories, envelopes and preset label sheets, local or host
   recipients, native address and greeting fields, interactive merge prompts, DOCX and print
   output, and email drafts or host-provided delivery. Custom label stock, printer-specific
   envelope feed settings and full regional address and greeting formats remain open.
   Review > Compare compares two DOCX files or the current document and a file, previews changes
   and exports a separate tracked copy. Word 16 and all six bindings accept and reject its
   revisions (`e2e/docx/compare-documents.spec.ts`). Review > Combine keeps the tracked changes
   of two reviewed copies under their own authors. Tracked character formatting follows matching
   text moved within a single paragraph on each side. Word 16 accepted and rejected a moved
   paragraph with another reviewer's bold change in either input order. The placement of Word's
   own Combine results and exact character-level change boundaries remain open.
   References can generate an index, citations, a bibliography, and a table of authorities from
   Word fields and document sources. The References browser fixture reopens in Word 16 and retains
   the same visible result text after `Fields.Update`. Word adds paragraph and section delimiters
   when regenerating the block fields. Broader bibliography formats, shared sources, exact bookmark
   endpoints, mixed authority formatting, and less common field switches remain open.
   Layout, Picture Format and Shape Format offer Arrange commands for pictures and shapes.
   Picture Format applies all 28 Picture Styles, sets a border and individual effects, adjusts
   brightness, contrast, colour and transparency, resets the picture and resizes it proportionally.
   The browser's saved edits reopen in Word 16 (`e2e/docx/picture-drop-wrap.spec.ts`).
   Remove Background, Picture Look (sharpness, saturation, tone, recolour, artistic effects and
   effect presets), Change Picture and Compress Pictures work with approximations of Office's own
   filters. Picture Layout and direct formatting of VML pictures remain open. Full Crop parity (Word's crop handles, Crop to Shape, crop by percent or length) is also still open.
   Position presets work in Draft, Web Layout and Print Layout. Align, Group and switching
   between fixed and moving anchors still need Print Layout.
   Grouping pictures or formatted objects, vertically laid-out table cells in Print
   Layout and PDF, and more coverage of page-anchored objects remain open.
   Other remaining work includes recalculating IF, `=`, DOCPROPERTY and INCLUDE fields,
   and Find & Replace in comments, text boxes inside stories and the host Find dialog. Review >
   Check Accessibility reports the published Word rules for the body, headers, footers, notes and
   text boxes. Unsupported imported content must
   remain visible or explicitly identified and preserved.
5. **Production review and integration.** Add proofing services, compare/protection
   and application persistence as explicit contracts. Complete cross-browser,
   keyboard/screen-reader, large-document and concurrent-editing coverage before
   advertising replacement-level reliability.

## Document views

The View tab and status bar offer Draft, Print Layout, Web Layout, Read Mode,
Outline and Focus. Web Layout flows across the editor width and shows the
document page colour. Draft and Web Layout use Print Layout's vertical alignment rules
for floating pictures and shapes, estimating page boundaries from the flowed text height.
Read Mode flows the body into one or two columns per
screen, with page buttons and keyboard navigation. Escape returns to the
previous editor view. Focus hides the ribbon and surrounding panels while
keeping the current layout editable.

Outline shows top-level headings and body blocks. It supports level filtering,
branch expansion and collapse, text formatting and first-line display, undoable
outline-level edits, and moving adjacent heading branches within a section.
Level edits preserve the paragraph's existing style. Outline structure commands
are unavailable while tracking changes, collaborating or editing a restricted
document. Read Mode uses browser column layout and displays the main body.

## Acceptance for Word equivalence

Build a checked-in corpus of Word-authored DOCX files with Word-rendered reference
pages and semantic expectations. Include ordinary business documents and difficult
cases: multiple sections, complex tables, linked stories, tracked changes, fields,
floating drawings, SmartArt/charts/equations, RTL/CJK, font substitutions and large
files. Cross-check with another renderer where helpful, but Word is the primary
reference for the stated target.

For each supported feature, require:

- Import diagnostics and expected model/text, including unsupported content.
- UI edit, undo/redo, selection and keyboard behavior in all six bindings.
- Export validation, reopening in Word and this editor, and checks that unrelated
  parts/relationships/content types and opaque source XML stay intact.
- Page counts, line/shape positions and visual comparisons with recorded
  tolerances. A passing serializer test does not establish visual parity.
- Accessibility, clipboard and IME coverage; browser and font versions recorded
  with visual references so differences can be investigated.

The Word reference corpus, how to regenerate it and its current results are in
[verification](/verification).

The existing Word COM checks documented in the [finished parity list](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/parity-done.md)
validate specific exported properties. They are useful evidence for those cases,
not a complete rendered-document comparison corpus or proof of full parity.

## Release gates

Run the repository CI checks, framework browser contracts and independent packed
consumer checks. Consume a published core release, restore any temporary `file:`
dependencies before committing, and reject copied core/binary logic. No unsupported
feature may disappear silently. Record known approximations in the UI/docs and
require evidence for each capability claim.

The [finished parity list](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/parity-done.md) records implemented behavior and its
limits. [Editing text](/editing) and [collaboration](/collaboration) describe the
current integration contracts.
