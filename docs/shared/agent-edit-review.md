# Agent edits as a reviewable diff (`ooxml-core/automation`)

An agent's edits can be held back until someone has seen what they change. The agent proposes
edits; the host shows the diff; only an approved proposal is applied. Spreadsheets come first
(issue #156). The envelope is format-neutral so the other formats can follow with their own
edits and diffs.

```ts
import { applyXlsxProposal, proposeXlsxEdits } from 'ooxml-core/automation';

const { proposal, report } = await proposeXlsxEdits(bytes, [
	{ op: 'setCells', sheet: 0, cells: [{ address: 'B2', input: '=SUM(B3:B9)' }] },
	{ op: 'renameSheet', sheet: 0, name: 'Inputs' },
]);
console.log(report); // what would change, nothing is saved
if (approved) bytes = (await applyXlsxProposal(bytes, proposal)).bytes;
```

## Proposing

`proposeXlsxEdits(bytes, edits, { maxDifferences })` applies the edits to a copy of the workbook
through the core edit session (formulas are recalculated) and compares the copy with the original
using `compareWorkbooks` (see `docs/xlsx/dev/compare.md`). It returns:

- `proposal`: `{ format: 'xlsx', base, edits, id }`, plain JSON a host can store or send back.
- `comparison`: the structured `WorkbookComparison`, bounded by `maxDifferences` (default 1000).
- `report`: `comparisonText(comparison)`, the same diff as plain text.
- `warnings`: loader warnings.

The diff is only as complete as the comparison: everything it does not look at (row heights,
comments, drawings and more) is listed in `comparison.notCompared` and at the end of the report.
Cells are matched by address, so inserting a row shows as a change to every cell below it.

## Applying

`applyXlsxProposal(bytes, proposal)` re-runs the proposal's edits and saves the result. It refuses,
changing nothing, when:

- `bytes` are not the workbook the proposal was made against (`base` is the SHA-256 of those
  bytes), so an approval never lands on a file that changed in the meantime;
- the proposal was changed after it was made (`id` is the SHA-256 of the format, base and edits,
  with object keys sorted).

The seal is a consistency check, not a signature: whoever can call `createEditProposal` can seal
other edits. A host that does not trust the agent keeps the proposal itself, between showing the
diff and applying it, rather than taking it back from the agent.

To accept only some of the edits, propose that subset again and review its diff: edits can depend
on each other (a formula reading a cell another edit fills), so a subset can change things the
full diff did not show.

## Reviewing edit by edit

`reviewXlsxEdits(bytes, edits)` returns the same `proposal` with what a person needs to approve it
from a list, one entry per edit, instead of one diff of the whole workbook:

- `steps`: for each edit, the sheet's name at that point, what the typed cells held (`cells`), the
  filled cells it removes (`lost`, at most `maxLost`, and `lostCount`), the comments, drawings and
  tables that go with them, the merged cells that clearing formats splits, the defined names and
  chart series it leaves at `#REF!`, and where the edited cells are once every edit has run (`at`).
  `results` holds the cells that end up with something else than what the edit types or clears, such
  as a table header that must stay unique, and `covered` the typed cells a merged cell hides.
  Conditional formats, data validation and hyperlinks that go with an edit are not reported.
- `effects`: the cells whose value changes although no edit names them, at most `maxDifferences`
  (`truncated` says when there are more). The comparison first puts
  the original's rows, columns and sheets where the edits put them, so a cell that only moved is
  not listed.

## Edits

Edits are JSON objects run in order, each on the workbook the previous ones left. Sheets are
zero-based indexes, ranges are A1 references, rows are numbered from 1 and columns are letters, as
Excel shows them. At most 1,000 edits and 10,000 cell inputs per proposal.

| `op`                              | Fields                                 | Does                                                     |
| --------------------------------- | -------------------------------------- | -------------------------------------------------------- |
| `setCells`                        | `sheet`, `cells: [{ address, input }]` | Types each input into its cell (`=` starts a formula).   |
| `clear`                           | `sheet`, `range`, `what?`              | Clears `contents` (default), `formats`, `all` and so on. |
| `format`                          | `sheet`, `range`, `style`              | Applies a style patch (`numFmt`, `font`, `fill`, ...).   |
| `merge` / `unmerge`               | `sheet`, `range`, `mode?`              | Merges (`merge`, `center`, `across`) or unmerges.        |
| `insertRows` / `deleteRows`       | `sheet`, `row`, `count`                | Inserts above `row`, or deletes from `row` down.         |
| `insertColumns` / `deleteColumns` | `sheet`, `column`, `count`             | Inserts left of `column`, or deletes from it rightwards. |
| `addSheet`                        | `name?`, `at?`                         | Adds a sheet.                                            |
| `renameSheet` / `deleteSheet`     | `sheet`, `name`                        | Renames or deletes a sheet (one sheet always stays).     |
| `setName` / `deleteName`          | `name`, `formula`, `sheet?`            | Adds, replaces or deletes a defined name.                |

The first invalid edit throws `Edit <n>: <reason>` and nothing is proposed or saved.
`applyXlsxEdits(workbook, edits)` applies the same edits to a loaded workbook, for hosts that
already hold one (an editor showing the proposal live, for example).

## Other formats

`createEditProposal(format, bytes, edits)` and `checkEditProposal(proposal, format, bytes)` are the
format-neutral half. A format adds its edit type, an apply function and a diff. Word already has a
native review flow: tracked changes the user accepts or rejects in Word or the suite's editor.

`applyDocxEdits(bytes, edits, { track })` applies a batch of Word edits in one save: directly, or
with `track: { author }` as tracked changes. Accepting them all gives what the direct edits write;
rejecting them all gives the document back. Paragraph ids and run indexes refer to the document as
it was given, so any edit can be left out.

| `op`               | Fields                                            | Does                                                                        |
| ------------------ | ------------------------------------------------- | --------------------------------------------------------------------------- |
| `setRunText`       | `paragraphId`, `runIndex`, `text`                 | Replaces the text of an ordinary run, in any story.                         |
| `formatRuns`       | `paragraphId`, `runIndex`, `lastRunIndex?`, `set` | Sets or removes direct character formatting.                                |
| `insertParagraphs` | `paragraphId`, `position?`, `paragraphs`          | Adds text, headings (`heading: 1` to `3`) or list items (`list`) beside it. |
| `deleteParagraph`  | `paragraphId`                                     | Deletes a paragraph of the body or of a table cell.                         |

Refused, changing nothing: two edits of the same text, an edit inside a paragraph that is also
deleted, a direct edit of a document that tracks changes, and deleting a paragraph that ends a
section, holds a picture, equation, note or comment, or already has tracked changes. As a tracked
change, a paragraph holding a field cannot be deleted either. `suggestDocxRunText` remains for
text alone.

## Tools

The headless tool list (`xlsxTools` in `ooxml-core/automation`, see `docs/shared/mcp.md`) has both
steps: `xlsx_propose_edits` is a read tool returning the report, the number of differences,
`truncated`, `notCompared` and the proposal; `xlsx_apply_proposal` is an edit tool taking that
proposal unchanged. Their results leave out the per-cell styles of the full comparison to stay
small; call `proposeXlsxEdits` directly for the structured `comparison`. A host gives the user the
report between the two calls; an MCP client shows it as the propose tool's result before the
apply call, which is not read-only, asks for approval.
