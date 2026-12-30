# Supported features and the preservation guarantee

This page is the written feature list and preservation guarantee that the
[stability policy](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/stability.md) asks
of a product before it is called Stable. It covers Visio (`ooxml-core/visio`, `visio-core` and the
viewer packages). It says what is modeled and editable, what is carried through a save without being
understood, and what is refused, and with which diagnostic. It does not claim that Microsoft Visio
and this editor render every diagram alike, or that a saved file is identical to the one Microsoft
Visio would write.

## How a save works

A drawing loaded from `.vsdx`, `.vsdm`, `.vstx` or `.vstm` bytes keeps its original OPC package.
`editVsdx` opens that package and changes only the parts the edit batch reaches:

- Every ZIP entry that the edit batch does not touch is copied verbatim from the source archive,
  retaining its original compressed bytes and entry name.
- Only edited XML parts (`visio/pages/page*.xml`, `visio/pages/pages.xml`, `visio/document.xml`,
  `visio/masters/*`, `visio/comments.xml`, `visio/data/*`, `visio/validation.xml`, `[Content_Types].xml`
  or relationship parts when an edit adds or removes a part) are rewritten.
- Inside an edited XML part, untouched shapes, unknown elements, extension attributes, XML comments,
  processing instructions and formulas not owned by the edit stay where they were.
- Every edit batch is atomic: if any command in the batch fails admission or validation, `editVsdx`
  rejects the whole batch and leaves the input bytes unchanged.
- Digital signatures are removed when a signed package is edited (as Microsoft Visio does), and
  macro-enabled packages keep their VBA project part verbatim unless a VBA edit changes it.

A drawing created with `createVsdx` starts from a clean, Visio-compatible one-page package with
default styles, fonts, page sheet and windows metadata.

## Kept verbatim

The round-trip tests in
[`edit-preservation.test.ts`](https://github.com/ChristopherVR/ooxml/blob/main/src/core/visio/edit-preservation.test.ts)
and
[`print-settings-preservation.test.ts`](https://github.com/ChristopherVR/ooxml/blob/main/src/core/visio/print-settings-preservation.test.ts)
load packages carrying these parts, edit a page, save, and assert that every untouched entry is
byte-identical:

| Kept                                                                                                                         | Notes                                                                                         |
| ---------------------------------------------------------------------------------------------------------------------------- | --------------------------------------------------------------------------------------------- |
| `customXml/*` items, their properties and relationships                                                                      | Kept byte for byte.                                                                           |
| `visio/vbaProject.bin` and macro-enabled content types                                                                       | Kept verbatim on ordinary drawing edits; macros never run without explicit host/user consent. |
| `docProps/core.xml`, `docProps/app.xml`, `docProps/custom.xml`                                                               | Kept byte for byte unless a metadata edit targets them.                                       |
| `visio/masters/*` and stencil parts                                                                                          | Kept byte for byte unless a master drop or Edit Master command targets them.                  |
| `visio/theme/*`                                                                                                              | Kept byte for byte unless a theme edit targets them.                                          |
| `visio/media/*` and `visio/embeddings/*`                                                                                     | Kept byte for byte unless a picture or embedded-object edit replaces or removes them.         |
| `visio/data/*` (data recordsets and links)                                                                                   | Kept byte for byte unless a data refresh, link or unlink edit targets them.                   |
| Saved print settings (`PageSheet` print cells, printer metadata)                                                             | Kept intact on page and shape edits.                                                          |
| Unknown parts and relationships of any type                                                                                  | Anything in the package that the editor has no reader for stays byte-identical.               |
| Inside edited page XML: unknown elements, extension attributes, XML comments, processing instructions and untouched formulas | Kept semantically across XML serialization on the edited part.                                |

## Modeled and editable

The full inventory of supported capabilities, evidence and known limits is kept in the
[capability ledger](/parity) and the [viewer API](/api). In summary, the stable editing surface
covers:

- **Plain-text editing and scoped Find & Replace** (`replace-plain-text`, `replace-text-ranges`):
  multiline text, intentional trailing newlines, UTF-16 characters and character-range preservation
  on admitted local shapes and supported master instances, respecting `LockTextEdit` and refusing
  affected unmodeled formula dependencies.
- **Formatting and arrangement** (`format-text`, `format-shape`, `reorder-shape`): fonts, sizes,
  bold, italic, underline, strikethrough, colour, theme colours, bullets, indents, tab stops,
  alignment, solid/pattern fills, line patterns 0-23, fill patterns 0-24, transparency, arrowheads,
  corner rounding, stacking order, Align and Distribute.
- **Geometry, groups, connectors and containers**: creating rectangles, ellipses, lines, paths and
  text boxes; moving, anchored resizing, rotating, flipping, line endpoints, safe deletion (with
  Visio-matching formula freezing), grouping/ungrouping, connector routing and walking glue,
  containers, callouts, ordered lists, swimlanes, org charts and Data Visualizer diagrams.
- **Duplication and shape clipboard** (`duplicate-shapes`, `captureVisioClipboard`,
  `serializeVisioClipboard`, `deserializeVisioClipboard`, `paste-shapes`): bounded `text/plain`
  wire format `OOXML-VISIO-SHAPES/1` for admitted local shapes and supported master instances with
  matching document resources and page context, verified in Microsoft Visio 16.0 across repeated,
  scaled-page and cross-document pastes.
- **Pages, layers, Shape Data, hyperlinks, comments, themes, validation and ShapeSheet edits**:
  inserting, renaming, reordering and deleting pages; page size, scale and setup; layer assignment
  and properties; Shape Data, hyperlinks, screen tips, alt text, comments, Shape Name, Protection,
  Protect Document, Check Diagram validation rules and admitted ShapeSheet cell edits.

When `GUARD` protects a pin's direct `SETATREF` formula or the constant User value
it names, a diagonal move can still change the free coordinate of an ordinary shape.
The protected pin and its target keep their values and formulas.
See [moving on one axis](./parity.md#moving-on-one-axis-with-a-guarded-redirect).

## Refused with a diagnostic

`editVsdx` rejects an edit and leaves the source bytes untouched when:

- the edit would overwrite a target protected by an effective `Lock*` cell or `GUARD(...)` formula.
- a ShapeSheet formula affected by the edit cannot be proven or recalculated by the bounded
  evaluator (the editor refuses rather than leaving a stale cache);
- a clipboard payload has mismatched font/style/theme definitions, mismatched page settings or
  drawing scale, relationship-bearing fragments, or invalid/oversized XML;
- a package is malformed, unsafe or exceeds configured limits (`VisioPackageError`, ten-second
  cooperative deadline and `maxXmlHeapBytes` memory budget; large drawings also report an
  `edit-size-limit` diagnostic at load).

## Known limits of the guarantee

- **Legacy binary `.vsd` and XML `.vdx` files** open as read-only previews only; they are not
  edited or saved back to `.vsd`/`.vdx`.
- **No general ShapeSheet recalculation**: only the bounded dependencies of admitted edits are
  recomputed. Complex or unsupported formulas refuse edits that reach them rather than guessing.
- **Visual layout is not preserved information**: browser text measurement and SVG rendering are
  approximate and do not claim pixel-for-pixel Microsoft Visio equivalence.
- Content in a part the editor has no reader for is kept byte for byte, not validated. A damaged
  part stays damaged.
