# Office parity checklist

The single list of what is still missing for 1:1 parity with Microsoft Word, Excel, PowerPoint
and Visio. It was built on 2026-10-30 from a code review of `main` at `26453c645` (reading and
searching the source, not running it) and replaces no evidence: the per-product trackers below
keep the detail, the native measurements and the history of what landed.

**No product has reached Office parity.** Each product works within the scope its tracker
describes; every line here is a known gap in that scope. What is finished is in
[parity-done.md](parity-done.md), with its limits and the tests or native evidence behind it.

## How to use this list

- One line per gap, under its product and area. Severity: **P0** breaks or loses data in common
  files or blocks a core workflow, **P1** a common feature is missing, **P2** niche.
- The path after each item is where to start; it is the evidence the gap was found from.
- This file holds open items only. In the commit that closes one, move it to the same section of
  [parity-done.md](parity-done.md), tick it there and link the test or native evidence. When only
  part of it is done, move that part and leave the rest here.
- New gaps go here first, then into the product tracker's detail if they need it.
- Report gaps honestly in the product too: the Excel Feature Status dialog
  (`src/ui/src/xlsx/dialogs/help-dialogs.ts`), load warnings (`src/core/docx/parse-warnings.ts`,
  `data.warnings` in PowerPoint) and disabled ribbon commands with a reason.

Product trackers: [Excel](../xlsx/dev/parity-status.md), Word ([roadmap](../docx/parity-roadmap.md)), PowerPoint
([limitations](../pptx/guide/limitations.md),
[ribbon parity](../pptx/guide/ribbon-parity.md) and
[other tabs](../pptx/guide/ribbon-parity-other-tabs.md),
[OpenXML conformance](../pptx/architecture/openxml-conformance.md)), and Visio
([ledger](../visio/parity.md)).
Teams has its own list in [teams-parity.md](../teams/dev/parity.md).

## Shared layer and every product

| Capability    | Word                            | Excel                           | PowerPoint                      | Visio                           |
| ------------- | ------------------------------- | ------------------------------- | ------------------------------- | ------------------------------- |
| Chart render  | 2-D and 3-D                     | 2-D and 3-D                     | yes, own renderer with 3-D      | 2-D and 3-D, embedded           |
| Chart editing | yes                             | yes                             | yes                             | partial                         |
| ChartEx       | partial                         | partial                         | partial                         | partial                         |
| SmartArt      | render, edit                    | render, edit                    | render, edit                    | no (by design)                  |
| Equations     | yes                             | no                              | yes                             | no                              |
| Proofing      | AutoCorrect, browser spellcheck | AutoCorrect, browser spellcheck | AutoCorrect, browser spellcheck | AutoCorrect, browser spellcheck |

- [ ] **P1** 3-D chart detail in the core painter: floor and wall formatting (`chart-3d-walls.ts`),
      bar `c:shape` (`cylinder`, `cone`, `coneToMax`, `pyramid`, `pyramidToMax`;
      `chart-3d-shapes.ts`), `pie3D` series/point explosion (`chart-3d-pie.ts`), `surface3D`
      wireframe and 2-D `surfaceChart` contour (`chart-3d-surface.ts`), and projected 3-D data
      labels (`chart-3d-labels.ts`; `chart-3d-detail.test.ts`) are implemented. Still open:
      pixel-level measurement against Office renders.

- [ ] **P1** Region maps: Word, Excel and PowerPoint insert them (`cx:geography` with culture,
      projection and area, no provider cache) and the shared painter draws them over bundled,
      approximate country outlines with a translated notice. A new map has no `cx:geoCache`, and
      Office 16 draws it empty until Office itself adds map data through its online service; this
      code never fetches geodata. A region is found by its code, its English name or its name in the
      chart's own culture (`region-map/alias.test.ts`); 22 countries have an
      outline, other places are listed under the map (up to five, then their number), and so is a
      row that a later one for the same country replaces. Exact shapes need a cache Office wrote.

- [ ] **P1** PivotChart edits still require unique series indices, supported worksheet
      PivotTables and supported 2-D combinations. A combination whose file caches no points, levels
      or captions refreshes from the report, its captionless series paired in index order
      (`pivot-chart-combo.test.ts`). Series that share a caption now match
      in index order. The category levels of ordinary charts and PivotCharts are drawn as rows or
      columns of labels ([done](parity-done.md)), but their placement was not compared with Office:
      the exact spacing, the order of the levels in a data table's header, which levels Office
      leaves out of a small chart, vertical label orientation, the separators Office draws between
      parents, and a date axis forced onto several levels remain open. 3-D and radar charts still
      join the levels into one label. In the PowerPoint editor a data table and horizontal bars
      show the innermost level only, a date axis reserves no room for the parent rows, and a small
      chart drops none of them (`src/ui/src/pptx/render/chart-category-labels.ts`). A parent that
      the file ends with an explicitly empty label runs on in our PowerPoint editor, while our Excel
      and Word stop it there. In the PowerPoint editor, removing a category of a ChartEx chart (sunburst, treemap,
      waterfall) leaves the fill of its points and the subtotals at their old positions. The data of
      such a chart cannot be edited when its workbook is linked or missing (the data sheet says so).
      A deck still cannot be saved, until the edit is undone, after an edit of the data of such a
      chart whose embedded workbook holds other values than the chart shows, or after a change of its
      title or look when its part has elements that we do not read. The
      worksheet does not reproduce combinations with horizontal bars, radar, pie or doughnut plots
      faithfully: Office's placement of those plots needs a measurement
      (`src/core/xlsx/pivot/chart-binding.ts`, `src/core/chart/render/summary-from-space.ts`).

- [ ] **P1** Legacy OLE equation previews and authoring equations in Visio (Visio previews and keeps equations
      embedded from Word; desktop Visio 16 disables its own equation command).

- [ ] **P1** SmartArt layouts the preview marks approximate (`src/core/diagram/layout-preview.ts`;
      an edited diagram's regenerated cache binds to Office's presentation points but its placement
      is the engine's, within 1% of Office in 27 of 52 admitted gallery diagrams), connectors (the
      previews and saved caches of all three products route the straight and bent ones whose layout
      definition gives both connection points and no arrowhead or padding,
      `engine/connector-lines.test.ts`; curves, arrowheads, bends that meet a corner, automatic and
      radial points, which the definition leaves to the application, moved shapes, and in PowerPoint
      the layouts its older interpreter lays out are still left out; Office-made hierarchies in Word
      and Excel stay uncached because of their layout variables), and 3-D rendering in Word and
      Excel (approximate: a lit SVG bevel, stacked extrusion copies and the Scene styles' camera as
      a per-shape affine projection; no hidden surfaces, material model or contour, and not compared
      against Office's pixels); the built-in catalogue has 176 layouts
      (`diagram/builtin/catalog.ts`), not yet checked against Office's gallery.

- [ ] **P3** SmartArt saved by the PowerPoint editor: for layouts the editor draws with a simpler
      arrangement (among them Basic Process, Continuous, Radial and Text Cycle, Gear, Half Circle
      and Name and Title Organization Chart, Labeled and Table Hierarchy) and for some edits of
      Circle Accent Timeline, the saved drawing has fewer shapes than the layout. PowerPoint then
      does not use it and lays the diagram out itself, with the right shapes, order and text. The
      same happens to a Titled Matrix after Add Shape Above or Below, for a cause not found.
      `presStyleCnt` and `presStyleIdx` are not recounted after a node is added or deleted, with no
      effect seen in PowerPoint (`diagram/write/shape-presentation.ts`,
      `diagram/write/presentation-tree.ts`, `diagram/write/remove-points.ts`).
- [ ] **P3** SmartArt laid out by the editor differs from PowerPoint's own layout by more than 10 pt
      for Stacked List, Picture Strips, Circle Accent Timeline, Horizontal Hierarchy, Pyramid List
      and a Basic Cycle of two shapes.
- [ ] **P3** A SmartArt diagram on a slide layout or master is kept but cannot be edited: its data
      is not read.

- [ ] **P1** Inline spelling uses the browser, unless a host's proofing service marks the text (Word
      and PowerPoint, `customization.proofing` with `asYouType`). Review > Spelling, Thesaurus and Translate in Word,
      Excel, PowerPoint and Visio use a host's proofing providers (`customization.proofing`), with
      Custom Dictionary where the provider keeps one; without a provider Thesaurus and Translate are
      disabled with the reason. Word's Options > Proofing reads and writes the document's Hide
      spelling errors and Hide grammar errors (`w:hideSpellingErrors`, `w:hideGrammaticalErrors`),
      and its Spelling leaves out runs marked Do not check (`w:noProof`). The shared dialogs are
      covered by `src/ui/src/proofing/proofing.test.ts` and Visio's commands by
      `src/ui/src/visio/viewer-thesaurus.test.ts`. Open: a built-in grammar engine and
      dictionaries of our own (none ship, by choice); marking a provider's findings in Visio's text
      editor (a `textarea`, which cannot show them) and in PowerPoint's table cells, notes and text
      that is not being edited; PowerPoint's Ignore UPPERCASE, Ignore Internet addresses and Flag
      repeated words options, which do not change the marks yet. Excel marks nothing while typing,
      as in Excel.

- [ ] **P2** E-mail to PDF (`ooxml-core/email`, [e-mail import](../shared/email.md)) lays HTML bodies
      out with tables (`colspan` and `rowspan`), boxes, backgrounds, `cid:` / `data:` background
      pictures, solid, dashed, dotted and double borders, simple left and right floats, flex
      rows, grids and simple `<style>` rules (#702; 2026-12-17 evidence:
      `email/pdf-layout-css.test.ts`, `email/pdf-layout-float.test.ts`), with right-to-left text and
      joined Arabic letters (#1141), inline `<svg>` drawings (#1143; `<use>` of an element of the
      same drawing, with bounded depth and copies, a symbol scaled to its view box) and `<noscript>`
      content (#1142; 2026-12-18 evidence: `email/pdf-layout-rtl.test.ts`, `email/pdf-svg.test.ts`).
      Still open: Arabic mark positioning, SVG filters, text wrapping inside a
      decorated box beside a float (the box is narrowed whole) and pictures other than PNG, JPEG,
      GIF, supported BMP and TIFF, EMF and WMF (web pictures are never fetched). TIFF pages after
      the first and BMP and TIFF inside SVG are skipped. An ordinary RTF `.msg` body keeps its paragraph and
      character formatting, PNG, JPEG, supported Windows bitmaps, EMF and WMF pictures and its tables with cell borders and
      merged cells (evidence: `email/rtf-body.test.ts`, `email/rtf-picture.test.ts`,
      `email/email-metafiles.test.ts`); RLE-compressed bitmaps and Macintosh pictures stay open. Invitations and
      Outlook items print When, Where, Repeats (common rules in words, any other as written and
      marked), Organizer and Attendees with role and answer (`email/calendar.test.ts`,
      `email/msg-calendar.test.ts`); a series' changed, added and
      cancelled dates (the first 30) and an invitation's further events (the first 20) are listed,
      the rest
      is counted.
      Signed S/MIME content is read without checking the signature, and encrypted content and OLE
      objects are named on the page, not interpreted (`email/smime.test.ts`). `appendAttachments`
      adds attached PDF, Word, Excel, PowerPoint, picture and message pages within limits
      (`email/append-files.test.ts`, `email/office-size.test.ts`, `email/office-weight.test.ts`,
      `pdf/merge.test.ts`); other kinds,
      Office files that hold too much (more than 60,000 Word paragraphs and cells, for example), and PDF files in a PDF/A
      export, are named and left out, and the joined file has no PDF/A validator evidence yet.

- [ ] **P1** VBA Macros dialog (`<office-ui-vba-macros-dialog>`): Excel, Word and Visio open
      it from View > Macros and Alt+F8. PowerPoint exposes the same commands in the suite and
      each standalone binding. Macro Options writes procedure descriptions and Excel keyboard
      shortcuts. Step Into opens the editor after consent. Native reopen remains open
      (`src/ui/src/vba/session/`).

- [ ] **P1** VBA editor (`<office-ui-vba-editor>`: Project Explorer, highlighted code pane with
      line numbers, Object and Procedure boxes, squiggles and error list, Find and Replace, insert,
      remove and rename modules, undo and redo, Run Sub and Reset, Immediate window with an input
      line the host evaluates, resizable panes), the macro trust bar and
      VBA `MsgBox` and `InputBox`: available through the VBA document session when a project
      has been enabled. Saving a standard module rename also updates supported local
      `Module.Procedure` callbacks in both custom ribbon schemas. Word also updates local
      macro names in supplemental data, keyboard shortcuts, legacy form bindings and
      literal MACROBUTTON targets across instruction runs. Native callback checks,
      binary toolbar commands, tracked and dynamically constructed field instructions,
      references in VBA source and UserForm
      design remain open (`src/ui/src/vba/`). The project reader exposes the saved
      layout of forms with the ten built-in controls it supports.
      The editors support modal and modeless forms, first-use initialization, Load,
      Hide and Unload with QueryClose. Additional instances, full termination events,
      design editing, nested controls and custom styles remain open.

- [ ] **P1** Running VBA macros: the project model (`ooxml-core/vba`: read, list macros, add,
      rename, remove and edit modules, save; checked in Excel, Word, PowerPoint and Visio) and a
      sandboxed run host (`ooxml-core/vba/run`, `ooxml-ui/vba/host`: the interpreter in a Worker
      inside an opaque-origin frame with no network, limits and cancel) support explicit
      per-document consent from the document, Macros dialog or VBA editor. Excel exposes workbook,
      worksheet and range values with bounded scalar and array edits, relative subranges and
      SpecialCells for blanks, constants, formulas, the last cell and visible areas.
      WorksheetFunction supports 13 aggregates, four lookup and reference functions, four
      conditional counts and sums and 95 more through the formula engine (entry
      `ooxml-core/vba/run/excel`), each compared with the same formula evaluated in Excel, not with
      a `WorksheetFunction` call (the rest, such as Subtotal and the reference-only ones, remain
      open). Excel macros can change the font, text wrapping and the interior (color, pattern,
      pattern color, color index, theme color and tint) of a range and clear formats.
      `Range.Characters(start, length).Font` reads and writes the runs of a text cell (mixed values
      read as Null; start and length clip as in Excel, checked through COM); `Range.Font` reads and
      changes the runs of rich text too (`vba/run/excel/characters.test.ts`). Gradient fills and
      `Characters` on several cells remain open. Worker tests cover named ByRef writes
      and binary strings in dictionary keys, arrays and host calls. Calc supports used-area cursors
      and selection. Calc macros can set cell background, font and wrapping on cells, ranges and
      cursors. ODS preserves automatic and explicit black text colors. Word exposes main-body
      ranges, paragraphs, literal Find and Replace and inline text edits. Word and Writer macros can
      change font name, size, bold and italic on text. Paragraph alignment, spacing, line spacing,
      indents and flow options (keep with next, keep together, page break before, widow control)
      support undo and saving (`ui/src/docx/vba-font.test.ts`). Automatic spacing, spacing before
      and after in lines, reading an indent that a list decides, and the indents of right-to-left
      paragraphs or in characters remain open. Word formats runs and paragraphs in plain table, row
      and partial-cell ranges. End markers alone are unsupported. Word supports typing properties at
      the active insertion point and ignores font changes on detached, collapsed ranges. Writer
      formats word interiors and retains insertion properties at boundaries until the document
      changes. Language-specific word boundaries may differ. Word and Writer navigate existing
      horizontal and vertical merges and edit visible cells. Writer exposes `CellName` and
      `RowSpan`. Word supports `Cell.Merge` and `Cell.Split` in plain tables with undo and
      save/reopen tests. Writer table cursors navigate, select, merge and split a single cell into
      rows or columns. Splitting multiple selected cells, vertical navigation in irregular grids,
      hidden continuation text, nested tables and some partial-range counts remain open. Writer
      supports paragraph navigation, enumeration and literal search and replacement. DOCM and ODT
      browser checks cover file selection, consent, macro edits, undo, redo and reopening a saved
      copy across six Word bindings. Selected plain Basic modules can assign objects to Object,
      Variant and implicit variables without Set. Local Basic record arrays and ten UNO data types
      support typed fields and `CreateUnoStruct`. Selected Basic libraries support calls by
      Library.Module.Procedure. Applications can list OpenDocument Basic modules and preview the
      selected source and procedures before granting consent. PowerPoint exposes slides, title
      placeholders and shape text with literal Find and Replace. Impress supports slide navigation,
      top-level shape selection and text cursors. Both can format selected characters with a font
      name, size, bold, italic and single underline. Ambiguous Impress font values need
      `getPropertyState`. Visio exposes drawing pages, shape text and selected ShapeSheet cells.
      Both have editor-backed writes. Excel binds worksheet modules by unique code name and runs
      worksheet and workbook change, selection and activation handlers before the next VBA
      statement. The editor also sends these events for local cell edits, selection and sheet
      switches after consent. Ctrl+Enter and multi-area clears send one change per affected sheet.
      Workbook events can cancel Save, Save As or File > Close and report save success or failure.
      Members and events still missing, by product. Excel: `Workbooks.Open` and `Add`,
      `Workbook.Save`, `SaveAs` and `Close`, `Protect` and `Unprotect`, `Names.Add`, writing
      comments and hyperlinks, `FormatConditions`, `Validation`, `ListObjects`, `PivotTables`,
      `Shapes`, `ChartObjects`, `PageSetup` and printing, `ActiveWindow`, `Application.Calculation`,
      `Calculate`, `StatusBar`, `InputBox` and `OnTime`, `RemoveDuplicates`, `TextToColumns`,
      `AdvancedFilter`, `Group`, `Subtotal`, reading `Style`, and copying between workbooks. Calc:
      formulas on cells, sheets, rows and columns, number formats, borders, alignment, merging, sort
      and filter, named ranges, charts and the dispatcher. Word: `Documents`, saving, `Sections`,
      headers and footers, `PageSetup`, styles, lists, adding tables, rows and columns, borders and
      shading, underline and colour, `InlineShapes`, `Shapes`, `Fields`, `Comments`, `Revisions`,
      `TablesOfContents`, `Copy` and `Paste`. Writer: text tables, frames, images, fields, styles,
      page styles and the dispatcher. PowerPoint: adding, deleting, moving and duplicating slides
      and shapes, pictures, tables, charts, `Fill`, `Line`, font colour, paragraph format,
      `Selection`, animations, transitions, show control and saving. Impress: pages and shapes,
      position, size, fill and line, animations and show control. Visio: `Drop` and drawing,
      deleting and connecting shapes, `Masters`, pages, `Characters`, `Layers`, `Selection`,
      `CellsSRC` and saving. `Range.Formula` reads a hidden formula on a protected sheet, where
      Excel raises 1004. Runs in Office were compared only for recorded Excel macros; their known
      differences are in the guide ([VBA](../shared/vba.md#recorded-macros-in-excel)).

- [ ] **P2** UserForms with nested frames do not open: `readVbaUserForm` in `ole2` returns no
      design for a form with a container site or a nested storage, so the reader must
      support them there first. Three-state check boxes and toggle
      buttons, multicolumn lists, MultiPage, TabStrip and Image controls, control events with
      arguments (KeyDown, BeforeUpdate, DblClick) and a designer also remain open. The order
      of option and spin button events, and how `MaxLength` counts a line break in a multi-line
      text box, are not compared with Office.

- [ ] **P2** Calling `UserForm_Initialize` from code through a variable that holds the form, through
      `CallByName` or from the Immediate window does not run the handler again on a loaded form
      (`src/core/vba/worker/form-initialize.ts`). That part waits for `vba-interpreter`: it finds a
      form's procedures by the form's name only, and `UserForms.procedure` should run the handler
      when the call names it and the form is loaded, instead of returning at once
      ([UserForms](../shared/vba.md#userforms)).

- [ ] **P2** UserForm list boxes and drop-down lists follow `MatchEntry` when a letter is typed, in
      every selection mode, which was not compared with Office (`src/ui/src/vba/user-form.test.ts`).
      Combo boxes with a text field keep the browser's suggestions whatever `MatchEntry` says, a
      design set to `fmMatchEntryNone` is read as `fmMatchEntryFirstLetter` (the file leaves the
      default out and `ole2` fills in the wrong one), and an opened drop-down was not tried in each browser ([form
      controls](../shared/vba.md#form-controls)).

- [ ] **P2** Hosts can load selected VBA-compatible Basic modules across local libraries
      from ODS, ODT or ODP and run Calc, Writer and Impress operations. ODS export can copy selected
      plaintext modules. Spreadsheet Save As offers a fresh selection for each ODS copy
      and keeps the original open. Ordinary saves omit scripts.
      The spreadsheet, text and presentation editors support explicit module
      selection, read-only source previews and separate consent for each selection. ODP import
      covers simple text frames and empty title, subtitle and outline placeholders.
      Wider Basic and UNO support, additional ODP drawings and
      dialog and event preservation remain open.

- [ ] **P2** VBA `Declare` (DLL calls), `Shell`, file and registry statements (`Open`, `Kill`,
      `SaveSetting`), `CreateObject` of COM classes other than `Scripting.Dictionary` and
      `VBScript.RegExp`, and the network are refused in the sandbox (errors 445 and 429) by
      design; macros that depend on them do not run.

- [ ] **P2** VBA document modules cannot be added, renamed or removed (they follow their sheet or
      document). Immediate uses live state for direct public standard-module calls with literal
      arguments and selected scalar reads and writes. While a macro is paused, compound and
      multi-line `?` and `Debug.Print` input reads copies of the selected frame's scalars;
      assignments and calls are refused there. Other compound expressions and multi-line
      input still use a fresh program. `WithEvents` on product objects is not wired, and locked
      projects are never unlocked (their macros still run).

### Accessibility options

- [ ] **P2** File > Options > Accessibility: automatic Alt Text needs a picture description service
      and is not offered. PowerPoint's Accessibility pane does not offer fixes, and its contrast check
      says nothing about text over a picture, a gradient or the edge of a shape. Chart element names on hover, the default font size of new workbooks and Word's
      reading settings are not on the page. Not compared with Office's own pages.

### Screen capture and slide creation

- [ ] Desktop window thumbnails, selecting an area directly on the desktop, reliable pointer control
      on every browser surface, a recording dock that follows other apps, and in-place Photo Album
      editing are open. Reuse Slides brings slides of any size and conformance class, with their own
      masters or (Keep Source Formatting off) with the deck's layouts, matched by name, then type. A
      slide of another size is scaled by one factor and centred, the Ensure Fit rule of Design >
      Slide Size. PowerPoint's own placement and its mapping of placeholders were not compared;
      lines with a width from the theme and chart text without a size keep theirs, and animation
      formulas and guides are not converted. In a shared session, table styles and fonts that came
      with reused slides stay in the copy of the person who imported them. Paste between decks
      always keeps the source formatting.

### Insert Icons

- [ ] **P1** The Microsoft 365 stock catalog, theme gradients and additional graphics-specific
      formatting remain open.

### Symbol-font fallback (#290)

- [ ] Exact symbol-font outlines, legacy symbols without a portable character, arbitrary
      installed-font browsing and a bundled font for supplementary-plane characters remain
      open. PowerPoint avoids expanding runs to two UTF-16 units when rendering stored text to
      keep editing offsets valid.

## Excel

- [ ] **P2** Extend Calc PDF coverage beyond the current corpus for pivot refresh, cross-tab
      layouts, worksheet styling, drawings and charts.

- [ ] **P2** Headless worksheet PDF output still places wrapped and multi-line cells up to 4 pt from
      Excel's baselines and leaves out some drawing effects. Icon sets, sparklines and in-cell
      pictures inside the printed range print where the grid shows them (a sparkline beyond it is
      reported as left out). Picture outlines (dashed, compound, see-through), preset shapes, outer
      shadows and glow print as the grid places them, and brightness, contrast, grey scale, black
      and white, duotone, Set Transparent Color and transparency of raster pictures print in the
      pixels, also inside groups (`src/core/xlsx/pdf-export/cell-decoration.test.ts`,
      `paint-picture.test.ts`), none of them measured against Excel's PDF. Still reported as left
      out: soft edges, reflections, inner shadows, scaled or skewed shadows and 3-D of pictures, the
      shadow or glow of a picture that can be seen through or is an SVG, adjustments of SVG
      pictures, and charts inside a turned or flipped group. The Calc print profile omits header and
      footer pictures. Excel printer-dependent pagination across additional printer settings,
      right-to-left sheets in the Calc profile (the Excel profile prints them from the right edge),
      and remaining visual differences with Excel and Calc still need parity work.

- [ ] **P3** Right-to-left sheets and text in Excel, what is left: Print Preview, browser print and
      Page Layout view cut long text off at its cell instead of letting it run over empty ones; the
      formula bar does not follow the text direction of the cell; a single distributed word is not
      centred. Not known, because Excel's PDF does not show it: the sides of the formula suggestion
      list, the Page Layout ruler and the filter buttons, and which way the cell editor grows when a
      direction is set. When Excel exports a whole workbook it swaps the left and right header and
      footer sections on sheets whose direction is not that of the active sheet; this is not copied.

- [ ] **P3** Rows for 96 dpi outside the sizes measured at 96 dpi (every face but the regular
      one) come from a 144 dpi measurement at the same pixel em, which can be a pixel off.
      Known and tracked here after #752.

- [ ] **P3** Still measured with the font's own advances scaled to the pixel em: other families,
      other characters (symbols, the accented letters whose design advance differs from their
      base letter's, such as `ò` to `ö`, `ī` and `ľ`), GDI's synthesized Calibri Light bold,
      printer ems between half points, rich text on the printer, and an edit session's first
      wrapped row before the table has loaded (sessions of workbooks that wrap text load it when
      they open). Pixel ems below 12 are not checked: at 144 dpi they are sizes under 6 pt, where
      Excel's AutoFit does not follow GDI's extents. Known and tracked here after #752.

- [ ] **P3** The 3 px floor and the `2 * ceil(digit / 4)` padding are measured at 144 dpi only.
      Office's "Optimize for compatibility" option leaves Excel at the 144 dpi system DPI; with
      Excel's window on a 96 dpi monitor its AutoFit still measures text at 144 dpi, but takes
      the `4 * mdw` growth from the 96 dpi digit width (7 px for Calibri 11), which is the rule
      as written for 96 dpi. Whether the floor is 3 px or 2 px (3 px scaled) at a true 96 dpi
      display is not pinned: it needs a session that runs at 96 dpi. Known and tracked here
      after #752.

### File format and preservation

- [ ] **P2** Linked pictures (`a:blip r:link` to a web address) are drawn only when the host sets
      `customization.allowExternalContent: true`, with their crop, rotation, flips, outline, frame
      shape and outer shadow (`src/core/xlsx/read/linked-picture.test.ts`,
      `src/ui/src/xlsx/grid/linked-picture.test.ts`). Left out: their other effects (glow, soft
      edges, reflection, compound outlines and 3-D are painted through an SVG image, which cannot
      withhold the referrer), pictures inside a group, and PDF export (it never requests one).
      Excel downloads them on open, the Excel packages do not by default
      ([powerpoint-external-content.md](../shared/external-content.md), observed 2026-11-19).

- [ ] **P1** Excel Binary Workbook import converts supported records into the Excel model.
      Save As can preserve the original `.xlsb` package for supported scalar cell, formatting,
      dimension, merged cell (`xlsx/xlsb/write-merges.test.ts`), pane, view, calculation and existing unsigned VBA edits. The writer checks
      ownership of the parts it patches, including the shared strings and row indexes.
      Native copies can also keep local legacy button assignments and assignment edits on
      DrawingML frames. Separate control property parts and ActiveX edits remain unsupported.
      Ordinary formulas with cached scalar results can be added or changed. Dependency edits
      discard an exclusively owned `calcChain.bin` cache so Excel can rebuild it.
      The writer supports arithmetic, comparisons, selected functions and whole rows
      and columns in aggregates. A cell of a shared formula can take its own formula or value,
      except the first cell, which carries the shared one. New formulas can refer to sheets of a
      workbook the file already links to (`xlsx/xlsb/write-shared-links.test.ts`). Array formulas
      stay refused: [MS-XLSB] accepts both the value and the array operand type and does not say
      which one Excel needs. Table formulas, new links, spans of linked sheets, new shared groups
      (written as ordinary formulas) and broader native checks remain open.
      Converted copies can omit records or use cached values for undecoded formulas.

- [ ] **P1** OpenDocument reads and writes packaged `.ods` and flat `.fods`. Both include supported
      validations, conditional formats, charts, pictures, pivot reports, filters, groups and
      print settings. Rectangles (with rounded corners), ellipses, straight lines and text boxes
      transfer with solid fills, outlines (dashes, and the arrowheads of lines and connectors:
      `xlsx/ods/line-ends.test.ts`) and text (font, size, bold, italic, underline, strikethrough,
      colour, paragraph and vertical alignment, line spacing, points before and after); a sheet password transfers between
      OpenDocument files (`table:protection-key`, SHA-1 or SHA-256; `xlsx/ods/shapes.test.ts`).
      In a shared workbook, an editor released before this password was read does not know it and
      unprotects such a sheet without asking. One that unfreezes panes and freezes as many rows
      and columns from A1 leaves the start of the earlier pane, which then applies again.
      Pictures keep their turn, mirroring and crop (`xlsx/ods/pictures.test.ts`; not opened in
      another application), but not their borders, shapes, effects and colour adjustments.
      Custom shapes, paths, curved connectors, the link between a connector and the shapes it
      joins, groups, character spacing, lists and effects of text in shapes, custom
      ribbon data and VBA do not transfer. ODF 1.3 has no named sheet views and no per-action
      sheet permissions, and its unsalted digest cannot be made from Excel's password hash, so
      those are reported as lost, as are sparklines, comment replies, note formatting, scenarios,
      custom views, sheet backgrounds, editable ranges and data connections. Broader conversion and native comparisons for both
      formats are open ([format coverage](../xlsx/dev/parity-status.md)).

- [ ] **P1** Power Query (M) queries are carried verbatim and never run; query tables and
      connections are listed, their properties edited and refreshed only with data a host provider
      supplies. Edit Links lists, changes the source of, updates (through a host provider or a
      picked file) and breaks external workbook links. Evidence: `xlsx/links/*.test.ts`, Excel
      `ChangeLink` and `BreakLink` measurements and reopen checks, and
      `e2e/xlsx/data-connections.spec.ts` in six bindings. Check Status reads the linked file
      through the host provider or a picked file and names missing sheets, and Open Source shows
      that file read-only (`ooxml-ui/xlsx` `dialogs/inspect-link.ts`). Break Link writes the saved
      values into charts that read the link (`links/chart-links.ts`), and refuses while a table,
      pivot cache or unsupported chart part reads it. A refresh that grows a query table inserts
      cells, whole rows or overwrites, following `growShrinkType` (`edit/query-space.ts`). Open: DDE
      and OLE links are listed only; connection types other than text, OLE DB and web are listed
      read-only; table-based (Power Query) refresh is untested against Excel.

- [ ] **P2** Slicers and timelines in a shared room (`collab/slicer-spec.ts`,
      `collab/table-ids.ts`): the last change wins per slicer, so a move and a new style at the same
      moment keep one of them; the scroll position stays with each user; one on a PivotTable the
      room cannot carry stays on its own device, and in a room with an earlier release that
      release's users do not see these changes. A timeline stays as it is, and a save may leave it
      out, when its reports filter different ranges. A report that gets another source is
      disconnected from those that also filter other reports. While a co-author's refresh has
      reached only one of two reports, a save writes them as two caches, and a slicer or timeline on
      both is saved with the first one only. A room carries at most 1,024 of them. In a room of an
      earlier release, the first person with slicers decides which ones the room has: a colleague
      who joins later with others loses those. Of two tables that two people add at the same moment
      under one name, a formula that already names the later one reads the first, and a PivotTable
      made of one of two such tables with the same columns takes the first of them.

- [ ] **P1** PivotTables that stay read-only and preserved (`pivot/admission.ts`, `pivot/read.ts`):
      sources outside the workbook (external connections, OLAP and the Data Model); a calculated
      item in a report with a grouped field (Excel does not open such a file, so the command is
      off), on a date field or on the report filter field itself; a calculated field beside a date
      group, and a number field that is grouped and a value at once; giving one field both a
      timeline and a Date Filter (a file that has both loads as editable when its saved cells are
      the dates that pass both, `pivot/date-report-filter.test.ts`, and stays out of a shared room,
      where it cannot be changed, because older releases cannot save it); label filters on date
      group fields (Excel refuses them through `PivotFilters.Add2`, so they are unmeasured); and a
      change to calculated fields or groups that would split a cache whose reports on both sides
      have slicers; and a report that names conditional format rules of the `x14` extension, or
      formats by position (`pivot/areas-read.ts`). Editable and compared with reports Excel 16 made
      (`pivot/options.test.ts`): formats, conditional formats and texts for errors and empty cells
      (after a field moves to another axis the moved items do not show the report's cell styles), a
      date field as the report filter, a timeline beside a Date Filter on another field, one
      timeline on several PivotTables, a calculated field over a number-grouped field, and
      calculated items beside calculated fields, a report filter or filters of other fields, on
      several fields and with formulas for single cells. A report loads as editable only when every
      computed cell equals the one Excel saved. As Microsoft documents, the summary function cannot
      be changed while there are calculated items, so only Sum value fields can be added. Copying a
      sheet gives a slicer shared by several of its PivotTables a cache of its own over the copies
      (`xlsx/edit/sheet-copy-objects.test.ts`). Reports whose ranges overlap stay refused because
      Excel 16 never saves one (it refuses to create or grow a report over another).

- [ ] **P2** The Sheet Views dialog can switch, create, rename, update and delete supported views,
      also while the workbook is shared: the list of views is shared, the view shown is each user's
      own, and collaborators only receive the Default state (`xlsx/edit/default-views.ts`,
      `collab/share-views.test.ts`). Colour filters (with the format MS-XLSX 2.6.209 stores in the
      view) and icon filters on the sheet's AutoFilter are applied and saved, and so are date,
      custom, top 10, dynamic, colour and icon filters on tables (held by the view, never by the
      table part) and sorts by cell colour, font colour and icon (with the format MS-XLSX 2.6.213
      stores in the level; `edit/named-view-filters.test.ts`). In a sorted view, selections shown to
      and from collaborators are mapped to the sorted rows (`collab/view-rows.test.ts`; at most
      1,000 rows and 32 pieces of a selection). An editor released before colour and icon sorts
      leaves such a shared view alone. Still preserved without being applied: sorts by stroke (the
      order Excel uses for it is not published and was not measured) and sorts of rich values. Two
      sort levels on one column and filters by the Excel 2010 icon sets (3 stars, 3 triangles, 5
      boxes, as `x14:iconFilter`, MS-XLSX 2.2.4.12) are applied and saved; Excel opens and lists the
      views, but which rows it then shows is unmeasured, since a view cannot be activated
      unattended, and what is written holds no fallback for Excel 2007. Outside a view, an icon
      filter on a table is saved as a list of values. A view that filters by such a set stays
      unapplied when no icon rule the editor draws shows it (icons of the user's own choice and a
      PivotTable's icon rules count). ActiveX controls never run and their properties and events are
      not read.

- [ ] **P2** Icon rules (`conditional-extensions.ts`): the `x14` icon rules of a PivotTable
      (`@pivot`) stay as read: the report names each by its priority, so they are not listed or
      edited, and other people in a room do not see them. A copy of a PivotTable rule, or one given
      another area, is a rule of the sheet. An earlier release in the room does not move an `x14`
      rule that stays as read when the rules around it change. Two rules added to a sheet at once
      have one priority until the rules are edited again (Excel opens such a file and numbers them
      in file order), and a new rule cannot be undone once a co-author added another one after it.
      Open: a rule of the older sets that is in the extension without a threshold on another sheet,
      or with content the model does not hold, stays as read too (drawn where it can be, not listed
      or edited); an `.xlsb` file's rules of a PivotTable are not read; an earlier release in a room
      shows the icons of the plain set and would save those. In a room that an older release
      started, the list of rules has none of the `x14` rules with icons or a formula, and it
      replaces the one of a newcomer. A rule with a threshold on another sheet goes around that: an
      earlier release in the room keeps the copy of its own file and does not see it edited, deleted
      or added, nor the other rules of the same format; when somebody there inserts rows or renames
      a sheet, the shared rule of the others does not follow. A plain rule that is given such a
      threshold goes from the sheet of an earlier release, and does not come back there when the
      threshold is taken out again, other than by Undo. One that such a release adds itself is saved
      by it as a plain rule; everybody sees that one, but when this release starts a room
      from a file with it, an earlier release that joins does not see it, and loses the rule from a
      file of its own that has it. A plain icon rule of a
      PivotTable stays plain when it is given a threshold on another sheet, since its report finds
      it only there. In a room that an older release started and where somebody has added such a
      rule since, a newcomer gets the rules of the room for those of their own file, as with every
      other list (an empty list leaves them their own). When somebody renames or moves a sheet while
      another person edits or renumbers a conditional format that names it, before either sees the
      other's change, one of the two writes wins for the whole rule, which can then keep the old
      name. An `.ods` file leaves out an icon rule whose threshold
      of the type Number, Percent or Percentile is a formula, with a notice. Rules with a threshold
      on another sheet that were written here have not been opened in Excel.
- [ ] **P2** Insert cells and delete cells (a band). Allow Edit Ranges can split when crossed and
      now saves pieces in Excel 16.0's measured order (`xlsx/edit/shift-protected-ranges.test.ts`).
      Ignored errors move with their existing cells, leaving inserted cells unflagged, including
      whole-row and whole-column edits (measured in Excel 16,
      `xlsx/edit/shift-ignored-errors.test.ts`). The auto-filter, whose live range and saved range
      disagree after a band shift in Excel 16, keeps the saved-markup rule; Excel 16's worksheet
      AutoFilter restrictions are covered for vertical shifts that would split the filter header and
      for partial-cell inserts anywhere on a sheet with active criteria. Delete Cells shifted left
      preserves active criteria and hidden rows, removes the filter if its full header is deleted,
      and moves an arrows-only filter only when all its cells move together (measured). A right
      shift starting at or before the first arrows-only filter column is refused if it moves only
      some filter rows, and moves the filter when all filter rows move together (measured). Some
      table filter shifts still differ. Excel 16 allows horizontal cell shifts entirely left of a
      table when the selection includes all table rows, including with active filters. A column
      inserted into a table by Insert cells continues the header to its left as Excel does (the
      recorded `hB3` case passes, `xlsx/edit/structural-shifts.test.ts`); deleting every data row of
      a table keeps a one-row table, as in Excel (the recorded `delete-rows-2-to-9` table case
      passes). With active criteria in the filter of the sheet or of a table, Shift Up and deleting
      whole rows delete the visible rows of the selection whole, as in Excel, and Shift Up asks
      first (`edit/filter-shift-up-excel.test.ts`, `edit/filter-shift-up-objects.test.ts`). Still
      different: more than 128 separate groups of visible rows are refused, and so are a whole array
      formula with a hidden row in it, a table whose hidden row would become its header, and rows
      across the header of a filtered table selected beside it; a merge selected in part stays
      merged. The assistant's and MCP server's `deleteRows` takes every row it is given, hidden ones
      too.

### Calculation

- [ ] **P3** XIRR ends differently from Excel for 13 of 1,412 recorded searches, listed in
      `xirr-excel.test.ts`: some losses searched from a guess of 1 or more (either sign) with
      whole-year flows, a guess equal to a rate that solves the schedule, and one rate near 3E+22.

- [ ] **P2** Engine limits Excel does not have: a formula's work budget makes MMULT of two
      arrays larger than about 1,400 by 1,400, MDETERM larger than about 1,500 by 1,500 and
      MINVERSE larger than about 1,060 by 1,060 `#NUM!` (left: more work would freeze the page,
      and Excel's own limit there was not found; both do only the updates their result needs). A tail-call LAMBDA recursion ends at 4,095 nested calls (`MAX_LAMBDA_DEPTH`),
      where Excel's reaches 5,459 levels (Excel's plain, accumulator and named recursions end at
      the engine's depth: `__fixtures__/excel-lambda-recursion.json`, `lambda-depth.test.ts`);
      a recursion through MAP, REDUCE or another function that calls a LAMBDA still nests on
      the JavaScript stack and can end before that depth (`#NUM!`).
      A slow recalculation after an edit yields to the page between formulas, not inside one: a
      single formula that uses its whole budget, and the ordering of the formulas an edit reaches,
      still hold the page. An edit made meanwhile waits for the rest to be computed when its order
      would show or results are needed: with iterative calculation on, while formulas that could
      spill are left (see `mergeable` in `xlsx/formula/engine-resume.ts`), with data tables, in
      manual mode, and for every command that reads results. How often Excel yields, and what its
      status bar says meanwhile, was not measured.

### Editing and behaviour

- [ ] **P2** User custom lists are kept in the browser's localStorage (session only when it is
      blocked) or in the host's own profile (`customization.customLists`;
      `src/ui/src/xlsx/dialogs/custom-lists.test.ts`), so roaming needs a host.

- [ ] **P2** A saved worksheet AutoFilter can leave rows hidden after Clear when the saved result
      disagrees with the criterion. Excel 16 can initially filter on the error `#NAME?` through COM
      and then treat the saved `?` as a wildcard on Reapply. A literal date can also differ when
      the source machine uses another short date for built-in number format 14. The file has only
      one hidden bit for manual and filtered rows. See `docs/xlsx/dev/parity-status.md`.

- [ ] **P1** ActiveX events and expression assignments do not run. ActiveX controls show their saved
      picture and the reason. The macro runtime can route control events to document modules
      (`src/core/vba/run/control-owners.test.ts`), but no editor reads or declares controls yet. A
      macro in a linked workbook runs after two consents; the linked workbook stays hidden and
      read-only, a second click is needed after Enable Content, and worksheet functions do not take
      its ranges. An assignment that is an expression says so on hover and in View > Assign Macro,
      and is kept on save (`src/core/xlsx/edit/kept-macro.test.ts`). Assign Macro replaces or clears
      it with a local procedure; members of a group, buttons that only the VML drawing has and
      `.xlsb` files are described too. Two saved copies that disagree stay as they are, and a linked
      file is not named for `.xlsb`. A macro on the group itself cannot be saved: the public schema
      gives `xdr:grpSp` (CT_GroupShape) no `macro` attribute (only `sp`, `cxnSp`, `pic` and
      `graphicFrame` have one), so the editor assigns and changes members only; to change an
      individual member's assignment, ungroup it first.

- [ ] **P2** That 3-D is an approximation: a perspective camera is one affine fit without
      convergence, sides are one flat shade without the light rig, contours and back bevels are not
      drawn, a camera on a whole group turns it as one flat face (the depth of its shapes does not
      follow it, and its selection frame stays upright), and PDF export draws no bevel (it says so in
      its notes). None of it has been compared with Excel's own rendering of these shapes.

- [ ] **P2** Printing goes through the browser, so native printer metrics (the printable area and
      minimum margins of a printer driver) are not modelled; out of scope for a web editor.
- [ ] **P2** Shared workbooks: ActiveX controls are not shared, nor are page breaks of custom views
      and theme effects with pictures. An extended chart stays local when its data are not one range
      or name of this workbook, when a fill in it is a picture, or when it holds content this editor
      does not read. Chart styles, map outlines, print settings and extensions of an extended chart
      stay with the person whose file has them. Links and macros of shapes and linked pictures, the
      recolouring of linked pictures, connector attachments, effect graphs, custom SmartArt
      definitions and the formatting of single SmartArt nodes stay with their author. Embedded
      Office files over 16 MiB or without a supported preview stay local, and 3D models likewise. A
      peer reads up to 512 of them totalling 32 MiB per sheet. The camera, lights and rotation of a
      3D model stay with the person whose file has them; the others save the default scene. Form
      controls received from others sit above other drawings in the saved file. Two people who group
      one shape at once leave it in both groups. When the cell a text box is linked to is deleted,
      whoever deleted it keeps the link as `#REF!` and the others get the text without a link; a
      change of a box that is in no group, made at the moment rows are inserted, can win with the
      link from before. Members with an earlier release stretch every control when they insert rows,
      and do not move the links of boxes in groups (`docs/shared/collab.md`).
- [ ] **P2** A text box linked to a cell shows the text saved in the file, not the value the cell has
      now. Shapes and charts set to move but not size with cells, or to do neither, are still
      moved and stretched with the rows and columns of the sheet (form controls are not).
- [ ] **P2** The ranges of a waterfall, funnel or other extended chart inserted here do not follow
      inserted or deleted rows and columns or a renamed sheet (`edit/shift-formulas.ts` rewrites
      classic charts only). Charts of a file that name hidden defined names, as Excel writes them,
      do.
- [ ] **P2** In a shared workbook begun by an earlier version, undoing a sheet deletion
      while another person sets its background can leave the background with one person.
      A formula written by an older editor can follow the wrong tab if its name is reused.
      Tracking a reference by sheet identity does not cover 3D or external references
      (`docs/xlsx/collaboration.md`).

### Ribbon

- [ ] **P2** Shared PivotTables after two people changed one at the same moment: text that somebody
      typed over a cell of the report and that equals what the report shows there is not marked, and
      a later clash can remove it (the room does not say whether a cell was typed or put back by an
      undo of the report, so a mark would also appear after every such undo; telling them apart
      needs a field in each cell, which an earlier release in the room would drop on its next
      write); and with an earlier release in the room, a mixed report that an inserted row moves can
      stay without its mark (`xlsx/collab/pivot-merges.ts`).

- [ ] **P1** Insert still needs stock models, interactive 3D controls, desktop OLE activation and
      link-to-file (a page does not know a file's path, so a host must supply it). The model
      formats left are under PowerPoint's Insert line.

- [ ] **P2** Embedded Office files in Excel are copied, cut and pasted within one browser page. A
      workbook in another tab or window cannot take them: the system clipboard gets only a label,
      never the file. A selection that mixes them with other drawings is refused, because pictures,
      shapes and charts have no Copy, Cut or Paste of their own yet (`src/ui/src/xlsx/clipboard.ts`).
      Paste Special cannot paste an EMF or WMF preview as a picture, because the grid does not draw
      such pictures.

- [ ] **P1** Data: Get Data reads text, CSV and workbooks itself. From Web, From Database and From
      Other Sources need a host provider (`customization.dataSources.getData`, which returns a table
      for a new sheet; `xlsx/links/get-data.test.ts`) and are off with the reason without one. A
      provider can name a connection: it and a query table are then saved, and Refresh asks the host
      again after reopening (`xlsx/links/host-query.test.ts`; Excel opens the written parts without
      repair; a refresh by Excel is untested). The editor has no connectors and no query editor.

- [ ] **P2** View > Window, several windows on one workbook (`xlsx/windows/` in `src/ui`,
      `xlsx/ui/window-views.ts`): only the first window is saved and shared, and the view edits of
      the others are no undo steps; rows a co-author inserts do not move the frozen panes of a
      further window, as nothing in the room says so; the further windows a file has are kept
      (`Worksheet.windowViews`) but not opened; a window without the focus shows a sheet in Page
      Layout as the normal grid; the ribbon, formula bar and sheet tabs are there once, for the
      window in use; Custom Views save and show the first window; the windows of another open
      workbook cannot be arranged or compared ("Windows of active workbook" is fixed), and the sizes
      Excel gives tiled and cascaded windows are unmeasured. What Excel does with Arrange All while
      two windows are compared (here they stay compared) is unmeasured. Freeze Panes, Freeze Top Row
      and Freeze First Column freeze the visible cells of a scrolled window, and files frozen that
      way keep their first frozen cell (`FreezePane.start`, `sheetView/@topLeftCell`;
      `xlsx/freeze.test.ts`); with the active cell outside the window or on its first cell, half of
      the window is frozen, as in Excel, and the pane follows inserted and deleted rows
      (`edit/behaviour-excel.test.ts`); what Excel freezes with hidden rows in the window is
      unmeasured. Accessibility rules are not compared with Excel's, and the Convert to Comments
      output was not compared with Excel's own command (not reachable through COM).

## Word

- [ ] **P2** Extend import fidelity for complex fields, RTF annotations and nested tables, floating
      text frames and advanced style and list options. RTF import reads tracked insertions,
      deletions and moves with their authors and dates, bookmarks of the main text, and the borders,
      shading, height, header and keep-together of table rows, nested ones included
      (`docx/load/rtf-revisions.ts`, `rtf-bookmarks.ts`, `rtf-cell.ts`). Still open: tracked
      formatting of tables and sections (`\oldtprops`, `\oldsprops`), the row starts of
      right-to-left tables, tables of more than 256 different cell edges, and a check in Word of a
      cell's left and top margins, which are read the way Word is reported to write them (`\clpadt`
      is the left one).

- [ ] **P2** Match Word's vertical offsets for superscript and subscript glyphs. Native controls
      still differ in their baselines at some authored sizes.

- [ ] **P2** Word PDF export uses the host decoder for remaining uncommon
      BMP and TIFF encodings (such as multi-strip non-baseline OJPEG).
      WMF and EMF fidelity depends on the converter's replay support. EMF
      `EMR_SETLAYOUT`, OpenGL and printer-driver escapes remain outside its GDI replay
      coverage (#523, #524).

- [ ] **P2** Match the remaining resampled RGB values, transparent bitmap encoding decisions and
      grouped picture extents such as the 145-pixel sample height in `WPGbodyPr`.

- [ ] **P2** Match Word's locked canvas bitmap sampling and ink bounds, including connector ends.

- [ ] **P2** Match the remaining subpixel differences in rotated picture clips and in the text next
      to rotated pictures. Cropped and rotated pictures need further native comparisons.

- [ ] **P2** Match the remaining inline bitmap crop matrix dimensions. Native VML width and height
      probes still show a subpixel error at some extents.

- [ ] **P2** Match PDF corner joins where neighboring table borders have different widths.
      `tdf95755` still has small differences where its thick and thin rules meet.

- [ ] **P2** Match Word's PDF advance chunk boundaries for stretched justified text.
      The native `tdf119908_smart_hyphenation` pages still have small glyph-position differences.

- [ ] **P2** Match first-line placement for the remaining centered and bidirectional grouped-text
      variants in the native Word probes.

- [ ] **P2** Match Word's JPEG handling for CMYK and large images and its picture encoding decisions
      for graphics with flat colors or transparency.

- [ ] **P2** Match Word's below-single spacing around inline pictures.

- [ ] **P2** Match display font sizes on square paper where Word uses different printer metrics.

- [ ] **P1** All 96 expanded fixtures must match native Word's page counts, text lines and RGB
      raster pixels at 96 DPI. Run `scripts/docx-corpus/compare.py --require-exact` to enforce it.

- [ ] **P2** Match remaining half-column origins that Word calculates relative to a table edge or
      paragraph indent.

- [ ] **P2** Match PDF dash positions in numeric ranges and for all nonbreaking hyphens.

- [ ] **P2** Resolve indented justified PDF text on the same device grid as its expanded spaces
      and formatting boundaries. `tdf164905` still differs on its justified body lines.

- [ ] **P2** Match the remaining advances in ligature runs and apply contextual substitutions
      that need more than a direct ligature lookup.

- [ ] **P2** Preserve PDF placement boundaries across hidden tracked deletions in the final review
      view. Native probes split otherwise identical text runs where the deleted text was hidden.

- [ ] **P2** Match exact date-axis chart strokes, tick labels and data labels in Word PDFs,
      including `tdf130031`. Hidden date labels also need native plot bounds.

- [ ] **P2** Match exact clustered-column series geometry, outline clipping and legend keys in
      `Chart_BorderLine_Style`.

- [ ] **P2** Match the remaining VML path coordinate precision, wide-stroke bounds, and the
      vertical alignment tie in the A4 freeform probe.

- [ ] **P2** Fonts within equations: normal text (`m:nor`) uses its own `w:rFonts` or the inherited
      paragraph font in the editing view (`omml-mathml-converters.ts`, `equation-schema.ts`), Print
      Layout and PDF export (`docx/layout/equation-text-font.ts`); italic and bold letters of a
      mathematical run stay in the math font whatever font it names, as in Word. Open: Word draws
      the digits and the upright (`m:sty="p"`) letters of such a run in the named font, which is not
      done here.

- [ ] **P2** Match Word's page flow on the corrected A4 paper size in the fractional page
      settings fixtures. Three of the five still differ in page count.

- [ ] **P2** `PAGEREF \p` words for German, French, Portuguese, Russian, Chinese, Japanese and
      Korean display languages are unsourced (their Microsoft articles keep the English "on page #"
      or contradict their own examples, and no localized Word was measured), so they show English.

- [ ] **P2** Match the raster masks of flat 3-D text to Word and render scenes with camera rotation,
      bevel, extrusion or contour.

- [ ] **P2** Match the scatter chart's remaining visual geometry and support editing and ungrouping
      chart members from the Word UI.

- [ ] **P2** Match the remaining chart frame, gridline, bar, and title pixels in `tdf134676`.

- [ ] **P2** The turn of chart titles, axis titles and tick labels is drawn, but not checked against
      native output. Open: tick labels in the Calc and PowerPoint print layouts, PowerPoint 3-D and
      ChartEx axis titles, axis titles and turned text in PowerPoint's PDF/static export, manual
      layout of axis titles in the PowerPoint model, and editing the angle in the Format pane.

- [ ] **P2** Turned table cells (`layout/rotated-table-cell-layout.ts`): a turned cell in a row that
      splits across pages keeps all its text in the row's first part, because where Word puts the
      rest is not measured. Floating-table cases need more native checks.

- [ ] **P2** Match header wrapping, body flow around VML shapes and shape dimensions in
      `shape-anchored-in-follow`.

- [ ] **P2** Match the pie plot geometry, border and label positions in `outside_long_data_label`.

- [ ] **P2** An object taller than the text area: Word leaves nothing else on its page in mode 15
      and puts the text line at the page foot in older modes.
- [ ] **P2** Mode 15: a footnote split between its own spaced paragraphs is 3 to 8 pt off, and notes
      of equal height in two columns balance 1, 2 | 3 in Word.
- [ ] **P3** Mode 15: a floating table beside a wide or two-column section mark; text in an
      unwrapped text box is 5 pt off when its paragraph holds a page break.

- [ ] **P2** Match short-dash left and bottom table borders and their corners in PDF. Native
      controls with intersecting short dashes still differ at some endpoints.

- [ ] **P2** Footnote tables continue at whole-row boundaries. Layout within a split row
      and vertical merges spanning a note continuation need native verification.

- [ ] **P1** Exact text wrapping, borders and cell placement still differ across the 13-page
      floating-table case. Continuations with repeating headers, footnote references, or full-width
      overlap still need native verification.

- [ ] **P2** Match Word's font fallback near page boundaries. The mark and following paragraph
      match native pagination when the export host supplies Word's font; unmatched fallback
      metrics can still move the following paragraph to a different page.

- [ ] **P2** Verify the gaps between disjoint parts of a wrap polygon. Rotated and flipped contours,
      and the room a drawing on its side takes, are measured in Word 16
      (`docx/layout/turned-frame.test.ts`). Remaining geometry and drawing differences in
      `tdf143760_ContourToWrapOff` still change the raster.

- [ ] **P2** Audit Strict-specific values and native validation of edited Strict packages beyond
      the namespace round trip and universal measures.

### File format and preservation

- [ ] **P2** Linked pictures (`a:blip r:link` to a web address) are drawn only when the host sets
      `customization.allowExternalContent: true`, with their size, crop, rotation, flips and place.
      Left out: their outline, frame shape and effects, pictures inside a group, linked pictures of
      older markup (`v:imagedata r:href`), pictures in comments, and the PDF export (it never
      requests one). Picture Format does not change them, and one copied to an editor on another
      page is left out, with a message. Word downloads them on open, the Word packages do not by default
      ([external-content.md](../shared/external-content.md), observed 2026-11-19).

- [ ] **P1** Legacy `.doc` writes back only paragraph text edits: `save()` keeps the binary format
      (unchanged bytes, or text edits to plain paragraphs) and refuses anything else; the editor
      saves `.docx` through `saveDocx()` (the file is renamed on open and the load warnings say so).
      No full `.doc` writer. Not converted: revision marks,
      form-field data, the commented text range of a comment (it is anchored at its mark), drawing
      shapes other than pictures and text boxes (lines, rectangles, groups), embedded OLE data
      (the preview picture is kept), WordArt, line numbering, footnote numbering settings, macros,
      document protection, table-style definitions, hyperlink and field flags, `PICT` and
      Symbol-font character runs.

- [ ] **P2** Fields an update leaves as saved: LINK, DATABASE, FILESIZE, USERADDRESS, INFO,
      USERINITIALS without initials of its own (the editor has no such setting), FILENAME and
      TEMPLATE `\p`, FILENAME of an unnamed document, USERNAME without a review author,
      DOCVARIABLE with unsupported switches and other fields this editor does not compute. An explicit update shows a formula naming a missing bookmark as
      Word's bold `!Undefined Bookmark, NAME`, and a result without a `\#` picture takes the dollar
      sign and digit grouping of the cells it reads (`$1,010.00`; `docx/formula-table.test.ts`,
      Word 16.0.20625). INCLUDETEXT and INCLUDEPICTURE update when the host sets
      `fieldFileSource`; without it they keep their result, and DDE and DDEAUTO are refused by
      design (`docs/docx/dev/field-files.md`, `ui/src/docx/included-files.test.ts`, not compared
      with Word). Open there: pictures, notes, list numbers, missing styles, sections,
      headers and footers of an included file, the XML switches, and file names from a nested field. Still open for formulas: a result with more digits than four takes two decimals
      where Word keeps the operands' scale (`$5.00 / $7.25` is `$0.6897`), a formula naming a bookmark in a header,
      footer or note keeps its saved result, and `SUM(Missing)` (Word: `!Syntax Error`) keeps its
      saved result. Bookmark
      numbers come from the paragraph a bookmark starts in. The load notice names those a document
      holds
      (`docx/field-notice.ts`). MERGEFIELD and the other merge fields update only through
      Mailings, as in Word; a MERGEFIELD in a header or footer of a document without mail merge
      settings shows «Name» in Print Layout and PDF, as Word 16 does (#368); Update Fields skips
      the `\n \r \w \p` switches.

- [ ] **P2** Legacy form fields (FORMTEXT, FORMCHECKBOX, FORMDROPDOWN) are filled, toggled and
      picked. Qualified local entry and exit names follow standard module renames on save. Leaving
      an edited plain text result applies supported number and date pictures and text case.
      Calculate on exit updates plain numeric calculations with unambiguous form references,
      bookmarks inside one paragraph and values in several formats, in the editor and
      `fillFormFields`. Times and dates with times follow their pictures. Entry and exit macros run
      as the user moves between the fields of a form protected for filling in, in the document's
      macro session: only after macros are enabled, and only procedures of the document's project
      (`ui/src/docx/form-field-macros.ts`). They do not run in a shared session, where a co-author
      can still write a macro name that runs later, outside the room, once macros are enabled.
      `ActiveDocument.FormFields` reads and sets the fields of the body from a macro, in a protected
      form and in a disabled field too (`vba/run/word-form-fields.ts`,
      `ui/src/docx/vba-form-fields.ts`). Open: nested fields, rewriting a result in several formats,
      `FormFields.Add`, `FormField.Select` and the other field settings for macros, the fields of
      headers, footers and text boxes, and native checks (whether Word runs these macros outside a
      protected form) (`docx/parse-warnings.ts`).

- [ ] **P2** Check the default DATE padding on a single-digit day and month in Word.
      Current pictures infer it from SAVEDATE. The long date shown by TIME for zh-HK
      and zh-MO also needs a single-digit sample.

- [ ] **P2** Legacy EQ fields draw every documented switch in Print Layout: arrays with their
      alignment and spacing, brackets, displacement, fractions, integrals, sums and products,
      lists, overstrikes with expressions inside them, radicals, shifts and boxes with chosen
      borders, with the bold and italic of each instruction run (`docx/layout/legacy-eq-math.ts`).
      Still open: `\up` and `\do` on several elements of one `\s` and an `\s` without options on one
      element (neither is documented), mixed fonts, sizes and colours in one expression, and a
      comparison with Word's own layout, which includes where it puts a stack of scripts.

- [ ] **P3** Built-in styles other than those captured are not offered until a document defines
      them. Remaining groups include legacy styles and other list families.
      List definitions also need numbering, not just style XML.
      Compare all-style visibility, localization of built-in names, and unsupported formatting
      properties separately from first-use materialization.

- [ ] **P3** Verify other picture bullet image formats and modern drawing markup separately.

- [ ] **P1** Legacy VML pictures now read flips and rotation. Direct inline and floating
      pictures save crop, size, alt text and transform edits into the source VML. Native
      reopen, Crop to Shape, and exact geometry, text and placement of legacy groups and
      text boxes in Print Layout and PDF remain open (#511).

- [ ] **P2** Absolute VML freeforms with guide formulas or arcs keep their placement and source,
      and their geometry is read (`drawingml/vml-path.ts`, `drawingml/vml-guides.ts`); a path with
      an unknown command or an unresolved guide is still left out. Not compared with Word.

- [ ] **P2** Rectangular metafile clips keep the embedded equation in `mathtype` selectable
      in PDF. Font substitution and the placement of the equation and the text that follows it
      still differ from the Word print reference.

- [ ] **P1** VML frame fills can share a shape with a text story, including inside a group. A frame
      fill is cut to its shape's preset or path (`docx/vml-frame-fill.test.ts`). Open: legacy
      WordArt on a bent or slanted path, laid along a line (`fitshape="f"`) or with
      `v-same-letter-heights`, and its gradients and outline in PDF; the letters' height with `trim`
      is an estimate, not the font's; `pattern` fills with a picture. Drawing canvases (`wpc:wpc`,
      with their background and outline) and pictures inside `wpg` groups and canvases are drawn in
      every view and PDF export, the canvas picture matching Word 16's PDF position
      (`docx/picture-look.test.ts`, `docx/pdf-export/pdf-picture-look.test.ts`). A click inside a
      selected group or canvas selects one member, which can be moved, resized, turned, flipped,
      refilled, outlined, retexted (as plain text) or deleted, the writer patching only that
      member's XML (`docx/group-member-edit.test.ts`, `e2e/docx/group-member.spec.ts`); the members
      of a locked canvas or of a turned or flipped group cannot be selected, and a group holding a
      picture still cannot be ungrouped, nor a picture grouped. DrawingML ink (`w14:contentPart`) is
      drawn and edited on the Draw tab (`docx/ink.test.ts`); legacy VML ink (`o:ink`) is drawn read
      only from its shape path (its ISF strokes are not decoded), cannot be edited on the Draw tab,
      and is saved as read, moved or resized through its style when floating
      (`docx/vml-ink.test.ts`).

- [ ] **P1** Support guides containing fields or drawings and upright vertical
      paragraphs. Ordinary `tbRl` and `btLr` table cells already rotate their paragraphs.

- [ ] **P2** Refine Latin widths when a vertical reading uses a substitute for Yu
      Mincho or SimSun. In 834 Word 16 samples the guide widths were within 0.24 pt,
      but a Latin reading could start up to 2.89 pt away from Word's position.

- [ ] **P2** Restrict Editing leftovers: an exception for a person or a group opens only when the
      host says who is editing (`customization.protectionUser`; the editor has no accounts of its
      own), and Word's `none` and `current` groups are not interpreted. The pane divides an exception
      that continues across paragraphs, or a column range (`w:colFirst`), into one for each paragraph
      where it is changed (saving a table
      whose cells changed does the same to a column range, so a
      row added later is outside it; a range whose
      extent cannot be read for certain opens nothing, `docx/permission-extents.test.ts`); text typed
      at the very end of an exception that began
      in another paragraph is outside it in the saved file; exceptions in headers, footers and notes
      are not editable in shared documents; undoing, in a protected document, a formatting change made
      to locked header or note text before the protection started is not refused; the
      automation and MCP tools edit a protected document without asking; formatting protection
      ("Limit formatting to a selection of styles")
      refuses direct character and paragraph formatting and locked styles (`w:locked` on styles and
      latent styles, chosen under Settings in the pane) in the body, headers, footers and notes, and
      disables those commands, but Word's recommended set of styles and "Allow AutoFormat to override" are not offered,
      blocking Quick Style Set switching (`w:styleLockQFSet`) is set and saved for Word but limits nothing
      here (the editor has no style sets to switch),
      table, page and picture formatting and the
      formatting of inserted header and footer designs are not limited, cut or copied text and building
      blocks lose their direct formatting when they go in, a caption is refused while its style is locked,
      and automatic lists stay text; the Word 97 four-byte `w:hash`
      (no `cryptAlgorithmSid`) cannot be verified, so that protection cannot be stopped here.
      Word-written passwords (legacy key text, SHA-1/256/384/512 by sid) are checked against
      fixtures saved by Word 16 (SHA-512 only; the other sids are checked against an independent
      implementation).

- [ ] **P1** ActiveX controls and OLE objects without a supported preview display as placeholders.
      In the main document the placeholder names the kind of embedded file, or the kind of a
      Microsoft Forms control with the caption or text of its property bag
      (`docx/object-labels.ts`). Still open: controls that keep their properties in a binary
      stream (named by kind only), the presentation streams inside an OLE object without a saved
      picture, and activating either in the browser.

- [ ] **P3** In a shared document (a Yjs room), what one person types in a paragraph at the moment
      another drags or cuts that same paragraph is lost: Yjs has no move, so the paragraph is taken
      out and put in again as the mover had it. A paragraph dragged within a table cell can still
      get letters of another when two people do this at once.

- [ ] **P3** A paragraph dropped inside another one with its mark splits it as in Word, but the
      first half keeps its own formatting where Word gives it the dropped mark's, and after part of
      a paragraph is moved with its mark the merged source keeps the first paragraph's formatting.

- [ ] **P2** Lists in a shared document (a Yjs room, `docx/shared-lists/`). Open: in an
      authority-step session definitions are not shared; a picture bullet arrives as its character;
      the changes that joining replaces are not kept, so the notice cannot offer to save a copy of
      them; it is given too when the room has the same change and others besides, or tracked by
      somebody else; the numbers of a list that could not be shared differ in its maker's file from
      those of the others; a paragraph of a list that this editor does not know loses the list for
      its maker too when it is cut and pasted, or dragged between the body and a header, footer or
      note; a definition that replaced another and was deleted stays for those who were there, not
      for those who join later; and Define New Multilevel List stays off while collaborating.

- [ ] **P2** Pictures, embedded objects with a picture and tables in comments show in the Comments
      pane, and the text around them can be edited; a deleted line leaves its paragraph blank, and
      paragraphs cannot be joined (`docx/comment-content.ts`, `docx/comment-paragraphs.ts`,
      `docx/comment-content.test.ts`). Its text can be made bold, italic, underlined or struck
      through and given links while it is written or edited, with undo of its own, and text in
      links can be edited, the links staying (`docx/comment-format.test.ts`, `src/ui/src/comments/format-edit.test.ts`). At most 200
      drawings (charts, SmartArt, shapes) in a file are drawn. All of an edited text is saved, also
      when a co-author's record lacks the place of its paragraphs. A comment with fields, tracked
      changes or content controls shows the same way but stays read only, and one with a text box
      shows its plain text. Still open: pictures inside a drawn shape or group, SmartArt saved
      without a drawing (named unless the SmartArt tools are loaded), and pictures and tables in
      the PDF balloons and authoring them.

- [ ] **P2** `altChunk` content (Word documents, RTF, HTML, web archives and plain text) is shown in
      place, read only: in the body and its table cells in the editor, Print Layout and PDF; in
      headers, footers, notes and text boxes in Print Layout and PDF only. It is saved byte for byte
      (`docx/alt-chunks/`, `docx/imported-content.ts`). Chunks nest three levels deep under one
      budget (64 chunk elements, 8 MiB a part, 64 MiB and 20,000 blocks in all; a part named often
      is read once); what is refused gets a load notice, and nothing is fetched. Pictures or objects
      an RTF or HTML chunk loses, and HTML longer than 200,000 tags and texts, whose end is plain
      text, get one too. `w:matchSrc` keeps the source's styles. A chunk in the body brings its
      footnotes and endnotes, numbered with the document's in Print Layout (the editor numbers those
      of each chunk on their own). `<style>` rules with simple selectors apply to the HTML for
      colour, font, size, weight, italic, underline and alignment; linked and imported sheets are
      never fetched. A web archive's pictures are found by saved location in the archive only. Still
      open: these chunks on the editing surface outside the body, a chunk's comments in the Comments
      pane, its headers and section breaks (what Word keeps of them needs measuring: users report
      that a chunk's headers are lost), other CSS, and a comparison with Word's own placement. Art
      page borders are drawn as plain lines (the PDF export says so in its report), not with their
      art. Embedded fonts are used: the editor registers them as the document's faces, Print Layout
      measures with them (`layout/glyph-fallback.ts`) and the PDF export embeds them
      (`embedded-fonts.ts`).

- [ ] **P2** Verify gradient, texture, picture and pattern page fills against Word's own rendering
      (tile size at the picture's resolution, pattern pixel size when printed, radial gradient
      profiles, picture aspect).

### Editing and behaviour

- [ ] **P1** Mail merge: the headless engine (`ooxml-core/docx/mail-merge`,
      `docs/docx/dev/mail-merge.md`) reads CSV, TSV, `.xlsx` and host-supplied recipients, filters
      and sorts them, evaluates MERGEFIELD, NEXT, NEXTIF, SKIPIF, MERGEREC, MERGESEQ, ASK, FILLIN
      and IF, previews a record, checks for errors and writes one document or one per record;
      desktop Word 16 opens a merged result without repair. Fields that span paragraphs and fields
      in DrawingML text boxes merge (`mail-merge/cross-paragraph.ts`), and local CSV and TSV
      recipients are read in slices up to 100,000 records, 255 fields and 32 MiB (2026-11-27).
      Templates fill headlessly (`listMergeFields`, `mergeFields`): values in every story,
      TableStart/TableEnd regions over table rows or paragraphs, HTML values through an allow-list,
      fields kept or unlinked; results take Word's MERGEFORMAT, CHARFORMAT and default formatting,
      and Word 16 opens the output without repair (#361). HTML `rowspan` and `colspan` round-trip
      together through the DOCX writer and reader, including `rowspan="0"` and optional cell, row
      and row-group end tags (`docx/mail-merge/headless-round-trip.test.ts`). Regions inside
      regions, picture values, PNG and JPEG `data:` pictures in HTML and `lockResults`, which keeps
      results through Word's F9, are covered by `docx/mail-merge/headless-nested.test.ts`. IF
      branches containing complete tables merge as document blocks (#675). Open: fields that end in
      a later cell or whose instruction runs into the table (what Word leaves of the table needs
      measuring), recipient lists beyond the in-memory caps, and locale-specific number and date
      results checked against Word.

- [ ] **P2** Bookmarks in headers, footers, footnotes and endnotes move with their text as body
      bookmarks do (`docx/story-bookmark-anchors.test.ts`,
      `src/ui/src/docx/story-bookmark-anchors.test.ts`); where a paragraph's anchors cannot be
      trusted its markers still move by comparing the text. In Print Layout, going to a bookmark
      outside the body switches to Draft, as Find does. Going to a bookmark in a text box inside a
      text box or a group selects the drawing that holds it. Open: one in a text box of a header or
      note selects the box, and a plain text box, edited by its dialog, takes none. Also open: a cut
      or copied bookmark comes along when all of its text was selected and the target has none of
      that name, also in another tab; it does not from another application or through the ribbon's
      Paste between tabs, and a deleted table-column bookmark whose start is between rows, which
      Word does not write, comes back on save. In a shared document, undoing an edit that itself
      moved a paragraph's bookmarks restores the list they had, without a bookmark that a co-author
      has since added to that paragraph.

- [ ] **P2** Find and Replace search the main document, headers and footers (with their text
      boxes), footnotes and endnotes (with theirs), comments and body text boxes in turn; a match in
      a header, footer or note opens its editor (Print Layout switches to Draft), a comment match
      opens the Comments pane on its thread. Find In limits the search to Main Document, Headers and
      Footers, Comments, Footnotes, Endnotes or Text Boxes (listing the stories the document has),
      the Navigation pane's search box lists every story's matches in Results, a host Find dialog
      can pass a Find In choice, and Replace All across stories is one undo step
      (`docx/find-stories.ts`, `src/ui/src/docx/search-stories.test.ts`,
      `src/ui/src/docx/search-results.test.ts`, `src/ui/src/docx/building-blocks.test.ts`,
      `e2e/docx/search.spec.ts`, 2026-12-17). Select all matches selects every match in the main
      document's text as one selection to format, copy or delete
      (`src/ui/src/docx/match-selection.ts`, `src/ui/src/docx/search.test.ts`). Open:
      the story order is unconfirmed against Word's dialog; Select all matches leaves out the
      matches in headers, footers, notes, comments and text boxes, and what Word copies from several
      matches is not measured; a comment match is marked inside the comment in the pane, while the
      document's selection goes to its thread's anchor; Replace changes only the reviewer's own
      comments that can be edited as text, and none in a collaboration room.

- [ ] **P2** Outline stays honest where it cannot follow Word: a tracked branch move is refused
      (with its reason) when the branch holds tables, pictures, fields or breaks, already carries
      tracked changes, or would leave or land without a following paragraph; in collaboration a
      level change that must define a new heading style is refused, since style catalogs are not
      shared with the room.

- [ ] **P2** Automatic Index and TOA generation still differs from Word in section layout,
      the `\s`, `\d` and `\y` switches and tab stops. Entries and headings take the document's own
      `index 1` to `index 9`, `index heading`, `table of authorities` and `toa heading` styles when
      it has them, INDEX and TOA honour `\b` by whole paragraphs, and INDEX honours `\p`
      (`docx/references/references.test.ts`, from ECMA-376, not compared with Word). The Bibliography gallery still lacks its
      native nested content control.

- [ ] **P1** Review > Combine merges two reviewed copies of a document: both reviewers' tracked
      changes, moves and comments stay under their own names, unmarked differences are marked
      under a chosen name, and the dialog counts the places both copies changed
      (`docx/compare/combine/combine.test.ts`, `e2e/docx/compare-documents.spec.ts`). Its placement
      is not measured against Word's Combine. Review >
      Check Accessibility lists the published Word rules' findings in the body, headers, footers,
      notes and text boxes (alt text, table header rows, control titles, table structure, contrast,
      headings) with go-to and fixes, and Alt Text describes charts and SmartArt and marks an object
      as decorative (`docx/accessibility-check.test.ts`, `src/ui/src/docx/alt-text-dialog.test.ts`,
      `e2e/docx/accessibility-pane.spec.ts`). Open: findings inside a plain, linked or
      WordArt text box, or a text box of a header, footer or note, have no fix, text over pictures,
      gradients and theme-styled shapes is not checked for contrast.
      Combine keeps the other reviewer's paragraph formatting and splits where a moved passage
      began. Tracked character formatting can stay there too when the text differs, spans several
      paragraphs or includes fields, controls, page breaks or objects. When only one copy has a
      column, Combine keeps it in place for plain rectangular tables. Other tables appear twice
      (`docx/compare/combine/combine-moves-columns.test.ts`). Compare's character mode can split
      replacements more finely than Word. For
      `dawn` to `dusk` it shows `awn` and `usk` whereas Word 16.0.20625 marked both whole words,
      while it marked single characters in `colour`/`color`, `harbour`/`harbor` and `grey`/`gray`:
      four pairs do not settle where Word switches.

- [ ] **P1** Paste: a whole Word field keeps its code and markers (`docx/clipboard/word-fields.ts`).
      Fields that run commands or fetch files, form fields, embedded objects, a field with another
      in its code, and a field the selection cuts still paste as their result. Merge Formatting
      follows Microsoft's published rule: emphasis on a part of the text stays and the text takes
      the direct formatting and character style before the caret; it has not been compared with
      Word's own output. Header, footer and note editors import styles and pictures; the notes of
      Word's own HTML stay text there, and those of text copied in this editor are left out, as in
      Word. Text copied in this editor does not bring a section break or a table style, its lists
      never join one of the target, and a control loses its data binding. In a shared document a
      missing style is not added. Between tabs the browser can hide the editor's custom format
      from Paste after Ctrl+C (observed in Chromium 161), leaving note numbers as text. Use
      Ctrl+V for that copy. Paste Special adds a copied PNG or SVG picture. Local picture
      references without clipboard bytes cannot be recovered. Browsers may also withhold
      OLE objects, metafiles and Paste Link.

- [ ] **P2** A shape, group, text box, WordArt or chart that is copied or cut in the Word editor is
      pasted as itself, with its text, pictures and comment, in the same document, in another editor
      on the page or in another browser tab (`docx/drawing-copy.ts`,
      `src/ui/src/docx/drawing-copy.ts`, `drawing-paste.test.ts`, `copied-between-windows.spec.ts`).
      Effects, gradient and picture fills, canvases, groups with a picture or a chart, and SmartArt
      go to other documents too (see parity-done.md).
      Open: Word 2003 WordArt and other VML is pasted in its own document only; a drawing that only
      its markup describes, when it comes from another document or is SmartArt, is refused in a
      document that several people edit; one that was pasted before such a session starts is whole
      only in a file that its own editor saves, and missing or text in what the others save, who are
      told its name and that the person who pasted it has to save (its parts could go through the
      room, with limits, and be checked on receipt as those of a paste are; not built); such a drawing is
      left out when it is inside a copied note or text box, and not copied by dragging with Ctrl when
      it is SmartArt or a chart of the file (Copy and Paste work); a link on such a drawing is not
      copied. In another tab such a drawing is missing when it has a picture other than PNG, JPEG or
      an SVG that only draws, when it names a folder or file of the device, or when it is copied
      within a moment of selecting it (copy it again). Preparing it saves the whole package after
      the selection, which blocks the page for up to 0.7 s in a document of 50 MB. A chart or SmartArt that an item added to a
      repeating section repeats is saved once. A plain chart gets a new workbook with its data alone.
      A shape, group or ink that is refused in a note or a text box gets the message of a paste also
      when a command inserts it, and the message does not name the reason; one that a file has there
      already stays, although Word cannot open or save that file. The workbook of a chart that
      PowerPoint pastes, which is not read again when it arrives, keeps formulas that fetch from the
      web, start a program (DDE) or name an address without the ending of a workbook.
      Files saved as Strict Open XML are not covered. An equation that holds a tracked change, a
      field or a link is left out of the paste.

- [ ] **P1** Pictures: Picture Format > Crop with Word's crop handles (drag a side or corner, drag
      the picture under the crop, Enter, Escape or a click elsewhere applies it as one undo step),
      Crop to Shape, Aspect Ratio, crop by percent and by length in Format Picture, and all seven
      Wrap Text choices (Picture Format tab and right-click menu, in Print Layout too, inline and
      floating converted both ways), plus dropping or pasting picture files at the pointer
      (`docx/picture-crop-edit.ts`, `docx/drawing-wrap.ts`, `src/ui/src/docx/picture-crop-mode.ts`,
      `e2e/docx/picture-drop-wrap.spec.ts`). Pictures draw their crop (negative crop as padding),
      `a:fillRect`, rotation, flips, border (outside the picture as Word strokes it, with the effect
      extent Word reserves on the line), outline shape, colour adjustments (grayscale, black and
      white, washout, brightness and contrast, duotone, Set Transparent Color), shadow, inner
      shadow, glow, soft edge and reflection in the editor, Print Layout and PDF export, checked
      against Word 16 PDF output (positions within 0.5 pt, borders within 0.01 pt;
      `docx/picture-look.test.ts`, `docx/pdf-export/pdf-picture-look.test.ts`); artistic effects use
      the rendering Word saves as the picture. 3-D bevels and camera rotation are drawn in the
      editor and Print Layout with PowerPoint's bevel lighting and camera code
      (`src/ui/src/docx/picture-3d.ts`); PDF export shades the bevel into the picture with the
      shared bevel profiles (`drawingml/bevel-shading.ts`) and warps a turned picture through
      PowerPoint's measured camera homography (`drawingml/camera-homography.ts`), its box within 1.5
      pt of Word 16's (`docx/pdf-export/pdf-picture-3d.ts`). Open: the bevel's lighting is
      approximate and a turned picture is not lit; crop, inline conversion, rotation, flips, alt
      text and wrap points for VML pictures (absolute VML pictures float and save size, position,
      wrap and stacking edits since #345; the rest is disabled with a reason); in Draft the arrow
      keys do not move a floating picture of the body.

- [ ] **P2** Inspect Document (File > Info > Check for Issues) inspects and undoably removes
      comments and revisions, document properties and personal information (setting and honouring
      `w:removePersonalInformation` and `w:removeDateAndTime`), custom XML data, header and footer
      content and hidden text, matching Word 16's saved output
      (`docx/remove-document-information.test.ts`, `e2e/docx/document-inspector.spec.ts`). Text
      hidden by an applied character style is removed in the body, tables, headers and footers and
      notes (Word 16.0.20625 does the same); explicit visible overrides stay. Text hidden by a
      paragraph style goes too, as in Word, and so does hidden text in text boxes and nested tables
      (what Word does there is not measured). Collapsed Headings (`w15:collapsed`, any paragraph) is
      a category of the dialog and its removal is one undoable step. Invisible Content still misses
      hidden members of groups and hidden VML text boxes and picture fills. Hidden objects can still
      appear in the editor. Hidden paragraph marks stay when their text goes. Word's result for
      those marks has yet to be measured.
      A chart, diagram or embedded object that only a removed comment used stays in the file as an
      unused part, and the glossary is not scrubbed.

- [ ] **P2** Content controls: a building-block gallery control (`w:docPartList`) lists the
      document's and the host's shared building blocks, not those of the user's Word templates or
      Word's built-in ones; a document's building block brings its embedded pictures, link targets, lists, notes and
      comments (`docx/glossary-entry-content.test.ts`), but not its linked pictures, objects, charts or
      pictures inside groups or picture bullets, no comments in a shared document or while changes are tracked, and
      a comment's formatting is lost, which a notice says. Open for repeating sections: a comment that also covers text
      outside the item stays off the copy (Word not measured), items cannot be added or deleted where
      every change must be recorded (`forceTrackChanges`, tracked changes protection), and a bound
      section inside another bound section, or one whose data another control shows, is refused, as is a section in a table
      cell that also holds a nested table. A bound section cannot be saved while an item is split
      by another (one of its paragraphs dragged into the other item). A bookmark marker between two blocks stays in its place
      when they change order, so a bookmark over two swapped items ends before it starts (an
      editable range follows its paragraphs, `docx/split-moved-ranges.test.ts`). Done:
      items of block, table row and cell sections are added and deleted with the plus button and
      the context menu, Repeating section, Picture and Building block gallery are inserted from
      Insert > Content control, inline controls nested in inline controls are kept through every
      edit, can be inserted in one another and are filled and read back at every level
      (`docx/ui/nested-inline-controls.test.ts`, `ooxml-ui` `docx/gallery-control.test.ts`),
      pictures in a control follow its locks and commands as text does
      (`docx/ui/atom-controls.test.ts`), and the custom XML of a bound section follows its items on
      save, moved ones included (`docx/section-binding.test.ts`,
      `docs/docx/dev/content-controls.md`).

- [ ] **P2** With Track Changes on, an edit of a content control around a cell or a paragraph: a
      file has no place for the state a control stores beside its text, so after saving and opening
      again rejecting brings back only the text; a temporary control goes at the edit and rejecting
      does not bring it back.

- [ ] **P1** Collaboration covers the body, comments, notes, headers, footers, page setup and
      section breaks, each header, break and setting on its own. What several people write in one
      note, header or footer is merged letter by letter (`docx/shared-content/`), except with an
      editor of an earlier version: what is written while that one writes in the same story can keep
      one version. Rows and columns can be added and deleted, and tables deleted, in a table without
      merged cells; merging, splitting, moving and distributing cells stay off, with the reason, as
      they could take a co-author's text away, and so do row and column commands in a table with
      merged cells. The ribbon's table commands do nothing for a table in a header or note during a
      session. Mail merge, themes and reference tables stay off. A mention is a name with a mail
      link: it notifies nobody. A row added in a Yjs room while a column is deleted can stay too
      wide if someone typed in its cell in that column. Two people who fill the same gap
      independently can leave extra cells if both edit them. A row from an older editor, or one
      whose source row was deleted before the edits met, can stay short or long. In a step
      session the row's author still has to receive the column change to adjust the row.
      What is typed in a row, column, table or paragraph that somebody deletes at that moment is
      deleted with it, without a notice. An undo of a table insertion cannot warn about text that
      has yet to arrive. An older editor can remove a table with no rows from the room and prevent
      Undo. In a step session a tracked deletion replaces the text, so what a co-author
      types there at that moment is lost; a single step of more than 1,000,000 characters cannot be
      sent; and a server or editors of an earlier version can still lose a change that crosses
      another one, and two such editors can go on correcting each other. In a room, deleting a
      comment hides an answer written at the same time until the deletion is undone, and typing
      within half a second of a command that ends only the local history group (the Font dialog, for
      one) can join its undo step. Of what a co-author's editor sends, a value that a save would
      refuse is left out (`docx/ui/story-data.ts`, `src/ui/src/docx/shared-body.ts`,
      `src/ui/src/docx/shared-settings.ts`), and the editor says so once in a session
      (`document-warning`): a tracked change with a bad date stays one, without the date. The data
      of a chart and of SmartArt are not checked field by field: where they would stop the save, the
      drawing is saved as its text.

- [ ] **P3** Customize Ribbon is one shared page for Word, Excel, PowerPoint and Visio
      (`src/ui/src/ribbon/customize/`): it orders, renames and hides tabs, and exports and imports a
      layout file. In Word and Excel it also moves groups to another tab and makes tabs and groups
      that hold the ribbon's plain buttons (`e2e/docx/ribbon-customize.spec.ts`,
      `e2e/pptx/options-customize-ribbon.spec.ts`). Still open: commands that are not plain ribbon
      buttons (menus, galleries, and commands the ribbon does not have) cannot be added to a group,
      and the groups of PowerPoint (drawn by each binding) and Visio (drawn when their tab first
      opens) stay on their tab. The file is our own format, not Office's `.exportedUI`.
- [ ] **P3** Joining text over the end of a section: Delete at the end of a section's last paragraph
      keeps the section break behind the joined text, where Word drops it; Backspace right after the
      break joins the paragraphs, where Word deletes the last character before it. A deletion that
      runs past the break was not compared with Word.

### Layout and rendering

- [ ] **P2** Match the exact glyph advances and justified spacing in `tdf119908_smart_hyphenation`.

- [ ] **P2** Match the glyph advances, first-line baseline and line-grid spacing in `tdf128375`.

- [ ] **P1** Compatibility mode: `docx/compatibility.ts` reads `w:compat` into one profile; mode 15
      versus 14 and earlier changes page-break spacing, footnote separators and columns, and the
      width AutoFit tables size against (measured in modes 12, 14 and no mode). Before mode 15, and
      without a mode, Word aligns the first cell's text to the table indent whenever a table style
      applies, whether or not an indent is saved, and lets AutoFit content reach the right cell
      margin. Other mode-dependent rules and most `w:compat` options (including `growAutofit` and
      `autofitToFirstFixedWidthCell`) are not applied.

- [ ] **P1** Floating tables (`w:tblpPr`) are positioned by their anchors, offsets and alignment and
      text wraps on both sides (`layout/flow-floating-table.ts`, checked against Word 16 in
      `__fixtures__/floating-table`). Splittable rows in ordinary single-column floats continue on
      the next page and the body wraps beside them. `floattable-split` matches Word's extracted text.
      Tables with footnotes and some anchored or merged cases still fall back to the flow. Tests cover the first
      fragment and continuation of oversized tables after a deleted anchor or a keep-with-next
      paragraph (#623, #624). Exact wrap and anchor positions for split floating tables, narrow
      wrap gaps, and floating tables in cells or on multi-column pages remain open.

- [ ] **P2** East Asian layout: kinsoku (per-language default sets measured from Word 16,
      `w:strictFirstAndLastChars`, `w:noLineBreaksBefore`/`After`), `w:autoSpaceDE`/`DN` (a quarter
      em) and hanging punctuation in justified paragraphs (`w:overflowPunct`) are applied
      (`text/kinsoku.ts`, `text/east-asian.ts`, `layout/text-breaks.ts`). With `w:wordWrap` off,
      East Asian punctuation that may not start a line still takes the whole Latin word before it
      down. Open, each needing a measurement in Word because the standard names no amounts:
      punctuation compression (`w:characterSpacingControl`: which marks, how far and when a line is
      compressed) and justified CJK lines spread between characters (how the space is shared with
      the spaces between words). Also open: the font-dependent gap after Western text, and checks on
      a Word with East Asian editing languages enabled.

- [ ] **P2** Document grids still need exact horizontal distribution in `snapToChars` mode and
      table-cell compatibility settings.

- [ ] **P2** Computed-field leftovers: built-in DOCPROPERTY dates without `\@` and statistics keep
      their saved result (on an update Word 16.0.20625 counts pages and words again rather than
      reading `app.xml`, and writes such dates as the Windows regional short date and time in every
      field language). Updating a custom date without a picture writes the local date as
      `yyyy-MM-dd`; it keeps the saved result until Update Field (Word 16,
      `docx/doc-property-field.test.ts`). A numeric DOCPROPERTY's `\#` picture is drawn when an
      update formats number pictures (`docx/doc-property-number-picture.test.ts`); AUTONUM,
      AUTONUMLGL and AUTONUMOUT count the main document only and show Word's bold "Main Document
      Only." in headers, footers, footnotes and text boxes in Print Layout and PDF
      (`docx/layout/story-auto-number-fields.test.ts`, Word 16.0.20625); LISTNUM counts a page's
      header and footer together, all text boxes of a story together (`3)F-a`, `2)B2-a`), the
      footnotes as one story and the endnotes as one story, as Word does; LISTNUM leftovers: in an
      empty numbered paragraph that starts with a LISTNUM Word counts at level 2, several lists
      named in one paragraph each keep their own depth, and a level the list does not define shows
      nothing; DOCPROPERTY shows the current value where Word keeps the stale result until F9.

- [ ] **P1** Right-to-left text: paragraph direction is applied and runs are reordered by the
      bidirectional algorithm in Print Layout and the PDF export, `w:dir` and `w:bdo` embeddings and
      overrides included (`text/bidi-runs.ts`, `text/bidi.ts`,
      `docx/layout/bidi-run-order.test.ts`). The weak-type and neutral rules are those of Unicode,
      resolved over the whole paragraph, but in a left-to-right paragraph a number keeps the
      direction of its run, as in Word; a word with text of both directions is split where its
      direction changes, for Print Layout, PDF, caret, selection and hit test alike, and the text
      between two tabs is ordered on its own (`docx/layout/bidi-order.ts`,
      `text/bidi-levels.test.ts`). Still open: the result is compared with Word only for the
      documents of the PDF corpus; the PDF holds Hebrew and Arabic in the order they are drawn,
      without `ActualText`, because PDFium, MuPDF and Xpdf return the letters reversed when it is
      given and read the drawn order correctly (pdf.js and pypdf still misplace some words, spaces
      or brackets; Acrobat is untested); and the Word UI has no right-to-left locale or mirrored
      chrome.

- [ ] **P3** Text beside an object with narrow sides differs from Word in mode 14 to the right of a
      shape that wraps on the left only, in a tight side just under 18 pt, and beside a floating
      table without a distance (its sides are about 5 pt narrower in Word); and in every mode below a
      tight contour as wide as the column when its paragraph has space before. Recorded in
      `__fixtures__/narrow-wrap-sides`.
- [ ] **P3** Column widths are approximate in these tables: AutoFit ones that mix percentages, merged
      cells and widths in twips (354 of 400 random tables within 11 twips), where several columns
      make room for shares below their minimum or a merged width stands above the percentages; and
      fixed ones with percentage gaps (`w:wBefore`, 208 of 240 random tables with gaps) or with a
      percentage and a width in twips in one column. An AutoFit table without a saved grid
      (`w:tblGrid`) inside a fixed one fills its cell in equal parts, where Word gave the columns
      their minimum width in the one table recorded. The editing view leaves an AutoFit table in a
      fixed one to the browser's own table layout. The recorded tables that differ are named in the
      READMEs of `__fixtures__/table-autofit` and `__fixtures__/table-fixed`.
- [ ] **P2** Cell spacing: the editing view shows one gap for the whole table where rows have their
      own (Print Layout and PDF use each row's), and Table Properties cannot set it for tables in
      headers, notes or cells, or for tables that are not rectangular. Not drawn as in Word: border
      lines that run on past cells without side borders, or through a merge that goes from a row
      without spacing into one with it, and the rest of a row cut by the page below repeated headers
      with a thick border (4.5 pt too high). A row that somebody adds while another person changes
      the spacing keeps the old one.
- [ ] **P2** Word tables at a page break: a table with outer borders and no inside ones is not closed
      and opened again with its outer borders where a page cuts it, as Word does, and a border that
      only one of the rows at the cut has is drawn on both pages. A merge whose paragraphs keep with
      the next moves to the next page in Word; here its first row stays. The text of a merge that
      ends in a row of an exact height runs on below that row, where Word cuts it off. Before mode
      15 Word lets a row that cannot split run past the bottom of the page; here it goes on unless
      `oversizedCantSplitRow` is `clip`. Below a picture in the header, header rows repeat above the
      rest of a row with a large minimum height, where Word leaves them out. Where such a picture
      leaves no room, Word puts one line on each page, and here it is one in each column of the page.
      Header rows, rows that cannot split and rows of an exact height still run past the bottom when
      they are taller than the page, also with a taller table inside them, where Word goes on. A
      merged cell with a footnote keeps fewer lines on its first page than in Word. Recorded in part
      in `__fixtures__/table-page-end`.
- [ ] **P3** Word tables: columns and rows of a shared table with merged cells cannot be resized
      with the mouse, nor those of a table in a header, footer or note while others edit too. The
      border of only the selected cells cannot be dragged while changes are tracked or others edit
      (a notice says so), and the left edge of a table always moves for every row. That a drag with
      cells selected equals Word's `Cells.SetWidth` is documented, not measured with the mouse.
      Delete before a table does nothing in a paragraph that ends a section (Word drops the break),
      and does not join two tables that only an emptied paragraph kept apart; what another person
      types in that paragraph at the same moment goes with it, as in a deleted paragraph. While
      others edit, a row that one person adds as two others add columns can come out with fewer cells
      than the rest, and two people who each delete one of a table's two rows leave an empty table on
      the screen.
- [ ] **P3** Word tracked changes: a paragraph with a bookmark (any heading in a table of contents)
      that Enter or pasted paragraphs divide is not marked as divided, so rejecting does not join it
      again; only a table put into it is. Reject All stops with an error, and changes nothing, where
      the last paragraph of the text has an inserted mark and nothing follows it, also once the
      inserted table after it is gone (files of other programs; Word ends the text with a paragraph).
      Rejecting a tracked table at the very end of a cell or of the document leaves an empty
      paragraph. Between two tracked tables, rejecting the paragraph mark first is not handled as
      Word does.

- [ ] **P2** The text of a turned cell in a row without a height can be left out where a page or
      column cuts the row (some of it is not drawn in 304 of 1,350 random documents, which also have
      header pictures and footnotes).
- [ ] **P2** A `btLr` or `tbRl` cell that holds a nested table, a floating object or a note is still
      laid out unturned, and the upright East Asian writing directions are not drawn: the standard
      does not say whether Word turns the nested table or picture itself, nor how such a cell sizes
      its row, so each needs a measurement in Word. The table border raster in
      `tdf127118.docx` still differs from Word.

- [ ] **P2** Match Word's text flow in the corpus documents with fractional page settings.

- [ ] **P2** The document grid's character pitch is preserved. Character snapping, grid effects on
      headers and footers, and exact pagination in Japanese documents still need verification.

- [ ] **P2** Subscript and superscript baseline offsets vary by font and size. The offsets in
      `tdf121804.docx` still differ from Word.

- [ ] **P2** Multiple line spacing around inline pictures. Word 2013+ adds leading from the
      picture's run font on a line that contains only the picture. Mixed text and picture lines
      and the paragraph-mark metrics used by older modes still need layout coverage.

- [ ] **P2** A picture that wraps into a floating table's track can change the height and position
      of its continuations, as in `floattable-footer-object.docx`.

- [ ] **P2** Text boxes on the editing surface and in Draft view's previews still flow by CSS: their
      line breaks can differ from Print Layout's, and autofit and linked boxes apply in Print Layout
      only. `eaVert`, `mongolianVert` and the WordArt vertical kinds are drawn as `vert`, without
      upright East Asian characters or stacked letters. Formatted text inside a shape (bold, sizes, borders, alignment other than
      centred) is read-only, so editing the shape keeps it.

- [ ] **P2** On the editing surface, which has no pages, floating pictures, shapes and text boxes
      take their horizontal position (offset, percentage or alignment against the column, margins
      or page), their paragraph offset and their place in front of or behind the text, and Tight
      and Through wrapping follow the authored wrap polygon (`docx/ui/picture-float-style.ts`).
      A drawing placed against the page goes on the page its paragraph would reach, counted a
      page of text height at a time (`src/ui/src/docx/page-anchor-plugin.ts`), which drifts from
      Print Layout's pages when lines break differently; wrapping drawings that would overlap sit
      side by side, and drawings with no wrapping are not moved apart for `allowOverlap="0"`.
      Print Layout and PDF export apply `wp:simplePos` as Word 16 does (it ignores the
      coordinates) and move drawings that do not allow overlap as Word does
      (`docx/layout/float-overlap.ts`) (`docx/parse-warnings.ts`; the samples
      `samples/docx/technical-report.docx` and `community-newsletter.docx`).

- [ ] **P2** Drawings still shown as a labelled placeholder: a chart whose part is missing or has no
      chart group and unknown graphics. In Print Layout and the PDF export SmartArt 3-D is drawn
      flat and picture fills are left out; a headless export draws SmartArt without a saved layout
      as its frame (`docx/placeholder-drawing.ts`, `docx/diagram-paint.ts`).

- [ ] **P2** The editing view puts the extra space of multiple line spacing below the line, except
      in paragraphs with a border, shading, drop cap, content control, picture, equation, ruby text
      or page break, the one after such a drawing or break, the one right after a table, and cells
      turned bottom to top, where CSS still splits it above and below; lines larger than the
      paragraph's smallest text are only partly moved, and selecting a widely spaced paragraph
      highlights part of the tighter line before it. Print Layout follows Word: exact spacing puts
      the baseline 80% down the line and spacing below single shrinks the ascent and descent in
      proportion (`docx/layout/line-metrics.ts`).

- [ ] **P2** Word's justification near a line's fitting threshold is still approximated. Font
      substitutions can also shift line breaks.

- [ ] **P2** The legacy punctuation-compression squeeze (#751) is unmeasured for a word after a
      hyphen or dash, together with automatic hyphenation and on lines mixing fonts (each space
      counts its own font's half average). Without a font file, the export knows the average only
      of Times New Roman, Arial, Courier New, Calibri and Cambria, so other fonts keep their spaces
      whole. The squeezed spaces are shrunk equally, not on Word's PDF device grid.

- [ ] **P2** Match Word's PDF coordinate scaling on wide pages saved without explicit landscape
      orientation. Native A5 and A6 controls use a different scale from the same page sizes with
      the landscape flag. Small glyph position differences remain in `tdf106174`.

- [ ] **P3** In compatibility mode 14 Word shifts a text box taller than the page up and cuts it at
      the bottom of the paper; whether the shift here matches is not measured.

- [ ] **P2** Save as PDF still draws the path-following warps of a text box (arch, circle, button)
      and the ring warps as straight lines, with a note; Word 16 also grows a warped `spAutoFit`
      shape 1 to 2 pt taller than its unwarped text. WordArt in one of the editor's own styles is
      still drawn as Print Layout draws it, one fitted line per paragraph.

- [ ] **P2** Save as PDF draws symbol-font text (`w:sym`, Symbol, Wingdings and Webdings runs)
      from the host's font file when one is supplied (its Windows symbol character map is read and
      the subset embedded with a ToUnicode map), and Symbol without one in the standard PDF Symbol
      font. Wingdings and Webdings pictures without the font file are written as their Unicode
      equivalents, which only show when a supplied font or WinAnsi has them; otherwise they are
      reported missing (#365). A character such a font's file does not map is written as the code
      Word writes for it (`wordSymbolCode`, measured on about 8,600 code points of U+0100..U+05FF,
      U+1E00..U+2BFF and the private-use area: a Windows code page byte, else the low byte, so
      U+2B9A draws Wingdings 0x9A), else as the font's glyph 0 at its advance. Each character drawn
      with glyph 0 has a CID and ToUnicode entry of its own, as in Word's PDF (#447), and a
      character of the `w:hAnsi` range (U+0080 and above, private use included) uses the run's
      `w:hAnsi` font, not its `w:ascii` one (#448); a character that has a Unicode equivalent of a
      symbol picture (U+2713 in Wingdings) takes the code Word writes for it, never the picture
      (#430). Without the font file a private-use character in a text font is drawn as an
      approximation of that font's glyph 0: a hollow rectangle at the advance and box measured
      from Word 16's PDFs for Calibri, Cambria, Arial, Times New Roman, Segoe UI, Aptos, Courier
      New, Georgia, Verdana and Tahoma (numbers only; a font Word neither has nor knows, a missing
      symbol font such as ZapfDingbats included, takes the box of the Cambria or Calibri Word puts
      in its place, and draws that face's own glyph 0 when its file is supplied, #734; any other
      font takes Arial's), extractable
      as the character itself through `ActualText`. The text of an embedded symbol font's picture
      is the code Word's ToUnicode map gives it, measured on every code of Symbol, Wingdings,
      Wingdings 2 and 3 and Webdings: a byte is read as its U+F0xx code, and only a few codes
      (Symbol E3 and D3 as U+00A9, B7 as U+2022, Wingdings FC as U+2713...) get a Unicode
      character, the others keep the private-use value (#734). A symbol font the machine lacks that
      the font table lists with character set 02 is drawn, as Word 16 draws it, with the symbol font
      its PANOSE selects (Wingdings without one, Symbol for a roman font, else Symbol, Wingdings 2
      or 3, Webdings or MT Extra by a per-digit penalty table fitted to about 7,000 measured
      choices, about 99% of fresh ones predicted), only when the host supplies that font's file,
      and with Calibri for a PANOSE that is not a symbol font's. A `w:sym` code below F000 is a
      symbol code only in the symbol fonts Word has (Office's, Marlett, Bookshelf Symbol 7, MT
      Extra, MS Outlook, MS Reference Specialty); in a font only named like one (ZapfDingbats
      006F) it is the character, drawn by the face in its place. Open: the model cannot see the
      font table there, so a charset 02 font's `w:sym 006F` is held as `o` and reaches its symbol
      only through a supplied symbol font's cmap. The true shape is not reproduced (Word draws
      the font's own box as a soft-mask image); inside the box of Calibri, Cambria and Aptos, where
      Word draws a question mark, the export draws Helvetica's question mark scaled to the ink
      Word measured (left, right, bottom and top in em, from the components of the soft mask in
      Word 16's PDF of U+E000 at 72 pt; numbers only), inside the same `ActualText` span. A run that names an ASCII
      font alone (`w:rFonts w:ascii` without `w:hAnsi`) keeps the hAnsi font, literal or theme,
      that its styles and the document defaults give (`fontHAnsiInherited`, measured against
      Word 16). Open: the viewer leaves such characters to the browser's font fallback.

- [ ] **P2** PDF conversion reports (without silently dropping) function-based shadings (Type 1),
      shadings whose function is sampled or a PostScript calculator (Types 0 and 4), mesh shadings in
      Lab or indexed colours, outlines drawn with a pattern, an axial or radial shading painted
      without a clip, JBIG2 colour extensions, High Throughput JPEG 2000 and JPX Part 2 extensions;
      scanned pages stay pictures unless the host supplies OCR (#319). Shapes and pictures are cut by
      any clip; still left whole and reported are a CMYK JPEG, or a picture over 16 million pixels or
      8 MB, under a clip that is not a rectangle. Text is not cut, and text that is itself a clip
      (rendering modes 4 to 7) does not cut anything; neither is reported. A dash pattern's phase is dropped where the clip leaves
      the line whole. How Word's own PDF conversion treats clipped artwork is unmeasured.

- [ ] **P1** Pagination is approximate (no Word-rendered page corpus yet); caret placement at line
      and page boundaries is heuristic; no kerning or complex-script shaping.

### Ribbon

- [ ] **P2** Labels: Word's catalogue lists far more vendors and products.

- [ ] **P1** Design: six legacy Word themes (Badge, Crop, Feathered, Headlines, Quotable, Tete)
      are omitted until measured; the built-in gallery's picture fills (Wood Type, Celestial,
      Madison, the Grunge Texture effect) use solid placeholders since the artwork is not
      shipped; theme picture fills and 3-D styles are not rendered on shapes.

- [ ] **P2** Word tables: a drawn line splits every cell it covers at least half of (rows and
      columns, merged cells included), the Eraser works along a dragged line and removes outer lines
      of tables with merged cells, a drawn table keeps its distance from the column's left edge as
      the table indent, and Split Cells takes any column count (the grid is rebuilt from every row's
      cell edges as Word 16 recorded it, `split-hmerge-3`) and any divisor of a vertical merge's rows,
      as Word does (`docx/table-draw.ts`, `docx/table-erase.ts`, `docx/table-structure-split.ts`,
      `src/ui/src/docx/table-freeform.ts`, 2026-12-22). Open: a drawn
      table goes before or after the paragraph under the pointer, not at the exact height drawn (no
      text wrapping), and the half-a-cell rule is ours, not measured in Word.

- [ ] **P2** Word tables: tables with tracked cell merges (`cellMerge`) or rows wider than their
      grid keep their structure (load notice).

- [ ] **P2** Equation: an equation whose runs are formatted differently (a bold or coloured term,
      bold math styles) is edited as linear text: characters that stay keep their formats and new
      ones take that of the character before them (`math/equation-run-formats.ts`, up to 1,000
      characters). Formatted control characters are kept for up to 200 structures
      (`math/equation-control-formats.ts`), and such an equation is not shown in Linear. Open: one
      with tracked changes inside it, a format on an argument's end mark, or properties its notation
      cannot spell (alignment points, manual breaks) opens read-only and the editor says which. A
      display paragraph with several equations is edited one equation at a time, the others kept
      byte for byte (`math/equation-parts.ts`). Ink Equation opens the Ink Equation dialog with the
      host's recognizer (`setInkMathRecognizer`, none built in; disabled with its reason without
      one; `docx/ink-equation.test.ts`).

- [ ] **P1** Picture Format: Remove Background (with marks to keep and to remove), and Picture Look
      with sharpening and softening, saturation, color tone, the wider recolour set, 20 artistic
      effects and the full Shadow, Reflection, Glow, Soft Edges, Bevel and 3-D Rotation menus are
      written (`docx/picture-layer.test.ts`, `docx/picture-format.test.ts`,
      `docx/picture-effect-presets.test.ts`, `ui docx/picture-look.test.ts`,
      `e2e/docx/picture-look.spec.ts`). Sharpness, saturation, tone, artistic effects
      and the removal are drawn into a new image and recorded as Word's picture layer, with the
      untouched image kept beside it, so they can be changed again and Reset Picture and Reset
      Picture & Size bring the original back (for a look drawn here, or by Word over a PNG or JPEG
      with effects that are read). A double-click opens a text box that holds pictures,
      tables or formatted text in place, where its pictures can be selected, and Compress with
      "Apply only to this picture" off covers headers, footers, notes and text boxes too. Open:
      the filters and the removal are our own approximations, not measured against Word; the
      original is kept as PNG or JPEG, where Word writes HD Photo, and whether Word itself edits
      such a layer has not been checked; a picture whose layer Word wrote as HD Photo, or
      with effects that are not modelled, keeps that layer: its drawn settings and Remove Background
      are disabled with a reason and Reset Picture does not undo Word's look; Compress Pictures
      removes every kept original, and says so before it runs; only PNG and JPEG up to 16 megapixels can be changed; Corrections, Color, Transparency, Picture
      Styles and Picture Effects show an entry on the picture under the pointer, and Picture Look
      shows each choice made, in Print Layout too (`ui docx/picture-preview.test.ts`,
      `ui docx/print-picture-preview.test.ts`), but its presets are
      lists that do not preview under the pointer, a preview does not move the text around the
      picture, and the dialog can cover the picture; Picture Layout and direct frame edits on legacy VML pictures;
      pictures in comments, in drawing groups and in legacy VML or linked text boxes cannot be
      selected or compressed. Change Picture (file and clipboard) and Compress Pictures work
      (`docx/picture-change.test.ts`, `docx/picture-compress.test.ts`,
      `docx/picture-sources.test.ts`, `docx/picture-image-edit.test.ts`,
      `drawingml/raster-resample.test.ts`, `e2e/docx/picture-change.spec.ts`): in the body, table
      cells, headers, footers and notes, for online video posters too, and refused with a message
      under protection, in locked content controls and for VML pictures and signature lines. The
      size rule of Change Picture (the same proportions keep size and crop, anything else fits
      inside the old frame) is a guess: no Microsoft statement of Word's rule was found and it was
      not measured in Word. Also open: a picture whose colour profile does not fit the result
      (CMYK, gray, damaged) is skipped by Compress; a turned photo is stored upright when its
      cropped areas are deleted; a deleted diagram or embedded object can leave its parts in
      the package, as can extra chart drawings and their media; and a picture
      copied to another document brings its image along only between editors on one page (between
      tabs it is left out, with a message).

- [ ] **P2** Word and Excel WordArt: the WordArt dialog edits a linear gradient of up to ten stops
      (position, angle, plain and theme colours with their lighter and darker variants, saved as
      `schemeClr`), a solid fill takes a theme colour in the dialog and in Excel's Text Fill, and a
      recolour changes only the colour, so the font, size and outline of WordArt from Office stay; a
      transform has draggable adjustment handles in the dialog, on the selected object in Word's
      Draft and Print Layout and on the sheet, also worked with the arrow keys. The transforms with
      two curves bend the letters themselves on screen, with the glyph envelope PowerPoint uses
      (`src/ui/src/text-warp`, loaded with the first such WordArt; gradients then run across the
      whole text). Still open: 3-D effects; an outline or shadow in a theme colour (kept, not shown
      in the dialog); the reflection of bent WordArt and the dashes of an outline are saved but not
      drawn; `rect` and `shape` path gradients are drawn as an ellipse; pattern and picture fills of
      the letters are kept but not drawn; WordArt inside an Excel group is drawn but not edited;
      When two people edit one Word WordArt at the same time the last change wins without a notice;
      handle places are ours, not measured in Office, and the arch-pour start angle and turned
      objects have none; the object redraws on release, not during the drag; the wrapping and insets
      of the envelope are not measured in Excel; and the PDF still sets the letters of the arch
      family along a path.

- [ ] **P2** Signing: no `ValidSigLnImg`/`InvalidSigLnImg` pictures (unverified how Word draws the signed
      line), no XAdES-T timestamps, ECDSA keys on P-256 and P-384 only, and the suite has no
      certificate import of its own. The signer's name is drawn over a signed line in the body, not
      over one in a header or footer preview. The Node verifier asks an OCSP responder about an
      ECDSA certificate only with `{ checkRevocation: true }`, and no real responder has been asked.

- [ ] **P1** Insert still needs stock models, interactive 3D controls and link-to-file (a page does
      not know a file's path; it needs a host that supplies one). The model formats left are under
      PowerPoint's Insert line.

- [ ] **P2** View: Window group; Review: Block Authors (Hide Ink is a button of Review > Ink that hides
      the drawings on screen for this document, not in the file or in print; Thesaurus and
      Translate need a host's proofing provider, see the shared Proofing line);
      Home: Enclosed Characters (a file's `EQ \o\ac(○,1)` is drawn, but the sizes and raises Word gives
      the symbol and the text for Shrink text and Enlarge symbol are not documented and need measuring);
      Backstage: Share and Close are there; Close leaves a blank document behind File > Home, since
      the element always holds one, and in the suite it closes the document's tab.

## PowerPoint

- [ ] **P1** Close headless slide PDF layout and text differences measured by the public
      [PowerPoint PDF corpus](public-corpus.md#powerpoint) against PowerPoint and LibreOffice Impress.

- [ ] **P2** Broad native fidelity: 3D SmartArt lighting and projection, remaining chart families,
      chart-specific auto ranges and trendline label positioning, complex text and notes layout,
      exact text link bounds, and remaining picture effects such as blur, HSL and artistic filters (#488).

### Cloud storage integration

- [ ] **P1** Real OneDrive personal/work and SharePoint tenant acceptance, including consent,
      deployed-browser CORS, permission revocation, cross-tenant and policy-restricted links.
      The adapter requires host authentication and an item-specific permission resolver; unknown
      access is read-only. Mock tests do not close this acceptance gap.

- [ ] **P1** Microsoft Office's own coauthoring session is not joined: Microsoft publishes no interface
      for its operations, presence or paragraph and cell locks to other applications.
      [Live changes](../suite/onedrive-integration.md#live-changes) follow the stored versions of the
      file instead, so a change by somebody in Office arrives when Office stores it, their cursor is
      not shown, and our edits wait while Office locks the file. Revision checking at upload-session
      creation is not a lock through final commit.

- [ ] **P2** Live changes of a OneDrive file ([Live changes](../suite/onedrive-integration.md#live-changes)):
      a recovery copy restored from a host's own recovery store, the Office app's included, asks once
      for the whole document (yours or theirs) instead of combining, because `DocumentRecoveryEntry` does
      not hold the version the edits were made to. When two people make the very same edit (ungroup the
      same Visio group, clear the same Excel cell), undoing one's own takes back both. One person
      inserting an Excel row while another edits a cell below it is a question, not a merge.
      Rare orders of events still end wrong: after a save whose answer was lost, a crash or a second tab
      with the same file, an edit the user took back can return (2 of 60,000 simulated runs); an overlap
      that first appears after the user answered the question takes the other person's version; and a tab
      that crashed with unsent edits leaves the same file waiting in another tab until it is opened anew.

### File format and preservation

- [ ] **P2** Blocked linked content differs from PowerPoint
      ([powerpoint-external-content.md](../shared/external-content.md)): intranet hosts are
      blocked too (PowerPoint downloads them), and after Enable Content an online video's frame
      loads with its slide (when PowerPoint first contacts the provider was not observed). A
      blocked picture shows its frame with a line saying why, in slides, thumbnails, groups, print
      and export of all five bindings, and keeps its link on save (`blocked-picture.test.ts`). Open
      there: PowerPoint's icon and exact layout, and blocked poster
      frames, fills and backgrounds, which stay empty.

- [ ] **P2** PowerPoint chart edits still saved only by the object-tree writers
      (`chart-neutral-save-plan.ts` leaves them unclaimed): any part the neutral parser cannot
      preserve or the shared writer refuses. Cleared group subtype settings, a cleared series
      number format, a category edit made in the same save as a whole-chart switch to XY, and
      settings that belong to the type a switch leaves or reaches are now claimed. Every
      field of the 2026-11-16 probe now has a neutral family: group subtype
      settings (`chart-neutral-save-subtype.ts`); `varyColors`, bar direction, scatter style and
      the `standard` grouping flag (`chart-neutral-save-group-flags.ts`); the gridline flag; a
      series' own number format; the auto-update flag, colour map override, colour style part,
      print settings, pivot formats and user shapes (`chart-neutral-save-part-settings.ts`); and
      Chart Filters hide, restore and drop (`chart-neutral-save-filtered.ts`). The object-tree
      writers had dropped `varyColors`, bar direction, scatter style, the gridline flag and the
      series number format on save. Print settings and pivot formats are still encoded by
      PowerPoint's element codecs before the shared writer places them, so those codecs and the
      object-tree writers are not deletable yet.

- [ ] **P2** Per-series chart combinations: a series of a 2-D column, bar, line, area or XY chart
      can become column, bar, line, area or scatter (`chart/edit/series-type.ts`): a series that
      turns between horizontal bars and a vertical family takes a secondary axis pair, a series of
      an XY chart that takes a category family turns the x axis into a category axis, and a series
      converted back rejoins the group it left, as Excel 16 saves each through `Series.ChartType`.
      A series can also leave a stack, a series alone on its axis pair turns that pair in place on
      a chart that already has secondary axes, and groups of one type, settings and axes that a
      conversion leaves apart join again (`joinChartGroups`, `chart/edit/series-type.test.ts`).
      The Format pane and chart part selection follow the picked series by `c:idx` when a save or
      an undo reorders them, and an edit in a panel reaches the series its row shows. While a
      PowerPoint session is shared, a save writes joined groups into the file and leaves the order
      of the live data alone, so peers are sent no new one (`chart-live-order.test.ts`). Open:
      series without a `c:idx` of their own (missing or repeated) cannot be told
      apart that way, so such a chart keeps its groups apart in a shared session, until a later
      type change outside one; in a shared session the new order still reaches the others after a
      layout or master edit or slides pasted from another file, and for a series added while the
      workbook cannot be written. A co-author on `ooxml-core` before this change who opens that
      file and saves can swap the series of its joined groups;
      groups with unknown extensions and a turn when other series occupy both axis pairs keep the
      object-tree path; 3-D or bubble series types switch the whole chart, as Office does.

- [ ] **P2** Rebind all other cross-template relationships, including linked and owned parts.
      Now also for what is pasted or edited among a slide's inherited shapes: the layout or master
      it is written into gets the relationships (pictures, linked pictures, links, media) and its
      own copy of a chart, diagram or object, also when it was copied inside that same part.
      A pasted connector loses the ends that name shapes outside the paste. Undo and redo now
      remove and restore a chart on an empty or re-read layout. A paste undone, saved, redone
      and saved again can still come back in front of shapes pasted after it. Shapes of different
      kinds pasted between two saves are stacked by kind. Undo after a save can leave an unused
      chart part in the file. Still open are changes of layout between paste and undo, and shapes
      pasted in Slide Master view with a `layout-` or `master-` id.

- [ ] **P2** A file saved while the deck is shared keeps the pictures, sounds and videos of deleted
      objects and slides: a room names its media by part, so a colleague who opens that file needs
      them for an undo. Other saves leave them out (`save-picture-media.ts`, including orphaned
      caption tracks of a deleted video).

- [ ] **P2** What somebody who may write to a shared PowerPoint room can still do to the others. The
      markup of a slide's shape that comes from the room is saved as it is (`rawXml`), so markup that
      is against the schema makes a file PowerPoint does not open; of layouts, masters and themes the
      structure is checked (`core/carried/layout-structure.ts`), without extensions, animations,
      transitions, tables, charts, diagrams and the names of preset shapes, colours and effects.
      One who changes what the room says of a layout can lead the slides on it to another layout of
      the same room, without a notice. One who sends 64 Mi characters of layouts uses up what an open
      deck takes from its rooms: later ones are left out, with a notice, until the file is opened
      again. One who names a layout that the owner's file has none of holds up the owner's write-back
      until the slide gets another one.

- [ ] **P2** In a shared PowerPoint deck, a layout that came from the room is missing from the
      layout gallery and the master views until the file is saved and opened again. A joiner
      without the file saves their copy of a slide on the layout of the same name in their own file,
      else on another, with a notice, when its layout is larger than the room takes, when it cannot
      be sent (an ActiveX control, an embedded object, over 12 MiB, or more than 64 Mi characters of
      layouts in all) or when only a client of an earlier release brought the slide. In that last
      case an owner without the file writes the slide back for everybody on that other layout (also
      with a notice), as does one who opened another presentation with a layout at the same path; an
      owner whose file has none at that path is refused the write-back. Somebody who opens a file
      again whose master was edited outside the session, or when the session knew eight forms of that
      layout already, gets the layout a second time. Somebody who joins after a layout was duplicated, used
      and then edited can get the unedited one for both. People on an earlier release see a slide
      without the artwork of its layout when anybody but the page that started the session gave it
      that layout. Charts, tables and groups on notes pages are not in the shared
      model. View-only participants cannot ask for missing parts and layouts, and when only a client
      of an earlier release has the file, objects are saved from what the slide shows, with a
      notice. A joiner's repeated
      saves can keep chart and diagram parts that are no longer used, an object deleted in a shared
      session stays in the owner's file, and an owner who has just rejoined may wait up to 6 s at a
      save. Shared parts are checked against their description, which does not stop somebody who may
      write to the room, and programs inside OLE containers are not inspected. 3D models are
      unverified in this path.

- [ ] **P1** `.ppt` export turns video and non-WAV audio into pictures.

- [ ] **P1** Clipboard interop with desktop Office is partial. Done: HTML (`text/html`, CF_HTML)
      pastes into a text box being edited as formatted runs, bullets, numbering and links, and
      pasted onto the slide makes a new text box in the middle of the slide holding them (Keep
      Source Formatting; Ctrl+Shift+V keeps text only); RTF without HTML is read through the Word
      RTF reader; every paste is one Undo step (text typed before an in-box paste stays its own
      step, as in PowerPoint), the same in all five bindings; copying shapes writes a PNG and
      their text, and copying slides adds a PNG of the first slide rendered by the shared slide
      exporter (`slideClipboardPicture`) beside the package (`canvas-text-paste.test.ts`,
      `useInlineRichTextPaste.history.test.ts`, `e2e/pptx/clipboard-paste-undo.spec.ts`). Open:
      Office native formats (`Art::GVML`, PowerPoint 14.0 Slides) are not read or written, since a
      web page only reaches `text/*`, `image/png` and `web `-prefixed formats; RTF is written only
      where `ClipboardItem.supports` advertises it, which Chromium does not; a canvas paste lands
      in the middle of the slide, never at the pointer.

- [ ] **P2** 3-D model rotation handedness and orthographic scale remain unverified against
      native PowerPoint.

### Editing and slide show

- [ ] **P2** What a shared presentation still loses when two people act before seeing each other's
      change (`docs/shared/collab.md`): an edit to the very slide or element someone moves, groups
      or ungroups (Yjs has no move, so it is written again), except to its table, chart, group
      shapes, notes or comments. Two people grouping the same shapes at once leave both groups,
      each with the shapes (ungrouping one then shows a second copy that the room does not keep). A
      grouping that is not published yet is dropped when a collaborator deleted, moved, resized or
      grouped one of its shapes, and undoing one leaves the group when a collaborator moved or
      resized it since. Letters typed in a paragraph that the other takes out at that moment join
      the next one. Changes at the same moment inside one table, chart or group and comments on one
      slide are merged through the notes in `pptx:edits`, which released clients ignore, and
      undoing a grouping keeps what others changed in its shapes (`collaboration-edits.test.ts`,
      `collaboration-history.test.ts`). More than 64 edits
      made offline to one of these values while somebody else edits it are not merged: one side
      stays, the other person gets a notice. Undo leaves an edit to such a value that somebody
      changed again, or after which a released client or more than 64 further edits wrote it.

- [ ] **P2** A person's change to a shared table or chart that is unshared, or made at the same
      moment as another's, is dropped, with a notice, when
      both changed its columns, when one changed columns and the other rows, when a changed cell's
      row or column cannot be told apart from another (its name was replaced, or it moved), or when
      merged cells no longer fit the other's rows and columns. Among paragraphs that differ by a
      letter or two, an edit can end up in the wrong one when the other person took one out, changed
      one and added one before sharing. Rows, columns and paragraphs have no id in the room to merge
      them by (`src/core/pptx/editor/render/collaboration-grid-match.ts`, `docs/shared/collab.md`).

- [ ] **P3** In a shared deck, when someone made several edits that were not shared yet in the place
      of a word somebody else changed, a removed word can be there again, or an edit can go, with
      the notice. A letter can also stand apart when three people edit around one word
      (`docs/shared/collab.md`).
- [ ] **P3** In a shared deck, when two people change the same word in Chinese, Japanese or Thai,
      both versions stay next to each other and nobody is told.
- [ ] **P3** In a shared deck, whoever starts typing in the place of a word after the first letters
      of somebody else's version arrived writes next to it, and both stay.

- [ ] **P3** Somebody who joins a shared deck while a table, chart or group is still arriving sees none
      there until the rest of it has come, and a copy of the slide made at that moment lacks it.

- [ ] **P2** Format pane: the Properties tab shows selection-aware collapsible sections in all five
      bindings, and Format Shape, Size and Position and Alt Text open it on their section. With
      several elements selected, a Format pane edit also reaches the other unlocked elements, in one
      write and one undo step, in all five bindings (a control describes its change with
      `formatEditPatch` in `render/inspector/format-fan-out.ts`, which plans the primary and every
      other element from their own values): position, size, rotation, flips and opacity; shape style
      (a solid fill replaces a gradient or theme link, an outline colour turns a line on where there
      is none); text style including the runs (with one element selected, and from the Home tab,
      too); the text commands of the Home tab and their shortcuts on boxes, shapes and tables alike
      (`text-command-fan-out.ts`; size and indent steps go from each element's own value, and text
      being typed is formatted alone); picture crop, effects and their resets (pictures only); shape
      adjustments from the pane (same preset only); shape type (shapes only); connector arrowheads;
      native colour drags settle on all of them. A locked primary is still edited, a locked other
      element is skipped, and a relationship id or media path never fans out (a picture fill given
      with Apply to all is saved as one shared part). Each section lists the fields the selection
      disagrees on (fill, outline, effects, font, paragraph, picture adjustments, colour effects and
      crop, shape type, size, rotation, flips), each with Apply to all, which gives the value the
      pane shows to every selected element as one edit (`render/inspector/format-mixed-fields.ts`).
      A table has Font and Paragraph sections that format every cell (spacing, indents and
      direction: the selected cells, if any), and a text change made on a text box or a table
      reaches the other kind too (`table-text-fields.ts`). A picture effect colour drag in React
      previews and is one undo step. Number boxes and drop-downs are empty where the selection, or
      the paragraphs of a text box, disagree, and an empty one changes nothing
      (`render/inspector/mixed-target.ts`); a gradient or pattern line, an artistic effect, line
      compound, join and cap, character spacing, indents and paragraph spacing have Apply to all
      (`format-mixed-fields.test.ts`, `mixed-target.test.ts`). A checkbox, slider or colour box
      marks a disagreement (`render/inspector/mixed-control.ts`). Open: on the Home tab the primary element decides which commands are available and the direction of a keyboard
      toggle, and outline width and the Drawing fill and outline format the primary only; resizing a
      group by its canvas handles leaves its members at their old size in the editor until the file
      is reopened; a solid fill given to a loaded picture-filled shape keeps showing the picture; a
      shared room refuses a slide that holds a picture fill not yet stored in the file; position is
      empty but not listed (Align places objects); canvas gestures (crop and adjustment handles) and
      table structure, chart, media and Alt Text edits still change the primary only; the table's
      Paragraph section says nothing of an empty cell that came with the file (its own layout is
      kept, and typed text takes it) and shows 0 for spacing that a cell takes from the table's own
      list style or the presentation defaults.

- [ ] **P2** Format Shape > Fill: the six kinds (no fill, solid, gradient, picture, pattern, slide
      background) are one shared section in all five bindings, and a slide background fill saves
      as `useBgFill`. Newly switched shapes and loaded solid or gradient background fills follow the current slide background live.
      Gradients offer a theme-coloured Preset gradients gallery (30 presets, stop luminances our
      own construction, not measured), Linear, Radial, Rectangular and Path types, a Direction
      gallery (eight angles; centre and corner `a:fillToRect` focus) and per-stop Brightness
      saved as `lumMod`/`lumOff` on the stop colour (theme stops stay `a:schemeClr`). Picture fill
      has Stretch or Tile (standing in for the "Tile picture as texture" checkbox) with stretch
      offsets (`a:fillRect`) and tile Offset X/Y, Scale X/Y, Alignment and Mirror type (`a:tile`),
      drawn on the slide and saved for new shapes and loaded shapes switched to a picture
      (`shape-fill-edit-save.test.ts`, `shape-fill-*-fields.test.ts`, each binding's Fill tests).
      A loaded picture-filled shape opens as a picture element, and the section now shows and edits
      that element's tile and stretch offsets (`picture-shape-fill.ts`); a shape whose fill comes
      only from its theme style saves a switch to a picture (`shape-fill-edit-save.test.ts`).
      Choosing another picture file in this section replaces that element's picture and keeps its
      tile, offsets, crop and effects (`picture-shape-fill.test.ts`). Open: an address typed there
      changes nothing on such a shape, since only a file can be embedded; what PowerPoint itself
      keeps on this command and the preset gradients are not compared with PowerPoint.

- [ ] **P2** Stretched slide background pictures honour positive source `a:srcRect` insets or
      separate signed stretch destination `a:fillRect` insets in all five bindings. Both synthetic
      embedded-picture decks match PowerPoint 16 build 20625 on open and after a Save round trip,
      including the uncovered margins of the destination
      (`e2e/pptx/slide-background-source-crop.spec.ts`). The shared CSS path also draws a
      translated full-size destination when the stage has its logical dimensions. For a
      non-tiled picture, a standalone fixed multiplier (`a:alphaModFix`, 0–100%) scales
      the source alpha over the slide's opaque background, without fading foreground shapes.
      Signed source insets with an unchanged destination leave the outsets unpainted,
      as in PowerPoint 16 on open and after save. Cropping a source and stretching it into a
      destination that contains the slide also matches PowerPoint on open and after save.
      Source insets or outsets together with destination insets, and tiles (`a:tile` scale, offset,
      alignment and mirroring), now share one CSS path in all five bindings
      (`slide-background-combined.ts`, `slide-background-tile.ts`, `slide-background.test.ts`); no
      PowerPoint
      comparison exists for them. Still open: `a:alphaModFix` above 100% (it needs a
      filter per pixel; an opaque picture looks the same), a source crop of a tile, mirrored tiles
      of a picture whose size is not known yet (they are right from the next drawing on, and never
      for a `blob:` picture whose size cannot be read), and the grid origin of tiles in shapes
      filled with the slide background until that size is known.
      The picture's colour effects (duotone, grey scale, colour change, brightness and contrast,
      ...) are baked
      into the picture when the deck loads, for a picture the slide, layout or master sets itself
      (`p:bgPr`) and a theme picture reached through `p:bgRef` alike, so every binding and the PDF
      draw it recoloured and a save writes the original picture and effects. PNG, JPEG, GIF, BMP
      and TIFF pictures are; a recoloured animated GIF stands still on its first frame. Still drawn
      recoloured only by React: a picture the part sets itself in another format, or whose
      effects include one that cannot be baked (an artistic effect, for one); such a theme
      picture paints the flat `bgRef` colour everywhere.

- [ ] **P2** Save as PDF options: the dialog already offers Range (All, Current slide, Selection,
      Custom show, Slides from-to), Include hidden slides, Publish what (Slides, Notes pages,
      Outline, Handouts of 1, 2, 3, 4, 6 or 9 per page), Document properties, Document structure
      tags and PDF/A-2u, and "Save slides as pictures" goes through the same dialog (one picture
      per selected slide). Each box is checked end to end by
      `src/core/pptx/pdf-export/publication-options.test.ts` (properties write the deck title and
      author, tags write a `/StructTreeRoot`, PDF/A writes the XMP part and level and an output
      intent, and the report says when a standard font makes it level B and not conformant). Optimize for Minimum size is a checkbox in the dialog (pictures go to 150 ppi at drawn size,
      JPEG for opaque ones; covered by `pdf-vector-optimize.test.ts`). Still missing: "Bitmap text
      when fonts may not be embedded"; PDF/A is part 2 level U, not PowerPoint's ISO 19005-1.

- [ ] **P1** Editing while the rest of a deck parses. A deck of 40 slides or more now opens for
      editing in all five bindings as soon as the opening slide has parsed
      (`loader/progressive-open-session.ts` over the shared `createProgressiveDeckController`):
      arrivals fill only their own placeholder, on screen and in every undo state; a command that
      would change or copy an unparsed slide is refused with a notice; save, export, print and the
      host's `load` event wait for the whole deck; autosave idles; deck-wide commands wait, and Find
      follows the slides that arrive (see the completed list).
      Sections, custom shows, slide show settings, document properties, header and footer, view
      settings and recent colours come with the first slide and are not replaced at the end. When a
      load fails, a deck nobody changed closes with the error; an edited one stays open with its undo
      steps and a notice that it is incomplete, nothing saves over the file, and the notice writes
      the loaded slides to `<name>-incomplete.pptx` (`loader/incomplete-deck-copy.ts`), which is read
      back before it is delivered. A collaboration room is joined
      only once the deck is whole, and a deck opened to join a room, one marked final or
      password-protected against changes, and the headless building blocks still open whole. The
      tests are `*progressive*.test.ts` and `e2e/pptx/progressive-editing.spec.ts`. A refresh can
      recover the tab's early edits even after a failed load (see the completed list). While slides
      are missing, New Slide, slide layouts, the menus of held ribbon groups, recording and the
      deck-wide inspector cards stay unavailable, with a notice on the ribbon; a command of a dialog
      (Slide Size, Header & Footer, Set Up Slide Show) opens its dialog at the end instead of at once.
      A deck-wide command that waits for somebody to stop typing, after the last slide came, shows no
      progress line.
      An incomplete deck still has no downloadable copy when the package itself cannot be read back.

- [ ] **P1** Headless SVG export still leaves open: exact WordArt outlines (envelope glyphs are
      transformed text slices) and shaping across glyphs in them, WordArt with vertical text, 3-D,
      effect overlays, the inner shadow and reflection of a chart and SmartArt text in reflections
      (both reported), lines inside the edge of a shape (`algn="in"`), the black borders of tables
      without a style, double lines in table styles, table rows that look one line too low in a
      font without measured widths, and JPEG XR pictures. The PDF also has gaps with Syriac and N'Ko
      letters (in order, not joined), shapes whose text has characters no font has, a tiled picture
      in a table cell (left out with a note), the shadow of groups with see-through pictures and
      arrow heads in scaled shadows. EMF and WMF pictures are drawn as pixels, not as vectors.
      Pictures that fill text are drawn, stretched over the line of text (not compared with
      PowerPoint) or tiled; the text of a table cell in a file has only its plain colours there, as
      in the editors, because the loader reads no gradient, pattern or picture fill of a cell's
      runs (`table-cell-runs.ts`; a save keeps them). Glow, soft edges, blur, inner shadows,
      upright reflections, shadows of lines and text, compound lines, text columns, picture bullets
      and pattern text fills are drawn (`svg-effects.ts`), and an export stops at a time limit
      (`timeLimitMs`, five minutes by default) that is looked at between objects and inside long
      texts, so one slow object can pass it. The editors' vector print draws with the deck's context
      and pictures in all five bindings (`runPrintJob`), and captures only the slides that would
      lack something; `exportDeckSvgBlobs` draws files with the same context. A picture that
      several slides show is written once and repeated with a `<use>` across the pages' SVG roots,
      which no browser's print output has been checked for. A print captures the slides
      after two minutes of drawing, and past 64 Mi characters (captures counted) ends with a page
      that names the first slide left; notes and handouts have no such limit. A host's own `openPrintWindow` gets slides
      drawn inside the click, without table styles, field values and chart axes;
      `openPendingPrint` lifts that. The older per-slide file
      functions (`exportSlideToSvg` and the like) still know only the slide, and a file from them
      names the `blob:` addresses of its pictures. Of this, only
      vertical text, the placement of shadows and reflections, and the lines and fills of the "Light
      Style 2" and "Themed Style" tables were compared with PowerPoint. In the
      headless PDF, an equation with a character that neither a supplied font nor the standard
      Times and Symbol fonts have (script and double-struck letters, for example) is still written
      as its stand-in text. The editor keeps its own copies of the table style borders and
      line end sizes. In a right-to-left table all three (editor, SVG and PDF) put `a:lnL` on the
      physical left of a cell and mirror the `left` and `right` lines of the table style, which was
      not compared with PowerPoint. Stretched slide picture backgrounds honour `a:srcRect` and
      signed destination `a:fillRect` bounds in SVG, including an explicit full-slide stretch with
      no insets or crop. Transparency is preserved. The CLI embeds package-local background bytes.
      Tiled PNG, JPEG, GIF and supported Windows BMP slide backgrounds repeat with authored scale,
      alignment, offsets, flips and source crop at 96 dpi. Other image formats retain the fallback.
      The CLI tests cover BMP scaling, offsets and truncated input. PowerPoint 16 PNG and headless
      Chromium SVG rasterizations matched solid interior probes on scaled, offset, mirrored PNG test
      slides, with and without a source crop.
- [ ] **P3** A JPEG that Exif turns on its side or upside down: PowerPoint's Insert Picture turns
      the shape and leaves the pixels as stored, while the viewers insert it unturned and let the
      browser turn the pixels, so PowerPoint shows a saved one unturned. Whether the viewers turn
      one that PowerPoint saved twice is not checked.
- [ ] **P3** Change Picture keeps a BMP or WebP as a PNG without its resolution, so a later Reset
      Picture & Size takes it at 96 pixels to the inch. PowerPoint's From a File dialog itself is
      not measured (the rules were measured with Change Picture from the clipboard).
- [ ] **P3** In a right-to-left paragraph PowerPoint keeps a sign at the end of an English run at
      its right; the viewers, SVG and PDF put it at the left.

- [ ] **P2** A headless object model shaped after the public PowerPoint JavaScript API
      (`RequestContext`/`load`/`sync`) covers slides, layouts, shapes, text ranges, table cells with
      borders and margins, adjustments, tags and custom XML, one undoable step per sync
      (`docs/pptx/packages/object-model.md`), and `pptxTools` has the matching tools. Its tests are
      `object-model.test.ts`, `object-model-identity.test.ts` and `object-model-export.test.ts`
      (`exportAsBase64` of one slide). Still open: selection, events, images of slides and shapes,
      exports of several slides, links in table cells and on hover, border transparency, and the
      connection to add-ins in the editor.

- [ ] **P2** Customization hides single ribbon controls by id (`ribbon.hiddenButtons`) and puts host
      UI in their place (`ribbon.controls`), and `dialogHooks` gives the hyperlink and Print dialogs
      draft, validate and apply hooks, in all five bindings (`dialog-hooks.test.ts`,
      `e2e/pptx/ui-regions.spec.ts`). Open: the other dialogs have no hooks; title bar, Quick Access and
      phone toolbar buttons and entries inside a menu or gallery cannot be replaced one by one; a
      replacement cannot open the menu of the control it replaces.

- [ ] **P1** Remove Background is authored (automatic guess in a worker, keep and remove marks)
      and round-trips here, and desktop PowerPoint 16 opens and draws the result, but PowerPoint
      drops the `a14:backgroundRemoval` state when it re-saves the file (also with an `hdphoto`
      relationship to a PNG original), so the removal is not editable there; HD Photo originals
      are not re-edited.

- [ ] **P3** Insert > Audio > Record Audio: a clip that is too large for a shared session without media
      storage of its host (16 MiB in all, about six minutes; far less from browser to browser) stays with
      its author, and a recording that cannot be converted or inserted is lost
      (`web-components/clip-recorder.ts`).
- [ ] **P2** Recording a slide show keeps the voice and the time of each slide. Open: the camera is
      not recorded while the show runs, nor are the pen, the laser pointer and the moments of
      clicks; a free-form Cameo frame becomes a rectangle for its clip; the editors do not draw the
      icon of a sound, so a narration is not seen on its slide; two people who record the same slide
      of a shared session at once can leave two narrations on it. Nobody has listened to a recorded
      file in PowerPoint, nor to a sound of Insert > Audio > Record Audio (an ordinary embedded WAV
      file, up to ten minutes long).
- [ ] **P2** Start changes stay refused, with the reason in the Start field, for On Click and
      for the first effect of a triggered (interactive) sequence, for interactive sequences with
      more than one group or without the click group, wrapper, effect nesting, for nested
      `p:seq`/`p:excl` timing, wrappers or effects that start on a condition other than a delay,
      and After Previous after an effect whose length is not measurable (repeat until next click
      or end of slide). With and After Previous between the later effects of a triggered
      sequence's single group regroup like the main sequence
      (`native-animation-start-interactive.test.ts`); a second trigger click and nested
      containers are not guessed because no public source shows PowerPoint's structure for them.

- [ ] **P2** Ink Replay's per-point timing is lost after PowerPoint desktop saves the file again.

- [ ] **P2** Thin strokes: widths round to whole device pixels and horizontal, vertical and
      plain-rectangle strokes snap to the device grid like PowerPoint's export, every edge of a
      rectangle on its own, positioned from the file's exact EMU rounded to PowerPoint's 1/576
      inch master unit (`src/ui/src/pptx/render/device-pixel-stroke.ts`, `device-pixel-exact.ts`);
      measured exact against PowerPoint at 1280 and 1920 px wide. Lines without an `a:ln/@cap`
      now end flat like PowerPoint's (they were round). Group children snap too, by their absolute
      position (ancestor group origins from the exact EMU; `device-pixel-group.ts`; inside a
      rotated or flipped group they are not snapped); a group's connectors in React's static
      renderer now share the interactive connector's width and snap. Checked against PowerPoint on
      a synthetic group deck: 21 differing pixels at 1280 px and 144 at 1920 px (exact-tie rows),
      all five demos identical. Open: PowerPoint's export at other widths is not a function of
      the position (measured with 110 probe lines per axis: 1024 px wide is anti-aliased, 1366 px
      wide leaves about 24% of lines on a different pixel under the best fit, at 16:9 and other
      aspect ratios alike, so the 768/540 vertical scale is not the cause); we keep the 1280 and
      1920 rule there. Rotated, rounded and gradient outlines, compound strands and CSS borders
      are not snapped.

- [ ] **P3** Notes Page view moves, sizes and deletes the pictures and shapes of one slide's notes
      page, places the slide picture and the notes, adds text boxes and changes the text of a text
      box that holds plain text (`notes-text-box.ts`; each paragraph and run keeps its format), and
      has a zoom of its own; each edit is one undo step and is saved. The text of a box with a link,
      field, equation, bullet or line break stays as it is (the view says so), as does text in
      other shapes, and text typed there takes the format it stands in (the view has no formatting
      of its own). Tables, groups and charts are neither shown nor selectable. Pictures cannot
      be added. In a shared session the objects merge one by
      one, like those of a slide. When the notes part is not as this session last read it (another
      step of a save changed it), an object that was removed can stay in the file; a save warning
      says so (`SAVE_NOTES_OBJECTS_INCOMPLETE`). Of two objects with one id in a file, only the first
      can be changed; a change to the second is not saved. In a room made before notes objects were
      shared, two people who make the first such change at the same moment can lose one of them, and
      an older client that moves a slide drops its notes objects from the room. Master edits are not sent
      to the other people in a shared session; the Notes and Handout Master tabs have no Page
      Setup, Placeholders, Theme or Fonts groups.

- [ ] **P2** In a shared session Undo and Redo are off in every master view, with the reason on
      the buttons: master edits are not shared, so they cannot be undone there.

- [ ] **P2** View >
      Color/Grayscale (Color, Grayscale, Black and White) is a viewer preference that applies the
      print filter to the slide and thumbnails of the editing view; PowerPoint's per-object
      Grayscale and Black and White settings (`bwMode`) are kept in the file but not applied to the
      view. The public documentation only names the eleven values (Gray, Light Gray, Inverse Gray
      and so on): it gives no shades and does not say how PowerPoint's separate Grayscale and Black
      and White choices share the one attribute, so this needs measured PowerPoint exports first
      (checked 2026-12-22). Also, the pane thumbnails following the mode is not documented by Microsoft.

- [ ] **P3** Rehearse with Coach: no feedback on pronunciation or body language; the report cannot
      be saved; without speech recognition the pace is an estimate, for English only; the word lists
      cover English, German, French and Spanish; music or background speech can pass for the
      speaker; slides that Keep Slides Updated adds are not compared with what is said; phones have
      no command for it. It was tried with generated sound, not with a real microphone or a
      browser's own language pack.
- [ ] **P3** Slide show from the headless building blocks: React's and Svelte's canvas blocks draw the
      pen and ask about the ink, but have no end-of-show screen, Presenter View, captions or
      right-click menu in a show; React's does not advance on a click and asks for no full screen.
      Angular's show block has no Presenter View.
- [ ] **P3** Slide show: Escape on the question about ink keeps the ink in every PowerPoint viewer.
      What desktop PowerPoint does there has not been measured.
- [ ] **P3** PowerPoint Undo and Redo leave the selection as it was in a master view and in a shared
      room; desktop PowerPoint has not been measured in a master view.
- [ ] **P3** Designer: no icons, stock pictures or layout switching; no ideas for several selected
      slides, for slides with drawn shapes or while someone else is on the slide; it does not open
      by itself. A list turned into SmartArt loses its per-paragraph animation, and diagram parts of
      a replaced idea can stay in the file after an autosave.
- [ ] **P3** Keep Slides Updated: in a shared session an audience window that is open keeps the
      slides it was opened with, and the Update Slides button is only visible while the slide show
      toolbar is.

- [ ] **P2** Effect DAGs (`a:effectDag`): siblings, blends and offsets are painted by a filter graph
      (see the done list). Not painted as written, and listed per shape in
      `effectDagApproximations`: the scale and skew of `a:xfrm` and of an outer shadow, `a:effect`
      references to only the fill, line or children, `a:fill` and overlays that are not one solid
      colour, `clrChange`, `alphaInv`, `alphaOutset`, preset shadows, a reflection inside a chain
      (it mirrors the finished picture), and `alphaRepl` after a soft edge, shadow or glow (it
      multiplies the alpha there). One list of effects is painted instead of the graph, and listed,
      for lines, connectors, arcs and brackets, for a shape with 3-D formatting or effects of its
      line, and for a graph that is too much work (more than eight blurs, glows and soft edges, or
      too large for the size of the shape). Not listed: a DAG with the same effect twice around
      another one loses that order, because the object tree groups elements of one name (also when
      it is saved); `alphaRepl` leaves a translucent fill translucent; and an open custom path with
      arrowheads, a clipped shape that cannot be drawn unclipped, and a shape whose size on the
      slide (after resizing, or from its layout) is too much for its graph paint the list. The graph
      filter covers the text of the shape too. Editing an effect, also in a shape whose DAG one list
      paints, replaces the DAG by an `a:effectLst`: it keeps one effect of each kind and a
      one-colour overlay, and drops chains, further effects of a kind, blends, offsets, references,
      alpha masks and colour operations (grayscale, duotone, luminance, hue, tint, alpha). Undo
      brings the DAG back. The painting work is bounded per shape, not per slide, so a slide with many
      such shapes can still paint slowly. An edit of a group's own effects (`groupEffectStyle`) is not
      saved: the group keeps the effects of the file. SVG and PDF exports without a browser always
      paint the list and warn about it. Morph fades between two graphs instead of moving their layers, and video posters do
      not paint one. DAGs of text runs are kept, not painted. No committed deck holds an effect DAG,
      and nothing was compared with PowerPoint output.

- [ ] **P2** A non-rectangular shape with a 3-D bevel, extrusion, material, light or turned camera
      still loses its outer shadow and glow (a clip-path cuts them off). One whose line has a shadow
      or glow of its own now keeps the shape's shadow and glow, and a front camera alone no longer
      counts as
      3-D (`silhouette-effects.test.ts`); the shadow and glow of such a line are still not
      drawn on a clipped shape. Solid, unfilled, gradient, pattern and picture shapes (and their
      inner shadow) paint them as a shape-following filter
      (`src/ui/src/pptx/render/silhouette-effects.ts`; the fill of a gradient, pattern or picture
      is a clipped child layer, `silhouette-fill-layer.ts`). A morphing shape of that kind keeps
      its shadow and glow (its fill path morphs, `morph-shape-carry`) and now dissolves them the
      way PowerPoint does (`morph-effect-silhouette`): the arriving filter carries both ends'
      layers, scaled into its frame and summed, at `1 - p` and `p` of the morph's eased progress
      (a registered `--pptx-morph-p` property the carry keyframes animate; every painted copy of a
      slide has its own filter ids, `svg-id-scope`, so the CSS-driven opacity resolves in the copy
      that paints it). All five bindings agree exactly on a triangle to star shadow morph (1.79
      mean abs diff against PowerPoint at 50 %, from 2.31). Under a ghost only the incoming end
      fades in (the ghost carries the outgoing one); a pair that is not carried keeps full
      strength. Static silhouette
      shadows match PowerPoint within 0.4 to 0.9 mean abs diff (hollow ones included); hollow shadows
      at a 20 pt or larger blur read about 12 % too dark under the bottom edge only. In-place text
      editing in a text-bearing silhouette shape works in all five demos (click places the caret,
      typing edits); Angular's textarea editor ignores the click position, for plain shapes too.

- [ ] **P2** `a:path path="shape"` gradients: presets scale their outline about the focus and
      block arrows, other listed presets and every freeform paint the circle to the farthest corner
      (measured on 132 presets, 14.1 to 2.9 mean abs diff; the freeform SVG paint also draws true
      circles and `scaled="0"` angles). Still approximate: the ring presets (donut, frame, blockArc,
      noSmoking, chord, funnel, circular arrows, math divide and not-equal, tabs) and the
      multi-face presets (cube, can, bevel, magnetic disk, drum and tape), whose faces
      PowerPoint shades with their own fields.

- [ ] **P2** Preset geometry that still differs from PowerPoint 16 (measured with
      `Slide.Export` of every preset at a non-square aspect, default and adjusted, against
      `evaluatePresetShape`): the leader line of the line callouts whose COM default adjustments
      differ from the saved XML. `swooshArrow` (guide chain), the `actionButtonHelp` question
      mark (elliptical arcs) and the scroll curl swirl are closed in `fix(geometry)`. `leftCircularArrow` with a positive `adj2` (PowerPoint writes it modulo a turn) is
      pinned to the head angle 0 as the specification does. Closed in `fix(geometry)`:
      star4-star10, pentagon, heptagon, decagon, dodecagon, the math operators, the three tab
      shapes, braces and brackets, moon, heart, cloud, lightningBolt, wave, doubleWave, the arc
      family (visual arc angles), five multi-headed block arrows, smileyFace, can, cube, bevel,
      diagStripe, nonIsoscelesTrapezoid, circularArrow, leftCircularArrow,
      leftRightCircularArrow, ribbon, ribbon2, ellipseRibbon, ellipseRibbon2, leftRightRibbon,
      verticalScroll, horizontalScroll, funnel, irregularSeal2, flowChartMultidocument,
      flowChartMagneticDisk and the glyphs of the twelve `actionButton*` (flat face plus
      darken, darkenLess and lighten sub-paths; the binding-local glyph overlays are gone).

- [ ] **P2** WordArt Transform, remaining gaps measured against PowerPoint 16: the arch frame
      offsets (`ARCH_FRAME_INSET`) fit Arial 32 pt and drift by up to 4 px for other sizes and
      fonts (the drift is not explained by ascent, cap height or text width: Times New Roman
      needs none at 24 and 48 pt, Arial 6 px at 48 pt); Circle with several lines sits about
      10 px further out than PowerPoint's; Button with two or three lines is a top arc, a flat
      middle line and a bottom arc in PowerPoint, drawn here as a stack; Double Wave 1 and Wave 4
      end the top and bottom ink independently either at the box edge or one ~9 px piece short
      (chaotic in the adjust: 6000 and 6500 full, 6250 short at both ends, not a function of the
      path's x range or length), Inflate, Deflate and Can Up keep a residual of 6 to 8 grey levels
      from heavier glyph weight in PowerPoint's warped text rather than placement (edges fit a
      linear ink-normalised map within 2.5 px), and Circle Pour reads its text length slightly
      short of the loop.

### Ribbon

- [ ] **P1** PowerPoint Insert still lacks stock 3D assets, desktop OLE activation and link-to-file
      (a page does not know a file's path; it needs a host that supplies one). In previews of a
      Word document or Excel worksheet, EMF pictures still appear as gray frames. Unsupported or
      damaged pictures in a presentation preview can still appear as placeholders.

- [ ] **P2** Word, Excel and PowerPoint, Insert > 3D Models: FBX is not read (the picker says so).
      In a 3MF, composite and multiple properties, beam lattices and slices are left out (a file
      that requires an extension not read is refused), as are the texture maps of an OBJ other than
      `map_Kd` and the colours some programs add to an STL. The picker says something is missing,
      except for `map_Ka` and for STL colours written without a `COLOR=` header, which it does not
      detect. A GLB whose scene is not centred on its origin is scaled to the camera but not moved
      to it (`preTrans` stays 0). A GLB whose mesh is placed by joints (a rigged figure) is not
      scaled either. How desktop Office shows a converted model, and its own choice of
      unit and up axis for OBJ, STL and PLY, which name neither, are not measured.

- [ ] **P1** Native embedded Forms objects and signed-in Forms management in PowerPoint, and
      Microsoft 365 workbook response synchronization in Excel.

- [ ] **P1** Still open: the CDN Office.js script (the bridge is a custom protocol), requirement
      sets beyond Selection and TextCoercion 1.1 in the bridge (the headless PowerPoint object model
      reports `PowerPointApi` 1.1 when its host creates presentations; 1.2 waits for inserting
      slides from decks of another size, with embedded fonts or custom table styles), a PowerPoint selection bridge, ExecuteFunction
      (function commands), commands placed on built-in Office tabs, identity and SSO, content
      add-ins, and full XSD and JSON Schema validation (see `docs/suite/office-addins-plan.md`).

- [ ] **P3** SmartArt Format's shape-geometry commands (Change Shape, Larger, Smaller, Width,
      Height) stay disabled for a diagram of a file that has no drawing part (a save has nowhere to
      keep an edited shape), and for a node whose shape cannot be told from another's (empty or
      repeated words where the layout draws more shapes than nodes). The edits are kept in the
      drawing part only, so a later change of the diagram's text or layout drops them. The canvas
      fits a drawing to the bounds of its shapes, so a shape grown past the others rescales the
      picture instead of reaching out of the frame.

- [ ] **P3** Insert > Equation always adds a box to the slide: with the focus in the speaker notes,
      a new equation is added there with Alt+= only (`render/notes/notes-equation-edit.ts`). In a
      shared session an equation a co-author sent is saved without what is not part of an equation
      (`src/core/math/plain-equation.ts`); the room keeps it whole. The plain notes field finds an
      equation again for 100 steps of its undo, and for what was copied in that field last; an
      `[Equation]` copied there and pasted elsewhere is text. In LaTeX a script after the body of a
      sum is put on the whole sum (`\sum_{i=0}^{n} i^2` is saved as the square of the sum,
      `math/latex-omml-structures.ts`), the columns of `cases` stand without a gap between them, and
      `\widehat` is written as text; Word has the same three.

- [ ] **P3** A new or changed equation is saved as `a14:m` in the paragraph, in a part that says
      `mc:Ignorable="a14"` (PowerPoint 16 opens it, see the completed list). PowerPoint itself puts
      the whole shape into an `mc:AlternateContent` with a picture of it as the fallback, which is
      not written: an application that does not know `a14` shows the text without the equation.

- [ ] **P3** MathML pasted from a web page is an equation in the slide, a text box and the notes.
      Open: the text editor of a slide closes over an equation, pasted or not, and the text beside
      it is then only changed from the panes. A box or a strike on part of a formula is saved but
      not drawn here; spaces set by `mpadded` and the size and colour of single signs are left out.
      Word and Excel do not read MathML yet (`src/core/math/mathml-to-omml.ts` is there for them).
      Whether the Paste button, which reads the clipboard itself, gets MathML from each browser is
      not checked.

- [ ] **P3** What a PowerPoint element pasted from another file still leaves behind, in all five
      bindings. A notice names what was left out (`src/core/pptx/core/carried/`). Still open: a
      slide link or zoom to a slide of the other file, a clip over 100 MiB, workbooks and the
      original parts of an element over about 12 MiB, the theme of the other file, and the click
      sound, which plays after the next open. In a shared session what does not fit the room's file
      budget stays behind too, and a person on version 3.0.0 cannot save while a pasted picture,
      chart or object is on a slide. In a shared session the custom style of a pasted table stays
      with the person who pasted it (a notice says so). Paste Special always uses the viewer's own
      copy, also when something newer was copied elsewhere. Slides copied inside the slide sorter
      are forgotten when another file is opened.

- [ ] **P3** A PowerPoint element pasted from another browser window arrives as its text or picture
      in Firefox and Safari, which have no web custom clipboard formats, and everywhere for clips,
      embedded objects, zooms, 3D models, GIF, EMF, WMF and TIFF pictures, elements with a link to
      anything but the web or a mail address, and charts whose workbook or formulas refer to other
      files. The custom style of a table stays behind, with a notice. Paste Special does not take
      elements from another window while something was copied in this one.

- [ ] **P2** Picture Format: Compress leaves an EMF or WMF as it is (what PowerPoint does to one
      is not measured, and cropped areas of a vector picture are not deleted), and leaves an
      animated GIF or WebP alone so that it keeps moving. Compress of a TIFF writes a PNG or JPEG.
      Picture Layout has no live hover preview on the slide and picks the layout in a
      dialog rather than a ribbon dropdown.

- [ ] **P3** Table drawing and effects still missing: a table's reflection in Firefox,
      which has no `-webkit-box-reflect` (inner and perspective shadows are now offered in Table
      Design > Effects and drawn on the table frame in `table-effects-gallery.ts` and
      `table-style-shadow.ts`). A table made with Draw Table outlines itself in literal black,
      where PowerPoint 16 writes the theme's `tx1` (they differ only in a theme with other text
      colours). From the Insert tab the tool draws one table with the 1 pt black pen. Whether a
      drag of PowerPoint's Eraser removes several edges is not established (a synthetic drag
      removed none); ours removes each edge the drag runs along.

- [ ] **P3** Table Design > Shading differs from PowerPoint in these ways. Picture takes PNG, JPEG,
      GIF and BMP files; every
      filled cell holds the picture's data, so all cells together take 24 MB of it and a larger file
      is refused with a notice. More Gradients is the Inspector's gradient fill. PowerPoint's
      More Colors dialog (Standard and Custom tabs, transparency) is the browser's colour dialog. A see-through picture fill in
      a cell is drawn opaque in Firefox, which has no CSS cross-fade, and so is a tiled one before
      its pixel size is known.

- [ ] **P2** Convert to SmartArt leaves out 51 of the 176 built-in layouts, because this engine
      draws them unlike PowerPoint (`text-layout-offer.ts`; `text-layout-drawing.test.ts` measures
      every layout and fails when the list is out of date, last measured 2026-12-29 with a plain and
      a two-level list in a 640 by 360 pixel frame). They can still be picked in SmartArt Design >
      Layouts, where they draw with those faults. `engine-first-allowlist.ts` is still to be
      measured again after the engine changes of 2026-12-23. By what is wrong:

      - Capped by the definition itself, so Office leaves items out too (21; they stay excluded):
        Arrow Ribbon, Balance, Basic Radial, Circle Relationship, Converging Radial, Counterbalance
        Arrows, Diverging Radial, Gear, Hexagon Radial, Nested Target, Opposing Arrows, Opposing
        Ideas, Phased Process, Plus and Minus, Radial Cluster, Radial Cycle, Radial Picture List,
        Radial Venn, Reverse List, Table List, Titled Matrix.
      - Words too small in the measure (7): Alternating Picture Circles, Picture Frame, Picture
        Grid, Snapshot Picture List, Spiral Picture, Theme Picture Alternating Accent, Theme Picture
        Grid.
      - An item under another shape (7): Accented Picture, Continuous Arrow Process, Cycle Matrix,
        Increasing Arrows Process (words the measure takes for covered; ours are also centred where
        Office's are left aligned), Picture Organization Chart, Vertical Box List, Vertical Chevron
        List.
      - Words too small or cut off (7): Captioned Pictures, Circular Picture Callout, Icon Circle
        Label List, Numbered Linear Arrow Process (also without its numbers), Picture Accent
        Blocks, Vertical Bracket List, Vertical Circle List.
      - Organization charts and hierarchies laid out unlike Office's (2): Horizontal Labeled
        Hierarchy, Name and Title Organization Chart.
      - An item left out or drawn twice (1): Radial List.
      - Passes the measure but looks unlike Office (6): Circle Process (rings cover words),
        Descending Process (words hidden), Diverging Arrows (words past the top arrow), Meet The
        Team and Meet The Team Oval (items wrap where Office keeps one row), Picture Lineup
        (narrower, words wrap).

      Vertical Chevron List's literal spacer shrinks with its items in Office while Basic Chevron
      Process's does not; the engine tells them apart by the rule on the items' length, a reading
      of two files that needs a third. A text box much smaller than 640 by 360 pixels, or a longer
      list, can still give very small words.

- [ ] **P2** SmartArt text boxes and panels (`src/core/diagram/engine/label-paint.ts`, wired into
      both the per-point engine and the legacy family interpreter via `applySmartArtRoleColors`,
      with `themeLightColor` resolved through the slide master's `p:clrMap` `bg1` slot):
      how far one sees through a panel is still the default definition's.

- [ ] **P3** Convert to SmartArt: a text box with an equation or more than 300 paragraphs is
      refused, and text inside a group is not converted. PowerPoint's short gallery in front of the
      full picker is not offered: which layouts it holds needs measuring. A build by paragraph
      becomes one effect, and a threaded comment anchored to the text box stays on the slide with
      its anchor still naming a shape.
- [ ] **P3** A slide link in the cached drawing of a diagram PowerPoint saved names no slide (its
      `r:id` is empty; the data part has it), so clicking it in the drawn diagram does nothing.

- [ ] **P2** Review: Restrict Permission. (Thesaurus and Translate need a host's proofing provider,
      see the shared Proofing line.) (Home > Align Text is done: Top, Middle and Bottom, each plain
      or centred, written as `a:bodyPr` `anchor` and `anchorCtr` on shapes and as `a:tcPr` `anchor`
      and `anchorCtr` on the selected table cells, in all five bindings;
      `ribbon-galleries/align-text-gallery.ts`.)
- [ ] **P3** Review: the rest of PowerPoint's view of others' changes (the marks on thumbnails, Show
      Changes and Mark All as Read are done). PowerPoint outlines the changed objects on the slide
      with who and when, and says on reopening who changed the presentation; we do neither. Show
      Changes does not list deleted or moved slides. Slides are marked only in a shared session, not
      for a file somebody else saved. A person's own changes made on another device are marked, and
      a room filled anew with the same deck can mark slides that did not change.

## Visio

The target is current Microsoft 365 Visio (ribbon, tabs and behaviour, decided 2026-10-30); the
installed Visio 16 build is used to check that saved files open without repair.

### File format and model

- [ ] **P2** Large drawings open and can be edited, with limits Visio does not have (measured in
      Chromium on 2026-12-28 with generated pages). A drawing opens read-only with more than
      320 MiB of XML, 400,000 ShapeSheet cells or formulas that would not fit the 480 MiB of an
      edit (`memory-budget.ts`), or 20,000 shapes on one page (`edit-shape-limit.ts`). A flowchart
      of 12,000 shapes with glued connectors and a page of 20,000 plain text shapes can be edited.
      An edit at that size takes two to five seconds, as the page is read, saved and drawn again in
      full; one that takes over 15 seconds is stopped, and one that would take the drawing past
      these limits is refused; typed text is kept. The browser frees the old page late: while
      editing, that flowchart took 2.0 to 2.5 GB of memory and the plain page 3.1 to 3.4 GB, and
      each more tab as much again. Order, group, layer and
      data edits and renaming a page copy the pages and are refused on that flowchart. A page draws
      at most 60,000 groups and paths, 30,000 plain shapes (`render-svg.ts`), and lays out a limited
      amount of text (a page of 8,000 labelled shapes shows about 4,200 of its labels); the status
      bar says what is left out. SVG export and print refuse a page whose SVG could pass 16 MB,
      already one of 2,000 formatted and labelled rectangles (`export-svg.ts`). A page of 28,000
      labelled shapes takes up to 20 seconds to open and about four to zoom, on the main thread.
      Firefox and Safari report no heap limit, so they stop at about 10,000 shapes.

- [ ] **P1** Formulas that still stop an edit. What was closed is in
      [parity-done.md](parity-done.md) (formula followers, guarded redirects, `BOUND` and `SETATREF`).
      Refused, with the reason:

      - A cell that follows the edit by formula on another page, on the page sheet when the edited
        shape is a stencil shape or is formatted, or inside a group of the page that holds stencil
        shapes.
      - A follower that is a connector, a container or a member of one when its place would change, a
        line glued inside a stencil shape to a part that follows, shapes that follow each other in a
        circle, and a follower whose formula this editor cannot evaluate or that cannot be merged with
        its master.
      - A follower that takes a point, an angle, a path or the text of the edited shape (`PAR`, `LOC`,
        `LOCTOLOC`, `LOCTOPAR`, `ANGLETOLOC`, `ANGLETOPAR`, `PATHLENGTH`, `POINTALONGPATH`,
        `PATHSEGMENT`, `ANGLEALONGPATH`, `NEARESTPOINTONPATH`, `TEXTWIDTH`, `TEXTHEIGHT`) when what
        these follow unnamed changes, and one that uses `EVALCELL` with arguments or an unknown
        function. Between two shapes without a master, a move, turn or flip goes through and the
        point or angle keeps its old value, with the `FORMULA_STALE` notice.
      - The cells of the edited shape itself that take a point, an angle or a path of it, and data
        cells (`User`, `Prop`) of it that no formula here can work out, keep their old value, with the
        `FORMULA_STALE` notice. The notice names what follows them on the same page, but not a formula
        on another page or one that only a master defines. Resizing a master in a stencil that is open
        by itself gives no notice, since that editor has no place for one.
      - A control handle drag, a shape action, a Behavior change and a deleted ShapeSheet row do not
        work out other shapes that read them, also through a lookup. Deleting a shape that a stencil
        shape reads is refused.
      - A `CONTAINERSHEETREF` or `LISTSHEETREF` lookup on a shape in several containers, with a
        category that differs only in case, with a computed number, or for the container of a
        container (nothing was recorded for these), when it names a cell the edit changes.
      - A move or resize of a shape without a master when a stencil shape on the same page takes the
        changed cell from a lookup (`CONTAINERSHEETREF(1)!Width`), whichever container it finds.
      - A move when both pins are guarded, where Visio changes nothing, and a request to move only
        the guarded axis.
      - A `SETATREF` to the transform or format of another shape or to another page. A format cell
        or page setting can target only a `User` or `Prop` value of the same sheet, and two
        settings that share a target through set expressions are refused.
      - `BOUND` and `SETATREF` on a local pin (Visio keeps the local pin and moves the side that
        should stay) and on the format of a stencil shape; a line move that a limit would shorten
        and an angle limit below zero.
      - A container or list that the editor moves itself refuses both functions on its members (Visio
        moves members only from its own window, so nothing was recorded).
      - A resize when a size, pin or local pin that keeps its formula cannot be proven to still hold
        (`edit-resize-paths.test.ts`), and stencil geometry that cannot be evaluated.
      - Moving the swimlane list or phase list of a cross-functional flowchart, because a formula may
        read its master pin (`edit-master-move.ts`).
      - A text range whose format another cell reads, and a formula that reads a line, fill or text
        cell which a stencil shape has from a style of its own.
      - Formatting on a page with a formula that names the format of a later run (`Char.Size[2]`),
        which Visio works out.
      - Bold, italic or a line or fill colour on an org chart position, whose text size formulas
        (`User.CharResize`) read the formatted text. Visio takes bold
        and a line colour there.

      Saved without working out the lookup: an ordinary container that is resized keeps the value of
      an ordinary member's `CONTAINERSHEETREF(1)!Width` with a `FORMULA_STALE` notice. Change Shape on
      a container, and text that makes a container grow, do not look for such members and give no
      notice.

      A text field whose value follows an edit is saved with its new words. With a picture that is not
      known here it keeps the old words until Visio opens the file.

      An axis that a move leaves in place keeps its formula, as `Selection.Move` does in Visio, where
      `SetCenter` drops it. A cache kept with `FORMULA_STALE` stays out of date until Visio
      recalculates.

- [ ] **P2** Visio fills and shadows that still differ from Visio 16
      (`fills-shadows-native.md` and `shadow-kinds-native.md` have the recorded behaviour). The
      inner shadow of a theme (`innerShdw`) is not read. A PDF made where there is no canvas leaves out
      inner shadows and the shadows of pictures. The shadow of text in perspective uses one matrix,
      so it can narrow differently from the one in Visio.

- [ ] **P2** Theme looks that still differ from Visio 16 (`theme-paint-native.md` has the recorded
      behaviour). A line gradient with a direction is recorded from cells of the shape
      (`gradient-kinds-native.md`), not yet from a theme that has one. Beside a fill gradient that
      stays upright (`RotateGradientWithShape` 0), Visio repeats the colors of a line gradient from the
      corner of the page (`line-gradient-ends-native.md`), and here it turns with the shape. Beside any
      fill gradient, a line with arrowheads spans its colors over the part that is left between them in Visio, and
      over the whole outline here (`line-gradient-arrows-native.md`). The Format Shape pane reads the theme of a group
      member from the page, not from its group. Visio paints its own
      themes (scheme IDs below 60) from built-in copies: the background color of a hatch that a
      shape sets over such a theme is a guess (`approximate-theme-background`), and a drawing whose
      theme part was changed or left out looks different. A drawing made by an earlier version of
      this app shows its theme here, but in Visio only after a theme is picked again.

- [ ] **P1** Legacy `.vsd` is preview only (no groups, masters, styles, connections, layers or
      text formats: vertical text, overlines, underlines and strikethroughs, double ones too, are drawn as plain
      horizontal text; no conversion or editing). `.vdx` opens as a read-only preview
      (`src/core/visio/load/vdx.ts`): it is converted to a temporary package with its pages,
      masters, style sheets, layers, connection points, groups, connects, text and bitmaps, from
      stored values, with a `legacy-vdx-preview` notice; it cannot be edited or saved, and
      embedded objects other than bitmaps and the VBA project stay in the original file. The Open
      dialog does not offer `.vss`: a stencil holds masters, which the `.vsd` reader does not read.

- [ ] **P1** Edit Master changes a group or a selected member's text and formatting. Supported
      top-level instances follow a master resize, including their glued endpoints. Adding a
      supported instance as a new master merges local overrides into its template. Native reopen,
      editing geometry in a drawing window, resizing individual members and resizing nested
      instances remain open. Built-in masters lack Visio's Resize with Text and Properties actions, the Subprocess, Can,
      Cube, Cross and rounded-rectangle handles and the Off-page reference appearance actions.

- [ ] **P1** List items snap into place after a drag: members follow the list's
      direction, alignment, spacing and margin (`edit-list-reflow.ts`, `edit-ordered-list.test.ts`)
      in the same undo step, glued connectors follow, and the frame closes up around the items. Lists
      turned by anything but half a turn, and lists whose members are nested containers
      or refused by the move rules (locks, formulas), only change order and membership; through COM, Visio
      16 loses the items of such a turned list. Lists and
      containers with required or excluded categories are edited like any other, and a shape joins
      only when its own or its master's categories meet them
      ([Microsoft's description](https://techcommunity.microsoft.com/blog/microsoft_365blog/custom-containers-lists-and-callouts-in-visio-2010/237586);
      `container-categories.test.ts`). Shapes that are members
      already stay. Open: how far inside a list a shape must be dropped to join it, where a drag puts
      it, and whether a drag reorders a locked list without `msvSDListNoReorder` (Visio's COM call refuses
      that, so the order is kept here): only the pointer shows those. Where a list goes when its last item leaves
      was not recorded either.

- [ ] **P1** Visio Insert > Object now embeds a local macro-free DOCX, XLSX or PPTX as an icon. The
      suite saves edits back to a direct attachment in the same drawing revision. Missing or
      unsupported previews use a file icon. Native reopen of an embedded document and edit-back
      remain unverified. In-place activation, Convert, links and binary OLE editing remain open. A
      saved WMF or EMF preview is drawn, but shows the file icon when it is damaged, passes the
      limits for a drawing or takes too long. With the fonts of the host, previews are drawn again
      on every edit. An SVG is not turned into grouped shapes as Visio does, and desktop Visio drops
      the kept SVG when it saves. Only an EMF of classic vector records can be inserted; a WMF, an EMF+
      or an EMF with text or bitmaps cannot, though a saved one is drawn.

- [ ] **P3** Lines that still differ from Visio 16 (`line-outlines-native.md`): where a compound line (double,
      thick and thin, triple) folds sharper than 60 degrees, its strands cross in Visio and stop at each other
      here; an arrowhead on an arc about as short as itself is up to six degrees off; the compound type of a
      line in a theme is not read; and the dashes of a closed outline with a line gradient are joined at its first corner,
      where Visio leaves a notch. Arrowheads follow Visio's SVG export; its PNG export has a disc in place of the ring
      of 35 to 38, other sizes for 8, 23 and 42, and cuts a line of several segments back at its end
      (`line-gradient-arrows-native.md`). The arrowheads of a closed outline without a fill have the plain color of
      a line with a gradient, which was not measured.

- [ ] **P2** Glows and reflections of groups that still differ from Visio 16
      (`group-effects-native.md` has the recorded behaviour). On the page and in its PNG export, not in
      its PDF, a group with `DisplayMode` 0 vanishes with its members when it has a glow, a reflection or
      the shadow of all it draws; here its members are shown without the effect, as in Visio's PDF. A
      member hidden by its layer comes back when its group has such an effect; here it stays hidden on
      purpose. The glow of a shape turned in 3-D is as wide as a flat one's before it is turned; Visio
      has two widths, a tenth more or a quarter less, and what chooses between them by size and angle was not found
      (`line-glows-native.md`). Between extended caps Visio's PNG export starts the
      dashes of a line elsewhere than its PDF; here they start as in the PDF. Two glows
      inside each other can lie a pixel off, since Visio rounds to whole pixels. The effects of a page may paint 20,000
      weighted square inches and repeat 20,000 nodes (`src/core/visio/ui/effect-budget.ts`); past that a
      glow or reflection is left out and the shadow of soft edges is hard, with a notice; the soft edges of the shapes themselves are not limited. Soft shadows take their share of
      that first, at most half. Within a glow, more than some thousand letters, or fewer if the glow is
      wide, glow as lines and not as letters, and so do pictures of many parts as their frame. In a PDF,
      a glow around text in a font the host supplies surrounds the whole box of a picture next to it, and
      past 200 effects with pictures or text on a page the rest are simplified: the glow of a picture
      follows its box, that of text is uneven, and a blurred reflection stays sharp, with a notice.

- [ ] **P3** Outlines of Visio shapes that still differ from Visio 16 (`outlines-native.md`,
      `hole-effects-native.md`): with a `Rounding` near the size of a NURBS, Visio can choose another arc
      at its end; the start of a periodic NURBS that is not cubic or has weights is sampled in other steps
      after a line; a NURBS with as many control points as its degree is left out, with a notice, where Visio
      draws a closed curve; a spline of `SplineStart` and `SplineKnot` rows with more than 256 control
      points (a `NURBSTo` row may have 512), and the curves past what those of a drawing may take
      together (`maxCurveWork`), are left out, with a notice; an arc right after an infinite line is a
      straight line here;
      a hole in a solid has no inner walls
      past 1,000 edges or 4,000 pieces between crossings in a shape, or once a page has compared 250
      million pairs of edges, with a notice. A solid that takes the solids of a page past 50,000 paths
      is drawn without its depth and contour, with a notice. In PDF, a custom pattern with soft edges is
      a picture, in which thin outlines and small dots can come out fainter than on the page. A polyline
      of more than 4,096 points, and those past 250,000 points of long polylines in a drawing, are left
      out with a notice. A page of long polylines whose
      outline is written more than once (a shape of several filled sections, or with a shadow, a glow or
      depth) can be too large (16 MB) for the SVG and PDF export.

- [ ] **P2** Patterns a drawing defines itself (`USE("name")`), measured against Visio 16
      (`custom-patterns-native.md`, `pattern-parts-native.md`), are drawn; what is left: a metafile or an object
      inside a pattern is not drawn, with a notice; on a shape with a bevel Visio bevels each part of a custom line, and each
      part of a fill where the shape is also turned, and here the line stays flat, with a notice, and the bevel of a turned
      fill shows no gaps; pictures of a pattern do not take the light of a bevel; the glow of a fill
      pattern with gaps surrounds the whole shape where Visio's follows the visible parts; repeats that carry a
      gradient of their own can show a hairline between them; a shape whose repeats would make its page too large to
      export keeps the plain line and fill, with a notice. Stencil previews show the plain line and fill.
      An ambiguous page name, a cycle or an unsupported function in a pattern formula leaves the plain
      line or fill with a notice. A theme lookup inside the text passed to `USE` or a condition
      that reads nonnumeric text can still lose the pattern. `ISERRVALUE` needs a direct cell reference.
      A Boolean cell without a saved unit can contribute a number to a name where Visio uses a word.
      At a sharp corner the repeats of a stretched or
      tiled pattern can overlap in another order; a stretched pattern does not start again at an arc line
      jump as Visio's does; along a `PolylineTo` row Visio draws no tiled pattern and runs a bent one past the
      end of the line, which was seen but not understood. Patterns cannot be created, edited or picked in the editor.

- [ ] **P2** 3-D shapes in Visio: what still differs from Visio 16 (`solids-native.md` has what is drawn and how it was
      measured). A turned group orders whole members, so intersecting solids can hide the wrong faces. Groups above
      400 members keep their drawing order. Clipping inside an opaque face (`solids-in-groups-native.md`) skips
      outlines that exceed the comparison budget. Translucent panels tint adjacent opaque inserts with a
      filled bevel and no line. Pictures, overlapping layers and partly transparent inserts can still differ.
      A group's turn uses the saved text box for wrapped, bulleted, vertical or mixed-format labels
      and for fonts without measured advances, so a label at the edge can shift the group. A line without a
      fill that can be seen through is half as wide in Visio; the dashes of a beveled outline around a fill start elsewhere
      and take no light of their own; the edges of a wire frame without a contour size have the fill's color here; and an
      arrowhead seen from behind has a faint line over it in Visio. Highlights on narrow bevels can be a few pixels off. The walls
      of the clear material 10 are up to 26 of 255 off, and clear shapes seen from behind were not measured. The
      triangles that a text or a picture in a perspective is shown in make small letters slightly uneven in Chromium. A page works out 16 million points of bevels, coarser ones the more there are, for
      8,000 bevels at most, and draws 50,000 paths of solids and converging text; past that a bevel, a depth or the convergence is left out, with a notice. The oblique
      gallery presets have no rotation cells and Visio's own gallery values were not read, a bottom bevel is read and
      reported (Visio 16 shows no change on the front), and the shipped Visio themes carry no `a:bevelT`, so the themed
      bevel path has no real-file evidence. Firefox and Safari were not compared.

- [ ] **P2** A picture with blur, sharpening or noise reduction, an animated GIF or a picture the
      bounded decoder cannot read keeps its flat colours and lighting without the bevel, with a notice.
      A large picture on a turned bevel can lose fine detail at the resolution of that bevel.
      In perspective the shadow offset is measured at the centre. A clear or clipped picture
      casts a flat copy fitted to the turn, so its corners can fall a few pixels off.

- [ ] **P2** Shape text takes the lines, heights and breaks of Visio 16
      (`text-lines-native.test.ts`), measured with browser fonts, so lines break elsewhere where
      a font is drawn in another than Visio's. A missing font of Windows or Office is drawn in Arial, Times New Roman or Courier New
      in about its width, so few lines do,
      and text can run past its saved text-box height, which the viewer reports.
      Open: where the font of the text and its Asian font are both missing, Visio tries the font for complex scripts, which is
      not tried here, and with downloads on, a missing second font is not requested; bold text in a font without a bold (MS Gothic,
      SimSun, Lucida Console) is exported with its letters 0.02 em closer, to take back what Chrome adds, so it is that much too
      narrow in a PDF and on a device that has a real bold; a tab to a right stop that does not fit takes the word
      before it along to the next line in Visio, and not here; missing Chinese, Japanese and Korean fonts with substitutes of their own (SimHei, MS Mincho) draw Latin
      letters in those; a PDF without fonts from the host writes Calibri, and what is drawn in it, in the standard
      Helvetica, with its lines broken for Calibri; a real Helvetica, Times or Courier that a reader has installed is not
      used unless the host supplies it, since a browser does not tell it from the font Windows gives for the name; in vertical text
      (`TextDirection`), symbols that a Latin font lacks come from a font the browser picks and can lie otherwise than in Visio;
      past a safe number of elements (some 30,000 upright letters on a page, 10,000 in a shape) vertical lines are turned
      as a whole and other lines are placed by the browser, which the viewer reports;
      in the PDF export a justified line keeps its no-break spaces narrow; Thai text breaks between the
      words of the browser's dictionary, which joins and parts some compounds that Visio's does not;
      a line that mixes fonts has Visio's height only with the common
      fonts of Windows and Office listed in `visio-font-measures.generated.ts`: with any other font Visio's
      line is up to 18% higher; so it is by up to 13% where a symbol (such as U+203B, U+2163, U+25C6 or
      U+25A0) comes from the Asian font because the font of the text lacks it, by up to 3% where it, an
      emoji or a Thai letter comes from another font, as a bullet of the user's own does too; Chinese, Japanese and Korean letters count with the font Visio picks, but
      are drawn in a font the browser picks, and an Asian font that is not listed (Meiryo, MS Mincho,
      SimHei, DengXian, MingLiU, Batang, none of which was at hand to record) counts as one that is not installed; superscript and subscript in
      a font that is installed but not listed have the size and offsets of Calibri; the lines under, over
      and through letters are those of Calibri in a font that is not listed. Where a space
      at the end of a right-to-left line fits only in part, Visio narrows the others by up to 0.6 pt to keep it.
- [ ] **P3** A room written by an earlier release with several masters and gaps in the master
      part names may lack the keys to match each page to its master when someone joins.

- [ ] **P2** A drawing's own rule sets run in the core (`checkVisioValidationRules`): RuleFilter and
      RuleTest with Microsoft's validation functions, agreeing with Visio 16 on every rule and
      target they can prove (`visio/validation-check.test.ts` with fixtures from
      `record-visio-validation-rules.ps1`); any other rule reports itself as not checked. Words
      compared with `=` count as zero, a palette colour compares by its index, a connector that
      begins on a plain line counts as Visio counts it, and OnBoundaryOf is empty on a page without
      containers (all from the recorded drawings). Open, and settled by no public documentation, so
      each needs a recording: OnBoundaryOf beside a container (Visio 16 named no container for a
      shape on its edge), text that may be a date, a unit or a truth value, RGB and theme colours,
      names in another language, powers of zero and of two negative numbers (the two references
      disagree), other glue between two lines, cells the file leaves out, and rules an add-in checks
      by code (BPMN). Check Diagram runs them and saves their issues, ignored issues and ignored
      rules as Visio does (`visio/edit-validation.test.ts`, `viewer-issues.test.ts` in `ooxml-ui`),
      and Import Rules From copies the rule sets of another drawing. Visio's built-in Flowchart rule
      set is not offered.

- [ ] **P3** The blur, sharpening and noise reduction of a Visio picture are left out, with a notice, of
      what `exportSvg` and a print snapshot give before the page shows them (both answer at once, and the
      pixels are worked out in a worker; the commands of the File tab wait), of pictures past 40 million
      pixels on one page, of those an SVG file has no room for, and of a picture drawn from the SVG kept
      beside its PNG. A large photo may be in an SVG file with half of its colour detail.

- [ ] **P3** The Denoise cell leaves an opaque PNG or GIF with a palette as it is, with the notice when
      it is the only such cell. Visio 16 changes 2 to 7 percent of its pixels, by a rule that is not
      known: 2 to 3 of 255 levels off in noise, and 25 with the rule of other pictures (`src/core/visio/__fixtures__/picture-adjust-native.md`).

- [ ] **P2** In WebKit (Safari) a Visio picture smaller than an inch with another Brightness, Contrast or
      Gamma can be missing on the page: WebKit rounds what a filter takes in down to whole units, which
      are inches there. Glows, shadows and soft edges are drawn in smaller units for this
      (`applyFilter` in `src/ui/src/visio/render-effects.ts`); pictures are not yet.

- [ ] **P3** A picture whose clip outline has geometry rows the viewer cannot draw, or passes the
      limits in `picture-clip.ts`, keeps its rectangular frame, with a notice. Corners that cannot be
      rounded are clipped sharp, also with a notice.

- [ ] **P3** When a metafile picture is stretched unevenly, a thick pen keeps two widths.
      Visio draws the whole stroke one pixel wide while the narrower side is under one and a half
      pixels (`metafile-lines-native.md`).

- [ ] **P3** A metafile picture is left out of a Visio drawing, with a notice, when it takes longer than
      two seconds to draw (tens of thousands of points in a clip path or a hatch), when it becomes more
      than 8 MiB of SVG, or when the pictures in it have more than 32 million pixels. A drawing gives its
      pictures nine seconds, the quick ones first, so of more than about four slow ones the others are
      left out, and quick ones only behind some 80 of them. A computer four times slower than ours may also
      leave out some of six 24-bit photos of two million pixels (`docs/visio/dev/metafile-conversion.md`).

- [ ] **P3** Hatches in a metafile picture look finer and paler than in the picture Visio 16 exports of
      the same page.

- [ ] **P2** Thin lines of a metafile that is kept as an SVG picture (one with text, bitmaps, EMF+ or
      more than 512 records, or a WMF) are at least 0.25 pt wide at the size it is shown, where Visio 16
      draws them a pixel wide: at 96 pixels per inch that is a third of a pixel, so they are still paler
      than there. The zoom does not change them. A page has room for 100 such copies and 8 MiB of them;
      the metafiles after that, or all in an export that would pass its byte limit, keep their saved
      widths. Simple metafiles, drawn as shapes, are right (`metafile-lines-native.md`).

- [ ] **P3** A fill gradient along the outline (`FillGradientDir` 13) that spans its group
      (`UseGroupGradient`) is painted as the rectangular one from the middle, which differs from Visio 16
      where a member ends inside the area of the group (`group-gradients-native.md`).

- [ ] **P3** Bitmaps Visio 16 shows as nothing are drawn as the file says: rows stored from the top, RLE8,
      and V4 or V5 headers with colour masks (`BI_BITFIELDS`). Only output was measured.

- [ ] **P3** The saved preview of an embedded object that is drawn as pixels (a WMF, or an EMF with
      text or pictures) shows its thin lines pale when it is much smaller than its natural size: it is
      drawn once, at three times that size, and scaled down.

- [ ] **P3** Date fields in text. Full names of months and days are written in English and 17 other languages in which
      they are those of Visio 16. In any other language, for short names and for the am/pm sign, a date keeps its saved
      text where the run is in another language than English or has none (`Char.LangID` 0), and an instance of a stencil
      shape can then show the date of the stencil. The same goes for format pictures that Visio 16 reads in its own way
      (`ddddd`, `MMMMM`, `t`, `y`, several `{{...}}` parts; `field-plain-date-native.md`). A field with the unit `DATE`
      keeps its saved text there only while the numbers in it are those of the date; after an edit, and for a date
      a formula gives (`NOW()`), it is written in English, and a picture of the second kind comes out wrong. Just before
      midnight Visio writes `24:00:00`, not copied.

### Editing and behaviour

- [ ] **P1** Direction of a chart Visio built is refused (Visio swaps in "Swimlane (vertical)"
      and "Separator (vertical)" masters of its own stencil, which such a drawing does not hold and which are
      not copied here), as are phases, title bar and
      phase headings of a vertical chart Visio built (no Visio-made vertical chart to confirm the
      list layout). Hiding the phase headings or title bar was confirmed against Visio's formula
      cascade only, not its ribbon command, and measured-text caches (`visHeadingHeight` of a
      heading) are not recomputed. Visio's own add-in (Insert Swimlane, drop handling) acting on
      a chart the editor built is unverified: its Direction command opens a dialog that hangs an
      automated Visio.

- [ ] **P2** Org chart remainders: whether dropping a shape on a Position Belt with the pointer promotes
      it was not seen (gluing a line does not, as here), Layout uses distances of its own and puts every
      assistant to the right (Visio 16 starts them 0.3125 in from the line and puts a second one on the left),
      no import from a directory, no Compare/Update
      and, of the Organization Chart Wizard's options, only the choice of columns (asked for when the
      headings are not known), the masters' theme-driven colours and line
      patterns are reported as warnings, and formatting leaves what the Belt masters compute by
      formula: a command that asks only for the font colour, style or size of a position changes
      nothing and says so (`org-chart-belt.test.ts`), one that also changes something else passes
      them over without a message, and its fill is refused. A page that already holds connectors now
      grows for an imported chart too, unless its formulas read the page size in a way that cannot be
      recalculated (`edit-page-dependencies.ts`).

- [ ] **P1** A group drawn here is deleted with its members and the glue between them unless a
      member (by its master too) or its layer is locked. Comments, with their replies, and data
      links go with any shape, group member, lane or page that is deleted and come back with the
      same undo (`edit-validation-prune.ts`). They go over to the shape that replaces one (a redrawn
      Data Visualizer step, Create Subprocess from Selection). Ungrouping removes the comments on
      the group itself, whose number goes. A stencil shape is kept while other metadata or a page
      formula names it (`edit-delete-references.ts`). A turned or flipped group lets go of straight
      connectors. In a shared session comments and links to existing data rows merge separately
      (`collab/comments.test.ts`, `collab/data-links.test.ts`). Earlier releases still write the
      entire recordsets part and can lose concurrent link changes. A comment such a release
      deletes can come back, and a comment it adds at the same time as another change can be
      lost. For a recordset imported here, competing refreshes still keep one version of the
      definition and cache. Unusual recordset layouts still share the whole parts. A concurrent
      link updates existing Shape Data fields, but newly added columns need another refresh.

- [ ] **P1** Grouping still refused (`edit-group-free-ends.test.ts`,
      `edit-group-stencil-line.test.ts`): a stencil line whose master does not compute it from its
      two ends; a locked layer on any member; stencil members whose pose cells carry formulas other
      than the group's own size; resizing a group whose stencil member has a part with a fixed size.
      Ungrouping is refused, in a turned or flipped group, for a connector with line jumps, bends at
      an angle to the page or a curve not drawn here. In desktop Visio the members of a group made here keep their
      size and place when the group is resized. Curves and end glue saved by earlier versions stay
      wrong in desktop Visio until the connector is laid out again here. Not modelled: Visio also
      slides a dynamic end along a turned shape's side to line up with the other end (seen at 1.2
      rad), and along the side of a shape without connection points to line up with a free end
      across from it (seen once in `group-glue-native.json`), and chooses the side of a dynamic end
      anew when the shape at the other end, glued by a connection point, is deleted, where the end
      stays here (`edit-limits-native.json`), and a selection resize of stencil
      instances is proved by the caller after the fact, not measured against Visio.

- [ ] **P1** Connector spacing remainders. New and rerouted connectors of a stencil take Visio's places
      (done: 541 of 549 recorded cases), but lines that are there already stay: Visio also moves some of them
      when a line arrives, and the recordings gave no rule for which. Not modelled, each recorded once or
      twice: shapes with connection points turned by about 0.6 to 1.2 rad, whose lines slide as if there
      were none; the begin of an elbow for lines 0.6 in apart; which places lines on the side of an oval
      take first; stacked obstacles 0.2 in apart and an obstacle within the clearance of an end; a free
      begin with a glued end and shapes on the level legs of both corners; a blocked jog; a very narrow
      avenue (0.1 in); elbows glued to whole shapes in the flowchart and tree page styles. Recorded and
      different here: the ends of an elbow between shapes that almost face each other, which Visio slides along
      the side by up to about 0.1 in; in the styles 2 to 6 and 9 to 13 a second line between a shape with
      connection points and one without; in the flowchart, tree and network styles shapes that are past each
      other and less than about 0.3 in apart, shapes above each other that share less than a fifth of their
      width, and most lines from a connection point to a whole shape that lies past it; a free end more than
      half a shape to the side of a whole shape. A level
      free line with nothing in its way lies straight here and 0.1875 in to the side when automation draws
      it in Visio. Connectors that are no stencil instance keep the path of the general router before they
      are spaced. Moving a box under a vertical connector drawn here can leave the same glue
      and endpoints but a different frame. Visio 16 gave it a guarded width of 0.25 in
      ([guarded move checks](../visio/parity.md#moving-on-one-axis-with-a-guarded-redirect)).

- [ ] **P2** Some edits of a straight connector that was bent by hand are refused, since what Visio does with the
      bends could not be explained from its output: a run that comes to cross the shape at its other end,
      a run that lies less than 0.75 in in a shape that is no box, a bend that comes to lie in the box of the
      shape, a shape it is glued to that is turned or flipped, both its shapes resized with their group,
      `ConFixedCode` 1, and a connector in a group that is resized or that is ungrouped while turned
      (`src/core/visio/edit-connector-bend.ts`). Also refused are both its shapes moved by the same way when the
      formula of the second one's pin decides where it goes, and one that follows the other by a formula.
      Saved differently from Visio, without a notice: a last run along the edge of its own shape, whose end
      Visio sometimes moves to the corner (5 of 180 random pages), and a line of `ConFixedCode` 0 that Visio
      straightens when a shape it is not glued to is resized (3 of 180). Not compared with Visio: a lane operation
      that carries the shapes of several lanes moves them one after the other, so a bend between them stays.
      While an end of such a connector is dragged, the preview is one straight line; the release keeps the bends.

- [ ] **P2** Connectors are spaced by LineToLine, LineToNode and the avenue and block sizes that the page itself
      stores, and by Visio's inch values where it stores none. Visio takes them from the page's style then,
      which in a metric drawing says 2.5 mm, 2.5 mm, 7.5 mm and 5 mm (read by automation). Only the bends of
      straight connectors use the style's distance so far.

- [ ] **P1** Connectors of custom line masters still block a move, with the reason, when their formulas cannot be
      evaluated here, when they draw more than 400 rows, when they are groups (as Visio's Relationship is),
      when a routable master (ObjType 2) draws its first path with arcs or curves, when a line that Visio does
      not route is glued to a whole shape and its drawing does not reach its ends (Visio makes no such glue),
      and when a straight connector of a routable master with a transform of its own was bent by hand.
      The elbow of a right-angled connector whose routable master turns its transform can differ from
      Visio's after a move. Only
      routable masters can be switched to the curved route. An `ObjType` that a master takes from a style
      other than the default is not read. While dragging, the preview draws the route from end to end, also for
      masters that Visio, and the release here, draw away from their ends.

- [ ] **P1** Routes between fixed connection points run along the side of a shape where Visio goes 0.1875 in
      (half the avenue) around it. In 316 recorded pairs of boxes, 6 of the first 96 are equal here. Visio's path
      has the fewest bends over the lines at that distance from both boxes in 290 of the 304 pairs with
      room for them, but which of several such paths it takes is not known: the best rule tried
      explains 87 of the 127 pairs with a choice.

- [ ] **P2** Ctrl and Alt during a resize are not verified against Visio's gestures (COM cannot
      drive the pointer); the size-match outline is our drawing, not Visio's.

- [ ] **P2** Data graphics on lines, pictures, containers and lists are still separate marked
      shapes, in the first style of their kind; stencil shapes and groups have Visio's own
      structure since 2026-12-29. A graphic that a master holds can be shown, but not changed on
      the instance, and a shape whose graphic was made in Visio takes none of ours until that one is
      removed there. Text callouts, bars and icon sets have three styles each, drawn here; the
      other callouts of Visio's gallery (its DVCALL stencil) are not offered. The
      `msvDGPosition` drag handle, the Data Graphic layer and the document's last-applied graphic
      are not written; Visio's own Edit Data Graphic dialog has not been driven on our file. Data
      Visualizer does not connect to Visio's online template service.

- [ ] **P1** PDF export still needs a host font for text outside WinAnsi to be drawn as text;
      without one the page is a picture with an invisible, selectable text layer. OpenType fonts
      with CFF outlines are embedded whole (`text/truetype/cff.ts`, `pdf-embedded-font.ts`),
      gradient outlines are painted along the stroke with the opacity of each stop, a glow, soft
      edges and a blurred, fading reflection are drawn (`pdf-svg-effects.test.ts`). Fonts whose
      licence forbids embedding are refused and reported. XPS remains open.

- [ ] **P2** The ShapeSheet window does not store formulas that need `TINT`, `HSL`, a theme function
      or a number with a unit or a percentage inside text (Visio writes the unit in its own language),
      a `%` in a `FORMAT` picture, nor the events
      `EventXFMod`, `TheText` and `TheData`, whose steps would have to run on each edit. It refuses the
      size, scale and layers of the page (Page Setup and Layer Properties do), the size of a group whose
      shapes keep their own, the placement and geometry of the shapes in a group, guarded cells,
      placement and geometry of connectors and containers, and a formula that reads another sheet.
      Rows of the geometry, text and layer sections are not added, a connection point is deleted with
      its tool, and a handle or scratch row only when it is the last. Tracing looks inside the sheet
      shown. Style sheets and masters are shown and not changed, with the cells they store only. The
      Developer tab has no Code, Controls or Add-Ins groups. Protect Document (Developer)
      stops selection of the shapes locked against it and changes to background pages and masters in
      the viewer; there are no commands that change styles for it to stop, and a program that edits the file is not stopped (`edit-document-protection.test.ts`,
      `viewer-shape-design.test.ts`).

- [ ] **P2** Operations (Developer) refuse a shape with a picture, one with a spline outline
      (`NURBSTo` and `SplineStart` rows; Visio saves the curves it draws, Beziers too, as `NURBSTo`
      and takes them in all eight operations), and outlines that are too complex or too close to each
      other to be sure of the result; Offset also refuses a curve that meets another line at a corner
      and a distance that leaves no room for an edge. Offset beside an ellipse is
      within 0.001 inch of Visio's line, and a single arc that Trim cuts off is no 1-D shape. Update
      Alignment Box, Reverse Ends and Fit Curve are not offered. Of the Behavior dialog the viewer
      itself follows printing, resizing in a group and the display of group data; handles, the
      alignment box, group selection, snapping and dropping into groups are only saved for Visio. Its
      double-click and placement pages and the 1-D or 2-D choice are not offered.

- [ ] **P2** While text is edited on a shape, the ribbon, the Mini Toolbar and Ctrl+B, Ctrl+I and
      Ctrl+U format the selected characters, and alignment, indents and bullets the paragraphs they
      are in (`edit-formatting-range.test.ts`); with no selected characters a character command
      formats the text typed next (`viewer-inline-text.test.ts`). The editor shows the formats
      (`e2e/visio/formatted-text-editing.spec.ts`, Chromium); a text of more than 10,000 formats is
      edited plain, and a scaled run in a paragraph with right-to-left letters, or in a text of more
      than 20,000 scaled characters, is shown unscaled. A paste goes in without its formats, and says
      so, when it needs more than 100 formatting commands (fewer in a drawing of more than 600 shapes:
      30 in one of 2,000) or has more than 1,000 parts of different formats; text dropped on the editor
      has none. A numbered list becomes typed numbers, as the model has no numbered paragraphs: a list
      right after another one counts on from it, and a second paragraph of an item gets a number too. A
      bullet of several characters is copied as a round one, and an indent below zero is not copied.
      The first formatted paste loads its code: one whose edit ends meanwhile is dropped without a
      message, and one after which something was typed goes in behind that and replaces no selection.
      What Visio itself puts on the clipboard was not compared. In Firefox the
      editor of a shape is larger than the shape, and the arrow keys stop twice where a scaled word
      begins. Not checked with a screen reader or with a real input method; in WebKit the arrow keys
      in vertical text are not. A stencil part
      whose formatting comes from another part is refused (typed text is then saved without its format,
      and says so), and so is an edit that would move a row whose number a formula reads.

### Ribbon

- [ ] **P1** Visio glyph outline, shadow and glow have no matching native Microsoft Visio
      character style. Gradient text fill, text deformation and additional effects are open.

- [ ] **P1** Compression creates a private PNG or JPEG part when other shapes use the original.
      It still skips results no smaller than the source; a private part can increase the file size
      because the other shapes retain the original. A GIF of one frame and a TIFF are saved as PNG
      (`edit-picture-raster.test.ts`); an animated GIF is not compressed. BMP and comparison with
      Visio's own Auto Balance algorithm are open.
      The de/es/fr/zh-CN strings of the Picture and Container Format tabs are
      new and need a native review. A terminology pass (2026-10-31) aligned the command names with
      Microsoft's localised terms and the terms already used in each locale; it is not a native review.

- [ ] **P1** Embellishment writes the page's EmbellishmentIndex (Low, Medium, High as 1, 2, 3,
      the `embellishment` values of the theme's variants); Visio 16 resolves no shape cell from it,
      so there is nothing to draw, but what its Embellishment gallery does to the variant index is
      unverified. Visio's own schemes other than our six built-in themes cannot be picked; Visio
      does not name our scheme IDs.

- [ ] **P1** Local add-in manifests cannot be installed in Visio; the controls say why. The manifest
      format has no host name for Visio (`Host` allows Word, Excel, PowerPoint, Outlook, OneNote, Project
      and Access), so no manifest can ask for it, and we do not invent a name (checked 2026-12-22).

- [ ] **P2** Disabled: CAD Drawing (Visio embeds an AutoCAD object whose content is not a public
      format), Thesaurus (no dictionary is bundled and Microsoft's is a service), Ink (how Visio
      saves the strokes was not recorded), SharePoint Workflow (needs a SharePoint server), the
      Window group (the editor shows one drawing window) and Add-Ons (they are Windows programs).
      Insert > Object and View > Macros work.
