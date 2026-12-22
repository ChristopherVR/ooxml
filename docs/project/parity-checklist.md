# Office parity checklist

The single list of what is still missing for 1:1 parity with Microsoft Word, Excel, PowerPoint
and Visio. It was built on 2026-10-30 from a code review of `main` at `26453c645` (reading and
searching the source, not running it) and replaces no evidence: the per-product trackers below
keep the detail, the native measurements and the history of what landed.

**No product has reached Office parity.** Each product works within the scope its tracker
describes; every unticked line here is a known gap in that scope.

## How to use this list

- One line per gap, under its product and area. Severity: **P0** breaks or loses data in common
  files or blocks a core workflow, **P1** a common feature is missing, **P2** niche.
- The path after each item is where to start; it is the evidence the gap was found from.
- Tick an item in the commit that closes it, and link the test or native evidence. Ticked items
  are dropped at the next review, and the product tracker keeps the record.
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

- [x] **P2** Home file search ignores surrounding whitespace, preserves spaces inside a filename, and
      returns to the full library for a whitespace-only query without rewriting the search box.
      Chromium: `e2e/a11y/office-file-search.spec.ts`.

- [x] **P2** Toggling a library favourite keeps keyboard focus on the star. Removing a file
      from Favourites focuses the next remaining star (or the previous if last); removing the
      final favourite focuses the empty-list heading. Chromium: `e2e/a11y/office-favourites-save.spec.ts`.

- [x] **P2** The document command bar's More actions button announces its menu state, opens on
      the first enabled action, and dismisses the menu on a second click or Escape. Chromium:
      `e2e/a11y/keyboard.spec.ts`.

- [x] **P2** On phones, Tab or Shift+Tab leaving the suite navigation drawer dismisses the overlay
      without taking focus away from the destination. The drawer stays open while using its
      workspace and storage popups. Escape closes the popup and returns focus to its button; a second
      Escape closes the drawer and returns focus to the launcher. Chromium: `e2e/a11y/office-start-chooser.spec.ts`.

- [x] **P2** Dropping a document tab into a text field inserts the exact filename, not the
      app badge or an unsaved marker. Suite attachment targets still receive the document ID.
      Chromium: `e2e/a11y/office-tab-drag.spec.ts`.

- [x] **P2** Resizing from desktop to phone dismisses the open app launcher before its button
      switches to the navigation drawer. Returning to desktop restores the native popover's
      expanded state. Chromium: `e2e/a11y/office-start-chooser.spec.ts`.

- [x] **P2** Document and Teams tabs expose their available context menu to assistive
      technology, unlike Home which has no tab menu. Shift+F10 opens the menu in Chromium
      and Escape returns to the tab: `e2e/a11y/keyboard.spec.ts`.

- [x] **P2** In the suite's file actions menu, typing a command's first letter focuses it
      without running it. Repeating the letter cycles through matching enabled commands.
      Chromium regression: `e2e/a11y/keyboard.spec.ts`.

- [x] **P2** Clicking Search to dismiss the Home file actions menu keeps the input focused and
      ready to type; Escape still returns focus to the trigger. Chromium regression:
      `e2e/a11y/keyboard.spec.ts`.

- [ ] **P2** The opt-in cards look (`data-office-look="cards"`, the suite Simple view default) is
      uneven. Since 2026-12-22 PowerPoint's side pane draws the inner cards of Vanilla and Vue
      without a border, and rows of one caption and one text, number or list control line up in two
      columns
      (`cards-css.test.ts`, `e2e/pptx/cards-look.spec.ts`). Rows with a colour well, several
      controls or a
      stacked caption, and Angular's own row styles, keep their layout. (The lists of selects, the font picker and submenus take the look's menu
      radius and shadow since 2026-12-22.) In Simple view Word, Excel and Visio also pick up the pill
      status groups and 12px menus.
- [ ] **P2** Japanese and Korean outside PowerPoint: implemented and tested, not reviewed by native
      speakers. The suite's language list and `SUPPORTED_OFFICE_LOCALES` offer them, and Word,
      Excel, Visio, Teams, the SmartArt and equation strings, the shared options, the Share dialog and
      the ChartEx options have both. The interface fonts follow the page's `lang` or the editor's own
      language (`locale`; Visio's File > Options choice through `data-office-language`). Still open:
      the native review (Excel's PivotTable captions, Word's built-in style names and the salutations
      of a mail merge are written into or shown for documents, so check them first), and PowerPoint
      takes its CJK interface fonts only from the `lang` the host sets.
- [ ] **P2** PowerPoint's Japanese and Korean animation names, newer SmartArt layout names, and
      bevel, material and 3-D camera presets still need review by native speakers.
- [x] **P1** OneDrive save recovery only offered choosing/copying versions: format-aware three-way
      mergers now combine supported independent DOCX/XLSX/PPTX/VSDX edits automatically and rebase
      against the latest revision. The suite reloads the acknowledged combined file. Evidence:
      `src/core/embedding/onedrive/merge-session.test.ts`, each format's `merge-snapshots.test.ts`
      and `scripts/test-support/onedrive-merge-checks.mjs`.
- [ ] **P1** Overlaps in OneDrive saves that cannot be decided safely (both versions changed the same
      text or property, one removed what the other changed, both added at one place, or equal
      items match in more than one way) go to the recovery dialog, which keeps both versions: save
      a copy, keep mine as a file and open the latest, download either or all. A Word or
      PowerPoint version that edits, adds, removes and moves unidentified paragraphs or runs at
      once now combines with changes elsewhere (`src/core/xml/merge-sequence.ts`,
      `xml/merge-three-way.test.ts`). Choosing per overlap inside one document
      is open. The built-in mergers keep custom ribbons, local ribbon
      images and VBA changes together. Conflicting changes to these parts still require
      version selection. Cross-application reopen and conflict recovery checks are pending.
      See [concurrent save merging](../suite/onedrive-integration.md#automatically-combine-concurrent-edits-during-save).
- [ ] **P1** OneDrive collaboration with Microsoft Office lacks a live operation stream.
      [Concurrent save merging](../suite/onedrive-integration.md#automatically-combine-concurrent-edits-during-save)
      combines compatible saved snapshots.
- [x] **P1** Fonts that are neither installed nor embedded were downloaded only in PowerPoint:
      Word, Excel and Visio now share its webfont fallback (`ooxml-core/text` `webfonts/`,
      `src/ui/src/fonts/webfonts.ts`), with metric-compatible stacks wherever they measure and paint
      text and a bounded wait before showing a file. Off unless the host sets `googleFonts`; the
      suite turns it on from Settings > Fonts. Evidence: `docs/shared/font-loading.md`, each product's
      `webfont-runs.test.ts` and `webfonts.test.ts`.
- [x] **P2** Word, Excel and Visio had no Trust Center toggle for font downloads: each now has
      PowerPoint's "Download fonts that are not installed or embedded" in File > Options > Trust
      Center (off by default; a host `googleFonts` value locks it). Evidence:
      `src/ui/src/fonts/font-download-policy.test.ts` and each product's Trust Center tests.
- [x] **P2** In Word, Excel and Visio a font picked while editing is requested immediately without
      waiting for the next load (`webfontRunsKey` in `src/ui/src/fonts/webfonts.ts`,
      `DocxWebfonts.refreshIfChanged`, `XlsxWebfonts.refresh`, `ViewerWebfonts.loadIfChanged`;
      evidence: `src/ui/src/docx/docx-webfonts.test.ts`, `src/ui/src/xlsx/webfonts.test.ts`,
      `src/ui/src/visio/viewer-webfonts.test.ts`).
- [x] **P1** A host could not hand licensed font files to Word, Excel or Visio (only to the PDF
      exports, and to PowerPoint as URLs), so the editor drew a substitute and broke lines unlike
      the PDF made from the same files (#446). Every product now takes one `fonts` option
      (`{ family, data, bold?, italic? }` as `exportDocxPdf` takes it, a `FontFace`, or a URL),
      registered before the first layout through the shared `createHostFonts`
      (`src/ui/src/fonts/host-fonts.ts`), laid out again when it changes, and used by the PDF
      export and print (a print frame takes `FontFace` entries into its own set,
      `src/ui/src/fonts/frame-fonts.ts`), and by Visio's edit worker for `TEXTWIDTH`
      (`src/ui/src/visio/worker-fonts.ts`). Evidence: `src/ui/src/fonts/host-fonts.test.ts`, each
      product's `host-fonts` tests, each viewer's binding tests, `e2e/docx/host-fonts.spec.ts` (the
      editor's Print Layout lines equal the Node layout's with the same file),
      `e2e/xlsx/host-fonts-print.spec.ts` (Print Preview and Print draw with a host `FontFace`) and
      `e2e/visio/host-fonts-textwidth.spec.ts` (an edited shape's `TEXTWIDTH` is the width the page
      measures, from bytes and from a `FontFace`).
- [x] **P3** Visio's edit worker measured text in a host `FontFace` family only for printable
      ASCII, Latin-1, Latin Extended-A, common punctuation and the characters the edit itself
      carried (the page measures the advances; a `FontFace` cannot be posted to a worker); other
      text in that family, such as saved Greek or Cyrillic text, kept its saved size (#446). The
      worker now notes every character it lacks in a provisional pass, asks the page for those
      advances and runs the edit again (`runMeasured` in `src/ui/src/visio/text-measurer.ts`,
      `topUpAdvances` in `worker-fonts.ts`). Both the `FontFace` and the byte path add up one
      code point at a time without kerning or ligatures, as Visio 16's `TEXTWIDTH` does (recorded
      through COM for kerned pairs, ligatures, Greek, Cyrillic, combining marks and a character
      outside the BMP, `docs/shared/font-loading.md`). Evidence: `src/ui/src/visio/text-measurer.test.ts`,
      `worker-fonts.test.ts`, `worker-editor.test.ts` and `e2e/visio/host-fonts-textwidth.spec.ts`
      (saved Greek and Cyrillic text resized by a font size edit: 72 pt, the saved size, before;
      291.176 pt, the width the page measures, after, the same as with the bytes).
- [x] **P3** Visio's `TEXTWIDTH` and `TEXTHEIGHT` of Arabic and Indic text added up each code point's
      isolated advance (up to 2.9 times too wide), and a right-to-left paragraph was not measured
      at all (the saved size was kept). Recorded with Visio 16 through COM
      (`scripts/office/visio/record-visio-text-shaping.ps1`): `TEXTWIDTH` is the shaped width of the whole run
      plus one space, and a right-to-left paragraph gives the same `TEXTWIDTH` and `TEXTHEIGHT` as a
      left-to-right one. The measurer now measures a run of shaped letters whole (canvas bytes, and
      the page's width for a host `FontFace`), and the core measures right-to-left paragraphs.
      Evidence: "Visio shapes Arabic and Indic text" in `src/ui/src/visio/text-measurer.test.ts`,
      `worker-fonts.test.ts`, "a right-to-left paragraph" in `src/core/visio/text-extent.test.ts`
      and `e2e/visio/host-fonts-textwidth.spec.ts` (Visio's 197.804 and 125.704 pt for Arabic in
      both directions: 263.6 and 72 pt, the isolated sum and the saved size, before). Shaping
      scripts other than Arabic and Devanagari follow the same engine but were not recorded.
- [x] **P2** PowerPoint's vector print left out the deck's embedded fonts: it prints from another
      document, which carried only the host fonts, so embedded faces printed in a substitute.
      Every binding's embedded-fonts sheet now registers its rules for print
      (`collectPrintFontFaceCss` in `src/ui/src/pptx/render/host-font-face-css.ts`). Evidence:
      `src/ui/src/pptx/export/print-job.test.ts` and `e2e/pptx/print-job.spec.ts` (four Lato rules
      in the print document of a deck that embeds them, in all five bindings).

| Capability    | Word                            | Excel                           | PowerPoint                      | Visio                           |
| ------------- | ------------------------------- | ------------------------------- | ------------------------------- | ------------------------------- |
| Chart render  | 2-D and 3-D                     | 2-D and 3-D                     | yes, own renderer with 3-D      | 2-D and 3-D, embedded           |
| Chart editing | yes                             | yes                             | yes                             | partial                         |
| ChartEx       | partial                         | partial                         | partial                         | partial                         |
| SmartArt      | render, edit                    | render, edit                    | render, edit                    | no (by design)                  |
| Equations     | yes                             | no                              | yes                             | no                              |
| Proofing      | AutoCorrect, browser spellcheck | AutoCorrect, browser spellcheck | AutoCorrect, browser spellcheck | AutoCorrect, browser spellcheck |

- [x] **P0** 3-D charts draw flat in Word, Excel and Visio: `src/core/chart/render/chart-3d-*.ts`
      now projects `c:view3D` (oblique for right-angle axes, perspective otherwise) and paints
      bar3D, line3D, area3D, pie3D and surface3D with depth ordering and face shading; PowerPoint's
      projection and shading code is shared with it.
- [ ] **P1** 3-D chart detail in the core painter: floor and wall formatting (`chart-3d-walls.ts`),
      bar `c:shape` (`cylinder`, `cone`, `coneToMax`, `pyramid`, `pyramidToMax`;
      `chart-3d-shapes.ts`), `pie3D` series/point explosion (`chart-3d-pie.ts`), `surface3D`
      wireframe and 2-D `surfaceChart` contour (`chart-3d-surface.ts`), and projected 3-D data
      labels (`chart-3d-labels.ts`; `chart-3d-detail.test.ts`) are implemented. Still open:
      pixel-level measurement against Office renders.
- [x] **P1** `pie3D` and flat pies honour the plot area's manual layout; a 3-D pie's size, side wall
      and dragged best-fit labels (outside, with bent leaders) follow Word 16 within 2 pt for the
      three charts of #884 (`chart-3d-pie.ts`, `export-pdf-pie3d-word-extents.test.ts`). Approximate:
      the wall (0.242 of the radius times cos `rotX`, `depthPercent` ignored as Word does), the
      automatic plot (11 pt in from the chart, 86.5% x 85% of that with data labels) and the
      label offset were fitted to Word renders of one 463.5 x 126.75 pt chart with 8 pt labels, at
      `rotX` 5 to 60 and explosion 0 to 50%. PowerPoint 16's slide export of the same charts
      matches Word's within 1 pt, and PowerPoint's on-slide 3-D pie uses the same geometry, labels
      and leaders (`chart-3d-pie-geometry.ts`, `chart-view-model-pie3d.test.ts`); Excel and Visio
      share the painter unmeasured. Approximate on the slide: the side wall's flat shading (Office
      shades it in a gradient) and no perspective. Open: Word's choice between inside
      and outside for an undragged best-fit label, which stays inside unless the slice is small.
- [x] **P1** Pareto charts draw in the shared painter (bars in descending order, the cumulative
      line on a 0 to 100% secondary axis; `chart/pareto.ts`, `chart/ex/create-family.test.ts`), and
      Word, Excel and PowerPoint insert pareto charts as Office writes them (an owned `paretoLine`
      series and a percentage axis, observed from Excel 16's `AddChart2(-1, xlPareto)`).
- [x] **P2** Editing point labels in classic PowerPoint charts keeps soft line breaks,
      paragraph breaks and empty paragraphs across save and reopen. Four native PowerPoint
      decks verified; unedited chart XML is unchanged. ChartEx is outside this scope.
- [x] **P1** Word and Excel ChartEx editing covers axis visibility, title, gridlines, number format
      and display units, series names, histogram and pareto bins, funnel gap width and region map
      projection, area and labels, with native re-save evidence (delivery ledger, 2026-11-16).
      Secondary axes, custom label text and manual label positions stay refused for ChartEx.
- [ ] **P1** Region maps: Word, Excel and PowerPoint insert them (`cx:geography` with culture,
      projection and area, no provider cache) and the shared painter draws them over bundled,
      approximate country outlines with a translated notice. A new map has no `cx:geoCache`, and
      Office 16 draws it empty until Office itself adds map data through its online service; this
      code never fetches geodata. A region is found by its code, its English name or its name in the
      chart's own culture (`region-map/alias.test.ts`); 22 countries have an
      outline, other places are listed under the map (up to five, then their number), and so is a
      row that a later one for the same country replaces. Exact shapes need a cache Office wrote.
- [x] **P1** Visio ChartEx path: embedded Excel ChartEx workbooks (all 8 families, including
      standalone `xl/charts/chartEx*.xml`) are read, rendered via the shared SVG painter, and
      insertable/editable in Visio's Insert Chart dialog (`visio/prepare-embedded.ts`,
      `src/ui/src/visio/render-embedded-chart.ts`, `viewer-insert-chart-ex.ts`; verified in
      `edit-chart-object-chartex.test.ts`, `render-embedded-chart.test.ts` and
      `viewer-insert-chart.test.ts`).
- [x] **P1** PivotChart field buttons can be shown or hidden by role (report filter, axis,
      legend and value) under Chart Design > Field Buttons. Excel 16 reopened five edited
      workbooks with the expected switches. Refresh, undo, save and rendering are covered by
      `src/core/xlsx/pivot/pivot-chart.test.ts` and `src/ui/src/xlsx/dialogs/pivot-charts.test.ts`.
- [x] **P1** Refresh and field edits preserve the plot, axis and formatting of each series
      in 2-D column, line and area PivotChart combinations with unique series names and
      indices over a supported worksheet PivotTable. Excel 16 reopened and refreshed an
      edited column and line chart. See `src/core/xlsx/pivot/pivot-chart-combo.test.ts`
      and `src/ui/src/xlsx/dialogs/pivot-charts.test.ts`.
- [x] **P1** PivotChart combinations refresh renamed series and multilevel categories.
      Adding or removing series resets the chart to the first plot type when the count
      changes, as in Excel. Excel 16 reopened and refreshed 15 edited workbooks, including
      column, line, area, horizontal bar, radar, pie, pie of pie, bar of pie and doughnut
      plots. See `src/core/xlsx/pivot/pivot-chart-combo.test.ts` and
      `src/ui/src/xlsx/dialogs/pivot-charts.test.ts`.
- [ ] **P1** PivotChart edits still require unique series indices, supported worksheet
      PivotTables and supported 2-D combinations. A combination whose file caches no points, levels
      or captions refreshes from the report, its captionless series paired in index order
      (`pivot-chart-combo.test.ts`). Series that share a caption now match
      in index order, and a horizontal category axis draws a row of labels per category level
      (`chart-svg-category-levels.test.ts`). Horizontal bars, date axes,
      data tables and the print layouts still join the levels into one label, the row spacing is
      ours, not measured, and the separators Office draws between parents are missing. The
      worksheet does not reproduce combinations with horizontal bars, radar, pie or doughnut
      plots faithfully: Office's placement of those plots needs a measurement
      (`src/core/xlsx/pivot/chart-binding.ts`, `src/core/chart/render/summary-from-space.ts`).
- [x] **P1** Chart Design: Word and Excel now have Add Chart Element (Title, Legend, Data Labels),
      Switch Row/Column (`switchChartRowColumn` in `src/core/chart/edit/data-sheet.ts`,
      `switchXlsxChartRowColumnPatch` in `src/core/xlsx/edit/chart-design.ts`) and Select Data
      (`chart-design-ribbon.ts`, `xlsx/ribbon/tabs/contextual.ts`; evidence: `data-sheet.test.ts`,
      `chart-ui.test.ts`, `chart-design.test.ts`). PowerPoint provides Add Chart Element, Select Data,
      Edit Data and Change Chart Type in all five bindings. The shared picker previews the
      selected chart. Series hidden in a classic chart keep their identity and plot order across
      a type change, save and restore (`e2e/pptx/chart-design-persistence.spec.ts`,
      `chart-filtered-series-roundtrip.test.ts`, `contextual-chart-design.test.ts`).
- [x] **P2** Edit Data row removal in Word, PowerPoint and Visio keeps the embedded workbook's
      formulas valid: removing a row or a series of a chart over a bounded range writes the
      chart's data to a sheet of its own (`ChartDataN`) and leaves the source sheet, its table and
      its formulas byte for byte, so no cell moves and `SUM(B2:B3)` still names the cells it
      summed; the cell writer never writes over or moves a formula cell
      (`chart/workbook/workbook.test.ts`, `chart/large-range-products.test.ts`). Excel deletes the
      worksheet row in place instead (cells below move up, formulas and the table are rewritten);
      writing a separate sheet is a deliberate difference (decided 2026-12-17), not a gap to close.
      A whole-column chart with a point past row 4096 gets the separate sheet too, in Visio as in
      Word and PowerPoint: only emptying rows from the end is still written in place
      (`movedRowsBySlot`, `chart/edit/large-range.test.ts`).
- [x] **P1** Excel inserts, edits and saves Office Math text boxes, including nested groups,
      with the editor Word uses (`src/ui/src/math/`). Excel 16 reopened and re-saved grouped,
      ungrouped and regrouped equations. See `src/core/xlsx/edit/equations.test.ts` and
      `e2e/xlsx/equation.spec.ts` for editing and saving across all six bindings.
- [ ] **P1** Legacy OLE equation previews and authoring equations in Visio (Visio previews and keeps equations
      embedded from Word; desktop Visio 16 disables its own equation command).
- [ ] **P1** SmartArt layouts the preview marks approximate (`src/core/diagram/layout-preview.ts`;
      an edited diagram's regenerated cache binds to Office's presentation points but its
      placement is the engine's, within 1% of Office in 27 of 52 admitted gallery diagrams),
      connectors (the Word and Excel preview routes the straight and bent ones whose layout definition
      gives both connection points and no arrowhead or padding, `engine/connector-lines.test.ts`;
      curves, arrowheads, bends that meet a corner, automatic and radial
      points, which the definition leaves to the application, moved shapes, saved caches and
      PowerPoint's preview still leave them out), and
      3-D rendering in Word and Excel (approximate: a lit SVG bevel, stacked extrusion copies and
      the Scene styles' camera as a per-shape affine projection; no hidden surfaces, material
      model or contour, and not compared against Office's pixels); the built-in catalogue has
      176 layouts (`diagram/builtin/catalog.ts`), not yet checked against Office's gallery.
- [x] **P1** SmartArt Change Colors and SmartArt Styles offer Office's full built-in catalogue in
      Word, Excel and PowerPoint: 38 colour and 14 quick-style definitions (nine 3-D), captured
      from PowerPoint 16 through COM (`diagram/builtin/style-*.ts`). A pick writes Office's own
      definition and `uniqueId`; Word and Excel generated caches carry each label's bevel,
      extrusion, material, light rig and text 3-D as Office's cache does. 82 Word 16 and Excel 16
      files reopened natively with the expected ids (2026-11-16). Remaining: the gallery tiles
      are hints, not renderings; PowerPoint previews a pick's 3D at once but its colours and
      effects at the nearest model intensity and colour patch until reopen. Word and Excel show the gallery names in every locale from
      PowerPoint's translations, which are agent-authored and unverified against Office's own
      localized names.
- [x] **P1** File > Options > Proofing exposes AutoCorrect and browser spelling across Word,
      Excel, PowerPoint and Visio. Excel and Visio offer opt-in English typo and symbol replacements.
- [ ] **P1** Inline spelling uses the browser. Review > Spelling, Thesaurus and Translate in Word,
      Excel and PowerPoint use a host's proofing providers (`customization.proofing`), with Custom
      Dictionary where the provider keeps one; without a provider Thesaurus and Translate are disabled
      with the reason. Word's Options > Proofing reads and writes the document's Hide spelling errors
      and Hide grammar errors (`w:hideSpellingErrors`, `w:hideGrammaticalErrors`), and its Spelling
      leaves out runs marked Do not check (`w:noProof`). The shared dialogs are covered by
      `src/ui/src/proofing/proofing.test.ts`. Open: a
      built-in grammar engine, dictionaries of our own (none ship, by choice), marking a provider's
      findings in the text, and Visio's Thesaurus.
- [x] **P1** Excel Picture Format and Shape Format contextual tabs: styles from the shared
      DrawingML catalogues (42 theme styles, 35 presets, 28 picture styles), fill, outline,
      effects, size, Alt Text, Reset and Compress for one or several drawings; Excel 16 reopens
      them (`xlsx/edit/drawing-format.ts`, 2026-11-26).
- [x] **P1** Excel draws Picture Style 3-D in the worksheet: bevels lit from the light rig and
      material, 3-D rotation and the perspective and isometric camera presets, through
      PowerPoint's shared camera and bevel lighting (`src/ui/src/xlsx/grid/picture-3d.ts`, loaded
      on first use). Approximate: one flat projected face, no extrusion sides or contour, no
      perspective-origin correction, and a picture also rotated in 2-D is turned after the camera.
- [x] **P1** Excel draws Picture Style inner shadows, fading reflections, soft edges and
      compound borders on worksheet pictures, including grouped pictures. Checked against
      an Excel 16 export. Chromium pixel tests cover all six bindings in
      `e2e/xlsx/picture-styles.spec.ts`. The 28 styles round-trip in
      `src/core/xlsx/edit/drawing-styles.test.ts`.
- [x] **P1** Word Picture Format has Adjust, all 28 Picture Styles from the shared catalogue,
      Picture Border, Picture Effects, Arrange (shared with Shape Format) and Size. See the Word
      ribbon section for individual commands and remaining gaps.
- [x] **P1** PowerPoint Shape Format resizes selected shapes and text boxes in one undo step.
      Width and Height keep each position and respect each aspect lock, as measured with
      PowerPoint 16 `ShapeRange`. All five bindings save and reopen the result
      (`e2e/pptx/merge-shapes-crop.spec.ts`, `shape-dimensions.test.ts`).
- [x] **P1** Shared chart Format pane analysis: several trendlines per series (a section each, Add
      trendline) and custom error-bar sources as values or a range (`chart/edit/error-bar-source.ts`;
      Excel reads its workbook, Word and Visio only cells the chart caches). Stacked groups move
      their first or last series to the secondary axis and merge back (`chart/edit/secondary-axis.ts`);
      PowerPoint saves the move through the same operation, so PowerPoint 16 reads the moved series
      on axis group 2 (`chart-neutral-save-series-axis.ts`, 2026-11-16).
- [x] **P1** Chart picture fills are drawn by `src/core/chart/render` (stretched, tiled with
      `a:tile` scale, offset and alignment, stacked along bars for `c:pictureOptions`, with
      transparency) on series, points, the plot area and the chart area, and Word, Excel and Visio
      offer Picture or texture fill, saving pending pictures through `chart/picture-parts.ts`.
      Tiles mirror by `flip`, `stackScale` stacks one picture per `c:pictureStackUnit` and
      `a:srcRect` crops the picture; picture effects other than transparency are not painted.
- [x] **P1** PowerPoint's chart Format pane edits several trendlines per series (type, order,
      period, forecasts, equation and R-squared, Add trendline) and error bars (amount, direction,
      end caps and custom values) in all five bindings; custom error amounts are literal values
      (PowerPoint's model keeps no custom range).
- [x] **P2** Excel draws the shapes over a chart (`c:userShapes`) on the sheet and in the PDF
      export: the chart drawing part is read with the sheet's shape reader in the `cdr` namespace
      (`xlsx/read/chart-user-shapes.ts`), each anchor is resolved for the chart's drawn size and
      zoom, and the sheet shape painter draws them over the chart's SVG
      (`xlsx/layout/chart-user-shapes.ts`); the part is kept unchanged on save. A picture or chart
      inside the drawing part is reported and not drawn, and a chart inside a group shows without
      its shapes (2026-12-13). PowerPoint projects them over the chart, and Word draws them (below).
      Evidence: `xlsx/chart-user-shapes.test.ts`, `ui/src/xlsx/grid/drawings.test.ts`.
- [x] **P2** Word draws the shapes over a chart (`c:userShapes`) in Print Layout and the PDF
      export: the chart drawing part is read through the shared reader (`chart/user-shapes.ts`,
      the SmartArt drawing reader with the `cdr` namespace), each anchor is resolved for the chart's
      drawn size, and the shapes are painted on top of the chart by the Word shape painter with
      their text laid out as text boxes (2026-12-13). Evidence: `chart/user-shapes.test.ts`,
      `docx/chart-user-shapes.test.ts`.
- [x] **P2** Equation ownership audited: all 11 non-test `latex-*` and `omml-*` modules in
      `src/ui/src/pptx/render` are re-export facades over `ooxml-core/math`; none contains duplicate
      conversion logic. The shared math suite and four facade regression files pass (192 and
      170 tests).
- [ ] **P2** E-mail to PDF (`ooxml-core/email`, [e-mail import](../shared/email.md)) lays HTML bodies
      out with tables (`colspan` and `rowspan`), boxes, backgrounds, `cid:` / `data:` background
      pictures, solid, dashed, dotted and double borders, simple left and right floats, one-line
      flex rows and simple `<style>` rules (#702; 2026-12-17 evidence:
      `email/pdf-layout-css.test.ts`, `email/pdf-layout-float.test.ts`), with right-to-left text and
      joined Arabic letters (#1141), inline `<svg>` drawings (#1143; `<use>` of an element of the
      same drawing, with bounded depth and copies, a symbol's view box not applied) and `<noscript>`
      content (#1142; 2026-12-18 evidence: `email/pdf-layout-rtl.test.ts`, `email/pdf-svg.test.ts`).
      Still open: Arabic mark positioning, SVG filters, masks and patterns, grid (printed
      as blocks), wrapping flex rows (one line), `inline-block` columns, text wrapping inside a
      decorated box beside a float (the box is narrowed whole) and pictures other than PNG, JPEG
      and GIF (web pictures are never fetched). An ordinary RTF `.msg` body keeps its paragraph and
      character formatting, PNG and JPEG pictures and its tables with cell borders and merged cells
      (2026-12-22 evidence: `email/rtf-body.test.ts`, `email/rtf-picture.test.ts`); row and
      paragraph borders, nested tables' columns and metafile pictures stay open. Invitations and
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
- [x] **P1** The VBA runner can break on entry, on a line or on demand, step into, over
      and out of calls, and return a bounded call stack and scalar locals. Debugging
      is opt-in per run. Cancellation and wall time limits apply while paused
      (`src/core/vba/run/debug.test.ts`).
- [x] **P1** The editor steps through VBA and selected Basic modules, including ByRef
      calls. F9 and the gutter set breakpoints. Locals and Watches show scalar values in
      the selected stack frame (`src/ui/src/vba/session/debug.test.ts` and
      `e2e/xlsx/vba-debug.spec.ts`).
- [ ] **P2** The debugger still needs object expansion and editing suspended variables. Both wait
      for `vba-interpreter`: 0.2.104 passes `InterpreterDebugger.onPause` a frozen copy of the
      scalar locals and accepts only a command. Needed on the pause it hands over:
      `assign(frame, name, value)`, which converts as `Let` and reports the VBA error;
      `expand(frame, path, start, count)`, a page of array elements, record fields or class
      variables that never runs a `Property Get`, with object and array locals listed by type and
      bounds; and `evaluate(frame, expression, limits)`, which does not queue behind the paused run
      ([what is missing](../shared/vba.md#what-the-debugger-cannot-do)).
      Expression watches and breakpoint conditions read copies of the selected frame's scalar
      variables and the project's constants. Watching module variables, objects, arrays,
      long text and procedure calls needs that `evaluate`.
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
      worksheet and range values with bounded scalar and array edits, relative subranges
      and SpecialCells for blanks, constants, formulas, the last cell and visible areas.
      WorksheetFunction supports 13 aggregates,
      four lookup and reference functions, four conditional counts and sums and
      95 more through the formula engine (entry `ooxml-core/vba/run/excel`), each compared
      with the same formula evaluated in Excel, not with a `WorksheetFunction` call
      (the rest, such as Subtotal and the reference-only ones, remain open).
      Excel macros can change the font, text wrapping and the interior (color, pattern,
      pattern color, color index, theme color and tint) of a range and clear formats.
      `Range.Characters(start, length).Font` reads and writes the runs of a text cell
      (mixed values read as Null; start and length clip as in Excel, checked through COM);
      gradient fills, `Characters` on several cells and the mixed value of `Range.Font` over
      a rich-text cell remain open.
      Worker tests cover named ByRef writes and binary strings in dictionary keys,
      arrays and host calls. Calc supports used-area cursors and selection.
      Calc macros can set cell background, font and wrapping on cells, ranges
      and cursors. ODS preserves automatic and explicit black text colors.
      Word exposes main-body ranges, paragraphs, literal Find and Replace and inline text edits.
      Word and Writer macros can change font name, size, bold and italic on text.
      Paragraph alignment and spacing support undo and saving. Automatic and
      line-based spacing remain open. Word formats runs and paragraphs in plain
      table, row and partial-cell ranges. End markers alone are unsupported.
      Word supports typing properties at the active insertion point and ignores
      font changes on detached, collapsed ranges. Writer formats word interiors
      and retains insertion properties at boundaries until the document changes.
      Language-specific word boundaries may differ.
      Word and Writer navigate existing horizontal and vertical merges and edit
      visible cells. Writer exposes `CellName` and `RowSpan`. Word supports
      `Cell.Merge` and `Cell.Split` in plain tables with undo and save/reopen tests.
      Writer table cursors navigate, select, merge and split a single cell into
      rows or columns. Splitting multiple selected cells, vertical navigation
      in irregular grids, hidden continuation text, nested tables and some
      partial-range counts remain open.
      Writer supports paragraph navigation, enumeration and literal search and replacement.
      DOCM and ODT browser checks cover file selection, consent, macro edits,
      undo, redo and reopening a saved copy across six Word bindings.
      Selected plain Basic modules can assign objects to Object, Variant and implicit variables without Set.
      Local Basic record arrays and ten UNO data types support typed fields and `CreateUnoStruct`.
      Selected Basic libraries support calls by Library.Module.Procedure.
      Applications can list OpenDocument Basic modules and preview the selected
      source and procedures before granting consent.
      PowerPoint exposes slides, title placeholders and
      shape text with literal Find and Replace. Impress supports slide navigation, top-level
      shape selection and text cursors. Both can format selected characters with a font
      name, size, bold, italic and single underline. Ambiguous Impress font values need
      `getPropertyState`. Visio exposes drawing pages, shape text and selected ShapeSheet cells. Both
      have editor-backed writes. Excel binds worksheet modules by unique code name and
      runs worksheet and workbook change, selection and activation handlers before
      the next VBA statement. The editor also sends these events for local cell edits,
      selection and sheet switches after consent. Ctrl+Enter and multi-area clears send
      one change per affected sheet. Workbook events can cancel Save, Save As or File > Close
      and report save success or failure. Additional event types, wider object model coverage
      and native comparisons remain open
      ([VBA](../shared/vba.md)).
- [x] **P2** Editors run embedded UserForms with labels, text boxes, check boxes, command,
      option and toggle buttons, single-column list and combo boxes, spin buttons and
      scroll bars. Hosts support modeless forms and one modal form at a time. Macros fill
      and read lists, and user and macro changes raise Change, Click, SpinUp, SpinDown and
      Scroll. Option groups, tab order, Default and Cancel buttons and SetFocus work from the
      keyboard, and multi-select lists toggle rows with a click or Space. End, Reset and a
      failed Initialize, trapped or not, return a form to its design
      ([form controls](../shared/vba.md#form-controls), `src/core/vba/run/form-choices.test.ts`,
      `src/core/vba/run/form-review.test.ts`,
      `src/ui/src/vba/session/forms.test.ts`, `e2e/xlsx/vba-form.spec.ts`).
- [ ] **P2** UserForms with nested frames do not open: `readVbaUserForm` in `ole2` returns no
      design for a form with a container site or a nested storage, so the reader must
      support them there first. Multi-line text boxes, three-state check boxes and toggle
      buttons, multicolumn lists, MultiPage, TabStrip and Image controls, control events with
      arguments (KeyDown, BeforeUpdate, DblClick) and a designer also remain open. The order
      of option and spin button events is not compared with Office.
- [ ] **P2** Calling `UserForm_Initialize` from code runs the handler again on a loaded form, from the
      form's module and through the form's name (`src/core/vba/worker/form-initialize.ts`,
      `src/core/vba/run/form-initialize-call.test.ts`). A call through a
      variable that holds the form, in a `With` block, through `CallByName` or from the Immediate window still does
      nothing. That part waits for `vba-interpreter`: `UserForms.procedure` should run the handler
      when the call names it and the form is loaded, instead of returning at once
      ([UserForms](../shared/vba.md#userforms)).
- [ ] **P2** UserForm list boxes with `MultiSelect` set to `fmMultiSelectMulti` move to the row a
      typed letter starts, by the design's `MatchEntry` (`src/ui/src/vba/user-form.test.ts`;
      not compared with Office). Macros cannot read or set `MatchEntry`
      ([form controls](../shared/vba.md#form-controls)).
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
- [ ] **P2** In a high-contrast (forced-colors) theme, the text of some primary buttons, such as Share
      and a Word dialog's main button, is hidden behind the browser's own text background. Seen in one
      screenshot of Word; the other products and dialogs were not checked.

## Excel

- [x] **P2** R1C1 reference style is available in File > Options > Formulas. The editor
      displays and accepts relative, mixed and absolute references, numbers column headings,
      and saves the setting in `calcPr refMode`. SpreadsheetML formulas use A1 as specified.
- [x] **P2** Excel applies the reference style in additional formula and range dialogs.
      Besides cell editing, the formula bar, Show Formulas, the Name Box and Go To, the formula
      and range fields of dialogs show and read R1C1 (relative references from the active cell,
      or a rule's top left cell): New Name and the Name Manager, conditional formatting rules,
      operands, value scale thresholds and Applies To, Data Validation, Page Setup's print area
      and titles, Consolidate, Advanced Filter, Create Table, Resize Table, Create Sparklines,
      Scenario changing cells, Add Watch, PivotTable source and destination, Goal Seek, Data
      Table, Text to Columns and Forecast Sheet (`src/ui/src/xlsx/dialogs/reference-style.ts`).
- [ ] **P3** Check whether Excel shows Insert Hyperlink's "Type the cell reference" in R1C1;
      the editor keeps it in A1.
- [x] **P1** Export a workbook to PDF in Node with selectable text, shared print pagination,
      worksheet selection, repeated titles, headers and footers, and vector charts and shapes
      (`ooxml-core/xlsx/pdf-export`, #487).
- [x] **P1** Headless PDF preserves manual breaks on an automatic-fit axis and lets text flow
      into empty neighbouring cells. Same-font Excel comparisons matched page breaks and
      searchable text with print areas, repeated titles, headers and footers (#487).
- [x] **P2** The [Excel workbook and PDF corpus](public-corpus.md#excel) measures round-trip preservation
      and native PDF output across Excel and Calc fixtures. It caught an unset print scale that
      blocked export, hidden shapes that extended pagination and blank font-formatted cells that
      added empty print pages.
- [x] **P2** Implicit print areas start at A1. Excel prints two pages for content at A60 and three
      for content at Z1, including the leading blank pages. An explicit print area starts at
      the selected range.
- [x] **P2** PDF export paints supported worksheet form controls using their linked values.
      The corpus checkbox and option button print with selectable captions. A control whose
      Print Object setting is off stays off the page.
- [x] **P2** PDF pagination uses print-specific font metrics and the printed bounds of rotated
      shapes. Page counts match all 63 native Excel references in the public corpus.
- [x] **P2** Worksheet PDF renders cached SmartArt with selectable labels, interprets rotated shape
      anchors, and paints the border segments stored along merged ranges. Wrapped text can expand
      automatic rows with no saved height during PDF export.
- [x] **P2** Headless PDF can use Calc-style grid measurements and empty-page handling.
      The opt-in Calc print profile matches the public corpus page counts, including header-only
      sheets, hidden drawing extents and fractional row heights saved by Calc.
- [x] **P2** The Calc PDF profile fits General-format numbers to the column, preserves literal
      cell line breaks, paints overflow beyond the implicit used range on the final horizontal
      page, and continues footer page numbers across worksheets. It also paints authored table
      fills and borders and the Light 1 and Medium 2 table styles measured by the corpus.
- [x] **P1** Tables draw their table style in the grid, print preview and the Excel PDF profile:
      the 60 built-in styles come from the ECMA-376 Part 1 `presetTableStyles.xml` attachment, and
      the header row, total row, banded rows and columns and first and last column options are
      followed. Direct cell fills, borders and fonts win over the style. Still open: theme tints
      resolve one step from Excel's (Medium 2 banding draws `DAE2F3`, Excel `D9E1F2`).
- [x] **P2** The Calc PDF profile uses proportional bubble areas and Calc-style bubble plot
      spacing, distinguishes line series in chart legends, and prints pivot report borders and
      total captions from the cached layout.
- [x] **P2** Calc PDF export uses the single-measure header and inherited formats of filtered
      pivots, and expands compact cross-tab row labels within the existing print pages. The
      chart-family corpus covers Calc histogram bins, the stock closing-price legend and
      Calc's placeholder for unsupported waterfall, treemap and sunburst series.
- [x] **P2** Calc PDF export refreshes the tabular date-filter report whose timestamps share
      displayed date labels. The corpus matches the refreshed 13-record total and the Chinese
      cross-tab measure caption with an embeddable CJK font supplied by the host.
- [x] **P2** The tabular pivot's source sheet uses Calc's reference-device column widths and
      automatic row heights. Calc chart PDFs apply the theme font substitution, and the
      waterfall fallback uses the source values for its visible axes.
- [x] **P2** Calc PDFs use Calc's Arial column measurements, keep merged titles aligned across
      page breaks, and show array braces and Calc's compatibility operator names in formula captions.
- [x] **P2** Imported Calibri columns and wrapped text use Calc's reference measurements. The
      optimal-row-height workbook matches extracted text, including the narrow Arial paragraph.
- [x] **P2** Calc chart PDFs measure plot margins with their print fonts, use Calc's candle width
      and legend spacing, and match extracted text on the second and third chart-family pages.
- [x] **P2** Calc PDFs use right alignment for automatic logical and error cells, flatten unwrapped
      rich lines, and propagate unsupported array-operator errors through the print workbook.
- [x] **P2** Calc PDFs retain imported array operator captions, apply matrix result rules and
      recalculate saved automatic heights for standard text rows using Calc's row metrics.
- [x] **P2** Calc PDF export uses Calc's calendar for early dates, prints missing pivot members
      as `(empty)`, and fits saved automatic rows with literal line breaks to their printed text.
- [x] **P2** Calc PDF preserves cumulative glyph positions in wrapped cells with authored line
      breaks. The first page of the Excel features workbook matches the reference.
- [x] **P2** Worksheet PDFs retain DrawingML character spacing and explicit kerning. Calc PDF
      shapes use the supplied font metrics, and collapsed dropdowns print their selected value.
- [x] **P2** Calc PDF stages rich and multiline cells after ordinary text on each page. The
      corpus matches the extracted two-line table header and keeps its automatic row height.
- [x] **P2** Calc PDF clips overflowed text using Calc's visible-width rule. All 20 pages of the
      dynamic-array workbook match the extracted reference text.
- [x] **P2** Calc PDF applies the native font selection when flattening a paragraph break in
      unwrapped rich text. The preserve-space workbook matches the reference text and raster.
- [x] **P2** Calc column and combination charts use Calc's printed title, plot and axis geometry.
      The Excel features and chart-family workbooks match Calc's extracted text on all chart pages.
- [x] **P2** Calc PDF clips overflowing cells within both print margins and repeats numeric
      format fill in the available width. The page-view and table-style workbooks match extracted text.
- [x] **P2** Calc PDF preserves numeric logical formats on fixed-height rows and uses the
      Calc print font substitution for text in cached SmartArt. The formats workbook matches extracted text.
- [x] **P2** The Calc PDF uses the imported dependency cache when a horizontal data table is
      evaluated at the inferred print boundary. The public corpus matches the extracted text
      and page counts of all 66 Calc workbook references.
- [x] **P2** Calc PDF draws shared worksheet borders over the cell fills with Calc's line
      widths. Automatic row heights account for single-line wrapped text and thicker borders.
- [x] **P2** Calc PDF includes both strokes at the right and bottom of the clipped worksheet
      frame. Compact, outline, and cached pivot reports match, including when captions spill.
- [x] **P2** Calc PDF prints Excel hairline borders as solid tenth-point strokes.
- [x] **P2** Calc PDF fills adjacent cells of the same colour together, removing hairline seams
      through table headings.
- [x] **P2** Calc PDF uses the extended chart gridline defaults for histogram and waterfall
      charts. The second and third chart-family pages retain their extracted text match.
- [x] **P2** Calc PDF paints Light 8 and Light 9 table styles. Automatic row measurements
      include implicit heights and the font used by the expanded pivot's printed captions.
- [x] **P2** Calc PDF maps cell rectangles and text insets to the print device's physical units.
      The outer worksheet borders remain visible at the first printed row and column.
- [x] **P2** Calc PDF fits the geometry and selectable text of cached SmartArt into its worksheet
      anchor using the bounds of the rendered selection.
- [x] **P2** Calc PDF uses the cached SmartArt line heights and paragraph spacing to position labels.
- [x] **P2** Calc PDF uses the recorded SmartArt bounds for glyph proportions and snaps the
      fitted font height to the reference device. The SmartArt fixture matches the raster.
- [x] **P2** DrawingML's snip-and-round rectangle uses its first adjustment for the upper-left
      radius and its second adjustment for the upper-right chamfer.
- [x] **P2** Calc PDF resolves DrawingML shape tints and shades with Calc's gamma curve and
      rounds shape outlines to its drawing device units.
- [x] **P2** Calc PDF uses the workbook's default font for headers and footers and accounts for
      the measured header height when positioning the worksheet body.
- [x] **P2** Calc PDF positions scaled header and footer text in whole document twips and truncates
      cumulative glyph advances. The scaled-page workbook matches the Calc reference.
- [x] **P2** Calc PDF paints conditional data bars with Calc's imported lengths, gradients, and
      zero-axis strokes.
- [x] **P2** Calc PDF draws clipped colour bands for gradient data bars on the print device grid.
      All five gradient bars in the Excel features workbook match the reference.
- [x] **P2** Calc PDF paints conditional-format icons at the cell's lower left. The traffic
      lights in the Excel features workbook match, and other sets use the shared icon artwork.
- [x] **P2** Calc PDF resolves system theme colours through Calc's import palette and snaps
      dashed zero axes to the print device grid. The theme-colour data bar PDF matches.
- [x] **P2** Calc PDF evaluates standalone x14 cell comparisons and expressions using their
      original priority and inline style. Both pages of the conditional-priority workbook match.
- [x] **P2** Calc PDF places major and minor tick marks on histogram and waterfall axes using
      the extended chart plot bounds and stroke widths.
- [x] **P2** Calc PDF positions extended-chart and stock legend labels using their printed
      fonts, sizes extended-chart keys from the caption font, and uses the stock wick stroke
      for the closing-price key.
- [x] **P2** Calc PDF maps histogram and waterfall axis labels to the print device grid and
      matches automatic plot and label insets more closely for stock and combination charts.
- [x] **P2** Calc PDF measures line-chart legends with the printed font and uses physical key,
      marker and gap sizes for classic line and combination charts.
- [x] **P2** Calc PDF uses the print grid for column chart labels, reserves the plot's right edge
      inside the chart border, and sizes square legend keys from the legend font. All three pages
      of the Excel features workbook match the Calc reference text and raster.
- [x] **P2** Calc PDF aligns bubble chart axes to the print grid and uses the measured label
      advances of extended chart categories and unsupported-chart captions.
- [x] **P2** Calc PDF uses measured advances for extended-chart value labels and fallback legends.
      Waterfall value labels align to the printer grid and the reserved legend width follows the
      painted font.
- [x] **P2** Calc PDF clamps chart markers to their cells and aligns printed column and
      combination chart titles and category labels to the drawing device.
- [x] **P2** Calc PDF uses the printed bounds for histogram bins, column value labels and
      the keys in combination-chart legends.
- [x] **P2** Calc PDF automatically positions classic chart titles using the printed font's
      ascent and measures their horizontal advances separately from the axes.
- [x] **P2** Calc PDF prints unsupported-chart captions at their physical font size and retains
      the measured line widths that determine clipping at the page edges. Proportional glyph advances
      preserve spacing within these captions.
- [x] **P2** Calc PDF cell text uses standard Latin ligatures from supplied fonts and preserves
      the original text for selection and extraction.
- [x] **P2** Calc PDF resolves authored rich-text run fonts independently of the cell's font.
      A regular run can follow bold text in the same cell.
- [x] **P2** Calc PDF embeds glyph advances at Calc's whole-thousandth-of-an-em precision.
- [x] **P2** Calc PDF rounds worksheet drawing font heights to the same printer grid as
      chart text, including equation fallback text.
- [x] **P2** Calc PDF positions unscaled, uncentered worksheet margins on the printer grid.
      The hidden named-ranges workbook matches the reference.
- [x] **P2** Calc PDF centers horizontally centered worksheets in whole document twips before
      converting to page coordinates. This aligns the columns of the scaled optimal-row-height sheet.
- [x] **P2** Calc PDF stops horizontal frame strokes at page splits. All four pages of the
      shared date-group pivot workbook now match the reference.
- [x] **P2** Calc PDF paints shared frame borders from top to bottom. The mixed-color
      table-style fixture matches the reference.
- [x] **P2** Calc PDF snaps each row of a Calc-authored sheet to the printer grid. This keeps
      shaded rows aligned across the page-view workbook.
- [x] **P2** Calc PDF measures scaled cell baselines on the printer device and aligns text on
      the document grid. This preserves scaled bottom and center alignment.
- [x] **P2** Calc PDF imports authored default and individual column widths using the same
      character-width conversion. Both pages of the saved 10 mm row-height workbook match.
- [x] **P2** Calc PDF respects regular header and footer font styles saved as Normal or Normál.
      It keeps the reference-device spacing when a local fallback font supplies the glyphs.
- [x] **P2** Calc PDF clips header and footer text to the printable width and retains the
      cumulative font advances of unscaled runs. The mixed-font fixture matches with the reference fonts.
- [x] **P2** Calc PDF positions header and footer fields using the advances of the preceding
      text runs. The number-locale workbook matches the reference.
- [x] **P2** Calc PDF uses supplied fonts for localized SimSun, NSimSun and Microsoft YaHei family
      names. The whitespace-preservation workbook matches when SimSun is supplied.
- [x] **P2** Calc PDF prints sparkline columns, win/loss bars and markers. The sparkline
      workbook matches the Calc reference, including its clipped line and axis strokes.
- [x] **P2** Calc PDF reserves the imported header line for a header picture. The body of the
      header-image fixture matches the Calc reference.
- [x] **P2** Worksheet PDF export retains the equation fallback font. Calc print also allows
      unwrapped equation fallback text boxes to grow when the workbook enables shape autofit.
- [x] **P2** Calc PDF uses the embedded PNG resolution to place crop edges in physical coordinates.
      The cropped picture in the cell-anchored drawing fixture matches the reference.
- [x] **P2** Calc PDF centers scaled cell text before rounding the font for paint. The
      cell-anchored drawings workbook matches with the reference fonts.
- [x] **P2** Calc PDF keeps drawing strokes past the used grid on the final slice of an implicit
      print area. The rotated displacement fixture matches the reference.
- [x] **P2** Worksheet PDF export applies picture rotation and mirroring, and uses attached SVG
      artwork when it can paint it as vectors. The hidden-graphic fixture matches Calc.
- [x] **P2** Calc PDF retains the authored size of a picture whose two-cell anchor moves without
      resizing. The picture on the second Excel features page matches the reference.
- [x] **P2** Calc PDF writes worksheet text positions at the printer's thousandth-point precision.
- [x] **P2** Calc PDF snaps centered cell text to its printer grid and accounts for the inclusive
      clipping edge before an occupied cell. All pages of the dynamic-array workbook match.
- [x] **P2** Calc PDF reads legacy VML form control positions and constrains their offsets to
      the anchor cells. Excel PDF keeps using the DrawingML positions.
- [x] **P2** Calc PDF draws the print appearances of legacy checkboxes, option buttons and list
      controls, with their caption fonts and compact list row spacing.
- [x] **P2** Calc PDF positions control caption glyphs on the printer grid. The xml-space
      control workbook matches when supplied with the reference's Segoe UI font.
- [x] **P2** Calc PDF paints beveled spin buttons and scrollbar tracks, with thumbs positioned
      from their linked values and sized from their imported ranges and page steps.
- [x] **P2** Calc PDF draws the etched borders of group boxes with a gap sized to the caption.
      The group-box frame and caption in the shapes workbook match the reference.
- [x] **P2** Calc PDF uses Calc's default text insets and kerning for drawing text. This also
      applies to the plain-text fallback of an editable equation.
- [x] **P2** Calc PDF aligns list and range controls on the print grid and paints the scrollbar
      track on either side of its thumb. The shapes workbook matches with the reference fonts.
- [x] **P2** Calc PDF can use the reference display DPI for default column padding and legacy
      control offsets. Native Calc replays establish the 144 DPI setting for nine references.
- [x] **P2** Calc PDF remeasures automatic wrapped rows from Calc-authored sheets when the
      reference display DPI changes. The second optimal-row-height page matches the reference.
- [x] **P2** Calc PDF uses display line advances when sizing automatic wrapped rows and aligns
      printed text over its full line stack. The table-reference line-break workbook matches.
- [x] **P2** Calc PDF uses the same multiline baseline metrics for explicit line breaks in
      unwrapped text. The escaped Unicode workbook matches the reference.
- [x] **P2** Calc PDF remeasures imported automatic rows saved below the sheet's default height.
      All four pages of the Strict OOXML workbook match the reference.
- [x] **P2** Calc PDF applies its default height to rows without an authored sheet format and
      positions underlines and strikeouts from font metrics. All five formatting pages match.
- [x] **P2** Calc PDF remeasures automatic color-scale rows at the configured display DPI.
      Both pages of the color-scale workbook match the reference.
- [x] **P2** Calc PDF uses a whole percentage for fit-to-page print scaling, keeping the largest
      percentage that fits the requested page limits.
- [x] **P2** Calc PDF applies the print zoom to worksheet fonts with the reference device
      rounding. This covers single-line cells and wrapped text.
- [x] **P2** Calc PDF maps explicit imported row heights to the same print device grid as default
      rows. Printed rows leave the workbook's saved heights intact.
- [x] **P2** Calc PDF recomputes automatic row heights even when Excel records a thick border flag.
- [x] **P2** Calc PDF measures right-aligned worksheet text at the original font size. The
      date and Boolean filter pivot workbooks match their references on every page.
- [x] **P2** Calc PDF uses physical font sizes and descents for worksheet text and outlines
      the value cell of the tabular pivot's empty filter. All four tabular pivot pages match
      the reference text and raster at the corpus comparator's tolerances.
- [x] **P2** Calc PDF measures the expanded pivot's rows and columns on the print device grid
      and positions the mixed-script caption using its fallback font. Both pages of the Chinese
      compact pivot match the reference text and raster at the corpus comparator's tolerances.
- [x] **P2** All 66 workbooks in the pinned Calc PDF corpus match page counts, extracted text
      and raster output at the corpus comparator's tolerances with the reference fonts. All 63
      available Excel PDF references match page counts.
- [ ] **P2** Extend Calc PDF coverage beyond the current corpus for pivot refresh, cross-tab
      layouts, worksheet styling, drawings and charts.
- [x] **P2** Headless worksheet PDF prints rich-text runs (font, size, bold, italic, underline,
      strike, colour, superscript and subscript) wrapped and aligned across runs, and header and
      footer pictures (`&G`) at Excel's printed size and section. Against Excel's own PDF of
      `excel-rich-print.xlsx` (`generate-excel-rich-print.ps1`): run fonts, sizes, colours, line
      breaks, line pitches (15.24 and 18.24 pt), script sizes and offsets (within 0.05 pt) and
      decorations match, and header picture sizes and margin positions match within 0.2 pt. A run
      with its own properties no longer takes the cell's underline or theme font, in the grid
      too.
- [x] **P2** Headless worksheet PDF preserves run styles in rotated and vertical text.
      Bottom-aligned stacks keep their final baseline when the first glyph changes size, as
      measured in Excel 16. The Excel print profile also widens pictures after header text by
      0.13 em and draws supported EMF header pictures (`src/core/xlsx/pdf-export/rich-print.test.ts`).
- [ ] **P2** Headless worksheet PDF output still places wrapped and multi-line cells up to
      4 pt from Excel's baselines and leaves out some drawing effects. Icon sets, sparklines and
      in-cell pictures inside the printed range print where the grid shows them (a sparkline
      beyond it is reported as left out), and plain outlines of rectangular
      pictures print too (`src/core/xlsx/pdf-export/cell-decoration.test.ts`), none of them
      measured against Excel's PDF; other picture frames, shadows and image adjustments, and
      pictures and charts inside groups, are reported as left out.
      The Calc print profile omits header and footer pictures. Excel printer-dependent
      pagination across additional printer settings, right-to-left layout, and remaining visual
      differences with Excel and Calc still need parity work.
- [x] **P2** Automatic rows (AutoFit, rows without a saved height on screen and in print) follow
      the font family as well as the size (#738): Excel's measured rows for 27 families
      (`src/core/xlsx/layout/row-line-heights.generated.ts`). Calibri and unmeasured families keep
      Calibri's table.
- [x] **P3** Automatic rows follow the bold, italic and bold italic faces too: Excel's measured
      rows for the same families and Calibri, kept as the pixels each face adds to the regular row
      where it differs (23 family faces, among them bold Arial, Times New Roman and Courier New).
- [ ] **P3** Rows for 96 dpi outside the sizes measured at 96 dpi (every face but the regular
      one) come from a 144 dpi measurement at the same pixel em, which can be a pixel off.
      Known and tracked here after #752.
- [x] **P2** A printed automatic row with wrap text keeps the line count of the screen column,
      at the printer's line height, while its text is laid out for the printed column (#752).
- [x] **P2** That screen line count follows Excel's wrap rule (`xlsx/layout/wrap-fit.ts`): the
      font's whole-pixel advances at its pixel em, against the column less `2 * ceil(digit / 4)`
      px, plus the larger of 3 px and one pixel per `4 * mdw` px of text; the printed text breaks
      at the printed column less `2 * ceil(digit / 4) + 4` printer pixels (#752). Measured through
      Excel's COM automation and PDF export over about 30,000 rows (Calibri, Arial and Times New
      Roman, 6 to 36 pt, columns of 40 to 420 px, three Normal fonts), all reproduced.
- [x] **P3** The whole-pixel advances cover 14 families (Calibri, Calibri Light, Aptos, Aptos
      Display, Aptos Narrow, Arial, Times New Roman, Cambria, Segoe UI, Courier New, Consolas,
      Verdana, Tahoma, Georgia) in their four faces, at the screen's pixel ems (8 to 48) and the
      600 dpi printer's for every half point from 6 to 36 pt, for printable ASCII and the accented
      Latin letters whose design advance is their base letter's (`xlsx/layout/hinted-advances.ts`,
      loaded on demand). Italic text is measured `floor(ascent / 5)` px wider, an indent level
      takes three of the Normal font's spaces (15 px at 144 dpi for Calibri 11, 63 printer
      pixels), and the printed text breaks on the printer's whole-pixel advances (#752). Checked
      through Excel's COM AutoFit (about 27,000 new rows, and the 27,000 earlier ones still) and
      its PDF export (about 2,100 rows): all reproduced, but for 6 of 1,728 rows of accented text
      in Arial and Times New Roman, whose hinting moves some accented letters a pixel from their
      base letter, and 2 rows whose 8 indent levels are wider than their 100 px column.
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

- [x] **P1** The shared XLSX reader and streaming row reader handle Strict SpreadsheetML namespaces.
      Saves retain the Strict namespaces and use the legacy VML relationship Excel expects.
      Excel and Calc reopen the saved `universal-content-strict.xlsx` corpus workbook.
- [x] **P1** Text XML 1.0 cannot carry (C0 controls other than tab and line breaks, U+FFFE,
      U+FFFF, lone surrogates) never makes a saved part unreadable. SpreadsheetML text and
      attributes (cells, formulas, notes and authors, threaded comments, sheet names, defined name
      comments, data validation messages, hyperlink tips, table columns, filter values, pivot
      captions, chart cache values, document properties) keep it as `_xHHHH_` and a literal `_x`
      escape as `_x005F_`, as Excel 16 saves them (`xml/xstring.ts`, measured by
      `scripts/office/xlsx/record-xlsx-control-chars.ps1`); DrawingML text drops it as Office does.
      Both XML serializers, the pptx builder and the ODS writer drop what is left
      (`xml/xml-chars.ts`). Excel 16 opens the edited `excel-control-chars.xlsx` without repair and
      reads every value back (`xlsx/write/xstring-round-trip.test.ts`, 2026-12-05).
- [x] **P2** Explicitly formatted blank cells survive a save when their format maps to the default
      style. Calc retains the four-page print layout of `pivottable_tabular_mode.xlsx`.
- [ ] **P2** Linked pictures (`a:blip r:link` to a web address) are drawn only when the host sets
      `customization.allowExternalContent: true`, with their crop, rotation, flips, outline, frame
      shape and outer shadow (`src/core/xlsx/read/linked-picture.test.ts`,
      `src/ui/src/xlsx/grid/linked-picture.test.ts`). Left out: their other effects (glow, soft
      edges, reflection, compound outlines and 3-D are painted through an SVG image, which cannot
      withhold the referrer), pictures inside a group, and PDF export (it never requests one).
      Excel downloads them on open, the Excel packages do not by default
      ([powerpoint-external-content.md](../shared/external-content.md), observed 2026-11-19).
- [x] **P1** Excel add-ins retain their `.xlam` package type and unchanged VBA project on save.
      Excel 16 reopened an edited add-in as format 55 with the edited cell and original project
      ([native check](../xlsx/dev/parity-status.md#excel-add-ins), `src/core/xlsx/write/vba.test.ts`).
- [x] **P1** Excel Save keeps add-ins and VBA projects in an Excel package even under a misleading
      OpenDocument name. Save As asks before creating a macro-free `.ods` copy and keeps the
      original open with unsaved changes (`src/ui/src/xlsx/ods-files.test.ts`).
- [x] **P2** Existing Excel templates retain their package kind on save. In standalone Excel,
      File > Save As also converts between a workbook and a template. It uses .xlsx/.xltx
      without retained macros and .xlsm/.xltm when macros are retained. A file name alone never
      makes a macro runnable, and Export names the file according to the package it writes.
- [x] **P1** Every save writes `fullCalcOnLoad="1"` and `calcId="191029"`
      (`src/core/xlsx/write/workbook-part.ts`), so Excel recalculates each saved file and asks to
      save on close. Write it only when cached values may be stale.
      Closed: the source calcPr attributes are kept (calcId included), and `fullCalcOnLoad="1"` is
      written only for a formula without a cached result or after an edit that was not
      recalculated (`Workbook.valuesStale`, set by `edit/session-calc.ts`).
- [x] **P1** Excel Binary Workbook formulas can create the first local sheet link and add
      further sheet and sheet-range references without renumbering existing links. Excel 16
      reopened, recalculated and saved four edited workbooks, including one with a second
      index block based at a row header. See `src/core/xlsx/xlsb/write-sheet-links.test.ts`
      and the six bindings in `e2e/xlsx/xlsb-linked-formulas.spec.ts`.
- [x] **P1** Formula edits can invalidate a binary calculation chain outside its usual
      location if its content type, ownership and record sequence identify a single
      cache. Excel 16 reopened and recalculated both relocated examples in
      `src/core/xlsx/xlsb/write-calc-chain.test.ts`.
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
      transfer with solid fills, outlines and text (font, size, bold, italic, underline, colour,
      paragraph and vertical alignment); a sheet password transfers between
      OpenDocument files (`table:protection-key`, SHA-1 or SHA-256; `xlsx/ods/shapes.test.ts`).
      In a shared workbook, an editor released before this password was read does not know it and
      unprotects such a sheet without asking. One that unfreezes panes and freezes as many rows
      and columns from A1 leaves the start of the earlier pane, which then applies again.
      Custom shapes, paths, connectors, groups, rotated shapes, spacing, lists and effects of text in shapes, custom
      ribbon data and VBA do not transfer. ODF 1.3 has no named sheet views and no per-action
      sheet permissions, and its unsalted digest cannot be made from Excel's password hash, so
      those are reported as lost, as are sparklines, comment replies, note formatting, scenarios,
      custom views, sheet backgrounds, editable ranges and data connections. Broader conversion and native comparisons for both
      formats are open ([format coverage](../xlsx/dev/parity-status.md)).
- [x] **P1** x14 data validation uses the shared validation model and editor. Cross-sheet lists,
      both formula operands, messages, flags, reference updates, clearing and undo survive save;
      unknown rule markup and collection settings are retained. Evidence: the Excel-authored
      `excel-x14-validation.xlsx`, `xlsx/write/validation-extensions.test.ts`, and all six bindings
      in `e2e/xlsx/x14-validation.spec.ts`. Excel 16 reopened edited, cleared and newly authored rules.
- [x] **P1** Rich values and in-cell pictures (`xl/richData`, Place in Cell, linked data type
      cards, FIELDVALUE and dot access on cached fields, and IMAGE() through an opt-in host
      fetcher) are modelled, drawn and saved; Excel 16 reopens them (`xlsx/rich-values.ts`,
      2026-11-26).
- [x] **P1** In-cell pictures are shared in collaboration: the cell names its picture by SHA-256
      and the bytes are stored once per picture in the room, checked on read, up to 4 MB each
      (`xlsx/collab/cell-pictures.ts`; larger pictures cannot be placed while shared). Remaining:
      other value metadata (data types) reaches collaborators as its cached value and resolved
      IMAGE() pictures are not saved. Convert to Floating Picture works while shared (floating
      pictures are shared, see Collaboration below).
- [ ] **P1** Power Query (M) queries are carried verbatim and never run; query tables and
      connections are listed, their properties edited and refreshed only with data a host
      provider supplies. Edit Links lists, changes the source of, updates (through a host
      provider or a picked file) and breaks external workbook links. Evidence:
      `xlsx/links/*.test.ts`, Excel `ChangeLink` and `BreakLink` measurements and reopen checks,
      and `e2e/xlsx/data-connections.spec.ts` in six bindings. Check Status reads the linked
      file through the host provider or a picked file and names missing sheets, and Open Source
      shows that file read-only (`ooxml-ui/xlsx` `dialogs/inspect-link.ts`). Break Link writes the
      saved values into charts that read the link (`links/chart-links.ts`), and refuses while a
      table, pivot cache or unsupported chart part reads it. A refresh that grows a query table
      inserts cells, whole rows or overwrites, following `growShrinkType` (`edit/query-space.ts`).
      Open: DDE and OLE links are listed only; connection types other than text, OLE DB and web are
      listed read-only; a deleted connection that a query table uses is marked deleted as Excel
      does, but what Excel does with it once that table or sheet is deleted too is unmeasured, so it
      stays; table-based (Power Query) refresh is untested against Excel.
- [x] **P1** Threaded comment edits preserve person records, message identities, resolved state,
      mentions and unknown markup. Mention ranges follow edits around their unchanged text;
      copies receive fresh identities. Evidence: `xlsx/write/threaded-comments.test.ts`,
      collaboration regressions and twelve browser cases across all six bindings. Excel 16
      reopened and resaved edited, reopened, duplicated and pasted threads without repair.
- [x] **P2** Creating new @mentions in threaded comments has no editor or host people-directory
      integration. Closed: `customization.people` (a bring-your-own provider, no request by default)
      drives an `@` suggestion list in the comment and reply boxes; picks are saved as `<mention>`
      and `xl/persons/person.xml` records, follow edits around them and are dropped when their label
      is edited. Evidence: `xlsx/edit/comment-mentions.test.ts`, `xlsx/dialogs/comment-mentions.test.ts`
      and the browser spec in all six bindings. Excel 16 reopened a file with new mentions without
      repair, read the text and kept both mentions on resave. Open: the box shows plain text (no
      highlighted mention while typing), the search token ends at a space, and replies cannot be
      added from the editor yet.
- [x] **P1** Pivots outside the bounded profile are read-only: label and value filters, shared
      caches, calculated fields. Closed: label (14 kinds), value (8 kinds) and Top 10 filters
      (`pivot/condition.ts`, `pivot/condition-xml.ts`) on any row field, general calculated fields
      evaluated with the formula engine (`pivot/formula-fields.ts`) and several PivotTables on one
      cache (refreshed together, saved sharing one cache) are read, refreshed, written and edited.
      Evidence: 42 workbooks saved by Excel 16 through COM
      (`__fixtures__/generate-excel-pivot-label-value-filters.ps1`,
      `generate-excel-pivot-calculated.ps1`) load with the computed report equal to Excel's cached
      cells and refresh to the same filters, items and axes.
- [x] **P1** PivotTables with calculated items are read-only. Closed: calculated items
      (`PivotTable.calculatedItems`, `pivot/calculated-items.ts`) on a row or column field are read
      from the cache, evaluated per report cell with the formula engine (each item its sum in the
      cell, a missing one zero; totals add the item's cells; hidden items still feed the formula;
      off the axes the item adds nothing), refreshed, written and edited (Calculated Item under
      PivotTable Analyze > Fields, Items & Sets, typed item names stored as `Field[Item]`).
      Evidence: 9 workbooks saved by Excel 16 through COM (`generate-excel-pivot-calculated.ps1`:
      one item, items on rows and columns, with subtotals, over a hidden item, chained, product,
      division by zero, off the axes) load equal to Excel's cached cells and refresh to the same
      parts; refreshed and edited saves reopen in Excel 16 without repair, and Excel's own refresh
      shows the same cells. See the open item below for combinations.
- [x] **P1** PivotTables with date fields on the axes or Date Filters were read-only. Closed: date
      fields on the rows, columns and values (date cache items, the source column's date format on
      the field and the item cells), Date Filters on a date field on the rows or columns or on the
      date field of a date group (`pivot/date-condition.ts`: every date kind of ST_PivotFilterType,
      `x15:pivotFilter useWholeDay`, the periods relative to today evaluated again at each refresh
      with the session clock) and hidden items on date group fields are read, refreshed, written and
      edited (Filter PivotTable Field). Evidence: 20 workbooks saved by Excel 16 through COM
      (`__fixtures__/generate-excel-pivot-date-filters.ps1`, the dynamic ones on 2026-12-06) load
      with the computed report equal to Excel's cached cells and refresh to the same filters, items
      and axes; the refreshed and edited files reopen in Excel without repair and Excel's own
      refresh gives the same cells. See the open item below.
- [x] **P1** PivotTables over shared caches with slicers were read-only. Closed: several PivotTables
      on one cache with slicers, one slicer connected to several of them (Slicer > Report
      Connections: the selection filters every connected report, a newly connected report takes it
      and a disconnected one drops it, as Excel 16 does), calculated fields beside number and date
      groups, and a number group as the report filter are read, refreshed, written and edited
      (`slicer/connections.ts`, `edit/slicer-connections.ts`). Evidence: workbooks and cells Excel
      16 saved through COM (`__fixtures__/generate-excel-pivot-connections.ps1`); the saved results
      reopen in Excel 16 without repair. See the open item below.
- [ ] **P2** Slicers and timelines themselves are not shared in a room: one that is inserted,
      moved, restyled or deleted while sharing changes for that user only. What they select does
      reach everyone, as the filter of the table or PivotTable, and each user's own slicers and
      timelines follow it, also when the report of the room replaces an unshared one of the same
      name (`slicer/follow.ts`, `collab/pivot-share.test.ts`). A timeline stays as it is, and a save
      may leave it out, when its reports filter different ranges, one of them is gone, or it has
      no field of that name. Reports are matched by name: one that a co-author renames loses its
      connection to the slicers and timelines of everyone else, and one that gets another source
      is disconnected from those that also filter other reports. While a co-author's refresh has
      reached only one of two reports, a save writes them as two caches, and a slicer or timeline
      on both is saved with the first one only.
- [ ] **P1** PivotTables that stay read-only and preserved (`pivot/admission.ts`,
      `pivot/read.ts`): sources outside the workbook (external connections, OLAP and the Data
      Model); a calculated item on a grouped field (Microsoft documents that the field has to be
      ungrouped first), a date field or the report filter field itself; giving one field both a
      timeline and a Date Filter (a file that has both loads as editable when its saved cells are
      the dates that pass both, `pivot/date-report-filter.test.ts`, and stays out of a shared
      room, where it cannot be changed, because older releases cannot save it); label filters on date group fields
      (Excel refuses them through `PivotFilters.Add2`, so they are unmeasured); and a change to
      calculated fields or groups that would split a cache whose reports on both sides have
      slicers. Already editable, with a save and reload in this library but no workbook of Excel's
      to compare: a date field as the report filter, a timeline beside a Date Filter on another
      field, one timeline on several PivotTables (`pivot/date-report-filter.test.ts`) and a
      calculated field over a number-grouped field (`pivot/group-calc.test.ts`). The same holds for
      calculated items beside groups, calculated fields, a report filter or label and value filters
      of other fields, on several fields at once (where they cross, the last formula in solve order
      decides; the expected numbers of that test were worked out by hand, not by Excel) and with
      formulas for single cells: such a report loads as editable only when every
      computed cell equals the one Excel saved (`pivot/calculated-items.test.ts`). As Microsoft
      documents, the summary function cannot be changed while there are calculated items, so only
      Sum value fields can be added; which formula wins when two single-cell formulas overlap is
      unmeasured. Copying a sheet gives a slicer shared by several of its PivotTables a cache of its
      own over the copies (`xlsx/edit/sheet-copy-objects.test.ts`). Reports whose ranges overlap stay
      refused because Excel 16 never saves one (it refuses to create or grow a report over
      another).
- [x] **P2** Phonetic runs (`rPh`) are dropped from shared strings (`read/shared-strings.ts`).
      Closed: `rPh` runs and `phoneticPr` are read onto the cell (`Cell.phonetic`) and written back
      with the shared string. The guide is not displayed, edited or carried by copy and paste or
      collaboration, and `phoneticPr` `fontId` is written as read.
- [x] **P1** Digital signatures are verified on load and shown by state (signed, signer not
      verified, invalid, not verified) in the status bar, a load notice and File > Info, translated;
      a signature that does not verify is never shown as signed, and saving removes signatures as
      Excel does (`src/ui/src/xlsx/signature-status.test.ts`). The editor does not sign workbooks.
- [x] **P2** Named sheet views are read by name (`Worksheet.namedSheetViews`, `read/named-sheet-views.ts`)
      and their part is kept verbatim; ActiveX controls are recognised by their `ax:ocx` part
      (`FormControlObject.activeX`), drawn in the grid and printed from the picture Excel saved for
      them (EMF replayed through the shared metafile converter, `layout/control-preview.ts`), kept
      with their binary persistence, and the load notice and File > Info say they do not run and
      that the Default view is shown (`excel-sheet-views.xlsx`, `generate-excel-sheet-views.ps1`).
- [ ] **P2** The Sheet Views dialog can switch, create, rename, update and delete supported
      views, also while the workbook is shared: the list of views is shared, the view shown is each
      user's own, and collaborators only receive the Default state
      (`xlsx/edit/default-views.ts`, `collab/share-views.test.ts`). Colour filters (with the format
      MS-XLSX 2.6.209 stores in the view) and icon filters on the sheet's AutoFilter are applied and
      saved, and so are date, custom, top 10, dynamic, colour and icon filters on tables (held by
      the view, never by the table part) and sorts by cell colour, font colour and icon (with the
      format MS-XLSX 2.6.213 stores in the level; `edit/named-view-filters.test.ts`). In a sorted
      view, selections shown to and from collaborators are mapped to the sorted rows
      (`collab/view-rows.test.ts`; at most 1,000 rows and 32 pieces of a selection). An editor
      released before colour and icon sorts leaves such a shared view alone. Still preserved
      without being applied: sorts by stroke and sorts of rich values. Two sort levels on one column
      and filters by the Excel 2010 icon sets (3 stars, 3 triangles, 5 boxes, as
      `x14:iconFilter`, MS-XLSX 2.2.4.12) are applied and saved; what is written has not been
      opened in Excel, and it holds no fallback for Excel 2007. A view that filters by such a set
      stays unapplied when no icon rule of the model shows it.
      ActiveX controls never run and their properties and events are not read.
- [ ] **P2** Icon rules with icons of the user's own choice (`x14:iconSet/@custom`) or with a formula
      that turns them on, and those of a PivotTable (`@pivot`), are kept in the file, but not
      drawn, edited, filtered or sorted by. Rules
      and sorts with the 3 stars, 3 triangles and 5 boxes are read and written in the `x14`
      extension (`conditional-extensions.ts`, `write/sort-state.ts`); not opened in Excel. In a room that an older
      release started, the list of rules has none of them, and it replaces the one of a newcomer.
- [x] **P2** Collaboration does not share filters, panes and views, page setup, protection,
      floating images and drawings or document properties (PivotTables and in-cell pictures are
      shared, see above and Ribbon). Closed: the AutoFilter with its criteria, the saved sort,
      frozen panes, split sizes, the view flags, page setup, print options and sheet protection
      are shared one setting at a time, document properties and structure protection in
      `xlsx:book`, and floating PNG, JPEG and GIF pictures up to 4 MB as keyed items with their
      bytes stored once (`xlsx/collab/settings.ts`, `book.ts`, `picture-spec.ts`). Evidence:
      `xlsx/collab/share-settings.test.ts` (two-client convergence, per-user undo, malformed
      entries, older rooms, save and reopen) and `e2e/xlsx/collaboration-settings.spec.ts`. Open:
      shapes, text boxes, SmartArt, form controls and groups (Group and Ungroup are disabled for
      charts and pictures while shared), other picture formats and larger pictures, calculation
      settings, theme and cell styles stay local; zoom, view mode, scroll and selection are each
      user's own by design.
- [x] **P2** `dataConsolidate` references (Data > Consolidate sources) are kept as written when
      rows or columns are inserted or deleted on their source sheet. Excel 16 does the same: 19
      inserts and deletes of rows and columns (before, inside and between the sources, whole source
      deleted) left every `dataRef` unchanged
      (`xlsx/__fixtures__/excel-structural-shifts.json`, `xlsx/edit/structural-shifts.test.ts`).
      The edit ranges, cell watches, smart tags and ignored errors of a sheet do move
      (`xlsx/edit/shift-protected-ranges.test.ts`).
- [x] **P2** Insert cells and delete cells (a band) treat conditional-format and validation ranges,
      merged ranges and tables that the band edge cuts as Excel 16 does (measured,
      `scripts/office/xlsx/record-xlsx-structural-shifts.ps1`, replayed by
      `xlsx/edit/structural-shifts.test.ts`). Conditional-format and validation ranges (and their
      x14 copies) split in Excel's stored order, the part inside the band moving
      (`xlsx/edit/range-math.ts` `splitRangeInBand`); their relative formulas are written against the
      top-left of the ranges' bounding box, so the rule keeps testing the same cells (per-cell
      results match Excel for conditional formats and validations with `=B2>0`). A merged range the
      band cuts is unmerged, after the Insert/Delete dialog asks as Excel does (`bandShiftUnmerges`).
      A table is moved only when the band spans exactly its columns (rows); a delete inside its
      columns (rows) below the header deletes across the whole table, header names included; every
      other case is refused (`xlsx/edit/band-guards.ts`). Defined names and the print area stay.
      A rule with several ranges has its formula rewritten for each range as its cells move and
      splits into one rule per distinct result, as Excel does (measured). A sort state moves only when the band covers its whole
      range, header row included (measured).
- [ ] **P2** Insert cells and delete cells (a band) preserve a single hyperlink range when the shift
      crosses it, and move, resize or remove a link fully covered by the band (measured in Excel 16,
      `xlsx/edit/shift-hyperlinks.test.ts`). Allow Edit Ranges can split when crossed (measured in
      Excel 16); its saved ordering still needs native verification. Ignored errors move with
      their existing cells, leaving inserted cells unflagged, including whole-row and whole-column
      edits (measured in Excel 16, `xlsx/edit/shift-ignored-errors.test.ts`). The
      auto-filter, whose live range and saved range disagree after a band shift in Excel 16,
      keeps the saved-markup rule; Excel 16's worksheet AutoFilter restrictions are covered for
      vertical shifts that would split the filter header and for partial-cell inserts anywhere
      on a sheet with active criteria. Delete Cells shifted left preserves active criteria and hidden
      rows, removes the filter if its full header is deleted, and moves an arrows-only filter only
      when all its cells move together (measured). A right shift starting at or before the first
      arrows-only filter column is refused if it moves only some filter rows, and moves the filter when
      all filter rows move together (measured). Some table filter shifts still differ.
      Excel 16 allows horizontal cell shifts entirely left of a table when the selection
      includes all table rows, including with active filters. A column inserted
      into a table by Insert cells continues the header to its left as Excel does (the recorded
      `hB3` case passes, `xlsx/edit/structural-shifts.test.ts`); deleting every data row of a
      table keeps a one-row table, as in Excel (the recorded `delete-rows-2-to-9` table case
      passes);
      a rule whose bounding-box anchor lies in none of its ranges (Excel splits off the deleted
      cell with `#REF!` and wraps the other formula to `B1048575`) is not reproduced; a multi-range rule is
      not extended into cells inserted inside its bounding box, and Excel's
      piece order for the other multi-range bands is not replicated.
- [x] **P2** A sort state (`sortState` of the sheet, an auto-filter or a table) follows row and
      column inserts and deletes, as Excel does after it reopens a file: every `sortState` and
      `sortCondition` reference moves like a range, a level whose column was deleted is dropped, and
      a state left without levels or data rows is removed (`xlsx/edit/shift-sort-states.ts`;
      header-less sorts and reloaded header sorts are in the recording). Excel's two quirks are
      not mirrored: inside the session that made a sort it keeps the header with the data (deleting
      the header row leaves the range starting at the first data row), and after a reopen it writes
      the first level's reference including the header row; neither changes the columns Reapply
      sorts by. Deleting every worksheet AutoFilter header cell in Delete Rows or Shift Up drops
      the filter and its sort. With active criteria, Shift Up on just the header row deletes that
      entire worksheet row (measured), even outside the filter columns. Inside the body of an active
      worksheet filter, Shift Up likewise deletes an explicitly selected single row or only the
      visible rows of a mixed filter-hidden selection; the filter stays active. The body rule does
      not cover table or PivotTable overlaps, all-hidden selections, multi-row selections with
      manually hidden rows, or selections extending past the filter body. Deleting all body rows
      under a surviving table header now keeps a blank row and its sort keys. Native reopen,
      adjoining filtered ranges and mixed totals selections still need comparison
      (`xlsx/edit/table-body-delete.ts`).
      Left-to-right sorts (`columnSort`) move like plain ranges (not measured).

### Calculation

- [x] **P2** XIRR checks explicit array sizes and retains invalid-entry errors instead of silently
      dropping values or dates. Excel 16 cases cover numeric and nonnumeric entries, earlier
      dates attached to zero cash flows, invalid starting guesses, and save and reopen.
- [x] **P2** XIRR preserves interior blanks in bounded, single-area ranges and retains the
      observed errors in paired cash-flow and date schedules. Excel 16 controls cover two
      references and mixed reference/array inputs, plus save and reopen.
- [x] **P2** XIRR returns what Excel 16 returns for a zero or blank first cash flow (the guess
      halved to below about 5e-9, `#NUM!` for a negative guess or an overflowing first discount),
      `#VALUE!` for a multi-area (union) reference, and the same rate for large and whole-column
      references (`functions/xirr.ts`). Evidence: 194 of 228 cases recorded by
      `record-xlsx-xirr.ps1` (`__fixtures__/excel-xirr.json`, `xirr-excel.test.ts`).
- [ ] **P2** XIRR's solver still ends differently from Excel's for 27 recorded cases, listed in
      `xirr-excel.test.ts`: a guess on the other side of zero from the rate (Excel returns
      `#NUM!`), a schedule with two rates (Excel finds neither), and some guesses far from the
      rate (each side fails where the other converges). Excel's results look like a bracket grown
      from the guess and halved, but the rule that grows it was not pinned down.

- [x] **P1** Text compares as Excel's does. The comparison operators, criteria (COUNTIF and the
      other IF and IFS functions), XMATCH, XLOOKUP, UNIQUE, SORT and SWITCH compare
      linguistically: case-insensitive, accent-, width- and kana-sensitive, "ß" equal to "ss",
      "æ" and "œ" to their letters, ligatures expanded, final sigma equal to sigma, hyphens and
      apostrophes only breaking ties, symbols before digits before letters. MATCH, VLOOKUP,
      HLOOKUP, wildcards and SEARCH compare each character by its simple case folding
      (`src/core/xlsx/formula/text-compare.ts`). Evidence: `excel-p4-cases.txt`, recorded from
      Excel 16 through hidden COM (`excel-cases.ps1 -Corpus excel-p4`), run by
      `excel-parity.test.ts`. Measured with an English locale only.
- [x] **P1** Exact lookups (MATCH, XMATCH, VLOOKUP, HLOOKUP, XLOOKUP) compare numbers exactly, so
      `MATCH(0.3,...)` skips `0.1+0.2` while `=`, COUNTIF and SWITCH still find them equal; the
      General display of `0.1+0.2` is `0.3`. Evidence: the same corpus.
- [x] **P2** In criteria, `~` is literal unless the criterion holds `*` or `?`; MATCH and SEARCH
      always read it as an escape, and a trailing `~` escapes nothing. A blank criterion cell
      matches zeros, not blanks, and DCOUNTA counts empty text. Evidence: the same corpus.
- [x] **P2** Text limits: `&` and CONCATENATE cut text at 32,767 characters, CONCAT, TEXTJOIN
      and ARRAYTOTEXT return `#CALC!` past it, TEXT refuses formats and results over 255
      characters, BASE pads to at most 255 digits, LOWER keeps capital sharp s. Evidence: the same
      corpus.
- [x] **P0** A small workbook can no longer hang or crash the editor when it opens: each
      formula has a work budget priced from measured cost (matrix products, LAMBDA calls, sorting,
      pattern matching, scans an array of lookups or criteria repeats; about three seconds), a text
      budget and an array budget, past which that formula alone is `#NUM!`
      (`src/core/xlsx/formula/values.ts`); a recalculation stops between formulas, keeping the
      previous values, at an optional time limit or when its results would hold too much
      (`recalc-limits.ts`). The Excel editor reads files on the page, calculates on the page as long as
      reading took, and leaves a slower calculation on open to a worker with a ten-second limit,
      receiving only the cells it wrote
      (`src/ui/src/xlsx/workbook-opener.ts`). Evidence: `hardening.test.ts`,
      `calc-results.test.ts`, `workbook-opener.test.ts`.
- [x] **P1** REGEXTEST, REGEXEXTRACT and REGEXREPLACE run on the engine's own matcher
      (`src/core/xlsx/formula/regex/`), so they accept nested quantifiers such as `(a+)+` as Excel
      does, and a pattern that would run past the formula's work budget is `#NUM!` instead of
      hanging. Syntax is still JavaScript's, not PCRE2's, and scans of a whole 30,000-character text
      are 3 to 10 times slower than the browser's native matcher (under 1.5 ms a call). Evidence:
      `regex/differential.test.ts` (3,000 random patterns against the browser's matcher).
- [ ] **P2** Engine limits Excel does not have: a formula's work budget makes MMULT of two
      arrays larger than about 1,400 by 1,400, MDETERM larger than about 1,500 by 1,500 and
      MINVERSE larger than about 1,060 by 1,060 `#NUM!` (left: more work would freeze the page,
      and Excel's own limit there was not found; both do only the updates their result needs). A tail-call LAMBDA recursion ends at 4,095 nested calls (`MAX_LAMBDA_DEPTH`),
      where Excel's reaches 5,459 levels (Excel's plain, accumulator and named recursions end at
      the engine's depth: `__fixtures__/excel-lambda-recursion.json`, `lambda-depth.test.ts`);
      a recursion through MAP, REDUCE or another function that calls a LAMBDA still nests on
      the JavaScript stack and can end before that depth (`#NUM!`).
      Only the calculation on open has a time limit: a recalculation after an edit of a workbook
      with many slow formulas (each within its budget) still runs to the end on the page, because
      stopping early would leave the formulas it did not reach with stale values (an interrupted
      post-edit recalculation needs a resumable dirty queue and a visible calculating state).
- [x] **P2** Data Sort and the AutoFilter value list order text with the one comparison formulas
      use (`formula/text-compare.ts` `compareText`, used by `edit/sort-keys.ts`,
      `filter-menu.ts` and the slicer item list), not the browser's collation. Measured against
      Excel 16: Data > Sort (ascending, descending, case sensitive) and SORT() give the same order
      on 129 texts (accents, case, hyphens and apostrophes, digits in text, symbols, full and half
      width, kana, ligatures, ß/ss, sigma forms), and the `<` matrix of that list and of
      lists of single characters (721 symbols, accents, 277 letters, dashes, hyphen positions):
      the committed fixture holds the full recorded rankings and all pairs agree except 62 of
      259,560 symbol pairs, all among 31 letterlike symbols (U+2100 block, such as the
      Planck constant) that sort among the letters in Excel and are placed by code point here
      (`__fixtures__/excel-text-order.json`,
      `formula/text-order-excel.test.ts`, `record-xlsx-text-order-*.ps1`, `record-xlsx-text-sort.ps1`).
      Fixed on the way (formulas and SORT changed too): non-ASCII symbols, currency and
      punctuation now sort as Excel's symbol block, acute before grave and the other accents in
      Excel's mark order, hyphens, apostrophes and dashes tie-break by distance from the end,
      the dotless i, the Latin letters with a stroke, half-width kana, kana before Hebrew,
      width variants before hyphen ties, and case sensitivity between the accent and width
      levels (lower first). Find was measured too (Range.Find, 136 cases: whole cell or part,
      match case, wildcards, accents, widths, ligatures, hyphens): it matches character by
      character with simple case folding and ignores nothing, which is what Find already did;
      only the Kelvin sign (`K` matches `k`) differed, fixed with the `u` flag
      (`edit/find-excel.test.ts`). 100,000 texts sort in about the time of the browser
      collator (120 to 180 ms). Equality (`=`, COUNTIF, XMATCH) was recorded for 25 pairs
      (`__fixtures__/excel-text-equality.json`): circled and superscript forms equal each other
      but not the digit, ß equals ss. Still unmeasured: scripts beyond Latin, Greek, Cyrillic,
      Armenian, kana, Hebrew, Arabic, Thai, Hangul and Han, the order of the 31 letterlike
      symbols, and whether the drop-down merges case variants (Excel's list is not readable
      through COM).
- [x] **P2** `INFO`, `ASC`, `DBCS`, `JIS`, `PHONETIC` and `EUROCONVERT` are implemented locally
      (`formula/functions/info.ts`, `text-east-asian.ts`, `euroconvert.ts`; unit tests in
      `info-east-asian-euro.test.ts`; regenerated `docs/xlsx/functions.md`). `INFO("directory")`
      returns `""` and `INFO("osversion")` returns `"Web"` without disclosing host paths or OS details.
- [x] **P2** FILTERXML evaluates XPath locally and spills selected values, with Excel's namespace,
      whitespace, direct-text and value conversion behavior. Evidence: 35 recorded Excel cases,
      core edit/undo/save regressions and `e2e/xlsx/filterxml.spec.ts` in all six bindings. Excel 16
      reopened 35-sheet outputs in both date systems without repair and recalculated matching values.
- [x] **P2** Every Insert Function description has French, German, Spanish and Chinese entries
      (`xlsx/ui/commands/i18n/functions/`), enforced over the whole catalogue by
      `xlsx/ui/localization.test.ts`.
- [x] **P2** External formula integrations (`CUBE*` (7), `WEBSERVICE`, `STOCKHISTORY`, `RTD`,
      `IMAGE`, `COPILOT`, `TRANSLATE` and `DETECTLANGUAGE`) are registered with typed host-supplied
      provider interfaces on `CalcEngineOptions` (`formula/providers.ts`, `functions/cube.ts`,
      `functions/integrations.ts`, plus `createMemoryCubeProvider` in `formula/cube-memory.ts`;
      `integrations.test.ts` and `docs/xlsx/functions.md`). Core makes zero network
      requests: when a host does not supply a provider, cached results survive initial loading and
      newly entered formulas return `#NAME?`. `TRIMRANGE` now also returns a trimmed `RefValue`
      for single-area references.
- [x] **P2** `EDATE(A2#, 1)` and the other Analysis ToolPak date functions over ranges: measured
      with files Excel saves (`Range.Formula2` and `Range.Formula`, `HasSpill`, the saved XML,
      `record-xlsx-date-spill.ps1`, `__fixtures__/excel-date-spill-results.json`, 56 formulas).
      Excel gives `#VALUE!` (one cell, no spill, no implicit intersection, no `cm` flag in the
      saved XML) when a multi-cell reference or spill reference is passed to the date (and months,
      days, return-type, basis) arguments of EDATE, EOMONTH, WORKDAY, WORKDAY.INTL, NETWORKDAYS,
      NETWORKDAYS.INTL, YEARFRAC and WEEKNUM, while a computed array (`SEQUENCE`, `A2#+0`, a
      constant, `INDEX(range,{1;2;3})`) lifts the call and spills. DAY, MONTH, WEEKDAY, ISOWEEKNUM,
      DATEDIF, DAYS, DAYS360, HOUR and the like lift references normally. The engine follows
      this (`FunctionSpec.scalarRefParams`, `formula/date-range-args.test.ts`). Still different:
      a multi-cell reference mixed with a computed array (`NETWORKDAYS(A2#, A2#+10)`) gives
      `#VALUE!` for the first element and position-dependent values after it in Excel (the
      engine gives `#VALUE!` for the call); `DATE` and `TIME` with a huge array month or hour
      are `#NUM!` in Excel; `EDATE(TAKE(A2#,2),1)` is `#VALUE!` in Excel (TAKE returns a reference).

### Editing and behaviour

- [x] **P2** Data Validation showed and saved literal date bounds against 1900 even in
      1904-based workbooks. It now uses the workbook's [date system](https://support.microsoft.com/en-us/excel/date-systems-in-excel)
      to display and parse both bounds without changing formulas or times. Evidence:
      `e2e/xlsx/date-validation-epoch.spec.ts` reads a stored rule and checks the edited XLSX on all six bindings.

- [x] **P2** Inline worksheet rename silently shortened overlong input before it could be
      validated. The editor now keeps the attempted name and reports the
      [31-character worksheet-name limit](https://support.microsoft.com/en-us/excel/rename-a-worksheet)
      without changing the sheet. A valid name of exactly 31 characters still works.
      Evidence: `e2e/xlsx/sheet-rename.spec.ts` on all six bindings.

- [x] **P0** AutoFilter drop-down in the grid: Sort, Clear Filter, Filter by Color, Text, Number
      and Date Filters (Custom AutoFilter and Top 10 dialogs, Above/Below Average, date periods),
      search and the value checklist. Value, date-group, custom, Top 10, dynamic and colour
      criteria are read, written and evaluated (`src/core/xlsx/filter-criteria.ts`).
- [x] **P1** AutoFilter remainders: drop-downs on table headers (with undoable table column
      filtering via `setFilterCriteria`), the date checklist as an expandable year/month/day tree,
      icon filters in the menu (`Filter by Cell Icon`, `iconFilterCriteria`), and conditional-format
      fill/font colours in the colour list (`src/core/xlsx/filter-menu.ts`,
      `src/ui/src/xlsx/grid/filter-buttons.ts`, `src/ui/src/xlsx/grid/filter-menu.ts`; evidence:
      `src/ui/src/xlsx/grid/filter-menu-remainders.test.ts`).
- [x] **P1** Sort on cell colour, font colour or icon, custom lists, case sensitivity and
      left-to-right sorting, a table's own saved sort, Data > Reapply and File > Options > Advanced > Edit Custom Lists (add, edit/rename, delete, and import from cells;
      `src/ui/src/xlsx/backstage/options-custom-lists.ts`, `options-custom-lists.test.ts`) are done
      (`src/ui/src/xlsx/dialogs/sort-dialog.ts`, `src/core/xlsx/edit/sort*.ts`).
- [x] **P2** Home > Fill > Series fits a Linear or Growth trend over selected cells and is
      undoable as one edit. It follows [Microsoft's documented trend calculation](https://support.microsoft.com/en-gb/excel/project-values-in-a-series):
      the existing numeric values set the fit and Step is ignored. The editor fills the selected
      rows or columns; it leaves mixed-content lanes and nonpositive growth inputs unchanged.
- [ ] **P2** User custom lists are kept in the browser's localStorage (session only when it is
      blocked) or in the host's own profile (`customization.customLists`;
      `src/ui/src/xlsx/dialogs/custom-lists.test.ts`), so roaming needs a host; hidden columns are skipped when sorting left to right but
      that was not checked against Excel; value, custom-list and left-to-right sorts and the filter
      criteria were checked against ECMA-376 and unit tests, not against row results recorded from
      Excel; and a colour level picked from a tinted theme colour is saved as our resolved RGB,
      which can be up to 3 steps per channel off the RGB Excel resolves, so Excel's own Reapply may
      not match those cells. Sorting on cell colour (direct, theme and conditional-format fills),
      font colour and icon, On Top and On Bottom, one or several levels, now gives the row order
      Excel 16 gives (`edit/sort-colors-excel.test.ts`, `record-xlsx-sort-colors.ps1`, 2026-12-05).
- [x] **P1** Formula auditing is implemented (`src/core/xlsx/audit/`: Trace Precedents/Dependents through
      names, tables, 3D references, `OFFSET` and `INDIRECT` targets with repeated levels, off-sheet
      markers and red error arrows, cleared by structural edits; Remove Arrows; Evaluate Formula
      with Step In/Out and step-by-step chosen-branch evaluation for `IF`, `IFERROR`, `IFNA`,
      `CHOOSE`, `IFS` and `SWITCH`; Error Checking with all nine rules including two-digit text
      years and list data validation, Ignore Error saved as `ignoredErrors` and the rules listed in
      File > Options > Formulas; a live Watch Window; `audit-parity.test.ts`). Background
      green-triangle indicators on the grid react to enabled rules and `ignoredErrors`
      (`src/ui/src/xlsx/grid/grid-view.ts`), and Options > Formulas rule toggles persist between
      sessions in localStorage (`src/ui/src/xlsx/error-rules.ts`, `error-rules.test.ts`).
- [x] **P1** Active cells, selections and the active tab are saved after navigation. Split panes
      retain separate selections; frozen panes share the sheet selection as Excel does. Disjoint
      ranges write `activeCellId`. Core regression: `xlsx/ui/selection-persistence.test.ts`;
      all six bindings: `e2e/xlsx/selection-save.spec.ts`. Excel 16 reopened three generated
      workbooks with the expected active tab, disjoint ranges, frozen selection and split pane.
- [x] **P1** Flash Fill (`Ctrl+E`), Subtotal, Consolidate and Advanced filter are implemented in
      core with undo/redo (`xlsx/edit/flash-fill.ts`, `subtotal.ts`, `consolidate.ts`,
      `advanced-filter.ts`) and wired on the Data ribbon tab with dialogs and all four locales
      (`ui/commands/data.ts`, `src/ui/src/xlsx/dialogs/{subtotal,consolidate,advanced-filter}.ts`;
      verified in `flash-fill.test.ts`, `subtotal.test.ts`, `consolidate.test.ts`,
      `advanced-filter.test.ts`, `data.test.ts` and `data-tools.test.ts`).
- [x] **P1** Split panes (only Freeze Panes exists).
      Closed: View > Split splits at the active cell (a cross in the middle for A1), giving two or
      four independently scrolling panes with draggable bars and double-click removal; Split and
      Freeze Panes replace each other, keeping the window where it was. `pane state="split"`
      (twentieths of a point, `activePane`, each pane's `selection`) is modelled as
      `SheetView.split`, and both panes' first cells are kept current as the user scrolls and
      written as `pane/@topLeftCell` and `sheetView/@topLeftCell`. Maths:
      `src/core/xlsx/layout/split.ts`; painting: `grid/split-bars.ts` and the quadrant painter;
      browser check: `e2e/xlsx/split-panes.spec.ts`.
- [x] **P1** Text to Columns refuses fixed-width splitting (`dialogs/text-to-columns.ts`).
      Closed: the dialog offers Fixed width with typed break positions and a preview; the split
      rules are `splitFixedWidth` in `src/core/xlsx/edit/text-columns.ts`. Column-data-format
      conversion per column (Excel's Column data format step) is not offered.
- [x] **P1** Changing the workbook theme: Page Layout > Themes, Colors and Fonts apply built-in
      Office presets and colour/font schemes undoably (`xlsx/theme-presets.ts`, `edit/theme.ts`,
      `ui/commands/page-layout.ts`, `write/theme.ts`; verified in `edit/theme.test.ts`,
      `write/theme.test.ts` and `ui/commands/page-layout.test.ts`). Theme Effects applies the
      Office effect schemes captured from Word (`drawingml/theme-effect-presets.ts`, loaded on
      demand by `ui/ribbon/tabs/theme-effects.ts`) and saves them in the theme part; Grunge
      Texture, whose scheme uses a picture fill, is not offered.
- [x] **P1** Shapes draw their glow, soft edges, inner shadow and reflection through the
      shared DrawingML effect filters (`xlsx/layout/shape-effects.ts`), and shapes their pattern
      fills, picture fills (stretched or tiled) and radial, rectangle and shape path gradients
      (`xlsx/layout/shape-gradient.ts`, `shape-picture-fill.ts`), in the grid and in PDF export;
      Shape Format > Shape Effects sets and clears inner shadow, glow, soft edges and reflection.
      Form controls move and resize once Ctrl+click has selected them, and the save rewrites the
      drawing anchor, the sheet `controlPr` anchor and the VML `x:Anchor`
      (`xlsx/write/form-control-anchor.ts`). Checked against Excel 16 renders and reopened in Excel
      without repair (`excel-shape-effects.xlsx`, `generate-excel-shape-effects.ps1`).
- [x] **P1** Form buttons, pictures, shapes, connectors and charts including PivotCharts
      can run an assigned local macro with permission in an editable, unshared workbook.
      Grouped drawing members keep separate actions and respect overlapping painted
      shapes during pointer selection. PivotChart field buttons still
      open filters. Excel 16 reopened and saved the edited chart and grouped shape
      and connector assignments with macros disabled. Chromium verified consent,
      selection and keyboard activation across six bindings
      (`e2e/xlsx/drawing-actions.spec.ts`, `src/core/xlsx/edit/drawing-macros.test.ts`).
      The Excel writer now patches imported chart frames to keep assigned macros, hyperlinks
      and locks, and carries unmodelled drawing siblings through edits. Local module-qualified
      assignments follow a VBA editor rename on buttons and supported DrawingML frames,
      including grouped members and worksheet history.
- [ ] **P1** External assignments and ActiveX events do not run. A button, picture, shape, connector
      or chart whose macro is in another workbook, or is an expression, says so on hover and in
      View > Assign Macro (with the linked file), and the assignment is kept on save
      (`src/core/xlsx/edit/kept-macro.test.ts`). Assign Macro replaces or clears it with a local
      procedure; members of a group, buttons that only the VML drawing has and `.xlsb` files are
      described too. Two saved copies that disagree stay as they are, and a linked file is not
      named for `.xlsb`. ActiveX controls show their saved picture and the reason. A macro on the group
      itself cannot be saved: the public schema gives `xdr:grpSp` (CT_GroupShape) no `macro`
      attribute (only `sp`, `cxnSp`, `pic` and `graphicFrame` have one), so the editor assigns
      and changes members only; to change an individual member's assignment, ungroup it first.
- [x] **P1** PDF export draws shape soft edges, glow, inner shadows and reflections. What is
      blurred is a picture or a soft mask; the shape itself, and a sharp reflection, stay vector
      (`src/core/pdf/write/pdf-svg-effects.ts`). A `pymupdf` render of the six cases matches
      Chromium's drawing of the same SVG by eye. A blurred copy holding a picture, a pattern or
      text in a font that is not embedded stays sharp, and the notes say so.
- [x] **P1** Shapes draw their 3-D rotation, extrusion and bevel in the grid, and rotation and
      extrusion in PDF export. The face and its depth follow the measured camera presets and the
      scene camera the other products use (`drawingml/shape-camera.ts`), the sides are swept from
      the outline (`xlsx/layout/shape-solid.ts`), and bevels use PowerPoint's lighting filter.
- [ ] **P2** That 3-D is an approximation: a perspective camera is one affine fit without
      convergence, sides are one flat shade without the light rig, contours and back bevels are not
      drawn, a camera on a whole group is not applied, and PDF export draws no bevel (it says so in
      its notes). None of it has been compared with Excel's own rendering of these shapes.
- [x] **P1** Page Layout view and Page Break Preview copy, cut, paste and undo through the same
      clipboard as Normal view (selection, marching ants, Escape), and each view keeps its own zoom
      (`zoomScaleNormal`, `zoomScalePageLayoutView`, `zoomScaleSheetLayoutView`, with Excel's
      defaults of 100%, 100% and 60%); the slider edits the view shown and a save keeps all three (zoom and view switches are not
      undo steps and leave the workbook unchanged, as in Excel)
      (Excel COM recording `scripts/office/xlsx/record-xlsx-view-zooms.ps1`, fixture
      `excel-view-zooms.xlsx`).
- [x] **P2** Every `sheetView` element of a sheet is read: the first is the view the editor shows, the
      others (New Window on the same workbook) are `Worksheet.windowViews`, written back as read
      while unchanged and from the model otherwise, so changing the first view no longer drops
      them; Excel reopens the result with each window at its own zoom. The editor itself still
      shows one window (View > Window stays unsupported).
- [ ] **P2** Printing goes through the browser, so native printer metrics (the printable area and
      minimum margins of a printer driver) are not modelled; out of scope for a web editor.
- [x] **P2** Review > New Comment (Shift+F2) edits an existing thread's root and replies in one
      undo step, retaining authors and creation timestamps. Core round-trip and collaboration
      regressions cover reply edits; `e2e/xlsx/comment-replies.spec.ts` checks undo, redo and
      save/reopen in all six bindings. Excel 16 reopened the edited native fixture without repair,
      with the expected reply text, author and root/reply timestamps. Metadata limitations are above.
- [x] **P2** Fill-handle drag autofill exists in `grid/grid-pointer.ts`. The browser regression
      `e2e/xlsx/fill-handle.spec.ts` drags a two-cell numeric series to five cells and checks one-step
      undo and redo in all six bindings.
- [x] **P2** The grid exposes the shown window to assistive technology as rows of column headers,
      row headers and grid cells whose row and column indices are the sheet's own, as Excel reports
      them (B2 is row 2, column 2; the headers take no index) (`grid/grid-a11y.ts`, the window and the
      cell description in `src/core/xlsx/layout/accessibility.ts`); the active cell is the focus
      sink's active descendant, and its label names the table column, formula and comment and
      follows edits made without moving the selection. Pictures are named by their alt text.
      `grid/grid-a11y.test.ts`, `e2e/xlsx/grid-a11y.spec.ts` and `e2e/a11y/tree.spec.ts` cover it,
      and the axe baseline no longer allows missing rows, row parents or unnamed images in Excel.
      Excel's own screen-reader output was not compared.

### Ribbon

- [x] **P1** Chart Format contextual tab: Current Selection (Chart Elements, Format Selection,
      which opens the pane on the element, Reset to Match Style), Insert Shapes, Shape Styles
      (gallery, fill, outline, shadow), WordArt Styles (gallery, text fill and outline), Arrange
      and Size, through the shared chart edit intents (`chart/edit/shape-format.ts`,
      `src/ui/src/xlsx/commands/chart-format-tab.ts`). Remaining: Shape Effects offers the shadow
      only (glow, soft edges, bevel and 3-D are in the pane), Change Shape and WordArt text
      effects other than the shadow are not offered, and Insert Shapes places shapes on the sheet,
      not inside the chart.
- [x] **P2** Draw tab: drawing, the eraser, the lasso, Ink to Shape and Ink Replay work and save
      as Excel ink (`xlsx/edit/ink.test.ts`, `e2e/xlsx/draw-tab.spec.ts`). The Ruler (Stencils)
      lies over the cells; it is dragged, turned with the mouse wheel or Shift and the arrow keys,
      and a stroke begun at its edge is drawn straight along it (`ink/ink-ruler.test.ts`); it does
      not measure lengths or show a protractor. Ink to Math opens the Ink Equation
      dialog with the host's recognizer (`setInkMathRecognizer`, none built in; disabled with its
      reason without one) and inserts an equation text box (`xlsx/commands/ink-math.test.ts`).
      Ink is shared in a shared workbook, last writer wins per drawing
      (`xlsx/collab/share-ink.test.ts`).
- [x] **P1** PivotTable Analyze and PivotTable Design contextual tabs: options, field settings,
      refresh, change source, subtotals, grand totals, report layout, blank rows, the PivotTable
      style gallery and style options; Excel 16 reopens and refreshes the results (2026-11-26).
- [x] **P1** PivotTable definitions and caches are shared through the Excel Yjs mapping
      (`xlsx/collab/pivot-spec.ts`): create, refresh, field changes, layout, totals, styles and
      filters sync, last writer wins per PivotTable, so the PivotTable commands stay enabled while
      shared. Remaining: a PivotTable over 4 Mi characters of JSON stays local (its commands say
      why while shared), and concurrent edits to one PivotTable keep only the last. Cells the losing
      change is proven to have drawn are removed and each peer draws the report from the definition
      that won (`xlsx/edit/pivot-redraw.ts`). Cells inside the report that cannot be proven stay
      (somebody typed or formatted there, the report now lies over something else, or an undo brought
      them back): a notice and the Fields pane say it needs a refresh before saving, and an .xlsx
      saved before that asks Excel to refresh it on opening (this editor keeps such a report but
      cannot edit it). Such cells beside the report stay without a mark. Formatting set by hand on
      cells that are drawn again is lost and kept on the others, so the report can look patchy.
      Releases before this one, and readers of the room, see the cells drawn again as empty until
      somebody changes or refreshes the report. A report with a volatile calculated field is not
      compared, and a PivotChart of the report is not redrawn.
- [ ] **P2** Shared PivotTables after two people changed one at the same moment: text that somebody
      typed over a cell of the report and that equals what the report shows there is not marked, and
      a later clash can remove it; and with an earlier release in the room, a mixed report that an
      inserted row moves can stay without its mark (`xlsx/collab/pivot-merges.ts`).
- [x] **P1** PivotTable Analyze > Field List toggles a docked PivotTable Fields pane:
      it opens when the active cell enters a report and closes when it leaves, until closed with
      its X, and offers a searchable field checklist (text to Rows, numbers to Values), the
      Filters, Columns, Rows and Values areas with drag and drop, per-item menus, keyboard moves
      and announcements, and Defer Layout Update with Update. Every edit is one undo step through
      `updatePivotTable`. Remaining: the model needs one row field and one value field and
      one report filter field, so a report cannot be emptied or hold several filters; checking a
      date field does not group it automatically; a field cannot be dragged out of the pane to
      remove it; a deferred layout is dropped (with an announcement) when another edit changes
      the report.
- [x] **P2** PivotTable value field number formats (`dataField/@numFmtId`) are read, written and
      laid onto the report: every cell of the value body (data, subtotals, grand totals, blank
      intersections and blank rows; not labels or headers) takes its data field's format, per
      measure with Values on columns or rows, and a removed format returns only the cells the
      report formatted to General (a format set by hand is kept, and cells that stop being value
      body give theirs back). The Number Format button of Value Field Settings (primary and
      additional values) reuses the Format Cells Number tab, with undo. Measured with Excel COM
      (`scripts/office/xlsx/record-xlsx-pivot-number-formats.ps1`, fixtures
      `excel-pivot-numfmt-*.xlsx`): a refresh here reproduces the numFmt of every cell Excel saved
      for tabular, cross-tab and Values-on-rows reports, and for blank lines with Values on
      columns. Not matched: blank lines with Values on rows (Excel gives the blank row the first
      measure's format, applied here, but the model places those rows differently, a layout gap),
      and the formats of outline header rows with Values on rows (not measured). Show Values As
      (`showDataAs`) reports stay read-only, so Excel's own percentage formats for them are not
      modelled (`xlsx/pivot/number-format.test.ts`, `src/ui/src/xlsx/dialogs/pivots.test.ts`,
      `e2e/xlsx/pivot-number-format.spec.ts`).
- [x] **P1** Insert: Shapes (the shared preset gallery), Text Box, New Note (a legacy note) and
      Header & Footer (edited in Page Layout view), with undo and save round trips
      (`xlsx/edit/page-authoring.test.ts`, `src/ui/src/xlsx/commands/ribbon-authoring.test.ts`,
      `e2e/xlsx/ribbon-page-authoring.spec.ts`).
- [x] **P1** Insert: PivotChart (from a range, table or PivotTable), Recommended PivotTables
      (sampled previews) and Equation (an Office Math text box); desktop Excel 16 reopens and
      refreshes the PivotCharts and re-saves the equations without repair.
- [x] **P1** Insert > 3D Models embeds a self-contained GLB 2.0 with a PNG preview. Insert > Object
      embeds an existing DOCX, XLSX or PPTX as a worksheet icon. The original bytes survive
      save and reopen, and the embedded Office file can be downloaded from its icon.
- [ ] **P1** Insert still needs stock models, other model formats, interactive 3D controls,
      desktop OLE activation, Create New and link-to-file.
- [x] **P1** Insert places Add-ins after Illustrations and fits at 1600px and 1280px; PivotTable
      and Sparkline editing live on their contextual tabs. Review > Notes > New Note creates legacy
      notes, and the header Comments button toggles the threaded comments pane with New Comment
      and focus return on Escape, in six bindings (`e2e/xlsx/ribbon-insert-order.spec.ts`,
      `e2e/xlsx/comments-list.spec.ts`, 2026-11-27).
- [x] **P1** WordArt inserts and edits native worksheet shapes with fill, outline and shadow
      presets and DrawingML text transforms.
- [x] **P1** Insert Symbol replaces the editing selection or inserts at the cell's text caret.
- [x] **P1** Wide folded ribbon groups scroll within the phone screen. Save, Undo and Redo
      stay available in the compact Quick Access Toolbar.
- [x] **P2** File > Options > Quick Access Toolbar saves command selection and order, visibility,
      labels and placement above or below the ribbon on this device.
- [x] **P1** Page Layout: Scale to Fit (width, height, scale), Print Titles, a sheet background
      (drawn behind the cells, never printed) and Arrange (order, Selection Pane, align, group of
      shapes, rotate, flip, hide) (`xlsx/edit/arrange-drawings.test.ts`,
      `src/ui/src/xlsx/commands/arrange.test.ts`).
- [x] **P1** Page Layout > Arrange: Group, Ungroup and Regroup for any mix of shapes, text boxes,
      connectors, pictures, charts and groups (nested `xdr:grpSp`, children in sheet coordinates with
      `chOff`/`chExt` equal to `off`/`ext`, bounds measured like Excel), rotation and flip of groups
      (a group holding a chart is refused like Excel's, and a flip reverses the turn), hiding charts,
      SmartArt and kept frames in the Selection Pane, and Bring Forward / Send Backward inside a
      group from the Selection Pane's group items. Saved files reopen in Excel with the same group
      tree and geometry (`xlsx/edit/group-mixed.test.ts`, `xlsx/edit/group-charts.test.ts`, `e2e/xlsx/arrange-groups.spec.ts`).
      Open: pictures and charts inside a group are not drawn in PDF export (the export reports
      them as omitted); a nested group is rebuilt from the model, so its own effects, fill, locks
      and `descr`/`hlink` are lost when it is grouped again or ungrouped; a group holding an
      `mc:AlternateContent` child (a form control) is refused; Group and Ungroup are disabled for
      charts while the workbook is shared (members are not shared); hiding form controls, slicers,
      ink, 3-D models and embedded objects, and turning the last three, are unmeasured and stay
      disabled; group items cannot yet be hidden one by one or picked on the grid; the Selection
      Pane's group items are a labelled nested list, not an arrow-key tree; Regroup numbers the
      group by the highest name in use, where Excel keeps counting its object ids.
- [x] **P1** Data: Queries & Connections is a docked pane with a Queries and a Connections page; it
      follows edits and undo (`connections-pane.test.ts`, `e2e/xlsx/data-connections.spec.ts`).
- [ ] **P1** Data: Get Data reads text, CSV and workbooks itself. From Web, From Database and From
      Other Sources need a host provider (`customization.dataSources.getData`, which returns a
      table for a new sheet; `xlsx/links/get-data.test.ts`) and are off with the reason without
      one. A provider can name a connection:
      it and a query table are then saved, and Refresh asks the host again after reopening
      (`xlsx/links/host-query.test.ts`; the written parts follow ECMA-376 and have not been
      opened in Excel). The editor has no connectors and no query editor.
- [x] **P1** File > Options > Data sets CSV automatic conversion and warning preferences for
      File > Open and Data > Get Data > From Text/CSV (`e2e/xlsx/data-connections.spec.ts`).
- [x] **P2** Review > Notes (New, Edit, Delete, Previous, Next, Show/Hide, Show All, Convert to
      Comments), Review > Check Accessibility (inspection pane with go-to and fixes), host-provided
      Spelling (F7), Thesaurus and Translate (disabled with a reason without a provider), File >
      Close with the unsaved-changes prompt, File > Account with a host profile, and Help >
      Help, Training and Feedback as host links (`e2e/xlsx/review-notes-accessibility.spec.ts`,
      six bindings; Convert to Comments reopened by Excel 16 with threaded comments).
- [ ] **P2** View > Window (New Window, Arrange All, Hide, Unhide, View Side by Side, Switch
      Windows: present but disabled, the editor has one window per workbook). A second window does
      not fit the current design: the scroll position, zoom, selection, panes and active tab are
      fields of the one shared model (`Worksheet.view`, `Workbook.activeSheet`), and undo steps and
      collaboration restore and share them there, so two live grids would move each other, and
      swapping the saved views of two windows would let undo put one window's panes into the other.
      It needs a view state per window outside the model first; the design and the order of work
      are in [roadmap.md](roadmap.md#excel-several-windows-on-one-workbook). Files with several windows keep
      them (`Worksheet.windowViews`). Synchronous Scrolling and Reset Window Position depend on
      Side by Side and are not in the ribbon. Freeze Panes, Freeze Top Row and Freeze First Column
      freeze the visible cells of a scrolled window, and files frozen that way keep their first
      frozen cell (`FreezePane.start`, `sheetView/@topLeftCell`; `xlsx/freeze.test.ts`); what Excel
      freezes when the active cell is outside the window or is its first cell, and how it moves such
      a pane when rows above it are inserted, is unmeasured. Accessibility rules
      are not compared with Excel's, and the Convert to Comments
      output was not compared with Excel's own command (not reachable through COM).

## Word

- [x] **P2** Escape closes the Navigation pane from its search box, a result, a heading or
      the close button and returns focus to the document. See `e2e/docx/heading-navigation.spec.ts`.

- [x] **P2** `loadDocument` imports RTF and OpenDocument Text (`.odt`, `.ott`, `.fodt`) as
      editable Word documents. Permitted embedded TrueType/OpenType faces, footnotes and
      endnotes carry into DOCX (#527).
- [x] **P2** Import OpenDocument Text comments, nested and merged tables, anchored pictures,
      list-item restarts and list label indentation (#527).
- [ ] **P2** Extend import fidelity for complex fields, RTF annotations and nested tables,
      floating text frames and advanced style and list options. RTF import reads tracked
      insertions, deletions and moves with their authors and dates, bookmarks of the main text,
      and the borders, shading, height, header and keep-together of table rows, nested ones
      included (`docx/load/rtf-revisions.ts`, `rtf-bookmarks.ts`, `rtf-cell.ts`). Still open:
      comment replies (`\atnparent`), tracked formatting, cell margins and row indents, and
      bookmarks in notes, headers and footers.

- [x] **P2** Headless PDF/A export accepts an explicit part and level, with PDF/A-3 associated
      files and XMP extension descriptions (#486).
- [x] **P1** Word PDF export resolves direct automatic text and list-marker colour, includes
      large PNG and JPEG pictures within export bounds, and draws supported EMF images, including
      cached previews of linked OLE objects (#489, #490, #491).
- [x] **P2** Word PDF export enables interpolation for JPEG pictures, as in the native export of
      the enlarged grayscale JPEGs in `tdf136613`.
- [x] **P2** WordprocessingML theme tints and shades retain their authored byte precision.
      The gray table fills in Word's `tdf138020_all_rows_tblHeader` PDF verify the corrected channels.
- [x] **P2** Match remaining chromatic WordprocessingML tint and shade values. Word's integer
      HLS rule (`docx/word-theme-tint.ts`) reproduces every colour Word 16 cached and painted in
      `docx/__fixtures__/word-theme-tints.json`, table cell fills included (2026-12-06); `tdf95755`
      is not in the local corpus and was not re-exported.
- [ ] **P2** Word's PDF can include a selectable space between a generated heading number and its
      text when a tab separates them, as in `n758883.docx`.
- [x] **P1** Word PDF export draws native footnote separator rules, Office Math as selectable
      text and strokes, GIF first frames, uncompressed, bitfield, RLE4/RLE8 and
      embedded-image BMPs, strip-based and tiled TIFFs (including separate colour planes,
      CMYK, grayscale with alpha, EXIF/TIFF orientations, and LZW, PackBits, Deflate,
      CCITT fax, JPEG and old-style OJPEG table-reconstructed compression), and supported
      WMF and EMF drawings. Metafiles use raster replay
      for flood fills and region inversion and can fall back to raster when PDF cannot
      represent their SVG (#516, #522, #523).
- [x] **P2** Draw authored footnote separator rules with the font's strikeout position and
      thickness on the PDF printer grid. Legacy Word controls match the rule bounds in Calibri,
      Arial and Times New Roman at 8 to 18 pt.
- [x] **P2** Round superscript and subscript font sizes to half points before converting to the
      PDF printer grid. All 192 glyph sizes match the native controls in modes 14 and 15.
      `tdf167202` now matches Word pixel for pixel at 96 DPI.
- [ ] **P2** Match Word's vertical offsets for superscript and subscript glyphs. Native controls
      still differ in their baselines at some authored sizes.
- [ ] **P2** Match modern bottom-of-page placement for footnote separators and notes with authored
      spacing. Mode 15 controls still place the separator and note text about 10 pt below Word.
- [ ] **P2** Word PDF export uses the host decoder for Adam7 PNGs and remaining uncommon
      BMP and TIFF encodings (such as floating-point or multi-strip non-baseline OJPEG).
      WMF and EMF fidelity depends on the converter's replay support. EMF
      `EMR_SETLAYOUT`, OpenGL and printer-driver escapes remain outside its GDI replay
      coverage (#523, #524).
- [x] **P2** Word PDF export reuses compressed scanlines for eligible large opaque 8-bit
      RGB and grayscale PNGs after validating the stream. Transparent and downsampled
      non-interlaced PNGs still decode to pixels (#515).
- [x] **P2** Encode opaque photographic PNGs with Word's baseline JPEG settings when the encoded
      stream is smaller. The embedded image pixels in `tdf130804` match Word's image.
- [x] **P2** Recompress standard PDF JPEGs in the native Word profile at their original dimensions.
- [x] **P2** Enable PDF image interpolation for JPEG pictures. The two enlarged grayscale JPEGs
      in `tdf136613` verify the sampling against native Word output.
      The decoded samples match the Word PDFs for the baseline and progressive probes.
- [x] **P2** Standard PDF export downsamples dense PNG and GIF picture axes at 275 ppi or higher.
      Native resolution and alpha-mask probes verify the output dimensions and 16.16 area filter.
- [x] **P2** Truncate premultiplied RGB samples against a black PDF matte when Word preserves a
      transparent PNG's source resolution. Native `fdo70457` picture variants verify the samples.
- [ ] **P2** Match the remaining resampled RGB values, transparent bitmap encoding decisions and
      grouped picture extents such as the 145-pixel sample height in `WPGbodyPr`.
- [x] **P2** Fit uncropped PDF bitmaps proportionally inside whole-twip bounds and write inline
      image origins on Word's point grid. Ten native exports verify the dimensions, including #490.
- [x] **P2** Reserve the authored space for rotated inline pictures and apply their transforms in
      PDF. `fdo70457` now matches Word at 96 DPI. Native probes also verify both axis flips.
- [x] **P2** Paint locked DrawingML canvas groups in Word layout and PDF export. `fdo43641` covers
      nested shapes, a connector, and the authored inline offset. Unchanged canvas XML is preserved.
- [ ] **P2** Match Word's locked canvas bitmap sampling and ink bounds, including connector ends.
- [ ] **P2** Match the remaining subpixel differences in rotated picture clips and in the text next
      to rotated pictures. Cropped and rotated pictures need further native comparisons.
- [x] **P2** Read VML picture crop edges into the shared picture fill. The cropped bitmap in
      `tdf99135` now shows the same source region as the native Word PDF.
- [x] **P2** Keep fractional VML dimensions and crop decoded inline bitmap samples before placing
      them on the PDF page. The image in `tdf99135` and 19 native variants match pixel for pixel.
- [ ] **P2** Match the remaining inline bitmap crop matrix dimensions. Native VML width and height
      probes still show a subpixel error at some extents.
- [x] **P2** Use nominal full and half em advances for East Asian form glyphs when the PDF
      font-file measurer estimates unavailable glyphs. Word's MS Gothic PDF verifies both widths.
- [x] **P2** Use known Office font metrics when exporting without any font files. Native Word
      PDFs verify line breaks for wide glyphs in Arial, Calibri and Times New Roman.
- [x] **P2** Place facing-page drawing anchors using the displayed page number, including
      numbering restarts. Verified with native inside and outside anchors.
- [x] **P2** Truncate DrawingML anchor offsets to whole twips for layout while preserving the EMU
      values on save. Native probes cover both axes, both signs and both page and text anchors.
- [x] **P2** Resolve shape outline references from the theme and use their widths in text box
      layout. Native `tdf69648` probes verify colors, widths, and direct outline overrides.
- [x] **P2** Position the offset axis from the effect box when the other axis is aligned.
      `tdf167770_marginInsideOutside` verifies the vertical origin of both arrows.
- [x] **P2** Resolve DrawingML percentage sizes from physical page geometry and effect extents.
      Native probes cover rounding and drawings anchored inside cells. `tdf69648` and `tdf164905`
      verify grouped shapes and footer drawings.
- [x] **P2** Paint DrawingML outline joins from direct and theme line properties. Native rectangle
      probes verify all three join styles, inheritance, and the rectangle's round default.
- [x] **P2** Emit flat grouped DrawingML rectangles in PDF page coordinates, rounding origins and
      extents after scaling. Both outlines in `tdf69648` match at every pixel.
- [x] **P2** Paint unrotated standalone preset rectangles at whole-twip extents in PDF page
      coordinates. All three rectangles in `tdf98987` match the native raster at every pixel.
- [x] **P2** Place unrotated grouped text boxes on the PDF page's device grid. Native probes
      verify first-line baselines across page sizes, and both baselines match in `tdf69648`.
- [x] **P2** Place text in flat rectangular inline and non-wrapping text boxes on the PDF page
      grid. Native inset probes match, and `fdo66929` matches at every pixel.
- [x] **P2** Convert a first line at a half-row top margin through the physical printer grid.
      The first baseline on each of the four `tdf119908_smart_hyphenation` pages matches Word.
- [x] **P2** Paint solid body-table borders and corner joins on the PDF page grid. The border
      raster in `tdf133647` matches Word, and 13 fixtures have fewer differing pixels.
- [x] **P2** Align floating tables by their outside borders and snap solid rules and cell shading
      to the printer grid. Native left, center and right alignment controls verify the frame position.
- [ ] **P2** Match PDF corner joins where neighboring table borders have different widths.
      `tdf95755` still has small differences where its thick and thin rules meet.
- [x] **P2** Use each row's greatest top padding when splitting its vertical borders, and
      measure border dimensions between their snapped endpoints before formatting them. The
      border-only rasters of all 12 native padding and page-size probes match pixel for pixel.
- [x] **P2** Paint unbordered paragraph shading past the indents and through shared spacing.
      Native indented and spaced paragraphs verify the bounds, and page one of `tdf153136` is exact.
- [x] **P2** Paint single bottom borders below populated paragraphs on Word's page grid.
      Native spacing, border-width and indent probes verify the horizontal outset.
- [x] **P2** Paint the same isolated bottom rules below empty paragraphs. The body rule in
      `tdf164905` matches Word exactly. `forum-mso-en-13192-min` also matches at every pixel
      with Word's Calibri fallback for the missing NexusSansOT paragraph mark.
- [x] **P2** Paint isolated solid top borders in page-anchored paragraph frames on Word's PDF grid.
      The footer rule in `tdf129382` matches Word pixel for pixel across four gap and width probes.
- [x] **P2** Preserve Word's three significant digits in PDF RGB channels. A native probe covers
      every eight-bit channel value, and the darker colors in `tdf152983-1-min` match more closely.
- [x] **P2** Export Word's column separator between used section columns down to their shared
      content limit. With the separator on page three, `tdf153136` matches Word pixel for pixel.
- [x] **P2** Round glyph advance widths through Word's fractional PDF width grid. The native
      `/Widths` in `tdf69648` verify the changed Calibri advances.
- [x] **P2** Apply Calibri's fractional printer advances at 11 pt. `tdf74367_MarginsZeroed`
      and `tdf99135` match the native Word raster pixel for pixel.
- [x] **P2** Restart PDF text matrices on Word's printer columns after a tab, and round the
      advance chunk boundary on non-justified lines. `tdf119019` matches pixel for pixel.
- [x] **P2** Inherit theme fonts independently for each script, and retain the single mark of an
      empty section that starts a page before a continuous section. Page two of
      `tdf75573_lostTable` now uses Word's font and text baseline.
- [x] **P3** An `*Ascii` theme font token in the East Asian or complex-script `w:rFonts` slot
      uses that slot's theme face, as Word 16 reports it (`docx/theme-font-target.test.ts`).
- [x] **P2** Place table rows with shared wrapping paragraph frames at their page or text
      origins. Native controls cover overlapping frames, side-by-side frames and ordinary rows
      wrapped beside a framed row.
- [x] **P2** Center the last wrapped line using its nearest device span. The centered text in
      `tdf75573_lostTable` matches Word's raster.
- [x] **P2** Paint permission range brackets in body and table text PDFs when Word shows them.
      Native controls cover empty marks, inline positions, block-level ends and enforced protection.
      All three pages of `tdf75573_lostTable` match Word pixel for pixel at 96 DPI.
- [ ] **P2** Match Word's PDF advance chunk boundaries for stretched justified text.
      The native `tdf119908_smart_hyphenation` pages still have small glyph-position differences.
- [x] **P2** Add whole printer columns of justification to each rounded space glyph in the PDF.
      Native Calibri, Arial and Times New Roman controls cover compatibility modes 14 and 15.
- [x] **P2** Place right-aligned bidirectional text in the native Word PDF column in `tdf69648`.
      The full page now matches the native raster pixel for pixel.
- [ ] **P2** Match first-line placement for the remaining centered and bidirectional grouped-text
      variants in the native Word probes.
- [x] **P2** Align drawing effect bounds with Word's anchor frames. Native facing-page and
      centered picture probes verify the effect offsets.
- [ ] **P2** Match Word's JPEG handling for CMYK and large images and its picture encoding decisions
      for graphics with flat colors or transparency.
- [x] **P2** Calculate above-single spacing for an inline picture from the font's line height.
      Verified in `tdf130804`, `tdf168567`, and `tdf99135`.
- [ ] **P2** Match Word's below-single spacing around inline pictures.
- [x] **P2** Scale both ascent and descent for text below single spacing. Native PDFs through
      90 pt and the 80 pt title in `n820504` verify the baseline.
- [x] **P2** Write display font sizes through the PDF page's vertical device scale. Native
      exports from 7.5 pt to 200 pt verify the result across portrait and landscape page sizes.
- [x] **P2** Match Word's PDF text color precision and suppress editor shading from legacy form
      fields on printed pages. `n820504` and `tdf79435_legacyInputFields` verify both behaviors.
- [x] **P2** Preserve the extra leading Word gives named legacy East Asian fonts when a glyph
      needs a substitute. Native line-pitch probes verify it, including the checkbox rows in `FDO78292`.
- [ ] **P2** Match display font sizes on square paper where Word uses different printer metrics.
- [x] **P2** Compare headless export with Word on a pinned public DOCX sample. The comparison
      records page count, word sequences per line, and pixel differences (#492).
- [ ] **P1** All 96 expanded fixtures must match native Word's page counts, text lines and RGB
      raster pixels at 96 DPI. Run `scripts/docx-corpus/compare.py --require-exact` to enforce it.
- [x] **P2** Honor the earlier text column when a twip position falls below a half-device-column tie
      at single precision. Native PDFs verify the change in `shape-anchored-in-follow` and `FDO78292`.
- [ ] **P2** Match remaining half-column origins that Word calculates relative to a table edge or
      paragraph indent.
- [x] **P2** Keep Word's glyph advances across editing-session and proofing changes and place
      the resulting PDF text matrices on the printer grid. Native centered and right-aligned
      probes verify the matrix origins. `tdf131963` still has smaller glyph and paint differences.
- [x] **P2** Restart Word PDF text matrices around standalone dash sequences. Native Calibri,
      Arial and Times New Roman controls verify the placement, and `tdf134572` matches exactly.
- [x] **P2** Restart Word PDF text matrices around authored dashes within words. Keep
      discretionary hyphens in the preceding text matrix.
- [ ] **P2** Match PDF dash positions in numeric ranges and for all nonbreaking hyphens.
- [x] **P2** Round a left-aligned paragraph's page origin and indent separately in the PDF.
      Native controls cover positive and hanging indents at three page-margin settings.
- [ ] **P2** Resolve indented justified PDF text on the same device grid as its expanded spaces
      and formatting boundaries. `tdf164905` still differs on its justified body lines.
- [x] **P2** Carry the printer advance across faces of the same family and size in justified
      paragraphs. The bold and regular text matrix origins on several lines of `tdf164905`
      match the native PDF, and `tdf131963` has fewer differing pixels.
- [x] **P2** Place page-anchored frame text on Word's horizontal printer grid. All 48 probe
      origins match, and `tdf135035` has fewer differing pixels.
- [x] **P2** Measure text clearance beside paragraph frames in Word modes 14 and 15. The native
      probes wrap at 72 pt and 18 pt respectively, including across column boundaries.
- [x] **P2** Place text matrices after list-number tabs relative to the paragraph column.
      The heading origins in `tdf133605` match Word.
- [x] **P2** Round the text column and indent separately for justified PDF lines. The native
      controls match all 770 line origins in compatibility modes 14 and 15.
- [x] **P2** Match Word's centre and right positional tab stops and round the aligned run on
      the printer grid. All 24 native control PDFs match the raster, including dot leaders and
      positive and negative indents. Two dot-leader controls still differ in extracted spacing.
- [x] **P2** Apply Word's advance scaling to the ends of complete glyph chunks.
      Native PDF offsets in `tdf119908_smart_hyphenation` verify the rounding.
- [x] **P2** Carry kerned glyph advances into the following words on the same PDF line.
      Native Word probes cover Times New Roman, Calibri and Arial, and all four pages of
      `tdf119908_smart_hyphenation` have fewer differing pixels.
- [x] **P2** Keep a table cell's whole-device-column inset relative to its containing text track.
      The second page of `tdf170477` now matches Word at 96 DPI.
- [x] **P2** Apply direct OpenType ligature substitutions before assigning PDF glyph advances.
      The `fl` and `ti` in `tdf167526` and the `fi` in `tdf104167` are selectable as their
      original letters. Word controls verify the optional feature switch and Normal defaults.
- [ ] **P2** Match the remaining advances in ligature runs and apply contextual substitutions
      that need more than a direct ligature lookup.
- [x] **P2** Preserve separate paragraph border groups across frame boundaries and size an empty
      frame to its paragraph mark. Word's solid frame borders include trailing paragraph spacing.
      All 23 native border probes match at 96 DPI.
- [x] **P2** Retain the base PDF character spacing for equal-width glyphs with small advance drift
      while writing individual glyph adjustments. `tdf135035` now matches every pixel at 96 DPI.
- [x] **P2** Keep visible insertions and moved text in their PDF placement groups in the final
      review view. `tdf104797` now matches every pixel at 96 DPI.
- [ ] **P2** Preserve PDF placement boundaries across hidden tracked deletions in the final review
      view. Native probes split otherwise identical text runs where the deleted text was hidden.
- [x] **P2** Clear inherited paragraph shading with a direct automatic fill, as Word does
      in `tdf121111_fillStyleNone`.
- [x] **P2** Paint character shading and highlights on Word's PDF device grid and retain their
      text placement boundaries. `char_background_editing` matches every pixel at 96 DPI.
- [x] **P2** Match Word's character spacing within highlighted runs and the final highlight edge.
      `char_highlight` and three native variants match every pixel at 96 DPI.
- [x] **P2** Write Word shape paths with 8-bit opacity and three-decimal RGB channels and
      composite PDF pages in DeviceRGB. The interior fill in `tdf117028` matches Word, with
      outline geometry still differing.
- [x] **P2** Write solid chart fills and strokes with Word's three-decimal PDF RGB channels.
      The solid series fill in `tdf130031` now matches the native PDF.
- [x] **P2** Use DeviceGray for neutral solid fills and strokes in Word PDF export. Native
      chart gridlines, character highlights and grouped drawing fills have fewer raster differences.
- [x] **P2** Reserve the Word plot's margins for automatically placed date axes and their
      labels. In `tdf130031`, the series bounds now match within 0.02 pt.
- [ ] **P2** Match exact date-axis chart strokes, tick labels and data labels in Word PDFs,
      including `tdf130031`. Hidden date labels also need native plot bounds.
- [x] **P2** Match automatic clustered-column plot margins for left and bottom axes, a single-line
      title and a bottom legend. In 25 native controls the plot edges agree within 0.11 pt.
- [x] **P2** Paint the authored outline widths and dash patterns on classical bar and column
      series. The series outlines export in `Chart_BorderLine_Style`.
- [ ] **P2** Match exact clustered-column series geometry, outline clipping and legend keys in
      `Chart_BorderLine_Style`.
- [x] **P2** Evaluate rounded-rectangle outlines at the whole-twip extent measured from Word's
      native PDFs. The path and text placement in `tdf117028` still have small raster differences.
- [x] **P2** Render grouped VML freeforms with literal line coordinates, even-odd fills and a
      hairline for zero-width strokes. Preserve the original VML when saving.
- [x] **P2** Align grouped VML hairlines using the quantized outer joins of each closed contour.
      The frame in `n820504` now has Word's origin and extent.
- [ ] **P2** Match the remaining VML path coordinate precision, wide-stroke bounds, and the
      vertical alignment tie in the A4 freeform probe.
- [x] **P2** Resolve horizontal text origins through the printer's physical grid and round PDF
      text-matrix coordinates to Word's point precision. `tdf157628` now matches Word's raster
      at 96 DPI, and the 1134-twip margin in `tdf119908_smart_hyphenation` uses Word's device column.
- [x] **P2** Carry a PDF glyph positioning error of exactly three thousandths of an em to the
      next glyph. All pixels in `fdo112025-insert` now match Word at 96 DPI.
- [x] **P2** Round a right-aligned line's width from its exact device column. All pixels in
      `tdf134264` now match Word at 96 DPI.
- [x] **P2** Open the pinned public DOCX sample through the browser viewer, measure Print Layout
      page counts, and compare PDFs downloaded through File > Export with cached Word references
      (#492).
- [x] **P2** Pin regression fixtures from the initial three LibreOffice Writer collections and wire the
      headless and browser comparisons into the release workflow (#492).
- [x] **P2** Record the 384 Word reference PDFs and seed the private cache used by the
      GitHub-hosted release comparison workflow (#492).
- [x] **P2** Add 96 distinct LibreOffice Writer fixtures and record PDFs with LibreOffice itself
      for an independent comparison against the same ooxml exports.
- [x] **P2** Preserve consecutive authored spaces in selectable PDF text. Word text lines
      now match in `tdf136613`, `tdf129237` and `MsWordCompTrailingBlanks`.
- [x] **P2** Keep blank tab stops as selectable separators without filling their advance
      with spaces. A native Word probe matches extracted text across ten tab-stop positions.
- [x] **P2** Preserve the selectable space before a dotted tab leader when the first whole
      dot cell starts to the right of the preceding text. The text lines in
      `tdf154319-ToC_with_s_and_d` match Word.
- [x] **P2** Align batches of dotted tab leaders on Word's PDF device grid. Native controls
      cover four fonts and four sizes. `tdf154319-ToC_with_s_and_d` and `hyperlink` match
      Word pixel for pixel at 96 DPI.
- [x] **P2** Keep an exact-height row intact when only its text would fit before a page break.
      In `tdf129575-directAfter`, row 15 starts on the third page as it does in Word.
- [x] **P2** Give an empty continuation page to the continuous section whose contents start
      at its top so the page gets the correct first-page header and footer. The native PDF for
      `tdf131963` matches line by line.
- [x] **P2** Use the document's display defaults and any local math justification for a
      standalone equation. Word probes cover inherited centre and right alignment, explicit
      left and right alignment, and an inline equation next to text.
- [x] **P2** Match Word's spacing after standalone equation punctuation, including across math
      runs. The native Word PDF for `tdf170171` matches line by line.
- [ ] **P2** Honour per-run fonts within standalone equations (`tdf170171`).
- [x] **P2** Centre flat area-chart labels between the top and bottom of their filled segment
      and use the authored fill opacity. The native PDF comparison for `tdf130031`
      shows its value labels inside the filled area.
- [x] **P2** Reserve room in an automatic horizontal date axis for the first and final date
      labels. `tdf130031` retains the complete final year in PDF.
- [x] **P2** Use the source cell's date format and the host's short date for linked chart
      axes. `tdf130031` now matches Word's extracted PDF text with the reference regional format.
- [x] **P2** Move a wrapping autofitted text box and its anchor to the next page when the box
      crosses the paper edge and fits on a fresh page. `tdf115719b` now matches Word's text lines.
- [x] **P2** Preserve literal Unicode separators when reading XML 1.0 content. In
      `tdf152983-1-min`, Word keeps the line separators inside the same text line.
- [x] **P2** Match Word's line height for blank paragraphs and cells containing ordinary, en,
      em or four-per-em spaces in an oversized font. `tdf153136` now matches Word's text lines.
- [x] **P2** Use Word's unstyled cell margins in DOCX packages without a styles part.
      `tdf109524` now matches Word pixel for pixel under the pinned comparison profile.
- [x] **P2** Capture native Word PDFs for the 96 expanded fixtures. Word 16.0.20625 used
      Open and Repair for one fixture and Microsoft Print to PDF for another. The reference cache
      records these modes separately from the 94 standard exports.
- [x] **P2** Read fractional page settings as whole twips in the document model and section
      layout. Five public corpus exports now use the same A4 paper size as Word.
- [ ] **P2** Match Word's page flow on the corrected A4 paper size in the fractional page
      settings fixtures. Three of the five still differ in page count.
- [ ] **P2** The native Word and LibreOffice PDFs differ on missing bookmark fields in
      `tdf164905`, equation punctuation in `tdf170171`, and tab-separated text in
      `tdf106690-cell`. The export follows the observed Word behavior for those cases.
- [x] **P2** Refresh unlocked numeric `PAGEREF` fields for bookmarked body paragraphs during
      PDF export. Table of contents entries in `tdf164905` now show the current page number.
- [x] **P2** Reverse the inherited bold weight for a broken bookmark field. In `tdf164905`,
      the error appears in regular weight next to the bold table of contents text.
- [x] **P2** Start dot leaders from the device position of a preceding plain tab in the same
      line. All three pages of `tdf164905` now match Word's extracted text lines.
- [x] **P2** Read VML text wrapping and vertical anchoring on the enclosing shape. The two text
      boxes in `shape-anchored-in-follow` now resize to their text and center it vertically.
- [x] **P2** Apply the anchor section's document grid to body text boxes. The line pitch of both
      text boxes in `shape-anchored-in-follow` now matches Word.
- [x] **P2** Position the text frame on the resized outline of unwrapped text boxes. The inset
      of the ellipse in `shape-anchored-in-follow` follows its displayed width.
- [x] **P2** Use saved VML wrap contours for tight and through wrapping. In
      `shape-anchored-in-follow`, the right column follows the ellipse's contour.
- [x] **P2** Use the legacy font kerning table for PDFs in Word compatibility modes before 15.
      Word probes with Carlito, Calibri and Liberation Serif reproduced the mode-dependent
      spacing. The corrected measuring and drawing reduce line breaks in `shape-anchored-in-follow`.
- [x] **P2** Round the kerned Calibri advance as a unit on the PDF printer grid. Word controls in
      compatibility modes 14 and 15 match pixel for pixel, as does `tdf167526` at 96 DPI.
- [x] **P2** Hang terminal punctuation attached to Latin words in justified East Asian runs,
      account for the line grid when wrapping around floats, and justify the last line before a
      legacy section break when expansion is enabled. Keep the full-width header distinct from
      body columns in PDF extraction. All pages of `shape-anchored-in-follow` match Word line by line.
- [x] **P2** Resolve relative `PAGEREF` switches (`\p`: "above", "below" or "on page N") and
      locate bookmarks within paragraphs that span pages (`layout/page-references.ts`).
- [x] **P2** `PAGEREF \p` words follow Word's display language, not the field's: an English
      Word 16 showed "above", "below" and "on page N" for result runs in 24 languages, as the
      export does by default. A host names another display language with
      `pageReferenceLanguage` (`exportDocxPdf`, layout options); Spanish, Dutch and Italian take
      the words of the localized Microsoft "Field codes: PageRef field" articles
      (`docx/page-reference-field.ts`, `pdf-export/relative-page-references.test.ts`).
- [ ] **P2** `PAGEREF \p` words for German, French, Portuguese, Russian, Chinese, Japanese and
      Korean display languages are unsourced (their Microsoft articles keep the English "on page #"
      or contradict their own examples, and no localized Word was measured), so they show English.
- [x] **P2** Print Layout and PDF resolve numeric header and footer page references to a body
      bookmark using its displayed page number, including section numbering. Locked fields
      keep the saved result.
- [x] **P2** A header or footer's `PAGEREF \p` names the body bookmark's page even on that
      page, as measured in Word 16 with decimal and Roman page numbers. Both pagination and
      drawing use the display language (`layout/story-margins.test.ts`,
      `pdf-export/relative-page-references.test.ts`, `print-page-reference-language.test.ts`).
- [x] **P2** Resolve numeric and relative page references to bookmarks in headers and footers,
      including fields and targets inside their text boxes. Word 16 uses the section's format
      for page one and compares the six header and footer parts in story order. A bookmark
      in a text box keeps its anchoring section's first page when the next section inherits
      the box. See `pdf-export/relative-page-references.test.ts`,
      `pdf-export/text-box-bookmark-fields.test.ts` and `print-page-reference-language.test.ts`.
- [x] **P2** Word Print Layout refreshes body page references using the editor's display language,
      including when it changes on an open document. The Spanish editor shows localized relative
      references, with English retained for languages without verified words
      (`src/ui/src/docx/print-page-reference-language.test.ts`).
- [x] **P2** Rasterize flat front-facing `w14:scene3d` effects on runs and list markers. The third
      page of `tdf164905` now matches Word's extracted text lines.
- [ ] **P2** Match the raster masks of flat 3-D text to Word and render scenes with camera rotation,
      bevel, extrusion or contour.
- [x] **P2** Preserve the trailing space after dotted leaders before the next text. This keeps the
      dots and page numbers separate in extracted text from `tdf164905`.
- [x] **P2** Reflow a footer around square-wrapped drawings anchored to the bottom margin, including
      their vertical text clearance. The blue footer rule in `tdf164905` matches at 96 DPI on all
      three pages.
- [x] **P2** Draw charts inside Word drawing groups in the editor, Print Layout and PDF export.
      The chart in `tdf124398_groupshapeChart` is visible and its original part survives a text edit.
- [x] **P2** Keep authored X coordinates when scatter caches contain blanks, and draw scatter
      groups that share an axis pair with each group's line and marker styles.
      `tdf124398_groupshapeChart` shows both series and Word's four logarithmic X-axis ticks.
- [x] **P2** Use round automatic tick units on scatter axes with fixed bounds and position rotated
      manual axis titles in chart-frame coordinates. Charts inside drawing groups use the document
      font metrics. The scatter chart in `tdf124398_groupshapeChart` has Word's nine vertical ticks.
- [x] **P2** Use scatter series lines and markers in Word's automatic side legend. Recalculate
      caption sequences in the text box story when laying out the page.
      `tdf124398_groupshapeChart` matches Word's extracted text line by line.
- [ ] **P2** Match the scatter chart's remaining visual geometry and support editing and ungrouping
      chart members from the Word UI. Chapter resets and bookmark references in `SEQ` need native
      verification.
- [x] **P2** Keep the first paragraph visible in fixed-height table rows with automatic top
      paragraph spacing, as measured against Word and LibreOffice (`tdf117982`).
- [x] **P2** Draw authored cartesian chart axis titles in Word Print Layout and PDF export,
      including wrapped text and the vertical placement of side titles (`tdf134676`).
- [x] **P2** Measure Word's chart titles with the document font metrics and give the automatic
      bottom axis title the same wrapping width and margin as Word. The native PDF text lines
      match in `tdf134676`.
- [x] **P2** Reserve the measured bottom axis title in Word's automatic clustered column plot.
      Native PDFs cover one and two lines, larger text, and overlay titles in `tdf134676` controls.
- [ ] **P2** Match the remaining chart frame, gridline, bar, and title pixels in `tdf134676`.
- [x] **P2** Keep a rotated, vertically merged table cell in its printed page fragment. `tdf127118`
      now exports on two pages, as in Word and LibreOffice.
- [ ] **P2** Explicit chart axis title positioning and text rotation need further native checks.
- [x] **P2** Turn text in non-splitting table rows with a minimum height. The bottom-to-top
      label in `tdf124261` now stays on one line, as in Word.
- [ ] **P2** Turned table cells in nested tables and rows that can split still need layout
      support. Floating-table cases need more native checks.
- [x] **P2** Reserve the physical footer for continuous section columns. With Carlito supplied,
      `shape-anchored-in-follow.docx` exports three pages and keeps the VML rectangle on page two.
- [x] **P2** Keep the formatted opening section mark when a continuous section shares the page.
      The opening baselines in `tdf131963` match Word, and the heading and oval in
      `shape-anchored-in-follow` move to within 0.12 pt of their native vertical positions.
- [ ] **P2** Match header wrapping, body flow around VML shapes and shape dimensions in
      `shape-anchored-in-follow`.
- [x] **P2** Write separate PDF text objects for each visual line. The wrapped form fields in
      `FDO78292` now extract in the same line order as Word's fields.
- [x] **P2** Balance double-spaced continuous columns, suppress first-paragraph automatic space
      before in running stories, and draw legacy form checkboxes at their authored size. The
      German form `05161e8497ba983257cf4e0284622fccf22804793dd68b38f89e8fa5fe75a89a` matches both
      Word's two-page pagination and extracted text lines with Arial and Times New Roman supplied.
- [x] **P2** An empty page-break paragraph at the bottom of a full page no longer creates a
      blank intermediate page. The release-corpus form beginning `c39cc7437` now matches Word's
      three pages (`layout/regression.test.ts`).
- [x] **P2** Word compatibility mode 15 reduces a top-and-bottom floating shape's vertical offset
      when the shape still fits below its anchor. Two release-corpus documents beginning
      `76bd5e603` and `da732dfb9` now match Word's three pages (`layout/floats.test.ts`).
- [x] **P2** Draw automatic titles for multi-series classic charts and keep long outside pie
      labels inside the chart frame (`Chart_BorderLine_Style`, `outside_long_data_label`).
- [x] **P2** Wrap outside pie labels with the document font and honor the authored vertical
      overflow settings. `outside_long_data_label` matches Word's PDF text lines.
- [ ] **P2** Match the pie plot geometry, border and label positions in `outside_long_data_label`.
- [x] **P2** Keep modern continuous sections with the same bottom margin on the physical
      page that owns their footnote area. The LibreOffice `tdf139336` corpus case keeps all
      ten notes and paginates on one page, as Word does (#492).
- [x] **P2** End balanced continuous text columns at their average filled height when the text
      fits above it. The next paragraph starts at 228.5 pt in the Word 16 no-break control and
      235.7 pt with the explicit column break. Both files export on one page
      ([#650 fixtures](https://github.com/ChristopherVR/ooxml/issues/650)).
- [ ] **P2** Pagination can leave an extra page when a manual break is followed by a new-page
      section boundary. A page-relative text box can open a page after a break even without
      trailing text; remaining floating anchor cases need more native comparisons (#504, #509).
- [x] **P2** Lay out and draw tables inside footnotes and endnotes. `tdf146346` matches Word's
      extracted PDF text line by line.
- [x] **P2** Match Word PDF export's implicit final paragraph after a document-ending table.
      Native controls verify inline and floating tables and preserve authored compact marks.
- [x] **P2** Reserve the final paragraph's after spacing when splitting a table cell. Word's
      widow control moves the whole row in `Cool15942_tableSplitRowReformat`, and both pages now
      match its extracted PDF text line by line.
- [x] **P2** Exact table row heights include the largest bottom cell margin, as documented in
      MS-OI29500 17.4.80. This also sets the height of a header's table when it pushes body text down.
- [x] **P2** Reserve top border space in table row layout for text, nested tables and anchors.
      Native probes verify automatic, minimum and exact heights with shared and outside top edges.
- [x] **P2** Match the PDF short-dash tile pattern and phase for the top and right edges in
      `tdf136613`. Both edges match native Word at 96 DPI.
- [ ] **P2** Match short-dash left and bottom table borders and their corners in PDF. Native
      controls with intersecting short dashes still differ at some endpoints.
- [ ] **P2** Footnote tables continue at whole-row boundaries. Layout within a split row
      and vertical merges spanning a note continuation need native verification.
- [x] **P2** Keep the space after a footnote's last paragraph in the note area above the bottom
      margin, and move the note's last line on when it does not fit with that space (#929).
      All 60 Word 16 probe cases match (`docx/__fixtures__/footnote-space-after`).
- [x] **P2** Keep the reference line with one line of a note when widow control is off or
      the opening paragraph has only one line. A split note ends the page's body even if
      its last line moves with extra space after it (#423, `layout/footnote-space-after-word.test.ts`,
      `layout/footnote-widow-control.test.ts`).
- [x] **P2** Absorb a final manual page break carried by the section-ending paragraph when
      the boundary starts a page, or when the boundary is continuous in legacy compatibility
      mode. Preserve the separate paragraph mark when `w:splitPgBreakAndParaMark` is enabled
      in legacy mode. Word 16 probes cover modes 11, 12, 14 and 15.
      `tdf131963` now exports on Word's ten pages. LibreOffice Writer exports eleven.
- [ ] **P2** A page-relative text box can open a page after a break even without trailing text.
      Remaining floating anchor cases and page breaks in separate paragraphs before section
      boundaries need more native comparisons (#504, #509).
- [x] **P1** Keep side-by-side floating tables on shared continuation pages, preserve locally
      valid vertical merges, and resolve cross-script theme font references. The release-corpus
      case beginning `33a4668e7168` now matches Word's 13 pages with its reference fonts supplied.
- [x] **P2** A negative-offset floating table follows its text anchor when a preceding table
      wraps that anchor down the page. The release-corpus case beginning `25ec01633db3` matches
      Word's five-page pagination.
- [ ] **P1** Exact text wrapping, borders and cell placement still differ across the 13-page
      floating-table case. Continuations with repeating headers, footnote references, or full-width
      overlap still need native verification.
- [x] **P2** Reserve the last line's after-spacing when it clears a legacy floating table near
      a page boundary. Word 16 controls cover empty marks, visible lines and unchanged flow
      without the table.
- [x] **P2** Keep a fitting body line on its page when a later floating table would otherwise
      push it past the bottom. Word 16 controls cover text and margin anchors, one very tall line,
      and the last of several ordinary lines.
- [ ] **P2** Match Word's font fallback near page boundaries. The mark and following paragraph
      match native pagination when the export host supplies Word's font; unmatched fallback
      metrics can still move the following paragraph to a different page.
- [x] **P2** Keep unmerged floating table fragments anchored when they break between intact
      rows. The native PDF for `floattable-nosection-7in` shows the next paragraph next to the
      continuation table. Word also writes line numbers with the body text before drawing the
      floating table, as in `tdf167526`.
- [x] **P2** Align PDF line numbers on the printer grid. Snap the column and numbering distance
      separately, use the automatic distance when the authored distance is zero, and place each
      digit with its rounded advance. Native controls cover 11 and 12 pt Calibri, explicit and
      automatic distances, and the change from two digits to three.
- [x] **P2** Paint isolated solid paragraph side borders on the PDF printer grid, one rectangle
      per text line. Native controls cover both sides, paragraph spacing and two-column sections.
      Page 3 of `tdf164905` now matches Word in the side border pixels.
- [x] **P2** Resolve legacy and logical paragraph indents in the direction of the text. Apply
      right-to-left first-line and hanging indents at the right edge. Native controls in modes 14
      and 15 match the text and side borders with asymmetric, mixed and negative indents.
- [x] **P2** Resolve paragraph alignment after inheriting the writing direction. Word treats
      legacy left and right alignment as start and end. Preserve the saved value for untouched
      paragraphs and use the effective direction when writing an alignment edit. The paragraphs
      in `tdf106174` now align to the same sides as Word.
- [x] **P2** Honor legacy floating-table position for margin-anchored tables and pictures positioned
      outside a table cell. Export isolated solid vertical rules on Word's PDF device grid.
      `tdf78727` now matches every raster pixel at 96 DPI.
- [x] **P2** Position a nested floating table at its margin and text offsets when it fills the cell
      beside an empty trailing anchor. Preserve the PDF paragraph mark after an explicit final
      line break. `tdf170477` matches Word's extracted text on all five pages.
- [x] **P2** Constrain a margin-anchored nested floating table to the enclosing cell's edges.
      Native controls cover authored offsets and cell margins. In `floattable-in-cell`, the
      nested cell's text raster now matches Word.
- [x] **P2** Round Aptos glyph advances at the printer-row threshold for the document's
      compatibility mode. `floattable-in-cell` now matches Word pixel for pixel at 96 DPI.
- [x] **P2** Apply the same compatibility-dependent glyph rounding to Calibri, Arial and
      Times New Roman. Native controls cover sizes from 9 to 18 pt in modes 14 and 15.
- [x] **P2** Inherit Word's Normal defaults when a DOCX style catalog omits `w:docDefaults`.
      In `tdf104167`, both pages now use Word's 12 pt theme font and baseline.
- [x] **P2** Place text beside a nested floating table when the cell is wide enough, and honor
      the table's vertical offset and alignment in the enclosing cell. Word 16 PDFs of
      `table-word-layout` n01-n08 match line for line: text runs beside (on both sides when there
      is room), a text anchor follows the text before the table, a margin or page anchor counts
      from the cell top (where an alignment keeps it at the top), and the horizontal alignment
      or offset is taken in the cell's content box.
- [x] **P2** Wrap text around an authored DrawingML contour using the polygon's extent on each
      line. The chevron in `tdf143760_ContourToWrapOff` matches Word's extracted text line by line.
- [x] **P2** In legacy compatibility modes, place a non-wrapping object at the displaced text track
      when its wrapping siblings move the anchor paragraph sideways. Native probes verify the
      column, character, paragraph, line and fixed page frames in `tdf98987`.
- [x] **P2** Use the source edge regions when `tblLook` leaves those flags unspecified, and start
      vertical banding after the first styled column. PDF shading uses Word's color precision
      and gray color space.
- [x] **P2** Align solid-bordered inline table shading to the interior of the device-grid rules.
      Native PDFs verify the fill extents on the two shaded pages of `tdf138020_all_rows_tblHeader`.
- [x] **P2** Paint inherited cell shading behind each line of a solid-bordered inline table and
      preserve the row's draw order. All pages of `tdf138020_all_rows_tblHeader` match at 96 DPI.
- [x] **P2** Match the remaining shading extents in borderless, merged, and rotated table cells.
      Word 16 PDFs of `table-word-layout` x01-x05 match within 0.15 pt: no line fill in the rows a
      vertical merge covers, and a rotated line's fill runs down the whole merged cell. Word's
      repeated per-line fills in borderless cells (same colour, inside the cell fill) are not
      emitted.
- [x] **P2** Preserve the authored tint and shade byte precision in WordprocessingML colors.
      Native gray cell shading in `tdf138020_all_rows_tblHeader` verifies the corrected channels.
- [x] **P2** Match the remaining chromatic tint and shade values. Table cell, paragraph and run
      fills follow Word's integer HLS rule exactly (`docx/word-theme-tint.test.ts`, 2026-12-06).
- [ ] **P2** Verify generated and rotated wrap contours and the gaps between disjoint parts of a
      polygon. Remaining geometry and drawing differences in `tdf143760_ContourToWrapOff` still
      change the raster.
- [x] **P2** Preserve the table paragraph's terminating space in selectable PDF text. Adjacent
      cell text joins on the same extracted line in `tdf133647`.
- [x] **P2** Load Strict WordprocessingML in the shared Word loader used by the editor and PDF
      exporter. Strict namespace declarations, related SmartArt and universal page measurements
      load through the existing model; edited saves restore Strict namespace declarations (#517).
- [ ] **P2** Audit Strict-specific values and native validation of edited Strict packages beyond
      the namespace round trip and universal measures.

### File format and preservation

- [x] **P2** `w:shadow` on table cell borders and page borders was not modeled, drawn or written
      back when those borders were rewritten (issue 377): table, cell and page border sides now
      read it, keep it when that side or another is rewritten, write it for a new side, and draw it
      to the right and below in Print Layout and the PDF export. Evidence:
      `src/core/docx/border-shadow-round-trip.test.ts`, `src/ui/src/docx/page-borders.test.ts`,
      `src/core/docx/pdf-export/export-pdf-graphics.test.ts`.
- [ ] **P2** Linked pictures (`a:blip r:link` to a web address) are not drawn: Word downloads
      them on open, the Word packages never do
      ([powerpoint-external-content.md](../shared/external-content.md), observed 2026-11-19).
- [x] **P0** Legacy `.doc` opens as main-body text only: tables, headers, footers, images, fields
      and formatting are dropped, and saving writes plain paragraphs. Closed: `readDocModel`
      (`@christophervr/ole2`) is converted to a WordprocessingML package that the normal reader
      opens (`src/core/docx/load/legacy-doc.ts`, `legacy-doc/`): styles, numbering, run and
      paragraph formatting, tables (spans, merges, borders, shading, nested), sections, headers and
      footers by variant, footnotes, endnotes, comments, pictures (inline and floating), text
      boxes, hyperlinks, fields and bookmarks. The result saves as a full `.docx`.
- [ ] **P1** Legacy `.doc` writes back only paragraph text edits: `save()` keeps the binary format
      (unchanged bytes, or text edits to plain paragraphs) and refuses anything else; the editor
      saves `.docx` through `saveDocx()` (the file is renamed on open and the load warnings say so).
      No full `.doc` writer. Not converted: revision marks,
      form-field data, the commented text range of a comment (it is anchored at its mark), drawing
      shapes other than pictures and text boxes (lines, rectangles, groups), embedded OLE data
      (the preview picture is kept), WordArt, line numbering, footnote numbering settings, macros,
      document protection, table-style definitions, hyperlink and field flags, `PICT` and
      Symbol-font character runs.
- [x] **P1** Styles: Create a Style and Modify Style for paragraph, character, linked and table
      styles with undo; edited style catalogues, latent styles and the theme are saved with
      unknown markup kept (`style-catalog-save.test.ts`, `theme-save.test.ts`,
      `src/ui/src/docx/style-commands.test.ts`). Desktop Word 16 opens a saved file without repair
      and lists all four new styles with their base styles and the edited theme colour and font.
- [x] **P2** A table style's paragraph formatting (`w:pPr`, including conditional regions) is
      applied in the editor, Print Layout and PDF between the document defaults and the paragraph
      style, with both halves of `overrideTableStyleFontSizeAndJustification` ([MS-DOCX]): the
      default paragraph style's left justification and its 11 or 12 pt size (`w:sz` and
      `w:szCs` independently) do not override the table style's (#353,
      `docx/paragraph-styles.ts`, `docx/run-formatting.ts`,
      `layout/table-style-font-size.test.ts`).
- [x] **P1** Table-level properties (width, alignment, indent, borders, style, look, grid widths)
      are editable in core with both fresh and source-preserving save/reload round-trip support
      (`docx/table-properties-edit.ts`, `write-table-level-properties.ts`; verified in
      `table-properties-edit.test.ts` and `table-fidelity.test.ts`).
- [x] **P1** Tracked table, row, cell and grid property changes (`tblPrChange`, `trPrChange`,
      `tblPrExChange`, `tcPrChange`, `tblGridChange`) are modelled and listed as one "Formatted
      Table" change per table, as Word 16 lists them; Accept All and Reject All (in the core, with
      reviewer and formatting-only filters, and in the editor) give the XML Word's own Accept All
      and Reject All give (`docx/property-revisions.test.ts`, Word-saved fixtures). Section
      property changes (`sectPrChange`) are listed, accepted, rejected and recorded from page
      setup while tracking, with Word's partial snapshot (`docx/ui/track-section-formatting.test.ts`).
- [x] **P1** Formatting a table, row or cell while tracking records the table's one "Formatted
      Table" change, keeping the first snapshot once and dropping the change when the formatting
      is put back, as Word 16 does; table changes are marked in All Markup with a balloon and are
      accepted and rejected one at a time (`docx/ui/table-property-revision.ts`,
      `src/ui/src/docx/review-property-changes.test.ts`). Tracked cell insertions, deletions and
      merges (`cellIns`, `cellDel`, `cellMerge`, which Word 16 itself no longer writes) are read,
      listed as Word's Inserted, Deleted and Merged Cells, marked in Word's cell colours, resolved
      singly or together in the core and the editor, and saved (`docx/table-cell-revisions.test.ts`).
- [x] **P1** With Track Changes on, typing and deleting in an existing header, footer, footnote or
      endnote (double-click to edit) is recorded as tracked changes, as in the body, and Accept All
      and Reject All resolve them (`src/ui/src/docx/track-story-edits.test.ts`).
- [x] **P1** Review > Show Markup (Formatting and Specific People) filters what All Markup marks,
      Accept and Reject All Changes Shown follow it, and Accept or Reject All Formatting resolve only
      formatting; All Markup draws Word's "Formatted: ..." balloons and the pilcrow of an inserted or
      deleted paragraph mark, and No Markup, Simple Markup and Original join a paragraph to the next
      where its mark's change shows resolved (`src/ui/src/docx/review-markup.test.ts`).
- [x] **P1** With Track Changes on, the paragraph marks that a multi-paragraph paste or Enter over
      a selection inserts are recorded as inserted marks (the last part of a split paragraph keeps
      its own mark and formatting), and deleting or replacing a selection that spans paragraphs
      records the deleted marks, so Accept and Reject give back the paragraphs, as in Word
      (`docx/ui/track-paragraph-marks.ts`, `src/ui/src/docx/track-paragraph-marks.test.ts`). A
      split paragraph that carries paragraph-level bookmarks is still split untracked. Whole
      paragraphs inserted after the last paragraph of the body or a cell move that paragraph's
      mark to the last inserted one, so Reject leaves no empty paragraph behind.
- [x] **P1** With Track Changes on, inserting a table row records Word 16's one row insertion
      (`w:trPr/w:ins` and the cells' paragraph marks) and deleting one keeps it as a tracked
      deletion with its text; deleting a row inserted while tracking removes it, an inserted column
      is the table's "Formatted Table" change that rejecting leaves in place, and deleting columns,
      merging and splitting cells are not tracked, all measured against Word 16 through COM. A
      tracked row is one revision, hidden in No Markup (deleted) or Original (inserted), accepted
      and rejected whole (`docx/table-row-word-fixtures.test.ts`,
      `src/ui/src/docx/review-table-rows.test.ts`, `e2e/docx/review-table-rows.spec.ts`). Legacy
      list-number changes (`w:numberingChange`, `w:numPr/w:ins`) are listed as Word's "Formatted
      Bullets and Numbering" and removed by Accept or Reject as in Word; a list change made while
      tracking is a `w:pPrChange` with the earlier `w:numPr`, worded as Word words it
      (`docx/numbering-revisions.test.ts`). PDF export prints the Original view
      (`markup: 'original'`), joining a paragraph whose mark was inserted and dropping inserted
      rows, and its markup pane shows list-number and cell-mark balloons
      (`docx/pdf-export/export-pdf-review-views.test.ts`).
- [x] **P1** With Track Changes on, inserting a page or column break or a footnote or endnote
      reference records an insertion, and deleting one keeps it as a tracked deletion, as Word
      does; rejecting an inserted reference removes its note (`docx/ui/hard-break-revisions.ts`,
      `src/ui/src/docx/track-breaks-and-notes.test.ts`). The text of a new note is not tracked.
- [x] **P1** With Track Changes on, an inserted or pasted inline picture records an insertion and a
      deleted one stays as a tracked deletion; dragging a picture records its deletion and its
      insertion (`src/ui/src/docx/track-pictures.test.ts`). Word records a dragged picture as a move.
- [x] **P1** Fields update as in Word: each shows its saved result until updated (F9 on the
      selection, right-click Update Field, Ctrl+A then F9, References > Update Fields), and PAGE,
      NUMPAGES and SECTIONPAGES (with `\*` number formats) follow the pagination in the body,
      headers and footers, Print Layout and PDF. An update computes DATE, TIME, PAGE, NUMPAGES,
      SECTIONPAGES, TOC, SEQ, REF, PAGEREF, NOTEREF, STYLEREF, DOCPROPERTY, the document
      information fields, IF, COMPARE, QUOTE, `=` (with `\#` number pictures, bookmarks and the
      table references ABOVE, BELOW, LEFT, RIGHT, A1 and A1:B2, read as Word 16 reads cells:
      the leading number, up to the first cell without one), NUMWORDS and NUMCHARS (Word 16's
      counting rules, measured with `ComputeStatistics`), SECTION, EDITTIME (`TotalTime`), FILENAME
      (the host's file name), AUTONUM*, LISTNUM, SYMBOL, INDEX, TOA, CITATION and BIBLIOGRAPHY,
      and writes the result into the saved file. File > Options > Display "Update fields before
      printing" updates them before printing and PDF export. Toggle Field Codes
      (Shift+F9, Alt+F9, right-click) draws `{ code }` on the editing surface and the pages; Lock
      (Ctrl+F11, `w:fldLock`), Unlock (Ctrl+Shift+F11) and Unlink (Ctrl+Shift+F9) work as in Word
      (`docx/computed-fields.ts`, `docx/formula-table.ts`, `docx/layout/body-page-fields.test.ts`,
      `ui/src/docx/field-commands.test.ts`).
- [x] **P2** Word Count, NUMWORDS and NUMCHARS distinguish typographic spaces from ordinary
      separators. Thin and narrow no-break spaces count as text; regular no-break space,
      four-per-em space and ideographic space separate words without contributing to the
      character count without spaces (`docx/statistic-fields.test.ts`, measured in Word 16).
- [ ] **P2** Fields an update leaves as saved: LINK, DATABASE, FILESIZE, TEMPLATE, USERNAME and the other sources outside the document, FILENAME `\p` and
      FILENAME of an unnamed document, DOCVARIABLE with unsupported switches and other fields this
      editor does not compute. An explicit update shows a formula naming a missing bookmark as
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
- [x] **P2** Explicitly updating a DOCVARIABLE field with an unknown or missing name writes
      Word's bold error. Opening the document without updating keeps the saved result
      (`docx/document-variables.test.ts`, `ui/src/docx/field-commands.test.ts`).
- [x] **P2** Show Word's bold error text in Print Layout and PDF when a body REF, PAGEREF
      or NOTEREF field names a missing bookmark. Locked fields retain their saved results.
      The native Word PDF for `hyperlink.docx` matches line by line.
- [x] **P2** A HYPERLINK written as a complex field (`w:fldChar` and `w:instrText`, as Word writes
      table of contents entries and cross-reference links), and a REF or PAGEREF with `\h`, is a
      link: Ctrl+click follows it on the editing surface and the pages, Edit Link rewrites its
      instruction, Remove Link unlinks it, and PDF export links it (`docx/hyperlink.ts`
      `fieldHyperlink`, `docx/ui/field-links.ts`).
- [ ] **P2** Legacy form fields (FORMTEXT, FORMCHECKBOX, FORMDROPDOWN) are filled, toggled and
      picked. Qualified local entry and exit names follow standard module renames on save. Leaving
      an edited plain text result applies supported number and date pictures and text case.
      Calculate on exit updates plain numeric calculations with unambiguous form references in the
      editor and `fillFormFields`. Times and dates with times follow their pictures. In the editor,
      calculations also read a bookmark inside one paragraph and a value in several formats. Entry
      and exit macros run as the user moves between the fields of a form protected for filling in,
      in the document's macro session: only after macros are enabled, and only procedures of the
      document's project (`ui/src/docx/form-field-macros.ts`). They do not run in a shared session,
      where a co-author can still write a macro name that runs later, outside the room, once macros
      are enabled. Bookmark references in `fillFormFields`, nested fields, rewriting a result in
      several formats, number pictures with `x`, `+` or `-`, `ActiveDocument.FormFields` for macros
      and native checks (whether Word runs these macros outside a protected form) remain open
      (`docx/parse-warnings.ts`).
- [x] **P2** Refresh unlocked legacy form date and time results from their nested fields when
      paginating. The PDF for `tdf79435_legacyInputFields` matches Word line by line when
      replaying the reference export time.
- [x] **P2** Word uses the machine's configured date and time formats for a clock field without
      an explicit picture. A host supplies them as `clockDefaults` (`{ date, time, language }`,
      Word pictures) to `exportDocxPdf`, the editor's `exportPdf`, the layout options and
      `computedFields`; without them nothing changes for English. Fields in other languages take
      the defaults Word 16 showed for their language (`dd.MM.yyyy` in German, `yyyy/MM/dd` in
      Japanese, measured for 34 languages; `docx/field-date-locale.ts`,
      `docx/field-date-locale.test.ts`, `docs/docx/api.md`).
- [x] **P2** Match Word 16's TIME defaults for zh-CN and zh-SG (`15时1分`), zh-TW
      (`3:01 PM`), zh-HK and zh-MO (a long date). Japanese and Korean also omit the
      leading zero on minutes. Explicit pictures retain the field's own designators
      (`docx/field-date-locale.test.ts`).
- [ ] **P2** Check the default DATE padding on a single-digit day and month in Word.
      Current pictures infer it from SAVEDATE. The long date shown by TIME for zh-HK
      and zh-MO also needs a single-digit sample.
- [x] **P2** The Word editor and all six bindings take `clockDefaults` for Print Layout,
      Update Fields and PDF export. A change redraws the page and remeasures its headers and
      footers. The saved field text stays intact until an update (`e2e/docx/field-commands.spec.ts`,
      `src/ui/src/docx/field-print-update.test.ts`, `layout/story-margins.test.ts`).
- [x] **P2** Display legacy EQ overstrikes with independently raised and lowered text, preserving
      instruction-run formatting. `tdf66401` matches the native PDF text with Arial Black supplied.
- [x] **P2** Print Layout and PDF draw legacy EQ fractions, square and indexed roots,
      centered arrays, default brackets and boxes, including nested combinations. Saving
      keeps the field instructions. See `src/core/docx/layout/legacy-eq.test.ts` and
      `src/core/docx/pdf-export/export-pdf.test.ts`.
- [ ] **P2** Legacy EQ fields draw every documented switch in Print Layout: arrays with their
      alignment and spacing, brackets, displacement, fractions, integrals, sums and products,
      lists, overstrikes with expressions inside them, radicals, shifts and boxes with chosen
      borders, with the bold and italic of each instruction run (`docx/layout/legacy-eq-math.ts`).
      Still open: a variable-height operator (`\i \vc`), superscripts stacked in one `\s`,
      several switches in one field, mixed sizes and colours in one expression, and a comparison
      with Word's own layout.
- [x] **P2** DATE and TIME results name months and weekdays in the result run's `w:lang/@w:val`
      (through styles and document defaults; a month after a day number takes the contextual
      form, measured for Russian in Word 16), and so do the `\@` pictures of CREATEDATE,
      SAVEDATE, PRINTDATE, date DOCPROPERTY fields and merge fields (a merge's own `locale`
      option wins). AM/PM designators follow the language as Word 16 showed them for 34
      languages (none in de-DE, fr, it, pt, ru, sv; `a. m.` in es-MX; 午前 in Japanese; the
      Chinese, Japanese, Korean and Arabic forms also match CLDR), `am/pm` as written and
      `AM/PM` in capitals, and `tt` stays literal as in Word. A run marked as complex script
      (`w:rtl` or `w:cs`) takes its `w:bidi` language (Arabic when none is named); Word 16 does
      not use `w:eastAsia` for these results, even with `w:hint="eastAsia"` or East Asian text in
      the picture, and neither does the editor (`docx/field-date.ts`, `docx/run-language.ts`,
      `docx/field-date-locale.test.ts`, `docx/field-date-language.test.ts`).
- [x] **P2** Word date/time fields match Word 16's short day-period tokens: `a/p` and `a/P` expand
      to the localized designator; `A/P` and `A/p` show `??/P` and `??/p`. Quoted text and
      non-field pictures keep their existing behavior (`docx/field-date.test.ts`).
- [x] **P2** A list number takes the paragraph mark's run properties only when its paragraph has
      no visible text; a numbered paragraph with text still formats its number from its first run
      (`docx/layout/adapter.ts`, `src/ui/src/docx/list-marker-display.ts`). Closed: both format
      the number from the paragraph mark, as Word 16 does with text after the number (the
      paragraph style's bold and the mark's size, measured in its PDF).
- [x] **P1** Numbering drew decimal for most `ST_NumberFormat` values, custom formats and
      style-linked lists. Closed: every format Word 16 draws, the [MS-DOCX] `custom` formats
      (read from and written to `mc:AlternateContent` as Word writes them) and `w:numStyleLink`
      lists, whose counters stay with their own definition, match 9,686 Word list strings
      (`docx/numbering-word-formats.test.ts`, `numbering-style-links.test.ts`). Define New
      Multilevel List offers the 001, 0001 and 00001 formats.
- [x] **P2** Outline, shadow, emboss and engrave (`w:imprint`) were not modelled. Closed: they are
      read, written and resolved as toggle properties across style types, as Word 16's Font
      readings show, and an `w:rStyle` naming a paragraph style is ignored as Word ignores it
      (`docx/style-cascade-word.test.ts`).
- [x] **P2** Outline, shadow, emboss and engrave were approximated on screen and missing from
      Print Layout and PDF; the style lists ignored `w:hidden`, `w:semiHidden` and aliases; a
      list number took no underline, strikethrough or caps. Closed, measured in Word 16's PDF and
      COM: the effects are drawn as Word layers them (`pdf-export/pdf-legacy-effects.ts`), the
      lists follow `Style.Priority` and `Visibility`, and the number takes strikethrough, caps
      and highlight from its paragraph mark or level and underline only from its level
      (`docx/numbering-marker-run.ts`). Picture bullets are drawn in Print Layout and PDF, 2 pt
      shorter than the font; a right-aligned number ends its space suffix at the number position.
- [x] **P3** Latent styles were not offered in the style lists, applying a `w:unhideWhenUsed`
      style kept it semi-hidden, and a double strikethrough was one line. Closed: the headings,
      titles, quotes, captions, TOC levels and emphasis styles are offered as the document's
      `w:latentStyles` settings say and created on first apply with the definitions Word 16
      writes (`docx/builtin-style-definitions.generated.ts`, captured by
      `__fixtures__/builtin-styles/capture-word-styles.ps1`); applying a style unhides it; a
      double strikethrough is two lines one thickness apart, as in Word's PDF.
- [x] **P3** 16 additional Word 16 paragraph and character styles now materialize from
      native definitions: body-text variants, Header and Footer, footnote and endnote text and
      references, Hyperlink and FollowedHyperlink. Their original latent visibility still applies.
- [x] **P3** 13 additional native Word 16 paragraph styles cover Index 1–9, Index Heading,
      Table of Authorities, TOA Heading and Table of Figures. Materializing Index Heading also
      installs its missing next-paragraph style, Index 1. Word can use the preserved
      `w:autoRedefine` flag in Index styles; automatically redefining styles during editing
      is not implemented here.
- [x] **P3** Ten Word 16 HTML-derived paragraph and character styles materialize on first
      apply, including linked character styles for HTML Address and HTML Preformatted.
- [x] **P3** Five Word 16 List Continue paragraph styles and four legacy styles (Macro Text,
      Message Header, Note Heading and Normal (Web)) materialize on first apply. List Continue
      styles retain native indentation and contextual spacing without adding a numbering part.
- [x] **P3** Date, Signature, Envelope Address and Envelope Return materialize on first apply.
      Envelope Address keeps Word's frame definition in the saved style; layout of that frame
      in the editor and PDF export is not verified here.
- [x] **P3** Normal Indent, Comment Subject and Placeholder Text materialize with Word 16's
      native definitions. Normal Indent keeps its half-inch indent, Comment Subject keeps its
      linked and next styles, and Placeholder Text stays semi-hidden without unhide-on-use.
- [x] **P3** Legacy HTML Top of Form and Bottom of Form materialize with Word 16's hidden
      paragraph and linked character styles, hidden text and the appropriate border. Word's
      hidden style flag keeps these styles out of the offered styles.
- [x] **P3** List Number through List Number 5 materialize on first apply when offered by the
      document's latent settings. Each has an independent decimal list and native indentation,
      leaving existing lists unchanged. Undo removes the
      paragraph assignment but keeps the installed definition, as desktop Word does.
- [x] **P3** List Bullet through List Bullet 5 materialize when offered by the document's latent
      settings. Each has its own native single-level numbering, with a Symbol marker and
      progressively deeper left indents. The browser displays the bullet, and downloaded
      documents preserve the style and indentation when reopened in Word.
- [x] **P3** The plain List through List 5 paragraph styles materialize when offered by the
      latent settings. They keep Word's progressive left indents, fixed hanging indent and
      contextual spacing without creating a numbering definition or marker.
- [x] **P3** Hashtag, Mention and Unresolved Mention materialize as Word 16 character
      formatting with the native text color and shading. Applying a style does not add a link
      or create an Office mention.
- [x] **P3** Smart Link materializes as native blue, single-underlined character formatting
      with light-gray shading, with no hyperlink relationship created.
- [x] **P3** Smart Hyperlink materializes separately as a character style. It inherits the
      text color and paints a dotted underline in the editor and story preview without making
      text clickable. Applying and downloading it retains the style in desktop Word.
- [ ] **P3** Built-in styles other than those captured are not offered until a document defines
      them. Remaining groups include legacy styles and other list families.
      List definitions also need numbering, not just style XML.
      Compare all-style visibility, localization of built-in names, and unsupported formatting
      properties separately from first-use materialization.
- [x] **P3** Resized VML picture bullets with PNG images scale against the source image’s
      physical height, including its explicit density. Word PDF controls verify square, wide
      and tall shapes at normal and large marker sizes.
- [x] **P3** Resized VML picture bullets with GIF images scale against their logical canvas at 96 dpi.
      Native Word PDF controls cover both enlarging and reducing the same authored shape.
- [x] **P3** Resized VML picture bullets with JFIF JPEG images scale against their physical height.
      Native Word PDF controls cover unitless, dots per inch, and pixels per centimetre.
- [x] **P3** Resized VML picture bullets use physical JPEG EXIF vertical density before JFIF.
      Word 16 PDF controls cover EXIF inches, centimetres, different horizontal and vertical
      densities, and EXIF orientation without a density (which keeps JFIF).
- [ ] **P3** Verify other picture bullet image formats and modern drawing markup separately.
- [ ] **P1** Legacy VML pictures now read flips and rotation. Direct inline and floating
      pictures save crop, size, alt text and transform edits into the source VML. Native
      reopen, Crop to Shape, and exact geometry, text and placement of legacy groups and
      text boxes in Print Layout and PDF remain open (#511).
- [x] **P1** Absolutely positioned VML rectangles and literal freeforms float in Print Layout and
      PDF export. Text stays in the paragraph when the shape has no wrapping (#657).
- [ ] **P2** Absolute VML freeforms with guide formulas or arcs keep their placement and source,
      and their geometry is read (`drawingml/vml-path.ts`, `drawingml/vml-guides.ts`); a path with
      an unknown command or an unresolved guide is still left out. Not compared with Word.
- [x] **P2** Draw straight VML lines with authored endpoints, anchors and flips. The mirrored
      line in `tdf137678_testVmlLineShapeMirroredY` matches Word's PDF raster at 96 DPI.
- [x] **P2** Render a saved WMF preview inside an embedded OLE object without activating the
      object. The selectable equation text in `tdf138465min` now matches Word's PDF lines.
- [ ] **P2** Rectangular metafile clips keep the embedded equation in `mathtype` selectable
      in PDF. Font substitution and the placement of the equation and the text that follows it
      still differ from the Word print reference.
- [ ] **P1** VML frame fills can share a shape with a text story, including inside a group.
      A frame fill is cut to its shape's preset or path (`docx/vml-frame-fill.test.ts`). Open:
      the corner size of a `v:roundrect` (`arcsize`), legacy WordArt and tiled pictures. Drawing canvases (`wpc:wpc`, with their background
      and outline) and pictures inside `wpg` groups and canvases are drawn in every view and PDF
      export, the canvas picture matching Word 16's PDF position (`docx/picture-look.test.ts`,
      `docx/pdf-export/pdf-picture-look.test.ts`). A click inside a selected group or canvas
      selects one member, which can be moved, resized, turned, flipped, refilled, outlined,
      retexted (as plain text) or deleted, the writer patching only that member's XML
      (`docx/group-member-edit.test.ts`, `e2e/docx/group-member.spec.ts`); the members of a
      locked canvas or of a turned or flipped group cannot be selected, and a group holding a
      picture still cannot be ungrouped, nor a picture grouped.
      DrawingML ink (`w14:contentPart`) is drawn and edited on the Draw tab (`docx/ink.test.ts`);
      legacy VML ink (`o:ink`) is drawn read only from its shape path (its ISF strokes are not
      decoded), cannot be edited on the Draw tab, and is saved as read, moved or resized through
      its style when floating (`docx/vml-ink.test.ts`).
- [x] **P1** A text-only phonetic guide (`w:ruby`) occupies one editor position. Editing
      either tier with `editRubyText` retains the formatting of unchanged text. Adjacent
      typing, deletion, undo, save and reopen are covered in `docx/ruby.test.ts`. Print
      Layout and PDF place horizontal readings above the base. Tests use Word 16 PDF positions
      for left, center, right, distributed letters and distributed spaces.
- [x] **P1** Print Layout combines or rotates runs (`eastAsianLayout`), fits a group of
      runs to one width (`fitText`) and reserves room above or below the text for
      emphasis marks. See `docx/layout/east-asian.test.ts` for edit and reopen tests.
- [x] **P1** Print Layout and PDF place text-only `rightVertical` readings to the
      right of the base. Kana and Bopomofo stay upright, tone marks sit beside the
      last letter and Latin text turns clockwise. See `docx/ruby.test.ts` and
      `e2e/docx/vertical-ruby.spec.ts` for the Word 16 positions and browser tests.
- [ ] **P1** Support guides containing fields or drawings and upright vertical
      paragraphs. Ordinary `tbRl` and `btLr` table cells already rotate their paragraphs.
- [ ] **P2** Refine Latin widths when a vertical reading uses a substitute for Yu
      Mincho or SimSun. In 834 Word 16 samples the guide widths were within 0.24 pt,
      but a Latin reading could start up to 2.89 pt away from Word's position.
- [x] **P1** Picture bullets (`numPicBullet`): resolved (VML `imagedata` and `w:drawing`), drawn as
      the editor marker at the font size or the authored shape size, measured by the picture width
      in page layout, kept byte-identical on save, and creatable through Bullets > Picture bullet...
      (new entry, media part and `numbering.xml.rels` relationship written on save).
- [x] **P1** Protection: forms, read-only, comments-only and tracked-changes-only protection are
      enforced, and Review > Restrict Editing starts and stops them (password checked with the
      ECMA-376 hash, written back on save).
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
- [x] **P1** Digital signatures: Word verifies them on load and shows the verified state (signed,
      signed with the signer not verified, invalid, not verified) in a status bar badge, a load
      notice and File > Info with each signer (`office-ui-signature-status`,
      `src/ui/src/docx/signature-status.test.ts`, `e2e/docx/signature-status.spec.ts`). Only a
      signature that verifies is shown as signed, and the notice says saving edits removes them.
      Unchanged saves keep the original bytes; edited saves remove signature origins, signatures,
      certificates, relationships and content types through `opc/signature`, including
      nonstandard part locations (`src/core/docx/signatures.test.ts`). A browser has no trust
      store, so a valid signature reads "signer not verified" there. The editor does not sign.
- [ ] **P1** ActiveX controls and OLE objects without a supported preview display as placeholders.
      In the main document the placeholder names the kind of embedded file, or the kind of a
      Microsoft Forms control with the caption or text of its property bag
      (`docx/object-labels.ts`). Still open: controls that keep their properties in a binary
      stream (named by kind only), the presentation streams inside an OLE object without a saved
      picture, and activating either in the browser.
- [x] **P2** Comment metadata edits retain source bodies; plain-text edits patch existing runs;
      paragraph and durable IDs, reply anchors, UTC dates and metadata parts stay aligned.
      Evidence: `docx/comment-preservation.test.ts`, `docx/comments.test.ts`, six-binding
      `e2e/docx/comments-pane.spec.ts`, and Word 16 reopen/save checks of five edited variants
      of `docx/__fixtures__/word-comments-native.docx` (2026-10-31).
- [x] **P1** Comment ranges keep their place at character precision: collapsed comments and
      range edges with no commented text beside them (empty paragraphs, a paragraph's start or end)
      are comment points; a range Word ends after a whole table (`w:commentRangeEnd` between
      blocks) no longer runs on through the rest of the document; anchors inside hyperlinks,
      fields, content controls and tracked changes no longer block editing. An edited paragraph
      keeps its source anchors, in their order, at the edges the model gives them. Typing at either
      edge stays outside the range, deleting all of its text deletes the comment, and pasting a
      whole range copies it (Word 16 COM measurements, 2026-12-06). Points print with their balloon
      and note in the PDF. Evidence: `docx/comment-anchors.test.ts`,
      `docx/pdf-export/pdf-comment-points.test.ts`, `ui/src/docx/comment-anchoring.test.ts`, Word
      fixtures `word-comment-whole-table.docx` and `word-comment-overlap-replies.docx`, and edited
      saves reopened in Word 16 with the same scopes.
      In a coauthoring (Yjs) room a comment is also deleted with the last of its text, in the same
      undo step even when a slow view update exceeds the typing interval. A pasted whole range
      copies it for every coauthor
      (`docx/ui/yjs-comment-lifecycle.test.ts`, `ui/src/docx/yjs-comments.test.ts`).
      Accepting a tracked deletion, or rejecting a tracked insertion, that holds a comment's whole
      range deletes the comment and its replies with their `commentsExtended`, `commentsIds` and
      `commentsExtensible` entries (the people part stays), in the model's accept and reject
      commands as in the editor; part of the range keeps the comment on the text left (Word 16
      COM measurements, 2026-12-10; `docx/revision-comments.test.ts`).
- [x] **P2** In a shared document (a Yjs room), paragraphs that people drag while apart stay whole:
      the dragged one is put in anew (`docx/ui/yjs-moved-blocks.ts`), and what others type in the
      paragraphs around it stays there. One that two people drag or cut and paste is there once for
      each of them (`ui/src/docx/collaboration-duplicate-moves.test.ts`).
- [ ] **P3** In a shared document (a Yjs room), what one person types in a paragraph at the moment
      another drags or cuts that same paragraph is lost: Yjs has no move, so the paragraph is taken
      out and put in again as the mover had it. A paragraph dragged within a table cell can still
      get letters of another when two people do this at once.
- [ ] **P3** A paragraph dragged together with its paragraph mark may give the paragraph it is dropped
      at the formatting of the one after its old place. This is read from the code of the editor's
      drop, not confirmed in a browser or compared with Word.
- [ ] **P2** In a shared document (a Yjs room), a list made by a paste, the list buttons or a building
      block sends the others its number but not its definition (`docs/docx/collaboration.md`: numbering
      definitions are not shared), so their editors do not show it as the list it is.
- [ ] **P3** A comment anchor written directly inside a table, row or cell (outside its paragraphs,
      which Word does not write) covers the text up to its other end, stays where it was on save,
      and moves to the neighbouring row or cell, or the text beside the table, when its own is deleted
      (`docx/comment-anchors.test.ts`). Open: a comment anchored only to a picture or
      other object is not copied by a paste.
- [x] **P2** Comment text includes significant spaces, tabs, soft breaks and special hyphens.
      Edits retain surviving inline characters and write new tabs as Word elements, with native
      Word reopen/save evidence (`docx/comment-text.test.ts`, `word-comment-whitespace-native.docx`)
      and display/save coverage in all six bindings (`e2e/docx/comments-pane.spec.ts`).
- [x] **P2** The comments pane edits the text of the reviewer's own comments: Edit on their
      comment only, Save or Ctrl+Enter applies it, Cancel or Escape drops it, a stale draft never
      overwrites a newer edit, and the saved file holds the new text
      (`docx/ui/comment-commands.test.ts`, `src/ui/src/docx/comment-edit.test.ts`).
- [x] **P2** Direct single, double, dotted, dashed and wavy underlines stay distinct in the Word
      Comments pane. Source formatting survives save and desktop Word reopen.
- [ ] **P2** Pictures, embedded objects with a picture and tables in comments show in the Comments
      pane, and the text around them can be edited; a deleted line leaves its paragraph blank, and
      paragraphs cannot be joined (`docx/comment-content.ts`, `docx/comment-paragraphs.ts`,
      `docx/comment-content.test.ts`). Editing a comment can make its text bold,
      italic, underlined or struck through, and text in links can be edited, the links staying
      (`docx/comment-format.test.ts`, `src/ui/src/comments/format-edit.test.ts`). All of
      an edited text is saved, also when a co-author's record lacks the place of its paragraphs. A
      comment with fields, tracked changes or content controls shows the same way but stays read
      only, and one with a text box shows its plain text. Still open: charts, SmartArt and shapes
      (named, not drawn), pictures and tables in the PDF balloons, authoring them, adding or changing
      a link, undoing a format button in the edit box with Ctrl+Z (press it again), and formatting
      while a new comment or reply is written (it can be edited afterwards).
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
      never fetched. Still open: these chunks on the editing surface outside the body, the headers,
      sections and comments of a chunk, other CSS, pictures a web archive names by location, and a
      comparison with Word's own placement. Art page borders are drawn as plain lines (the PDF
      export says so in its report), not with their art. Embedded fonts are used: the editor
      registers them as the document's faces, Print Layout measures with them
      (`layout/glyph-fallback.ts`) and the PDF export embeds them (`embedded-fonts.ts`).
- [x] **P2** Solid theme page backgrounds resolve their theme colour, logical mapping and
      tint/shade, taking precedence over stale cached RGB. Text edits preserve the theme reference;
      an explicit page colour replaces it. Evidence: `docx/page-background.test.ts`, the native
      Word 16 corpus in `docx/__fixtures__/word-theme-colors.json`, and six browser bindings in
      `e2e/docx/page-color.spec.ts` (2026-10-31).
- [x] **P2** Word theme tint/shade quantization matches native cached colours exactly: integer
      HLS on a 0-1530 scale with truncating divisions, fitted to the 92,160 text colours Word 16
      cached for every byte of 168 theme colours and to samples of paragraph, run and table cell
      shading, borders and underlines (`docx/word-theme-tint.test.ts`, 2026-12-06).
- [x] **P2** Theme-coloured paragraph shading and underline colours repaint with the document
      theme in the editor, Print Layout and PDF, and are saved as theme references
      (`docx/theme-colored-decorations.test.ts`, 2026-12-06).
- [x] **P2** The Theme Colors of the Font Color, Underline color, Shading and Table Shading
      pickers show the document theme and store a theme reference (`w:themeColor` or `w:themeFill`
      with the tint or shade byte Word writes, 255 x (100 - N) / 100 rounded, as 2,744 Word-saved
      documents carry them) that follows a later Design tab change (`docx/theme-picker.test.ts`,
      `e2e/docx/theme-color-picker.spec.ts`, 2026-12-06).
- [x] **P3** The Font dialog's font and underline colours, the Borders and Shading dialog's pen
      and fill, the Page Borders colour and Design > Page Color use the same Theme Colors and store
      theme references (`w:background` with `w:themeColor` and its tint or shade, ECMA-376
      17.2.1); a theme page colour and theme page borders repaint after a Design tab change in the
      editor, Print Layout and PDF (`docx/page-background.test.ts`, `dialog-color-field.test.ts`,
      `e2e/docx/theme-color-picker.spec.ts`, 2026-12-06).
- [x] **P3** After a theme change, saving rewrites the cached `w:val`, `w:color` and `w:fill` of
      every theme reference in every part, as Word 16 does (`docx/theme-cache-refresh.test.ts`,
      values from Word through `DocumentTheme.ThemeColorScheme`, 2026-12-06).
- [x] **P2** Save as PDF paints the solid page colour behind content in both the headless and
      browser exports. Evidence: `export-pdf-graphics.test.ts` and both solid-background
      documents in the Word PDF corpus.
- [x] **P2** Print Layout and PDF paint hard-edged scaled outer shadows on ordinary pictures.
      Both PDF paths match Word's page count, text lines and raster for the opaque-picture case
      `tdf133473.docx` under the corpus tolerance.
- [x] **P2** Non-solid page backgrounds (VML gradient and picture fills) were preserved but not
      painted: `w:background/v:background/v:fill` gradients, textures (tiled) and pictures
      (stretched) are now read into `pageFill` and painted over the page colour in Print Layout
      and the PDF export; a changed page colour drops the fill, as the save replaces
      `w:background`. The PDF draws a rectangular radial gradient as a circular one and says so.
      Evidence: `src/core/docx/page-fill.test.ts`,
      `src/core/docx/pdf-export/export-pdf-page-fill.test.ts`,
      `src/ui/src/docx/print-page-fill.test.ts`, `src/ui/src/docx/model-adapter.test.ts`.
- [x] **P2** Pattern page backgrounds (`v:fill type="pattern"`) were preserved but showed the page
      colour: the pattern bitmap (PNG, GIF or BMP, up to 64 pixels a side) is now read into a
      two-colour mask (`docx/page-pattern.ts`), dark pixels in the background's fill colour and
      light ones in `color2`, and repeated over each page at a CSS pixel per bitmap pixel in
      Print Layout and the PDF export (2026-12-13). Evidence: `src/core/docx/page-pattern.test.ts`,
      `src/core/docx/page-fill.test.ts`, `src/core/docx/pdf-export/export-pdf-page-fill.test.ts`,
      `src/ui/src/docx/print-page-fill.test.ts`.
- [ ] **P2** Verify gradient, texture, picture and pattern page fills against Word's own rendering
      (tile size at the picture's resolution, pattern pixel size when printed, radial gradient
      profiles, picture aspect).

### Editing and behaviour

- [x] **P2** Word's Page Setup could silently save a cleared margin as zero. The
      [custom margins workflow](https://support.microsoft.com/en-us/word/create-custom-margins)
      now distinguishes a missing measurement from an explicit zero. Invalid paper dimensions
      show the same validation notice rather than interrupting the paper preset control.
      Evidence: `e2e/docx/page-setup-values.spec.ts` on all six bindings.

- [ ] **P1** Mail merge: the headless engine (`ooxml-core/docx/mail-merge`,
      `docs/docx/dev/mail-merge.md`) reads CSV, TSV, `.xlsx` and host-supplied recipients, filters and
      sorts them, evaluates MERGEFIELD, NEXT, NEXTIF, SKIPIF, MERGEREC, MERGESEQ, ASK, FILLIN and
      IF, previews a record, checks for errors and writes one document or one per record; desktop
      Word 16 opens a merged result without repair. Fields that span paragraphs and fields in
      DrawingML text boxes merge (`mail-merge/cross-paragraph.ts`), and local CSV and TSV
      recipients are read in slices up to 100,000 records, 255 fields and 32 MiB (2026-11-27).
      Templates fill headlessly (`listMergeFields`, `mergeFields`): values in every story,
      TableStart/TableEnd regions over table rows or paragraphs, HTML values through an
      allow-list, fields kept or unlinked; results take Word's MERGEFORMAT, CHARFORMAT and
      default formatting, and Word 16 opens the output without repair (#361). HTML `rowspan` and
      `colspan` round-trip together through the DOCX writer and reader, including `rowspan="0"`
      and optional cell, row and row-group end tags (`docx/mail-merge/headless-round-trip.test.ts`).
      Regions inside regions, picture values, PNG and JPEG `data:` pictures in HTML and
      `lockResults`, which keeps results through Word's F9, are covered by
      `docx/mail-merge/headless-nested.test.ts`. IF branches containing complete tables merge as
      document blocks (#675). Open: legacy VML-only text boxes, fields whose markers begin outside a table
      and end inside it, recipient lists beyond the in-memory caps, and locale-specific number and
      date results checked against Word.
- [x] **P1** Find & Replace supports wildcards, whole words, prefix and suffix, ignore options,
      Special codes (`src/core/docx/find-pattern.ts`, `src/ui/src/docx/search-panel.ts`), and
      formatting search & replacement (`FindFormatCriteria`, `ReplaceFormatPatch` for font,
      paragraph and style, including format-only search over maximal contiguous spans;
      `docx/find-format*.ts`, `find-format.test.ts`, plus search-panel UI pickers for Format >
      Font, Paragraph and Style in `src/ui/src/docx/search-format-controls.ts`,
      `search-format-match.ts`, `search-format.test.ts`).
- [x] **P1** Bookmarks move with their text at character precision, as Word's COM automation
      shows: text typed at a bookmark's start or inside it joins it, text typed at its end does
      not, deleting all its text deletes it, a partial deletion keeps the rest, Enter splits it
      across paragraphs and joining paragraphs keeps it, undo restores it, cut text takes its
      bookmark to where it is pasted, and pasted text never copies one (`docx/text-anchors.ts`,
      `docx/bookmark-anchors.ts`, `docx/write-bookmark-anchors.ts`, `docx/ui/anchor-mapping.ts`,
      `docx/ui/cut-anchors.ts`, `src/ui/src/docx/bookmark-anchors.ts`, 2026-12-06). Bookmarks and
      comment ranges share one rule table (`docx/range-rules.ts`) and one marker writer
      (`docx/range-markers.ts`), and a bookmark and a comment on the same text each keep their own
      rules (`src/ui/src/docx/range-markers.test.ts`). Insert > Bookmark adds a bookmark around
      the selection (Word's name rules; a used name moves), deletes and goes to one, sorts by name
      or location and shows hidden bookmarks; Go To selects a bookmark's range; REF shows its exact
      text; File > Options > Advanced > Show bookmarks draws Word's grey brackets and I-beam.
      Undoing the deletion of a whole paragraph brings its bookmarks back. In a shared document (a
      step session or a Yjs room) bookmarks stay on their text when people edit one paragraph
      while apart and when either undoes typing beside another's bookmark, and a co-author's
      bookmark is saved (`docx/ui/shared-anchors.ts`, `src/ui/src/docx/bookmark-anchors.test.ts`).
- [ ] **P2** Bookmarks in headers, footers, footnotes and endnotes move with their text as body
      bookmarks do (`docx/story-bookmark-anchors.test.ts`,
      `src/ui/src/docx/story-bookmark-anchors.test.ts`); where a paragraph's anchors
      cannot be trusted its markers still move by comparing the text. Still open: text boxes, which
      always do that (a load notice says so), and Insert > Bookmark and Go To, which know the body's
      bookmarks only. Also open: a cut bookmark comes back only when the same text is pasted in this editor
      (not from another window or application), and a table-column bookmark (`w:colFirst`/`w:colLast`) keeps its markers but is not modelled as a
      column range (Go To selects from its first cell). In a shared document, undoing an edit that
      itself moved a paragraph's bookmarks restores the list they had, without a bookmark that a
      co-author has since added to that paragraph.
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
- [x] **P1** Read Mode (columns and paging), Web Layout, Outline (levels, collapse, promote and
      demote with heading styles, branch moves) and Focus, in every binding (`docx/view-modes.ts`,
      2026-11-26).
- [x] **P1** Read Mode shows a footnote or endnote in a callout from its reference (click, Enter
      or Space; Escape or Back to text returns to the reference), and Outline's promote, demote,
      Outline Level and branch moves work with Track Changes on (paragraph property changes and
      linked `w:moveFrom`/`w:moveTo` text and paragraph marks) and in collaboration
      (`view-read-notes.ts`, `view-outline-rules.ts`, `docx/ui/outline-tracked.ts`, 2026-11-27).
- [ ] **P2** Outline stays honest where it cannot follow Word: a tracked branch move is refused
      (with its reason) when the branch holds tables, pictures, fields or breaks, already carries
      tracked changes, or would leave or land without a following paragraph; in collaboration a
      level change that must define a new heading style is refused, since style catalogs are not
      shared with the room.
- [x] **P1** Index (Mark Entry, Insert and Update Index), citations and bibliography (Manage
      Sources in `b:Sources`, APA, MLA and Chicago), and Table of Authorities (2026-11-27).
- [ ] **P2** Automatic Index and TOA generation still differs from Word in section layout,
      the `\s`, `\d` and `\y` switches and tab stops. Entries and headings take the document's own
      `index 1` to `index 9`, `index heading`, `table of authorities` and `toa heading` styles when
      it has them, INDEX and TOA honour `\b` by whole paragraphs, and INDEX honours `\p`
      (`docx/references/references.test.ts`, from ECMA-376, not compared with Word). The Bibliography gallery still lacks its
      native nested content control.
- [x] **P1** Review > Compare (`docx/compare/`, `docs/docx/dev/compare.md`): body text and tables
      become tracked changes at word or character level, matching Word 16's CompareDocuments on 8
      fixture pairs. Headers and footers (by section and slot, sections paired by their breaks so
      the counts may differ), footnotes and endnotes (paired by reference, a missing note compared
      as empty), text boxes (linked chains in place; groups, WordArt and deleted drawings replaced
      whole), comments (both documents' comments kept with threads and formatting, as Word does),
      moves within paragraphs and across them where Word records them (`allTextMoves` for all),
      reformatted moves, hyperlink changes (as Word, deleted and inserted), paragraph, table
      (nested tables included, every table, row and cell property) and section formatting are
      tracked too, each with Word's per-part option (`compareHeaders`, `compareFootnotes`,
      `compareTextBoxes`, `compareComments`, `compareMoves`, `compareFormatting`). Deleted
      content keeps the parts it relates to (pictures, charts, diagrams, embedded objects, links
      in headers, notes and comments). Not representable in OOXML: the odd and even pages setting
      and link to previous (handled as Word does). The dialog compares two unencrypted DOCX files
      or the current document and a file. It previews body changes, reports omissions, and saves
      a separate comparison with a reviewer name and part settings. All six bindings reopen,
      accept and reject this copy (`e2e/docx/compare-documents.spec.ts`). Word 16.0.20625 reads
      the same deleted and inserted words and author as its own Compare and resolves the copy
      both ways (2026-12-15).
- [ ] **P1** Review > Combine merges two reviewed copies of a document: both reviewers' tracked
      changes, moves and comments stay under their own names, unmarked differences are marked
      under a chosen name, and the dialog counts the places both copies changed
      (`docx/compare/combine/combine.test.ts`, `e2e/docx/compare-documents.spec.ts`). Its placement
      is not measured against Word's Combine. Review >
      Check Accessibility lists the published Word rules' findings in the body, headers, footers,
      notes and text boxes (alt text, table header rows, control titles, table structure, contrast,
      headings) with go-to and fixes, and Alt Text describes charts and SmartArt and marks an object
      as decorative (`docx/accessibility-check.test.ts`, `src/ui/src/docx/alt-text-dialog.test.ts`,
      `e2e/docx/accessibility-pane.spec.ts`). Open: findings inside text boxes have no
      fix, text over pictures, gradients and theme-styled shapes is not checked for contrast, and
      Combine keeps the other reviewer's formatting and paragraph splits of a moved passage at the
      place it left (typed and deleted text follows it), and keeps a column only one copy has inside
      the table only for plain rectangular tables; others are shown twice
      (`docx/compare/combine/combine-moves-columns.test.ts`). Compare's character mode can split
      replacements more finely than Word. For
      `dawn` to `dusk` it shows `awn` and `usk` whereas Word 16.0.20625 marked both whole words,
      while it marked single characters in `colour`/`color`, `harbour`/`harbor` and `grey`/`gray`:
      four pairs do not settle where Word switches.
- [x] **P1** Paste Options: click the button or tap Ctrl, then K for Keep Source Formatting,
      M for Merge Formatting or T for Keep Text Only. A plain text paste selects T and disables
      K and M. Paste Special (Ctrl+Alt+V) offers HTML, Formatted Text (RTF) and unformatted text
      when supplied. All six bindings check switching, focus and undo (`e2e/docx/word-paste.spec.ts`).
      Word 16.0.20625 reads Heading 1, Normal and Heading 1 in the original, M and K copies.
- [x] **P1** Word clipboard HTML retains list levels, supported paragraph and run styles, and
      can stage new styles and note parts for an unprotected body outside collaboration. The
      editor accepts embedded picture bytes and a single clipboard bitmap for a local image
      reference. Word 16.0.20625 opened the browser's two samples with one footnote and one
      inline picture respectively (`docx/clipboard/`, `src/ui/src/docx/word-pictures.ts`).
- [ ] **P1** Paste: a whole Word field keeps its code and markers (`docx/clipboard/word-fields.ts`).
      Fields that run commands or fetch files, form fields, embedded objects, a field with another
      in its code, and a field the selection cuts still paste as their result. Merge Formatting
      follows Microsoft's published rule: emphasis on a part of the text stays and the text takes
      the direct formatting and character style before the caret; it has not been compared with
      Word's own output. Header, footer and note editors import styles and pictures; copied notes
      stay text there, as Word has no notes in those stories. Paste Special adds a copied PNG or
      SVG picture. Open: local picture references without clipboard bytes cannot be recovered, and
      the formats a browser does not expose (OLE objects, metafiles, Paste Link).
- [x] **P1** Picture formatting edits save as native DrawingML for inline and floating pictures.
      The 28 styles round-trip through DOCX with their shape guides, outline, mat, effects and
      3-D settings. Applying a style keeps the source image and crop. Word 16.0.20625 opened the
      editor's 3 by 1.5 inch sample and reported a 3 pt border, shadow, 8 pt glow, grayscale,
      brightness 0.6 and contrast 0.4. Its saved copy kept 30% transparency and the 3 pt
      `wp:effectExtent` (`docx/picture-format.test.ts`, `e2e/docx/picture-drop-wrap.spec.ts`).
- [ ] **P1** Pictures: Picture Format > Crop with Word's crop handles (drag a side or corner,
      drag the picture under the crop, Enter, Escape or a click elsewhere applies it as one undo
      step), Crop to Shape, Aspect Ratio, crop by percent and by length in Format Picture, and all
      seven Wrap Text choices (Picture Format tab and right-click menu, inline and floating
      converted both ways), plus dropping or pasting picture files at the pointer
      (`docx/picture-crop-edit.ts`, `docx/drawing-wrap.ts`, `src/ui/src/docx/picture-crop-mode.ts`,
      `e2e/docx/picture-drop-wrap.spec.ts`). Pictures draw their crop (negative crop as padding),
      `a:fillRect`, rotation, flips, border (outside the picture as Word strokes it, with the
      effect extent Word reserves on the line), outline shape, colour adjustments (grayscale,
      black and white, washout, brightness and contrast, duotone, Set Transparent Color), shadow,
      inner shadow, glow, soft edge and reflection in the editor, Print Layout and PDF export,
      checked against Word 16 PDF output (positions within 0.5 pt, borders within 0.01 pt;
      `docx/picture-look.test.ts`, `docx/pdf-export/pdf-picture-look.test.ts`); artistic effects
      use the rendering Word saves as the picture. 3-D bevels and camera rotation are drawn in the
      editor and Print Layout with PowerPoint's bevel lighting and camera code
      (`src/ui/src/docx/picture-3d.ts`); PDF export shades the bevel into the picture with the shared
      bevel profiles (`drawingml/bevel-shading.ts`) and warps a turned picture through PowerPoint's
      measured camera homography (`drawingml/camera-homography.ts`), its box within 1.5 pt of Word
      16's (`docx/pdf-export/pdf-picture-3d.ts`). Open: the bevel's lighting is approximate and a
      turned picture is not lit, crop handles on Print Layout pages (Crop opens the crop
      fields there), wrap polygon editing (Tight and Through follow the authored polygon), wrap
      and crop for header, footer, note and VML pictures (absolute VML pictures float and save
      size, position, wrap and stacking edits since #345; crop, inline conversion, rotation, flips
      and alt text are disabled for them with a reason), and the right-click menu on Print Layout
      pages.
- [x] **P2** Footnotes and endnotes convert like Word's Convert Notes (all to endnotes, all to
      footnotes, swap) and Convert to Endnote/Footnote on a note reference, swapping the note styles
      when defined (`docx/note-convert.ts`, `e2e/docx/convert-notes.spec.ts`); picture watermarks
      with scale and washout (`docx/picture-watermark.ts`, `e2e/docx/picture-watermark.spec.ts`).
- [x] **P2** Convert to Endnote/Footnote also appears on a right-click inside a note's own text,
      as in Word, and converts that note (`src/ui/src/docx/convert-notes.test.ts`).
- [ ] **P2** Note conversion leftovers: a note of the opened file moves as written, with its
      charts, shapes, text boxes, embedded objects, floating pictures and `altChunk` content
      (`docx/write-moved-notes.ts`). Notes that hold SmartArt, or such drawings added since the file
      was opened, are still left in place and reported. Draft view leaves watermarks out, as Word's
      does for its drawing layer.
- [ ] **P2** Inspect Document (File > Info > Check for Issues) inspects and undoably removes
      comments and revisions, document properties and personal information (setting and honouring
      `w:removePersonalInformation` and `w:removeDateAndTime`), custom XML data, header and footer
      content and hidden text, matching Word 16's saved output
      (`docx/remove-document-information.test.ts`, `e2e/docx/document-inspector.spec.ts`). Text
      hidden by an applied character style is removed in the body, tables, headers and footers and
      notes (Word 16.0.20625 does the same); explicit visible overrides stay. Text hidden by a
      paragraph style goes too, as in Word, and so does hidden text in text boxes and nested tables
      (what Word does there is not measured). Collapsed Headings (`w15:collapsed`, any paragraph)
      is a category of the dialog and its removal is one undoable step. Open: Invisible Content
      (objects with `hidden` on their `docPr`: the editor's picture node has no such attribute, and
      `ooxml-core/docx/ui` has no byte budget left for one) and hidden paragraph marks, which stay
      when their text goes (Word's result is not measured). Emptied
      comment parts are kept where Word deletes them, the glossary is not scrubbed,
      and the privacy flag cannot be turned off.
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
- [x] **P2** Content controls shown as tags (`w15:appearance="tags"`) draw start and end tags for
      inline, paragraph, row and cell controls in the editor, Print Layout and PDF, with the
      advances, tagged line height and outlines measured from Word 16 through COM and its PDF
      export (`docx/layout/fixtures/word-layout-reports/README.md`). The editing caret sits inside
      the control after the start tag and before the end tag and keeps that side across a remote
      collaborator's edit (#349, `e2e/docx/content-control-tag-caret.spec.ts`). Not measured:
      tags under multiple line spacing and in right-to-left paragraphs, whose Print Layout and PDF
      follow the open right-to-left reordering gap.
- [ ] **P2** With Track Changes on, an edit of a content control around a cell or a paragraph records
      its text (`src/ui/src/docx/content-control-ranges.test.ts`). Open: what the
      control stores beside its text (a check box's state, a list's or date's value) has no
      revision there, so rejecting the edit brings back the text and not that state; and a
      placeholder waits until the deleted text is accepted and the cell is edited again. A control
      around a paragraph of that cell stays with its deleted text, and empty once that is accepted.
- [ ] **P2** A table cell whose content is wrapped in tagged cell and row content controls is laid
      out narrower in Print Layout than in Word, so a long word breaks inside the cell and the end
      tags are clipped at the cell edge (`block-content-control-tags.docx` against Word's PDF).
      The layout sizes these columns (no `w:tcW`, autofit) by their text without the tags, and Word's
      column widths are not recorded in the repository: they are needed to tell whether Word counts
      the tags or keeps the `w:tblGrid` widths (3000 twips each).
- [x] **P3** Word breaks a line without the tags that follow an untagged content control and then
      draws the overfull line compressed; the layout breaks and compresses those lines by Word's
      rule (`docx/layout/tag-line-compress.ts`, `docx/pdf-export/pdf-word-advances.ts`, #415),
      measured on Word 16 sweeps (Arial 7 to 20 pt, Calibri and Times New Roman 8 to 16 pt, Courier
      New 8 to 12 pt, 1-twip steps): the overflow is the line's natural 1/600 inch width with the
      tags less the text width, so the line ends at the margin; each space first gives up exactly
      one quarter of its nominal width (pair sums `o + ' '` across 27 font/size pairs confirm
      `0.2500`, where measuring spaces alone had varied 0.20 to 0.26 because Word's #382 advance
      rule trades one row between adjacent glyphs); then every glyph loses the same whole number of
      rows, whatever its width, glyph or run, with the rows left over taken one a glyph from the
      line's end backwards (`tagCut` records the exact per-glyph cut so PDF export applies it
      through #382's advance and `TJ` rule, producing Word's one-row ripples: 81 of 81 exact `TJ`
      values on compressed Arial 11 pt). On the 104-paragraph sweep (`export-pdf-word-tags.test.ts`),
      glyphs are 0.30 pt rms (max 1.43 pt) and compressed line ends are 0.29 pt rms (max 0.90 pt)
      with the bundled open-source reference fonts (dominated by un-supplied Tahoma tag label
      widths; when Tahoma is supplied, all 16,484 glyphs drop to 0.076 pt rms and compressed line
      ends to 0.128 pt rms / 0.31 pt max).
- [x] **P2** Hyperlinks to http, https, mailto, tel and ftp targets open on Ctrl+click, as in Word;
      script and disguised schemes are refused (`docx/hyperlink.test.ts`).
- [x] **P1** AutoCorrect and AutoFormat as you type: smart quotes, automatic bulleted and numbered
      lists (`- `, `* `, `1. `, `1) `), em/en dashes, ellipsis, common symbols (`(c)`, `(r)`,
      `(tm)`, arrows), fractions (`1/2`, `1/4`, `3/4`) and common English typos, with single-step
      Undo back to the raw typed characters (`src/core/docx/autocorrect.ts`,
      `src/ui/src/docx/autocorrect-plugin.ts`; evidence: `autocorrect.test.ts`,
      `autocorrect-plugin.test.ts`). User-editable AutoCorrect dictionary UI remains open.
- [x] **P1** Footnotes and endnotes are shared note by note: two people who each add, edit or remove
      one at once both keep theirs, and a note comes back with its reference on undo, paste or a
      move. New notes in a shared document take a random id Word accepts, so two made while apart do
      not collide (about once in 32,766 pairs they do, and one is lost). Undo and redo take back and
      redo this person's notes (and, in a step session, comment changes) only; a note a co-author
      changed since stays as it is. In a step session a comment that somebody else answered stays,
      with its place in the text, when its author undoes it or deletes it before the answer arrives.
      Somebody who changes, undoes or deletes the same comment, note or header again while the first
      change is on its way keeps what they did last (`docx/ui/shared-lists.ts`), except where only
      an editor that joined or reloaded in between could put it back: that one does not know what
      was confirmed before.
      Editors of an earlier version still read the notes (`docx/ui/yjs-shared-list.ts`,
      `docx/ui/list-step.ts`, `docx/ui/collaboration-merge.ts`,
      `src/ui/src/docx/collaboration-notes.test.ts`, `collaboration-note-seeds.test.ts`, `collaboration-in-flight.test.ts`,
      `docx/ui/shared-lists.test.ts`).
- [ ] **P1** Collaboration covers the body, comments, notes, headers, footers, page setup and
      section breaks, each header, break and setting on its own (`docx/ui/yjs-shared-list.ts`,
      `docx/ui/section-part-data.ts`, `src/ui/src/docx/collaboration-sections.test.ts`). Two people
      editing one note, header or footer at once keep one version of its text, and there are no
      mentions. Of the table commands only adding a row to a table without merged cells works while
      others edit too; deleting, merging and splitting cells, columns and distributing them stay
      off, with the reason, as they could take a co-author's text away. Mail merge, themes and
      reference tables stay off too. A step session whose server or editors are of an earlier
      version can still lose a change that crosses another one: steps say what they are about only
      from this version on, and two editors of an earlier version can go on correcting each other.
      In a room, deleting a comment hides an answer written at the same time until the deletion is
      undone, and typing within half a second of a command that ends only the local history group
      (the Font dialog, for one) can join its undo step.
      Of what a co-author's editor puts in the body, a note, header, footer or page setup, only the
      value itself that a save would refuse is left out (`docx/ui/story-data.ts`,
      `src/ui/src/docx/shared-body.ts`): a tracked change with a
      bad date stays a tracked change, without the date, and the editor says so once in a session
      (`document-warning`). A picture whose image never arrives, a new header part with a name the
      writer does not take, and bad values inside a shape, text box or chart, or in the styles,
      theme, properties and mail merge of the document, can still stop the save.
- [x] **P2** Customize Ribbon shows and hides commands, moves groups up and down within a tab and
      commands within a group, keeps the layout on this device across sessions
      (`ooxml.docx.ribbonLayout`), restores Word's layout on Reset all customizations and puts the
      ribbon back on Cancel (`src/ui/src/docx/ribbon-layout.ts`; evidence: `ribbon-layout.test.ts`,
      `backstage.test.ts`, `e2e/docx/ribbon-customize.spec.ts`).
- [ ] **P3** Customize Ribbon is one shared page for Word, Excel, PowerPoint and Visio
      (`src/ui/src/ribbon/customize/`): it orders, renames and hides tabs, and exports and imports a
      layout file. In Word and Excel it also moves groups to another tab and makes tabs and groups
      that hold the ribbon's plain buttons (`e2e/docx/ribbon-customize.spec.ts`,
      `e2e/pptx/options-customize-ribbon.spec.ts`). Still open: commands that are not plain ribbon
      buttons (menus, galleries, and commands the
      ribbon does not have) cannot be added to a group, custom tabs have no KeyTip in Word, and the
      groups of PowerPoint (drawn by each binding) and Visio (drawn when their tab first opens) stay
      on their tab. The file is our own format, not Office's `.exportedUI`. In PowerPoint and Visio a
      tab whose commands the host all hides stays in the ribbon, empty, where Word and Excel hide it.
- [x] **P2** File > Options > Quick Access Toolbar saves command selection and order, visibility,
      labels and placement above or below the ribbon on this device.

### Layout and rendering

- [x] **P2** ASCII and high-ANSI font slots can select another script's theme face. Word uses
      the supplemental face for the document's `w:themeFontLang`. The source tokens survive
      editing and saving.
- [x] **P2** A table row with omitted trailing columns retains the valid vertical merges in its
      other rows. In the Indonesian floating-table corpus document this restores Word's 13-page
      count when the theme's Times New Roman is available.

- [x] **P2** Place isolated solid paragraph bottom rules on Word's PDF page grid, including
      beneath empty paragraphs. The rule in `tdf164905` matches, and Word's Calibri substitution
      for NexusSansOT makes `forum-mso-en-13192-min` pixel-exact.
- [x] **P2** Round center and right positional tab targets and their aligned text separately.
      All 12 native printer-column controls match pixel for pixel, and both tabbed header labels
      in `tdf164905` start at Word's PDF coordinates.
- [x] **P3** Compound paragraph and table borders truncate the authored width to whole twips
      before converting it to 1/600 inch steps. At `w:sz="3"` the band is 0.24 pt. Bands and
      gaps match Word 16 PDF within 0.03 pt on all four sides for 11 styles and sizes 1 to 96
      (`issue-388-compound-border-thickness.test.ts`).
- [x] **P1** Hyphenation: `autoHyphenation`, `hyphenationZone`, `consecutiveHyphenLimit`,
      `doNotHyphenateCaps`, paragraph/style `suppressAutoHyphens` and explicit soft hyphens
      (`\u00AD`) are applied by `src/core/docx/layout` using the offline English/Latin hyphenator
      (`text/hyphenation.ts`, `docx/layout/hyphenate-line.ts`; verified in
      `text/hyphenation.test.ts`, `docx/hyphenation.test.ts`, `docx/layout/hyphenation.test.ts`).
      Non-English hyphenation dictionaries remain open.
- [x] **P1** Modern justification avoids automatic hyphens when expanding spaces is sufficient.
      Use a US English dictionary and limit compression when accepting a new hyphen.
      `tdf119908_smart_hyphenation` matches Word's extracted text on all four pages.
- [ ] **P2** Match the exact glyph advances and justified spacing in `tdf119908_smart_hyphenation`.
- [x] **P2** Preserve ideographic spaces and use the fallback for localized font names saved with an
      English alias. `tdf128375` matches Word's PDF text lines, and the stacked equation in
      `tdf66401` keeps the full width of its padding spaces.
- [ ] **P2** Match the glyph advances, first-line baseline and line-grid spacing in `tdf128375`.
- [x] **P1** Body paragraph track-bottom hyphenation: `useWord2013TrackBottomHyphenation` moves
      the line (or only the word when explicitly false) to the next page or column.
      `allowHyphenationAtTrackBottom` keeps the hyphenated line in place (#519).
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
- [x] **P1** Text frames (`w:framePr`) other than drop caps are parsed with style inheritance and
      laid out at their anchored box positions (`hAnchor`/`vAnchor`, `x`/`y`, `xAlign`/`yAlign`,
      `w`/`h`/`hRule`), grouping consecutive matching paragraphs into one frame and registering
      wrap exclusions (`around`, `notBeside`, `none`) (`docx/layout/flow-text-frame.ts`,
      `docx/layout/text-frame.test.ts`).
- [x] **P2** Move an overlapping body table below a text frame. In `tdf164500_framePrBeforeTable`,
      the framed paragraphs and following tables match Word's extracted text lines.
- [x] **P2** Size grouped paragraph frames without an explicit width to the column. The framed
      shading spans both paragraphs and their trailing space with bounds matching Word's PDF in
      `tdf164500_framePrBeforeTable`.
- [ ] **P2** East Asian layout: kinsoku (per-language default sets measured from Word 16,
      `w:strictFirstAndLastChars`, `w:noLineBreaksBefore`/`After`), `w:autoSpaceDE`/`DN` (a quarter
      em) and hanging punctuation in justified paragraphs (`w:overflowPunct`) are applied
      (`text/kinsoku.ts`, `text/east-asian.ts`, `layout/text-breaks.ts`). Open: punctuation
      compression (`w:characterSpacingControl`), `w:wordWrap`, justified CJK lines spread between
      characters, the font-dependent gap after Western text, and checks on a Word with East Asian
      editing languages enabled.
- [x] **P2** Word keeps full-width spaces on the preceding line when they extend past the writing
      area. Its alignment excludes the trailing space widths. This restores Word's page count
      for the Japanese meeting notice in the browser corpus.
- [x] **P2** Body paragraphs with a `linesAndChars` document grid now apply the East Asian
      character-spacing adjustment and line pitch in Print Layout and PDF. The two lines and their
      baselines match LibreOffice on `tdf107359-char-pitch.docx` (`layout/document-grid.test.ts`).
- [x] **P2** Body paragraphs with a line-only document grid respect its pitch. The native Word
      PDF for `image-hyperlink` matches pixel for pixel at 96 DPI.
- [ ] **P2** Document grids still need exact horizontal distribution in `snapToChars` mode and
      table-cell compatibility settings.
- [x] **P1** Thai, Lao, Khmer and Myanmar text breaks between grapheme clusters as Word 16 does
      (never inside a cluster; U+200B always breaks) (`text/complex-breaks.ts`). Measured on an
      install without a Thai editing language; dictionary word breaking is not modelled.
- [x] **P1** Fields LISTNUM, AUTONUM, AUTONUMLGL, AUTONUMOUT, DOCPROPERTY and SYMBOL are computed in
      layout, by Update Fields and on save, matching Word 16's output
      (`docx/__fixtures__/computed-fields`).
- [ ] **P2** Computed-field leftovers: built-in DOCPROPERTY dates without `\@` and statistics keep
      their saved result. Updating a custom date without a picture writes the local date as
      `yyyy-MM-dd`; it keeps the saved result until Update Field (Word 16,
      `docx/doc-property-field.test.ts`). A numeric DOCPROPERTY's `\#` picture is drawn when an update formats number
      pictures (`docx/doc-property-number-picture.test.ts`); AUTONUM, AUTONUMLGL and AUTONUMOUT count the main document only and
      show Word's bold "Main Document Only." in headers, footers, footnotes and text boxes in Print
      Layout and PDF (`docx/layout/story-auto-number-fields.test.ts`, Word 16.0.20625); LISTNUM
      counts a page's header and footer together, all text boxes of a story together (`3)F-a`,
      `2)B2-a`) and the footnotes as one story, as Word does; the endnotes are not computed; LISTNUM resolves
      only NumberDefault, OutlineDefault and LegalDefault by name (a list template's own name keeps
      the saved result); DOCPROPERTY shows the current value
      where Word keeps the stale result until F9.
- [x] **P2** English Word formula fields support the `\* DollarText` field switch.
      Update Fields spells out the whole part, rounds the cents without carrying them, and
      shows an out-of-range error in bold. Non-English field results are preserved
      (`docx/computed-fields-extra.test.ts`, measured in Word 16).
- [x] **P2** SYMBOL `\h` keeps the surrounding
      Print Layout line spacing without changing glyph size or width (`docx/layout/line-height-effects.test.ts`).
- [ ] **P1** Right-to-left text: paragraph direction is applied and runs are reordered by the
      bidirectional algorithm in Print Layout and the PDF export, `w:dir` and `w:bdo` embeddings
      and overrides included (`text/bidi-runs.ts`, `text/bidi.ts`,
      `docx/layout/bidi-run-order.test.ts`). The weak-type and neutral rules are those of
      Unicode, resolved over the whole paragraph; a word with text of both directions is split
      where its direction changes, for Print Layout, PDF, caret, selection and hit test alike, and
      the text between two tabs is ordered on its own (`docx/layout/bidi-order.ts`,
      `text/bidi-levels.test.ts`). Still open: a line that a picture splits, and a
      right-to-left tabbed line whose indents differ or that is justified, keep reading order; the
      result is not compared with Word; the PDF holds right-to-left text in the order it is drawn,
      without `ActualText`, so copying it in reading order depends on the PDF reader and is unproven; and the Word UI has no right-to-left locale or mirrored
      chrome.
- [x] **P1** Tight and Through follow the saved polygon on each line. Square, Tight and Through
      honour left-only and right-only text even on the narrower side. When the chosen side is
      blocked, layout retries below the picture or farther down its contour. See
      `src/core/docx/layout/word-corpus-rules.test.ts` and `tight-contour-steps.test.ts`.
- [ ] **P2** Multiple pictures with both-sides wrapping on the same line still use the larger
      side of each picture. A single picture can split a line into two spans (`layout/wrap.ts`).
- [x] **P1** Table AutoFit honors explicit twip widths on `gridBefore` and `gridAfter` gaps
      beside ordinary cells. A negative left indent gives an automatic table extra room
      in mode 15. Word 16.0.20625 saved grids, including repeated and multi-column gaps,
      are checked before and after save in `src/core/docx/layout/table-autofit-gaps.test.ts`.
- [ ] **P1** Table AutoFit (`layout/table-autofit.ts`) sizes columns from content, preferred cell
      and table widths and merged cells, matching Word 16's saved grids in
      `__fixtures__/table-autofit`; default cell margins resolve through the table, its style chain
      and the default table style. AutoFit preserves fixed `noWrap` cell widths when a table
      grows past its preferred width (#654). Layout is approximate when a fixed `noWrap` cell is
      wider than the available text area. Remaining gaps include percentage and implicit
      `wBefore`/`wAfter` widths, cell spacing and conflicting preferred widths on merged cells.
- [x] **P2** Missing cell margins on a resolved table style default to zero. Word probes cover
      named and default styles, absent and unresolved styles, and fixed and AutoFit tables.
- [x] **P2** In Print Layout and PDF export, contextual spacing compares the last paragraph
      of a table cell with the end marker's default paragraph style. Word's row baselines
      match in `table-style-contextual-spacing-rows.docx`.
- [x] **P2** Print Layout and PDF rotate direct paragraphs in ordinary `btLr` and `tbRl` cells
      against the cell height in each table fragment. Word's page count and extracted text
      match in `tdf127118.docx`, including the merged cell across the page boundary.
- [ ] **P2** Rotated cells with nested tables, floats, or notes and upright East Asian cell
      writing directions need Print Layout and PDF coverage. The table border raster in
      `tdf127118.docx` still differs from Word.
- [x] **P2** Size fully merged table rows with hidden cell marks from the default paragraph's
      line height and spacing. Word comparisons cover exact row heights and the Ukrainian
      table in `8d29e52475c9`.
- [x] **P2** Word drops automatic paragraph spacing at the outer edges of a table cell.
- [x] **P2** In AutoFit tables with an absolute preferred width and rows that omit trailing
      columns, consistent merged-cell widths can determine otherwise unsized grid columns.
- [x] **P1** Edit horizontal and vertical merges in Print Layout. Clicking blank space in a
      continuation targets its merged cell, even after the original page unloads. Up and Down
      cross the merge. Repeated headings and text carried to another page edit the source.
      Chromium tests cover undo, redo and save/reopen with the merged grid and continuation
      formatting intact (`e2e/docx/print-table-editing.spec.ts`).
- [x] **P1** Floating objects anchored in table cells are laid out in their cells on Print Layout
      pages as Word 16 does: from compatibility mode 15 always (`layoutInCell` is ignored), before
      it only with `layoutInCell="1"` (`"0"` places the object on the page). The cell gives every
      horizontal and vertical frame, the cell's text wraps around a wrapping object and its row
      grows to hold it; floating charts are positioned, wrapped and painted like inline charts, in
      the body and in cells; `character` and `line` frames are measured from the anchor
      (`docx/__fixtures__/cell-floats`, `layout/cell-floats.ts`). Not modelled: before mode 15 an
      object placed on the page does not push its table down, and such tables are not outdented
      by their cell margin as Word 2010 draws them.
- [x] **P2** Cell-relative drawings measure vertical offsets from the padded top. Word allows
      unwrapped drawings to extend above it, as in `tdf160077_layoutInCellB.docx`, and keeps
      drawings that wrap text at or below it.
- [x] **P2** Adjacent paragraph spacing still collapses in cells with floating drawings. Exact-height
      rows include the largest bottom cell padding. Both rules restore PDF text order in
      `tdf160077_layoutInCellB.docx`.
- [ ] **P2** An exact-height row can centre its text higher in Word when the text and bottom
      padding fit the authored height but the combined top and bottom padding do not.
- [x] **P2** Floating drawings resolve `wp14:sizeRelH` and `wp14:sizeRelV` independently from the
      page or margins before placement and painting. Word exports of `groupshape-relsize.docx`
      and its width-only and height-only variants verify the resulting group geometry.
- [x] **P2** Read fractional page settings as whole twips in the document model and section layout.
- [x] **P2** Use Word's default paragraph spacing when document defaults omit `w:pPrDefault`.
      An empty `w:pPrDefault` keeps single spacing with no paragraph gap.
- [ ] **P2** Match Word's text flow in the corpus documents with fractional page settings.
- [x] **P2** An empty next-page section marker takes over the preceding terminal manual page
      break, as in `tdf121666_lostPage.docx`.
- [x] **P2** An inserted blank page before an odd- or even-page section break uses the sheet
      dimensions of the following section. Page 4 of `tdf136952_pgBreak3.docx` matches Word.
- [x] **P2** The section's document line grid controls body line spacing and can include table
      cells. Word PDF probes cover paragraph opt-outs and exact, minimum and multiple line
      spacing. Layout also honors inherited opt-outs.
- [ ] **P2** The document grid's character pitch is preserved. Character snapping, grid effects on
      headers and footers, and exact pagination in Japanese documents still need verification.
- [x] **P2** Subscripts and superscripts use 65 percent of the source font size rounded to the
      nearest half-point. Word PDF exports verify this across sizes, five fonts and three
      compatibility modes.
- [ ] **P2** Subscript and superscript baseline offsets vary by font and size. The offsets in
      `tdf121804.docx` still differ from Word.
- [x] **P2** Body layout omits HTML automatic spacing before its first paragraph and between
      consecutive items in the same list. The Word corpus includes one- and five-page examples
      where keeping those spaces added an extra page.
- [ ] **P2** Multiple line spacing around inline pictures. Word 2013+ adds leading from the
      picture's run font on a line that contains only the picture. Mixed text and picture lines
      and the paragraph-mark metrics used by older modes still need layout coverage.
- [x] **P2** Standalone inline text boxes take extra line spacing from the run font. Print Layout
      includes the shape's vertical effect bounds in the line box without resizing the shape.
      Word PDF probes cover both bounds, signed bottom extents and compatibility modes 12 to 15.
- [x] **P2** Export places flat inline text boxes on Word's PDF page grid. The frame and text in
      `tdf109077.docx` match Word pixel for pixel with Times New Roman.
- [x] **P2** Print Layout and PDF hide cached `SET` field results and keep the field in the
      source, as in `105975.docx`.
- [x] **P2** DrawingML outlines inherit the width, paint, dash, cap and join of their theme line
      style where the shape supplies no override. Word's RGB blending and shape color precision
      give `tdf96674.docx` the same PDF raster.
- [x] **P2** PDF uses Word's whole-twip positions and extents for plain floating rectangles and
      horizontal or vertical lines, including `tdf137025.docx` and `tdf113946.docx`.
- [x] **P2** PDF keeps an Arial space at the tab after a numbered label or a plain-text bullet when
      it can preserve the label and the following text. This matches Word's extracted heading in
      `n758883.docx` and the Courier New bullet lists in the public corpus.
- [x] **P2** PDF writes the tab after any left-to-right list label, symbol bullets included, as an
      Arial space in the label's size and style, whatever face draws the label, as Word's PDFs of
      the public corpus do (Calibri, Symbol, Wingdings and Courier New labels).
- [x] **P2** Unwrapped VML text boxes size their width to the text and insets while keeping the
      authored height, as in `n758883.docx`.
- [x] **P2** Print Layout and PDF paint the standard automatic-color 3-D page border with Word's three gray
      bands and joins, as in `n758883.docx`.
- [x] **P2** Line numbers restart on each page by default. In PDF, their baseline follows the
      numbered text line and the number is right-aligned on Word's device grid, as in
      `tdf121664.docx`.
- [x] **P2** PDF text returns to the device advance at a baseline change within a line, as in
      `n782061.docx`. Consecutive preserved spaces at a run boundary keep the glyphs on the same
      device grid, as in `n789482.docx`. Copying a run with a standard-font replacement glyph
      returns the original Unicode at that glyph position.
- [x] **P1** Linked text boxes (`wps:txbx/@id` and `wps:linkedTxbx`) flow on Print Layout pages:
      text one box cannot fit continues in the next box of the chain, in `seq` order, reflowed at
      that box's width; the last box keeps the rest clipped, as Word 16 draws it. Saved byte for byte
      (`docx/layout/text-box-layout.test.ts`).
- [x] **P2** A wrapping floating object positioned from its paragraph or line moves its paragraph
      to the next page when it would cross the bottom margin in compatibility mode 15, and only
      when it would pass the paper edge in earlier modes; a `wrapNone` object (in front of or
      behind the text) stays with its anchor and may overlap the margin and the paper edge, as
      measured in Word 16 (#354, `layout/floats.ts` `floatExceedsBottomLimit`,
      `layout/floats.test.ts`, `e2e/docx/print-cell-floats.spec.ts`).
- [x] **P2** A wrapping picture anchored after a paragraph's final explicit page break
      follows the break onto the next page when the body continues. The Word PDF corpus case
      `tdf153613_anchoredAfterPgBreak3.docx` verifies the picture's page and the following text wrap.
- [x] **P2** A column-relative wrapping picture anchored in a body paragraph and wider than the
      page starts at the left paper edge when its computed position is inset, as Word's PDF shows in
      `tdf153613_anchoredAfterPgBreak3.docx`.
- [x] **P2** A table whose keep-with-next rows cannot fit together on a fresh page can start below
      its heading and continue on later pages, as Word does in `tdf152298.docx` and `tdf170630.docx`.
- [x] **P2** Repeating headers stay with the first fragment of a splittable body row when both can
      start on the same page, as Word does in `tdf170381-split-float-table-in-normal-table.docx`.
- [x] **P2** Table style precedence follows Word 16's PDFs of the `__fixtures__/table-word-layout`
      fixtures: horizontal bands, vertical bands, last and first column, last and first row, then
      the corner cells (each only when both of its edges are on); bands in groups of
      `tblStyleRowBandSize`/`tblStyleColBandSize` and none without a size; a `wholeTable` block is
      ignored; the style's own cell shading, conditional `vAlign` and `tcMar`, and its `tblInd`
      and `jc`; a conditional cell border over the table's own border; shared-edge conflicts by
      weight, then line style, then darker colour; `overrideTableStyleFontSizeAndJustification`
      on when absent in compatibility mode 15, its font-size rule for a 12 pt Normal style only.
- [x] **P2** Row pagination: a page whose unsplittable row fits only without the repeated header
      rows leaves them off, an exact-height row taller than the page is never split, and
      `doNotBreakWrappedTables` is ignored in compatibility mode 15 (`table-word-pagination.test.ts`).
- [x] **P2** Table fragmentation matches Word 16: a vertically merged cell's text that crosses a
      page break continues in the merge's next row there and grows the last spanned row, with the
      merged cell's borders closed and reopened; an AutoFit table whose longest words do not fit
      the text column breaks them, unless its own width reaches the column; mode-14
      `doNotBreakWrappedTables` keeps a floating table whole at the paper edge; fixed tables use
      the grid Word rebuilds from `tcW`; row text sits below the row's thickest top border; and
      vertical borders are centred as Word draws them in PDF export (`table-merge-pagination`,
      `table-word-autofit`, `table-word-keep-whole`, `table-border-insets` tests).
- [x] **P2** Fixed tables whose `tcW` is a percentage size their columns as Word does
      (`table-word-layout` w03, w10-w29, `fixed-grid-percent.ts`), and Print Layout pages draw
      vertical cell borders centred on the gridline like the PDF export.
- [x] **P2** Header text stays in front of a behind-text picture with tight wrap. The picture can
      still displace body text where it overlaps the body.
- [x] **P2** Text skips the gap between adjacent floating tables when it is narrower than the minimum
      wrapping width.
- [x] **P2** In single-column flow, a paragraph-anchored floating table that disallows overlap can
      split across pages. Word's exports place the next table beside the first one's final fragment
      when there is room, and underneath when their horizontal spans intersect.
- [ ] **P2** A picture that wraps into a floating table's track can change the height and position
      of its continuations, as in `floattable-footer-object.docx`.
- [x] **P2** A negative-offset floating table follows an anchor that an earlier floating table has moved.
      Its pinned position still holds when its own wrapping moves the anchor. When it moves to the next
      page, the vertical offset can reach above the text margin, as Word's PDF shows.
- [ ] **P2** Before mode 15 Word keeps a square-wrapped paragraph-relative object that passes the
      paper edge by up to about 24 pt on its page, rewrapping the anchor's text; the engine moves
      it to the next page as soon as it passes the edge (#354).
- [ ] **P2** A square-wrapped object positioned from its line is placed from the anchor's line
      after the text wraps around it, so a long anchor paragraph places it lower than Word, which
      uses the line before wrapping, and can move it to the next page early (#354).
- [x] **P2** `w:compat/w:doNotExpandShiftReturn` leaves a justified line that ends in a
      text-wrapping break (`w:br`) at its natural width, as the last line is, except in
      `jc="distribute"` paragraphs, which still expand it; a line ending in a page or column break
      is never expanded, with or without the setting, as measured in Word 16 (#358,
      `layout/paragraph-layout.test.ts`, `layout/word-layout-reports.test.ts`).
- [x] **P1** Text boxes are drawn on pages: a shape holding a `wps:txbx` (a `rect` text box, a line
      or connector) and a text box written with `txBox="1"` are drawn with their frame and their
      paragraphs, floating or inline, in the body and in headers and footers, and `txBox="1"`
      boxes keep their Text Box editing (#304, `docx/text-box-content.test.ts`,
      `docx/text-box-frame.test.ts`, `src/ui/src/docx/story-drawings.test.ts`).
- [x] **P2** Shape text takes the colour of its `wps:style` font reference (`a:fontRef`, resolved
      through the theme) where its runs set none, in SVG text and over text box paragraphs alike;
      without one, white on dark fills and black on light ones (`docx/text-box-frame.test.ts`).
- [x] **P2** Text box paragraphs on Print Layout pages are laid out by the page engine
      (`layout/text-box-layout.ts`), in the body and in headers and footers: lines break by the
      body's paragraph flow inside the preset's text rectangle less the `wps:bodyPr` insets and half
      the outline (measured against Word 16's PDF), overflow is clipped at that rectangle,
      `vert`/`vert270` turn the text, `spAutoFit` sizes the shape to its text and `wrap="none"` to its
      longest line for display (the saved extent is unchanged), `normAutofit` is drawn as no autofit
      and `numCol` in one column, both as Word draws them (`docx/layout/text-box-layout.test.ts`,
      `src/ui/src/docx/print-text-box.test.ts`).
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
- [x] **P1** Charts in a document are drawn by the shared chart painter in the editor, Print Layout
      and the PDF export, inline and floating, and edited as Excel and PowerPoint edit them: Chart
      Design (Add Chart Element, Quick Layout, Change Colors, Chart Styles, Switch Row/Column,
      Select and Edit Data, Change Chart Type) and the Format pane, each one undo step. A Change
      Colors pick is saved to the chart's colour style part. The load note names only drawings
      nothing draws (`docx/placeholder-drawing.test.ts`, `docx/chart-save.test.ts`, `docx/chart-design.test.ts`,
      `src/ui/src/docx/chart-design-galleries.test.ts`).
- [x] **P2** SmartArt is drawn in Print Layout and the PDF export from its saved drawing (without
      one, in the editor, from the approximate layout of its nodes) as shapes with real, selectable
      text (`docx/diagram-shapes.test.ts`).
- [ ] **P2** Drawings still shown as a labelled placeholder: a chart whose part is missing or has no
      chart group and unknown graphics. In Print Layout and the PDF export SmartArt gradient fills
      take their first colour, 3-D is drawn flat and picture fills are left out; a headless export
      draws SmartArt without a saved layout as its frame (`docx/placeholder-drawing.ts`,
      `docx/diagram-paint.ts`).
- [x] **P2** Standard area charts use Word's automatic nonzero value-axis bounds when all the data
      values sit in the farthest sixth of the range from zero. Word exports of `tdf130380.docx` and
      variants verify the threshold and the positive and negative bounds.
- [x] **P2** Draft view's header, footer and note previews leave floating (`wp:anchor`) drawings
      out, as Word's Draft view does, and show inline pictures from the body's media cache
      (SVG originals and cropped or recoloured fills included) (`src/ui/src/docx/story-drawings.test.ts`).
- [x] **P1** Print Layout reserves space for tall headers and footers based on their in-flow
      content (#313). Paragraphs that move onto a page reflow around that page's floating drawings,
      including drawings anchored below them (#312). Print Layout and PDF export use the same
      story geometry for default and first-page footers, paragraph borders and indents, tab
      stops and pictures anchored inside table cells (#331, #332, #333, #342).
- [x] **P1** Single-spaced lines use the selected font's natural line height. The 300-line Word
      references agree on the first-page break and page count (#330).
- [x] **P2** All 44 page starts in the anonymized contract from #330 match between Print Layout in
      Edge on Windows and Word 16 COM, including the leading blanks and the split table row.
- [x] **P2** Word 16 COM and Windows Print Layout agree on the page and visible source position
      of all 2,238 body and table lines of the anonymized #330 contract, and on all 600 lines of
      its two single-spacing controls. Regressions cover Word's breaks at dashes, authored
      indentation, overlong words across formatting runs and modern justification.
- [x] **P2** Contextual spacing drops only the flagged paragraph's own space beside a paragraph of
      the same style, in Print Layout and the editing view, and multiple line spacing puts its extra
      space below the text, which may pass the bottom margin on a page's last line. Checked against
      Word 16 COM and PDF baselines with the #359 and #360 fixtures in
      `src/core/docx/layout/fixtures/word-layout-reports/`.
- [ ] **P2** The editing view's CSS line height splits the extra space of multiple line spacing above
      and below the text, where Word puts it below. Print Layout follows Word: exact spacing puts the
      baseline 80% down the line and spacing below single shrinks the ascent and descent in
      proportion (`docx/layout/line-metrics.ts`).
- [x] **P2** Print Layout distinguishes visible literal U+00AD from discretionary
      `w:softHyphen` and preserves both encodings when saving edits. Explicit kerning survives a
      color change within a word or beside a space. Word 16 COM matched all 1,419 line starts in
      the wrapping probes, including legacy left alignment and modern justification.
- [ ] **P2** Word's justification near a line's fitting threshold is still approximated. Font
      substitutions can also shift line breaks.
- [x] **P2** Before mode 15, a document that compresses punctuation
      (`w:characterSpacingControl`) and takes its default East Asian font from the theme
      (`w:eastAsiaTheme` `minorEastAsia` or `majorEastAsia` in `w:rPrDefault`) squeezes the spaces
      of a line of any alignment to keep its last word, each space down to half its font's average
      character width (`OS/2` `xAvgCharWidth`), and the kept line ends at the margin (#751).
      Measured with Word 16 COM in modes 11, 12, 14 and with no mode: sweeps of the right indent by
      1 twip put the limit within a twip of the rule for Times New Roman (regular and bold), Arial,
      Arial Narrow, Georgia, Segoe UI, Verdana, Tahoma, Courier New, Calibri and Cambria
      (`docx/layout/issue-751-legacy-space-squeeze.test.ts`).
- [ ] **P2** The legacy punctuation-compression squeeze (#751) is unmeasured for a word after a
      hyphen or dash, together with automatic hyphenation and on lines mixing fonts (each space
      counts its own font's half average). Without a font file, the export knows the average only
      of Times New Roman, Arial, Courier New, Calibri and Cambria, so other fonts keep their spaces
      whole. The squeezed spaces are shrunk equally, not on Word's PDF device grid.
- [x] **P2** Tab leaders in a text box with turned text (`w:bodyPr/@vert`): the dots sit on the
      page's grid along the line (cells of the dot advance from the page's top, or from the line's
      end when the text runs up), not on the box's own grid; measured on Word 16 PDFs of `vert`
      and `vert270` boxes at three offsets each, the export matches in 7 of 8 boxes (within 0.3 pt, the
      eighth has one dot less) and Print Layout uses the same rule (`leaderOriginPx`). A text box
      turned by its shape's own rotation (`a:xfrm/@rot`) keeps the leader grid of the unturned box:
      Word's dots at 90 and 180 degrees sit at the same distance along the line as at 0 (57 dots,
      40.32 pt from the line's start, within 0.03 pt), so the box and its text turn as one
      (see the next item, #441).
- [x] **P2** A text box turned by its shape's own rotation (`a:xfrm/@rot`) turns its text with it in
      the Word PDF export and in Print Layout: the box and its lines are turned together about the
      box's centre. Measured on Word 16 PDFs of a 3200400 x 1200000 EMU box with two lines, anchored
      top-left and bottom-right, at 30, 45, 90, 180 and 270 degrees: the origin of each line's first
      word is the unturned origin turned about the centre, within 0.6 pt at every angle, and the
      raster ink of the lines matches Word's within 0.5 pt (Word's PDF writes real text at 90, 180
      and 270 degrees and glyph outlines at other angles; the export writes real, extractable text
      at every angle, which looks the same and keeps the text selectable and searchable). Print
      Layout turns the lines with a CSS rotation about the shape's centre. Open: a rotation
      together with a flip, or with vertical text (`w:bodyPr/@vert`), was not measured (the two
      are turned as one rigid motion), and the rectangles of links and tags inside a turned box
      were not checked.
- [x] **P2** Tabs on justified lines: Word 16 matches the layout for a justified line whose last
      tab is a right stop (two stops, 51 lines) and for centre and decimal tabs whose text fits;
      text after a centre or decimal tab that would pass the right margin is moved left to end at
      it, spaces unchanged, left-aligned and justified alike (`placeTab`, #442). When that text
      cannot fit even moved, Word fills the line from the tab word by word: the tab takes no width
      while the words fit, the next word wraps, and the words on the line end at the margin (a
      justified line stretches only the spaces after the tab); the layout does the same, and four
      Word sweeps (decimal justified and left, a wider decimal stop, centre; 218 lines) now break
      as Word does with words within 0.45 pt.
- [x] **P2** Small caps with horizontal scaling (`w:smallCaps` with `w:w` 50, 100, 150 and 200,
      Arial 11 pt) lays out and exports as Word 16 does: 1, 2, 3 and 4 lines, last words within
      0.8 pt, in the layout, the PDF export, Print Layout (one `scaleX` on the run, pieces at the
      small-caps size) and the editing view's scaled segments (#450).
- [x] **P2** Overlong words in Print Layout break at grapheme boundaries (#316). Nearly fitting
      final lines in justified text boxes have a one-pixel fit tolerance (#314).
- [x] **P1** Auto-fit tables stay inside the text column when a cell holds an unbreakable token
      or many columns need more than their share; the token breaks inside its cell (#320). Header
      and footer tables draw their borders (#321), and Draft view keeps table widths inside the
      paper (#322). Checked against Word 16 with `src/core/docx/layout/fixtures/table-reports/`,
      where a "keep row together" row taller than a page is clipped on one page, as Word does (#323).
      A repeating header row that moves to the next page is drawn there once (#324).
- [x] **P1** Save as PDF (File > Export > Create a PDF, `exportPdf()`, `exportDocxPdf`) writes real
      text, vector borders, shading and rules, and pictures at their own resolution on the Print
      Layout pages, with headers, footers, page fields and footnotes, a page range, document
      properties and a report, without a print dialog (`src/core/docx/pdf-export/`, #318).
- [x] **P1** Save as PDF keeps hyperlinks, links to bookmarks, `\h` cross-references and table of
      contents entries clickable, writes headings or Word bookmarks as the PDF's bookmarks, tags
      the PDF for accessibility (headings, paragraphs, tables, figures with alt text, links;
      headers and footers as artifacts), writes PDF/A-2b metadata and an sRGB output intent, and
      with markup shows tracked changes in author colours with change bars and comments as notes
      (`src/core/docx/pdf-export/pdf-hooks.ts`, `src/core/pdf/write/pdf-structure.ts`, #318).
- [x] **P1** Save as PDF runs on a server: `ooxml-core/docx/pdf-export` loads no editor module and
      needs no canvas; with the document's fonts it measures text from the font files (advance
      widths, kerning where Word kerns, Word's line heights), substitutes a missing font through the
      host's mapping or the substitution table and reports a font it had to estimate. On a Word 16
      reference set (letter, three-page table with a repeated header row, header and footer with
      page numbers, footnotes, a landscape section) the page counts and every line break match
      Word's Save as PDF; layouts outside that set are not claimed (#362).
- [x] **P2** Headless PDF export without font files uses known Office glyph advances for line
      breaking. The Arial wide-glyph and Times New Roman hyphen controls cover this fallback.
- [x] **P1** Mail merge saves repeated rows with proofing flags and preserves line breaks inside kept
      nested fields. Paragraph regions join the end of one record to the start of the next.
      Repeated block controls without inner controls read their own record values and get unique tags
      (#451, #452, #453, #455).
- [x] **P2** Word PDF export uses supplied alternate fonts, chooses emoji or text fallback by
      presentation, measures the fallback's own glyphs, and embeds TrueType hinting tables.
      It lays out forced complex-script runs, paints continuous highlight and shading, and reads
      underline metrics from the font (#454, #457, #458, #459, #460, #461, #467, #468).
- [x] **P2** Word PDF export measures paragraph anchors from before their leading space. Table row
      property exceptions control fixed and AutoFit widths, table borders share column grid
      lines, and row continuations retain minimum
      heights and paragraph spacing (#456, #462, #465, #466, #469, #470, #472).
- [x] **P2** DrawingML anchor layout truncates authored offsets to whole twips on both axes.
      Saving preserves the original EMU values. Word probes cover page and text anchors.
- [x] **P2** Word PDF export snaps solid border strokes and mixed line-spacing baselines to the
      device grid, draws and sizes run borders, sizes scripts at the nominal font size, wraps
      after a space inside a tagged control, and keeps list numbering after deleted tables
      (#463, #464, #471, #473, #474, #475). Baseline comparisons allow for printer-specific
      placement on the grid.
- [x] **P2** Word PDF export counts end tags when a closing control has end properties that change
      inherited formatting. A single text piece with uniform device advance corrections uses PDF
      character spacing for those corrections (#476, #477).
- [x] **P2** Word PDF export measures and draws explicitly enabled standard Latin ligatures from
      supplied fonts. The PDF maps each ligature back to its source text.
- [x] **P2** Word PDF export measures and draws proportional, tabular, lining and oldstyle figures
      from supplied TrueType fonts when OpenType features are enabled. Figure settings inherit from
      styles and the PDF preserves the original digits as text (#777).
- [x] **P2** Word and PowerPoint PDF export draw EMF pictures containing multi-megabyte bitmaps.
      EMF inputs are bounded at 16 MiB, with the existing replay limits on records, canvas size and
      time (#776).
- [x] **P2** Word PDF carries the spaces for paragraph ends and manual line breaks, with the
      mark's font and size. RTL marks use the complex-script size and the printer position measured
      in Word's RTL controls. The spaces preserve adjacent table text when it is extracted.
- [x] **P2** Word PDF text uses the scaled printer-grid target at the end of complete glyph
      chunks and projects formatting-session starts from absolute printer columns. The Word
      probes also verify that a drift of exactly three thousandths of an em carries forward.
- [x] **P2** Print Layout keeps small-cap pieces on the baseline, uses registered bold faces with
      synthetic italic when needed, and shows tracked text and change bars in All Markup.
      No Markup joins deleted paragraph marks and lays out the surviving numbering.
      Joined paragraphs are view-only in this mode because their offsets span multiple source
      paragraphs (#478, #479, #480, #481).
- [x] **P2** Save as PDF matches Word's glyph positions to the pixel (#382). Text is drawn at Word's
      size rounded to 1/600 inch (ties up, 11 pt at 11.04) on the line layout and advances of the
      nominal size, the page box is rounded the same way (A4 595.32 x 841.92), a font's leading (the
      `hhea` gap its Windows metrics leave out) goes above the ascent, as in Word, and baselines
      follow Word's line rule (`wordBaselinePx`: without space after, `row(top) + row((floor(H) +
      A - D) / 2)` when `frac(H) < 0.5` and `row(top + H) - row(D)` otherwise; with paragraph space
      after `S` on the final line, `row(top) + max(row(A), row(H + S) - round(S) - row(D))` when
      `round(S) > 0` or `frac(H + S) < 0.5`, else `row(top + H + S) - row(D)`, matching 642 of 648
      swept space-after lines and 534 of 534 lines across all four Word reference documents). Word's
      PDF writer places device row/column `r` of an axis `N`
      box rows long at `floor(5 r N / (N - d) + 0.531)` 1/3000 inch units (`wordPdfPageBaselinePx`,
      `wordPdfLineXPx`, with `d = 0.9455` rows = 4 HIMETRIC for Microsoft Print to PDF). Per-glyph
      advances (`pdf-word-advances.ts`) follow Word's 1,024-row chunking and right-edge 2-row rule:
      each glyph starts at `round(w * ppem)`, complete chunks snap their last glyph to
      `round(chunkNominal)`, interior glyphs adjust by ±1 row whenever the next glyph's right edge
      differs by at least 2 rows from `floor(nomNextRight * (1 + 1/12800) + 0.5)` (99.1% exact steps
      across 288 repeated-glyph Word 16 runs), and `wordPdfTjOffsets` writes `TJ = trunc(accEm +
      0.5)` once `|acc| >= 0.25` rows and `accEm >= 3 || accEm < -3` (`|TJ| >= 2`), resetting
      `acc = 0` (93.7% to 95.6% exact `TJ`s across `font-sizes.pdf`, `glyph-positions.pdf` and
      `line-pitch.pdf`). In `export-pdf-word-glyphs.test.ts`: baselines are 100% exact on every
      Print to PDF reference (0.0030 pt rms, max 0.004 pt on all 387 lines of
      `font-sizes-print-to-pdf` and all 66 lines of `glyph-positions-print-to-pdf`, and
      0.0029/0.0028 pt rms on `line-pitch` and `line-pitch-letter`; 100% pitch on the attached PDFs
      too, 0.0135/0.0133 pt rms); glyph x positions are 0.035 pt rms on `font-sizes` (was 0.075, max
      0.236 pt), 0.073 pt rms on `glyph-positions` (was 0.166, max 0.372 pt), 0.018 pt rms on
      `line-pitch` (was 0.077, max 0.108 pt) and 0.010 pt rms on `line-pitch-letter` (was 0.069,
      max 0.103 pt). Honest boundaries: ~2% of glyphs whose GDI hinted width at `ppem` differs by
      ±1 row from unhinted `round(w * ppem)` (not modelled, per no-reverse-engineering policy), and
      printer-specific `d` outside Microsoft Print to PDF.
- [ ] **P2** Match Word's PDF coordinate scaling on wide pages saved without explicit landscape
      orientation. Native A5 and A6 controls use a different scale from the same page sizes with
      the landscape flag. Small glyph position differences remain in `tdf106174`.
- [x] **P1** Save as PDF writes charts and drawing shapes as vector paths with real text (through
      the shared SVG to PDF converter), text boxes with the lines the page engine laid out,
      watermarks (text turned and half transparent, pictures washed out), page borders and line
      numbers where Word's PDF puts them, and floating objects in headers, footers and table cells
      (#318). Pictures in DrawingML and VML text boxes load from their story's package parts,
      including grouped and header text boxes (#625). EMF previews can rasterize at their drawn
      size when vector export cannot represent their clips (#626).
- [x] **P2** PDF pictures that move with a footer paragraph use Word's PDF page origin.
      `footer-nowrap-object.docx` has an identical raster with the reference's Liberation Serif.
- [x] **P2** Save as PDF draws unrotated closed paths in floating shape groups in page coordinates.
      `wpg-only.docx` matches Word's raster, including separate fills and outlines.
- [x] **P2** Save as PDF writes a space for an empty table-cell paragraph. This preserves Word's
      extracted text order when the blank paragraph separates text in adjacent cells.
- [x] **P2** An empty cell-ending paragraph immediately after a nested table takes no vertical
      space. Word exports its paragraph mark as a half-point space at the end of the table.
- [x] **P2** Nested AutoFit tables size their grids within the cell of an enclosing AutoFit table,
      including the outer border. An explicit nested width can expand the enclosing cell. Word's
      `n779627.docx` and width variants verify the resulting frame widths.
- [x] **P2** Save as PDF joins matching solid borders of a single-cell nested table on Word's
      PDF page grid. The browser export of `n779627.docx` matches Word pixel for pixel with
      Perpetua.
- [x] **P2** PDF export preserves the original Unicode for each left-to-right glyph drawn with a
      standard-font replacement. The browser and PDF export also share the browser's fallback
      measurements when the browser supplies them, so export keeps the displayed line breaks.
- [ ] **P2** Tables in autofitted wrapping text boxes move with the anchor when they fit on a
      fresh page (#622). Tables in a text box taller than a full page still have no continuation.
- [x] **P1** Save as PDF writes charts and shapes without a DOM (their SVG is read with the DOM-free
      XML parser when there is no `DOMParser`), draws shadow blur as a soft-masked raster under the
      vector shapes, draws WordArt warps from bent glyph outlines of the embedded fonts (with
      invisible text for selection) and outline, gradient and shadow text effects, tags lists as
      `L`/`LI`/`Lbl`/`LBody` with `ListNumbering`, makes links in headers and footers clickable on
      every page, shows formatting changes ("Formatted: ...") and comment balloons in a markup pane
      as Word's Print Markup does (`markupBalloons`), has an Options step like Word's Publish as PDF
      Options, and is validated with veraPDF (`scripts/checks/pdfa-validate.mjs`): with the host's font
      files every corpus document passes PDF/A-2b and 2u, and the file declares 2u (#318).
- [x] **P1** Save as PDF draws a text box's `prstTxWarp` (WordArt Transform) as Word 16 does: the
      text is wrapped at the shape's width less its insets and the shape grown by `spAutoFit`, then
      the whole block's ink is bent between the preset's paths across the text rectangle, one
      envelope for every line (#750, measured against Word's Save as PDF to within 1.5 pt).
- [ ] **P2** Save as PDF still draws the path-following warps of a text box (arch, circle, button)
      and the ring warps as straight lines, with a note; Word 16 also grows a warped `spAutoFit`
      shape 1 to 2 pt taller than its unwarped text. WordArt in one of the editor's own styles is
      still drawn as Print Layout draws it, one fitted line per paragraph.
- [x] **P1** Save as PDF: text watermarks are stretched to their VML shape; Word shape and picture
      shadows are read by the core and drawn in both Print Layout and PDF; chart SVG text drop
      shadows and WordArt glow and reflection are drawn; lists in footnotes, endnotes, headers,
      footers and text boxes are indexed and tagged as lists, and links in floating text boxes in
      headers and footers are clickable; table, row, cell and section property changes
      (`w:tblPrChange`, `w:trPrChange`, `w:tcPrChange`, `w:sectPrChange`) get formatting balloons
      in Word's wording (one "Formatted Table" per table, "Top: 1\"" for a section);
      and `pdfALevel: 'A'` (PDF/A-2a) and `pdfUa: true` (PDF/UA-1) validate and declare conformance
      honestly (#318).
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
- [x] **P1** Opening a PDF converts it into an editable document, as Word's PDF Reflow does
      (`ooxml-core/docx/pdf-import`, `ooxml-core/pdf`; File > Open accepts `.pdf`, #319): flowing
      paragraphs with rejoined hyphenation, character formatting (font, size, bold, italic,
      underline, colour, super- and subscript), alignment, indents and spacing, size-ranked
      headings, running heads and feet as the header and footer with PAGE and NUMPAGES fields,
      pictures (JPEG as is, other samples as PNG), external links, page size and margins, document
      properties, passwords (RC4, AES-128, AES-256), permission flags and a per-page report.
      Checked against PDFs Word 16 exported and pypdf encrypted.
- [x] **P1** PDF conversion rebuilds ruled tables (merged cells, borders, shading, continued on
      the next page, rows a page break cut joined back), borderless tables including wrapped and
      empty cells, bulleted and numbered lists (also inside table cells) and two- or three-column
      regions (continuous `w:cols` sections), footnotes (also continued on the next page, or
      starting on the page after their mark), endnotes collected at the end of the document,
      internal links (to bookmarks), headings from tags and bookmarks, rotated text (as turned text
      boxes), vector drawings as floating DrawingML shapes and `wpg` groups, and decodes JBIG2 and
      JPEG 2000 pictures (#319).
- [x] **P1** PDF conversion rebuilds gradient fills (axial/radial shadings and shading patterns),
      tiling pattern fills, rectangularly clipped vector shapes, and text enclosed inside drawing
      shapes (as `wps:txbx`), extracts endnotes collected at the end of each section (`sectEnd`),
      joins table rows split between two sentences when empty cells are normal, applies embedded
      JPEG 2000 ICC Matrix/TRC profiles, decodes JBIG2 T.88 Amendment 2 extended generic templates
      (`EXTTEMPLATE=1`), and renders `wpg:wgp` groups as vector SVG shapes in the Word editor
      instead of placeholders (#319).
- [ ] **P2** PDF conversion cuts filled polygons by a clip that is a convex polygon, and gives a
      rectangle or shading that fills a whole clip as the clip's own outline
      (`pdf/content-clip.ts`). It still reports (without silently dropping) other shapes that a
      non-rectangular clip cuts (curves, outlines, clips with dents or holes), and does not cut
      pictures by such a clip; also reported are mesh shadings (Type 4-7), JBIG2 colour extensions,
      High Throughput JPEG 2000 and JPX Part 2 extensions; scanned pages stay pictures unless the host supplies OCR (#319).
- [ ] **P1** Pagination is approximate (no Word-rendered page corpus yet); caret placement at line
      and page boundaries is heuristic; no kerning or complex-script shaping. Single line heights
      come from the browser's
      font box without the font's line gap: Arial 11 pt lines are 16 px apart in Chromium against
      Word 16's 16.87 px (measured in text boxes), so a box or page can take one more line than Word.

### Ribbon

- [x] **P1** Mailings: Start Mail Merge (letters, directory), Select Recipients (local CSV, TSV
      or `.xlsx`, or the host's `mailMergeDataSource`), Edit Recipient List, merge fields and
      Rules, Match Fields, Preview Results, Check for Errors and Finish & Merge to a document or
      print, loaded on demand (`src/ui/src/docx/mailings/`, `e2e/docx`).
- [x] **P1** Mailings: Envelopes, Labels and Update Labels, Word's native `ADDRESSBLOCK` and
      `GREETINGLINE` fields (checked with Word 16 field updates), interactive ASK and FILL-IN
      prompts, and Send Email Messages through a host `emailProvider` (2026-11-26).
- [x] **P2** Labels: Label Options searches a catalogue of 39 sheet products (Avery US Letter,
      Online Labels, Avery A4, Avery Zweckform, HERMA) with their inkjet variants as aliases,
      loaded on demand (`docx/mail-merge/label-catalogue.ts`), and the engine takes any custom
      layout, vertical gaps included (2026-11-27).
- [x] **P2** Labels: Label Options has New Label and Details (Word's Label Details: name, top and
      side margins, vertical and horizontal pitch, label height and width, number across and down,
      page size with Letter, Legal, A4, A5 or a custom size, and a preview of the sheet's top left
      corner). Dimensions are checked as Word does (whole numbers across 1 to 15 and down 1 to 50,
      pitch at least the label, labels that fit the page, with Word's "larger than the label page
      size" reason); custom labels are listed under their own vendor, edited or deleted, and kept on
      this device (`ooxml.docx.customLabels`) (`docx/mail-merge/label-custom.ts`,
      `src/ui/src/docx/mailings/labels-dialog.ts`; evidence: `label-custom.test.ts`,
      `labels-dialog.test.ts`).
- [x] **P2** Word Mailings can create a full or partly used square-label sheet for Online Labels
      OL330, OL2679 and OL5425, including their different horizontal and vertical spacing.
- [ ] **P2** Labels: Word's catalogue lists far more vendors and products.
- [x] **P1** Design: Themes, Colors, Fonts, Paragraph Spacing and Effects galleries (shared
      theme presets in `drawingml/theme-presets.ts`), custom colours, fonts and spacing, and Set
      as Default through the host's preference store, each one undo step and saved
      (`docx/document-design.ts`, `e2e/docx/document-design.spec.ts`).
- [x] **P1** Design: the Word theme gallery with each theme's measured palette, fonts and format
      scheme, custom colour and font schemes, `.thmx` import and export, and the Effects gallery
      applying whole format schemes (`drawingml/theme-gallery.ts`, 2026-11-26).
- [x] **P1** Design: Atlas, Celestial, Depth and Madison measured through Word 16 COM
      (`src/core/scripts/docx-word-theme-capture.ps1`); theme picture fills keep their pictures
      through `.thmx` import and export and DOCX load and save (`drawingml/theme-fill-media.ts`,
      `docx/theme-media.ts`, 2026-11-27).
- [ ] **P1** Design: six legacy Word themes (Badge, Crop, Feathered, Headlines, Quotable, Tete)
      are omitted until measured; the built-in gallery's picture fills (Wood Type, Celestial,
      Madison, the Grunge Texture effect) use solid placeholders since the artwork is not
      shipped; theme picture fills and 3-D styles are not rendered on shapes.
- [x] **P1** Table Design and Layout tabs: table styles and style options, Cell Size and AutoFit,
      cell alignment and margins, Repeat Header Rows, Formula, Convert to Text, Select and Draw
      Borders (2026-11-27). Repeat Header Rows reports a mixed state when only some selected rows repeat.
- [x] **P2** Word tables: Layout > Draw Table (a rectangle in the body draws a one-cell table; a
      line inside a cell splits it into columns, cutting a grid column when needed, or into rows)
      and the Eraser (erasing an inner line merges the two cells beside it when they form a
      rectangle, an outer line loses its border), each one undo step, Esc to stop
      (`docx/table-draw.ts`, `src/ui/src/docx/table-freeform.ts`, 2026-11-27).
- [ ] **P2** Word tables: a drawn line splits every cell it covers at least half of (rows and
      columns, merged cells included), the Eraser works along a dragged line and removes outer lines
      of tables with merged cells, a drawn table keeps its distance from the column's left edge as
      the table indent, and Split Cells takes any column count (the grid is rebuilt from every row's
      cell edges as Word 16 recorded it, `split-hmerge-3`) and any divisor of a vertical merge's rows,
      as Word does (`docx/table-draw.ts`, `docx/table-erase.ts`, `docx/table-structure-split.ts`,
      `src/ui/src/docx/table-freeform.ts`, 2026-12-22). Open: a drawn
      table goes before or after the paragraph under the pointer, not at the exact height drawn (no
      text wrapping), and the half-a-cell rule is ours, not measured in Word.
- [x] **P1** Word tables: row and column structure edits on tables with fields, hyperlinks,
      bookmarks, content controls around rows, cells or paragraphs, row exceptions (`tblPrEx`) and
      tracked row and cell changes, as on merged and nested ones (no load notice for them any
      more). New rows copy the row they come from (row exceptions and properties, not its
      revisions), new cells their neighbour's formatting as Word 16 does, new rows and cells go
      outside the controls around their neighbours, and bookmarks starting or ending in a deleted
      row or cell move to its neighbour. Layout > Delete Cells and Insert Cells (Shift cells up and
      down, entire row and column), Split Cells on several cells with or without "Merge cells
      before split", and Distribute Rows and Columns on merged tables; checked against Word 16
      through COM and reopened in Word without repair (`docx/table-restructure-complex.test.ts`,
      `docx/table-structure-shift.ts`, `src/ui/src/docx/cells-dialog.ts`, 2026-12-06).
- [x] **P2** Word tables: structure edits of tables whose rows start or end short of the grid
      (`gridBefore`, `gridAfter`, `wBefore`, `wAfter`), with legacy `hMerge` (read as the one
      cell Word shows, written as `gridSpan` once edited) or with custom XML around rows or cells;
      Delete Cells and Insert Cells with Shift cells left or right and deleting a column that only
      partly covers a merged cell leave rows short with `gridAfter` as Word 16 does; Distribute
      Columns on a table with column spans evens the cells of each row and re-grids, as Word does
      (`docx/table-structure-gaps.test.ts`, `docx/table-hmerge.test.ts`,
      `src/ui/src/docx/table-gaps-commands.test.ts`, 2026-12-06).
- [x] **P2** Word tables: inserting a column left of, or through, a merged cell starts the column
      where the merged cell starts and gives each row one new cell as wide as the cell it goes
      before (the merged one in its row), rebuilds the grid from the cell edges and ends the other
      rows short (`gridAfter`, `wAfter`); a vertical merge moved off its column comes apart, its
      next cell starting a merge of its own. Thirteen cases (equal and unequal widths, merges
      starting before or at the column, vertical merges beside them) match Word 16 through COM
      (`docx/__fixtures__/word-table-structure.json`, `docx/table-structure.test.ts`,
      `docx/table-restructure-write.test.ts`, `src/ui/src/docx/table-restructure-commands.test.ts`,
      2026-12-17). Row and column edits under Track Changes are recorded as Word records them
      (see the Track Changes item: `w:trPr/w:ins` and `w:del` for rows, a "Formatted Table" change
      for an inserted column, a deleted column untracked); Word 16 (16.0.20625, checked again
      through COM 2026-12-17) writes no `cellIns` or `cellDel` for column or Insert Cells edits, so
      the editor does not either, and reads, shows and resolves them in files from other tools
      (`docx/table-cell-revisions.test.ts`).
- [ ] **P2** Word tables: tables with tracked cell merges (`cellMerge`) or rows wider than their
      grid keep their structure (load notice).
- [x] **P1** Equation tab: Insert New Equation and Alt+=, the built-in gallery, Convert
      (Professional and Linear), Normal Text, Unicode and LaTeX input, symbol and structure
      galleries, and in-place editing of linear text that rebuilds the equation exactly.
- [ ] **P2** Equation: an equation whose runs are formatted differently (a bold or coloured term,
      bold math styles) is edited as linear text: characters that stay keep their formats and new
      ones take that of the character before them (`math/equation-run-formats.ts`, up to 1,000
      characters). One whose linear text cannot hold it (tracked changes inside it, formatted
      control characters, properties its notation cannot spell) opens read-only and the editor
      says which. A display paragraph with several equations is edited one equation at a
      time, the others kept byte for byte (`math/equation-parts.ts`). Ink Equation opens the Ink
      Equation dialog with the host's recognizer (`setInkMathRecognizer`, none built in; disabled
      with its reason without one; `docx/ink-equation.test.ts`).
- [x] **P1** Picture Format offers Corrections (25 brightness and contrast combinations), Color
      (original, grayscale, black and white, sepia), Transparency and Reset Picture. The Picture
      Styles gallery has keyboard-accessible previews. Picture Border sets colour and weight,
      Picture Effects adds a shadow, inner shadow, glow, soft edge or reflection, and Height and
      Width resize proportionally. Crop, Wrap Text, Alt Text and Arrange stay available.
      `e2e/docx/picture-drop-wrap.spec.ts` checks preview, undo, save, reopen and reset.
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
      cropped areas are deleted; accepting a tracked Change Picture leaves the old image part in
      the package, as deleting any picture does; and a picture copied to another document brings
      its image along only between editors on one page (between tabs it is left out, with a
      message).
- [x] **P2** Draw tab: drawing, the eraser, the lasso, Ink to Shape, Ink Replay and the clipboard
      work and save as Word ink (`docx/ink.test.ts`, `e2e/docx/draw-tab.spec.ts`). The Ruler
      (Stencils) lies on the pages as in PowerPoint and Excel (shared `office-ui-ink-canvas`),
      turned with the wheel or Shift and the arrow keys; it scrolls with the pages and does not
      measure lengths. Ink to Math opens the Ink Equation dialog
      with the host's recognizer, as Ink Equation does, and inserts at the caret; the selected ink
      on the page is not sent (write on the dialog's pad).
- [x] **P1** Layout and Shape Format: the Arrange group (Position, Wrap Text, Bring Forward, Send
      Backward, Selection Pane with rename, Align, Group, Rotate) and Text Direction, with canvas
      multi-selection (`docx/arrange-controller.ts`, 2026-11-26).
- [x] **P1** Draft and Web Layout offer the Position gallery for pictures and shapes.
      Center and bottom `wp:positionV` use the shared vertical alignment calculation,
      including effect bounds. Browser checks cover presets, undo, redo, save and the
      reflow of page- and paragraph-relative pictures after a resize
      (`e2e/docx/word-arrange-ribbon.spec.ts`, `e2e/docx/print-float-selection.spec.ts`).
      These continuous views estimate page boundaries from the flowed text height.
- [x] **P1** Insert WordArt creates editable OOXML text boxes with fill, outline and shadow
      presets and DrawingML text transforms.
- [x] **P1** Wide folded ribbon groups scroll within the phone screen. Save, Undo and Redo
      stay available in the compact Quick Access Toolbar.
- [x] **P1** The page thumbnail rail scales to fit narrow editors and keeps the document visible
      in both suite layouts at 320×256 and 360×225.
- [x] **P2** Word and Excel share 36 WordArt styles, including six two-stop gradient presets,
      and a text transform picker. Gradient stops, the angle, preset names and adjustment guides
      survive native DOCX and XLSX saves. The editors preview the gradient and text path.
- [ ] **P2** Word and Excel WordArt: the WordArt dialog edits a linear gradient of up to ten stops
      (position, angle, plain and theme colours with their lighter and darker variants, saved as
      `schemeClr`), a solid fill takes a theme colour in the dialog and in Excel's Text Fill, and a
      recolour changes only the colour, so the font, size and outline of WordArt from Office stay;
      a transform has draggable adjustment handles in the dialog, on the selected
      object in Word's Draft and Print Layout and on the sheet, also worked with the arrow keys.
      The transforms with two curves bend the letters themselves on screen, with the glyph envelope
      PowerPoint uses (`src/ui/src/text-warp`, loaded with the first such WordArt; gradients then
      run across the whole text). Still
      open: 3-D effects; gradients along a path or with transparency,
      an outline or shadow in a theme colour (kept, not shown in the dialog), and a multi-stop
      gradient or theme-coloured fill in another font, size or alignment, or with other effects than
      this editor writes, so most WordArt made in Word or Excel (such text keeps its markup and is
      not offered for editing as WordArt; WordArt from Office given such a fill here is saved with
      its font and size, but cannot be edited again once the file is reopened); handle places are ours, not measured in Office, and the
      arch-pour start angle and turned objects have none; the object itself redraws on release, not
      during the drag; the wrapping and insets of the envelope are measured in Word and PowerPoint
      but not in Excel; and PDF export of gradient WordArt in Word, and of WordArt in Excel, still
      sets the letters along a path.
- [x] **P1** Insert: Quick Parts (Document Property controls bound to the core and extended
      property parts, Field, Save Selection to Quick Part Gallery and the Building Blocks
      Organizer over the glossary part), Signature Line (VML signature line) and Online Video
      (a wp15 web video picture, on when the host sets `onlineVideoHosts`). Header and Footer
      offer designs built from content controls, plus Edit and Remove.
- [x] **P2** Insert: Online Video search through a host `onlineVideoSearch` provider (a
      YouTube Data API adapter ships, off by default; `onlineVideoHosts` stays the embed
      allow-list); Sign on signature lines through a host `documentSigner` writes an Office XML
      signature (XAdES-BES, relationship transforms, `SignatureInfoV1` with the line's SetupID),
      which Word 16 reports as content-valid; signed documents open read-only with Edit Anyway;
      the Building Blocks Organizer lists shared building blocks from a host
      `buildingBlocksStore` (IndexedDB per profile in the suite) next to the document's
      (`opc/signature/sign/`, 2026-11-27).
- [ ] **P2** Signing: no `ValidSigLnImg`/`InvalidSigLnImg` pictures (unverified how Word draws the signed
      line), no XAdES-T timestamps or ECDSA keys, signature lines in headers and footers are not
      offered by Sign, and the suite has no certificate import of its own.
- [x] **P1** Insert group order, command placement and label fit at 1600px and 1280px match Word
      in all six bindings (`e2e/docx/ribbon-insert-order.spec.ts`, 2026-11-27).
- [x] **P1** Insert > 3D Models embeds a self-contained GLB 2.0 with a PNG fallback at the caret.
      Insert > Object embeds an existing DOCX, XLSX or PPTX as a native inline file icon.
      The original bytes and preview survive save and reopen.
- [ ] **P1** Insert still needs stock models, other model formats, interactive 3D controls,
      Create New and link-to-file.
- [x] **P2** Home > Character Border boxes the selection in a single half-point line in the
      automatic colour (`w:bdr`), boxes the whole of a partly boxed selection, takes the box off
      again (with `w:val="none"` where a style draws it), shows its pressed state and draws the
      box on the editing surface as well as in Print Layout and PDF
      (`src/ui/src/docx/character-border.test.ts`, `docx/ui/character-border.test.ts`); not yet
      compared with a file Word saves.
- [x] **P2** Home > Phonetic Guide adds, edits and removes `w:ruby` guides on a selection of up to
      50 characters or words in one paragraph (the body, a table cell, or the story being edited): a reading per Han, kana or Hangul character and per other word, alignment
      (with Right Vertical, drawn beside the base),
      offset, font and size, a preview, Clear Reading and Remove Guide, in one undo step. An existing guide keeps
      its source XML (its `w:dirty`, run properties and base formatting); only the reading and the changed
      properties are rewritten. The button is disabled, and the command refused, under formatting protection.
      A new guide has the size and offset Word 16 gives it (measured from 8 to 72 pt), a resized one the size
      on its reading's runs too, and a gradient or 3-D base text keeps its effect. When another author types
      meanwhile, the guide follows its text, or is refused with a message where the text itself changed.
      Bookmarks, comments and editable ranges on the text stay when a guide is added, changed or removed.
      The editor has no reading dictionary, so every reading is typed (the dialog says so).
      Not done: it is refused while Track Changes records (no tracked guide is written), a selection across
      paragraphs, and grouping several characters under one reading
      (`src/ui/src/docx/phonetic-guide.test.ts`, `e2e/docx/phonetic-guide.spec.ts`).
- [x] **P2** Home > Text Effects and Typography (a dialog with six presets, and outline, shadow,
      reflection and glow levels, ligatures, number spacing, number form, one stylistic set and
      contextual alternates) writes the run's own `w14` properties (`w14:glow`, `shadow`, `reflection`,
      `textOutline`, `textFill`, `ligatures`, `numForm`, `numSpacing`, `stylisticSets`, `cntxtAlts`) in Word's
      order with `w14` declared in `mc:Ignorable`, in one undo step, as a stored mark at a caret, across table
      cells and stories, and as a tracked formatting change. A file's colours, modifiers, ends and counts are
      read bounded (20 stylistic sets, 1638 pt lengths); a gradient fill or outline, 3-D and anything else the
      model does not hold keeps its XML. A selection that differs shows blank, and only touched fields change.
      The button is disabled, and the command refused, under formatting protection.
      The XML has every attribute Word 16 writes, and Word shows all six presets (read through its object
      model and from its PDF export); None and Clear turn off an effect that comes from a style as Word does.
      The editing surface and Print Layout draw the fill, outline, shadow and glow in the document's theme
      colours with their modifiers.
      Not done: a reflection, a dash, a compound line and a shadow's scale are not drawn; PDF export draws no
      `w14` effect; Print Layout and PDF export do not apply stylistic sets or contextual alternates (the
      dialog says which); no custom colours, widths, angles or several sets at once
      (`src/core/docx/text-effects.test.ts`, `src/ui/src/docx/text-effects.test.ts`, `e2e/docx/text-effects.spec.ts`).
- [ ] **P2** View: Window group; Review: Block Authors (Hide Ink is a button of Review > Ink that hides
      the drawings on screen for this document, not in the file or in print; Thesaurus and
      Translate need a host's proofing provider, see the shared Proofing line);
      Home: Enclosed Characters (a file's `EQ \o\ac(○,1)` is drawn, but the sizes and raises Word gives
      the symbol and the text for Shrink text and Enlarge symbol are not documented and need measuring);
      Backstage: Share and Close are there; Close leaves a blank document behind File > Home, since
      the element always holds one, and in the suite it closes the document's tab.

## PowerPoint

- [x] **P1** Export slides, plain speaker notes and grid handouts as PDF in Node with selectable
      text, slide outlines, and supported shape links (`ooxml-core/pptx/pdf-export`, #488).
- [ ] **P1** Close headless slide PDF layout and text differences measured by the public
      [PowerPoint PDF corpus](public-corpus.md#powerpoint) against PowerPoint and LibreOffice Impress.
- [x] **P1** Headless PDF resolves local blob backgrounds, tiles them at their authored scale,
      and applies fixed opacity. The LibreOffice `page_transparent_bitmap.pptx` fixture matches
      PowerPoint's PDF within the corpus raster tolerance.
- [x] **P1** Headless PDF clips pictures to their authored geometry and scales inherited custom
      paths to the slide. `crop-to-shape.pptx` matches the raster from both reference apps.
- [x] **P1** Headless PDF retains selectable Wingdings circle bullets and folded SmartArt bullets,
      rotates Latin text in vertical text bodies, and honors saved normal autofit and authored
      paragraph spacing. The public corpus measures remaining differences in glyphs and layout.
- [x] **P1** Headless PDF uses measured text advances when substituting supported fonts, keeps
      explicitly unpainted table edges, and honors slice outlines on PowerPoint print charts.
- [x] **P1** Pie and doughnut charts draw the authored start angle, doughnut hole size, and
      series and point slice spacing. The PowerPoint PDF for `chart_pt_color_bg1.pptx` matches
      within the corpus raster tolerance.
- [x] **P1** PDF export places folded SmartArt bullet labels with the resolved text anchor, insets,
      and paragraph spacing when the DiagramML engine regenerates their drawing.
- [x] **P1** A native mixed-deck comparison confirmed slide size, hidden-slide selection, title
      sizing, cropped picture placement, themed solid table bands and selectable chart labels (#488).
- [x] **P1** The viewer and Node use the same vector PDF slide renderer, selection, page assembly,
      bookmarks, shape links and serialization. The scene inputs are the presentation model and
      mounted slide measurements, respectively (#488).
- [x] **P1** On the native mixed deck, the model exporter uses cached SmartArt path geometry and
      shared label contrast, passes chart title, axis and legend typography to the painter, and
      applies inherited table text size, cell margins and alignment (#488).
- [x] **P1** The native mixed deck's SmartArt labels use the authored text frames and shared line
      metrics. Its title slide matches the native line pitch and uses the resolved text-box anchors
      (#488).
- [x] **P1** Ordinary 2-D pie charts use the shared vector chart painter and retain supported rich
      title runs and selectable legend labels (#488).
- [x] **P1** PDF export writes external and explicit slide links on individual text ranges in the
      viewer and Node. Slide jumps resolve to the exported page order (#488).
- [x] **P1** Node PDF export uses the notes master slide and body frames, the stored paper size,
      and portrait handout thumbnail geometry and three-slide writing rules measured from
      PowerPoint (#488).
- [x] **P1** Node PDF export fits supported automatic column plots to PowerPoint's print spacing
      and combines fixed picture opacity with source image alpha (#488).
- [x] **P2** Node PDF export uses per-slide notes placeholder frames, landscape handout grids
      and writing rules, and bi-level conversion for PNG pictures with optional fixed opacity.
      The mixed-deck SmartArt hierarchy uses the native black label color (#488).
- [x] **P2** Ordinary line and doughnut charts use the shared vector painter and retain selectable
      chart labels. Supported automatic line charts use the native print plot spacing (#488).
- [x] **P2** Ordinary area charts export as filled vector series with selectable labels and use
      native automatic plot spacing for a bottom legend or no legend (#488).
- [x] **P2** Headless notes and handouts paint authored print fields and keep commonly used
      speaker-note run styles. Headless SmartArt draws cached gradients and wraps authored
      label boxes when fonts are supplied. Rotated text links retain their transformed corners (#488).
- [x] **P2** Headless PDF uses exact saved shape frames, uses Office font metrics for supported
      slide and table text, and trims embedded-font link starts to the glyph ink. It updates
      cached print dates, paints authored notes-page shapes, and respects local notes anchors.
      Bi-level PNG and JPEG conversion supports grayscale and luminance adjustment (#488).
- [x] **P2** Scatter, bubble, radar, stock, of-pie and 3D bar/line/area/pie charts export through
      the shared painter. Supported automatic plots reserve print space for top, side, and bottom
      legends. Authored equations and R-squared labels can be selected in the PDF (#488).
- [x] **P2** Headless PDF picture export bakes grayscale, luminance, bi-level, duotone and
      color-change (including transparent color) effects with fixed opacity into PNG and JPEG
      images, and notes pages apply per-level master styles, paragraph left margins, and
      underline/strikethrough run decorations (#488).
- [ ] **P2** Broad native fidelity: 3D SmartArt lighting and projection, remaining chart families,
      chart-specific auto ranges and trendline label positioning, complex text and notes layout,
      exact text link bounds, and remaining picture effects such as blur, HSL and artistic filters (#488).

### Cloud storage integration

- [x] **P2** Optional shared host OneDrive connection resolves sharing links and saves native DOCX,
      XLSX, PPTX and VSDX through Graph and each editor's byte/storage contract. Sessions retain
      baseline/local/remote versions on content conflicts and support separate cloud-copy recovery;
      revision-only changes are retried once when the remote content is unchanged. The suite tracks
      pending cloud saves separately from local checkpoints and exposes explicit sharing scopes.
      Test transports are test-local; no public mock service or simulation UI ships.
      See [integration and package reference](../suite/onedrive-integration.md) and
      [acceptance matrix](../suite/onedrive-integration.md#testing).
- [ ] **P1** Real OneDrive personal/work and SharePoint tenant acceptance, including consent,
      deployed-browser CORS, permission revocation, cross-tenant and policy-restricted links.
      The adapter requires host authentication and an item-specific permission resolver; unknown
      access is read-only. Mock tests do not close this acceptance gap.
- [ ] **P1** Microsoft Office live coauthoring and locks are not provided by the OneDrive storage
      adapter. Revision checking at upload-session creation is not a lock through final commit.

### File format and preservation

- [ ] **P3** A text box whose runs look alike, where some were formatted by hand, does not save a format
      that a host gives to the box alone (`textStyle`, without its runs). Read in the code, not
      reproduced (`authored-run-style.ts`).
- [x] **P1** Linked pictures and media follow PowerPoint's default: nothing linked is downloaded
      when a deck opens, and a translated security bar offers Enable Content for that
      presentation (all five bindings and the suite; host `allowExternalContent` changes it).
      Enable Content redraws without reloading, keeps undo history, and is each collaborator's
      own choice.
      Evidence: [powerpoint-external-content.md](../shared/external-content.md),
      `e2e/pptx/allow-external-content.spec.ts`.
- [ ] **P2** Blocked linked content differs from PowerPoint
      ([powerpoint-external-content.md](../shared/external-content.md)): intranet hosts are
      blocked too (PowerPoint downloads them), and after Enable Content an online video's frame
      loads with its slide (when PowerPoint first contacts the provider was not observed). A
      blocked picture shows its frame with a line saying why, in slides, thumbnails, groups, print
      and export of all five bindings, and keeps its link on save (`blocked-picture.test.ts`). Open
      there: PowerPoint's icon and exact layout, and blocked poster
      frames, fills and backgrounds, which stay empty.
- [x] **P1** Of the assessed constructs, 66 had `preserve: unassessed` and 51 had `edit: unassessed`
      (`src/core/pptx/core/openxml/openxml-coverage*.ts`) with no dirty-save round trip of unknown
      elements: an unknown extension now survives a dirty save and a clean save on every part type
      (presentation, presProps, viewProps, master, layout, slide, notes master, notes slide, theme,
      chart, chart style, chart colours and the four diagram parts), table cell and shape properties
      survive a dirty save twice, and the CI ratchet is down to 44 preserve. Evidence:
      `src/core/pptx/__tests__/integration/unknown-extension-every-part-roundtrip.test.ts`,
      `src/core/pptx/__tests__/integration/table-cell-properties-dirty-save.test.ts`,
      `src/core/pptx/__tests__/integration/shape-properties-dirty-save.test.ts`,
      `src/core/pptx/core/openxml/openxml-coverage.test.ts`.
- [x] **P2** Animation sub-shape, chart and OLE chart targets (`p:subSp`, `p:graphicEl`,
      `p:oleChartEl`), the behaviour attributes `additive`, `accumulate`, `xfrmType` and
      `override`, `p:anim/@calcmode` and trigger events (`p:cond/@evt`) survive a dirty save twice,
      so those 10 constructs are preserve native and the ratchet is down from 44 to 34. Evidence:
      `src/core/pptx/__tests__/integration/animation-timing-dirty-save.test.ts`.
- [x] **P2** Bullets that follow the text (`a:buFontTx`, `a:buClrTx`, `a:buSzTx`), a gradient's
      `a:lin` and `a:fillToRect`, a picture tile's flip and alignment and a table cell's
      `a:cell3D` bevel survive a dirty save twice, so those 13 constructs are preserve native and
      the ratchet is down from 34 to 21. Evidence:
      `src/core/pptx/__tests__/integration/drawing-fill-text-dirty-save.test.ts`.
- [x] **P2** Placeholder identity (`p:ph` with its type, `idx`, `orient`, `sz` and
      `hasCustomPrompt`), the presenter's scheme pen colour and a browsed show's hidden scrollbar
      survive a dirty save twice, so those 6 constructs are preserve native and the ratchet is down
      from 21 to 15. Evidence: `src/core/pptx/__tests__/integration/placeholder-show-dirty-save.test.ts`.
- [x] **P2** A chart data edit rewrites the chart part with its 1904 date system, rounded corners,
      a rich title with manual layout and its user-shapes drawing kept, edit after edit, so those 4
      constructs are preserve native and the ratchet is down from 15 to 11. Evidence:
      `src/core/pptx/__tests__/integration/chart-space-dirty-save.test.ts`.
- [x] **P2** A 3D bar chart's `c:gapDepth` is kept when only its series data is edited, and a
      SmartArt's colour-list methods and hue directions, its layout's reversed `dgm:dir` and a
      point's `coherent3DOff` survive a dirty save twice, so those 5 constructs are preserve native
      and the ratchet is down from 11 to 6. Evidence:
      `src/core/pptx/__tests__/integration/chart-subtype-roundtrip.test.ts`,
      `src/core/pptx/__tests__/integration/smartart-parts-dirty-save.test.ts`.
- [x] **P2** The last 6 assessed constructs without preserve evidence now have it: a table
      style's `a:tl2br` and `a:tr2bl` borders, a linked `a:videoFile`, an automatic OLE link's
      `updateAutomatic` and a whole-diagram `p:bldDgm` build entry survive a dirty save twice. Every assessed
      construct now has an assessed preserve level, and `openxml-coverage.test.ts` requires
      none to be `preserve: unassessed`. Evidence:
      `src/core/pptx/__tests__/integration/table-style-diagonal-dirty-save.test.ts`,
      `src/core/pptx/__tests__/integration/ole-link-video-dirty-save.test.ts`,
      `src/core/pptx/__tests__/integration/smartart-parts-dirty-save.test.ts`.
- [x] **P2** The last 20 assessed constructs with `edit: unassessed` now have construct-level edit
      evidence (load, edit through the real operation, save, reload), and `openxml-coverage.test.ts`
      requires none to be `edit: unassessed`. Graded honestly: colour-list methods and hue
      directions are native (typed per style label); `additive`, `override`, `calcmode` (written by
      authored presets), the build templates (`tmplLst`, `tmpl`, `lvl`, editable through
      `buildTemplates`), `coherent3DOff` (cleared by Reset Graphic) and `a:videoFile` (written when
      a video is inserted) are partial; `accumulate`, `xfrmType`, `p:bldDgm`,
      `a:extraClrScheme(Lst)` and `a:themeOverride` are passthrough (not editable, kept through
      edits of their owner); `dgm:dir` was unsupported (closed by the next item). Evidence:
      `src/core/pptx/__tests__/integration/animation-behavior-attributes-edit.test.ts`,
      `animation-build-list-edit.test.ts`, `smartart-parts-edit.test.ts`, `video-file-edit.test.ts`,
      `theme-extra-clr-scheme-and-override.test.ts`.
- [x] **P2** SmartArt Design > Right to Left now saves `dgm:dir`: the save writes `val="rev"`
      (or a bare `dgm:dir` for the default) onto the data model's root presentation point, creating
      that point and its `presOf` connection in a generated deck that lacks it, so a reopened deck
      keeps the flipped direction; `dgm:dir` edit and serialize are native. Word and Excel offer no
      Right to Left command, so only PowerPoint needed the writer (`writeDiagramDirection` in
      `src/core/diagram/write/direction.ts`, shared). Evidence:
      `src/core/pptx/__tests__/integration/smartart-parts-edit.test.ts`,
      `src/core/diagram/write/direction.test.ts`.
- [ ] **P3** The common behaviour attributes (`additive`, `accumulate`, `xfrmType`, `override`) and
      `calcmode` of an imported effect can be set from code (`editNativeBehaviorAttributes`,
      `animation-behavior-attributes-edit.test.ts`), but have no control in the Animations pane, and
      the slide show plays
      neither `accumulate` nor `xfrmType` nor `override`. The values of `xfrmType` are the schema's
      `pt` and `img`: the type `cBhvrXfrmType` said `point` before, which no valid file holds. A whole-diagram `p:bldDgm`, a theme's
      `a:extraClrSchemeLst` and a layout's `a:themeOverride` are kept but cannot be edited;
      `coherent3DOff` can only be cleared, and a video's reference cannot be retargeted or linked to
      an external clip.
- [ ] **P3** Existing picture tiles save edited placement through the model, and so do a loaded
      picture's stretch insets and a switch between tile and stretch
      (`applyExistingPictureLayout` in `save-picture-fill.ts`, `save-picture-fill.test.ts`). The
      Fill section's tile and stretch controls (all five bindings) reach a loaded picture-filled
      shape too, and a tile written without any attribute (`<a:tile/>`) is drawn and edited as
      tiled and stays bare when unedited (`picture-tile-parse.test.ts`). Open: a
      plain picture (`p:pic`) has these fields in the SDK only.
- [x] **P3** Every PowerPoint binding's Slide Size card (React, Vue, Svelte, Angular and
      plain JavaScript) edits Number slides from (0 to 9999, as in native PowerPoint) and saves
      it to `p:presentation/@firstSlideNum`.
- [x] The PowerPoint SDK reads and edits the native title-slide footer preference through
      `PptxHeaderFooter.showOnTitleSlide`. It leaves existing slide placeholders and master
      text in place, as PowerPoint 16 does when setting the preference. No dialog is added.
- [x] **P1** Desktop PowerPoint 16 opened and saved all 35 fresh chart cases on each of the
      SDK's 11 built-in layouts. The 385 charts kept their types, titles, categories or X values,
      series names and values on reload. Run `src/ui/scripts/pptx-chart-templates.ps1` to check
      the 22 Insert Chart choices and 13 additional SDK cases, including combination, stock,
      split pie and 3-D charts. The three-product ChartEx check remains in
      `src/core/scripts/chartex-acceptance.ps1`.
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
- [x] `a:linkedTxbx` (Word-style linked text boxes) is not flowed: PowerPoint ignores it (measured
      with COM `Slide.Export`: the head keeps all text unclipped, successors stay empty), so the
      renderer matches by default (`setLinkedTextBoxFlow` opts in). The link is parsed and
      round-trips (`linkedTxbxId` / `linkedTxbxSeq`).
- [x] **P0** Copies never share an owned part: a duplicated or pasted chart, diagram, OLE object
      or media element, a duplicated slide, master or layout and an inserted master each save with
      their own chart, workbook, diagram, embedding, theme and layout parts and relationships, and
      unique master and layout ids (`element-part-binding.ts`, `master-layout-crud-*.ts`; checked by
      `findSharedOwnedParts` in `part-ownership-sweep.test.ts`; all 110 sweep outputs open in
      PowerPoint 16, 2026-11-20). Before, PowerPoint refused such files (0x80070570).
- [x] The typed PowerPoint layout model can keep, hide or re-show inherited master shapes
      (`p:sldLayout/@showMasterSp`) without changing slide-level visibility. Desktop PowerPoint 16
      reopened both saved states; retaining the hidden setting left the export unchanged, while
      showing the shapes restored the master decoration. No new layout UI command is added.
- [x] The PowerPoint SDK can move a registered layout to a different position in its own master
      gallery. The existing layout IDs, relationships, and slide assignments do not change.
      This does not add a gallery editing command.
- [x] **P2** A raster picture copied from a slide into a layout or master gets an image
      relationship on the receiving part and continues to share the original embedded media.
- [x] **P2** An embedded SVG picture copied from a slide into a layout or master keeps both
      its SVG and any raster fallback, with the image relationships rebased to the receiving part.
- [x] A slide jump specified by index on a layout or master writes an internal slide relationship
      relative to that template. Out-of-range targets are omitted rather than leaving a dangling link.
- [ ] **P2** Rebind all other cross-template relationships, including linked and owned parts.
      Now also for what is pasted or edited among a slide's inherited shapes: the layout or master
      it is written into gets the relationships (pictures, linked pictures, links, media) and its
      own copy of a chart, diagram or object, also when it was copied inside that same part. A
      pasted shape is found by its element across saves, so undo and redo after a save land on it
      and undoing the paste takes it out again (`added-template-shapes.ts`,
      `inherited-element-parts.test.ts`, `template-paste-relationships.test.ts`). A pasted connector
      loses the ends
      that name shapes outside the paste. Open: undoing a paste after a save keeps the shape in
      the layout when the layout has no other shape of its own, or when its shapes were read again
      meanwhile (paste, save, open the layout gallery or change a layout, undo, save); a paste
      that was undone, saved, redone and saved again comes back in front of the shapes pasted
      after it, and shapes of different kinds pasted between two saves are stacked by kind; an undo
      after a save can leave an unused chart part in the file;
      a layout or master shape pasted in Slide Master view with a `layout-` / `master-` id.
- [x] **P1** Collaborators starting from the same deck can save a chart copied between slides
      with conflicting relationship ids, edit it independently and paste it again after one
      client has saved the source slide's deletion (`collaboration-chart-save.test.ts`).
- [ ] **P1** Collaboration still relies on the base package for source parts. A client missing
      an original chart or embedded object cannot reconstruct it from a peer's part name and
      relationship id alone: its save is refused with an error that names the object
      (`element-source-parts.ts`), and nothing says so before that.
- [ ] **P1** Convert to SmartArt while someone else types in the text box at the same moment: the
      diagram has the text as it was at the conversion (see "PowerPoint limits" in
      `docs/shared/collab.md`). Speaker notes two people type at once, and a table line drawn or
      erased while someone types in a cell, are merged now (`collaboration-edits.ts`,
      `collaboration-edits.test.ts`, `notes-field-session.test.ts`).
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
- [x] **P1** Embedded fonts honour OS/2 `fsType` embedding permissions: restricted faces are not
      displayed but their parts are saved unchanged; restricted, preview and print, and
      bitmap-only faces are never newly embedded; the Embed Fonts panel shows the restriction in
      every binding (`core/text/truetype/embedding.ts`).
- [x] **P1** Digital signatures are verified in the browser (part digests, signature value and the
      signer certificate's key) and every binding shows the verified state through
      `signatureStatusView` (`src/ui/src/pptx/render/signature-status.ts`): a deck reads as signed
      only when its signatures verify, and invalid or unsupported signatures say so in the badge,
      the signatures panel and its rows (`e2e/pptx/signature-state.spec.ts`). There is no trust
      store in a browser, so a valid signature is "Signed, signer not verified" at best; the viewer
      cannot sign, and saving an edit removes the signatures.
- [x] **P2** Live 3-D models apply `am3d:preTrans` before scale and rotation, then `postTrans`,
      as specified by [CT_Model3DTransform](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/01138e0c-752b-46fa-bccc-f714ab944ef5).
      The three.js regression checks the order with non-uniform scale and rotation.
- [ ] **P2** 3-D model rotation handedness and orthographic scale remain unverified against
      native PowerPoint.
- [ ] **P2** `p:smartTags` is parsed and its recognizer part is kept, but has no editable model: no
      deck in the repository holds a real recognizer part to check one against.
- [x] **P2** A presentation's existing [Revision Information part](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-pptx/ca43e072-32cf-47db-99e2-f751fa624118)
      survives a slide rename and reorder, including its original bytes, content type and internal
      relationship. The package test reopens and saves the result again; it does not establish
      revision authoring or interoperability with PowerPoint's revision workflow.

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
- [ ] **P3** A file saved from the keyboard while the notes field has the focus lacks what was typed
      in it in the last moment (rich text is reported after a short pause, plain text in most
      bindings when the field is left) and a word an input method is still composing.
- [ ] **P2** A person's change to a shared table or chart that is unshared, or made at the same
      moment as another's, is dropped, with a notice, when
      both changed its columns, when one changed columns and the other rows, when a changed cell's
      row or column cannot be told apart from another (its name was replaced, or it moved), or when
      merged cells no longer fit the other's rows and columns. Among paragraphs that differ by a
      letter or two, an edit can end up in the wrong one when the other person took one out, changed
      one and added one before sharing. Rows, columns and paragraphs have no id in the room to merge
      them by (`src/core/pptx/editor/render/collaboration-grid-match.ts`, `docs/shared/collab.md`).
- [ ] **P2** In a shared deck, two people who change the same word or number of a text box at the
      same moment can get a mix of both (150 and 125 become 155): Yjs merges that text letter by
      letter. Speaker notes, edits not published yet and merges of saved files keep one whole
      version of the word, or ask (`text/merge-three-way.test.ts`,
      `pptx/editor/render/collaboration-rebase.test.ts`; `docs/shared/collab.md`).
- [ ] **P2** In a shared deck, two people who break a paragraph at the same place while both type in it
      can end up with words twice or, more rarely, with words missing.
- [ ] **P3** Somebody who joins a shared deck while a table, chart or group is still arriving sees none
      there until the rest of it has come, and a copy of the slide made at that moment lacks it.
- [ ] **P2** In a shared session in React, Vue, Angular and plain JavaScript, a slide that another
      person adds, or gives another layout, arrives without that layout's pictures and shapes:
      the canvas and the slide list miss them, or keep those of the old layout. The room carries
      only the slide's own shapes there (Svelte's carries both), so each page has to read the
      layout's from its own package when a slide's layout changes.
- [ ] **P2** Presentation properties > Theme no longer takes back a collaborator's change that
      arrives while the theme part loads: `applyThemeByPath` reads the slides once the part is
      there, through a getter in every binding (`theme-by-path.test.ts`; not tried in a room yet).
- [x] **P2** Small caps (`a:rPr/@cap="small"`) draw each lowercase letter as its capital at a
      plain 0.8 of the run's size and everything else (spaces, digits, punctuation, capitals) at
      full size, with the authored character spacing scaled the same way and no reduction in a
      superscript or subscript run, as PowerPoint 16 does (COM `BoundWidth` and its PDF export),
      instead of the browser's `font-variant-caps`: view mode and every binding, runs with ruby or
      tab stops, table cells (which now also draw All caps), the inline text, list and cell
      editors (typing re-splits the run and keeps the caret), vector print and the SVG exporter.
      The underline and strikethrough are drawn once at the run's size, as PowerPoint's PDF does
      (the strike from the font's `OS/2` strikeout metrics), a pair spanning a capital and a small
      letter is kerned at the size of its first letter as PowerPoint kerns it, and text builds
      draw the same parts (`src/core/text/small-caps.ts`,
      `src/core/pptx/editor/render/small-caps-parts.ts`,
      `src/ui/src/pptx/render/text-run-small-caps.ts`, `e2e/pptx/small-caps.spec.ts`). Open: a
      tab piece and a font with no known strikeout metrics (not shipped with Windows or Office)
      draw the strike per part, at the smaller part's own height.
- [x] **P2** Tab and Shift+Tab in a text box: Tab at the start of a bulleted or numbered
      paragraph (or across a multi-paragraph bullet selection) demotes its list level (up to 8),
      Shift+Tab promotes it (down to 0), and Tab elsewhere inserts a tab character while Shift+Tab
      keeps the caret in the text box, in all five bindings (`src/ui/src/pptx/render/inline-list-tab.ts`,
      `inline-list-controller.ts`, `inline-list-tab.test.ts` and per-binding regressions).
- [x] **P1** Table cells are edited as rich text with each run's markup kept (hyperlinks, fields
      until their own text is edited, theme colours and transforms, untyped run properties):
      Enter adds a paragraph, Tab/Shift+Tab and edge arrows move between cells, Tab in the last
      cell adds a row, Esc keeps the text, tab-separated paste or Ctrl+V into selected cells fills
      and grows the table, and Home-tab formatting applies to every run of a cell range or the
      whole table (all five bindings). Open: the ribbon formats whole cells, not the text selected
      inside a cell.
- [ ] **P2** Format pane: the Properties tab shows selection-aware collapsible sections in all five
      bindings, and Format Shape, Size and Position and Alt Text open it on their section. With
      several elements selected, a Format pane edit also reaches the other unlocked elements, in
      one write and one undo step, in all five bindings (a control describes its change with
      `formatEditPatch` in `render/inspector/format-fan-out.ts`, which plans the primary and every
      other element from their own values): position, size, rotation,
      flips and opacity; shape style (a solid fill replaces a gradient or theme link, an outline
      colour turns a line on where there is none); text style including the runs (with one element selected, and from the Home
      tab, too); picture crop, effects and their resets (pictures only); shape adjustments from the pane (same preset only); shape type (shapes only);
      connector arrowheads; native colour drags settle on all of them. A locked primary is still
      edited, a locked other element is skipped, and a picture replacement, relationship id or
      media path never fans out. Each section lists the fields the selection disagrees on (fill,
      outline, effects, font, paragraph, picture adjustments, colour effects and crop, shape type,
      size, rotation, flips), each with Apply to all, which gives the value the pane shows to every
      selected element as one edit (`render/inspector/format-mixed-fields.ts`). A table has Font and
      Paragraph (alignment) sections that format every cell, and a text change made on a text box
      or a table reaches the other kind too (`table-text-fields.ts`). A picture effect colour drag
      in React previews and is one undo step. Number
      boxes and drop-downs are empty where the selection, or the paragraphs of a text box,
      disagree, and an empty one changes nothing (`render/inspector/mixed-target.ts`); a gradient or
      pattern line, an artistic effect, line compound, join and cap, character spacing, indents and
      paragraph spacing have Apply to all
      (`format-mixed-fields.test.ts`, `mixed-target.test.ts`). Open: sliders, checkboxes and colours
      still show the primary's value where the selection is
      mixed, and so do the Font family and size boxes of the Home tab; a picture fill, a bevel and
      the size of a group, table, SmartArt or connector have no Apply to all; position is empty but
      not listed (Align places objects); canvas gestures (crop and adjustment handles) and table structure,
      chart, media and Alt Text edits still change the primary only; the table's Paragraph section
      has no spacing or indents; section reordering is visual only (tab order unchanged).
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
      draw it recoloured and a save writes the original picture and effects. Still drawn
      recoloured only by React: a picture the part sets itself that is not a PNG or JPEG, or whose
      effects include one that cannot be baked (an artistic effect, for one); such a theme
      picture paints the flat `bgRef` colour everywhere.
- [x] **P1** Save as PDF writes vector pages at the slide size: shapes, gradients, pictures, inline
      SVG charts and selectable text with the deck's embedded fonts subset in; hidden slides are
      left out unless Options > Advanced > Save as PDF includes them; effects PDF cannot express
      (soft edges, blur, glow, shadows, 3-D, blend modes, patterns, complex scripts) are pictures
      of just that element with searchable text kept, a video that has not played prints as its
      poster frame, and the export lists what it approximated
      (`src/ui/src/pptx/export/pdf-vector-*.ts`). Text no available font has (Chinese, Japanese
      or Korean in a deck that embeds no font for it) is a picture of the run with an invisible
      text layer in a glyphless font, counted in the notice, not left out; vertical text keeps
      the same layer, one character at a time. Open: fonts the page cannot read fall back to
      standard PDF fonts, so such CJK text is a picture rather than real glyphs (no system or web
      font is read or downloaded for the PDF); embedding a deck's own fonts is unit-tested only.
- [x] **P1** Save as PDF says what it approximated: one translated notice counts elements and
      slides saved as pictures, substituted fonts, and slides with content left out or effects
      simplified, with a Details list; all five bindings emit `pdfExportReport`, and a later clean
      export dismisses any earlier notice (`export/pdf-export-notice.ts`, `export/pdf-export-run.ts`,
      `web-components/pdf-export-dialog.ts`). Export > PDF first offers Range (All, Current slide,
      Slides from-to) and Include hidden slides.
- [x] **P2** PowerPoint reports a PDF export or save failure in the viewer instead of only in
      the console. Cancellation shows no failure; a successful retry clears or replaces the
      earlier notice. Tested from File > Export > Create PDF with a temporary download failure.
- [x] **P1** Save as PDF (vector, the default) is fast on effect-heavy decks and its element
      pictures hold only their element. Each slide's styled clone is built once and every picture
      is cut from it (`export/pdf-vector-raster-batch.ts`); a picture shows only its target
      (shapes declaring `visibility: visible` used to leak into every picture as misplaced ghost
      copies), draws the stage at its own layout size (the canvas zoom used to shrink every
      picture's content to about 0.87 of its place, so pictures cropped the wrong region), and
      leaves the editor's action badges and link tooltips out (`render/export-clone.ts`). The
      14-slide test deck went from about 10.5 s to 0.7 s per slide locally (109 s to 8 s).
- [x] **P2** PDF options export named custom shows in authored order with repeats, skipping
      hidden members as desktop PowerPoint does.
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
- [x] **P2** Table cells: explicit `bold: false` (`b="0"`) inside bold cells emits normal weight
      (`table-style.ts`), Home-tab highlight, character spacing, text shadow and change case apply
      to selected table cells (`table-cells-format.ts`, `table-cells-format.test.ts`), and `Esc`
      restores cell selection in Vanilla and Svelte as well as React, Vue and Angular.
- [x] **P1** Opening a deck paints a read-only preview of the opening slide before the rest
      parse, then fills thumbnails progressively (`progressive-slide-preview.ts`); browser timing
      benchmarks (`e2e/pptx/progressive-open.spec.ts`) and a large-deck work budget guard it
      (2026-11-26).
- [x] **P2** File > New, Open, Recent, the cloud places and a version restored from Version History
      ask before unsaved changes go, through one shared decision in all five bindings (`render/deck-replacement.ts`,
      `e2e/pptx/unsaved-changes-question.spec.ts`, 2026-12-22). New needs no question
      in React and vanilla when the open presentation has no file or name to save
      to, where Undo brings the slides back; a version restored in Vue is an undo step.
- [ ] **P1** Editing while the rest of a deck parses. A deck of 40 slides or more now opens for
      editing in all five bindings as soon as the opening slide has parsed
      (`loader/progressive-open-session.ts` over the shared `createProgressiveDeckController`):
      arrivals fill only their own placeholder, on screen and in every undo state; a command that
      would change or copy an unparsed slide is refused with a notice; save, export, print and the
      host's `load` event wait for the whole deck; autosave idles; deck-wide commands wait.
      Sections, custom shows, slide show settings, document properties, header and footer, view
      settings and recent colours come with the first slide and are not replaced at the end. When a
      load fails, a deck nobody changed closes with the error; an edited one stays open with its undo
      steps and a notice that it is incomplete, nothing saves over the file, and the notice writes
      the loaded slides to `<name>-incomplete.pptx` (`loader/incomplete-deck-copy.ts`), which is read
      back before it is delivered. A collaboration room is joined
      only once the deck is whole, and a deck opened to join a room, one marked final or
      password-protected against changes, and the headless building blocks still open whole. The
      tests are `*progressive*.test.ts` and `e2e/pptx/progressive-editing.spec.ts`. Still open: a page
      that is refreshed while a deck still loads comes back with the one before it; deck-wide commands and Replace cannot run
      before the end, and Find covers only the
      slides parsed so far; an incomplete deck keeps no crash-recovery snapshot, and has no copy when
      the package itself cannot be read back; a slide show
      waits at an unparsed slide but an automatic advance does not resume by itself; and a refused
      insert on an unparsed slide (Vue, Angular, vanilla), or a refused change of its background,
      transition or notes (vanilla), still leaves an undo step that changes nothing and clears Redo.
- [x] **P1** The Office suite app opens a long presentation (40 slides or more) for editing while
      the rest of it loads. Edits count from the first slide on; Save, download, Share, Version
      History and the assistant wait for the whole deck. A load that fails before an edit closes the
      tab as before. One that fails after an edit keeps it open: nothing writes its slides to the
      library or a cloud file, closing the tab asks, and opening the file again reads the original
      bytes. A presentation reloaded in its tab (a restored version, a merged cloud file) is locked
      until all of it is there. In `viewers/office-suite/src/session-open.js`,
      `presentation-loads.js` and `session.js`, on the viewers' new `onPartialLoad`. Evidence:
      `session-open.test.js`, `presentation-loads.test.js` and
      `scripts/suite/suite-pptx-long-open-check.mjs`.
- [x] **P2** File shows the open presentation's name in every binding. Angular, Vue and vanilla
      now pass the active document name to the File footer, including when it changes.
      Evidence: `e2e/pptx/backstage-nav-spacing.spec.ts` and the vanilla cloud-open viewer test.
- [x] **P2** The status bar keeps committed edits marked as unsaved after AutoRecover writes a
      recovery copy. A successful save to the original file can clear this state.
      Evidence: `e2e/pptx/autosave-recovery-encryption.spec.ts` and the status bar tests.
- [x] **P1** Headless PowerPoint SVG draws Arch Up, Arch Down, Button and Circle WordArt
      along the editor's paths. Lines use the same arc fit and spacing, with headless font
      metrics. Evidence in `src/core/pptx/converter/svg-text-warp.test.ts` and the CLI export of
      `text-warp-fidelity.pptx` in Chromium (Arch Up glyph rotations from -9 to 10 degrees).
- [x] **P1** Headless PowerPoint SVG bends all 36 envelope WordArt presets between their
      upper and lower curves, including wrapped rows and ring halves. Covered by
      `src/core/pptx/converter/svg-text-warp.test.ts` and Chromium renders of all presets and the
      CLI export of `text-warp-fidelity.pptx`.
- [x] **P1** Headless SVG export of a deck (`pptx/converter/deck-svg.ts`: the CLI `export-svg` and
      the `export_to_svg` and `export_slide_svg` tools) uses the deck's table styles, theme font and
      fields, and shares the PDF export's chart painter, text layout and table style resolver. It
      draws equations, picture fills and borders, line ends, custom dashes, cell gradients,
      patterns, pictures and diagonals, highlights, superscripts and right-to-left lines with their
      bullets, settles each shared table edge once, lets rows grow for their text, places the first
      column of a right-to-left table at the right, and wraps East Asian text. What it knows it
      leaves out is returned as warnings. Covered by `deck-svg.test.ts`, `deck-svg-review.test.ts`,
      `svg-table-edges.test.ts`, the security corpus (`pptx-svg-deck.ts`) and Chromium renders of
      the repository's decks before and after; not compared with PowerPoint's own SVG export.
      Right-to-left
      tables, overlapping spans and one-line row growth are covered by `svg-table-edges.test.ts`.
- [ ] **P1** Headless SVG export still leaves open: exact WordArt outlines (envelope glyphs are
      transformed text slices) and shaping across glyphs in them, 3-D, effect overlays, stacked and
      East Asian vertical text, phonetic guides, picture text fills, scaled and skewed shadows,
      turned, stretched or skewed reflections, the effects of objects other than shapes, text,
      pictures and lines, table rows that grow for sideways text or by one line in a font without
      measured widths, and EMF, WMF and TIFF pictures. Glow, soft edges, blur, inner shadows,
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
      names the `blob:` addresses of its pictures. None of this was compared with PowerPoint. Equations are drawn in SVG only: the headless
      PDF writes their stand-in text. The editor keeps its own copies of the table style borders and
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
- [ ] **P2** A headless object model shaped after the public PowerPoint JavaScript API
      (`RequestContext`/`load`/`sync`) covers slides, layouts, shapes, text ranges, table cells with
      borders and margins, adjustments, tags and custom XML, one undoable step per sync
      (`docs/pptx/packages/object-model.md`), and `pptxTools` has the matching tools. Its tests are
      `object-model.test.ts` and `object-model-identity.test.ts`. Still open: selection, events,
      images and
      exports, hyperlinks, groups, merging and splitting cells, border transparency, and the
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
- [x] **P1** Summary Zoom creates a new overview slide before the first chosen slide, reuses
      existing sections, and starts new sections at the chosen slides.
- [x] **P1** Slide Zoom retains its destination and Section and Summary Zoom follow the beginning
      of their sections after slide reordering. A save/reopen test checks the original slide ID.
- [x] **P1** Zoom insertion offers Return to Zoom, duration and transparent thumbnails. Slide
      and Section Zoom accept a local cover image. The resulting options save in native PPTX.
- [x] **P1** The editor and live show refresh slide previews when destination artwork changes.
      Custom covers retain their embedded image.
- [x] **P1** Slide Zoom, Section Zoom and individual Summary Zoom tiles can change return
      behavior, duration and thumbnail transparency after insertion in the Format pane.
- [x] **P1** Browser saves refresh embedded Zoom thumbnails when their destination or format changes.
      Custom covers stay intact.
- [x] **P1** The Format pane can change or reset the cover image for a Slide or Section Zoom
      and for individual Summary Zoom tiles.
- [x] **P1** Insert > Cameo adds a live-feed picture with a saved poster and explicit local camera
      control on the editing and live presentation surfaces.
- [x] **P1** The Record tab inserts Cameo on the current slide or on all slides without one.
      Clear Timings removes timed advances on the chosen slides and preserves their effects.
- [x] **P1** The Record tab can record the camera and optional microphone into an embedded clip
      on the current slide. Reset to Cameo removes editor-recorded clips, keeping an existing
      Cameo or inserting a live placeholder when the slide lacks one.
- [ ] **P1** Slide-show narration, recording directly into a styled Cameo, native PowerPoint
      recording interoperability and Insert > Record Audio remain open.
- [x] **P1** Animation: a by-paragraph build (`sequence: 'byParagraph'`) is written the way
      PowerPoint writes it, one effect per first-level paragraph targeted with `p:txEl/p:pRg`
      (deeper paragraphs join the step above them), each waiting for its own click when the build
      starts On Click, with `p:bldP build="p"`. New timing trees, surgical saves of existing ones and
      shape-click or bookmark sequences all split the build; a retime keeps each step on its
      paragraphs and a text change rebuilds the steps. The Animation Pane reads such steps back as
      one row (2026-12-13). Evidence:
      `pptx/core/services/animation-write-paragraph-build.test.ts`,
      `pptx/__tests__/integration/by-paragraph-animation-save.test.ts`,
      `pptx/core/services/native-animation-paragraph-steps.test.ts`,
      `src/ui/src/pptx/render/controller/animation-pane-controller.test.ts`.
- [x] **P1** Animation: Effect Options directions for Split, Zoom, Blinds and the shape reveals,
      Color Typewriter, emphasis effects from the file's own behaviours, and Blink timing
      (2026-11-27).
- [x] **P1** Animation Painter (single use, locked with a double-click, Esc, one undo step per
      apply) and the ribbon's Start, Duration, Delay and Move Earlier/Later work in all five
      bindings through the shared controller (`render/controller/animation-painter-controller.ts`,
      `e2e/pptx/ribbon-animation-painter.spec.ts`).
- [x] **P1** Animation Painter and the Timing fields edit imported native effects, the Animation
      Pane chooses the effect Timing edits, and painting across slides keeps an embedded sound
      (2026-11-27).
- [x] **P2** Changing Start on an imported effect splits a click group (On Click in its middle
      moves the effect, its later With Previous siblings and the later wrappers to a new click) or
      merges one into the previous group (With or After Previous on its first effect), rebasing
      the moved offsets and recomputing After Previous starts, through save and reload
      (`native-animation-start-regroup.ts`, `native-animation-start-regroup.test.ts`, 2026-11-27).
- [ ] **P2** Start changes stay refused, with the reason in the Start field, for On Click and
      for the first effect of a triggered (interactive) sequence, for interactive sequences with
      more than one group or without the click group, wrapper, effect nesting, for nested
      `p:seq`/`p:excl` timing, wrappers or effects that start on a condition other than a delay,
      and After Previous after an effect whose length is not measurable (repeat until next click
      or end of slide). With and After Previous between the later effects of a triggered
      sequence's single group regroup like the main sequence
      (`native-animation-start-interactive.test.ts`); a second trigger click and nested
      containers are not guessed because no public source shows PowerPoint's structure for them.
- [x] **P1** Ink: Lasso, pen presets, Ink to Shape, Ink to Math, Ruler and Ink Replay
      (2026-11-27).
- [ ] **P2** Ink Replay's per-point timing is lost after PowerPoint desktop saves the file again.
- [x] **P1** Custom shows have editing operations (`editor/render/custom-show-operations`), the
      `manage_custom_shows` MCP and assistant tool, valid unsigned-int ids on save (with `p:showPr`
      and `ppaction://customshow` references remapped) and the Custom Shows dialog (New, Copy,
      Remove, two slide lists with Add, Remove, Move Up/Down, Show; the shared
      `createCustomShowsController`) in all five bindings, with unit tests and
      `e2e/pptx/custom-shows-dialog.spec.ts`.
- [x] **P1** `manage_sections` and `update_presentation_properties` persist through
      `saveDeckBytes`, including empty section lists, false slideshow flags and selecting an
      existing custom show with `showSlidesCustomShowId`. Deleting the selected show saves the
      switch back to all slides. Empty `present`, `browse` and `kiosk` elements also reload with
      their show type (`src/core/pptx/automation/__tests__/presentation-save.test.ts`).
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
- [x] **P1** Morph of elbow and curved connectors: the route is re-evaluated per frame from the
      interpolated box, signed flips and `adj` values at a constant stroke width, with no outline
      dissolve (`src/ui/src/pptx/render/morph-connector-carry.ts`); `curvedConnector3` to `5`
      follow the ECMA-376 definitions PowerPoint draws (a static export differs by under 0.05 %
      of the pixels, the earlier approximations by about 0.5 %).
- [x] **P2** Morph of a connector or line whose size changes a lot: PowerPoint grows each extent
      of the box ahead of its eased progress while the centre follows it exactly. Per axis,
      extent(p) = lerp + |delta| * hi / (hi + lo) * g * p * (1 - p), larger than the blend for
      grows and shrinks alike, with g = (1 - exp(-3.2 (r - 1))) * coupling(x), r = hi / lo (a 1.1x
      resize has none, 1.4x 70%, 2x 95%) and coupling = x^1.14 (x <= 1) or min(1, 1.1 / x^0.94)
      where x is the centre's travel over half the size change
      (`src/ui/src/pptx/render/morph-line-reach.ts`, fitted to 43 synthetic cases, 1.5 pt mean
      error against 40 pt; the earlier law was 4 pt off at 1.4x). Straight lines also follow it
      when rotated (PowerPoint blends the end points, so a pure turn shortens the chord and a
      turn while the centre moves is made up again; 2 to 3.5 pt on seven cases, one turn plus
      resize plus move case still 12 pt off), when their ends flip differently (the extent
      passes through zero and overshoots by hi * (r - 1) / (r - 1 + 0.56) * coupling, 1 to 5 pt
      on seven cases) and when two ends share a rotation. Freeform open paths and arcs do not
      overshoot in PowerPoint (measured linear). Elbow and curved connectors that turn or flip
      differently stay linear (not measured).
- [x] **P2** View > Notes Page shows each slide's picture above its editable notes on the notes
      page, laid out from the slide's own notes page or the notes master as in the notes PDF, in all
      five bindings (`src/ui/src/pptx/web-components/notes-page.ts`). View > Notes Master and
      Handout Master open the master view on their own page: placeholders, text, objects and
      background are edited with the ordinary canvas tools and saved, and a deck without the part
      gets PowerPoint's default placeholders, which the next save keeps
      (`render/master-view-pages.ts`, `auxiliary-master-defaults.ts`,
      `e2e/pptx/notes-page.spec.ts`, `e2e/pptx/master-views.spec.ts`, 2026-12-22).
- [ ] **P3** Notes Page view moves, sizes and deletes the pictures and shapes of one slide's notes
      page, places the slide picture and the notes, and adds text boxes; each is one undo step and is
      saved. The text of a box that came with the file, or that was saved and opened again, cannot be
      changed there, and tables, groups and charts are neither shown nor selectable. Pictures cannot
      be added, and the view has no zoom of its own. In a shared session the objects merge one by
      one, like those of a slide. When the notes part is not as this session last read it (another
      step of a save changed it), an object that was removed can stay in the file; a save warning
      says so (`SAVE_NOTES_OBJECTS_INCOMPLETE`). Of two objects with one id in a file, only the first
      can be changed; a change to the second is not saved. In a room made before notes objects were
      shared, two people who make the first such change at the same moment can lose one of them, and
      an older client that moves a slide drops its notes objects from the room. Master edits are not sent
      to the other people in a shared session; the Notes and Handout Master tabs have no Page
      Setup, Placeholders, Theme or Fonts groups.
- [ ] **P2** Slide Master edits (a shape moved, changed or deleted, a background) are on the undo list
      in all five bindings, one step per drag; an undone edit that was saved is written back, with
      the background's theme reference (`master-history.ts`, `master-part-background-cache.ts`).
      Inserting, renaming or deleting a master or layout is not an undo step. In a shared session
      Undo and Redo are off in every master view, with the reason on the buttons: master edits are
      not shared, so they cannot be undone there.
- [ ] **P3** Deleting a shape or a bookmark that started animations of other shapes: the save keeps
      those effects and starts them on a click, after the slide's other effects, with a warning
      (`SAVE_ANIMATION_TRIGGER_REMOVED`). What PowerPoint does instead is not measured.
- [ ] **P2** View >
      Color/Grayscale (Color, Grayscale, Black and White) is a viewer preference that applies the
      print filter to the slide and thumbnails of the editing view; PowerPoint's per-object
      Grayscale and Black and White settings (`bwMode`) are kept in the file but not applied to the
      view. The public documentation only names the eleven values (Gray, Light Gray, Inverse Gray
      and so on): it gives no shades and does not say how PowerPoint's separate Grayscale and Black
      and White choices share the one attribute, so this needs measured PowerPoint exports first
      (checked 2026-12-22). Also, the pane thumbnails following the mode is not documented by Microsoft.
- [ ] **P2** Designer, Rehearse with Coach, Keep Slides Updated and Media
      Controls are disabled in the ribbon. The file API reads and writes PowerPoint's Show Media
      Controls setting and preserves sibling show extensions; live transport is still open.
- [ ] **P2** Effect DAGs (`a:effectDag`) are painted as one effect list plus colour operations
      (`interpretDrawingEffectDag`, `src/core/drawingml/effect-dag.ts`): effects and colour operations
      inside `a:cont` and `a:blend` containers are found, `alphaModFix` and `alphaRepl` alpha
      multiplies, `clrRepl` paints the shape in its one colour, and the first of each list effect
      and colour operation is painted. Still approximated, and listed per shape in
      `effectDagApproximations`: sibling outputs are not composited separately, `a:alphaMod` masks
      are reduced to their alpha, non-`over` blends paint as `over`, `a:xfrm`/`a:relOff` are
      reported but not applied, and `a:effect` references, `a:fill`, `clrChange` and the alpha
      threshold operations are not painted. Compositing siblings, blends and offsets needs a filter
      graph per shape in place of the one effect list the model holds. The committed decks hold no
      effect DAG, so this is unit-tested against the schema (`effect-dag.test.ts`), not checked
      against PowerPoint output.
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
- [x] **P2** Sub-path shading (`lighten`, `lightenLess`, `darken`, `darkenLess`: can lid, cube,
      bevel, smiley eyes, ribbon folds, action-button glyphs) also applies under a gradient,
      pattern or picture fill, as a translucent white or black veil over the shaded sub-paths
      (`buildSubpathFillOverlay`, all five bindings). A `fill="none"` sub-path (the smiley's
      mouth) is still filled by the merged clip of a non-solid fill.
- [x] **P1** WordArt Transform: the closed-loop warps are drawn from PowerPoint's own geometry.
      Ring Inside and Ring Outside are two offset ellipses with the text run once round and the
      ink clipped to the ellipse of its band; Circle Pour is the box ellipse and its `adj2` scale
      (`drawingml/text-warp/closed-paths.ts`); Circle starts at the left tip and runs clockwise, so a
      centred line sits on the right (`text-warp-arch.ts`). Mean absolute diff vs PowerPoint on
      the synthetic deck fell from 25.7 and 30.8 (rings), 24.3 (Circle Pour) and 16.9 (Circle)
      to about 6, 6.5, 10 and 4.6.
- [x] **P1** WordArt Transform, start angle and fit: the start angle of Arch Up, Arch Down,
      Button and Circle only picks the half of the ellipse (90 to 269 degrees the upper half,
      otherwise the lower, turned half a turn so Arch Up reads upside down; Circle centres on the
      left tip from 0 to 179 degrees) and text longer than the arc (a long line, or a start angle
      near the flip, which leaves a short sweep) is scaled to fill it exactly
      (`text-warp-arch.ts`, `text-warp-arch-fit.ts`, `warpParagraphLayouts` in all five
      bindings). Further lines lie one line pitch (1.2 em) apart on concentric ellipses, the line
      nearest the box centre on the base path, not 0.7 scaled copies. The wave and pour presets
      name their first guide `adj1`: it was dropped on load, so Wave 4 and Double Wave ignored
      their amplitude (mean abs diff of the Double Wave and Wave 4 deck 8.27 to 2.81).
- [x] **P2** The opening preview of a large deck (first slide and thumbnails while it parses) drew
      once with whatever faces the page had, so host fonts still loading or a late webfont left it
      measured in a stand-in (#446). It does not wait for them, to keep the first paint immediate,
      and draws again when the faces settle (`onFontSetChange` in
      `src/ui/src/pptx/loader/progressive-slide-preview-view.ts`). Evidence: "draws the opening
      view again when the page fonts change" in `progressive-slide-preview.test.ts`.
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
- [x] **P2** Vector print drew symbol-font text (Wingdings bullets, Symbol runs) as the core
      `SvgExporter` wrote it, without the Unicode translation and bundled Noto Sans Symbols 2
      fallback the screen and the image exports use, so a device without the font printed the
      literal characters (a Wingdings square bullet as `§`, in the run's font even on Windows).
      The exporter now writes that text through the screen's own decisions
      (`symbolMarkerFallback`, `symbolTextFallback`, `withSymbolFallbackFamily` in
      `ooxml-core/text`), and the vector print document carries the fallback rule when a page
      names its family. Text in an `a:sym` face (`symbolFont`) is drawn in that face too: the
      exporter splits each run by script as the screen does (`segmentByFont` in `ooxml-core/text`),
      so the symbol-range characters take the `a:sym` font (and `a:ea` and `a:cs` the East Asian and
      complex-script ones), then the symbol fallback applies to them. Evidence: "a:sym runs" in
      `SvgExporter.symbol.test.ts` and "prints a:sym text in its symbol face" in `print-job.spec.ts`.
- [x] **P2** The SVG export (and so vector print, Zoom previews and the CLI) drew every bullet
      at its first run's size, colour and typeface: `a:buSzPct`, `a:buSzPts`, `a:buClr` and `a:buFont`
      were ignored, and `a:buClrTx` and `a:buFontTx` had nothing to follow. The exporter now gives each
      marker its own size (`bulletMarkerFontSize`, shared with the screen), colour and typeface, or the
      first run's when the bullet follows the text. The shared size also fixes `a:buSzPts` on screen:
      it is points, and was painted as px (a 20 pt bullet drew 25% small). Evidence:
      "bullet markers" in `SvgExporter.bullets.test.ts`, `bulletMarkerFontSize` in
      `bullet-list.test.ts`, and "prints a bullet at its own size" in `print-job.spec.ts`.
- [x] **P2** A slide saved as an SVG file carried no symbol face, so on another machine the Unicode
      equivalents of Wingdings, Symbol and Webdings text fell to that machine's fonts. The bindings' SVG
      file functions (`exportSlideToSvgBlob`, `exportAllSlidesToSvgBlobs`, `exportSlideAsSvg`, now in
      all five bindings) embed the bundled face as an inline `data:` rule (about 100 KB, the whole
      subset) through the shared `svgFileBlob` of `ooxml-ui/pptx`, only when the slide names the family,
      with `embedSymbolFallback: false` to leave it out. Evidence: "SVG file symbol face" in each
      binding's `export-svg-symbol-face.test.ts` and `svg-file.test.ts`. SVG strings (CLI, MCP) do not
      carry it.
- [x] **P2** WordArt warps kept a removed host font's outlines until the page reloaded, and a new
      file for a face the outline cache already held did not repaint them (#446). The host fonts
      now swap their files in `GlyphOutlineFontCache` on every change (`unregisterFontBytes`,
      `notifyFontsChanged`), which every binding repaints from. A file two viewers share leaves
      with the last owner, and a face's embedded deck font comes back when its last host file
      leaves. Evidence: "drops a removed face and picks up a new one, and repaints the glyphs" and
      "keeps a file two viewers share until the last of them lets it go" in
      `src/ui/src/pptx/render/host-fonts-controller.test.ts`, and the fallback cases in
      `text-warp-outline-font-cache.test.ts`.

- [x] **P2** PowerPoint PDF export scales custom geometry paths into their shape bounds and draws
      rounded rectangles with their authored adjustment (#666, #673). Slide backgrounds and shape
      fills use repeating DrawingML pattern tiles, and outer shadows with offset and blur draw
      behind the shape (#669, #672). Scaled or skewed outer shadows are reported as omitted.
      Evidence: `pptx/pdf-export/shape-issue-fixtures.test.ts` and the PowerPoint PDFs on the issues.
- [x] **P2** PowerPoint PDF text export uses run tracking, an 18 pt last-resort size, authored line
      and paragraph spacing, and hanging indents (#658, #667, #668, #670, #671). It draws the original
      symbol bullet glyph when the specified font is supplied (#674). Evidence:
      `pptx/pdf-export/text-issues.test.ts` and the PowerPoint PDFs on the issues.

- [x] **P2** PowerPoint PDF chart export preserves automatic chart-area transparency, axis number
      formats, supported bar/line/area combination groups and secondary axes, data-label formats
      and styles, doughnut hole sizes, authored line widths, and scatter coordinates and marker-only
      mode (#659–#665). Evidence: `pptx/pdf-export/chart-issue-attachments.test.ts` and the
      PowerPoint PDFs on the issues.

### Ribbon

- [x] **P1** Insert WordArt creates editable text with a preset from the WordArt Styles gallery.
- [x] **P1** Formatting while PowerPoint text is being typed keeps the typed text in all five
      bindings (Ctrl+B/I/U, Clear Formatting, size, alignment, the Home tab and the Format pane) and,
      with characters selected, formats only those; alignment and text direction reach the selected
      paragraphs. A loaded paragraph is saved with the edited keys only, next to what its own
      `a:pPr` declares, and gets nothing from its neighbours. Text deleted after a format stays
      deleted, an open editor shows an undo or a change from outside, and a format waits for an IME
      composition to end, unless its box is left first. Escape keeps the text and its formatting (`live-text-format.test.ts`,
      `live-text-session.test.ts`, `text-style-scope-roundtrip.test.ts`,
      `e2e/pptx/inline-edit-formatting.spec.ts`, `e2e/pptx/table-cell-rich-edit.spec.ts`). IME is
      tested with Chromium's composition events, not with a native input method.
- [x] **P2** With PowerPoint text selected or a caret in one paragraph, indent, spacing and
      alignment change only the selected paragraphs or the one holding the caret, in all five
      viewers and in plain and list text (`applyTextStyleUpdate` with a paragraph range,
      `src/ui/src/pptx/render/inline-paragraph-range.ts`). Evidence:
      `live-paragraph-format.test.ts`, "saves and reloads an indent and spacing of one paragraph"
      in `text-style-scope-roundtrip.test.ts`, and "indent and alignment change only the paragraph
      that holds the caret" in `e2e/pptx/inline-edit-formatting.spec.ts`.
- [ ] **P3** While a PowerPoint text box is being edited, an indent, spacing or alignment given to one
      paragraph is drawn at once (the open editor becomes the one that draws paragraphs,
      `inline-list-seed.ts`), the ribbon and the Format pane show the format of the caret's or the
      selected paragraphs and nothing where they disagree (`live-paragraph-state.ts`), an indent
      step moves each paragraph from its own indent (`paragraph-indent-step.ts`), and a paragraph
      started with Enter takes the level, indent, spacing and alignment of the one it was opened from
      (`remap-text.ts`). When a deletion runs from the start of one paragraph to the start of a later
      one, the later paragraph keeps its own format (`inline-list-deletion.ts`; "inline first
      paragraph deletion" in `e2e/pptx/desktop-manipulation.spec.ts`, all five bindings). Open:
      clicking into a field of the Format pane ends the text edit, so its paragraph fields then
      change the whole box; use the ribbon for one paragraph. Dragging a whole paragraph to
      another place in the same box adds a block the list editor does not know: from reading the
      code, paragraph formats then stop being drawn until the edit ends, and in a shared deck the
      edit is cancelled (not tried yet).
- [x] **P2** A format chosen during an IME composition in a bulleted PowerPoint text box is applied
      when the composition ends, as in a plain one (`src/ui/src/pptx/render/inline-composition.ts`,
      `inline-composition.test.ts`, "a format waits for an IME composition to end" in
      `e2e/pptx/inline-edit-formatting.spec.ts`).
- [x] **P2** In the vanilla PowerPoint viewer, the click on another shape that ends an edit with
      newly typed text selects that shape ("the click on another shape that ends the edit selects
      that shape" in `e2e/pptx/inline-edit-formatting.spec.ts`).
- [x] **P1** Insert > Text Box opens a focused, empty inline editor in all five bindings
      (`e2e/pptx/ribbon-insert-migration.spec.ts`).
- [x] **P1** Insert > Text Box > Draw Text Box lets users drag on a slide or click to place a
      box in all five viewers. Escape cancels the preview. The new editor takes focus and the
      drawn bounds survive save and reopen (`e2e/pptx/ribbon-insert-migration.spec.ts`).
- [x] **P1** The phone Insert sheet opens WordArt, Icons, Symbol, Slide Zoom, Section Zoom and
      Summary Zoom in all five bindings. Cancel returns to the sheet and a successful insert
      closes it. Shapes preserves the preset picked on the phone.
- [x] **P1** Insert Symbol uses the common Unicode gallery or a character code at an active
      text caret, or creates a text box when no text edit is active.
      The gallery also browses Unicode equivalents for the five bundled legacy font mappings.
      Browsing arbitrary installed fonts remains open.
- [x] **P1** PowerPoint View > Zoom sets a preset or a custom percentage and restores Fit.
      The dialog uses the editor's existing fit-relative zoom scale.
- [x] **P1** PowerPoint Insert > 3D Models accepts a local self-contained GLB 2.0 with a poster
      fallback. Insert > Object embeds an existing DOCX, XLSX or PPTX as a file icon.
- [ ] **P1** PowerPoint Insert still lacks stock 3D assets, other 3D formats, desktop OLE activation,
      Create New, link-to-file, live previews of newly inserted objects.
- [x] **P1** Insert Microsoft Forms response links in PowerPoint and Excel, and open the response
      form on demand during a PowerPoint slide show.
- [ ] **P1** Native embedded Forms objects and signed-in Forms management in PowerPoint, and
      Microsoft 365 workbook response synchronization in Excel.
- [x] **P1** In Word, Excel and PowerPoint, Get Add-ins installs from the host catalog and opens
      Microsoft Marketplace for browsing. My Add-ins opens installed tabs and removes catalog
      add-ins when enabled by the host.
- [x] **P1** Word, Excel and PowerPoint install add-in-only XML manifests, unified JSON manifests
      and .zip app packages after a consent step, and keep them in the suite's and demos' profile
      preferences (session memory elsewhere). When the host turns the runtime on, enforces a frame
      policy and approves publisher origins, supported custom ribbon commands open sandboxed task
      panes; Word and Excel get a text selection bridge. Hosts can resolve Marketplace links or
      asset ids to packages; the Store stays hidden unless a host links a marketplace.
- [x] **P1** Home: the header Comments button toggles a docked Comments task pane (the slide
      keeps at least 320px), Drawing > Arrange is a vertical menu with Order, Group, Position, Align
      and Rotate, and the Selection Pane docks as a task pane, in all five bindings (2026-11-27).
- [x] **P1** Get Add-ins opens the shared Office Add-ins dialog in Word, Excel, PowerPoint and
      Visio: My Add-ins, admin-managed entries and Upload My Add-in with a consent step. The Store
      pivot appears only when the host links a marketplace (2026-11-27).
- [x] **P1** Options > Add-ins opens the same Office Add-ins manager in Word, Excel, PowerPoint
      and Visio. Trust Center reports the editor's VBA consent policy where a macro session is
      available, including when the host has turned macros off (2026-12-07).
- [ ] **P1** Still open: the CDN Office.js script (the bridge is a custom protocol), requirement
      sets beyond Selection and TextCoercion 1.1 in the bridge (the headless PowerPoint object model
      reports `PowerPointApi` 1.1 when its host creates presentations; 1.2 waits for inserting
      slides from decks of another size, with embedded fonts or custom table styles), a PowerPoint selection bridge, ExecuteFunction
      (function commands), commands placed on built-in Office tabs, identity and SSO, content
      add-ins, and full XSD and JSON Schema validation (see `docs/suite/office-addins-plan.md`).
- [x] **P1** Video Format, Audio Format, Playback and SmartArt Format tabs (2026-11-27).
- [x] **P2** Shape Format > Size edits Height and Width in slide pixels for a selected shape or
      text box and preserves authored resize and aspect locks. The shared controls serve all five
      bindings; `e2e/pptx/ribbon-contextual-migration.spec.ts` saves and reopens the resized shape.
- [ ] **P2** SmartArt Format's shape and style galleries are disabled, with a reason, for diagrams
      without editable drawing shapes: a file whose diagram has no drawing part would lose the
      change, since saving updates that part but does not add one.
- [ ] **P3** An equation in the speaker notes stays in the file when the text around it is edited
      (`runtime/paragraph-equation.ts`), but the notes editors show it as `[Equation]` and cannot
      change it. In a shared session an equation a co-author sent is saved without what is
      not part of an equation (`src/core/math/plain-equation.ts`); the room keeps it whole.
- [ ] **P2** Pasting a slide with speaker notes into another PowerPoint deck that has a notes master
      gives the pasted notes that deck's notes master, since a presentation has one
      (`import-slide-package.ts`). Not yet confirmed in a test run or in PowerPoint.
- [ ] **P1** Picture Format: Compress, Change Picture, Reset Picture (and size), Picture Border,
      Alt Text and Arrange work in all five bindings (`e2e/pptx/picture-format-commands.spec.ts`);
      Picture Layout converts the selected pictures into one of the built-in picture SmartArt
      layouts in the shared SmartArt picker, saved with the built-in layout definition and the
      pictures in its placeholders (`picture-layout.ts`, `picture-layout-dialog.ts`, lazy with the
      layout library, 2026-11-27). Change Picture also takes GIF (kept, so
      it still moves), WebP and BMP (saved as PNG; an animated WebP becomes its first frame), and
      Reset Picture & Size measures them (`drawingml/plain-raster-header.ts`,
      `picture-plain-raster.ts`). Open: SVG, EMF, WMF and TIFF for Change Picture and Reset Picture
      & Size, formats other than PNG and JPEG for Compress and Remove Background; Picture Layout has no live hover preview on the slide and picks the
      layout in a dialog rather than a ribbon dropdown.
- [x] **P1** SmartArt Design: Text Pane, Promote, Demote, Right to Left, Move Up, Move Down and
      Convert (to shapes) are enabled and wired across all five bindings
      (`ribbon-galleries/smartart-commands.ts`, `smartart-layout.ts`, `smartart-commands.test.ts`
      and per-binding ribbon gallery regressions).
- [x] **P2** Table Design > Effects (Cell Bevel, outer Shadow, Reflection), Draw Borders > Draw
      Table and Eraser on the slide with the pen, and Table Layout > Table Size (Height, Width, Lock
      Aspect Ratio) and Arrange work in all five bindings, one undo step each, and save
      (`editor/render/table-draw.ts`, `table-size.ts`, `table-cell-3d-save.ts`,
      `table-draw-size-effects-roundtrip.test.ts`, `ribbon-galleries/table-draw-galleries.ts`,
      `table-effects-gallery.ts`, `dom/table-draw-tool.ts`, `e2e/pptx/table-layout-tab.spec.ts`).
      A table frame made wider or narrower now also saves its column widths, which PowerPoint sizes
      the table by. (Select, with Cell, Column, Row and Table, and View Gridlines are done: Select sets the cell
      selection the other Table Layout commands act on, and View Gridlines is a viewer preference,
      off by default, that draws dashed cell outlines in the editing canvas only and never reaches
      the file, an export, a print or the slide show; `ribbon-galleries/table-select-gallery.ts`,
      `table-view-options.ts`, `e2e/pptx/table-select-gridlines-align-text.spec.ts`.)
- [ ] **P3** Table drawing and effects still missing: a new table drawn as a rectangle with Draw
      Table (use Insert > Table), inner and perspective shadows in Table Design > Effects (one that
      a file has is kept but not drawn), and a table's reflection in Firefox, which has no
      `-webkit-box-reflect`. Erasing an edge whose two cells do not form a rectangle only removes
      its line; what PowerPoint does there is not measured.
- [x] **P2** Table Design > Shading fills the selected cells, or the whole table, with a theme
      colour (stored as the scheme reference with its lighter or darker step, so it follows a
      theme change), one of Office's ten Standard Colors, or No Fill, which writes an explicit
      `a:noFill` (`ribbon-galleries/table-shading-gallery.ts`, `table-shading-gallery.test.ts`,
      `table-cell-shading-edit.test.ts`, `e2e/pptx/table-layout-tab.spec.ts`). A cell's own No
      Fill now hides the table style's band and emphasis fill on the slide, as in PowerPoint
      (`table-cell-css.test.ts`). More Fill Colors (the browser's colour dialog), Eyedropper and
      a Recent Colors row (the viewer's MRU list, which a More Fill Colors or Eyedropper pick
      joins) share one colour picker with Pen Color in all five bindings
      (`ribbon-galleries/gallery-colour-sections.ts`, `src/ui/src/ribbon/gallery-footer-input.test.ts`).
- [ ] **P3** Table Design > Shading lacks PowerPoint's Picture, Texture and Table Background
      entries (a picture fill a file has is kept). Gradient has light and dark variations of the
      cell's colour in PowerPoint's directions, saved with their theme colours
      (`ribbon-galleries/table-shading-gradients.ts`, `table-cell-gradient.ts`); how light and dark
      they are is not measured, and More Gradients is the Inspector's gradient fill. Its Eyedropper
      needs the browser's EyeDropper API (Chromium) and is left out elsewhere; the pointer-sampling
      fallback of View > Eyedropper is not offered there, and PowerPoint's More Colors dialog
      (Standard and Custom tabs, transparency) is the browser's colour dialog.
- [x] **P3** The Standard Colors row of every PowerPoint colour picker (font colour, highlight,
      Draw pens, the Inspector's swatches, Shading, Pen Color) is Office's Dark Red to Purple row:
      `OFFICE_COLOR_SWATCHES` (`src/ui/src/form/color-swatches.ts`) is built from
      `OFFICE_STANDARD_COLORS` in `ooxml-core/color`, the one list Word, Excel and Visio show
      through `office-ui-color-grid` (`src/ui/src/form/color-swatches.test.ts`).
- [x] **P2** Table Design > Borders offers PowerPoint's twelve choices (No Border, All, Outside,
      Inside, Top, Bottom, Left, Right, Inside Horizontal, Inside Vertical, Diagonal Down and Up)
      on the selected cell range or the whole table; an outside edge is also written on the
      neighbouring cell (`ribbon-galleries/table-borders-gallery.ts`,
      `table-borders-gallery.test.ts`, `e2e/pptx/table-layout-tab.spec.ts`). Saving now drops a
      diagonal that No Border removed (`table-cell-borders-edit.test.ts`).
- [x] **P3** Table Design > Borders draws with the Draw Borders pen: Table Design > Draw Borders
      has Pen Style (PowerPoint's eight dashes), Pen Weight (1/4 to 6 pt) and Pen Color (the
      shared colour picker), one pen per viewer in all five bindings. An entry whose edges the
      selection carries shows as chosen and picking it again removes them, and the choices show as
      a labelled list (`ribbon-galleries/table-pen-galleries.ts`, `table-border-pen.ts`,
      `table-borders-gallery.test.ts`, `table-pen-galleries.test.ts`,
      `e2e/pptx/table-layout-tab.spec.ts`). Only the cell's own lines count as drawn (a table
      style's lines do not), a diagonal keeps no dash (the cell model has none), and a theme pen
      colour is saved as plain sRGB.
- [x] **P2** Table Layout > Properties changes the whole table's horizontal alignment for
      editable rectangular tables. Center and right ignore the stored left indent; Left uses it
      again. Unedited logical alignment and other table properties survive export
      (`src/ui/src/docx/table-properties.test.ts`, measured in Word 16).
- [x] **P2** Word Table Layout > Properties edits the whole table's signed left indent in inches
      when aligned left. A centered or right-aligned table keeps its stored indent. Word 16
      uses signed twips for the negative indent and does not change the column widths
      (`e2e/docx/table-properties.spec.ts`, `src/ui/src/docx/table-properties.test.ts`).
- [x] **P2** Table Layout > Cell Margins is a drop-down with Normal, None, Narrow and Wide on the
      selected cells or the whole table (`ribbon-galleries/table-cell-margins-gallery.ts`,
      `table-layout-commands.test.ts`, `e2e/pptx/table-layout-tab.spec.ts`). Normal clears the
      margins, and saving now drops the cleared `a:tcPr` margin and `vert` attributes
      (`table-cell-margins-edit.test.ts`).
- [x] **P3** Table Layout > Cell Margins: Narrow is 0.05 inch (3.6 pt) on each side, as
      confirmed by [Microsoft's Office Fluent UI team](https://github.com/OfficeDev/office-fluent-ui-command-identifiers/issues/17).
      The package round-trip test checks all four cell margin attributes at 45720 EMU.
- [ ] **P3** Table Layout > Cell Margins: compare the viewer's Wide preset (0.1 inch on every
      side) with a table PowerPoint saves with Wide selected. Custom Margins stays in the Inspector.
- [x] **P2** Ribbon Display Options (Always show Ribbon, Show tabs only, Full-screen mode,
      Ctrl+F1, double click on a tab) and Options > General > "Collapse the ribbon
      automatically", in all five bindings on the shared `createRibbonDisplayController`.
- [x] **P2** Options > General > "Collapse the search box by default" collapses the title-bar
      search box to an expandable icon toggle (`office-ui-title-bar`, `buildTitleBarState`) in
      all five bindings and updates live when toggled (`title-bar.test.ts` and per-binding tests).
- [x] **P2** Ribbon Display Options includes the fourth menu entry (Show/Hide Quick Access
      Toolbar, synchronized with Options > Quick Access Toolbar in all six locales) and dismisses
      the peeked ribbon after executing a command as well as on outside press or Escape, in all
      five bindings (`src/ui/src/pptx/render/ribbon-display.ts`, `ribbon-display.test.ts` and
      per-binding regressions).
- [x] **P2** Home > Convert to SmartArt turns the selected text box's paragraphs, with their levels,
      into one of the 105 built-in SmartArt layouts that draw such text well, in the text box's place
      and as one undo step, in all five bindings; the diagram saves with its built-in layout
      definition and reopens (`ribbon-galleries/convert-to-smartart-gallery.ts`,
      `smartart-builtin-layouts/text-layout.test.ts`, `e2e/pptx/convert-to-smartart.spec.ts`,
      2026-12-22).
- [ ] **P2** Convert to SmartArt leaves out 71 of the 176 built-in layouts, because the layout
      engine loses, covers, cuts off or shrinks an item of a plain or a two-level list in them
      (`text-layout-offer.ts`; `text-layout-drawing.test.ts` measures every layout and fails when
      the list is out of date). They can still be picked in SmartArt Design > Layouts, where they
      draw with those faults: Accent Process, Accented Picture, Alternating Picture Circles, Arrow
      Ribbon, Ascending Picture Accent Process, Balance, Basic Radial, Captioned Pictures, Chevron
      List, Circle Accent Timeline, Circle Process, Circle Relationship, Circular Picture Callout,
      Continuous Arrow Process, Converging Arrows, Converging Radial, Counterbalance Arrows, Cycle
      Matrix, Descending Block List, Descending Process, Detailed Process, Diverging Arrows,
      Diverging Radial, Funnel, Gear, Grouped List, Hexagon Radial, Horizontal Action List,
      Horizontal Labeled Hierarchy, Horizontal Multi-Level Hierarchy, Icon Circle Label List,
      Increasing Arrows Process, Lined List, Meet The Team, Meet The Team Oval, Name and Title
      Organization Chart, Nested Target, Numbered Linear Arrow Process, Opposing Arrows, Opposing
      Ideas, Phased Process, Picture Accent Blocks, Picture Accent List, Picture Frame, Picture
      Grid, Picture Lineup, Picture Organization Chart, Pie Process, Plus and Minus, Radial Cluster,
      Radial Cycle, Radial List, Radial Picture List, Radial Venn, Reverse List, Segmented Process,
      Snapshot Picture List, Spiral Picture, Stacked List, Stacked Venn, Tabbed Arc, Table List,
      Target List, Theme Picture Alternating Accent, Theme Picture Grid, Titled Matrix, Vertical
      Action List, Vertical Box List, Vertical Bracket List, Vertical Chevron List, Vertical Circle
      List. The picker's tiles show a drawing of the category, not of the layout. A text box much
      smaller than 640 by 360 pixels, or a longer list, can still give very small words.
- [ ] **P3** Convert to SmartArt keeps the words' own bold, italic, underline, strikethrough,
      superscript and subscript, and colour (`smartart-builtin-layouts/text-runs.ts`), but not
      their links (the picker says when links go), fonts and sizes, nor the text box's own fill and
      outline. A text box with an equation or more than 300 paragraphs is refused.
      PowerPoint's short gallery in front of the full picker is not offered. The diagram keeps
      the text box's name, alternative text, click action, content placeholder and animations (a
      build by paragraph becomes one effect). Text inside a group is not converted, and a threaded
      comment anchored to the text box stays on the slide with its anchor still naming a shape.
- [ ] **P2** Review: Restrict Permission, and Mark All as Read: a file has no read state, and which
      comments PowerPoint shows as new, and where it remembers that, is not documented and needs
      measuring. (Hide Ink hides ink on the editing canvas only; a slide show, an export and the
      thumbnails keep it, and its Delete All Ink menu is not there. Thesaurus and Translate need
      a host's proofing provider, see the shared Proofing line.) (Home > Align Text is done: Top, Middle and Bottom,
      each plain or centred, written as `a:bodyPr` `anchor` and `anchorCtr` on shapes and as
      `a:tcPr` `anchor` and `anchorCtr` on the selected table cells, in all five bindings;
      `ribbon-galleries/align-text-gallery.ts`.)

## Visio

The target is current Microsoft 365 Visio (ribbon, tabs and behaviour, decided 2026-10-30); the
installed Visio 16 build is used to check that saved files open without repair.

### File format and model

- [x] **P0** Formula dependencies the evaluator cannot follow no longer refuse a recalculation
      (`recalculateVisioCells`, `follow` mode of `edit-recalculate-index.ts`): a computed `INDIRECT`
      and `EVALCELL` are resolved while evaluating (cycle-protected, treated as reached by any edit
      on their page), `DEPENDSON` names its dependencies, a function the evaluator cannot run
      (unknown functions, `SetAtRef`, `Font`, `ThemeVal`, `ContainerSheetRef`...) keeps the cached
      value and is reported as `FORMULA_STALE`, and cells of grouped, instanced or connected shapes
      are read as inputs when the edit does not reach them. Still refused: a formula that does
      not parse, drawn `Polyline`/`NURBS` data (a stale outline would be drawn), an edit that itself
      reaches a grouped or inherited cell, a read of a cell that only the master defines
      (`F="Inh"` or no local cell), and an `INDIRECT` target that does not exist.
- [ ] **P1** Formulas that still stop an edit. A move or resize of an ordinary page shape replaces
      the formula of its pin or size as Visio does, stencil drawings with many instances no longer
      exhaust the master proof, and fill and line edits pass container and list lookups that name
      their cells (`edit-replaced-formulas.test.ts`, `edit-formatting-lookups.test.ts`,
      `edit-master-review.test.ts`). A move, resize or rotation of an
      ordinary page shape also writes into the formulas that take the value: the first argument of a
      `BOUND` that is the whole formula, with its limits applied, and the cell a `SETATREF` names,
      through its `SETATREFEVAL` expression when it has one (`edit-formula-writer.ts`, the recorded
      Visio 16 results in `edit-replaced-formulas.test.ts`).
      Open: a `SETATREF` to another shape, to a guarded, limited or redirected cell, with an
      expression that is not evaluated first, or used twice in one formula is refused, as are both
      functions on a stencil shape, a line or a group, on a local pin, on a flip, and in a container
      or list that the editor moves itself; limits that hold the pin of a handle resize away from
      its anchor are refused (not recorded from Visio); a resize is refused when a size, pin or local pin that keeps its formula
      cannot be proven to still hold (`edit-resize-paths.test.ts`); format, style and page-size edits still refuse a cell whose own formula reads
      other cells or is dynamic (`edit-formatting-cell-admission.ts`, `edit-style-admission.ts`,
      `edit-page-size.ts`); a line weight or other cell that a `CONTAINERSHEETREF(...)!` formula
      names is refused instead of recalculated, and so is a fill or line that another part of the
      stencil shape copies (such as a frame or lane in chart styles other than 1 to 3); moving the
      swimlane list or phase list of a cross-functional flowchart is refused because a formula may
      read its master pin (`edit-master-move.ts`); resizing refuses stencil geometry it cannot
      evaluate; an axis that a move leaves in place keeps its formula, where `SetCenter` drops it;
      and a cache kept with `FORMULA_STALE` stays out of date until Visio recalculates.
      A cell that only the master defines is read as an input (`edit-recalculate-inherited.ts`), but
      one the edit changes, or whose master formula names another sheet, still refuses the edit.
- [x] **P1** `.vsdm`, `.vstx` and `.vstm` open as drawings and `.vssm` for its masters; an edit
      keeps the VBA project byte for byte, saves a template as a drawing and removes a
      standard signature with a notice (`package-kind.ts`, `package-kinds.test.ts`).
- [x] **P1** A signed drawing shows its verified signature state (signed, signer not verified,
      invalid, not verified) in the status bar, a load notice and File > Info, translated, and is
      never called signed unless the signature verifies
      (`src/ui/src/visio/signature-status.test.ts`). The viewer does not sign drawings.
- [x] **P1** Save as template (`.vsdx` to `.vstx` and `.vsdm` to `.vstm`) and removal of
      non-standard signature relationships on edit are covered by `visio/package-kinds.test.ts`.
      [Visio 16 reopened both edited macro-enabled files](../visio/parity.md) with the original
      VBA project intact. Undeclared VBA remains refused.
- [ ] **P1** Legacy `.vsd` is preview only (no groups, masters, styles, connections, layers or
      text formats; no conversion or editing). `.vdx` opens as a read-only preview
      (`src/core/visio/load/vdx.ts`): it is converted to a temporary package with its pages,
      masters, style sheets, layers, connection points, groups, connects, text and bitmaps, from
      stored values, with a `legacy-vdx-preview` notice; it cannot be edited or saved, and
      embedded objects other than bitmaps and the VBA project stay in the original file. The Open
      dialog does not offer `.vss` and `.vst`.
- [x] **P1** New Stencil, Add to My Shapes, Edit Stencil (add, rename, delete with confirmation,
      undo) and Save Stencil write `.vssx` packages with master ShapeSheets, connection points
      and icons that Visio 16 opens for editing (`src/core/visio/stencil-editor.ts`, 2026-11-26).
- [x] **P1** Edit Master changes a master's default text, size, fill, line and text formatting
      (colour, size, bold, italic, underline, alignment) in one dialog: in a stencil the master is
      saved with a new UniqueID, cells computed as a ratio of its size follow a resize; on a
      drawing's Document Stencil the master changes and every instance shows it where it inherits
      the cell, keeping its own formatting, as Visio does (`visio/master-format.ts`,
      `edit-document-master.ts`, `src/ui/src/visio/stencil-master-dialog.ts`). Built-in masters
      carry Visio's own ShapeSheet behaviours where Visio 16's stencils have them (read over the
      documented object model): the control handle of Triangle, Right triangle, Parallelogram,
      Trapezoid and Chevron driving their outline through Geometry formulas, and on the Basic
      Flowchart masters User.DefaultWidth/DefaultHeight with the Set to Default Size action
      (`visio/stencil-master-behaviours.ts`). These stencils have no smart tags.
- [ ] **P1** Edit Master changes a group or a selected member's text and formatting. Supported
      top-level instances follow a master resize, including their glued endpoints. Adding a
      supported instance as a new master merges local overrides into its template. Native reopen,
      editing geometry in a drawing window, resizing individual members and resizing nested
      instances remain open. Built-in masters lack Visio's Resize with Text and Properties actions, the Subprocess, Can,
      Cube, Cross and rounded-rectangle handles and the Off-page reference appearance actions.
- [x] **P1** Controls, Actions, User-defined and Scratch cells and tab stops are in the model
      (`controls`, `actions`, `userCells`, `scratch`, paragraph `tabs`). Control handles are drawn
      yellow on a selected shape and dragging one writes `Controls.Row_N.X/Y` as Visio does and
      recomputes the dependent geometry (matched to Visio 16 for the Basic Shapes Can,
      Parallelogram, Trapezoid, Chevron, Cube and Cone). Actions list in the shape context menu and
      run when they are `SETF(GetRef(cell), value)` on the shape's own cells. Still open: User and
      Scratch cells have no editor; actions that call other functions (RUNADDON, OPENFILE, DOCMD)
      are shown disabled with the reason; a Menu text is refreshed after a run only when it is an
      `IF`/`&` of strings; handles locked by XCon/YCon or driven by a formula such as
      `Width*0.5+User.Offset` cannot be moved; geometry updates on release, not during the drag;
      tab stops read the `Position<n>`/`Alignment<n>` cells that Visio 16 saves; the alignment
      codes (0 left, 1 centre, 2 right, 3 decimal), the 0.5 in default steps and the stop origin
      were measured against Visio 16's SVG export of injected Tabs rows, and the layout (left,
      centred and right-aligned lines; the PDF export too) and a Text dialog Tabs tab that writes
      the stops match them. Still open: justified, distributed and right-to-left lines with tabs,
      stops relative to a paragraph's left indent, `tp` rows above 0 (not seen in any Visio file)
      and what Visio writes for a single stop (it ignored the alignment of a one-pair row we
      injected, so the editor writes two pairs).
- [x] **P1** Insert > Container creates horizontal and vertical lists and arranges selected shapes
      in reading order. Visio 16 reopened the saved files and reported the same members and
      reverse links for containers (`DEPENDSON` kinds 1 and 4) and lists (2 and 5).
      Dragging updates list order and membership, subject to locks (`edit-ordered-list.test.ts`).
- [ ] **P1** List items snap into place after a drag: members follow the list's
      direction, alignment, spacing and margin (`edit-list-reflow.ts`, `edit-ordered-list.test.ts`)
      in the same undo step, glued connectors follow, and the list grows or fits as its resize
      setting says. Locked or turned lists, and lists whose members are turned, nested containers,
      or refused by the move rules (locks, formulas), only change order and membership. Lists and
      containers with required or excluded categories are edited like any other, and a shape joins
      only when its own or its master's categories meet them
      ([Microsoft's description](https://techcommunity.microsoft.com/blog/microsoft_365blog/custom-containers-lists-and-callouts-in-visio-2010/237586);
      `container-categories.test.ts`). Shapes that are members
      already stay. Open: a shape a list keeps out as an item could still become a container member
      of it in Visio, and here it joins neither way; categories that differ only in case are
      refused, since the comparison is not documented; a locked list without `msvSDListNoReorder`
      keeps its order here.
- [x] **P1** Data linking stores a data connection (`connections.xml`), the command and the primary key;
      refresh matches rows by the key column and reports shapes whose row vanished
      (`data-connections.ts`, `data-refresh.ts`). Visio does not yet refresh from the
      source itself: the connection names the file, not its folder.
- [x] **P1** Insert > Pictures and drops admit static SVG (an allowlist: no scripts, events or
      external references), BMP, TIFF (decoded for display) and bounded classic EMF
      (`visio/edit-picture-formats.test.ts`, `e2e/visio/picture-format-insertion.spec.ts`, the
      security corpus); desktop Visio 16 reopens the BMP, TIFF and EMF pictures.
- [x] **P1** Embedded OLE objects (Insert > Object in Visio: other Office files, packages, binary
      OLE containers) are drawn from the picture saved with them (an `image` relationship of the
      embedded part: EMF through the metafile path, PNG, JPEG, GIF, BMP or TIFF), as an icon or
      as content, whichever was stored, and every edit keeps the embedding and its preview byte for
      byte. An embedded Word, Excel, PowerPoint or Visio file opens on double-click or the shape
      menu's Open Object: the cancelable `file-command` event `openEmbeddedDocument` lets a host
      open it (the Office suite opens it in its editor), else it downloads. Binary OLE containers,
      macro-enabled documents, non-ZIP payloads and linked objects are refused with the reason
      (`visio/ole-object.ts`, `ole-object.test.ts`, security corpus `visio-ole-objects.ts`).
- [ ] **P1** Visio Insert > Object now embeds a local macro-free DOCX, XLSX or PPTX as an
      icon. The suite saves edits back to a direct attachment in the same drawing revision.
      Missing or unsupported previews use a file icon. Native reopen and edit-back remain
      unverified. In-place activation, Convert, links, binary OLE editing and WMF previews
      remain open. Desktop
      Visio 16 shows an inserted SVG blank (also with the documented fallback picture). EMF
      conversion covers classic vector records only, BMP uncompressed and bitfield scanlines, and
      TIFF single-image strips.
- [ ] **P1** Bevel and 3-D rotation are approximations, not Visio's renderer. Perspective
      foreshortening (camera distance fitted to Visio 16 renders), extrusion (flat-shaded side
      faces) and the contour are drawn (`solid-3d.ts`, `render-solid.ts`), and a themed top bevel
      or contour is read from the effect style's `a:sp3d` (`theme-solid.ts`). The 3-D Rotation
      gallery holds the Office preset cameras (values read from PowerPoint over COM, signs fitted
      to Visio 16 renders; `rotation-presets.ts`), bevels are a height profile per type lit by
      the shape's `BevelLightingType` (15 types fitted to Visio exports) and `BevelMaterialType`
      (flat and powder), text and pictures under perspective follow one affine fit of the
      projection, and the children of a turned group turn with it (the same fit;
      `bevel-shading.ts`, `render-bevel.ts`). Still open: the profiles are shaped by eye and
      corners are rounded where Visio mitres them, strength varies with zoom, the oblique
      gallery presets (no rotation cells) and Visio's own gallery values were not read, material 8
      and the lighting colour tints are not drawn, `BevelLightingAngle` changed nothing in the
      export and is not read, side-face shading is fitted to a few renders, a bottom bevel is read
      and reported (Visio 16 shows no change on the front), perspective text and group children are
      not projected point by point, and the shipped Visio themes carry no `a:bevelT`, so the
      themed bevel path has no real-file evidence. Text has no Visio font metrics.
- [x] **P2** Every built-in arrowhead style 1 to 45 (style 13 in the sample drawings) is drawn
      from glyphs and setbacks measured in Visio 16 SVG exports (`filled-arrow.ts`,
      `open-arrow.ts`); custom `USE()` line ends are still reported.
- [x] **P2** Arrowhead setbacks follow Visio 16 on every open line, measured from its SVG exports
      and page renders (`scripts/office/visio/record-visio-arrow-paths.ps1`, 2026-12-17): a
      straight end row (routed connectors, LineTo chains) is cut back along its own segment, or
      keeps its end with the tip on it when the segment is shorter than the setback; a curved end
      row (ArcTo, EllipticalArcTo, NURBSTo, splines, curved connectors) is cut where it meets the
      setback circle with a short stem toward the tip; a PolylineTo end row is not cut; round,
      square and flat caps all use the same setback. Geometry in `geometry/open-path.ts`, rules in
      `visio/arrow-path.ts` (the parser records NURBS, spline and PolylineTo end rows); evidence
      `visio/arrow-path.test.ts` against `__fixtures__/arrow-paths-native.*` and the flowchart and
      architecture samples, which no longer raise the notice (`visio/arrow-path-samples.test.ts`
      in `ooxml-ui`). Still reported: a closed path, and setbacks that overlap on a short line,
      keep the line whole. One exploratory interpolated spline exported untrimmed while another
      was cut; that difference is not modelled.
- [ ] **P2** Shape text is measured and wrapped with browser fonts, so a block can run past its
      saved text-box height where Visio fits it; the viewer reports it
      (`src/ui/src/visio/render-text.ts`).
- [x] **P2** `InfiniteLine` rows are drawn across the page (`infinite-line.ts`).
- [x] **P2** Periodic NURBS are evaluated and drawn as closed loops (`nurbs.ts`, `nurbs-flatten.ts`;
      degrees 1-8, rational weights, seam continuity and affine knot normalization verified against
      a Cox-de Boor oracle in `visio/nurbs-periodic.test.ts`).
- [x] **P2** Stencil previews draw `InfiniteLine` using the existing page clipper with each
      master's page bounds, including transformed groups. Missing page dimensions use a local-box
      thumbnail fallback. Evidence: `visio/master-infinite-line.test.ts`, the synthetic Visio 16
      fixture generated by `scripts/office/visio/record-visio-infinite-line-masters.ps1`, and all six browser
      bindings in `e2e/visio/stencil-infinite-line.spec.ts` (2026-10-31).
- [x] **P2** Visio validation parts (`validation.xml`: ValidationProperties, RuleSets with
      their flags and rules, Issues with their targets and rules) are read into
      `document.validation` and written back by `writeVisioValidation`, byte for byte for a part
      Visio 16 saved, with unknown attributes kept; Check Diagram lists the saved issues after its
      own, ignored where Visio ignored them (`visio/validation.ts`,
      `visio/ui/diagram-check-stored.ts`; evidence `visio/validation.test.ts` with
      `__fixtures__/validation-native.vsdx` from `record-visio-validation.ps1`, and
      `viewer-review.test.ts` in `ooxml-ui`).
- [ ] **P2** A drawing's own rule sets run in the core (`checkVisioValidationRules`): RuleFilter
      and RuleTest with Microsoft's validation functions, agreeing with Visio 16 on every rule and
      target they can prove (`visio/validation-check.test.ts` with fixtures from
      `record-visio-validation-rules.ps1`); any other rule reports itself as not checked. Words
      compared with `=` count as zero, a palette colour compares by its index, a connector that
      begins on a plain line counts as Visio counts it, and OnBoundaryOf is empty on a page without
      containers (all from the recorded drawings). Open:
      OnBoundaryOf beside a container (Visio 16 named no container for a shape on its edge), text
      that may be a date, a unit or a truth value, RGB and theme colours, names in another
      language, other glue between two lines, cells the file leaves out, and rules an add-in
      checks by code (BPMN). Check Diagram runs them and saves their issues, ignored issues and
      ignored rules as Visio does (`visio/edit-validation.test.ts`, `viewer-issues.test.ts` in
      `ooxml-ui`), and Import Rules From copies the rule sets of another drawing. Visio's built-in
      Flowchart rule set is not offered.

### Editing and behaviour

- [x] **P2** Visio's [Layer Properties](https://support.microsoft.com/en-us/visio/video-manage-shapes-by-adding-layers)
      could save a viewing-only hide when the user changed only Print. Only edited boxes now
      affect the saved layer flags. A local hide stays local unless Visible is explicitly changed.
      Evidence: `e2e/visio/layer-properties.spec.ts` saves and reopens a VSDX on all six bindings.

- [x] **P2** Small caps in Visio are `Char.Style` bit 8, not `Char.Case` (which has no small-caps
      value: Visio 16 draws a Case of 3 as plain text in `TEXTWIDTH` and every export, and a Case
      under Style 8 changes nothing). A run with that bit draws each lowercase letter as its
      capital at exactly 0.8 of the run's size, with spaces, digits, punctuation and capitals at
      full size, as `TEXTWIDTH` of Arial, Times New Roman and Calibri at 5 to 36 pt gives it (`TEXTWIDTH`
      of 20 pt Arial "ab cd" is 55.57 pt under Style 8 and 54.49 pt plain or with Case 3, the
      earlier probe's 54.5 pt) and as its PDF export draws the glyphs (capitals at 15.96 pt
      among capitals at 20.04 pt for 20 pt text). The reader takes the bit as the run's text case,
      the editor writes it with the other style bits and leaves the Case Normal, and the editing
      view draws and measures the pieces of `visioSmallCapsRuns` (`src/core/text/small-caps.ts`,
      next to Word's and PowerPoint's rules; `scripts/office/visio/record-visio-small-caps.ps1`). A file that
      carries Case 3, as earlier versions wrote, now shows plain text, as in Visio.
- [x] **P1** Moving the Pick and pack step or its Warehouse lane in `order-to-delivery-flowchart`
      keeps all 36 stencil connector ends on their connection points after save and reopen
      (`src/core/visio/edit-master-sample.test.ts`).
- [x] **P2** Moving the frame of `order-to-delivery-flowchart` moves both lists, the lanes,
      separators and their contents with it. The legend stays put
      (`src/core/visio/edit-master-sample.test.ts`).
- [x] **P2** Duplicate on the page tab menu was disabled: the core now copies a page after its
      source with its shapes, connections, sheet and background (`edit-page-duplicate.ts`), names
      it `<name> (2)`, `(3)` and so on, drops copied unique IDs and copies owned parts such as
      embedded packages while citing shared ones. Evidence:
      `src/core/visio/edit-page-duplicate.test.ts`, `src/ui/src/visio/viewer-page-tab-menu.test.ts`.
- [x] **P2** Duplicating the title on the background page of `order-to-delivery-flowchart`
      can reuse shape ID 14 even though the foreground page references its own shape 14
      (`src/core/visio/edit-master-sample.test.ts`).
- [x] **P0** Containers do nothing after insertion: members move with the container, drops and
      moves change membership, and it grows to fit (`edit-container-fit.ts`). See the list and
      swimlane items for the supported structures.
- [x] **P1** File > New offers Blank Drawing, Basic Flowchart, Cross-Functional Flowchart and Basic
      Organization Chart starters (`ui/templates.ts`); Visio 16 opens all three without repair.
- [x] **P1** Cross-functional flowcharts: lanes stack and resize together, insert before/after,
      delete with their shapes, separators, title and separator bars, Style 1-4 and rotated
      labels, with the contextual Cross-Functional Flowchart tab (`edit-swimlane-*.ts`,
      `ribbon-swimlane.ts`); Visio 16 opens edited files without repair.
- [x] **P1** Cross-functional flowcharts carry Visio's structure (frame container, Swimlane List,
      Phase List, `Relationships` kinds 1/4/2/5/11 confirmed through COM), Direction turns an
      existing chart, separators have phase labels, the page grows with the frame and deleting a
      lane is one undo step (`edit-swimlane-*.ts`, `ui/swimlane.ts`).
- [x] **P1** Lane edits (insert, delete, resize) work on a chart Visio built from its own template:
      the frame, lists and lanes are recognised by their masters, a new lane is a copy of its
      neighbour, and the cached values of the master instances are recomputed from the master's
      formulas (`cff-recalc.ts`, `edit-swimlane-clone.ts`). A vertical Cross-Functional Flowchart
      starter is on the New page, and shapes lying in a lane join its members on load, as Visio
      does (`swimlane-membership.ts`).
- [x] **P1** Charts the editor creates (File > New starters, Insert swimlane commands) are built
      from Visio's five hidden masters (CFF Container, Swimlane List, Phase List, Swimlane,
      Separator): the frame, lists, lanes and separators are instances of them, the page is
      related to the masters, and Visio 16 loads them as `CFF Container.50`, `Swimlane.10` and so
      on with the container, list and lane structure intact (`cff-author.ts`,
      `edit-swimlane-stamp.ts`). The masters are authored here: they carry Visio's names and
      structure rows but not its formulas, geometry or heading shapes, so the instances keep every
      cell they carry.
- [x] **P1** Phases and options of a horizontal chart Visio built: Insert Separator splits the
      phase it lands in (the new separator first in the Phase List, edge to edge, only the first
      phase extended over the lane headings), and Style, Show Title Bar, Show Separator Bar and
      Rotate Lane Labels write Visio's cells (`visCFFStyle`, `visShowTitle`, `visShowPhase` on the
      frame, `visRotateLabel` on the Swimlane List) and recalculate every instance from the
      masters' formulas. Checked cell by cell against files Visio 16 saved after the same changes
      (`cross-functional-native-*.vsdx`, `edit-swimlane-cff.ts`, `cff-recalc.ts`); charts the
      editor creates take the same commands, with the flowchart rows as plain numbers.
- [ ] **P1** Direction of a chart Visio built is refused (Visio swaps in "Swimlane (vertical)"
      and "Separator (vertical)" masters that are not copied here), as are phases, title bar and
      phase headings of a vertical chart Visio built (no Visio-made vertical chart to confirm the
      list layout). Hiding the phase headings or title bar was confirmed against Visio's formula
      cascade only, not its ribbon command, and measured-text caches (`visHeadingHeight` of a
      heading) are not recomputed. Visio's own add-in (Insert Swimlane, drop handling) acting on
      a chart the editor built is unverified: its Direction command opens a dialog that hangs an
      automated Visio.
- [x] **P1** Org chart positions carry Visio's org chart Shape Data (Department, Telephone, Name,
      Title, E-Mail), the Org Chart contextual tab adds subordinates, coworkers and assistants,
      deletes a position and lays the tree out (`ui/org-chart.ts`), and every New tile shows a
      thumbnail rendered from its template; Visio 16 reads the data and glue back.
- [x] **P1** Org chart positions are instances of Visio's Executive, Manager, Position and
      Assistant Belt masters joined by instances of the Organization Chart stencil's Dynamic
      connector (masters copied from ORGCH_M.VSTX with their UniqueIDs, Shape Data, user cells and
      photo; Visio 16 opens the files and reads the masters, Shape Data and glue); assistants sit
      beside the manager's line; Org Chart > Import builds a chart from a CSV or Excel sheet (Name,
      Title, Reports To; optional ID, Department, Telephone, E-Mail, Type); the text of a position
      is its Name and Title and follows them when the Shape Data changes; Delete on a position is
      Delete Position in one undo step (`ui/org-chart*.ts`, `viewer-org-chart.ts`).
- [x] **P2** Org chart types and glue: a Position Belt that gains its first subordinate (Org Chart > Subordinate) becomes a Manager Belt (the position is replaced by an instance of the Manager
      Belt master with its text, Shape Data and line), reporting lines are glued to the manager's
      Bottom and the subordinate's Top connection points and follow a moved position, and a Belt
      master instance can be resized (its text-height formulas keep the saved text extent and the
      text size pass measures it afterwards).
- [ ] **P2** Org chart remainders: a Manager Belt that loses its last subordinate does not turn
      back into a Position Belt, and a shape glued under a Position Belt does not promote it
      (neither could be observed through COM, where Visio's org chart add-in does not run; the
      Belt masters only show `User.ShapeType` and `msvReplaceClass`), no import from a
      directory, the Organization Chart Wizard's options or Compare/Update, an assistant's line
      still glues to the whole shape (it enters the assistant's side), the masters' theme-driven
      colours and line patterns are reported as warnings. A page that already holds connectors
      now grows for an imported chart too, unless its formulas read the page size in a way that
      cannot be recalculated (`edit-page-dependencies.ts`).
- [x] **P1** Group resize scales nested groups and rotated or flipped members as Visio does
      (`W' = W(cos^2 sx + sin^2 sy)`, checked against Visio 16 in
      `edit-group-resize-native.test.ts`); multi-selection resize takes groups, rotated shapes,
      layered shapes on unlocked layers and shapes with glued connectors.
- [x] **P1** Connectors glued to group members follow the group, and group resize takes stencil
      (master) members and members on unlocked layers: glue reads a nested target through its
      group chain (PinX/PinY, LocPin, Angle, flips), so moving, resizing or turning the group
      reroutes the connector (ends checked against Visio 16 in `edit-group-glue-native.test.ts`);
      stencil members are written as local proportional formulas with refreshed `Inh` caches
      (`edit-group-stencil-resize-native.test.ts`); a multi-selection may hold stencil instances
      and connectors whose two ends are glued inside the selection (they reroute with the shapes).
- [x] **P1** Dynamic connectors glued directly to a local group's PinX or PinY follow its
      alignment box through moves, anchored resizes and rotations. Save and reopen tests cover
      AutoConnect on a new group and a retargeted Visio connector (`ui/auto-connect.test.ts`,
      `edit-group-glue-native.test.ts`).
- [x] **P1** The Connection Point tool adds and deletes points on local groups. A connector
      glued to one follows the group's move, anchored resize and turn. Deleting an earlier point
      renumbers the attachment and deleting its own point frees the end in place
      (`edit-group-glue-native.test.ts`, `e2e/visio/connectors.spec.ts`).
- [x] **P1** Local groups can move, turn and resize with a Dynamic connector glued between
      two siblings. The connector travels unchanged on a move. After a turn or resize the editor
      routes in page coordinates and saves the bends in the group's coordinates. The endpoints,
      bend and text pin match Visio 16 through a half-radian turn and an anchored resize
      (`edit-group-connector.test.ts`, `e2e/visio/group-glued-connector.spec.ts`).
- [x] **P1** Group and Ungroup take connectors: Visio's Dynamic connector and the straight,
      right-angle and curved ones drawn here, with both shapes they are glued to. Regrouping the
      drawing Visio 16 saved gives back its connector cells exactly. A connector outside stays
      glued to a shape that is grouped or ungrouped (`edit-group-connector.test.ts`).
- [ ] **P1** A group drawn here is deleted with its members and the glue between them unless a member
      (by its master too) or its layer is locked. Comments, with their replies, and data links go
      with any shape, group member, lane or page that is deleted and come back with the same undo
      (`edit-validation-prune.ts`). They go over to the shape that replaces one (a promoted org
      chart position, a redrawn Data Visualizer step, Create Subprocess from Selection). Ungrouping
      removes the comments on the group itself, whose number goes. A stencil shape is kept while
      other metadata or a page formula names it (`edit-delete-references.ts`). A turned or flipped group lets go of straight
      connectors.
      In a shared session comments merge one by one (`collab/comments.test.ts`); one made on a shape
      while someone deletes it shows again when the
      deletion is undone. The data links are one part, and the last person to write it wins. With
      an earlier release in the room, a comment that release deletes comes back, and one it
      adds at the very moment of another change can be lost.
      Open: merging data links per row in a room; deleting a group in one transaction with other kinds of edits is refused, and so is
      ungrouping a turned group that holds stencil shapes or connectors with bends, whose result
      in Visio was not recorded.
- [x] **P1** A group holding an instance of a group master moves, turns and resizes: the
      instance is scaled as any member and its sub-shapes follow by their master's formulas, with
      the cells they get when that instance is resized on the page (`edit-instance-group.test.ts`).
      The combination itself was not recorded in Visio.
- [ ] **P1** Still refused: grouping a connector with a free end or an end glued outside the
      group, or a line of a stencil that is not the Dynamic connector, and a group holding one;
      ungrouping a turned or flipped group that holds a connector or stencil shape; resizing a group whose
      stencil member has a part with a fixed size of its own;
      stencil members whose pose cells carry formulas other than the group's own size, a selected
      connector with a free end or an end glued outside the selection, and a locked layer on any
      member. Not modelled: Visio also slides a dynamic end along a turned shape's side to line up
      with the other end (seen at 1.2 rad), and a selection resize of stencil instances is proved
      by the caller after the fact, not measured against Visio.
- [x] **P1** Dynamic connectors in files saved by Visio follow moved shapes, re-glue and reroute,
      including AutoConnect's PinY glue; end positions match Visio's through COM
      (`edit-connector-visio-native.test.ts`).
- [x] **P2** Drag previews use whole-shape glue for AutoConnect's PinY and let both ends float
      when the shapes have no connection points (`edit-connector-visio-native.test.ts`,
      `edit-stencil-connector.test.ts`).
- [x] **P1** A copy that meets another dynamic connector is admitted with Visio's line jump,
      free-ended right-angle connectors reroute around a moved shape, and straight, curved,
      elbow and grouped connector masters copy and drop, checked against Visio 16 cells
      (`visio/__fixtures__/native-connector-copy-drop.json`).
- [x] **P1** Parallel dynamic connectors are spaced apart as Page Setup > Layout and Routing sets:
      when a right-angle connector is routed (drawn, glued, rerouted after a move), each interior
      run that lies on another connector's run moves sideways by the page's line spacing
      (LineToLineX for vertical runs, LineToLineY for horizontal), nearest place first, keeping
      its ends, its neighbouring runs' directions and clear of obstacles; LineAdjustFrom picks
      unrelated lines (the default), all lines or none, and related connectors (sharing a glued
      shape) overlap (`visio/connector-spacing.ts`, `edit-connector-spacing.ts`). Approximated
      from the public cell documentation, not measured against Visio's router.
- [x] **P1** Page Setup > Layout and Routing saves Separate and both line spacings. Right-angle
      routes with floating ends on page-aligned sides now spread one-run lines and both legs of
      an elbow. Separate all lines also spreads connectors between the same sides. Drag previews
      and saved routes agree on the three-line case (`visio/edit-connector-spacing.test.ts`,
      `e2e/visio/layout-routing-parity.spec.ts`).
- [ ] **P1** Connector spacing remainders include sliding ends on turned shapes and shapes with
      explicit connection points, moving existing lines when a new one is routed onto them,
      LineAdjustTo (which lines line up), defaults for other routing styles and free-ended routing
      around complex obstacles. Exact placement against Visio's router is unmeasured.
- [x] **P1** A shape glued to a custom Dynamic connector can move when the master computes
      the same midpoint pins and signed extents using equivalent sums, differences and halves.
      Local midpoint formulas and neutral orientation overrides survive rerouting. A save and
      reopen test checks a bend, a vertical run and an unchanged master
      (`visio/edit-stencil-connector.test.ts`).
- [x] **P1** Shapes glued to a routable connector master with a transform of its own (a pin at
      BeginX+Width/2, a box turned along the run, a flipped box) can move. The transform is
      recalculated from the master's formulas and the routed bends are carried back through it, so
      the drawn path equals the stock connector's for the same moves
      (`edit-stencil-routed-line.ts`, `edit-stencil-connector.test.ts`). Whether Visio itself gives
      such a master its quarter-inch box on a level run was not recorded.
- [ ] **P1** A line master of several paths whose points all follow the box is laid out by its own
      formulas even when no path meets the ends, as a double line is (`drawnBesideRun` in
      `edit-stencil-line.test.ts`). Custom connector masters still
      block moves when they are routable (ObjType 2) with more than one path, when a path holds
      constants that would stay behind, when their formulas cannot be evaluated here, or when their box is not
      computed from their ends. They cannot be switched to the curved route.
- [x] **P1** Corner handles keep the proportions and Shift keeps them on every handle
      (`src/core/visio/ui/shape-resize.ts`; ledger entry of 2026-10-30).
- [x] **P1** Resize snaps the moving edge to other shapes' edges and centres and to shown guides,
      with Dynamic Grid alignment lines, outlines a shape whose width or height the frame matches,
      and Ctrl resizes about the centre (`src/core/visio/ui/resize-snap.ts`; ledger 2026-10-30).
- [x] **P1** Resizing a shape with `LockWidth`, `LockHeight` or `LockAspect` (local or
      style-inherited) constrains drags along the unlocked dimension or proportionally for
      `LockAspect` (`shape-resize.ts`, `resize-snap.ts`, `size-position.ts`), and core admission
      evaluates effective resize locks per dimension and aspect ratio rather than refusing
      unrelated axes (`edit-geometry-admission.ts`, `edit-geometry.ts`, `edit-resize-anchor.ts`,
      `edit-resize-locks.test.ts`).
- [ ] **P2** Ctrl and Alt during a resize are not verified against Visio's gestures (COM cannot
      drive the pointer); the size-match outline is our drawing, not Visio's.
- [x] **P1** Link Data (opens the External Data window, or imports first), Data Graphics Position,
      Configure and Auto Space (`data-graphic-config.ts`).
- [x] **P1** Data Visualizer (Data tab: Basic and Cross-Functional Flowchart from a local CSV or
      workbook with Process Step ID, Description, Next Step ID, Connector Label, Shape Type and
      Function columns, Refresh Diagram from the edited table), Data Graphic Fields (a pane of the
      selected shape's fields that show as text) and Advanced Data Graphics (the Edit Data Graphic
      item list: add, edit, delete) (`data-visualizer*.ts`, `data-graphic-items.ts`; ledger 2026-10-30).
- [x] **P1** Data graphics of a local shape are Visio data graphics: the shape becomes a group,
      each text callout, data bar or icon set an instance of a callout master that reads the
      shape's Shape Data by formula (`Sheet.N!Prop.Row`), the graphic a hidden data graphic master
      named by `User.visDGDisplayFormat`. Visio 16 reads the shape's `DataGraphic` back by that
      master's name, flags the callouts with `IsDataGraphicCallout` and recalculates them when a
      Shape Data cell changes through COM; our editor rewrites their caches on every Shape Data
      or data refresh edit and keeps their IDs. Position, Auto Space, Configure, the item list,
      resize, copy, delete and formatting work on such a shape (`data-graphic-masters.ts`,
      `edit-data-graphic*.ts`; ledger 2026-10-31, wave 6).
- [ ] **P1** Data graphics still fall back to separate marked shapes for an instance of a stencil
      master (so every Data Visualizer shape) and for ordinary groups: Visio's own structure there
      is a group holding an inheriting copy of the shape plus the callouts, not written yet: MS-VSDX
      says how a member inherits (`MasterShape`), but not which cells, Shape Data, text and glue
      Visio leaves on the group and which it moves to the copy, so that needs a recording. The
      callout masters are this package's own minimal ones with Visio's names (Text callout, Data
      bar 1, Status icons), not the DVCALL stencil's, so Visio's gallery of icon sets, data bar
      styles and callout shapes is not offered; the `msvDGPosition` drag handle, the Data
      Graphic layer and the document's last-applied graphic are not written; Visio's own Edit
      Data Graphic dialog has not been driven on our file. Data Visualizer does not connect to
      Visio's online template service. Closed 2026-10-31: Data Visualizer connector labels are
      the connector's own text, and a refresh keeps the shape and connector IDs of rows that
      remain and is one undo step.
- [x] **P1** PDF export writes vector paths, arrowheads, pictures and selectable text per page,
      with a per-page report of what degraded (`src/core/pdf/write/pdf-vector.ts`,
      `visio/viewer-pdf.ts`).
- [x] **P1** PDF Export has a page range (all, current page, from/to over the foreground pages),
      shows the per-page report on the Export page, draws linear and radial gradients as PDF
      shadings, shadows as hard-edged offset copies, glow as a half-strength halo, and embeds
      host-supplied TrueType fonts as subset Type0/CIDFontType2 fonts with a ToUnicode CMap,
      and every embedded font, ToUnicode and page stream is Flate-compressed (`/FlateDecode`,
      `/Length1` the uncompressed size)
      (`visio-viewer.pdfFonts`; `core/text/truetype`, `export/pdf-embedded-font.ts`,
      `export/pdf-vector.ts`, `visio/viewer-pdf-options.ts`, `export/pdf-svg-gradient.ts`).
- [x] **P1** PDF export keeps Visio hatch fills as repeating 8 × 8 images on a vector page and
      preserves per-stop transparency in linear and radial fills with PDF soft masks.
      See `src/ui/src/visio/render-fill-pattern.test.ts` and `src/ui/src/visio/viewer-pdf.test.ts`.
- [ ] **P1** PDF export still needs a host font for text outside WinAnsi to stay selectable.
      OpenType fonts with CFF outlines are embedded whole (`text/truetype/cff.ts`,
      `pdf-embedded-font.ts`), gradient outlines are painted along the stroke, a glow, soft
      edges and a blurred, fading reflection are drawn (`pdf-svg-effects.test.ts`). CID-keyed CFF
      fonts, as many East Asian ones are, and fonts
      whose licence forbids embedding are refused and reported. Region gradients still require a
      picture page. A gradient outline has one averaged opacity (reported). PDF/A and XPS remain
      open.
- [x] **P2** Page tabs drag to reorder, background pages only among themselves
      (`chrome/tab-drag.ts`, shared with Excel's sheet tabs; `e2e/visio/page-tab-drag.spec.ts`).
- [x] **P2** Developer > Show ShapeSheet (the tab is off until Options > Customize Ribbon shows it, as
      in Visio) lists every section of the sheet of a shape, the page or the document with formulas or
      values, and types a value or a formula into a cell of a top-level shape, group or picture through the guarded
      cell writer (`core/visio/shape-sheet.ts`, `edit-sheet-cell-write.ts`,
      `ui/src/visio/shape-sheet-window.ts`; `shape-sheet.test.ts`, `shape-sheet-native.test.ts`,
      `viewer-shape-sheet.test.ts`, `e2e/visio/shape-sheet.spec.ts`).
- [ ] **P2** The ShapeSheet window changes quoted text, `RGB` colours, Shape Data values and labels,
      `EventDblClick` and actions made of `SETF` steps when nothing else reads the cell
      (`edit-sheet-cell-text.ts`, `shape-sheet.test.ts`). It does not change formulas
      that build text or colours, other events, hyperlinks, cells of shapes inside a group, of the page or of the document, the size of a group whose shapes
      keep their own, guarded cells, placement and
      geometry of connectors and containers, or a formula that reads another sheet; it adds no sections
      or rows, and formula tracing, the style sheets and master sheets are missing. The Developer tab
      has no Code, Controls, Shape Name, Protection, Behavior or Operations commands.
- [ ] **P2** While text is edited on a shape, the ribbon, the Mini Toolbar and Ctrl+B, Ctrl+I and Ctrl+U
      format the selected characters, and alignment, indents and bullets the paragraphs they are in
      (`edit-formatting-range.test.ts`). The editor itself is still a
      plain text area, so different formatting inside one text shows once the edit ends. A command
      with no selected characters formats the whole shape instead of the text typed next, line
      spacing, tabs and the Text dialog still act on the whole shape, and text that a numbered row of a
      style formats, or a stencil part whose formatting comes from another part, is refused.
- [x] **P2** Stencil drops take picture masters (the instance inherits the picture, and moves,
      resizes, turns, restacks and deletes) and masters with several top-level shapes of which some
      are turned, flipped, lines or connectors. A turned part is sized by both sides of the group,
      with the formulas of the native `group-nested-rotated.vsdx`; a connector between two parts
      keeps its glue as in the native `group-internal-connector.xml`. A free line's ends are saved
      as fractions of the group, which was not measured against Visio. Masters that hold an
      embedded object, and lines placed by other formulas, are still refused, and so is resizing a
      dropped group whose line is glued to a connection point, a turned part or a nested one
      (`edit-master-instance-group.ts`, `edit-instance-connectors.ts`, `edit-instance-group.test.ts`,
      `edit-master-instance-picture.test.ts`, `edit-master-instance-multiroot.test.ts`,
      `edit-connector-random.test.ts`).

### Ribbon

- [x] **P1** The compact phone Quick Access Toolbar keeps Save, Undo and Redo reachable.
- [x] **P1** The contextual Shape Format tab exposes solid WordArt Text Fill using the same
      native text color edit as Home. Shape Styles, Arrange and Size are shared with Home.
- [x] **P1** Visio Shape Format offers a solid Text Outline and Text Effects for glyph shadow
      and glow. VSDX saves these controls in ShapeSheet User cells and the viewer draws them.
- [ ] **P1** Visio glyph outline, shadow and glow have no matching native Microsoft Visio
      character style. Gradient text fill, text deformation and additional effects are open.
- [x] **P1** Picture Format, Container Format and Chart Design contextual tabs replace Shape Format
      for a lone picture, container or chart; Chart Design opens the chart editor
      (`ribbon-contextual-formats.ts`).
- [x] **P1** Picture Format > Compression downsamples a selected embedded PNG or JPEG and keeps
      the crop, format and PNG transparency. Auto Balance measures the visible picture and writes
      editable Brightness and Contrast cells. All six demos exercise undo, redo and reopening
      (`picture-adjustments.spec.ts`, `edit-picture-raster.test.ts`).
- [ ] **P1** Compression creates a private PNG or JPEG part when other shapes use the original.
      It still skips results no smaller than the source; a private part can increase the file size
      because the other shapes retain the original. Other image formats and comparison with
      Visio's own Auto Balance algorithm are open.
      The de/es/fr/zh-CN strings of the Picture and Container Format tabs are
      new and need a native review. A terminology pass (2026-10-31) aligned the command names with
      Microsoft's localised terms and the terms already used in each locale; it is not a native review.
- [x] **P1** Design > More Variants: Colors, Fonts, Effects and Connectors apply one scheme each and
      mark the current one; Visio 16 opens the result and keeps the four scheme cells.
- [ ] **P1** Embellishment writes the page's EmbellishmentIndex (Low, Medium, High as 1, 2, 3,
      the `embellishment` values of the theme's variants); Visio 16 resolves no shape cell from it,
      so there is nothing to draw, but what its Embellishment gallery does to the variant index is
      unverified. Themed arrowheads are read from the connector line style (Visio 16's own themes
      carry none). Visio's own schemes other than our six built-in themes cannot be picked; Visio
      does not name our scheme IDs.
- [x] **P1** Insert > Get Add-ins opens the shared Office Add-ins dialog; the Marketplace handoff
      is available when the host enables it (2026-11-27).
- [ ] **P1** Local add-in manifests cannot be installed in Visio; the controls say why. The manifest
      format has no host name for Visio (`Host` allows Word, Excel, PowerPoint, Outlook, OneNote, Project
      and Access), so no manifest can ask for it, and we do not invent a name (checked 2026-12-22).
- [ ] **P2** Disabled: CAD Drawing (Visio embeds an AutoCAD object whose content is not a public
      format), Thesaurus (no dictionary is bundled and Microsoft's is a service), Ink (how Visio
      saves the strokes was not recorded), SharePoint Workflow (needs a SharePoint server), the
      Window group (the editor shows one drawing window) and Add-Ons (they are Windows programs).
      Insert > Object and View > Macros work.

## Review history

- 2026-10-30: first edition, from a fan-out code review of all four products and the shared
  layer. The stale claims it found were corrected in the product trackers in the same change.
- 2026-10-31: recorded completed work on signature cleanup, PowerPoint automation saves and
  equation ownership, Excel selection persistence, x14 validations, threaded comment editing and
  preservation, and FILTERXML. Added native and browser evidence for Word comment preservation,
  comment whitespace, solid theme backgrounds and Visio infinite-line stencil previews. Kept
  remaining work explicit, including new mention authoring, untranslated function descriptions,
  exact Word tint rounding, rich comments, non-solid backgrounds and periodic NURBS.

### Screen capture and slide creation

- [x] Word, Excel and PowerPoint insert a screenshot from the browser's shared-surface picker.
      Screen Clipping accepts a dragged rectangle or pixel coordinates and saves the result as
      an embedded picture.
- [x] PowerPoint Screen Recording can pause, resume and stop, optionally capture audio shared by
      the browser, and embed the resulting video. Select Area records a dragged rectangle or
      one entered as coordinates on the shared surface. Record Pointer passes a preference to
      the browser's capture picker. An in-browser dock replaces the setup dialog during recording.
      It shows elapsed recording time, collapses when unpinned and idle on desktop, and has a
      keyboard- and touch-accessible handle to reveal the recording controls.
- [x] PowerPoint Photo Album downloads a standalone presentation with a title slide, 1, 2 or 4
      pictures per slide, configurable picture order, and optional filename captions.
- [x] PowerPoint Reuse Slides inserts selected slides from a local OOXML presentation and keeps
      their source formats and related parts.
- [ ] Desktop window thumbnails, selecting an area directly on the desktop, reliable pointer
      control on every browser surface, a recording dock that follows other apps, and in-place
      Photo Album editing are open. Reuse Slides still needs destination-theme formatting and import
      between different slide sizes or OOXML conformance classes.

### Insert Icons

- [x] PowerPoint, Word, Excel and Visio offer a bundled, searchable gallery with color selection
      and batch insertion. Selection persists while searching.
- [x] PowerPoint, Word and Excel save icons as SVG with a PNG fallback. Visio saves native
      vector paths that resize and can be recolored with the existing Line control.
- [x] **P1** Graphics Fill recolors selected SVGs in PowerPoint, Word and Excel using a DrawingML
      color replacement effect. Visio uses its native Line control on inserted vector icons.
- [x] **P1** PowerPoint Graphics Fill accepts a custom solid colour for an SVG, stores it in Recent Colors, and saves and reloads it in the deck. See `e2e/pptx/insert-graphics.spec.ts`.
- [ ] **P1** The Microsoft 365 stock catalog and themed
      gradients or additional graphics-specific formatting are open.

### Symbol-font fallback (#290)

- [x] PowerPoint's common Wingdings bullets and mapped Symbol/Wingdings text have
      Unicode substitution and an offline bundled symbol font fallback in the
      shared renderer. Evidence: `symbol-bullet-paragraph.test.ts`,
      `symbol-font-fallback.spec.ts`.
- [x] Word, Excel, PowerPoint and Visio browse and insert Unicode equivalents for Symbol,
      Wingdings, Wingdings 2, Wingdings 3 and Webdings. The dingbat mappings use the published
      WG2 N4384 source references. Word exposes these through Insert > Symbol > More Symbols.
- [ ] Exact symbol-font outlines, legacy symbols without a portable character, arbitrary
      installed-font browsing and a bundled font for supplementary-plane characters remain
      open. PowerPoint avoids expanding runs to two UTF-16 units when rendering stored text to
      keep editing offsets valid.
