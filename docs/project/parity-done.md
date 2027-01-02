# Office parity: what is done

What has been built towards parity with Microsoft Word, Excel, PowerPoint and Visio, with the limits
of each item and the tests or native evidence behind it. What is still missing is in the
[Office parity checklist](parity-checklist.md), under the same headings.

An item here works within the scope it describes. It is not a claim of Office parity.

## Shared layer and every product

- [x] **P2** E-mail PDF export prints supported BMP pictures and the first image of a TIFF
      from `cid:` and `data:` in the body or as an appended attachment page. Damaged inline
      files stay listed. `email/pdf-bitmap.test.ts` reads back the PDF pixels and checks the
      attachment list and separate pages.

- [x] **P2** Word and e-mail import uncompressed Windows `\dibitmap` pictures from RTF.
      `docx/load/rtf-bitmap.test.ts` checks palette colours and size after DOCX save and reload,
      plus damaged data. `email/rtf-picture.test.ts` checks a binary picture in HTML and PDF.

- [x] **P1** Spelling and grammar are marked while people type, with a host's proofing services
      (`customization.proofing` with `asYouType`), in Word and in PowerPoint's five viewers: a wavy
      line for spelling and a double line for grammar, a menu of suggestions by right-click or
      Alt+F7, Ignore All shared with the Spelling dialog, and Add to Dictionary. Off unless the host
      asks for it and while Check spelling as you type is off; read-only, final and protected Word
      documents are not sent (one protected for tracked changes is). In a shared session each
      person's editor sends all the text it checks, including what others wrote. Limits: no
      dictionary or grammar engine ships; PowerPoint marks only the text box being edited, not table
      cells, notes or text that is only shown; Firefox before 146 cannot draw the marks in
      PowerPoint and keeps its own checker; a real input method, a screen reader and Safari were not
      tried. Evidence: `src/core/proofing/*.test.ts`, `src/ui/src/docx/inline-proofing.test.ts`,
      `src/ui/src/pptx/render/inline-proofing.test.ts`, `e2e/docx/inline-proofing.spec.ts`.
- [x] **P2** DrawingML `interpretDrawingEffectDag` (`src/core/drawingml/effect-dag.ts`) now
      extracts solid `a:fill/a:solidFill` onto `DrawingEffectDagPaint.fill` without an
      approximation warning and preserves `clrChange` and alpha threshold/invert operations in
      `colorOps`. Evidence: `src/core/drawingml/effect-dag.test.ts`.

- [x] **P2** Word and Excel rebuild the SmartArt presentation tree when a node moves, changes
      parent, is added or is removed. A text edit keeps the existing tree. The shared writer
      retains the original points and places new cached shapes under one relayout root
      (`src/core/diagram/write/data-edit.ts`, `cache.ts`). Tests in `diagram/write/data-edit.test.ts`,
      `docx/diagram-edit.test.ts` and `xlsx/write/smart-art.test.ts` cover parent changes, repeat
      moves, additions and saves without a cache. In desktop Word and Excel 16.0 build 20625,
      Basic Block Lists in `smartart-word.docx` and `excel-smartart.xlsx` showed Beta before Alpha
      and Build before Plan on open, after resizing to 82% width and after a native save and
      reopen. PDF exports confirmed the order at all three stages. The old writer displayed the
      original order at each stage. Adding a sibling or child also kept it visible in both apps.

- [x] **P1** SmartArt connector lines in PowerPoint and in saved caches: the straight and bent lines
      the layout engine routes are drawn after an edit in PowerPoint, written to the drawing part
      and bound to a presentation point of their `parTrans` transition, and kept in the caches of
      diagrams inserted in Word and Excel (`src/core/diagram/write/connector-presentation.ts`,
      `src/core/pptx/core/utils/smartart-connector-lines.ts`). PowerPoint paints cached shapes with
      their own path along that path, so Office's own connectors are lines and not boxes. Tests:
      `src/core/diagram/write/cache.test.ts`, `write/connector-presentation.test.ts`,
      `layout-preview.test.ts`, `drawing-resolve.test.ts`,
      `src/core/pptx/core/utils/smartart-connector-lines.test.ts`, and `smartart-drawing.test.ts`,
      `smartart-3d-drawing-model.test.ts`, `smartart-inline-edit.test.ts`,
      `diagram-drawing-shape-reveal.test.ts` in `src/ui/src/pptx/render/`. Limits: only layouts the
      engine lays out itself; line width is 1 px, not the theme's.

- [x] **P2** PowerPoint `p:smartTags` recognizer parts now have a typed read, edit, and remove
      model (`PptxSmartTagType`, `parsePresentationSmartTags`, `buildSmartTagListXml`, and
      `PptxHandler.updateSmartTagTypes`). Evidence:
      `src/core/pptx/__tests__/integration/smarttags-and-tags-reference.test.ts`.

- [x] **P2** PowerPoint Slide Show > Show Media Controls now enables the hover-only PowerPoint
      media control bar during Slide Show in all five bindings unless the deck turns it off
      (`src/ui/src/pptx/render/media-control-bar.ts`, `src/ui/src/pptx/dom/elements/media.ts`).
      Evidence: `src/ui/src/pptx/render/media-control-bar.test.ts`,
      `src/ui/src/pptx/dom/elements/media-control-bar.test.ts`, a show case in each binding's media
      tests and `e2e/pptx/media-playback.spec.ts`.

- [x] **P2** PowerPoint SmartArt Format's Shape Styles and WordArt Styles galleries now work on
      diagrams without cached `drawingShapes` by updating `DiagramNode.style` directly (geometry
      commands Change Shape / Larger / Smaller remain gated on `drawingShapes`). Evidence:
      `src/ui/src/pptx/render/ribbon-galleries/smartart-format-gallery.ts`,
      `src/ui/src/pptx/web-components/contextual-smartart-ribbon.ts`,
      `src/ui/src/pptx/web-components/contextual-ribbon.test.ts`.

- [x] **P2** PowerPoint SmartArt `themeLightColor` now resolves through the slide master's
      `p:clrMap` `bg1` slot (`this.resolveThemeColor('bg1') || this.themeColorMap.lt1`) so dark
      decks that swap light and dark colours (`bg1="dk1"`, `tx1="lt1"`) paint SmartArt panels with
      the effective background colour. Evidence:
      `src/core/pptx/core/core/runtime/PptxHandlerRuntimeSmartArt.ts`,
      `src/core/pptx/core/utils/smartart-builtin-layouts/label-colors.test.ts`.

- [x] **P2** Excel Allow Edit Ranges (`protectedRanges`) split ordering on vertical and horizontal
      Insert/Delete Cells band shifts now matches Excel 16.0.20625's exact saved piece order
      (`splitProtectedRangeInBand` in `src/core/xlsx/edit/shift-preserved.ts`). Evidence:
      `src/core/xlsx/edit/shift-protected-ranges.test.ts` (7 COM-measured cases).

- [x] **P3** Excel Insert Hyperlink ("Type the cell reference") now displays and accepts R1C1 cell
      references when the workbook uses `refMode: 'R1C1'`, storing canonical A1 locations. Evidence:
      `src/ui/src/xlsx/dialogs/hyperlink.ts`, `src/ui/src/xlsx/dialogs/hyperlink.test.ts`.

- [x] **P2** PowerPoint Slide Show > Show Media Controls is now wired into `SLIDE_SHOW_OPTIONS`
      across all five bindings (`src/ui/src/pptx/render/ribbon-slide-show-options.ts`), reading and
      writing `p14:showMediaCtrls` (`showMediaControls`). Evidence:
      `src/ui/src/pptx/render/ribbon-slide-show-options.test.ts`,
      `src/core/pptx/__tests__/integration/show-media-controls.test.ts`.

- [x] **P3** PowerPoint Table Design > Effects now offers Inner Shadow (`a:innerShdw`) and
      Perspective Shadow presets alongside Outer Shadow, and `tableEffectsCss` renders inner, outer,
      and perspective shadows on the table frame. Evidence:
      `src/ui/src/pptx/render/ribbon-galleries/table-effects-gallery.ts`,
      `src/ui/src/pptx/render/table-style-shadow.ts`,
      `src/ui/src/pptx/render/ribbon-galleries/table-effects-gallery.test.ts`.

- [x] **P3** PowerPoint box-level `textStyle` edits now apply to uniform runs even when some of
      those runs were previously formatted by hand (`uniform-segment-overrides.ts`). Evidence:
      `src/core/pptx/core/core/runtime/PptxHandlerRuntimeSaveParagraphHelpers.test.ts`.

- [x] **P3** PowerPoint whole-diagram `p:bldDgm` (`diagramBuild` in `reconcileBuildList`), theme
      `a:extraClrSchemeLst` (`updateExtraColorScheme`), and layout `a:themeOverride`
      (`updateLayoutThemeOverride`) are now editable and round-trip cleanly on save. Evidence:
      `src/core/pptx/core/services/animation-timing-build-surgical.test.ts`,
      `src/core/pptx/__tests__/integration/theme-extra-clr-scheme-and-override.test.ts`.

- [x] **P3** SmartArt: a diagram of a built-in layout stays inside its frame when an edit, a new
      layout pick or a save lays it out again, by the same fit Convert to SmartArt makes (all of
      them end in `smartart-relayout.ts`, and the live reflow of the picture layouts fits too).
      A layout definition of a file's own keeps its places. Evidence: every built-in layout in 267
      by 53, 130 by 400 and 640 by 360 pixel frames (`frame-fit-drawing.test.ts`).

- [x] **P3** Convert to SmartArt offers 125 of the 176 built-in layouts: Circle Accent Timeline,
      Converging Arrows, Tabbed Arc and Vertical Action List now draw every item of a plain and a
      two-level list (Vertical Action List no longer writes each word twice). Compared with
      PowerPoint 16.0 (`Slide.Export` of its own `AddSmartArt` diagrams beside our SVG export);
      their word sizes are not the same as PowerPoint's. Evidence: `text-layout-drawing.test.ts`,
      `e2e/pptx/convert-to-smartart.spec.ts`.
- [x] **P3** Convert to SmartArt draws the new diagram as PowerPoint does by default, "Colored
      Fill - Accent 1" with "Simple Fill" (`colors/accent1_2`, `quickstyle/simple1`, measured with
      PowerPoint 16.0 `ConvertTextToSmartArt`) in the deck's colours, saves those definitions, and
      keeps the drawing inside the text box's frame, as PowerPoint does, by scaling a drawing that
      would reach out. PowerPoint 16.0 COM reads the saved colour and style ids back. Evidence:
      `src/ui/src/pptx/render/ribbon-galleries/convert-to-smartart-gallery.test.ts`,
      `src/core/pptx/__tests__/integration/smartart-text-links-save.test.ts`.

- [x] **P3** Convert to SmartArt keeps the links of the words: web addresses, screen tips and slide
      jumps, with a relationship of its own in the diagram's data and drawing parts, read back on
      reopening. PowerPoint 16.0 COM opens the saved file and keeps both links in its own data
      part; its own `ConvertTextToSmartArt` keeps only web addresses (2026-12-29). Fonts, sizes and
      the box's fill and outline are dropped, as PowerPoint drops them. Evidence:
      `src/core/pptx/__tests__/integration/smartart-text-links-save.test.ts`,
      `src/ui/src/pptx/render/ribbon-galleries/convert-to-smartart-gallery.test.ts`.

- [x] **P3** PowerPoint Convert to SmartArt (`smartart-builtin-layouts/text-runs.ts`) was verified
      against PowerPoint 16.0.20625 COM on 2026-12-26: `ConvertTextToSmartArt` drops font family,
      font size, text box fill, and text box outline while keeping run emphasis (`b="1"`).

- [x] **P1** Visio grouping now supports grouping a connector glued to a shape outside the group,
      preserving both connects, re-routing when either the outer shape or the group moves, and
      ungrouping cleanly (`src/core/visio/edit-instance-group.ts`, `edit-group-connector.ts`,
      `edit-connector-glue.ts`, `edit-connector-reroute.ts`, `edit-group-free-ends.test.ts`).

- [x] **P2** Word note conversion (`src/core/docx/note-convert.ts`) now converts notes containing
      SmartArt or drawings added since the file was opened (editable shapes, inserted SmartArt,
      charts, ink, watermarks, floating drawings) instead of leaving them in place; bare source-only
      placeholders without model data remain skipped and reported. Evidence:
      `src/core/docx/note-convert.test.ts`.

- [x] **P2** Word pre-mode-15 square-wrapped paragraph-relative floats that extend up to 24 pt
      (32 px) past the paper edge now stay on the page and clamp upward to the paper edge instead of
      deferring to the next page, and line-relative wrapping floats anchor from their pre-wrap line
      position (#354). Evidence: `src/core/docx/layout/floats.ts`, `flow-paragraph.ts`,
      `float-bottom-margin.ts`, `floats.test.ts`.

- [x] **P2** Word `SEQ` field chapter resets (`\s N`) and bookmark references (`SEQ name bookmark`)
      were confirmed against Word 16.0.20625 COM on 2026-12-26 (`{ SEQ fig \s 1 }` resets to 1 after
      Heading 1 and `{ SEQ fig bkFig2 }` returns the bookmarked sequence value), matching
      `src/core/docx/auto-number-fields.test.ts`.

- [x] **P2** PowerPoint `applyThemeByPath` was verified in a real Yjs collaboration room so theme
      loads never overwrite concurrent collaborator slide edits. Evidence:
      `src/ui/src/pptx/render/theme-by-path.test.ts`.

- [x] **P2** SmartArt legacy family interpreter (`applySmartArtRoleColors`,
      `smartart-layout-interpreter.ts`) now runs `labelPainter` so unfilled text roles (`revTx`)
      render with `fill: 'none'` and translucent panel roles (`fgAcc1`, `vennNode1`, `bgShp`, etc.)
      respect `themeLightColor` and per-role colour definitions outside the per-point engine
      allowlist. Evidence: `src/core/diagram/layout/smartart-node-role-colors.test.ts`.

- [x] **P3** PowerPoint SmartArt `coherent3DOff` can now be both set and cleared on save
      (`applySmartArtNodeCoherent3DOff`), and video references can be retargeted or linked to safe
      `http:`/`https:` external URLs (`isSafeExternalMediaUrl`, `mergeMediaP14Extensions` removing
      `p14:media/@r:embed` when switching to an external link). Evidence:
      `src/core/pptx/core/core/runtime/smartart-style-xml.test.ts`,
      `src/core/pptx/core/core/runtime/media-p14-extension-write.test.ts`.

- [x] **P3** PowerPoint trigger-shape deletion (`SAVE_ANIMATION_TRIGGER_REMOVED`, moving triggered
      effects to `MainSequence` with `TriggerType = 1` On Click) was confirmed against PowerPoint
      16.0.20625 COM on 2026-12-26.

- [x] **P3** Excel quarter-turned worksheet shape clamping at the top-left edge
      (`src/core/xlsx/layout/turned-box.ts`) was confirmed against Excel 16.0.20625 COM on
      2026-12-26: rotating a `(0, 0, W=120, H=40)` shape to 90 degrees clamps it permanently to
      `(L=20, T=20, W=80, H=40)`, and rotating back to 0 degrees keeps that clamped position.

- [x] **P1** Visio Review > Spelling and Translate now use the host's proofing providers
      (`customization.proofing`) through the shared `<office-ui-proofing-dialog>`, matching Word,
      Excel and PowerPoint (with browser spellcheck retained when no spelling provider is supplied,
      and Translate localized across all seven Visio locales). Evidence:
      `src/ui/src/visio/viewer-thesaurus.test.ts`, `src/ui/src/visio/ribbon-locale.test.ts`.

- [x] **P3** Word's forms-protection guard (`src/core/docx/ui/form-field-guard.ts`) records the
      undo depth when protection starts so Undo cannot revert disabled form fields to pre-protection
      values while still allowing undo of macro edits made during protection. Evidence:
      `src/core/docx/ui/form-field-commands.test.ts`.

- [x] **P1** OneDrive collaboration with Microsoft Office is live: with `live` on, Word, Excel, PowerPoint
      and Visio follow the open file, show each version that others store as operations on the open
      document (selection, scroll position and undo stay, and undo never takes back what others wrote),
      and store the user's own edits by themselves, combined with theirs. OneDrive announces a change
      over a notification socket (`GET .../subscriptions/socketIo`), and regular checks cover it where
      that fails. Edits of the same place pause the saving and are asked, edits wait while the file is
      locked or the service is unreachable, and AutoSave switches it all off. It is off unless the host
      asks for it. Limits: the unit is a stored version, not a keystroke, and people in Office are not
      shown (the open item under Cloud storage integration); a file that is encrypted, converted or in a
      collaboration room is not followed, and one that may only be saved as a copy is never stored by
      itself; a change that cannot be shown as operations opens the new version in place, with a new undo
      history; it was tested against a stand-in for the service, never against OneDrive itself or a file
      open in Microsoft Office. Evidence: `src/core/embedding/onedrive/live.test.ts`,
      `src/ui/src/files/live-document.test.ts`, `src/ui/src/docx/live/`,
      `src/ui/src/xlsx/live-changes.test.ts`, `src/ui/src/pptx/live/`, `e2e/*/live-changes.spec.ts` and
      `scripts/suite/suite-live-check.mjs` for the Office app.

- [x] **P2** A PowerPoint slide keeps its colours in a forced colours mode (a Windows contrast theme),
      while the editor around it follows the theme, in all five bindings. That covers the background,
      fills, text and its highlight, tables, charts and SmartArt on the canvas, in the thumbnails,
      slide sorter, slide show, presenter view, Reading View, Notes Page, the master views and the
      layout and slide template galleries, in text while it is edited, and in the document a print
      opens. Limits: marks drawn over a slide (selection, guides) keep their usual colours in React, Vue
      and Angular and take the theme's in vanilla and Svelte; the Print dialog's page previews are
      numbered outlines and follow the theme; it was checked in Chromium's emulation of forced colours,
      not under a Windows contrast theme or side by side with PowerPoint. Visio drawings keep their
      colours without a change, as SVG. Word's page and Excel's cells still follow the theme, so text
      colours, highlight, shading and cell fills are not shown there: that is on purpose for Excel's
      grid, and was not compared with Word or Excel. Evidence:
      `src/ui/src/pptx/render/author-colors.test.ts`, `e2e/pptx/forced-colors-slides.spec.ts`,
      `e2e/pptx/layout-gallery-backgrounds.spec.ts`.

- [x] **P2** Word's ruler lies over the page that holds the caret, with the width and margins of that
      page's section, in documents that mix portrait and landscape sections. It holds for pages
      narrower and wider than the canvas, scrolled sideways, zoomed, side by side (Multiple Pages), while
      a header is edited, when a pane or the window changes the canvas and in the cards look; a page
      wider than the canvas now scrolls into view from its left edge. Draft and Web Layout measure
      their one sheet, Outline shows no ruler, and the ruler is not printed. Limits: the editor has no
      vertical ruler (listed as open under Word), Draft draws every section on one sheet with the
      last section's page, and nothing here was measured against Word. Evidence:
      `src/ui/src/docx/ruler.test.ts`, `e2e/docx/ruler-sections.spec.ts`.

- [x] **P1** Every overlap in a OneDrive save can be settled by choosing a version for it, in the Office
      app and in the standalone Word, Excel, PowerPoint (all five bindings) and Visio editors. That
      covers what used to leave only whole files: paragraphs one version split, joined or moved;
      charts with their workbook, SmartArt, pictures and other objects; Excel tables, array formulas,
      threaded comments, names, filters, rules, sheets, and inserted, deleted or sorted rows; every
      part of a Visio drawing; slides, sheets, pages and shapes that one version removed; macros with
      their signatures and ribbon, never mixed from two versions. Where small units do not fit
      together, or there are more than 500, the merge offers larger ones, at last the whole document.
      Every Word and PowerPoint merge, also an automatic one, checks that nothing refers to something
      that is gone. Limits: only whole files can be chosen for a signed package, a file whose format
      changed, a file that cannot be read, and an edited macro project that still carries the
      signature of other code. A saved file does not record moves, so the merge recognises them by content.
      How Office words its own choices is compared with ours from public documentation
      ([OneDrive](../suite/onedrive-integration.md#choose-a-version-for-each-overlap)). Evidence:
      `docx/merge-*.test.ts`, `pptx/__tests__/merge-*.test.ts`, `xlsx/collab/merge-*.test.ts`,
      `visio/collab/merge-*.test.ts` (named cases and random edits), and 261 files
      merged by the final code (every case with one side, the other and mixed choices) opened in Word,
      Excel, PowerPoint and Visio on 2026-12-25 without an error or a repair.

- [x] **P3** Rare cases of a combined OneDrive save. PowerPoint: when both versions move
      slides across one section boundary, sections that fit the merged order of the slides are
      combined, and otherwise the merge asks and names every section that the choice changes; the
      other sections keep what both versions did. Visio: a page, master or style that has the ID of
      a deleted one counts as a new one, so what the other version drew on the old page never lands
      on it; the merge asks whether to keep the old page. A rename stays a rename. Two pages,
      masters or styles never get one name: the added one is numbered (one of them, when both
      versions renamed or added one), and formulas and links that name it follow. Word: when both
      versions add the first footnote or endnote, the file has one set of separators, which the
      settings name; two versions of a separator that someone formatted are a question. Notes that
      Word numbered anew are paired by their paragraph and text. Excel: drawing relationships and
      the parts behind them are matched by what they lead to and what uses them, so numbering them
      anew, or sharing one relationship or picture, is no change. Limits: a new Visio page counts as
      the deleted one when it has the same name, or when it is empty and the old page was empty with
      an automatic name, so a blank page added under the name and ID of a deleted one is dropped
      without a question when the other version deleted that page too; only the highest freed page
      IDs are checked. A page name that a field shows in the text of a shape is the old one until
      the field is updated. Word notes with the same text, without paragraph ids, whose order does
      not tell them apart count as new ones, so the merge may ask about the text that refers to
      them. An Excel drawing whose XML another program wrote in another form still counts as
      changed. Evidence: `src/core/pptx/__tests__/merge-sections.test.ts`,
      `src/core/visio/collab/merge-pages.test.ts`, `src/core/docx/merge-separators.test.ts`,
      `src/core/xlsx/collab/merge-drawings.test.ts` (both sides swapped); two merges of files with
      footnotes that Word saved, two of a deck with sections and six of workbooks with drawings
      opened in Word, PowerPoint and Excel on 2026-12-25 without an error, with the expected notes,
      sections and number of objects. That was before the last changes to names, sections and
      separators, which only the tests cover. No merged Visio file was opened in Visio for this.

- [x] **P2** The opt-in cards look (`data-office-look="cards"`, the suite's Simple view) is even across
      the four editors. In PowerPoint every Format pane row shares two columns and one field size in all
      five bindings. Word, Excel and Visio float their ribbon, panes, canvas or grid, formula bar and
      tabs as the same cards. The default chrome is unchanged; the look is flat below 768px and keeps its
      edges in forced colours. Evidence: `src/ui/src/look-editors.test.ts`, `cards-css.test.ts`,
      `e2e/{pptx,docx,xlsx,visio}/cards-look.spec.ts`, `scripts/suite/suite-simple-view-check.mjs`.

- [x] **P2** Japanese and Korean, in every product and in PowerPoint's animation, SmartArt layout, bevel,
      material and camera names: every string was read and compared with the terms Microsoft publishes
      (2026-12-24), and about 680 were corrected. A table of terms with their source pages is checked in
      CI. Mail merge address and greeting blocks follow Japanese and Korean order, and PowerPoint dialogs
      mounted outside the viewer keep the display language's fonts in all five bindings. Limit: no native
      speaker has read the strings, and some names have no public source; both are recorded, with how to
      suggest a correction, in [Japanese and Korean terms](../shared/japanese-korean-terms.md). Evidence:
      `scripts/checks/japanese-korean-terms.test.mjs`.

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

- [x] **P1** OneDrive save recovery only offered choosing/copying versions: format-aware three-way
      mergers now combine supported independent DOCX/XLSX/PPTX/VSDX edits automatically and rebase
      against the latest revision. The suite reloads the acknowledged combined file. Evidence:
      `src/core/embedding/onedrive/merge-session.test.ts`, each format's `merge-snapshots.test.ts`
      and `scripts/test-support/onedrive-merge-checks.mjs`.

- [x] **P1** Overlapping edits in a OneDrive save could only be settled for the whole file: the Office
      app's recovery dialog now offers a version for each overlap (Word paragraphs, styles and
      formatting; Excel cells, notes, rows and columns; PowerPoint text, shapes and formatting; Visio
      shape text) and saves the result through the same merge checks and revision rule. Overlaps that
      could not be named kept the whole-file choices until the item above. Evidence:
      `src/core/{docx,pptx/__tests__,xlsx/collab}/merge-overlaps.test.ts`,
      `docx/merge-overlaps-random.test.ts`, `visio/collab/merge-snapshots.test.ts`,
      `embedding/storage-session.test.ts`, `src/ui/src/files/save-conflicts.test.ts` and
      `scripts/test-support/onedrive-merge-checks.mjs`. Not compared with Office.

- [x] **P1** An automatic Excel merge could put an edit beside the wrong item: it goes by cell address,
      so a note for Eve landed beside Dee when the other version had inserted a row above both. The
      merge now looks for rows and columns that a version inserted, deleted, sorted or replaced, and
      asks for a version of the whole file when the other version changed a value, format, note, size,
      link, merge, rule or drawing there, or a formula or defined name that refers there. Edits that
      no move reaches still combine. It asks and does not carry the edit along. A saved file has no
      record of a move, so it is read from the content: a row with a single cell that was deleted and
      replaced in place looks like an edited cell. Evidence:
      `src/core/xlsx/collab/merge-moves.test.ts` (rows and columns, each kind of edit, and random
      moves and edits). Not compared with Office.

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

- [x] **P0** 3-D charts draw flat in Word, Excel and Visio: `src/core/chart/render/chart-3d-*.ts`
      now projects `c:view3D` (oblique for right-angle axes, perspective otherwise) and paints
      bar3D, line3D, area3D, pie3D and surface3D with depth ordering and face shading; PowerPoint's
      projection and shading code is shared with it.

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

- [x] **P1** Ordinary charts keep parent labels when two categories have the same name.
      The axis shows separate levels (see the next item), or in Excel and Word the full path, such
      as North / 2026 and South / 2026, when it switches multi-level labels off. PowerPoint's
      editor and slide export then show the innermost level alone. Excel 16 and Word 16 displayed
      both parents before and after a native save and reopen. Both retained the two-column
      reference and the sparse parent labels. Tests cover live edits, transposed ranges,
      row deletion and copies of compact and tabular PivotCharts in
      `src/core/chart/render/category-source.test.ts` and
      `src/core/xlsx/pivot/pivot-chart-combo.test.ts`.

- [x] **P1** Multi-level category labels are drawn as one row per level under the plot, or one
      column per level beside horizontal bars, in Excel, in Word, in the print layouts and in the
      PDF and SVG export of a slide. A data table gets a header row per level, with cells that span
      the categories of a parent. Several levels are text (`c:multiLvlStrRef`), so a date axis
      draws them in bands instead of on a calendar scale. In a small chart the parents take at most
      a third of the chart area and leave the plot a quarter of it: long parents are shortened,
      then the outermost levels are left out, down to the innermost level alone. Charts with one
      level are drawn as before. Renaming, adding or removing a category of a slide chart keeps its
      parents on the slide, in the export and in the saved file, and a parent whose first category
      goes names the next one instead
      (`src/core/pptx/__tests__/integration/chart-category-rows-roundtrip.test.ts`). Limits: the
      spacing, the order of the header rows and the levels left out are our own choice, not compared
      with Office, and one chart draws at most 4,000 parents. See
      `src/core/chart/category-levels.test.ts`,
      `src/core/chart/render/chart-svg-category-levels.test.ts`, `category-source.test.ts` in the
      same folder and `src/core/pptx/converter/static-chart.test.ts`.

- [x] **P1** PivotChart combinations refresh renamed series and multilevel categories.
      Adding or removing series resets the chart to the first plot type when the count
      changes, as in Excel. Excel 16 reopened and refreshed 15 edited workbooks, including
      column, line, area, horizontal bar, radar, pie, pie of pie, bar of pie and doughnut
      plots. See `src/core/xlsx/pivot/pivot-chart-combo.test.ts` and
      `src/ui/src/xlsx/dialogs/pivot-charts.test.ts`.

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

- [x] **P1** The VBA runner can break on entry, on a line or on demand, step into, over
      and out of calls, and return a bounded call stack and scalar locals. Debugging
      is opt-in per run. Cancellation and wall time limits apply while paused
      (`src/core/vba/run/debug.test.ts`).

- [x] **P1** The editor steps through VBA and selected Basic modules, including ByRef
      calls. F9 and the gutter set breakpoints. Locals and Watches show scalar values in
      the selected stack frame (`src/ui/src/vba/session/debug.test.ts` and
      `e2e/xlsx/vba-debug.spec.ts`).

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

- [x] **P2** VBA: `UserForm_Initialize` called in a `With` block of the form's name runs the handler
      again on a loaded form, as calls from the form's module and through its name do. Calls through
      a variable, `CallByName` or the Immediate window stay open. Evidence:
      `src/core/vba/run/form-initialize-call.test.ts`.

- [x] **P2** VBA: macros read and set a list box's `MatchEntry`. Not compared with Office. Evidence:
      `src/core/vba/run/form-review.test.ts`.

- [x] **P2** In a high-contrast (forced-colors) theme, primary buttons such as Share and a Word
      dialog's main button keep their text: `--office-accent-foreground` is CanvasText, and the
      shared, Word, Excel and PowerPoint accent fills use a system colour pair without the browser's
      text background. Marks that are not text use HighlightText or leave the accent. Visio and
      Teams screens were not checked separately. Evidence: `src/ui/src/forced-colors.test.ts`,
      `e2e/a11y/forced-colors.spec.ts`,
      `viewers/pptx/packages/react/src/styles/forced-colors.test.ts` (and the Vue and Angular ones).

- [x] **P2** Word, Excel, PowerPoint and e-mail PDF exports embed OpenType fonts with CFF outlines
      (name-keyed and CID-keyed) on demand via `hasOpenTypeFont` and `loadOpenTypeReader`, and
      `glyphOutlinePath` (`src/core/text/truetype/cff-outline.ts`, `outline.ts`) and
      `pdf-glyph-outlines.ts` decode and map Type 2 CFF cubic outlines. Evidence:
      `src/core/text/truetype/cff-outline.test.ts`,
      `src/core/pdf/write/pdf-opentype-exports.test.ts`.

- [x] **P2** VBA debugger object/array/UDT expansion, inline editing of suspended variables, and
      live paused watch evaluation: wired end-to-end from `vba-interpreter`'s `onPause`
      `DebugInspector` through the Worker protocol and `VbaRunner` (`inspectVariables`,
      `assignPaused`, live `evaluate`; `src/core/vba/run/debug.ts`, `protocol.ts`, `validate.ts`,
      `runner.ts`, `worker/session.ts`) into `<office-ui-vba-editor>` (`src/ui/src/vba/session/run.ts`,
      `editor/debugger.ts`, `editor/debug-panel.ts`, all 7 locales). Evidence:
      `src/core/vba/run/inspect.test.ts`, `src/ui/src/vba/session/debug.test.ts`,
      `src/ui/src/vba/editor/vba-editor.test.ts`.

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

### Insert Icons

- [x] **P1** A grouped Excel icon keeps its Graphics Fill even without a picture style.
      `src/ui/src/xlsx/grid/group-pictures.test.ts` covers a cropped icon after changing
      the theme, undo, redo and reopen. In `e2e/xlsx/picture-styles.spec.ts` all six viewers
      matched the centre colours of the standalone and grouped icons and their styled and
      plain neighbours. Excel 16.0 build 20625 exported the same four colours to PDF before
      and after a native save and reopen.
- [x] **P1** Graphics Fill of icons in theme colours: Word, Excel and PowerPoint offer the theme
      colours with their lighter and darker variants, the standard colours and a custom one, and
      save a theme pick as `a:schemeClr`, so the icon follows the theme. Word and Excel also draw
      scheme colours in picture effects on screen, which they left out before
      (`src/ui/src/form/graphics-fill.ts`, `docx/picture-paint.ts`, `docx/print-picture.ts`,
      `xlsx/grid/picture-frame.ts`, `pptx/render/ribbon-galleries/graphics-fill-gallery.ts`,
      `src/core/pptx/core/utils/theme-switching.ts`). Tests:
      `src/ui/src/form/graphics-fill.test.ts`, `xlsx/grid/picture-frame.test.ts`,
      `docx/print-picture.test.ts`, `pptx/render/ribbon-galleries/picture-adjust-galleries.test.ts`,
      `src/core/pptx/core/utils/theme-switching.test.ts`. Limits: solid colours only; grouped Excel
      pictures without a picture style do not show the fill.

- [x] PowerPoint, Word, Excel and Visio offer a bundled, searchable gallery with color selection
      and batch insertion. Selection persists while searching.

- [x] PowerPoint, Word and Excel save icons as SVG with a PNG fallback. Visio saves native
      vector paths that resize and can be recolored with the existing Line control.

- [x] **P1** Graphics Fill recolors selected SVGs in PowerPoint, Word and Excel using a DrawingML
      color replacement effect. Visio uses its native Line control on inserted vector icons.

- [x] **P1** PowerPoint Graphics Fill accepts a custom solid colour for an SVG, stores it in Recent Colors, and saves and reloads it in the deck. See `e2e/pptx/insert-graphics.spec.ts`.

### Symbol-font fallback (#290)

- [x] PowerPoint's common Wingdings bullets and mapped Symbol/Wingdings text have
      Unicode substitution and an offline bundled symbol font fallback in the
      shared renderer. Evidence: `symbol-bullet-paragraph.test.ts`,
      `symbol-font-fallback.spec.ts`.

- [x] Word, Excel, PowerPoint and Visio browse and insert Unicode equivalents for Symbol,
      Wingdings, Wingdings 2, Wingdings 3 and Webdings. The dingbat mappings use the published
      WG2 N4384 source references. Word exposes these through Insert > Symbol > More Symbols.

- [x] **P2** E-mail to PDF lays CSS grids out in rows and columns: track lists with lengths, shares,
      `minmax()` and `repeat()` (`auto-fill` and `auto-fit` too), gaps, items on lines, spans and
      named areas, and automatic placement along rows or columns. The layout turns a grid into a
      table once it knows the width, so spans and page breaks are those of tables. The HTML export
      keeps the same track lists. Limits: line names, `dense`, `subgrid`, `order` and `calc()` are not
      read, an item over another is printed under it, and counts are bounded (50 columns, 1000 named
      rows or 50 with `grid-auto-flow: column`, 5000 items). Compared with the CSS specification,
      not with Outlook or a browser.
      Evidence: `src/core/email/pdf-layout-grid.test.ts`, `src/core/email/html-export.test.ts`.
- [x] **P2** E-mail to PDF draws the patterns and masks of inline `<svg>` drawings: patterns as
      repeating vector tiles for fills and strokes (`patternUnits`, `patternContentUnits`, `viewBox`,
      `patternTransform` and a chain of `href`), and masks by luminance or alpha with their units,
      also within masks. Limits: text in a tile is left out, a pattern on text is black and one in a
      pattern is one of its colours, a mask that is not drawn exactly as written is left out, a
      mask within a pattern, clip path or marker is not applied, and copies, nesting (4 masks) and tiles (10,000 per shape) are bounded; each is reported as `drawing`. Rendered with
      one PDF viewer and compared with the SVG specification by eye, not with a browser or Outlook.
      Evidence: `src/core/email/pdf-svg-servers.test.ts`.
- [x] **P2** An ordinary RTF `.msg` body keeps the tables within its table cells (`\itap`,
      `\nestcell`, `\nesttableprops`) with their column widths, borders, shading and merged cells, in
      the PDF and in the message's HTML. Tables nest eight deep; a deeper one
      joins the one above it. A nested table's own indent, alignment and cell margins are not read, as
      for outer tables. Checked with RTF written for the tests, not with a message saved by Outlook.
      Evidence: `src/core/email/rtf-nested.test.ts`.
- [x] **P2** E-mail to PDF breaks a flex row that wraps (`flex-wrap`) into lines, with its row and
      column gaps, its items growing into the room left on each line up to their `max-width`, and
      `justify-content` applied to every line (`email/layout-wrap.ts`). Boxes set side by side with
      `display: inline-block`, such as the columns of a mail that stack on a phone, print as columns
      and go on to a next line when the page is full (`email/html-columns.ts`); a box alone, buttons
      without a width, and sized boxes of plain text with other text beside them stay in the line.
      An ordinary RTF body keeps the borders of its
      paragraphs (those with the same borders share a frame) and of its table rows, which its cells
      take unless they have their own. Not compared with a browser or with Outlook. Evidence (not
      native): `src/core/email/pdf-layout-wrap.test.ts`, `src/core/email/rtf-border.test.ts`.

## Excel

- [x] **P1** Query tables and connections open in Excel without repair: 33 workbooks, refreshed,
      resized, renamed, copied and deleted. Queries whose name a defined name may not have keep it.
      Files of releases up to 3.4.1 are repaired by the next save
      (`xlsx/write/query-tables.test.ts`, `xlsx/write/query-names.test.ts`,
      `src/core/scripts/xlsx-acceptance-queries.ts`); Excel 16.0 build 20625, 2026-12-27.

- [x] **P2** Slicers (a co-author's included), sheet views and `x14` icon rules open in Excel
      without repair, and colour sorts in views saved by Excel are applied
      (`xlsx/edit/named-view-filters.test.ts`, `src/core/scripts/xlsx-acceptance-slicers.ts`,
      `src/core/scripts/xlsx-acceptance-views.ts`); Excel 16.0 build 20625, 2026-12-27.

- [x] **P1** PivotTable options (formats, conditional formats, error and empty texts, date report
      filters, timelines, calculated fields and items) give Excel's numbers and survive its refresh
      (`xlsx/pivot/options.test.ts`, `src/core/scripts/xlsx-acceptance-pivot-options.ts`); Excel 16.0 build
      20625, 2026-12-27.

- [x] **P2** Stop If True on colour scales, data bars and icon sets holds back the rules below, as
      on Excel's screen and in its PDF (`xlsx/layout/cf-stop.test.ts`); Excel 16.0 build 20625,
      2026-12-27.

- [x] **P2** Value, custom-list and left-to-right sorts (including hidden columns), filter criteria,
      theme tints and frozen panes match the recorded cases in `xlsx/edit/behaviour-excel.test.ts`
      and `xlsx/filter-menu.test.ts`. A table slicer has one item for texts that differ only in
      case (`xlsx/slicer/edit.test.ts`, Excel 16.0 build 20625, 2026-12-27). Cell colour, font
      colour and icon sorts match the recorded row order for one or several levels, On Top and
      On Bottom (`xlsx/edit/sort-colors-excel.test.ts`, `record-xlsx-sort-colors.ps1`, 2026-12-05).

- [x] **P2** Worksheet AutoFilter literal equality, blanks and nonblanks use the displayed value.
      Across nine rows with different formats, text, a formula and an empty cell, `=10 OR >100`
      shows IDs 1, 5, 8 and 9, and nonblanks show 1, 2, 3, 5, 8 and 9. Clear restores the rows
      excluded by those criteria after reopening. A manually hidden match stays hidden in the
      editor. Excel 16.0 build 20625 recordings on 2027-01-01 also cover wildcards, typed inequality,
      errors and year, month and day groups stored in `xlrd2`. After export, Excel reapplied
      all 73 filters to the same rows as its own files, including the standard date groups.
      Fresh filters in the editor matched 70 of 73. Three comparisons used a regional short
      date for built-in format 14. See `xlsx/edit/filter-display-excel.test.ts`,
      `xlsx/write/filter-date-groups-excel.test.ts`, `src/ui/src/xlsx/dialogs/custom-autofilter.test.ts`,
      and `e2e/xlsx/filter-dropdown.spec.ts`.

- [x] **P2** With active filter criteria, Shift Up deletes the visible rows whole after asking, and
      deleting whole rows keeps the hidden ones: 162 and 49 recorded cases plus 45 whole-row
      deletes, apart from the differences the checklist lists
      (`xlsx/edit/filter-shift-up-excel.test.ts`, `xlsx/edit/filter-shift-up-objects.test.ts`,
      `vba/run/excel-edits/cells.test.ts`); Excel 16.0 build 20625, 2026-12-27.

- [x] **P2** The worksheet PDF export prints right-to-left sheets from the right edge in the Excel
      profile: the first column, print titles and row headings at the right margin, the next page
      across with the columns further left, and merges, borders, drawings and overflowing text
      placed to match (`xlsx/pdf-export/right-to-left.test.ts`). Limits: the Calc profile still
      prints left to right and says so.

- [x] **P2** Right-to-left sheets are shown from the right in the grid, Page Layout view, Print
      Preview and browser print: headings, frozen and split panes, scrolling, selection, fill,
      resizing, drawings, popups and the cell editor use one mapping
      (`src/core/xlsx/layout/right-to-left.ts`). Arrow keys move the way they point, Tab and Home
      follow the columns, and Page Layout > Sheet Right-to-Left turns a sheet with undo. Align,
      Group and Ungroup use the sides seen, and linked windows of different directions show the same
      columns. PDFs exported by Excel 16 confirm the first column and row headings at the right, the
      left border at the right, icons at the left, sparklines and diagonals not mirrored, and header
      and footer sections in place; its object model and saved files confirm Align and Group.
      Evidence: `layout/right-to-left.test.ts`, `ui/grid/geometry-right-to-left.test.ts`,
      `edit/arrange-right-to-left.test.ts`, `src/ui/src/xlsx/grid/right-to-left.test.ts`,
      `src/ui/src/xlsx/windows/windows.test.ts`, `e2e/xlsx/right-to-left-sheet.spec.ts`.

- [x] **P2** Cells follow their text direction (`alignment/@readingOrder`) in the grid, the cell
      editor, Print Preview, browser print and the PDF, and Format Cells > Alignment > Text
      direction is kept in xlsx, xlsb, ods and copied HTML. The rules are those measured in PDFs
      exported by Excel 16: Context reads the first character that is no space or line break; a set
      direction reorders text, numbers, dates and errors but does not move them; General text is at
      the side of its first letter, with ASCII signs up to the slash, newer currency signs and emoji
      counted as left to right; Fill follows a set direction, Justify and Distributed do not; the
      indent is measured from the side of the text and long text runs away from it. Evidence:
      `layout/reading-order.test.ts`, `pdf-export/reading-order.test.ts`,
      `src/ui/src/xlsx/grid/reading-order.test.ts`, `e2e/xlsx/reading-order.spec.ts`. Limits: the
      Calc profile does not follow it.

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

- [x] **P2** Worksheet PDF prints the pictures and charts inside a group, nested groups included,
      at the group's place and scale and in its order (`pdf-export/paint-group-members.ts`). A
      picture follows a turned or flipped group; a chart in one is reported as left out, as is a
      picture that cannot be decoded. Not compared with Excel's PDF. Evidence:
      `src/core/xlsx/pdf-export/paint-group-members.test.ts`.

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

- [x] **P2** Automatic rows (AutoFit, rows without a saved height on screen and in print) follow
      the font family as well as the size (#738): Excel's measured rows for 27 families
      (`src/core/xlsx/layout/row-line-heights.generated.ts`). Calibri and unmeasured families keep
      Calibri's table.

- [x] **P3** Automatic rows follow the bold, italic and bold italic faces too: Excel's measured
      rows for the same families and Calibri, kept as the pixels each face adds to the regular row
      where it differs (23 family faces, among them bold Arial, Times New Roman and Courier New).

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

### File format and preservation

- [x] **P2** Insert Cells and Delete Cells on conditional formats and validations with several
      ranges match every recorded Excel answer: the 72 multi-range bands (stored order, formulas and
      the cells they apply to) and the two delete cases whose anchor lies in none of the ranges
      (`#REF!` for the cell that lost its target, `B1048575` for the others). The recorded refusals
      around AutoFilters, sorts and table headers are replayed too
      (`xlsx/edit/structural-shifts.test.ts`, `edit/band-rule-ranges.ts`). Limits: with active
      criteria, Shift Up over rows that run past the filter's last row still differs (two recorded
      cases, `B2:D4` and `B2:D2`), and deleting two table columns as one two-area selection is not
      modelled.

- [x] **P1** PivotTables with formats, conditional formats and texts for errors and empty cells of
      their own (`formats`, `conditionalFormats`, `missingCaption`, `showMissing`, `errorCaption`,
      `showError`) load as editable instead of read-only. An untouched report is saved byte for
      byte. In the model the formats name fields and items, so a save writes the indexes of the
      layout it writes and leaves out references to items, fields and value fields that are gone. On
      refresh, filter, layout change and undo the cell styles and the ranges of the report's rules
      follow their items where the layout keeps them, rule priorities are renumbered in the report,
      a filter that would hide every cell of a rule is refused with a reason, and deleting the
      report removes its rules. The texts are shown where values are computed
      (`pivot/own-formats.test.ts`, `write/pivot-rules.test.ts`). Limits: rules in the `x14`
      extension, and areas given by position or relative, keep a report read-only; such a report is
      not sent to a shared room; the look of a hidden item is remembered only in the session. The
      tests add ECMA-376 markup to Excel's own fixtures: no workbook saved by Excel with these
      options was available, and nothing written has been opened in Excel.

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

- [x] **P1** Excel add-ins retain their `.xlam` package type and unchanged VBA project on save.
      Excel 16 reopened an edited add-in as format 55 with the edited cell and original project
      ([native check](../xlsx/dev/parity-status.md#excel-add-ins), `src/core/xlsx/write/vba.test.ts`).

- [x] **P1** Excel Save keeps add-ins and VBA projects in an Excel package even under a misleading
      OpenDocument name. Save As asks before creating a macro-free `.ods` copy and keeps the
      original open with unsaved changes (`src/ui/src/xlsx/ods-files.test.ts`).

- [x] **P2** Turned shapes, straight connectors and elbow connectors transfer to and from `.ods`
      and `.fods`. A shape's `draw:transform` (rotate, scale, translate and matrix; a skew is
      reported) becomes its place, size and rotation (`xlsx/ods/transform.ts`), with angles in
      radians as ODF 1.4 has them and turning counterclockwise, which the standard leaves open and
      applications do. An elbow connector is read from its `svg:d` path and written with one, its
      bends kept (`xlsx/ods/connectors.ts`); without a path its course is up to the application, so
      it is reported instead. A shape Excel saved near a quarter turn keeps its sides, though its
      anchor has them swapped. Links to the joined shapes are reported as lost both ways. Not opened
      in Excel or another application. Evidence (not native): `src/core/xlsx/ods/connectors.test.ts`,
      `src/core/xlsx/ods/shapes.test.ts`.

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

- [x] **P2** Slicers and timelines are shared in a room: inserting, moving, restyling, reconnecting
      and deleting one reaches everyone (at most 1,024), and tables that two people add at the same
      moment get ids and names of their own that slicers, sheet views and PivotTables follow. What
      they select reaches everyone as the filter of the table or PivotTable. The last change to a
      slicer wins and scroll position stays local. Evidence:
      `src/core/xlsx/collab/share-slicers.test.ts`, `src/core/xlsx/collab/table-ids.test.ts`.

- [x] **P2** Icon rules with icons of the user's own choice (`x14:iconSet/@custom`, with No Cell
      Icon) or a formula that turns them on are read, drawn, filtered and sorted by, written and
      shared, and the icons can be chosen in the rule dialog; rules and sorts with the 3 stars, 3
      triangles and 5 boxes are read and written in the `x14` extension. The `x14` icon rules of a
      PivotTable are drawn, filtered and sorted by but stay as read, and rules added, removed or
      reordered keep the report's priorities and the order around rules kept as read. Nothing
      written was opened in Excel. Evidence: `src/core/xlsx/write/conditional.test.ts`,
      `src/core/xlsx/write/pivot-rules.test.ts`, `src/core/xlsx/edit/pivot-icon-rules.test.ts`,
      `src/core/xlsx/collab/share-rules.test.ts`, `src/ui/src/xlsx/dialogs/cf-rule.test.ts`.

- [x] **P2** An icon rule of an older set with a threshold on another sheet, which a file keeps in
      the `x14` extension, is a rule of the sheet: it is listed in the rules manager, edited,
      duplicated, copied, cleared, renumbered and undone, its thresholds follow rows, renamed and
      deleted sheets, and others in a room see it. A save puts it in the extension with its id while
      a threshold is on another sheet, and among the plain rules otherwise. The rule dialog takes a
      formula (`=Limits!$A$1`) for an icon's value of any type. Nothing written was opened in Excel.
      Evidence: `src/core/xlsx/edit/sheet-icon-rules.test.ts`,
      `src/core/xlsx/collab/share-icon-rules.test.ts`, `src/ui/src/xlsx/dialogs/cf-rule.test.ts`,
      `src/ui/src/xlsx/dialogs/cf-manager.test.ts`.

- [x] **P2** The rule dialog of an icon set has a field for the formula that turns the icons on
      (`x14:cfRule/xm:f`): it is shown, changed and cleared there, read in R1C1 when the workbook
      uses it, and an equals sign alone is refused as in the other formula fields. A rule made here
      has not been opened in Excel. Evidence: `src/ui/src/xlsx/dialogs/cf-rule.test.ts`.

- [x] **P2** Insert cells and delete cells (a band) keep a hyperlink range that the shift only
      partly crosses, and move, resize or remove one that the band covers, as measured in Excel 16
      (`src/core/xlsx/edit/shift-hyperlinks.test.ts`).

- [x] **P2** Worksheet shapes, text boxes, connectors and groups turned by 45 to 135 or 225 to 315
      degrees keep their proportions. Excel saves their anchor with the width and height swapped
      about the centre; the grid, moving, resizing, the size fields, grouping, the PDF export and
      `.ods` follow that rule (`xlsx/layout/turned-box.ts`), and Arrange > Rotate, Ungroup, Ink to
      Shape and opening an `.ods` write such anchors. A file an earlier release saved unswapped is
      recognised by the size in the shape's own transform and corrected when it is read, unless
      resized cells leave that in doubt. Pictures are not treated so, because no Excel measurement
      of theirs is recorded. Tests: `xlsx/layout/turned-box.test.ts`,
      `ui/src/xlsx/grid/shapes.test.ts`.

### Calculation

- [x] **P2** XIRR searches the rate as Excel 16 does: a bracket grown from the guess, then halved
      (`xlsx/formula/functions/xirr.ts`). Evidence: 1,412 searches recorded in Excel 16.0.20625
      (`__fixtures__/excel-xirr-search.json`), `xirr-excel.test.ts`, which lists 13 differences.

- [x] **P2** A slow recalculation after an edit no longer holds the page: past 100 ms the engine
      keeps the formulas it has not reached (`xlsx/formula/engine-resume.ts`), the editor computes
      them in short slices, repaints as values settle and shows `Calculating: n%` in the status
      bar (a polite live region says when it starts and ends). Typing, clearing, formatting,
      inserting and deleting, renaming, undo, redo, F9 and Shift+F9 join the queue; saving,
      exporting, printing, copying, macros, Goal Seek and data tables finish it first, and an
      `EditSession` without `calculationSlice` stays synchronous. `session-slices.random.test.ts`
      compares random edits (spills, circular references with and without iteration, volatile
      functions, manual mode, collaborators' edits) over a calculation cut after every formula
      with the same edits calculated at once; `session-slices.test.ts`,
      `collab/calculation-slices.test.ts` and `calc-slices.test.ts` cover the rest. Not compared
      with Excel, whose own cadence and wording were not measured.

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

- [x] **P2** When one person renames a sheet while another deletes it, Undo of the deletion
      restores the sheet under the name it had when deleted. Both editors and people joining
      later see the same tabs and save the same data. Checked both client and sync orders,
      repeated Undo and Redo, name and id collisions and save and reopen with and without
      the original workbook (`src/core/xlsx/collab/sheet-undo.test.ts`). A third editor can
      rename the other tab before or during recovery. Excel 16 opened both editors' files
      and both late joiners' files with the original tab names and cell values, without repair.
      In 12 workbooks saved during deletion and 12 after Undo, Excel 16 recalculated a
      direct reference and a defined name as `#REF!` and then with the restored value. A new
      reference to a replacement tab kept its own value whichever tab received the suffix
      (`src/core/xlsx/collab/sheet-undo-formulas.test.ts`).

- [x] **P2** TIFF pictures show in the browser in Excel and Word, as in PowerPoint. Browsers draw
      no TIFF, so the views draw a PNG of the picture's first image (`drawingml/browser-picture.ts`,
      the same decoder PDF export uses) and the file keeps its TIFF. In Excel: pictures and picture
      fills over the grid, the sheet background, and header and footer pictures in Page Layout,
      Print Preview and printing. In Word: every picture drawn from the document's parts, on the
      editing surface and on Print Layout's pages. A TIFF the decoder cannot read keeps its own
      bytes, for a browser that draws it. Evidence: `src/core/drawingml/browser-picture.test.ts`,
      `src/ui/src/docx/image-media.test.ts`, `src/ui/src/xlsx/grid/drawings.test.ts`,
      `src/ui/src/xlsx/grid/sheet-background-tiff.test.ts`,
      `src/ui/src/xlsx/page-views/page-views.test.ts`, `src/ui/src/xlsx/print-header.test.ts`.

- [x] **P1** Shared workbooks carry shapes, text boxes, WordArt, lines, groups with their pictures
      and charts, built-in SmartArt, form controls with their linked cells, drawing order, theme,
      named cell styles, calculation and outline settings, sheet backgrounds, header and footer
      pictures and custom views. Before, each stayed with the person who made it. Evidence:
      `share-*.test.ts` and `older-room.test.ts` in `src/core/xlsx/collab`; random sessions of two
      and three people, also with an earlier version in the room; saved files opened in Excel
      without repair (2026-12-27).
- [x] **P2** A form control that moves but does not size with cells keeps its size when rows or
      columns in it are inserted, deleted, resized or hidden, and one that does neither keeps its
      place, also after undo and while a sheet view hides its rows. In a shared workbook the others
      get the setting too, and their saved file has it. In
      the file Excel wrote for `excel-shapes.xlsx`, `x:SizeWithCells` stands at the controls that do
      not size, and [MS-OI29500] says Excel reads `x:MoveWithCells` the other way round; the files saved here were read back by this library, not by
      Excel. Evidence: `xlsx/edit/control-size.test.ts`, `xlsx/write/form-buttons.test.ts`,
      `xlsx/collab/share-controls.test.ts`.
- [x] **P2** The cell a text box or shape is linked to, also in a group, follows inserted and deleted
      rows and columns, moved cells and renamed and deleted sheets, with undo and when saved. Before,
      it did not, shared or not. In a shared workbook it moves once for everyone, only what changed
      is sent, and members of groups keep the macros each file has. Evidence: `xlsx/edit/text-links.test.ts`.
- [x] **P2** Shared workbooks carry extended charts (waterfall, histogram, Pareto, box and whisker,
      treemap, sunburst, funnel and map): the chart travels as checked data, each editor writes its
      own parts, and an edit, move, hide, delete or undo reaches everybody. Styles, map outlines and
      extensions stay with the file that has them, also through another person's edit. A chart that
      cannot travel keeps its slot, and the editor says so when it is inserted or edited. An
      inserted chart can be edited before it is saved, and a hidden one in a file opens hidden.
      Evidence: `src/core/xlsx/collab/share-chart-ex.test.ts` and `share-late.test.ts` (saved files are
      read back by our reader, not opened in Excel).
- [x] **P2** Shared workbooks carry pictures linked to a web address: the address and the look of the
      frame, with moves, hiding, deletes and undo. Receiving one requests nothing; it is drawn under
      the same `allowExternalContent` rule as one in a file. Recolouring, macros and click links stay
      with the author's file. Evidence: `src/core/xlsx/collab/share-linked-pictures.test.ts` (saved
      files are read back by our reader, not opened in Excel).
- [x] **P2** Shared workbooks carry 3D models: the GLB file, its preview, name, scale and place,
      within the limits of embedded files, with moves, deletes and undo. The editor says so when a
      model stays on the device. Evidence: `src/core/xlsx/collab/share-models.test.ts` (saved files
      are read back by our reader, not opened in Excel).
- [x] **P2** When two people delete opposite sheets of a two-sheet workbook at once, the
      editors agree on one populated sheet and keep its shared key. A new arrival cannot seed a
      blank workbook while recovery is pending. `src/core/xlsx/collab/last-sheet.test.ts` and
      `session.test.ts` cover both delivery orders, an older writer, a delayed writer, hidden
      sheets, undo and redo of edits made before recovery and the original writers leaving.
      Desktop Excel 16.0 build 20625 opened, saved and reopened all six files from two delivery
      orders and three participants with the same visible sheet and A1 value. For three simultaneous
      deletions, tests cover combined delivery and all six separate delivery orders. In each order
      Excel reopened all three copies with the same surviving sheet, its latest edit and the
      very hidden sheet intact. The concurrent edits ran in local Yjs sessions.
- [x] **P1** Everybody in a shared workbook can save after a sheet with a table was duplicated in it
      (`xlsx/collab/table-ids.test.ts`).
- [x] **P1** Recorded Excel macros: copy, cut, paste, insert, delete, clear, borders, alignment,
      sizes, theme and palette fonts, sort, filter, fill, replace, and adding, copying, moving and
      deleting sheets run through the editor's own commands, each call one undo step, within sheet
      protection and fixed limits (100,000 cells or 20,000 rows a call). Calculate, NewSheet,
      BeforeDoubleClick and BeforeRightClick are raised. Forms known but not carried out raise error
      445 with the member's name; members that are not declared raise 438. Compared with Excel
      16.0.20625 through its object model where the [VBA
      guide](../shared/vba.md#recorded-macros-in-excel) says so. Tests:
      `src/core/vba/run/excel-edits/*.test.ts`, `src/ui/src/xlsx/vba-sheets.test.ts`,
      `e2e/xlsx/vba-events.spec.ts`.

- [x] **P2** No Cell Icon holds back an icon rule below it, with or without Stop If True, as in a
      PDF from Excel 16.0.20625 (`xlsx/layout/cf-evaluator.ts`). Evidence: `cf-stop.test.ts`,
      `write/conditional.test.ts`.

- [x] **P1** A button, picture, shape or chart runs its macro from a linked workbook. The click
      names the macro, file and link address; the file comes from the host or the user and has its
      own message bar and consent. The open workbook's event handlers run only while its own macros
      are enabled. One macro runs at a time, and every save, export and automatic save waits for it, in Word, PowerPoint and Visio too (`src/ui/src/vba/session/turns.ts`). At most four linked files, released with the workbook;
      hosts turn it off with `customization.activeContent.linkedMacros`. Evidence:
      `src/ui/src/xlsx/linked-macros.test.ts`, `src/core/vba/run/excel-linked.test.ts`,
      `e2e/xlsx/linked-macro.spec.ts` (six frameworks). Not compared with desktop Excel.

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

- [x] **P1** PDF export draws shape soft edges, glow, inner shadows and reflections. What is
      blurred is a picture or a soft mask; the shape itself, and a sharp reflection, stay vector
      (`src/core/pdf/write/pdf-svg-effects.ts`). A `pymupdf` render of the six cases matches
      Chromium's drawing of the same SVG by eye. A blurred copy holding a picture, a pattern or
      text in a font that is not embedded stays sharp, and the notes say so.

- [x] **P1** Shapes draw their 3-D rotation, extrusion and bevel in the grid, and rotation and
      extrusion in PDF export. The face and its depth follow the measured camera presets and the
      scene camera the other products use (`drawingml/shape-camera.ts`), the sides are swept from
      the outline (`xlsx/layout/shape-solid.ts`), and bevels use PowerPoint's lighting filter.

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

- [x] **P1** Editors in a shared Excel workbook see supported embedded XLSX, DOCX, PPTX
      and VSDX files, their icons or previews, moves, edits and deletions. Per-person Undo and
      Redo reach other editors and people who join later. `xlsx/collab/share-objects.test.ts`
      checks concurrent changes, distinct copies, older rooms and save and reopen.
      `xlsx/collab/share-object-checks.test.ts` checks malformed entries, delayed files and
      moves and deletions while a file is arriving and per-sheet limits, including two
      people filling the last slot at once. `src/ui/src/xlsx/collaboration.test.ts`
      checks two editors in the same room. `e2e/xlsx/embedded-object.spec.ts` checks a
      paste, remote edit and local Undo across two tabs. Excel 16 reopened and resaved files from three
      editors after concurrent edits and pastes. All three kept the edited workbook and both
      independent copies with their cell contents and positions.
- [x] **P1** Excel Home font commands update the selected property on each rich-text run.
      Runs without a font still follow the cell. Excel 16.0 build 20625 reopened the editor's
      `.xlsx` and showed both letters of `AB` bold at 18 pt with only A italic, matching
      Excel's `Range.Font` result. Native reopen also checked Arial, a tinted theme colour
      and clearing bold. `xlsx/ui/commands/font.test.ts` covers sparse whole columns,
      disjoint selections, save and reopen, and one-step undo and redo across two peers.
      `vba/run/excel/characters.test.ts` covers the shared run editing logic for macros.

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

- [x] **P1** Ctrl+C and Ctrl+V copy a selected embedded Office file within an Excel workbook.
      Each paste has its own file, preview and undo step. The original and its copies can be
      edited or deleted separately. Excel 16 opened and resaved the copies without repair.
      With its 14.5 pt rows, the duplicate matched Excel's own size and 12 pt offset on each axis.
      See `xlsx/edit/clipboard-object.test.ts`, `src/ui/src/xlsx/clipboard-object.test.ts`
      and `e2e/xlsx/embedded-object.spec.ts` (all six bindings).

- [x] **P2** Embedded Office files in Excel can be cut, and several can be copied or cut at once. They
      keep their places relative to each other and their stacking order; the cut and each paste are
      one undo step. Another workbook on the same page can take them, also after the first one was
      closed, while an Excel editor stays on the page. It checks each file as Insert > Object does, so
      a file with macros is refused. Cut on the ribbon leaves the files in place if the browser refuses
      the clipboard. Paste Special offers the object or, unless it is EMF or WMF, its preview as a
      picture. Not compared with desktop Excel. See
      `xlsx/edit/object-clipboard.test.ts`, `src/ui/src/xlsx/clipboard-object.test.ts` and
      `e2e/xlsx/embedded-object.spec.ts` (2027-01-02).

- [x] **P1** Insert > 3D Models embeds a self-contained GLB 2.0 with a PNG preview. Insert > Object
      embeds an existing DOCX, XLSX or PPTX as a worksheet icon. The original bytes survive
      save and reopen, and the embedded Office file can be downloaded from its icon.

- [x] **P1** Insert > 3D Models also takes OBJ (with its MTL and PNG or JPEG pictures picked
      together), STL (text and binary), PLY (text and binary in both byte orders, with colours) and
      3MF (components, build items, units, base materials, colour groups and textures), and embeds
      each as a self-contained GLB 2.0. The scene is scaled so the default camera frames the model.
      `drawingml/model-import/*.test.ts`; the GLB loads in three's `GLTFLoader`
      (`src/ui/src/pptx/render/model3d-import.test.ts`). Written from the public format
      descriptions, not compared with Office; what is left out is in the open list (2026-12-23).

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
      Open: a nested group is rebuilt from the model, so its own effects, fill, locks
      and `descr`/`hlink` are lost when it is grouped again or ungrouped; a group holding an
      `mc:AlternateContent` child (a form control) is refused; Group and Ungroup are disabled for
      charts while the workbook is shared (members are not shared); hiding form controls, slicers,
      ink, 3-D models and embedded objects, and turning the last three, are unmeasured and stay
      disabled; group items cannot yet be hidden one by one or picked on the grid; the Selection
      Pane's group items are a labelled nested list, not an arrow-key tree; Regroup numbers the
      group by the highest name in use, where Excel keeps counting its object ids.

- [x] **P1** Data: Queries & Connections is a docked pane with a Queries and a Connections page; it
      follows edits and undo (`connections-pane.test.ts`, `e2e/xlsx/data-connections.spec.ts`).

- [x] **P1** File > Options > Data sets CSV automatic conversion and warning preferences for
      File > Open and Data > Get Data > From Text/CSV (`e2e/xlsx/data-connections.spec.ts`).

- [x] **P2** Review > Notes (New, Edit, Delete, Previous, Next, Show/Hide, Show All, Convert to
      Comments), Review > Check Accessibility (inspection pane with go-to and fixes), host-provided
      Spelling (F7), Thesaurus and Translate (disabled with a reason without a provider), File >
      Close with the unsaved-changes prompt, File > Account with a host profile, and Help >
      Help, Training and Feedback as host links (`e2e/xlsx/review-notes-accessibility.spec.ts`,
      six bindings; Convert to Comments reopened by Excel 16 with threaded comments).

- [x] **P2** View > Window: New Window, Arrange All, Hide, Unhide, View Side by Side and Switch
      Windows work for the windows of one workbook in every binding; each window has its own sheet,
      scroll position, selection, zoom, mode, panes and view toggles. Only the first window is saved
      and shared, view edits of the others are not undo steps, and tiled and cascaded sizes are not
      measured. Evidence: `src/core/xlsx/ui/window-views.test.ts`,
      `src/ui/src/xlsx/windows/windows.test.ts`, `e2e/xlsx/windows.spec.ts`.

- [x] **P2** View > Window has Synchronous Scrolling (on with View Side by Side; the two windows
      keep the distance they have when it is turned on again) and Reset Window Position. A bar
      between the compared windows gives one of them more of the screen, with the mouse or the arrow
      keys, and the reset puts them one above the other at equal size. Arrange Windows shows
      "Windows of active workbook", ticked and fixed with the reason, as the editor shows one
      workbook. Not compared with Excel's sizes. Evidence:
      `src/ui/src/xlsx/windows/windows.test.ts`, `e2e/xlsx/windows.spec.ts`.

## Word

- [x] **P2** Word PDF export decodes Adam7 PNGs and supported 32-bit floating-point TIFFs
      without a host decoder. `docx/pdf-export/export-pdf-graphics.test.ts` checks grayscale
      pixel values for both; `drawingml/raster-decode.test.ts` checks Adam7 palette and alpha.

- [x] **P2** Word PDFs write the selectable space between a generated heading number and its text in
      the label's own run as Word does (`docx/pdf-export/export-pdf-label-tab.test.ts`). Limit:
      right-to-left labels keep the label's face.

- [x] **P2** Chart titles, axis titles and tick labels are drawn with their authored turn
      (`a:bodyPr` `rot` and `vert`: level, 90 and 270 degrees, slanted, stacked), and the plot
      reserves room from the turned box. Shared renderer for Excel, Word and PowerPoint export
      (`src/core/chart/text-orientation.ts`, `render/chart-svg-title-box.ts`,
      `chart-svg-stacked-text.ts`, `chart-svg-tick-labels.ts`) and PowerPoint's own renderer in all
      five bindings (`src/ui/src/pptx/render/chart-turned-text.ts`, `chart-axis-title-layout.ts`,
      `chart-tick-label-turn.ts`, `chart-title-turn.ts`). PowerPoint axis titles also have a band of
      their own, and bar, scatter and date axes show their titles. Tests:
      `src/core/chart/text-orientation.test.ts`, `src/core/chart/render/render-turned-text.test.ts`,
      `src/ui/src/pptx/render/chart-turned-text.test.ts`, `chart-from-neutral-axes.test.ts`,
      `chart-svg.turned-title.test.ts`, plus cases in the React, Vue, Svelte and Angular chart
      tests. Limits: East Asian vertical text turns as a whole; room limits are not measured from
      Office; 3-D and ChartEx plots in PowerPoint draw no axis titles.

- [x] **P2** Escape closes the Navigation pane from its search box, a result, a heading or
      the close button and returns focus to the document. See `e2e/docx/heading-navigation.spec.ts`.

- [x] **P2** `loadDocument` imports RTF and OpenDocument Text (`.odt`, `.ott`, `.fodt`) as
      editable Word documents. Permitted embedded TrueType/OpenType faces, footnotes and
      endnotes carry into DOCX (#527).

- [x] **P2** Import OpenDocument Text comments, nested and merged tables, anchored pictures,
      list-item restarts and list label indentation (#527).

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

- [x] **P2** Fit uncropped PDF bitmaps proportionally inside whole-twip bounds and write inline
      image origins on Word's point grid. Ten native exports verify the dimensions, including #490.

- [x] **P2** Reserve the authored space for rotated inline pictures and apply their transforms in
      PDF. `fdo70457` now matches Word at 96 DPI. Native probes also verify both axis flips.

- [x] **P2** Paint locked DrawingML canvas groups in Word layout and PDF export. `fdo43641` covers
      nested shapes, a connector, and the authored inline offset. Unchanged canvas XML is preserved.

- [x] **P2** Read VML picture crop edges into the shared picture fill. The cropped bitmap in
      `tdf99135` now shows the same source region as the native Word PDF.

- [x] **P2** Keep fractional VML dimensions and crop decoded inline bitmap samples before placing
      them on the PDF page. The image in `tdf99135` and 19 native variants match pixel for pixel.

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

- [x] **P2** Add whole printer columns of justification to each rounded space glyph in the PDF.
      Native Calibri, Arial and Times New Roman controls cover compatibility modes 14 and 15.

- [x] **P2** Place right-aligned bidirectional text in the native Word PDF column in `tdf69648`.
      The full page now matches the native raster pixel for pixel.

- [x] **P2** Align drawing effect bounds with Word's anchor frames. Native facing-page and
      centered picture probes verify the effect offsets.

- [x] **P2** Calculate above-single spacing for an inline picture from the font's line height.
      Verified in `tdf130804`, `tdf168567`, and `tdf99135`.

- [x] **P2** Scale both ascent and descent for text below single spacing. Native PDFs through
      90 pt and the 80 pt title in `n820504` verify the baseline.

- [x] **P2** Write display font sizes through the PDF page's vertical device scale. Native
      exports from 7.5 pt to 200 pt verify the result across portrait and landscape page sizes.

- [x] **P2** Match Word's PDF text color precision and suppress editor shading from legacy form
      fields on printed pages. `n820504` and `tdf79435_legacyInputFields` verify both behaviors.

- [x] **P2** Preserve the extra leading Word gives named legacy East Asian fonts when a glyph
      needs a substitute. Native line-pitch probes verify it, including the checkbox rows in `FDO78292`.

- [x] **P2** Compare headless export with Word on a pinned public DOCX sample. The comparison
      records page count, word sequences per line, and pixel differences (#492).

- [x] **P2** Honor the earlier text column when a twip position falls below a half-device-column tie
      at single precision. Native PDFs verify the change in `shape-anchored-in-follow` and `FDO78292`.

- [x] **P2** Keep Word's glyph advances across editing-session and proofing changes and place
      the resulting PDF text matrices on the printer grid. Native centered and right-aligned
      probes verify the matrix origins. `tdf131963` still has smaller glyph and paint differences.

- [x] **P2** Restart Word PDF text matrices around standalone dash sequences. Native Calibri,
      Arial and Times New Roman controls verify the placement, and `tdf134572` matches exactly.

- [x] **P2** Restart Word PDF text matrices around authored dashes within words. Keep
      discretionary hyphens in the preceding text matrix.

- [x] **P2** Round a left-aligned paragraph's page origin and indent separately in the PDF.
      Native controls cover positive and hanging indents at three page-margin settings.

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

- [x] **P2** Preserve separate paragraph border groups across frame boundaries and size an empty
      frame to its paragraph mark. Word's solid frame borders include trailing paragraph spacing.
      All 23 native border probes match at 96 DPI.

- [x] **P2** Retain the base PDF character spacing for equal-width glyphs with small advance drift
      while writing individual glyph adjustments. `tdf135035` now matches every pixel at 96 DPI.

- [x] **P2** Keep visible insertions and moved text in their PDF placement groups in the final
      review view. `tdf104797` now matches every pixel at 96 DPI.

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

- [x] **P2** Match automatic clustered-column plot margins for left and bottom axes, a single-line
      title and a bottom legend. In 25 native controls the plot edges agree within 0.11 pt.

- [x] **P2** Paint the authored outline widths and dash patterns on classical bar and column
      series. The series outlines export in `Chart_BorderLine_Style`.

- [x] **P2** Evaluate rounded-rectangle outlines at the whole-twip extent measured from Word's
      native PDFs. The path and text placement in `tdf117028` still have small raster differences.

- [x] **P2** Render grouped VML freeforms with literal line coordinates, even-odd fills and a
      hairline for zero-width strokes. Preserve the original VML when saving.

- [x] **P2** Align grouped VML hairlines using the quantized outer joins of each closed contour.
      The frame in `n820504` now has Word's origin and extent.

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

- [x] **P2** Print Layout and the PDF export draw normal text (`m:nor`) in an equation in the font of
      its own run, by theme reference or name and by kind of character, or else in the font of the
      paragraph, as `tdf170171` needs for its plus sign. The mathematics around it stays in the math
      font (`docx/layout/equation-text-font.test.ts`). The widths come from the page measurer; the
      result was not compared with Word again.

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

- [x] **P2** Keep the first paragraph visible in fixed-height table rows with automatic top
      paragraph spacing, as measured against Word and LibreOffice (`tdf117982`).

- [x] **P2** Draw authored cartesian chart axis titles in Word Print Layout and PDF export,
      including wrapped text and the vertical placement of side titles (`tdf134676`).

- [x] **P2** Measure Word's chart titles with the document font metrics and give the automatic
      bottom axis title the same wrapping width and margin as Word. The native PDF text lines
      match in `tdf134676`.

- [x] **P2** Reserve the measured bottom axis title in Word's automatic clustered column plot.
      Native PDFs cover one and two lines, larger text, and overlay titles in `tdf134676` controls.

- [x] **P2** Keep a rotated, vertically merged table cell in its printed page fragment. `tdf127118`
      now exports on two pages, as in Word and LibreOffice.

- [x] **P2** Turn text in non-splitting table rows with a minimum height. The bottom-to-top
      label in `tdf124261` now stays on one line, as in Word.

- [x] **P2** Reserve the physical footer for continuous section columns. With Carlito supplied,
      `shape-anchored-in-follow.docx` exports three pages and keeps the VML rectangle on page two.

- [x] **P2** Keep the formatted opening section mark when a continuous section shares the page.
      The opening baselines in `tdf131963` match Word, and the heading and oval in
      `shape-anchored-in-follow` move to within 0.12 pt of their native vertical positions.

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

- [x] **P2** Keep modern continuous sections with the same bottom margin on the physical
      page that owns their footnote area. The LibreOffice `tdf139336` corpus case keeps all
      ten notes and paginates on one page, as Word does (#492).

- [x] **P2** End balanced continuous text columns at their average filled height when the text
      fits above it. The next paragraph starts at 228.5 pt in the Word 16 no-break control and
      235.7 pt with the explicit column break. Both files export on one page
      ([#650 fixtures](https://github.com/ChristopherVR/ooxml/issues/650)).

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

- [x] **P1** Keep side-by-side floating tables on shared continuation pages, preserve locally
      valid vertical merges, and resolve cross-script theme font references. The release-corpus
      case beginning `33a4668e7168` now matches Word's 13 pages with its reference fonts supplied.

- [x] **P2** A negative-offset floating table follows its text anchor when a preceding table
      wraps that anchor down the page. The release-corpus case beginning `25ec01633db3` matches
      Word's five-page pagination.

- [x] **P2** Reserve the last line's after-spacing when it clears a legacy floating table near
      a page boundary. Word 16 controls cover empty marks, visible lines and unchanged flow
      without the table.

- [x] **P2** Keep a fitting body line on its page when a later floating table would otherwise
      push it past the bottom. Word 16 controls cover text and margin anchors, one very tall line,
      and the last of several ordinary lines.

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

- [x] **P2** Preserve the table paragraph's terminating space in selectable PDF text. Adjacent
      cell text joins on the same extracted line in `tdf133647`.

- [x] **P2** Load Strict WordprocessingML in the shared Word loader used by the editor and PDF
      exporter. Strict namespace declarations, related SmartArt and universal page measurements
      load through the existing model; edited saves restore Strict namespace declarations (#517).

- [x] **P2** RTF import reads comment replies, tracked formatting of text and paragraphs (up to
      20,000 changes), cell margins, rows that start or end at other places than the table's, and
      bookmarks in notes, headers and footers. Tracked formatting of tables and sections stays open,
      and left and top cell margins were not checked in Word. Evidence:
      `src/core/docx/load/rtf-format-changes.test.ts`.

- [x] **P2** Turned text in the cells of nested tables is drawn turned in Print Layout and PDF, and
      such cells stay whole at a page break. Evidence:
      `src/core/docx/layout/nested-turned-cells.test.ts`,
      `src/ui/src/docx/print-turned-text.test.ts`.

### File format and preservation

- [x] **P1** Deleting a Word chart removes its last drawing link, chart part and relationships,
      embedded workbook and colour and style parts. Shared parts stay, as does a chart pending
      acceptance of a tracked deletion. `src/core/docx/deleted-chart.test.ts` checks the saved ZIP
      and reopen, undo, shared owners, unrelated parts, external links and unreadable relationships.
      On `word-corpus/12-chart.docx`, desktop Word kept the five chart parts on an ordinary save
      and removed all five on deletion. Word 16.0 build 20625 also opened, saved and reopened
      the editor's outputs. The deleted chart stayed absent, and the second chart in a two-chart
      document kept its shared workbook. Both checks included the ZIP contents after Word saved.

- [x] **P2** Pictures a document links to (`a:blip r:link` to an `http:` or `https:` address) are
      drawn where the host sets `customization.allowExternalContent: true`: in the text, headers,
      footers, notes and text boxes, on the editing surface and in Print Layout, with their crop,
      rotation, flips and place, and without a referrer. Otherwise their frame says that the
      picture was not downloaded, and the PDF export says that it left one out. The link is kept
      on save, also when the picture moves to another paragraph (`src/core/docx/linked-picture.test.ts`, `src/core/opc/picture-address.test.ts`,
      `src/ui/src/docx/linked-picture.test.ts`). Not compared with a rendering by Word.

- [x] **P2** `w:shadow` on table cell borders and page borders was not modeled, drawn or written
      back when those borders were rewritten (issue 377): table, cell and page border sides now
      read it, keep it when that side or another is rewritten, write it for a new side, and draw it
      to the right and below in Print Layout and the PDF export. Evidence:
      `src/core/docx/border-shadow-round-trip.test.ts`, `src/ui/src/docx/page-borders.test.ts`,
      `src/core/docx/pdf-export/export-pdf-graphics.test.ts`.

- [x] **P0** Legacy `.doc` opens as main-body text only: tables, headers, footers, images, fields
      and formatting are dropped, and saving writes plain paragraphs. Closed: `readDocModel`
      (`@christophervr/ole2`) is converted to a WordprocessingML package that the normal reader
      opens (`src/core/docx/load/legacy-doc.ts`, `legacy-doc/`): styles, numbering, run and
      paragraph formatting, tables (spans, merges, borders, shading, nested), sections, headers and
      footers by variant, footnotes, endnotes, comments, pictures (inline and floating), text
      boxes, hyperlinks, fields and bookmarks. The result saves as a full `.docx`.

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

- [x] **P2** One legacy EQ field may hold several switches with text beside them
      (`f(x) =\b\lc\{(...)`), drawn after each other on one line; the elements of one `\s` are
      stacked and left-aligned; and `\i\vc` draws an operator as tall as its operand
      (`docx/layout/legacy-eq.test.ts`). They follow Microsoft's description of the field; their
      distances are not measured in Word.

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

- [x] **P1** Absolutely positioned VML rectangles and literal freeforms float in Print Layout and
      PDF export. Text stays in the paragraph when the shape has no wrapping (#657).

- [x] **P2** Draw straight VML lines with authored endpoints, anchors and flips. The mirrored
      line in `tdf137678_testVmlLineShapeMirroredY` matches Word's PDF raster at 96 DPI.

- [x] **P2** Render a saved WMF preview inside an embedded OLE object without activating the
      object. The selectable equation text in `tdf138465min` now matches Word's PDF lines.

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

- [x] **P1** Picture bullets (`numPicBullet`): resolved (VML `imagedata` and `w:drawing`), drawn as
      the editor marker at the font size or the authored shape size, measured by the picture width
      in page layout, kept byte-identical on save, and creatable through Bullets > Picture bullet...
      (new entry, media part and `numbering.xml.rels` relationship written on save).

- [x] **P1** Protection: forms, read-only, comments-only and tracked-changes-only protection are
      enforced, and Review > Restrict Editing starts and stops them (password checked with the
      ECMA-376 hash, written back on save).

- [x] **P1** Digital signatures: Word verifies them on load and shows the verified state (signed,
      signed with the signer not verified, invalid, not verified) in a status bar badge, a load
      notice and File > Info with each signer (`office-ui-signature-status`,
      `src/ui/src/docx/signature-status.test.ts`, `e2e/docx/signature-status.spec.ts`). Only a
      signature that verifies is shown as signed, and the notice says saving edits removes them.
      Unchanged saves keep the original bytes; edited saves remove signature origins, signatures,
      certificates, relationships and content types through `opc/signature`, including
      nonstandard part locations (`src/core/docx/signatures.test.ts`). A browser has no trust
      store, so a valid signature reads "signer not verified" there. The editor does not sign.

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

- [x] **P1** Legacy VML draws the corner size of a `v:roundrect` (`arcsize`), tiled pictures and
      straight, fitted WordArt. Bent or slanted WordArt stays open and the letter height with `trim`
      is an estimate. Evidence: `src/core/docx/vml-tile.test.ts`,
      `src/core/docx/vml-word-art.test.ts`, `src/core/docx/vml-frame-fill.test.ts`.

- [x] **P2** In a shared document (a Yjs room), a list made by a paste, the list buttons, typing or
      a building block is sent with its definition, checked and bounded on arrival; saved files have
      small list numbers that agree between people with the same lists, and users are told of a list
      that cannot be shared or of changes that joining replaced. Authority-step sessions do not
      share definitions. Evidence: `src/core/docx/shared-lists/room-lists.test.ts` (and the other
      tests there), `src/core/docx/ui/yjs-room-contents.test.ts`,
      `src/core/docx/ui/yjs-collaboration.test.ts`,
      `src/ui/src/docx/shared-list-definitions.test.ts`, `src/ui/src/docx/known-lists.test.ts`,
      `src/ui/src/docx/replaced-changes.test.ts`,
      `src/ui/src/docx/collaboration-failed-join.test.ts`.

- [x] **P2** Charts, SmartArt and shapes in comments are drawn (at most 200 in a file), and links
      can be added, changed and removed while a comment is edited. The text of a new link gets
      Word's Hyperlink character style, which is defined when the file lacks it, and loses it with
      the link. Text with a character style of its own keeps that one (Word's result is not
      measured). Evidence: `src/core/docx/comment-drawings.test.ts`,
      `src/core/docx/comment-format.test.ts`, `src/core/docx/comment-link-style.test.ts`,
      `src/ui/src/comments/format-edit.test.ts`.

- [x] **P2** `altChunk` web archives find their pictures by the location they were saved from, in
      the archive only, and the comments of a chunk in the body are in the PDF export (not in the
      Comments pane). Evidence: `src/core/docx/alt-chunks/alt-chunks.test.ts`.

- [x] **P2** Number pictures of legacy form fields read `x`, `+` and `-` (ECMA-376 Part 1,
      17.16.4.2), in the editor and in `fillFormFields`: `x` drops the digits to its left or rounds
      to its place, `+` and `-` say where the sign goes. As before, a place without a digit takes no
      space, a 0 right of an `x` in the number stays (`x##` gives `005` for 1005), and an `x` in a
      word (`Tax 0.00`) is text; none of this is measured in Word. Evidence: `src/core/docx/form-fill-values.test.ts`.

- [x] **P2** Calculations that `fillFormFields` brings up to date read a bookmark inside one
      paragraph of the body, a header or a footer, also beside text that the same call fills in, a
      value in several formats and a locked value, as the editor does. Evidence:
      `src/core/docx/form-fill-calculate.test.ts`.

- [x] **P3** A comment anchor written directly inside a table, row or cell (outside its paragraphs,
      which Word does not write) covers the text up to its other end, stays where it was on save,
      and moves to the neighbouring row or cell, or the text beside the table, when its own is
      deleted (`docx/comment-anchors.test.ts`). A comment anchored only to a picture, an equation, a
      note reference or a field is copied by a paste with that object, and an equation that is cut or
      copied can be pasted at all, without the bookmarks inside it (not compared with Word). Markup
      that is more than a formula is not taken from the clipboard. Evidence:
      `src/ui/src/docx/commented-object-paste.test.ts`, `src/core/docx/equation-content.test.ts`.

### Editing and behaviour

- [x] **P1** In a Yjs room, two people can undo deletions that together removed
      every row or column of a rectangular body table. Each Undo restores that person's
      cells and text in place. The editor and saved file omit the table while it is empty.
      For overlapping ranges the first Undo also restores the shared part. Identical
      restorations appear once even after an offline insertion. Different offline edits
      to the same row or column stay visible as complete rows or columns. Adding a
      column to overlapping restored rows leaves one new cell per row.
      Tests use the editor commands in both client orders, a new reader, a delayed row,
      comments, repeated Undo and Redo, and saved DOCX files reopened with `loadDocx`
      (`src/ui/src/docx/collaboration-table-deletions.test.ts`,
      `src/ui/src/docx/collaboration-table-overlap.test.ts`,
      `src/ui/src/docx/collaboration-table-restorations.test.ts`,
      `src/core/docx/ui/yjs-table-projection.ts`). All participants need an updated editor.
      `e2e/docx/collaboration-table-undo.spec.ts` exercises paused delivery, the ribbon
      and Ctrl+Z in three pairs of editors. Word 16 reopened and resaved 16 files, including
      complementary and overlapping deletions before Undo and after each author's Undo,
      divergent offline edits and insertions before a restored row. Column counts, widths
      and cell contents matched at each step.
- [x] **P1** In a rectangular body table in a Yjs room, a new row gains the missing cell of a
      column a co-author adds at the same time, or loses the empty cell of one they delete. Another
      editor can finish the change after the row's author leaves. Editors that fill the same gap
      independently hide redundant empty cells. After the edits meet, removing the source row
      leaves the table aligned. Text sent late still arrives, even across a later deletion of the
      columns on either side. The result survives saving and reopening
      (`src/core/docx/shared-content/table-columns.ts`, `src/core/docx/ui/yjs-table-projection.ts`,
      `src/ui/src/docx/collaboration-table-crossings.test.ts`,
      `src/ui/src/docx/collaboration-table-projection.test.ts`). Word 16 saved and reopened four
      files with the same three rows of three cells and all the expected text. The row author
      stayed connected, disconnected, rejoined or was replaced by a new client with the same name.
- [x] **P1** Text copied in the Word editor brings its footnotes and endnotes into another document,
      on the same page or in another browser tab, as new notes with their formatting, links,
      pictures and tables. Comments with replies, whole bookmarks, tracked changes, lists and
      missing styles come along (`docx/ui/pasted-references.ts`, `src/ui/src/docx/pasted-parts.ts`,
      `copied-transfer.ts`; `copied-text.test.ts`, `copied-transfer.test.ts`,
      `copied-notes.spec.ts`, `copied-between-windows.spec.ts`). Files saved after such pastes were
      opened in Word (2026-12-27). Off with `customization.copyBetweenWindows: false`.
- [x] **P1** Ribbon and context-menu Paste keep a footnote copied in another window when the
      browser supplies the editor's custom format with the HTML. Both clipboard APIs use the
      same checks. The destination keeps its own notes even when the source uses the same IDs.
      Tests cover the format with and without the `web` prefix, Undo, Redo, files reopened with
      `loadDocx`, permission denial, the host opt-out and edits during the read. Turning off
      copies between windows also prevents reuse of previously pasted pictures and charts.
      On 2027-01-01 Word 16.0.20625 opened and resaved six Chromium exports. The two notes
      survived Paste and Redo. Only the destination note remained after Undo. See
      `src/ui/src/docx/paste-clipboard.test.ts` and `e2e/docx/copied-between-windows.spec.ts`.
- [x] **P2** Enter in the paragraph that ends a section, or several paragraphs pasted into it, keeps
      the section break behind the last of them, as in Word (`section-end-edits.test.ts`).
- [x] **P1** WordArt from Word 2003, SmartArt, text boxes with a shadow or effects and groups with a
      picture keep their markup when they move (Enter in front of them, dragging, cut and paste).
      Before, the saved file had a relationship without a target and Word refused it
      (`docx/moved-drawings.ts`, `moved-drawings.test.ts`, `drawing-paste.test.ts`; opened in Word).
- [x] **P2** Drawings that only their markup describes can be pasted in another document on the page
      and in another tab: shapes and boxes with a shadow or other effects, gradient or picture
      fills, drawing canvases, groups that hold a picture or a chart, charts with drawn shapes or
      picture fills, and SmartArt, which can now also be copied in its own document. Each copy gets
      its own pictures, chart with workbook and diagram parts under new names and relationship ids.
      A copied box no longer repeats its bookmarks; a cut one takes them along. What comes from the
      clipboard must be drawing markup of a known kind within size limits: links, macros, scripts,
      embedded objects, outside addresses and workbooks with any of these are not taken; a cell whose
      formula fetches from the web (`IMAGE`, `WEBSERVICE` and the like), starts a program
      (`program|topic!item`) or names another workbook, a folder or an address keeps its value without
      the formula. A workbook with such a name, rule, table column, shape or chart series in it, or
      with a DDE or OLE link, does not come along, and the chart shows its values without it. A chart
      whose own series lead to a program or an address is not taken; one that only names its workbook
      (`[Book1]Sheet1!A1`) loses that name (`plain-picture/workbook-formulas.ts`). Relationships are read strictly, so a repeated id or a type with spaces hides nothing. An SVG
      picture is read as markup in UTF-8, so that an entity, a CSS escape or an animation hides
      none of these (`drawingml/plain-picture/still-svg.ts`). One with a DOCTYPE, a font or a web
      link in it is refused with its drawing. All drawings of one paste share limits for unpacked
      bytes, text, tags, attributes and namespaces (`docx/carried-limits.ts`), so that the worst of
      100 small files found takes about 1.3 s; those beyond them are left out
      (`docx/carried-drawings.ts`, `carried-drawings.test.ts`, `drawing-paste.test.ts`,
      `copied-transfer.test.ts`, security corpus `docx-carried-drawings`). A chart of the file also
      keeps its part when it moves to another paragraph, and is written once when the model of a host
      has it twice, as SmartArt is: Word does not open a file where two drawings share these parts
      (`moved-drawings.test.ts`). On 2027-01-02 Word 16 opened without repair, and saved again, six files pasted through the editor: eight
      drawings made by Word and two groups built from its parts, put in a new document, in one that
      read them as another tab does, and in their own. Every effect, fill, picture, chart, workbook
      and SmartArt text was still there. A co-author whose saved file lacks such drawings is told
      which (`shared-drawings.ts`, `shared-save.test.ts`). A footnote, an endnote and a text box take
      no shape, group, canvas or ink in any way: Word 16 stops on a file that has one with a text box
      there, and opens but does not save one with any other (measured the same day with about 40 files).
      Pictures, charts, SmartArt, locked canvases and VML artwork without text are taken there, and
      such files opened and saved (`drawing-stories.ts`, `story-drawing-objects.test.ts`). A canvas and a chart with a picture fill and a drawn shape,
      pasted by the core alone, opened too.
- [x] **P2** Word tables: column borders, table edges and row heights are dragged with mouse, touch
      or pen in the editing view and Print Layout, with Shift, Ctrl, a double-click to fit, Escape,
      one undo step and Track Changes. 160 of 165 random tables match Word 16 within 2 twips a
      column (`e2e/docx/table-resize.spec.ts`). Off in shared tables with merged cells.
- [x] **P3** Word tables: with several cells selected, Insert Above, Below, Left and Right add as
      many rows or columns as are selected, also in shared tables and with changes tracked, and a
      dragged border moves for those cells only. Recorded in Word 16.0.20625 (2027-01-02): 104 of 114
      random insertions that Word did not refuse, and 157 of 160 moved borders (all 80 held out),
      match; the others are listed in `table-column-edits.test.ts`. Column and row borders also
      follow the mouse in an open header, footer or note, in Draft and Print Layout (checked in
      Chromium; `table-resize-stories.test.ts`, `table-selected-cells.test.ts`,
      `e2e/docx/table-resize.spec.ts`). Delete at the end of a paragraph before a table moves its
      text in front of the first cell's, as Word does, and like Word does nothing there while
      changes are tracked (`table-join-text.test.ts`).
- [x] **P3** Word tables: rejecting a tracked table that was put into the middle of a paragraph
      joins the paragraph again, and rejecting an inserted row that holds only continued merged cells
      leaves no empty row. As Word 16.0.20625 records it (`Tables.Add`, `FormattedText`, 2027-01-02),
      the break before the table is marked inserted, and it and the rows are accepted or rejected
      together, in the editor and in `ooxml-core`, also in a cell and in a paragraph with a bookmark
      (`table-tracked-rows.test.ts`, `revision-split-table.test.ts`, `pasted-tables.test.ts`). Where
      another reviewer changed one of the rows, the editor's `customization.revisions: 'own'` refuses
      the whole of it, and Accept and Reject All for some reviewers leave it pending; that is this
      editor's rule, not compared with Word. Without a paragraph after the table, or where the
      paragraph ends a section, the break is not part of it (in `ooxml-core` only the first).
- [x] **P2** Word tables: inserting and deleting columns, inserting rows and splitting beside merged
      cells keep every row whole. 257 of 260 random tables match Word 16; for the 47 with percentage
      widths the column widths were not compared (`table-column-edits.test.ts`).
- [x] **P2** Tables pasted from Word, spreadsheets, web pages and this editor keep their borders,
      widths, heights, margins, spacing, shading and alignment. Floating tables come in line,
      pattern shading becomes plain, and at most 20 tables are nested in one another (deeper ones
      keep their text). How close a pasted web table comes to Word's own paste has no recorded
      comparison.
- [x] **P1** Accept and Reject work in merged and nested tables, and Backspace, Delete, typing and
      pasting over several cells keep the cells, as in Word 16, also in headers, footers and notes.
      Before, such an edit could take cells out of a table and leave a document that could not be
      saved.
- [x] **P1** In a shared Word document, keyboard and ribbon Undo ask before removing a row, column
      or table added in the body that now holds a co-author's text. Cancel keeps both histories
      intact. A later edit invalidates an open confirmation. Two mounted editors check cancellation,
      confirmation, redo, saving and reopening both copies and an untouched addition, in both client
      orders for Yjs and step sessions (`src/ui/src/docx/collaboration-tables.test.ts`).
- [x] **P1** Word shared editing: what several people write at once in one footnote, endnote, header
      or footer is merged letter by letter, in a Yjs room and in a step session, and undo takes back
      one's own words only (`src/core/docx/shared-content/`; `story-text.test.ts`,
      `room-stories.test.ts`, `step-stories.test.ts`,
      `src/ui/src/docx/collaboration-stories.test.ts`). Columns can be added and deleted, and rows
      and tables deleted, in a shared table without merged cells, also from the ribbon and with
      Track Changes (`src/ui/src/docx/collaboration-tables.test.ts`,
      `e2e/docx/shared-notes-and-tables.spec.ts`). Theme, style, mail merge and page setup values,
      header part names and drawings from a co-author no longer stop a save
      (`src/ui/src/docx/collaboration-save-guard.test.ts`), and values nested without end in a note
      are left out (`src/core/test-support/security-corpus/cases/docx-room-stories.ts`). The
      reference authority leaves out a step whose place is gone instead of refusing its batch, and
      long offline work is sent in several batches
      (`src/core/docx/ui/collaboration-lost-place.test.ts`). `@` in a comment offers the people of
      the host's `customization.people`, with the list Excel uses
      (`src/ui/src/comments/comment-mentions.test.ts`, `src/ui/src/docx/comment-mentions.test.ts`,
      `e2e/docx/comment-mentions.spec.ts`). What is still open is in the checklist.

- [x] **P3** A paragraph dropped with its mark keeps its formatting and leaves the one after its old
      place alone; inside a paragraph it splits it, as Word 16.0.20625 does
      (`ui/src/docx/paragraph-drop.ts`). Evidence: `paragraph-drop.test.ts`.

- [x] **P2** LISTNUM counts with a list template named by `w:name`, in any case, sharing the
      counters of its lists; an unknown name counts as NumberDefault (`docx/list-number-fields.ts`).
      Evidence: Word 16.0.20625; `list-number-fields.test.ts`.

- [x] **P2** Bookmarks in text boxes inside text boxes and in groups are listed, found and removed.
      A table-column bookmark (`w:colFirst`/`w:colLast`) selects the cells of the first row it
      counts and those under them, and is deleted with its end marker. Evidence: Word 16.0.20625
      with merged cells and `w:gridBefore`; `story-bookmark-anchors.test.ts`, `go-to.test.ts`,
      `story-bookmarks.test.ts`.

- [x] Word: Picture Format > Crop works on pictures in headers, footers, footnotes and endnotes, in
      Draft and in place on Print Layout pages, and its handles turn with a rotated or flipped
      picture, each drag following the picture's own sides (`src/ui/src/docx/picture-crop-mode.ts`,
      `print-story-editing.ts`, `parts-controller.ts`). Wrap Text and Position work on header and
      footer pictures. In footnotes and endnotes a picture stays in line with the text and the
      floating choices are disabled with that reason (`note-story.ts`), because our page note area
      does not draw floating pictures; Word's own behaviour there is not checked. VML pictures and
      wrap-point editing are not included. Tests: `picture-stories-edit.test.ts`,
      `print-picture-preview.test.ts`, `print-story-cues.test.ts`, `picture-sources.test.ts`,
      `e2e/docx/print-picture-stories.spec.ts`. Checked by hand in Chromium with the saved XML.

- [x] **P2** Word's Page Setup could silently save a cleared margin as zero. The
      [custom margins workflow](https://support.microsoft.com/en-us/word/create-custom-margins)
      now distinguishes a missing measurement from an explicit zero. Invalid paper dimensions
      show the same validation notice rather than interrupting the paper preset control.
      Evidence: `e2e/docx/page-setup-values.spec.ts` on all six bindings.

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

- [x] **P1** Read Mode (columns and paging), Web Layout, Outline (levels, collapse, promote and
      demote with heading styles, branch moves) and Focus, in every binding (`docx/view-modes.ts`,
      2026-11-26).

- [x] **P1** Read Mode shows a footnote or endnote in a callout from its reference (click, Enter
      or Space; Escape or Back to text returns to the reference), and Outline's promote, demote,
      Outline Level and branch moves work with Track Changes on (paragraph property changes and
      linked `w:moveFrom`/`w:moveTo` text and paragraph marks) and in collaboration
      (`view-read-notes.ts`, `view-outline-rules.ts`, `docx/ui/outline-tracked.ts`, 2026-11-27).

- [x] **P1** Index (Mark Entry, Insert and Update Index), citations and bibliography (Manage
      Sources in `b:Sources`, APA, MLA and Chicago), and Table of Authorities (2026-11-27).

- [x] **P1** Review > Combine carries another reviewer's tracked character formatting to the
      matching text of a move within one paragraph on each side. Both input orders, reviewer
      decisions, conflicting formats, duplicate text and combined typing and deletion are covered
      in `src/core/docx/compare/combine/combine-move-format.test.ts`. Word 16.0 build 20625 opened
      both orders of the paragraph move and bold change. Accepting both, rejecting both and
      retaining either reviewer alone gave the expected paragraph order and bold on “quick”
      where retained, with no pending revisions after saving and reopening all eight results.
      Word's own Combine placement was not measured.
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

- [x] **P1** Picture formatting edits save as native DrawingML for inline and floating pictures.
      The 28 styles round-trip through DOCX with their shape guides, outline, mat, effects and
      3-D settings. Applying a style keeps the source image and crop. Word 16.0.20625 opened the
      editor's 3 by 1.5 inch sample and reported a 3 pt border, shadow, 8 pt glow, grayscale,
      brightness 0.6 and contrast 0.4. Its saved copy kept 30% transparency and the 3 pt
      `wp:effectExtent` (`docx/picture-format.test.ts`, `e2e/docx/picture-drop-wrap.spec.ts`).

- [x] **P2** Footnotes and endnotes convert like Word's Convert Notes (all to endnotes, all to
      footnotes, swap) and Convert to Endnote/Footnote on a note reference, swapping the note styles
      when defined (`docx/note-convert.ts`, `e2e/docx/convert-notes.spec.ts`); picture watermarks
      with scale and washout (`docx/picture-watermark.ts`, `e2e/docx/picture-watermark.spec.ts`).

- [x] **P2** Convert to Endnote/Footnote also appears on a right-click inside a note's own text,
      as in Word, and converts that note (`src/ui/src/docx/convert-notes.test.ts`).

- [x] **P2** Content controls shown as tags (`w15:appearance="tags"`) draw start and end tags for
      inline, paragraph, row and cell controls in the editor, Print Layout and PDF, with the
      advances, tagged line height and outlines measured from Word 16 through COM and its PDF
      export (`docx/layout/fixtures/word-layout-reports/README.md`). The editing caret sits inside
      the control after the start tag and before the end tag and keeps that side across a remote
      collaborator's edit (#349, `e2e/docx/content-control-tag-caret.spec.ts`). Not measured:
      tags under multiple line spacing and in right-to-left paragraphs, whose Print Layout and PDF
      follow the open right-to-left reordering gap.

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

- [x] **P2** Customize Ribbon shows and hides commands, moves groups up and down within a tab and
      commands within a group, keeps the layout on this device across sessions
      (`ooxml.docx.ribbonLayout`), restores Word's layout on Reset all customizations and puts the
      ribbon back on Cancel (`src/ui/src/docx/ribbon-layout.ts`; evidence: `ribbon-layout.test.ts`,
      `backstage.test.ts`, `e2e/docx/ribbon-customize.spec.ts`).

- [x] **P3** A tab made with Customize Ribbon has a KeyTip in Word: the first letter of its name that
      no tab of Word uses, the hidden contextual ones included, then the next free letter or digit,
      so 22 such tabs have one. The buttons of a group the user made show the KeyTip of their
      command. Which letter Word itself picks is not measured. Evidence:
      `src/ui/src/docx/ribbon-behavior.test.ts`.

- [x] **P3** Every ribbon tab of Word has a KeyTip: Draw opens on D (Word's own key has two letters),
      a tab the host adds (`ribbonAddIns`) on the letter it asks for or a free one of its name, with
      KeyTips on its commands, and the contextual tabs without a letter of Word's on a free one
      (`src/ui/src/docx/ribbon-behavior.test.ts`, 2026-12-24).

- [x] **P2** File > Options > Quick Access Toolbar saves command selection and order, visibility,
      labels and placement above or below the ribbon on this device.

- [x] **P3** In PowerPoint a tab whose commands the host all hides (its groups, or its controls one
      by one) leaves the ribbon and returns with the first command that does, in all five bindings,
      as in Word and Excel (`emptyRibbonTabs`; evidence:
      `src/ui/src/pptx/render/customization/ribbon-control-visibility.test.ts`). The Arrange group of
      a contextual tab counts as hidden only by its own id, since it draws Home's commands. No Visio
      tab can be left empty this way: its host hides commands through capabilities only, and every tab
      holds others (`src/ui/src/visio/viewer-hidden-tabs.test.ts`).

- [x] **P1** Mail merge fills legacy VML-only text boxes and a field that begins before a table and
      ends in its first cell. Fields ending in a later cell stay open. Evidence:
      `src/core/docx/mail-merge/vml-text-box.test.ts`.

- [x] **P2** Bookmarks in text boxes move with their text, and Insert > Bookmark and Go To list,
      add, delete and go to the bookmarks of headers, footers, footnotes, endnotes and text boxes. A
      text box inside another or in a group is not listed, and a plain text box takes none.
      Evidence: `src/core/docx/bookmark-anchors.test.ts`, `src/core/docx/bookmark-removal.test.ts`,
      `src/ui/src/docx/story-bookmarks.test.ts`.

- [x] **P2** Inspect Document finds and removes Invisible Content (objects with `hidden` on their
      `docPr`) in every story. Evidence:
      `src/core/docx/inspect-document.test.ts`, `src/core/docx/remove-document-information.test.ts`,
      `src/ui/src/docx/document-inspector.test.ts`.

- [x] **P2** Inspect Document > Invisible Content removes floating VML pictures styled directly
      with `visibility:hidden` in the body, headers, footers, footnotes and endnotes. Undo restores
      them in one step. Saving drops unused relationships and deletes images with no remaining
      references. Visible pictures sharing an image stay intact. On 2027-01-01, Word 16.0.20625
      found one invisible object in the hidden floating sample. Remove All deleted the picture
      and its image part. Reinspection after Save As found none. The visible float and both
      inline pictures passed inspection and rendered in PDF. The editor's removal and save
      checks are in `src/core/docx/inspect-vml-pictures.test.ts`,
      `src/ui/src/docx/document-inspector.test.ts` and `e2e/docx/document-inspector.spec.ts`.

- [x] **P1** Review > Check Accessibility goes to a finding inside a text box and fixes it as in the
      body (alt text, header row, control title, readable text colour) where the box is edited in
      place. Evidence: `src/core/docx/accessibility-check.test.ts`,
      `src/ui/src/docx/accessibility-text-box.test.ts`.

- [x] **P2** Removing the last comment, with Inspect Document or by hand, deletes the comment parts
      with their relationships, content types and the pictures only they used. After Inspect Document
      removed personal information, File > Info says that each save removes it and offers "Allow this
      information to be saved in your file" (`w:removePersonalInformation` and `w:removeDateAndTime`
      off), as one undoable step. That Word deletes the parts after a hand-made deletion and clears
      both settings at once is not measured. Evidence:
      `src/core/docx/remove-document-information.test.ts`,
      `src/core/docx/comment-preservation.test.ts`, `src/ui/src/docx/document-inspector.test.ts`,
      `src/ui/src/docx/backstage.test.ts`, `e2e/docx/document-inspector.spec.ts`.

- [x] **P2** With Track Changes on, rejecting an edit of a content control around a cell or a
      paragraph gives back its text and what the control stores beside it (tick, date, placeholder),
      and accepting a deletion shows the placeholder. The state is not saved in the file. Evidence:
      `src/core/docx/content-control-pending.test.ts`,
      `src/ui/src/docx/content-control-ranges.test.ts`.

- [x] **P2** Word's horizontal ruler supports dragging the left and right page margin boundaries
      with live shaded-band and indent preview, snapped to sixteenths of an inch and committed to
      the current section as one undoable step; displays and drags paragraph tab stops; renders
      multi-column gutters and table cell bounds; and Print Layout displays a vertical ruler with
      draggable top and bottom page margins (`src/ui/src/chrome/ruler.ts`,
      `src/ui/src/docx/ruler.ts`, `src/ui/src/docx/ruler-page.ts`, `src/ui/src/docx/ruler-sync.ts`,
      `src/ui/src/docx/page-controller.ts`). Evidence: `src/ui/src/docx/ruler.test.ts`.

- [x] **P2** Server-backed Word collaboration sessions (`confirmsSync: true` on WebSocket
      transports and providers) wait for the server's initial sync instead of arming the 3-second
      mesh fallback timer, so a slow server answer no longer double-seeds an existing room or
      overwrites its page setup (`src/core/collab/provider.ts`, `websocket-transport.ts`,
      `transport-provider.ts`, `external-provider.ts`, `session.ts`,
      `src/core/docx/ui/yjs-collaboration.ts`, `src/ui/src/docx/collaboration-room.ts`). Evidence:
      `src/core/collab/session.test.ts`, `src/core/docx/ui/yjs-collaboration.test.ts`,
      `src/ui/src/docx/collaboration-contract.test.ts`.

- [x] **P2** AutoFit table cells wrapped in tagged cell and row content controls measure content
      control tag pills with the shared `contentControlTagWidth` and keep `glue === 'controlTag'`
      tokens unbreakable in Print Layout, preventing premature word breaks and clipped end tags
      (`src/core/docx/layout/paragraph-tokens.ts`, `paragraph-layout.ts`,
      `table-autofit-measure.ts`). Evidence: `src/core/docx/layout/content-control-tags.test.ts`.

- [x] **P2** Word computes `LISTNUM` and `AUTONUM` ("Main Document Only.") fields across endnotes
      as one story in first-reference order, matching footnotes (`src/core/docx/layout/computed-field-runs.ts`).
      Evidence: `src/core/docx/layout/story-auto-number-fields.test.ts`.

- [x] **P2** Word's editing view renders normal text (`m:nor`) inside equations in its own
      `w:rFonts` or the inherited paragraph font instead of the math font, matching Print Layout
      and PDF export (`src/core/math/omml-mathml-converters.ts`, `src/ui/src/docx/equation-schema.ts`,
      `src/ui/src/docx/styles/chrome-document.css`). Evidence: `src/core/math/omml-to-mathml.test.ts`,
      `src/ui/src/docx/equation-schema.test.ts`.

### Layout and rendering

- [x] **P2** Page breaks in their own paragraph, before a new-page section, at the end of a document
      and under a table fall on Word's pages (4,240 documents measured in Word 16, modes 12, 14, 15
      and none: 1,057 differed, 35 do). Before mode 15 a picture with text beside it is moved up to
      the paper's edge. Evidence: `layout/page-break-anchors.test.ts`, `layout/floats.test.ts`,
      `pdf-export/standalone-page-break.test.ts` (2026-12-27).
- [x] **P2** Footnotes are spaced as one story, and the line spacing of mode 15 stays off them
      (1,367 documents measured in Word 16: 364 differed, 22 do). The 10 pt offset of the notes that
      was listed here could not be reproduced: 800 of 840 samples were within 0.6 pt before.
      Evidence: `layout/note-spacing.test.ts`, `layout/space-after-above-footnotes.test.ts`
      (2026-12-27).
- [x] **P1** Single lines are as high as in Word: Print Layout adds the font's leading to the
      browser's font box (`office-font-leading.generated.ts`, `canvas-measurer.ts`). Arial 11 pt
      lines are 16.86 px apart on the page and in a text box, against 16.87 in Word 16, and a Letter
      page with one-inch margins holds 51 of them. Evidence: measured in the Word demo (2026-12-27);
      `canvas-measurer.test.ts`.
- [x] **P1** A drawing turned onto its side takes the room Word 16 gives it; it sat up to 36 pt too
      high. Evidence: `docx/layout/turned-frame.test.ts` (2026-12-27).
- [x] **P2** Right-to-left tables (`w:bidiVisual`) are mirrored in the editing view, Print Layout,
      PDF and print. The texts of 135 of 143 tables are within 0.6 pt of Word 16 (57 of the 60 held
      out while it was built). The setting has no effect in a table style, as in Word
      (`e2e/docx/table-right-to-left.spec.ts`).
- [x] **P2** Word table cell spacing (`w:tblCellSpacing`, from tables, rows, row exceptions and
      styles) is laid out and drawn in the editing view, Print Layout, PDF and print, and Table
      Properties shows, sets and clears it with undo and in shared editing. Evidence: 83 tables
      recorded from Word 16.0.20625 (`src/core/docx/__fixtures__/table-cell-spacing`), whose column
      grids all match; 28 of them are also compared as drawn, of which 26 match and two differ only
      in drawn lines; and 17 more from an independent review, of which 16 match in text and fills
      and one differs on its second page; `layout/table-cell-spacing.test.ts`,
      `pdf-export/table-cell-spacing.test.ts`, `e2e/docx/table-cell-spacing.spec.ts`.
- [x] **P1** Word AutoFit sizes merged cells whose preferred width differs from that of their
      columns, gaps without a width, and percentage gaps beside percentage columns and in tables
      nested in AutoFit tables. Evidence: 454 tables recorded from Word 16.0.20625, of which 448
      match within 11 twips, and 24 more from an independent review, which all match; of 1,320
      random tables not used for fitting, 1,159 (88%) match within 11 twips and 1,226 (93%) within
      50; `layout/table-autofit-recorded.test.ts`.
- [x] **P2** Italic and bold letters of an equation stay in the math font when the run names another
      font, as in a PDF from Word 16.0.20625. Evidence: `equation-text-font.test.ts`.

- [x] **P2** An exact-height row aligns text between its largest top margin and the authored height,
      and adds the bottom margin below (`docx/layout/table-layout.ts`). Evidence: Word 16.0.20625,
      modes 14 and 15; `table-layout.test.ts`.

- [x] **P2** Cell spacing as in Word in three more cases: a merge over rows of different spacing is as
      wide in each row as that row leaves it; with a spacing of 0 the text stands half of the left
      border further left; and a second spaced row below one without spacing starts where it should (it was
      one table border too low). Before mode 15, floating tables stand out by half of their border as
      well as by the cell margin, also with a text anchor, where the margin was missing (5.4 pt).
      Evidence: 566 tables recorded from Word 16.0.20625, 168 of them kept in
      `__fixtures__/table-cell-spacing/word-mixed-spacing.json` and equal within 0.5 pt;
      `layout/table-cell-spacing.test.ts`, `pdf-export/table-cell-spacing.test.ts` and
      `pdf-export/export-pdf-graphics.test.ts` (2027-01-02).
- [x] **P2** Column widths as in Word where percentages, widths in twips and merged cells meet: a merged
      width over a percentage column is shared in proportion, a merged percentage gives the columns
      without one what the others leave, and a column nothing gives a width is dropped. An AutoFit
      table inside a fixed-layout table is laid out as a fixed one, as Word does. Fixed tables whose
      cells do not add up to the table's width grow or shrink to it, and a cell without a width or a
      `w:gridBefore` gap counts with its grid columns. A fixed `noWrap` cell wider than the text area
      already matched in all 480 recorded tables. Evidence: 3682 documents recorded from Word
      16.0.20625, 428 of them kept as fixtures (`__fixtures__/table-autofit/word-percent-merges.json`,
      `__fixtures__/table-fixed`), 408 equal within 11 twips; 220 of 230 random nested tables
      recorded after the rules were done; `layout/table-autofit-recorded.test.ts` (2027-01-02).
- [x] **P2** The text of a merged cell that a page cuts ends and goes on where it does in Word: above
      the bottom margin and border of the last row on the page, below the top margin of the next
      row, over as many pages as it needs (it ran off the second page), and a row that grew for it
      ends below its last line. Of several merges side by side, those that end first grow their last
      row first, and after a cut each is measured again on its page. A row's own bottom border now
      counts against the page; only one that comes from the row below may lie past it. Below a picture
      in the header a row taller than the room there is placed, where layout never ended. Nor did it
      end for some tables with a footnote. Now every cell keeps its first line at the top of a page,
      also a line taller than the page, and the rest of the cell goes on below it, as in Word; a row
      that is not at the top moves when one of its cells keeps no line. Evidence:
      2404 documents recorded from Word 16.0.20625 in modes 12, 14 and 15, among them 540 random
      tables with several merges that all match; 98 are kept as fixtures, of which 93 match in every
      line (`__fixtures__/table-page-end`). Pages below a header picture, with footnotes or with lines
      taller than a page were checked for lost text and for an end in 2,550 random documents, and only
      some of them against Word, by number of pages: 117 of 154 documents made for these cases have
      as many as in Word. `layout/table-page-end.test.ts`, `layout/table-below-header-picture.test.ts`,
      `layout/table-lines-taller-than-page.test.ts` and the security corpus (`docx-table-pages.ts`)
      (2027-01-02). What still differs is in the checklist.
- [x] **P2** A column width typed on the Table Layout tab, and Distribute Columns, keep the other
      columns of an AutoFit or percentage table as wide as they are drawn; they jumped to the widths
      saved in the file. Word 16.0.20625 gives the same widths for `Column.Width` (2027-01-02: three
      tables). Draft draws each section as wide as the last one, so for a percentage table in another
      section, and without a page, the saved widths count, fitted to the text column of the table's own
      section. Where that column is not known (columns of different widths, a cell, another story) they
      stay as saved. Without a page, an AutoFit table whose cells all have no width of their own is not
      fitted. `table-tab-edits.test.ts`, `table-typed-width.test.ts`, `table-typed-width.spec.ts`.
- [x] **P2** A line goes into a side of 18 pt or more beside a single picture (it took 36 pt). When its
      first word has no room there it starts below the picture from mode 15, and breaks before mode 15,
      as in Word; a paragraph pushed below a picture keeps its space before. Evidence: 87 documents
      recorded from Word 16.0.20625 in modes 14 and 15, of which 80 match in every line
      (`__fixtures__/narrow-wrap-sides`); `layout/narrow-wrap-sides.test.ts` (2027-01-02).
- [x] **P2** Text fills a strip of 18 pt or more between wrapped pictures, and the strips beside
      several floating tables and text frames (`docx/layout/wrap.ts`). Evidence: Word 16.0.20625;
      `several-pictures-one-line.test.ts`.

- [x] **P2** In Word 2013 layout a wrapping autofitted text box taller than a page moves with its
      anchor to a new page once and is cut at the paper edge, tables included; Word continues
      neither (`docx/layout/floats.ts`). Evidence: Word 16.0.20625, boxes of 40 to 120 lines, modes
      14 and 15; `floats.test.ts`, `text-box-layout.test.ts`.

- [x] Word: the editing view puts the extra space of multiple line spacing (above single) below the
      line, as Word and Print Layout do, by drawing the paragraph higher by the upper half; caret
      and list numbers move with the text (`src/ui/src/docx/line-lift.ts`). Exceptions stay in the
      checklist. Tests: `src/ui/src/docx/line-lift.test.ts`. Checked by hand in Chromium against
      Print Layout line positions.

- [x] Word PDF export: Latin letters and digits turned round by a right-to-left `w:bdo` override
      carry `ActualText` in logical order, so PDFium, Xpdf 4.00 and MuPDF extract them in reading
      order (`docx/pdf-export/pdf-bidi-text.ts`). Hebrew and Arabic are left in drawn order on
      purpose: with `ActualText` those three readers returned the letters reversed, and without it
      they extract them correctly. pdf.js and pypdf ignore `ActualText`; Acrobat is untested.
      Left-to-right output is byte-identical. Tests: `docx/pdf-export/export-pdf-bidi-text.test.ts`.

- [x] **P2** PDF conversion reads mesh shadings: free-form and lattice triangle meshes (Types 4 and 5) and Coons and tensor-product patches (Types 6 and 7), painted by `sh`, under any clip, or as
      a pattern's fill with its background and box. No drawing format holds such a mesh, so what
      shows becomes a transparent PNG of about two pixels a point, behind the text at its place
      (`pdf/mesh-read.ts`, `mesh-raster.ts`, `content-mesh.ts`). Colours go through the shading's
      function and colour space at every pixel. Points, pixels and paint work are bounded, and a
      mesh over them is reported. A shading pattern is now placed by the page or form that sets it,
      not by the current matrix (ISO 32000-1 8.7.3.1). Evidence: `content-mesh.test.ts`; 18
      generated pages, one a folded patch, match `pdftoppm` but for edge smoothing, its CMYK
      conversion and the seams it draws between translucent triangles. Not compared with Word.

- [x] **P2** PDF conversion cuts curves, outlines and pictures by any clipping path, clips with
      dents, holes, several parts and even-odd fills included. Curves become lines within 0.05 pt
      and the shared region is worked out as polygons (`geometry/polygon-region.ts`,
      `stroke-outline.ts`, `pdf/content-cut.ts`); a cut outline is a filled shape in the pen's
      colour, and a cut rule or rectangle stays a rule where it is one, so tables are still found.
      A picture is cropped by a rectangle with its bytes kept (`a:srcRect`), and any other clip
      becomes its transparency (`pdf/picture-clip.ts`). Rules and paths stack in the order the page
      painted them. Work is bounded for each document (`PdfWork.clip`), and what is over it is
      reported. Evidence: `polygon-region.test.ts` (random tangled polygons against point tests),
      `content-cut.test.ts`, `clipped-artwork.test.ts`; 13 generated pages rendered with `pdftoppm`
      next to what the reader returns differ only by edge smoothing, the pixel a coarse
      picture is sampled at, and a dash phase the page model does not hold. Not compared with Word.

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

- [x] **P2** Preserve ideographic spaces and use the fallback for localized font names saved with an
      English alias. `tdf128375` matches Word's PDF text lines, and the stacked equation in
      `tdf66401` keeps the full width of its padding spaces.

- [x] **P1** Body paragraph track-bottom hyphenation: `useWord2013TrackBottomHyphenation` moves
      the line (or only the word when explicitly false) to the next page or column.
      `allowHyphenationAtTrackBottom` keeps the hyphenated line in place (#519).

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

- [x] **P2** Word keeps full-width spaces on the preceding line when they extend past the writing
      area. Its alignment excludes the trailing space widths. This restores Word's page count
      for the Japanese meeting notice in the browser corpus.

- [x] **P2** Body paragraphs with a `linesAndChars` document grid now apply the East Asian
      character-spacing adjustment and line pitch in Print Layout and PDF. The two lines and their
      baselines match LibreOffice on `tdf107359-char-pitch.docx` (`layout/document-grid.test.ts`).

- [x] **P2** Body paragraphs with a line-only document grid respect its pitch. The native Word
      PDF for `image-hyperlink` matches pixel for pixel at 96 DPI.

- [x] **P1** Thai, Lao, Khmer and Myanmar text breaks between grapheme clusters as Word 16 does
      (never inside a cluster; U+200B always breaks) (`text/complex-breaks.ts`). Measured on an
      install without a Thai editing language; dictionary word breaking is not modelled.

- [x] **P1** Fields LISTNUM, AUTONUM, AUTONUMLGL, AUTONUMOUT, DOCPROPERTY and SYMBOL are computed in
      layout, by Update Fields and on save, matching Word 16's output
      (`docx/__fixtures__/computed-fields`).

- [x] **P2** English Word formula fields support the `\* DollarText` field switch.
      Update Fields spells out the whole part, rounds the cents without carrying them, and
      shows an out-of-range error in bold. Non-English field results are preserved
      (`docx/computed-fields-extra.test.ts`, measured in Word 16).

- [x] **P2** SYMBOL `\h` keeps the surrounding
      Print Layout line spacing without changing glyph size or width (`docx/layout/line-height-effects.test.ts`).

- [x] **P1** Tight and Through follow the saved polygon on each line. Square, Tight and Through
      honour left-only and right-only text even on the narrower side. When the chosen side is
      blocked, layout retries below the picture or farther down its contour. See
      `src/core/docx/layout/word-corpus-rules.test.ts` and `tight-contour-steps.test.ts`.

- [x] **P1** Table AutoFit honors explicit twip widths on `gridBefore` and `gridAfter` gaps
      beside ordinary cells. A negative left indent gives an automatic table extra room
      in mode 15. Word 16.0.20625 saved grids, including repeated and multi-column gaps,
      are checked before and after save in `src/core/docx/layout/table-autofit-gaps.test.ts`.

- [x] **P2** Missing cell margins on a resolved table style default to zero. Word probes cover
      named and default styles, absent and unresolved styles, and fixed and AutoFit tables.

- [x] **P2** In Print Layout and PDF export, contextual spacing compares the last paragraph
      of a table cell with the end marker's default paragraph style. Word's row baselines
      match in `table-style-contextual-spacing-rows.docx`.

- [x] **P2** Print Layout and PDF rotate direct paragraphs in ordinary `btLr` and `tbRl` cells
      against the cell height in each table fragment. Word's page count and extracted text
      match in `tdf127118.docx`, including the merged cell across the page boundary.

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

- [x] **P2** Floating drawings resolve `wp14:sizeRelH` and `wp14:sizeRelV` independently from the
      page or margins before placement and painting. Word exports of `groupshape-relsize.docx`
      and its width-only and height-only variants verify the resulting group geometry.

- [x] **P2** Read fractional page settings as whole twips in the document model and section layout.

- [x] **P2** Use Word's default paragraph spacing when document defaults omit `w:pPrDefault`.
      An empty `w:pPrDefault` keeps single spacing with no paragraph gap.

- [x] **P2** An empty next-page section marker takes over the preceding terminal manual page
      break, as in `tdf121666_lostPage.docx`.

- [x] **P2** An inserted blank page before an odd- or even-page section break uses the sheet
      dimensions of the following section. Page 4 of `tdf136952_pgBreak3.docx` matches Word.

- [x] **P2** The section's document line grid controls body line spacing and can include table
      cells. Word PDF probes cover paragraph opt-outs and exact, minimum and multiple line
      spacing. Layout also honors inherited opt-outs.

- [x] **P2** Subscripts and superscripts use 65 percent of the source font size rounded to the
      nearest half-point. Word PDF exports verify this across sizes, five fonts and three
      compatibility modes.

- [x] **P2** Body layout omits HTML automatic spacing before its first paragraph and between
      consecutive items in the same list. The Word corpus includes one- and five-page examples
      where keeping those spaces added an extra page.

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

- [x] **P2** A negative-offset floating table follows an anchor that an earlier floating table has moved.
      Its pinned position still holds when its own wrapping moves the anchor. When it moves to the next
      page, the vertical offset can reach above the text margin, as Word's PDF shows.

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

- [x] **P2** SmartArt gradient fills, set on a shape or taken from the theme's format scheme, are
      drawn as gradients in Print Layout and as shadings in the PDF export, through the drawing the
      Word shapes use (`docx/diagram-shapes.test.ts`). Not compared with Word's own output.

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

- [x] **P2** Print Layout distinguishes visible literal U+00AD from discretionary
      `w:softHyphen` and preserves both encodings when saving edits. Explicit kerning survives a
      color change within a word or beside a space. Word 16 COM matched all 1,419 line starts in
      the wrapping probes, including legacy left alignment and modern justification.

- [x] **P2** Before mode 15, a document that compresses punctuation
      (`w:characterSpacingControl`) and takes its default East Asian font from the theme
      (`w:eastAsiaTheme` `minorEastAsia` or `majorEastAsia` in `w:rPrDefault`) squeezes the spaces
      of a line of any alignment to keep its last word, each space down to half its font's average
      character width (`OS/2` `xAvgCharWidth`), and the kept line ends at the margin (#751).
      Measured with Word 16 COM in modes 11, 12, 14 and with no mode: sweeps of the right indent by
      1 twip put the limit within a twip of the rule for Times New Roman (regular and bold), Arial,
      Arial Narrow, Georgia, Segoe UI, Verdana, Tahoma, Courier New, Calibri and Cambria
      (`docx/layout/issue-751-legacy-space-squeeze.test.ts`).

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

- [x] **P1** Save as PDF: text watermarks are stretched to their VML shape; Word shape and picture
      shadows are read by the core and drawn in both Print Layout and PDF; chart SVG text drop
      shadows and WordArt glow and reflection are drawn; lists in footnotes, endnotes, headers,
      footers and text boxes are indexed and tagged as lists, and links in floating text boxes in
      headers and footers are clickable; table, row, cell and section property changes
      (`w:tblPrChange`, `w:trPrChange`, `w:tcPrChange`, `w:sectPrChange`) get formatting balloons
      in Word's wording (one "Formatted Table" per table, "Top: 1\"" for a section);
      and `pdfALevel: 'A'` (PDF/A-2a) and `pdfUa: true` (PDF/UA-1) validate and declare conformance
      honestly (#318).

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

- [x] **P2** With `w:wordWrap` off, a word breaks at the last character that fits (ECMA-376
      17.3.1.45), except before East Asian punctuation that may not start a line. Evidence:
      `src/core/docx/layout/east-asian-line-breaks.test.ts`,
      `src/core/docx/kinsoku-settings.test.ts`.

- [x] **P1** A right-to-left line fills the space at the right of a picture first, measures its tab
      stops and hanging indent from the right margin whatever its indents, can be justified, and
      orders the text on each side of a picture on its own. Compared with Word only for the PDF
      corpus. Evidence: `src/core/docx/layout/several-pictures-one-line.test.ts`,
      `src/core/docx/layout/tab-stops.test.ts`.

- [x] **P1** The last line of a justified right-to-left paragraph starts at the right, as does a line
      of one word, which has no space to stretch, in Print Layout and the PDF export. Not measured
      against Word. Evidence: `src/core/docx/layout/paragraph-layout.test.ts` ("justified
      right-to-left text"), `src/core/docx/layout/bidi-run-order.test.ts`.

- [x] **P2** With several both-sides wrapped pictures on one line, text fills every strip they leave
      that is wide enough. The least strip width between two pictures is not measured in Word.
      Evidence: `src/core/docx/layout/several-pictures-one-line.test.ts`,
      `src/core/docx/picture-wrap.test.ts`.

- [x] **P1** Table AutoFit reads, keeps and counts a percentage `wBefore`/`wAfter` as a share of the
      text width (ECMA-376 17.4.86). Not compared with Word's saved grids. Evidence:
      `src/core/docx/layout/table-autofit-gaps.test.ts`.

### Ribbon

- [x] **P1** Pictures in Word headers, footers, footnotes and endnotes: Picture Format, crop, size,
      position, arrow keys and wrapping work in Draft and Print Layout, one undo step each, and are
      saved in their own part. Pictures in notes stay in line, as in Word 16. The crop handles turn
      with a rotated or flipped picture. Evidence: `docx/note-pictures.test.ts`,
      `src/ui/src/docx/print-story-floats.test.ts`, `e2e/docx/print-picture-stories.spec.ts`
      (2026-12-27).
- [x] **P1** Wrap Text > Edit Wrap Points: points are moved, added and removed by mouse, touch and
      keyboard, saved as `wp:wrapPolygon edited="1"`, and text follows them in the editor, Print
      Layout and PDF. Refused in protected documents. Evidence:
      `src/ui/src/docx/wrap-points.test.ts`, `docx/layout/tight-contour-steps.test.ts`, security
      corpus `docx-wrap-points` (2026-12-27).
- [x] **P2** WordArt made in Word or Excel opens for editing: text, fill, outline, shadow, effects
      and transform. An edit writes only what changed, in the Choice and the Fallback, and keeps the
      rest. Gradients run from corner to corner or in rings, with transparency, on the page and in
      the PDF. Files edited here were opened in Word 16 and Excel 16. Evidence:
      `docx/office-word-art.test.ts`, `xlsx/edit/office-word-art.test.ts`,
      `drawingml/word-art-gradient.test.ts` (2026-12-27).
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

- [x] **P1** Table Design and Layout tabs: table styles and style options, Cell Size and AutoFit,
      cell alignment and margins, Repeat Header Rows, Formula, Convert to Text, Select and Draw
      Borders (2026-11-27). Repeat Header Rows reports a mixed state when only some selected rows repeat.

- [x] **P2** Word tables: Layout > Draw Table (a rectangle in the body draws a one-cell table; a
      line inside a cell splits it into columns, cutting a grid column when needed, or into rows)
      and the Eraser (erasing an inner line merges the two cells beside it when they form a
      rectangle, an outer line loses its border), each one undo step, Esc to stop
      (`docx/table-draw.ts`, `src/ui/src/docx/table-freeform.ts`, 2026-11-27).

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

- [x] **P1** Equation tab: Insert New Equation and Alt+=, the built-in gallery, Convert
      (Professional and Linear), Normal Text, Unicode and LaTeX input, symbol and structure
      galleries, and in-place editing of linear text that rebuilds the equation exactly.

- [x] **P1** Picture Format offers Corrections (25 brightness and contrast combinations), Color
      (original, grayscale, black and white, sepia), Transparency and Reset Picture. The Picture
      Styles gallery has keyboard-accessible previews. Picture Border sets colour and weight,
      Picture Effects adds a shadow, inner shadow, glow, soft edge or reflection, and Height and
      Width resize proportionally. Crop, Wrap Text, Alt Text and Arrange stay available.
      `e2e/docx/picture-drop-wrap.spec.ts` checks preview, undo, save, reopen and reset.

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

- [x] **P2** A host's signing key may be ECDSA on P-256 or P-384 as well as RSA
      (`ecdsa-sha256`, `ecdsa-sha384`), and signatures made with such keys are verified in every
      product, where they used to read as unsupported. The kind of key comes from the certificate,
      never from the method the file names (`opc/signature/verify/ecdsa.test.ts`,
      `opc/signature/sign/sign-package-ecdsa.test.ts`). Checked against OpenSSL and Web Crypto
      values; not opened in Office.

- [x] **P2** Sign offers the signature lines of headers and footers after those of the body, and a
      double-click on one in an open header or footer opens the Sign dialog for it
      (`src/core/docx/signature-line-stories.test.ts`,
      `src/ui/src/docx/signature-line-stories.test.ts`). The order was not compared with Word.

- [x] **P1** Insert group order, command placement and label fit at 1600px and 1280px match Word
      in all six bindings (`e2e/docx/ribbon-insert-order.spec.ts`, 2026-11-27).

- [x] **P1** Insert > 3D Models embeds a self-contained GLB 2.0 with a PNG fallback at the caret.
      Insert > Object embeds an existing DOCX, XLSX or PPTX as a native inline file icon.
      The original bytes and preview survive save and reopen.

- [x] **P1** Insert > 3D Models also takes OBJ (with its MTL and PNG or JPEG pictures picked
      together), STL (text and binary), PLY (text and binary in both byte orders, with colours) and
      3MF (components, build items, units, base materials, colour groups and textures), and embeds
      each as a self-contained GLB 2.0. The scene is scaled so the default camera frames the model.
      `drawingml/model-import/*.test.ts`; the GLB loads in three's `GLTFLoader`
      (`src/ui/src/pptx/render/model3d-import.test.ts`). Written from the public format
      descriptions, not compared with Office; what is left out is in the open list (2026-12-23).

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

- [x] **P2** Equations with upright, script, fraktur or double-struck letters or formatted control
      characters (up to 200 structures) are edited as linear text and keep those formats. Evidence:
      `src/core/math/equation-control-formats.test.ts`,
      `src/core/math/equation-run-formats.test.ts`, `src/ui/src/docx/equation-editing.test.ts`.

## PowerPoint

- [x] **P2** Effect DAGs (`a:effectDag`) with sibling effects, blends or offsets are painted through
      one SVG filter per shape, picture, text box or group in all five bindings: each sibling works
      on the shape itself and the shape is painted once between them, a chain feeds each effect the
      result before it, `a:blend` blends the effects of its container with its mode (`mult`,
      `screen`, `darken`, `lighten`) and a single effect with what lies below it, `a:xfrm`
      and `a:relOff` move, `a:alphaMod` masks, and references to named containers resolve. A DAG
      that one list of effects paints keeps that painting. At most 16 levels, 128 steps, eight blurs,
      glows and soft edges, a filter region of 1,280 px around the shape, and about 0.15 s of
      painting at 100% zoom as measured in headless Chromium; a larger DAG is painted as one list and
      says so. An untouched DAG is written back alone, also after a theme change, which recolours
      the graph. An edited effect retires the graph and is saved as an `a:effectLst` instead of the
      DAG, for shapes, pictures and connectors; undo brings the DAG back. Duotones of a DAG use
      their own two colours, in their order, instead of black and white. Semantics, those of
      `a:blend` included, were read from ECMA-376 Part 1, 20.1.8. The filters were looked at on a test page in Chromium, not in the
      five demos, Firefox or Safari, and nothing was compared with PowerPoint. What is left is in the
      checklist. Evidence: `drawingml/effect-dag-graph.test.ts`,
      `PptxEffectDagExtractor.test.ts`, `effect-dag-paint.test.ts`,
      `PptxHandlerRuntimeSaveEffectsWriter.test.ts`, `effect-dag-edit-save.test.ts`,
      `effect-graph-plan.test.ts`, `render/effect-graph-filter.test.ts`,
      `dom/elements/image-frame.test.ts`.
- [x] **P1** Headless PowerPoint SVG and PDF exports break a word wider than its line in horizontal
      text boxes and table cells. Rows grow with the text, and an explicit no-wrap box keeps the
      word on one line. PowerPoint 16.0 build 20625 split `ABCDEFGHIJKLMNO` in 12 pt Arial across
      four lines (`ABCD`, `EFGHI`, `JKLM`, `NO`) in a 37.5 pt box and cell. Both exports matched
      those lines and placed the next row's baseline at 254.27 pt against 254.30 pt in PowerPoint's
      PDF. Its SVG rounded baselines to pixels. Checked merged cells with margins, styled runs,
      saved autofit and graphemes that cross runs (`svg-long-words.test.ts`,
      `wrap-styled-runs.test.ts`).
- [x] **P3** A PowerPoint slide show starts in Svelte where the browser refuses full screen (it runs
      in the window, as in the other bindings), and the question about ink at the end of a show takes
      the focus and keeps Tab inside it in Svelte and Vanilla (`e2e/pptx/show-ink-question.spec.ts`,
      all five bindings).
- [x] **P3** A whole PowerPoint paragraph dragged to another place in the box being edited keeps the
      list editor working, in all five bindings and in a shared deck: the block Chromium adds
      without the editor's token takes the format of the paragraph before it, so paragraph formats
      stay drawn and a shared edit is not cancelled (`render/inline-list-adopt.ts`,
      `inline-list-deletion.test.ts`, `collaboration-inline-editor.test.ts`,
      `e2e/pptx/inline-paragraph-drag.spec.ts`).
- [x] **P3** Undo and Redo select the same things in all five PowerPoint bindings, as desktop
      PowerPoint 16 does. Measured through its object model (bring to front, group, cut and paste,
      with other objects or nothing selected before Undo and Redo, and from another slide): Undo
      shows the slide the command ran on and selects what was selected when it ran; Redo selects
      what the command left selected. In a master view and in a shared room the selection is left
      as before (`render/controller/history-selection.ts`, `history-selection.test.ts`,
      `e2e/pptx/undo-selection.spec.ts`).
- [x] **P3** Dragging the Format pane's text colour box shows each shade on the words that were
      selected when the pane was opened, in all five PowerPoint bindings; the settled pick is one undo
      step from the runs as they were, and a drag that ends where it started leaves them alone
      (`render/live-color-input.ts`, `held-characters.test.ts`, "a colour dragged in the pane" in
      `e2e/pptx/inline-edit-formatting.spec.ts`).
- [x] **P3** Draw Table and Eraser behave as measured in PowerPoint 16 build 20625 (2026-12-29,
      the two tools driven by the mouse, the saved XML read back). A click on an inner edge merges
      the two cells when they form a rectangle and otherwise only takes that edge's line away
      (`a:noFill` on both sides); a click on an outer edge changes nothing, which the Eraser here now
      does too in all five bindings. Draw Table makes one cell without a table style, outlined with
      the 1 pt solid pen, which `render/drawn-table.ts` does with "No Style, No Grid", the same
      picture (`table-draw.test.ts`).

- [x] **P3** Table Design > Shading > Texture fills the selected cells with a tiled picture in all
      five bindings: eight textures of our own, drawn by code (`ooxml-core/pptx`,
      `textures.ts`; PowerPoint's are Microsoft's pictures and are not copied). A pick is written as
      PowerPoint 16 writes a texture (`a:blipFill` with `a:tile` at 100% from the top left, read
      back from `Fill.PresetTextured`), and a cell picture with `a:tile`, from any file, is drawn
      repeated on screen and in the SVG export instead of stretched. PowerPoint 16 build 20625 opens
      and draws all eight from a file we saved (`textures.test.ts`,
      `table-cell-shading-edit.test.ts`, `table-shading-gallery.test.ts`, `table-backdrop.test.ts`,
      `svg-table-edges.test.ts`).

- [x] **P3** Table Design > Shading > Table Background takes a picture. It is written as
      `a:tblPr/a:blipFill` stretched, as PowerPoint 16 writes it, and drawn once over the whole
      table in all five bindings and the SVG export. Measured 2026-12-29 in PowerPoint 16 build
      20625 (`Table.Background.Fill.UserPicture` and a slide export): a table style that fills its
      cells covers the picture, a cell with `a:noFill` shows the part of the table-wide picture
      under it (also under a filling style), and so does a see-through cell fill. A cell without a
      fill of its own now shows the table background here too, not the slide. PowerPoint opens and
      draws a saved file of ours the same way (`table-cell-shading-edit.test.ts`,
      `table-backdrop.test.ts`, `svg-table-edges.test.ts`). A see-through cell fill is still drawn
      opaque here.

- [x] **P3** Table Design > Shading > Gradient: the Light and Dark Variations are PowerPoint's.
      Measured 2026-12-29 by picking its tiles in PowerPoint 16 build 20625 and reading the saved
      file: stops at 0, 50 and 100 percent of the colour (keeping `lumMod`/`lumOff`, sRGB or theme)
      with `a:tint` 66/44.5/23.5% and `a:satMod` 160%, or `a:shade` 30/67.5/100% and `a:satMod`
      115%, the eight `a:lin` angles, the centre and corner circle paths and each corner's
      `a:tileRect`. The colours computed here are within two 8-bit levels of PowerPoint's own export
      of the same cell. A later pick starts from the colour without those transforms, and a theme
      change recolours the stops (`table-shading-gallery.test.ts`,
      `table-cell-shading-edit.test.ts`; all five bindings share the gallery).

- [x] **P3** Table Layout > Cell Margins: the Wide preset is PowerPoint's, 0.15 inch (137160 EMU)
      on every side, not 0.1 inch. Measured 2026-12-29 by picking Wide, Narrow, None and Normal in
      PowerPoint 16 build 20625 and reading the saved `a:tcPr`: Narrow writes only `marL` and
      `marR` 45720, None four zeros and Normal nothing, and a table saved with Narrow now shows
      Narrow as applied (`table-layout-commands.test.ts`; all five bindings share the gallery).

- [x] **P1** The headless PowerPoint SVG and PDF exports set vertical and stacked text (`vert`,
      `vert270`, `eaVert`, `mongolianVert`, `wordArtVert`, `wordArtVertRtl`) in shapes and table
      cells, and draw the shadow, glow, soft edges and reflection of groups, tables, charts and
      SmartArt, with scaled and skewed shadows and reflections. Editors and exports place
      reflections by one shared rule (`pptx/editor/render/effect-placement.ts`). Compared with
      PowerPoint 16.0.20625: 198 of 213 upright characters and the first character of all 47 turned
      runs compared in the fixture lie within 1.5 pt, the other 15 (a text shrunk by autofit) within
      5 pt; 46 of 48 shadow and reflection boxes lie within 0.4 pt, the others 0.75 and 1.3 pt off.
      PowerPoint grows no table row for sideways text (48 cells), refuses a file with `a:ruby` and
      ignores a reflection's `rot`, so none of these is a gap.

- [x] **P1** Objects of a slide or notes page that share an id keep their content on load: groups
      are found by their place, not by their id, and each doubled object gets an id of its own, with
      animations and connectors staying where PowerPoint puts them (`shared-shape-ids.test.ts`,
      `shape-tree-child-order.test.ts`, 2026-12-27).

- [x] **P1** Export slides, plain speaker notes and grid handouts as PDF in Node with selectable
      text, slide outlines, and supported shape links (`ooxml-core/pptx/pdf-export`, #488).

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

### Cloud storage integration

- [x] **P1** Someone who joins a shared PowerPoint deck without the original file, or with an older
      copy, saves its charts with their workbooks, SmartArt, embedded objects, ink, sounds, pictures
      and clips complete. Parts are sent only when somebody asks for them (`pptx:parts`,
      `collaboration-parts*.ts`), and answers are checked against their description. What cannot be
      sent is named in a notice; the owner's write-back is refused only when an object from a file
      is missing and the owner's file has nothing in its place. Evidence:
      `collaboration-parts.test.ts`, `part-manifest.test.ts`, a security corpus case, the fixture
      decks (all complete except those with media over the size limit, which is named), the five
      demos, saved files opened in PowerPoint (2026-12-27).
- [x] **P2** Optional shared host OneDrive connection resolves sharing links and saves native DOCX,
      XLSX, PPTX and VSDX through Graph and each editor's byte/storage contract. Sessions retain
      baseline/local/remote versions on content conflicts and support separate cloud-copy recovery;
      revision-only changes are retried once when the remote content is unchanged. The suite tracks
      pending cloud saves separately from local checkpoints and exposes explicit sharing scopes.
      Test transports are test-local; no public mock service or simulation UI ships.
      See [integration and package reference](../suite/onedrive-integration.md) and
      [acceptance matrix](../suite/onedrive-integration.md#testing).

### File format and preservation

- [x] **P1** Opening a Strict Open XML deck now reads custom theme colours and fonts, classic
      charts and Strict percentage attributes (`50%` as well as `50000`) by normalizing Strict
      namespaces and percentages in `PptxHandlerRuntimeState`, `PptxHandlerRuntimeThemePartModel`,
      `chart-part-repair.ts` and `PptxGraphicFrameParser`. Evidence:
      `src/core/pptx/__tests__/integration/strict-conformance-roundtrip.test.ts`.

- [x] **P3** Copying a group directly while keeping member ids now renews duplicated member ids
      and rebinds internal connectors to the copied group's shapes during save
      (`src/core/pptx/core/core/runtime/element-save-source.ts`). Evidence:
      `src/core/pptx/__tests__/integration/duplicate-element-save.test.ts`.

- [x] **P1** Linked pictures and media follow PowerPoint's default: nothing linked is downloaded
      when a deck opens, and a translated security bar offers Enable Content for that
      presentation (all five bindings and the suite; host `allowExternalContent` changes it).
      Enable Content redraws without reloading, keeps undo history, and is each collaborator's
      own choice.
      Evidence: [powerpoint-external-content.md](../shared/external-content.md),
      `e2e/pptx/allow-external-content.spec.ts`.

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

- [x] **P2** Undo removes a pasted chart from the layout after saving, even on a blank layout or
      after the gallery reads the layout again. Redo restores it once. A save that merely omits
      inherited shapes keeps the chart. `template-paste-history.test.ts` checks the layout XML,
      unique shape IDs, separate chart parts and reopened slides. `template-paste-relationships.test.ts`
      covers omitted artwork and duplicate slides. `e2e/pptx/template-paste-history.spec.ts` checks
      the saved layout after paste, Undo and Redo in all five viewers. Desktop PowerPoint 16.0
      build 20625 opened all 24 decks and reopened their saved copies (2026-12-30). With and
      without a logo and a layout reread, the original, paste, two undo saves and two redo saves
      had 0, 1, 0, 0, 1, 1 layout charts. The slide chart and any logo survived all 48 checks.

- [x] **P2** A raster picture copied from a slide into a layout or master gets an image
      relationship on the receiving part and continues to share the original embedded media.

- [x] **P2** An embedded SVG picture copied from a slide into a layout or master keeps both
      its SVG and any raster fallback, with the image relationships rebased to the receiving part.

- [x] A slide jump specified by index on a layout or master writes an internal slide relationship
      relative to that template. Out-of-range targets are omitted rather than leaving a dangling link.

- [x] **P1** Collaborators starting from the same deck can save a chart copied between slides
      with conflicting relationship ids, edit it independently and paste it again after one
      client has saved the source slide's deletion (`collaboration-chart-save.test.ts`).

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

- [x] **P2** A presentation's existing [Revision Information part](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-pptx/ca43e072-32cf-47db-99e2-f751fa624118)
      survives a slide rename and reorder, including its original bytes, content type and internal
      relationship. The package test reopens and saves the result again; it does not establish
      revision authoring or interoperability with PowerPoint's revision workflow.

- [x] **P2** A picture that was deleted (also with its slide), or whose insertion or fill was undone
      after a save, is left out of the next saved file when no other part names it
      (`save-picture-media.ts`). The open deck keeps the bytes, so an undo after the save brings the
      picture back, also when a Slide Master command or a paste of slides opened the deck anew in
      between. A file saved from a shared session keeps them, for an undo by a colleague who opens
      it, and so does a picture that the file already came with and nothing showed
      (`__tests__/integration/deleted-picture-media.test.ts`, `save-picture-media.test.ts`). The
      size of the file was not compared with one PowerPoint saves.

- [x] **P3** Existing picture tiles save edited placement through the model, and so do a loaded
      picture's stretch insets and a switch between tile and stretch
      (`applyExistingPictureLayout` in `save-picture-fill.ts`, `save-picture-fill.test.ts`). The
      Fill section's tile and stretch controls (all five bindings) reach a loaded picture-filled
      shape too, and a tile written without any attribute (`<a:tile/>`) is drawn and edited as
      tiled and stays bare when unedited (`picture-tile-parse.test.ts`). A plain picture (`p:pic`)
      has the same fields under its crop in the Picture section, because its Fill is the area
      behind it (`render/inspector/picture-layout-fields.ts`, `picture-layout-fields.test.ts`, and
      a test per binding's picture panel). A change reaches the other selected pictures: a switch to
      tile or stretch all of them, an offset or a scale those of the same mode. The section does not
      yet list a placement the selection disagrees on for Apply to all. Where PowerPoint's own pane
      offers these fields for a plain picture is not measured.

### Editing and slide show

- [x] **P1** Find, Replace All and deck-wide commands in a deck that is still opening cover the whole
      deck. An open search adds the matches of each slide as it arrives (counter, list and marks),
      keeps the current match where it is and says that it is not complete; each slide is searched
      once. Replace All, themes, variants, Slide Size, Header & Footer, Set Up Slide Show and Apply
      To All wait in one queue and run one after the other, in the order asked, each once, as one undo
      step or one opened dialog, when the deck is whole and no text is being edited. The next one
      starts when the edit before it is on screen; the same command asked for again replaces the one
      that waits; a save waits for what was asked before it (at most ten seconds behind typing). The
      bar and the progress line say so, take them back, and name one that could not run. They lapse
      when the load fails, another deck is opened or the deck becomes read-only, and Replace All also
      when the bar closes or the query or the replacement changes. Evidence (written, not yet run): `find-replace-arrivals.test.ts`,
      `progressive-deck-controller.test.ts`, `progressive-commands.test.ts`,
      `waiting-deck-commands.test.tsx` (React), a test per binding and
      `e2e/pptx/progressive-editing.spec.ts`; the shared logic was checked with scripts (2027-01-02).
- [x] **P3** A slide show started from the headless building blocks has a pen and asks about its ink at
      the end, in all five bindings: React and Svelte in their canvas block, Angular in the optional
      `pptx-building-blocks-show` block, Vue and plain JavaScript through the viewer their block runs.
      Evidence (written, not yet run): `building-blocks-show-ink-contract.mjs` in each binding's
      building block tests, `e2e/pptx/building-blocks.spec.ts` (2027-01-02).
- [x] **P3** The question about ink at the end of a show answers alike in all five PowerPoint viewers:
      Escape and the close button keep the ink (one Undo takes it back), a press outside answers
      nothing, and only Discard removes it. A key still held from the show answers nothing. A read-only
      deck cannot keep ink: its show ends with no question and without the ink. Desktop
      PowerPoint was not measured. Evidence (written, not yet run): `presentation-ink-question.test.ts`,
      `modal-focus.test.ts`, a dialog test per binding, `e2e/pptx/show-ink-question.spec.ts`
      (2027-01-02).

- [x] **P3** Arabic letters on curved WordArt are joined in PDFs made from the page's drawing. The
      letters of text on a path are placed one by one, and each Arabic one now keeps the glyph of
      the form it takes in its word (from the font's features or its presentation forms), as on
      straight lines. Evidence: `src/core/pdf/write/pdf-svg-directed.test.ts`.

- [x] **P1** In a shared deck, a word or number two people change at once stays one whole version,
      the same for everybody, and the other author is told. Two people who break or join a paragraph
      at one place keep every word once. Converting a text box to SmartArt takes along what others
      type meanwhile, and speaker notes two people type at once are merged. In random sessions of
      two people typing, 0.3% ended with any fault (68% before). Everybody in the room needs this
      version. Evidence: `src/core/pptx/editor/render/shared-text/*.test.ts`, `collaboration-rebase.test.ts`
      (2026-12-27).
- [x] **P1** Hebrew and Arabic in the PDFs of PowerPoint and Visio are written in the order they are
      shown, with joined letters and mirrored brackets, in the text layer too, so a search finds
      them. Which side a sign at the end of a line takes was measured in PowerPoint 16. Evidence:
      `pdf/write/pdf-svg-directed.test.ts`, `pptx/pdf-export/right-to-left.test.ts`,
      `pptx/converter/svg-line-direction.test.ts` (2026-12-27).
- [x] **P2** Tiled pictures and tiled picture fills repeat in PowerPoint PDFs, outside table cells,
      instead of being stretched. Evidence: `picture-tiles.test.ts` (2026-12-27).
- [x] **P1** Slide-show narration and camera clips in a Cameo. Record > From Beginning and From
      Current Slide record the microphone for each slide while the show runs (pause, continue,
      stop); keeping it puts a hidden sound marked `p:audio/@isNarration` and the time of the slide
      on each slide, in one undo step. Clear Recording clears timings or narrations on one slide or
      all, never a sound without the mark. Record camera clip takes the place, shape, outline,
      shadow, order and animations of the slide's Cameo, and Reset to Cameo turns it back. In all
      five bindings and on phones; `disabledFeatures: ['recordNarration']` keeps the microphone out.
      PowerPoint 16 opened the files without repair, read the sounds, times and clip, and kept the
      mark when it saved them; recording was tried in Chromium with a generated sound and picture
      only (`narration.test.ts`, `cameo-clip.test.ts`, `record-narration.spec.ts`,
      `record-cameo.spec.ts`, 2026-12-27).
- [x] **P2** Rehearse with Coach (Slide Show tab, all five bindings): a start dialog, tips during
      the show and in Presenter View, and a report. Pauses, pitch and loudness are measured from the
      sound on the device, which is never recorded. Filler words, repeats, wording, reading from the
      slides and the exact pace need recognised words: on the device where the browser offers it, by
      a host's service the person ticks, or online only when the host allows it and the person ticks
      it for that rehearsal. The report says what it could not measure. The microphone rests while
      the tab is hidden and is released before the question about ink, when it is unplugged and when
      the viewer goes away (`e2e/pptx/rehearse-with-coach.spec.ts`, `src/core/speech/coach.test.ts`,
      `coach-controller.test.ts`).
- [x] **P2** Presenter View shows the end of the show in Angular and on React's phone console, and
      Svelte's console closes with the show. The question about ink is visible after a full-screen
      show in React and Vue, and Angular's Presenter View is readable in light themes
      (`e2e/pptx/presenter-view-controls.spec.ts`, `PresentationMode.keep-ink.test.ts`,
      `mobile-presenter-view.component.test.ts`).
- [x] **P2** Designer: Design > Design Ideas opens a pane in all five bindings with up to 18 ideas
      made on the device from the deck's theme, for slides with a title and a list, one to four
      pictures, a table or a chart (lists also as SmartArt). A pick is one undo step and is replaced
      by the next pick; after an edit, new ideas start from the edited slide. The pane takes turns
      with the Format, Comments, Selection and add-in panes. A host can turn it off or add its own
      provider (`customization.designer`), which then gets the slide's text; without one nothing is
      sent. Evidence: `e2e/pptx/designer.spec.ts`, `src/ui/src/pptx/designer/*.test.ts`,
      `designer-controller.test.ts`, `src/core/pptx/designer/*.test.ts`.
- [x] **P1** A SmartArt drawing laid out again keeps every shape the editor draws. Each `dsp:sp` has
      its own presentation point with a place in the tree, shapes without words have no text body,
      and a deleted node takes only its own points and connections along. Evidence: PowerPoint
      16.0.20625 opened 415 of 415 edited gallery files without repair and used the saved drawing in
      311 (46 before); the others it lays out itself. Tests: `smartart-drawing-points.test.ts`,
      `smartart-saved-tree.test.ts`, `shape-presentation.test.ts`.

- [x] **P1** Changes of the order of a SmartArt reach the slide and the file: Move Up and Down, Add
      Before, After, Above and Below, Promote and Demote write `srcOrd` and the parent, and
      PowerPoint keeps the new order when it lays the diagram out again after a resize. Evidence:
      `SmartArt.AllNodes` (order, level, text) matched in 415 of 415 files. Tests:
      `node-ops.test.ts`, `smartart-saved-tree.test.ts`.

- [x] **P2** A SmartArt layout switch waits for the layout library. One shared helper
      (`smartart-layout-switch.ts`) serves all five bindings: the last choice wins, it is one undo
      step, and Undo, a slide change or closing the viewer cancels it. The saved file no longer
      holds the earlier layout's presentation points. Tests: `smartart-layout-switch.test.ts`,
      `remove-points.test.ts`, `e2e/pptx/smartart-layout-switch.spec.ts`.

- [x] **P2** SmartArt pictures survive edits made in quick succession, and the saved drawing keeps
      them. Evidence: PowerPoint used the drawing of two picture layouts after redrawing, moving,
      adding, deleting and switching layout (12 of 12 files, 2 before). Tests:
      `smartart-reflow-picture-rebuild.test.ts`, `smartart-picture-reflow.test.ts`,
      `smartart-saved-tree.test.ts`.

- [x] **P2** Keep Slides Updated works in all five bindings where the host's storage reports live
      changes (`render/show-updates.ts`, `render/show-gate.ts`, `render/controller/live-show.ts`). A
      version that others stored comes in during a show once nothing moves and no timings are
      rehearsed; the show stays on its slide and step, and ink, the last slide viewed and the way
      back from a zoom or custom show follow their slides. A version that would remove the slide on
      screen or restart its animations waits for Update Slides or the next slide. The audience
      window gets the presenter's deck (`render/controller/presenter-deck-refresh.ts`). It waits,
      too, while notes are typed in Presenter View and until the questions about ink and timings are
      answered. Tests: `show-updates.test.ts`, `live-show.test.ts`,
      `presenter-deck-refresh.test.ts`, `presenter-session-controller.test.ts`, a live show test per
      binding and `e2e/pptx/keep-slides-updated.spec.ts`. Not compared with PowerPoint.

- [x] **P2** Live captions have one setting behind the Subtitles command, Set Up Slide Show,
      Presenter View and `J` in all five bindings, and a host switch that removes them
      (`customization: { captions: { enabled: false } }`). Listening ends with the setting or the
      show and does not start again after the microphone is refused
      (`render/presentation-subtitles.ts`, `presentation-subtitles.test.ts`, a caption test per
      binding, `e2e/pptx/live-captions.spec.ts`). They use the browser's speech recognition, see
      `PRIVACY.md`; there is no translation as in PowerPoint's subtitles.

- [x] **P2** Hide Ink menu > Delete All Ink on This Slide and in This Presentation (PowerPoint, all
      five bindings): one undo step, ink in groups included, locked objects and layout or master ink
      left alone. The strokes of deleted ink leave the saved file too, unless another part uses
      them. Tests: `e2e/pptx/delete-ink.spec.ts` (all five bindings). Not opened in PowerPoint
      itself after a delete.

- [x] **P3** Delete All Ink: the locks of PowerPoint's own ink (`a14:cpLocks`, [MS-ODRAWXML]
      `CT_ContentPartLocking`) are read and saved, so ink locked against selection stays (PowerPoint
      16 reports the saved ink as locked for selection, checked through COM). A group that loses ink is
      fitted to what stays, and one left with a single member gives way to it, as PowerPoint does when
      a group item is deleted (measured through COM, `core/utils/group-refit.ts`). Ink that stays in
      a group is now saved inside its `mc:AlternateContent` and in the group's child space, where
      PowerPoint shows it. A file saved during a shared session no longer keeps the deleted ink parts;
      the shared elements carry the strokes, so an undo writes them again. Tests:
      `delete-ink.test.ts`, `ink-locks.test.ts`.

- [x] **P2** Review: unread slide changes and Show Changes (PowerPoint, all five bindings). In a
      shared session a slide others changed since you saw it has a mark on its thumbnail, Review >
      Show Changes lists those slides with what changed (objects, notes, settings or a new slide) and
      who, showing a slide for a second or Mark All as Read clears them, and a change made while you
      were away is marked when you rejoin. What was seen stays on the device as hashes
      (`PRIVACY.md`, `slideChanges`), and the only addition to the room is the optional
      `pptx:changes` map (`docs/shared/collab.md`). Follows PowerPoint's public description of its
      thumbnail marks; what it does not yet do is in the parity checklist. Tests:
      `collaboration-slide-changes.test.ts`, `slide-changes-controller.test.ts`, one per binding,
      `e2e/pptx/slide-changes.spec.ts` (all five bindings).

- [x] **P2** Review: an edited comment is unread again, and what one tab reads the others show as
      read at once (PowerPoint, all five bindings, which share the code). Beside the key of author
      and time, a read comment is now recorded with a hash of the words read; one read before that
      stays read. Editing a comment counts as reading it. The device's store announces what was read
      to the other tabs of the site (`BroadcastChannel`, no network request; `PRIVACY.md`). Our own
      rule, since PowerPoint's is not documented. Tests: `comment-read-controller.test.ts`,
      `comment-read-keys.test.ts`, `read-state-store.test.ts`,
      `e2e/pptx/comment-read-state.spec.ts`.

- [x] **P2** Review > Mark All as Read and unread comments (PowerPoint, all five bindings): comments
      and replies by other people are marked as new in the pane, on the slide and on its thumbnail
      until they were read. Viewing a slide for one second reads its comments; File > Options >
      Advanced changes that. The state is kept on the device as hashes (`PRIVACY.md`), never in the
      file or a shared room, and a host can turn it off or keep it itself (`comments.readState`).
      Our own rule, since PowerPoint's is not documented. Tests:
      `src/core/embedding/comment-read-state.test.ts`, `e2e/pptx/comment-read-state.spec.ts` (all
      five bindings).

- [x] **P3** A PowerPoint element copied in one browser window or tab is pasted in another as the
      element itself, with its parts, in all five bindings (Chrome and Edge, which have web custom
      clipboard formats). What is written names neither the presentation nor a place on the device:
      parts get neutral names, a chart's workbook is written once and without its properties and
      folder, pictures lose their metadata, and an element with any other trace is not written
      (`src/core/pptx/core/carried/transfer.ts`). What is read is bounded and gets the checks of a
      shared room, and stricter ones for file names, links and ids
      (`src/core/pptx/editor/render/transferred-elements.ts`). The newer copy wins. The host turns
      both sides off with `disabledFeatures: ['copyBetweenWindows']`; `PRIVACY.md` has an entry.
      Limits: other browsers, and clips, embedded objects, zooms, 3D models, GIF, EMF, WMF and TIFF
      pictures elements with a link to anything but the web or a mail address, and charts whose
      workbook or formulas refer to other files, still arrive as text or picture; the custom style
      of a table stays behind with a notice; the headless React building blocks keep copies in the
      page. Tests: `transferred-elements.test.ts`, `element-transfer.test.ts`,
      `element-copy-signal.test.ts`, one test per binding, `e2e/pptx/paste-between-windows.spec.ts`
      (all five bindings).

- [x] **P3** A PowerPoint table pasted into another open file keeps its custom table style
      (`src/core/pptx/core/carried/table-styles.ts`): the definition is added under its own GUID, or
      under a new one when the file has another style there, with its pictures. The newer copy wins
      between the viewer's clipboard and the system clipboard, for Ctrl+V and the Paste button, in
      all five bindings (`src/ui/src/pptx/render/newer-copy.ts`). Limits: in a shared session the
      style stays with the person who pasted (a notice says so); Paste Special always uses the
      viewer's own copy; when the browser refuses the clipboard, the viewer's own copy is pasted.
      Tests: `carried/table-styles.test.ts`, `newer-copy.test.ts`, `same-picture.test.ts`,
      `element-copy-source.test.ts`, one test per binding, `e2e/pptx/paste-newest-copy.spec.ts`.

- [x] **P2** Reuse Slides (PowerPoint, all five bindings) takes slides from decks with custom table
      styles, comments and embedded fonts. Only what the chosen slides use is brought. Table styles
      are merged by id without changing the deck's own: an equal one is shared, another definition
      under the same id gets a new GUID, and the pictures of a style come along. Classic and
      threaded comments come with their authors, matched to authors of the deck or added, and with
      their replies. Embedded fonts come within 64 MiB together and only when their licence flags
      allow it; a notice names each font that stayed behind and why. Limits: in a shared session the
      added styles and fonts stay in the copy of the person who imported (a notice says so); undo
      leaves unused styles and fonts in the file; `insertSlidesFromBase64` does not report left-out
      fonts. Tests: `src/core/pptx/core/builders/sdk/import-*.test.ts`,
      `src/ui/src/pptx/render/slide-package-clipboard.test.ts`,
      `e2e/pptx/reuse-slides-shared-parts.spec.ts` (all five bindings).

- [x] **P2** Format pane section order: a host's `inspector.sectionOrder` moves the sections in the
      document, so the Tab key goes through them as they are drawn, in all five bindings
      (`resolveFormatSections`, each binding's Format pane section test,
      `inspector-customization.test.ts`, `e2e/pptx/format-pane.spec.ts`). Limit: in vanilla a
      runtime customization change rebuilds the chrome, so keyboard focus is lost.

- [x] **P2** Apply to all for a picture fill, a bevel and object sizes: the pane offers it for a
      picture fill, a bevel, and the width and height of a group, table, SmartArt or connector, in
      all five bindings. A group takes its members and a table its rows along
      (`ooxml-core/pptx/editor/render/element-size`), also when the size of one of them is typed. No
      relationship id or media path is copied: a picture given to several shapes is saved as one
      part with a relationship for each (`element-size-picture-fill-roundtrip.test.ts`,
      `format-mixed-fields.test.ts`, `element-geometry-fields.test.ts`, vanilla
      `editor-edit-ops.test.ts`). Limits: a picture at a web address or not yet loaded has no Apply
      to all, crop and picture effects do not travel, an SVG travels as its raster, and a glued
      connector, ink, zoom or 3-D model takes no size.

- [x] **P2** Mixed state in the Format pane and on the Home tab: highlight, outline width, text
      size, underline style, gradient stops, 3-D depth and bevels show that the selection disagrees,
      and an edit changes only that value on each element, in all five bindings. The Home tab font
      and size boxes are empty and its toggles half pressed when the selection, the selected words
      or table cells differ, and a click on such a toggle switches it on for all
      (`mixed-control.test.ts`, `format-mixed-fields.test.ts`, each binding's tests). Limits: the
      primary element decides the direction of a keyboard toggle such as Ctrl+B; Home tab outline
      width and Drawing fill and outline format the primary only and show no mixed state; a shape
      without the edited gradient stop is left unchanged; an element without the value keeps the
      control mixed.

- [x] **P2** Home tab lists and Change Case on a selection: Bullets, Numbering, their library
      galleries and Change Case change every unlocked selected element in one write and one undo
      step, in all five bindings (`render/inspector/text-command-fan-out.ts`, with its tests).
      Limits: with a table as the primary element a list command does nothing for the others,
      connectors get no lists, other gallery picks format the primary only, and a command given
      while typing stays on the typed text.

- [x] **P1** Deleting a slide and saving now removes orphaned notes, charts (with their owned
      styles, colour styles, user shapes, embedded workbooks and media) and dangling slide-jump
      hyperlinks on surviving slides (`prune-deleted-slides.ts`, `save-picture-media.ts`), while
      leaving the live handler archive intact for undo. Evidence:
      `src/core/pptx/core/core/runtime/save-picture-media.test.ts`.

- [x] **P2** Non-shared PowerPoint saves prune orphaned closed-caption track parts (`ppt/media/`
      and `ppt/captions/`, `mediaCaptions`/`captions`/`subtitles` relationships) and their content
      type overrides when a video or slide is deleted, while keeping shared caption tracks and
      leaving the live archive intact for undo (`save-picture-media.ts`). Evidence:
      `src/core/pptx/core/core/runtime/save-picture-media.test.ts`.

- [x] **P3** Pasting or inserting an SVG in PowerPoint (including via the Paste button) rasterizes
      a PNG fallback onto an offscreen canvas (capped at 1600 px) for `asvg:svgBlip` so readers
      without SVG support render the picture instead of a transparent 1x1 placeholder
      (`src/ui/src/pptx/render/image-file-insertion.ts`). Evidence:
      `src/ui/src/pptx/render/image-file-insertion.test.ts`.

- [x] **P3** Shared-session owner write-back in PowerPoint includes speaker notes still being typed
      in the notes field without leaking across viewers (`src/ui/src/pptx/render/notes/pending-notes.ts`,
      `src/ui/src/pptx/render/collaboration-sync.ts`,
      `src/ui/src/pptx/render/collaboration-slide-publisher.ts`). Evidence:
      `src/ui/src/pptx/render/notes/notes-field-session.test.ts`.

- [x] **P3** PowerPoint animation playback honours `accumulate="always"` on repeated behaviours
      (`animRot`, `animScale`, `animMotion`, `anim`) and resets each repeat when `none`
      (`src/ui/src/pptx/render/animation-behavior-timing.ts`,
      `src/ui/src/pptx/render/animation-behavior-accumulate.ts`). Evidence:
      `src/ui/src/pptx/render/animation-behavior-player.test.ts`.

- [x] **P3** PowerPoint saves an explicitly chosen solid background colour (`backgroundStyleRef.kind === 'solid'`)
      over a slide whose background is an unseen linked picture even when it matches the layout's
      colour (`src/core/pptx/core/types/background-style.ts`,
      `src/core/pptx/core/core/builders/PptxSlideBackgroundBuilder.ts`). Evidence:
      `src/core/pptx/core/core/builders/PptxSlideBackgroundBuilder.test.ts`.

- [x] **P3** PowerPoint's Slide Show options group is catalogued as `slideShow.options` across all
      five bindings so hiding every group of the Slide Show tab hides the tab
      (`src/ui/src/pptx/render/customization/ribbon-control-catalog-tail.ts`,
      `src/ui/src/pptx/render/customization/ribbon-control-visibility.ts`). Evidence:
      `src/ui/src/pptx/render/customization/ribbon-control-visibility.test.ts`.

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

- [x] **P1** Ink: Lasso, pen presets, Ink to Shape, Ink to Math, Ruler and Ink Replay
      (2026-11-27).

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

- [x] **P3** A save or recovery snapshot taken while the notes field has the focus includes what was
      just typed, a word still being composed too. The file an owner writes back in a shared session
      has it only once the field reports it. Evidence:
      `src/ui/src/pptx/render/notes/notes-field-session.test.ts`.

- [x] **P2** In a shared session in React, Vue, Angular and plain JavaScript, an added slide or a
      changed layout shows the layout's pictures and shapes, taken from each page's own copy of the
      presentation. Evidence: `src/ui/src/pptx/render/room-layout-artwork.test.ts`,
      `viewers/pptx/packages/react/src/viewer/hooks/collaboration/useRoomLayoutArtwork.test.tsx`,
      `viewers/pptx/packages/vue/src/viewer/composables/useCollaborationWiring.test.ts`.

- [x] **P2** Somebody who joins a shared deck without the file, or with an older copy, gets the
      layouts of its slides with their master, theme and pictures: the slides show the artwork of
      their own layout and are saved on it, however often, without a second copy. A layout that
      cannot be sent, or is too large, is named in a notice, and nobody's save changes the layout a
      slide has for others, except an owner's in a session started by an earlier release (see the
      open list). People who have the file download nothing. Svelte now also reads the artwork of a layout that a co-author gave
      a slide. Evidence: `src/core/pptx/editor/render/collaboration-layouts.test.ts`,
      `src/core/pptx/editor/render/collaboration-layouts-owners.test.ts`,
      `src/core/pptx/editor/render/collaboration-layouts-limits.test.ts`,
      `src/core/pptx/core/carried/place-layout.test.ts`,
      `viewers/pptx/packages/svelte/src/viewer/editor/editor-room-slides.svelte.test.ts`, the
      collaboration media test of each binding and the tests of the entry above.

- [x] **P2** Deleting a slide master in a file that was saved before takes it out of the
      presentation's list and content types too; the list named a master that was not there. A
      layout or master that a slide uses is not deleted when only the package knows of it. Evidence:
      `src/core/pptx/core/builders/sdk/master-layout-crud.test.ts`.

- [x] **P2** Where a selection disagrees, a Format pane checkbox shows a dash, a slider hides its
      thumb, a colour box is crossed out, and the Home tab's Font and size boxes are empty. Some
      boxes a binding draws by itself still show the primary's value. Evidence:
      `src/ui/src/pptx/render/inspector/mixed-control.test.ts`,
      `src/ui/src/pptx/render/live-font-state.test.ts`, `src/ui/src/form/checkbox.test.ts`,
      `e2e/pptx/inspector-text-effects.spec.ts`.

- [x] **P2** The headless slide SVG and PDF exports turn a text body inside its shape (`a:bodyPr`
      `rot`, `textBodyRotation`) and keep `upright` text level, by the angle the slides use
      (`text-body-rotation.ts`), flipped shapes and WordArt included. The words of a PDF stay
      selectable. Not measured against PowerPoint: the point a mirrored or off-centre text rectangle
      turns about is the one the slides use. Evidence:
      `src/core/pptx/converter/svg-turned-text.test.ts`.

- [x] **P2** The colours of a model that a host passes in reach SVG attributes only as a colour, a
      theme token or a paint of the same drawing (`svgPaint`), in all five bindings: connectors, ink,
      charts, SmartArt and the diagonal borders of a table fall back to their default colour, and the
      shared DOM helpers leave any other paint out (`render/svg-paint.test.ts`,
      `color/css-paint.test.ts`).

- [x] **P1** Equations are drawn in the headless PDF as text and lines that can be searched and
      copied, in the supplied fonts or the standard Times and Symbol fonts
      (`pdf-export/equations.ts`); before, it wrote `[Equation]`. Text highlights are painted there
      too (`pdf-export/equations.test.ts`). The look was not compared with a PDF from PowerPoint.

- [x] **P1** Ungrouping a turned or flipped group leaves its shapes where they are seen: each takes
      the turn and the flips of the group (`core/utils/group-ops.ts`); before, they fell back to
      their places in the group's unturned box. Used by the editor in all five bindings and by the
      `ungroup_elements` tool (`editor/render/group-ops.test.ts`). The pictures before and after
      are the same here; the numbers were not compared with those PowerPoint writes.

- [x] **P2** The headless PowerPoint object model merges and splits table cells: `Table.mergeCells`,
      `Table.getMergedAreas`, `TableCell.split` and `TableCell.resize`, and `mergeCells` and
      `splitCell` of the `manage_table_structure` tool. Merging keeps the text of every cell, and
      splitting adds the grid lines the other cells of the table then span
      (`editor/render/table-split.test.ts`, `automation/__tests__/object-model-tables.test.ts`,
      `automation/__tests__/tools/table-tools.test.ts`). The size and the look of the new cells
      were not compared with PowerPoint.

- [x] **P2** The headless PowerPoint object model has groups: `ShapeCollection.addGroup`,
      `Shape.group` with its `shapes` and `ungroup`, `Shape.parentGroup` and `Shape.level`; shapes
      in a group are read and changed like any other (`automation/__tests__/object-model-groups.test.ts`).
      The `group_elements` tool refuses placeholders, tables and locked shapes, as PowerPoint does
      (`automation/__tests__/tools/element-tools.test.ts`). Grouping and ungrouping, in the editor
      too, no longer move a shape by a part of a pixel, and what a scaled group held keeps its
      size and place in the saved file (`editor/render/group-ops.test.ts`). The box of a group
      whose member was deleted is fitted again only when another member changes; it was not
      compared with PowerPoint.

- [x] **P1** A link or action given to a shape of a deck PowerPoint made is written before the
      extensions of the shape, where the schema wants it; before, it came after them and the file
      was not valid. A link given to a group, or changed or removed there, is saved, also for a
      group in a group; before, it was dropped without a word
      (`__tests__/integration/shape-link-roundtrip.test.ts`). The files were not opened in
      PowerPoint.

- [x] **P2** The headless PowerPoint object model has hyperlinks: `Slide.hyperlinks` with `add`,
      `TextRange.hyperlinks`, `setHyperlink` of shapes and text ranges, and `Hyperlink` with
      `address`, `screenTip`, `type`, `delete` and the linked shape or text. Addresses are checked
      and bounded (`automation/__tests__/object-model-links.test.ts`). The `manage_hyperlinks` tool
      also links words, lists their links, bounds its inputs, refuses an address that leads
      nowhere, and no longer writes a web link as one to another presentation
      (`automation/__tests__/tools/hyperlink-tools.test.ts`). How PowerPoint counts links that
      touch or go over a line break was not measured.

- [x] **P1** Refreshing a tab while a long PowerPoint deck opens brings back the chosen file.
      With local session restore and AutoRecover enabled, the original and the latest early edits
      share one record. Reload fills the remaining slides from the original. If parsing fails
      again, the edited slides stay open with the same incomplete-copy notice and Save stays
      blocked. This also recovers changes made after the failure. The five viewers share
      `loader/progressive-recovery.ts`. Duplicate and Paste retain their own copies and any later
      edits, including when the original slide was deleted. Evidence includes a real 40-slide
      package saved and read back in `progressive-session-recovery.test.ts`, invalid mappings in
      `progressive-edits.test.ts`, tab isolation and quota failures in `session-restore.test.ts`,
      Undo and opt-out in `progressive-session-contract.mjs`, and the 180-slide refresh and
      damaged-file cases in `e2e/pptx/progressive-editing.spec.ts` across all five bindings.
      Desktop PowerPoint 16 opened and resaved each viewer's recovered 180-slide file,
      its 181-slide version with a duplicate, and the 179-slide incomplete copy. The text of
      every shape survived both saves.

- [x] **P2** While a deck still loads, a refused edit leaves no undo step and keeps Redo in Vue,
      Angular and plain JavaScript too: an insert or a paste on a slide that has not parsed, and in
      plain JavaScript a change of its background, transition, comments or notes
      (`commit-slides.ts`, `commit-slide-patch.ts`; nothing is selected that is not there). A slide
      show that waits in front of such a slide goes on by itself once it has arrived when it was to
      advance automatically, in all five bindings; a press on Next that had to wait does nothing
      later, and a paused or hidden show waits on (`showSlideArrival`, `ShowAutoAdvanceTimer`).
      Tests: `show-auto-advance.test.ts`, `presentation-show-step.test.ts`,
      `PptxViewer.progressive-open.test.ts`, `load-content-progressive.test.ts`,
      `useEditorOperations.test.ts` and the advance tests of each binding.

- [x] The Paragraph section of a table in the Format pane has indents, space before and after, and
      line spacing (a multiple or exact points) in all five bindings. They change every paragraph of
      the selected cells, titled "Selected cells", or of every cell when none is selected; a box is
      empty where those cells disagree, and the change reaches the text boxes and tables selected
      with the table in one undo step. They are saved in each paragraph's `a:pPr`, also for a table
      made in the editor, and held to the limits of the schema
      (`table-cells-paragraph-layout.test.ts`, `table-text-fields.test.ts`,
      `table-cell-paragraphs.test.ts`, each binding's Format pane test). Not measured against Office:
      what PowerPoint's own pane shows for a cell that inherits its spacing (ours shows 0).

- [x] Slide Master edits are undo steps in all five bindings, one step per drag, and an undone edit
      that was saved is written back, with the background's theme reference (`master-history.ts`,
      `master-part-background-cache.ts`). Inserting, duplicating, renaming and deleting a master or
      layout are undo steps too: Undo brings back the earlier package, masters and layout list, and
      Redo the new ones (`master-package-history.ts`; `master-package-history.test.ts` saves and
      reopens after all eight commands, and each binding's master command test undoes a delete).
      Undo and Redo in a shared session stay open in the checklist.

- [x] Somebody who joins a browser-to-browser session without the file can save the presentation
      while a picture of it has not reached them: the rest is kept, the saved file holds a blank
      picture in its place, and a notice names each such picture and its slide in all five bindings.
      A save after the picture arrives writes it. The write-back over the shared file still stops
      with "missing local image part", so it never replaces a picture with a blank, and so does a
      missing part outside a shared session (`missing-pictures.ts`, `missing-pictures.test.ts`,
      `compatibility-warning-toasts.test.ts`).

### Ribbon

- [x] **P1** Insert > Object shows the pictures on an embedded presentation's first visible slide,
      including repeated PNGs, WMF and EMF pictures and an embedded workbook's EMF preview. If all
      slides are hidden it uses the first. The preview reads each local picture once and leaves
      external pictures offline. `src/core/office-object/slide-picture.test.ts` covers the seven
      picture occurrences in four decks, missing or broken images, slide selection and limits.
      `e2e/pptx/embedded-object.spec.ts` checks the picture saved with the inserted presentation.
      The same insertion passed in all five browser demos. PowerPoint 16.0 build 20625 exported
      the slide from the saved file with 10,029 orange pixels in each of the two picture regions
      at 2560 by 1440. Both counts stayed the same after Save a Copy and reopen.
- [x] **P1** Insert > Object in Word, Excel and PowerPoint: Create New (worksheet, presentation,
      document, Visio drawing), Create from File and Display as icon. An object shows its first
      range, page or slide, opens in the editor the host supplies (the Office app has all four, up
      to three deep), and each save replaces file and picture as one undo step; without an editor
      the page says so and offers a copy. Objects that Excel saved open too. Word and PowerPoint
      share an object with its file. Evidence: `src/core/office-object`, `src/ui/src/office-object`,
      `e2e/{docx,xlsx,pptx}/embedded-object.spec.ts`, `e2e/a11y/office-embedded-object.spec.ts`,
      `xlsx/**/local-object.test.ts`; 22 saved files opened in desktop Office with the right content
      (2026-12-27).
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

- [x] **P1** Insert > 3D Models also takes OBJ (with its MTL and PNG or JPEG pictures picked
      together), STL (text and binary), PLY (text and binary in both byte orders, with colours) and
      3MF (components, build items, units, base materials, colour groups and textures), and embeds
      each as a self-contained GLB 2.0. The scene is scaled so the default camera frames the model.
      `drawingml/model-import/*.test.ts`; the GLB loads in three's `GLTFLoader`
      (`src/ui/src/pptx/render/model3d-import.test.ts`). Written from the public format
      descriptions, not compared with Office; what is left out is in the open list (2026-12-23).

- [x] **P1** Insert Microsoft Forms response links in PowerPoint and Excel, and open the response
      form on demand during a PowerPoint slide show.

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

- [x] **P1** Video Format, Audio Format, Playback and SmartArt Format tabs (2026-11-27).

- [x] **P2** Shape Format > Size edits Height and Width in slide pixels for a selected shape or
      text box and preserves authored resize and aspect locks. The shared controls serve all five
      bindings; `e2e/pptx/ribbon-contextual-migration.spec.ts` saves and reopens the resized shape.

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

- [x] **P3** After a click into the Format pane ends a text edit, its paragraph fields still show
      and change the paragraphs that were being edited until the next click on the slide. Character
      fields change the whole box. Evidence: `src/ui/src/pptx/render/held-paragraphs.test.ts`,
      `e2e/pptx/inline-edit-formatting.spec.ts`.

- [x] **P3** The rich speaker notes editors draw equations as maths and take one copied from other
      notes; a web page formula that is also drawn is pasted once. Evidence: `src/ui/src/pptx/render/notes/notes-roundtrip.test.ts`.

- [x] **P3** A PowerPoint element pasted from another file brings its pictures, charts with their
      workbook, diagrams, objects, clips, models and cell pictures in all five bindings, with a
      notice naming what was left out. Links to the other file's slides, its theme and custom table
      styles stay behind. Evidence: `src/core/pptx/core/carried/pasted-elements.test.ts`,
      `src/core/pptx/editor/render/collaboration-pasted-elements.test.ts`.

- [x] **P3** An object and its duplicate save as two objects with their own ids, and an object whose
      edit was undone after a save starts from its own markup again (layout and master shapes, other
      than tables, excepted). Evidence:
      `src/core/pptx/__tests__/integration/duplicate-element-save.test.ts`,
      `src/core/pptx/__tests__/integration/table-undo-after-save.test.ts`.

- [x] **P3** Draw Table makes a new table of one cell from a rectangle drawn beside the tables, or
      from Insert > Table > Draw Table. PowerPoint's style for it is not measured. Evidence:
      `src/ui/src/pptx/dom/table-draw-tool.test.ts`, `e2e/pptx/table-layout-tab.spec.ts`.

- [x] **P3** Table Design > Shading has Picture (PNG, JPEG, GIF and BMP, 24 MB of cell data in all)
      and Table Background (colours only). Evidence:
      `src/core/pptx/__tests__/integration/table-cell-shading-edit.test.ts`,
      `src/ui/src/pptx/render/ribbon-galleries/table-shading-gallery.test.ts`,
      `e2e/pptx/table-layout-tab.spec.ts`.

- [x] **P2** Convert to SmartArt offers 121 of the 176 built-in layouts (16 more than before), and
      the tiles of the SmartArt galleries are small drawings of each layout itself. Evidence:
      `src/core/pptx/core/utils/smartart-builtin-layouts/text-layout-drawing.test.ts`,
      `src/core/pptx/core/utils/smartart-builtin-layouts/fitted-layouts-drawing.test.ts`,
      `src/ui/src/pptx/render/ribbon-galleries/smartart-live-tiles.test.ts`,
      `src/ui/src/ribbon/live-tiles.test.ts`.

- [x] **P2** SmartArt text boxes that Office leaves unfilled, such as Upward Arrow's, are drawn by
      their style label in the diagram's or theme's colours, for the layouts the engine draws.
      Evidence: `src/core/diagram/engine/label-paint.test.ts`.

- [x] **P3** A colour or gradient chosen for a slide whose background is a linked picture (or one
      whose file is missing) is saved in place of the picture, alone and in a shared session, and
      undo brings the link back in the next file. Evidence:
      `src/core/pptx/__tests__/integration/background-own-markup.test.ts`.

- [x] **P2** Numbers that arrive from a shared PowerPoint room have ranges
      (`core/utils/number-ranges.ts`): none is larger than a file can state it, and list starts, font
      sizes, boxes and turns are held to the schema's own range. A refused number is left out of the
      slide, reported on it, and stays in the room; the values of a chart are any number. Every
      sample deck passes unchanged (`editor/render/collaboration-remote-values.test.ts`,
      `core/utils/number-ranges.test.ts`, security corpus). A list number writes at most 5,000
      letters, whichever file or room it came from.

- [x] **P3** Duplicate copies every selected object in one undo step in all five bindings, and a
      connector copied together with its shapes joins the copies, a member of a copied group
      included; an end on a shape that was not copied stays on the original
      (`render/duplicate-selection.ts` over `renewCopiedElementIds` in `copied-element-ids.ts`;
      `duplicate-selection.test.ts` with a save and reopen, and a test per binding). A paste of
      several objects in Angular, whose clipboard holds them, keeps its connectors in the same way.

- [x] **P3** Table Design > Shading > Table Background offers the lighter and darker steps of the
      theme colours, and a pick is saved in `a:tblPr` as the theme colour with its step
      (`a:lumMod`, `a:lumOff`), so it follows a theme change
      (`ribbon-galleries/table-background.ts`, `table-shading-gallery.test.ts`,
      `table-tblpr-save.test.ts`). The fills and borders of a table style with such a step are now
      read, drawn, exported and saved with it as well; they were read as the base colour
      (`table-style-fill-parse.test.ts`, `table-style-line-ref.test.ts`, `table-style-fill.test.ts`).
      Eyedropper, in Shading and in Pen Color, is there in every browser: without the EyeDropper
      API the next press samples the slide and does nothing else, and Escape cancels
      (`src/ui/src/ribbon/pointer-eyedropper.ts`, `pointer-eyedropper.test.ts`,
      `gallery-footer-input.test.ts`). That way it reads the page, not the screen: the pixel of a
      picture whose data the page may read, else the plain colour of an object, so not one point
      of its gradient.

- [x] **P3** An equation in the speaker notes is drawn as maths wherever the notes are only read, in
      the style of its run: in the presenter's notes (split screen and phone, all five bindings:
      `notesSegmentsToSpans` in `render/presenter-view.ts`, with a presenter test per binding), in
      the pages of the notes pane's Print, Print > Notes Pages and the notes under an outline
      (`render/notes/notes-equation.ts`, `notes-equation.test.ts`), and in a PDF of the notes pages,
      where a tall equation moves the lines around it apart (`pdf-export/notes-equations.ts`,
      `notes-equations.test.ts`). One that converts to nothing keeps saying `[Equation]`, as do
      notes a host changed as plain text. The size and line pitch of an equation on a PowerPoint
      notes page are not measured.

- [x] **P3** An equation in the speaker notes can be changed in the rich notes field of all five
      bindings and on the Notes Page: a double click, or F2 beside it, opens the equation dialog of
      the viewer, whose answer replaces it as one undo step; Alt+= adds one at the caret, in the
      same paragraph, also beside another equation (`render/notes/notes-equation-edit.ts`,
      `notes-place.ts`). Notes changed by someone else meanwhile still get the answer, and Escape
      closes the dialog before the Notes Page and gives the caret back. The plain field shows
      `[Equation]` with a line that says what it stands for. It goes as a whole when a character of
      it is deleted, and comes back with undo, redo, cut and paste in that field, also after letters
      were typed in several places (played in Chromium, Firefox and WebKit); text typed or
      composed beside or into it goes after it, and the same words typed are text
      (`editor/render/plain-notes-edit.ts`, `render/notes/plain-notes-field.ts`). A host that hides
      the equation dialog gets neither the dialog nor the line that names its keys. The equation
      dialog also keeps the text beside an equation of a slide now. Evidence:
      `notes-equation-edit.test.ts`, `notes-place.test.ts`, `plain-notes-field.test.ts`,
      `notes-segments.test.ts`, `notes-formatting-roundtrip.test.ts`, `match-equations.test.ts`, a
      test of the dialog in each binding and `e2e/pptx/notes-equations.spec.ts`.

- [x] **P2** Equations that are new or changed in PowerPoint open in PowerPoint 16. They are written
      from a copy with the names, the order and the prefix Office Math has (`m:val`; before, a matrix
      made PowerPoint refuse the file, and sums and brackets were wrong), by the writer Word uses
      (`src/core/math/omml-to-xml.ts`, `omml-file-tree.ts`). Runs, bars and brackets have the size and
      colour of the equation they replace or of the text they are in (`math/drawing-format.ts`). One
      whose dialog was answered without a change stays as the file has it. The picture of a changed
      equation that a file keeps for older readers goes, and notes that PowerPoint saved with an
      equation, which has them in an `mc:AlternateContent`, are read and written. Evidence:
      `omml-to-xml.test.ts`, `drawing-format.test.ts`, `new-equation-markup.test.ts`,
      `edited-equation-fallback.test.ts`, `notes-equation-edit.test.ts`; and a deck with 79 equations
      from LaTeX and MathML on slides, more in a text box, table cells and the notes, and changed
      equations of two files (one saved by PowerPoint), opened in PowerPoint 16 without a repair,
      each as a maths zone, and looked at in its exported pictures: matrices, cases, sums and
      products with limits, brackets, binomials, accents, braces, strikes, phantoms, roots, scripts
      and aligned lines.

- [x] **P2** One person in a shared PowerPoint room can no longer stop the owner's write-back with a
      wrong description of a layout the owner's file has at that path, nor bring a layout, master or
      theme without the structure PowerPoint asks for into the file of another person
      (`collaboration-layouts-save.ts`, `core/carried/layout-structure.ts`): the save goes on, with a
      notice. Evidence: `collaboration-layouts-writeback.test.ts`, `layout-structure.test.ts` (with
      every layout, master and theme of the test decks), `place-layout.test.ts` and the security
      corpus (`cases/pptx-collaboration.ts`).

- [x] **P3** MathML on the clipboard is pasted as an equation in PowerPoint: in a text box being
      edited, on the slide and in the notes, from `text/html`, `application/mathml+xml` or a text
      that is one `<math>` element, with or without a namespace prefix. It keeps its place in the text, and comes once although web
      pages have its drawing and its TeX source beside it; over the limits (depth, signs, text,
      cells of its tables) it is pasted as text. Ctrl+Shift+V stays text. Evidence:
      `src/core/math/mathml-to-omml.test.ts`, `src/core/drawingml/html-text-paste.test.ts`,
      `src/ui/src/files/clipboard-math.test.ts`, `src/ui/src/pptx/render/mathml-paste.test.ts`
      (with a save and reload), and hostile input in the security corpus (`cases/math.ts`).

- [x] **P3** In a shared PowerPoint session, saving a changed shape that the file keeps in
      `mc:AlternateContent` preserves the envelope with its `mc:Fallback` branch across single and
      repeated saves (`src/core/pptx/core/core/runtime/alternate-content-identity.ts`,
      `PptxHandlerRuntimeSaveSlideWriter.ts`). Evidence:
      `src/core/pptx/__tests__/integration/collaboration-alternate-content-save.test.ts`.

- [x] **P2** In a shared PowerPoint room, deleting an element or slide prunes its unreferenced
      entries from `pptx:assets` in the same transaction so they no longer remain as text or count
      against the room's file budget (`src/core/pptx/editor/render/collaboration-assets.ts`,
      `collaboration-sync.ts`, `collaboration-reconcile.ts`). Evidence:
      `src/core/pptx/editor/render/collaboration-media.test.ts`.

- [x] **P3** Layout and master shapes (not just tables) receive their own markup copy before
      mutation during save, so undone edits and copies do not mutate shared `rawXml`
      (`src/core/pptx/core/core/runtime/element-save-source.ts`,
      `PptxHandlerRuntimeSaveMasterElements.ts`, `PptxHandlerRuntimeSaveElementWriter.ts`,
      `PptxHandlerRuntimeSaveShapeXml.ts`, `PptxHandlerRuntimeSaveXmlHelpers.ts`,
      `PptxHandlerRuntimeSavePipeline.ts`). Evidence:
      `src/core/pptx/__tests__/integration/template-shape-undo-save.test.ts`.

- [x] **P3** PowerPoint animation common behaviour attributes (`additive`, `accumulate`, `xfrmType`,
      `override`, `calcMode`): parsed and honoured in playback (`native-animation-behaviors.ts`,
      `animation-behavior-accumulate.ts`, `animation-behavior-player.ts`,
      `animation-behavior-keyframes.ts`) and editable in the Animations pane across all five
      bindings (React, Vue, Svelte, Angular, Vanilla) and all locales
      (`src/ui/src/pptx/render/animation-behavior-attributes.ts`,
      `controller/animation-pane-controller.ts`, `web-components/animation-effect-rows.ts`).
      Evidence: `native-animation-behaviors.test.ts`, `animation-behavior-player.test.ts`,
      `animation-pane-controller.test.ts`, `ribbon-animations.test.ts`, and all five binding
      `AnimationPanel` test suites.

- [x] **P2** Pasting a slide with speaker notes into another PowerPoint deck that has a notes master
      gives the pasted notes that deck's single `notesMaster1.xml` (`import-slide-package.ts`).
      Confirmed against native PowerPoint 16.0.20625 via `Slides.InsertFromFile` (2026-12-26).
      Evidence: `import-slide-package.test.ts`.

- [x] **P1** Picture Format takes EMF, WMF and TIFF pictures (2026-12-29). Change Picture keeps
      the chosen file in the package, as PowerPoint 16 does when it inserts one (COM: the saved
      deck holds the `.tiff`, `.emf` and `.wmf` parts), and shows a drawing of it
      (`imageSourceData`, `picture-own-format.ts`). Reset Picture & Size uses an EMF's frame, a
      placeable WMF's box and a TIFF's resolution (`drawingml/picture-natural-size.ts`). Compress
      and Remove Background work on a TIFF; Remove Background stays off for EMF, WMF and SVG, and
      Compress for SVG, as `CommandBars.GetEnabledMso` reports for PowerPoint 16. In all five
      bindings (`e2e/pptx/picture-format-commands.spec.ts`).

- [x] **P2** SmartArt Format's Change Shape, Larger, Smaller, Width and Height work on a diagram
      that has no drawing shapes yet (inserted or converted here): the layout engine lays out the
      shapes a save would write, and the edit is saved with them, in all five bindings
      (`smartart-editable-drawing.ts`, `smartart-editable-drawing.test.ts`,
      `contextual-ribbon.test.ts`).
- [x] **P2** Pictures are sized by the resolution their file states (PNG `pHYs`, BMP, JPEG JFIF,
      Exif and Photoshop) in Insert Picture, Change Picture, Reset Picture & Size and tiled fills
      (editor, SVG, PDF), and Change Picture keeps the frame the way PowerPoint does. Evidence:
      PowerPoint 16 over COM (AddPicture, ScaleWidth and ScaleHeight, slide exports, Change Picture
      from the clipboard); the measured rules head `src/core/drawingml/picture-density.ts`, with
      `picture-density.test.ts`, `picture-edits.test.ts` and
      `e2e/pptx/picture-resolution.spec.ts` in all five bindings.
- [x] **P3** A see-through table cell fill from a file (solid, pattern, gradient or picture) is
      drawn over the table background in place of the style's band fill, in the editor, SVG and
      PDF, and a saved pattern or copied picture keeps its transparency. Evidence: PowerPoint 16
      slide export of `e2e/pptx/fixtures/see-through-table-fills.pptx` (saved by PowerPoint),
      whose colours `e2e/pptx/table-see-through-fills.spec.ts` checks in all five bindings;
      `svg-table-see-through.test.ts` and `table-cell-layers.test.ts`.

## Visio

### File format and model

- [x] **P3** A drawing whose picture part is larger than 16 MiB opens, as in Visio: the package
      takes parts up to 64 MiB (`maxEntryBytes`), the size of an uncompressed bitmap at the raster
      limit of 16 million pixels. The 2,400 by 2,400 pixel bitmap of 17 MB that was refused before
      opens and is drawn at its size. Evidence: `src/core/visio/large-picture.test.ts`.

- [x] **P1** Current peers keep both imported tables when they choose the same numbers offline
      or before a remote edit reaches the drawing. A shape linked during a refresh follows its
      unique key if the rows move. An ambiguous or missing match leaves the values unlinked.
      The viewer identifies the affected shapes once per conflict (`viewer-share.test.ts`).
      Both client orders, another refresh, a new reader and import undo are covered in
      `collab/recordsets.test.ts` and `collab/recordset-history.test.ts`
      ([shared data checks](../visio/parity.md#shared-data-links)). Visio 16 retained both
      tables and their links or the reordered row link after saving and reopening all eight drawings.

- [x] **P1** Two people can link different shapes to an existing recordset while disconnected
      or waiting for a drawing to update. Both links survive a refresh and a new peer joining.
      Each person can undo their own links, and the links follow renumbered pages and shapes.
      Checked both assignments and two serial controls in Visio 16 after a save and reopen
      (`collab/data-links.test.ts`, [native checks](../visio/parity.md#shared-data-links)).

- [x] **P3** Pages in newly shared drawings keep the right master when a join changes the
      part names. A new peer gets an empty view without receiving another person's window
      settings or thumbnail. Saved versions keep their original master targets during merge
      and undo (`collab/live-history.test.ts`). Visio 16 opened, saved and reopened a native
      drawing and a copy with a gap in the names, keeping both ends of the connector glued
      (`collab/join.test.ts`, [native checks](../visio/parity.md#master-parts-in-shared-drawings)).

- [x] **P2** Pictures and filled shapes share the front and back colours of every Visio light.
      Raised pictures keep their colours on the bevel, a transparent corner shows the frame,
      and wire frames show their edges even without a bevel. Full contrast splits the channel
      levels at the brightness threshold. Checked against three Visio 16 PNG exports
      (`picture-light-native.md`, `picture-cells.test.ts`, `relief/solid-parts.test.ts`,
      `render-picture-tone.test.ts`, `e2e/visio/picture-light-native.spec.ts`).

- [x] **P2** A shadow turns with the shape and falls behind its bevel and depth. A deep picture
      shows its reversed image on the back, with both walls visible when the frame has no fill.
      Checked on 40 shapes against Visio 16 at 144 dpi (`solid-shadow-native.md`,
      `e2e/visio/solid-shadow-native.spec.ts`, `ui/effect-boxes.test.ts`, `relief/solid-parts.test.ts`).

- [x] **P2** A custom line, fill or line end can get its pattern from a shape or a page cell on another
      page. The lookup follows the page named in each formula, including forward references. A partial
      read falls back to a whole read on merge when pages share patterns. Measured for straight and
      curved lines against the Visio 16 PNG export (`pattern-pages-native.md`, `pattern-pages-native.test.ts`).

- [x] **P2** A member of a group turned in 3-D can keep its text flat. The label and its pointer
      target keep their places and the group's shadow still turns. Pictures turn even with flat
      captions, and angles past 180 degrees on all three axes keep their direction. Checked against
      Visio 16 (`scene-rotation-native.md`, `e2e/visio/scene-rotation-native.spec.ts`,
      `scene-3d.test.ts`, `turned-text-shadow-native.test.ts`).

- [x] **P2** Custom lines follow the default pattern in `THEMEVAL`. A saved cell error or a failed
      condition or name in `IFERROR` can select a pattern from another page. Checked on a line with
      two bends and on two joined arcs against the Visio 16 PNG export (`pattern-fallbacks-native.md`,
      `pattern-pages-native.test.ts`). Nested error tests and Boolean results in names match the
      line colours recorded in `custom-pattern-formulas-native.json`.

- [x] **P2** The line, fill or text style of a Visio instance goes before the cells of its master, as in
      Visio 16, for all 244 cells a style can hold (`style-inheritance.ts`,
      `instance-style-native.test.ts`), the `DisplayMode` of a group included. Formatting, locks, line
      gradients and Add to Stencil follow the same order (`edit-instance-style.test.ts`).

- [x] **P1** Beveled shapes keep their fill, and groups turned in 3-D are drawn as one scene. The face
      of a bevel no longer goes black in Chromium, the 12 profiles and the light's direction
      follow Visio 16, members of a turned group share the group's camera, and depth and
      `DistanceFromGround` decide which solid is in front (`bevel-lighting.ts`, `scene-3d.ts`,
      `drawingml/bevel-shading.ts`). Checked against Visio's PNG export
      (`__fixtures__/bevel-scene-native.*`, `bevel-scene-native.test.ts`, `scene-3d.test.ts`,
      `e2e/visio/bevel-face.spec.ts`). Limits: see "Bevel and 3-D rotation are approximations" in the
      checklist.

- [x] **P2** Visio text lines. Line height, baselines, space between paragraphs, vertical alignment,
      the indents of paragraphs without a bullet, tabs, line breaks (Japanese, Chinese and Thai rules
      included) and the edges of right-to-left lines follow Visio 16, on the canvas, in SVG and PDF,
      and where a shape takes its size from its text. In 18 recorded texts every line has Visio's words and is within
      0.1 pt of its place. Evidence: `text-lines-native.test.ts` with `text-lines-native.vsdx`, recorded by
      `record-visio-text-lines.ps1`; `text-lines.test.ts`, `text-block.test.ts`; `paragraph-layout.test.ts` in `ooxml-ui`.

- [x] **P2** Lines that mix fonts, and superscript and subscript, by the numbers of each font. A line with
      several fonts (bold and italic faces, spaces, the paragraph mark, and the font each Chinese,
      Japanese or Korean letter is drawn in included) is as high as Visio 16 makes it, up to 18% more than
      before, and raised and lowered letters have the size and offsets of their font: up to 6 pt off
      before at 30 pt, within 0.1 pt now. An underline below raised letters and the letters beside them is
      one straight line, within 0.3 pt at 30 pt; what differs is in the checklist. `TEXTWIDTH` and `TEXTHEIGHT` follow. The numbers of 62 common fonts of
      Windows and Office are loaded with the first drawing that needs them. Evidence:
      `visio/text-fonts-native.test.ts` and `e2e/visio/text-fonts.spec.ts` (canvas) against 40 texts in
      `__fixtures__/text-fonts-native.*`, recorded by `record-visio-text-lines.ps1` on 2026-12-27;
      `viewer-inline-text.test.ts` in `ooxml-ui` for the in-place editor, which has one height for all
      lines. The baselines in the SVG and PDF exports of 35 of the texts were compared by hand (within 0.1 pt) and
      have no test of their own.

- [x] **P2** The font of a bullet counts in the height of its line. A line with a bullet is as high as Visio
      16 makes it, up to 11% more than before: a built-in bullet counts in its own font, and a Chinese,
      Japanese or Korean character that somebody typed as the bullet in the font that draws it. Evidence:
      `visio/bullet-line-height-native.test.ts` (18 texts) and `visio/bullet-own-character-native.test.ts` (12 texts) against
      drawings from Visio 16 of 2026-12-29. Symbols that the font of the text lacks are in the checklist.

- [x] **P2** Visio text in its place. Bullets and the text after them stand where Visio 16 puts them, with
      the bullet's own font, size and colour, and `DefaultTabStop` spaces the tabs; `Char.FontScale`
      condenses and expands letters, with the lines broken for it; letters stay readable in flipped shapes and
      groups, also where a group is flipped vertically; a group without `DisplayMode` draws its text and
      geometry in front of its members, and in a custom pattern a group draws only its members; text margins that
      nobody saved are 0; and a font that is not installed is drawn in Calibri. The glow of scaled letters is around them,
      the underline below raised letters is one line at any scale, and lines that mix scales and directions have
      Visio's order (only right-to-left letters run from the right, spaces, punctuation and digits from the left) and
      stay in their shape where they are justified. Limits: those of the text item in the checklist. Evidence, all recorded from Visio 16:
      `bullet-positions-native`, `character-scale-native`, `flipped-text-native`, `group-text-order-native`,
      `missing-font-native`, `missing-font-position-native`, `missing-margin-native` and
      `theme-shared-font-native` in `src/core/visio/__fixtures__/`, with the tests of the same names in
      `src/core/visio/` and `src/ui/src/visio/`; `scale-parts.test.ts`, `font-stack.test.ts` and
      "leaves out the geometry of a group" in `custom-patterns.test.ts`.
- [x] **P1** Visio pictures and object previews. An inserted SVG is stored as a PNG with the SVG
      kept beside it. Visio 16 opens the file without a repair and shows the PNG; this editor draws
      the SVG, also after a merge. Run-length, JPEG and PNG BMP files and the first image of a
      multi-image TIFF are accepted. WMF and richer EMF previews of embedded objects are drawn in
      the parser worker within limits per drawing. Evidence:
      `edit-picture-formats.test.ts`, `collab/merge-svg-pictures.test.ts`, `metafile-limits.test.ts`,
      the security corpus case in `visio-ole-objects.ts`, `picture-format-insertion.spec.ts`,
      `object-preview.spec.ts`.

- [x] **P1** Visio gradients over fill pattern 0, and shadows. A fill gradient that is on is painted
      whatever the fill pattern is, with saved stops or those of the theme; a line gradient still
      needs a line pattern. A shadow takes each themed cell (color, transparency, offset, blur)
      from the theme on its own, also through a style, a shadow of type 0 is placed by the page,
      and `ShapeShdwShow` decides about group members and the shadow of a whole group. A clear fill
      casts none, a translucent one or a fading gradient casts as much as it covers. SVG and PDF
      export follow. Evidence: `fills-shadows-native.test.ts` with `fills-shadows-native.json`,
      recorded from Visio 16 by `record-visio-fills-shadows.ps1`; `shadow.test.ts`;
      `render-shadow.test.ts`.

- [x] **P2** The area and the turning of Visio gradients, and hatch shadows. A gradient spans the
      outline of the sections Visio counts for it, not the size of the shape: other ones for saved,
      classic and line gradients, and other ones again for a line beside a fill gradient. A linear or
      radial gradient that does not turn with its shape stays upright on the page, also in turned,
      mirrored and nested groups and after an edit turns them. Only the lines of a hatch cast a
      shadow, in its color, on screen and in SVG and PDF. Equal gradients are written once, in a PDF
      too. Evidence: `gradient-area-native.test.ts` with `gradient-area-native.json` and
      `gradient-sections-native.json`, `shadow-hatch-native.test.ts`, `shared-gradients-native.test.ts`,
      all recorded from Visio 16; `pdf-svg-gradient.test.ts`; the security corpus cases in
      `shared-gradients.ts` (2026-12-28).

- [x] **P1** Visio groups with stencil lines and bent connectors. Lines computed from their two ends
      are grouped, and turned or flipped groups that hold right-angle or curved connectors, labels
      or stencil lines are ungrouped as Visio 16 does it. Evidence:
      `edit-group-lines-native.test.ts` with `group-lines-native.json`, recorded by
      `record-visio-group-lines.ps1`; `edit-group-stencil-line.test.ts`;
      `stencil-line-group.spec.ts`.

- [x] **P1** Connectors drawn here stay glued and curved in desktop Visio. Each end follows its own
      shape and curves carry the `NURBS` unit. Checked by moving shapes in Visio 16 for straight,
      right-angle and curved connectors, loose and ungrouped.

- [x] **P1** Formatting, page size, page setup and page layout replace the formula of the cell they
      write, whatever it reads (another cell or sheet, a lookup, `THEMEGUARD`, a `GUARD` inside a
      larger expression), and refuse a `GUARD` around the whole formula
      (`edit-formatting-cell-admission.ts`, `edit-page-size.ts`, `replaceableCell` in
      `edit-geometry-admission.ts`). Recorded from Visio 16 with `SetFormulas`, `CharProps`,
      `ParaProps` and `ResizeToFitContents`
      (`scripts/office/visio/record-visio-replaced-format-formulas.ps1`, 102 cases). Pages whose
      scales Visio saved with the unit `IN_F` can be resized. Limits: `BOUND` and `SETATREF` in such
      a cell are refused; a part of a stencil group keeps a computed format when replacing it would
      leave another part out of date. Tests: `edit-replaced-format-formulas.test.ts`,
      `edit-instance-group.test.ts`, `edit-page-setup.test.ts`,
      `edit-rich-formatting-admission.test.ts`, `formula.test.ts`, `ui/org-chart-belt.test.ts`.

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

- [x] **P1** `.vsdm`, `.vstx` and `.vstm` open as drawings and `.vssm` for its masters; an edit
      keeps the VBA project byte for byte, saves a template as a drawing and removes a
      standard signature with a notice (`package-kind.ts`, `package-kinds.test.ts`).

- [x] **P1** The Open dialog offers `.vst` templates of Visio 2003 to 2010 next to `.vsd`: the reader
      goes by the content of the file, so a template opens as the same read-only preview, and a copy
      with other text keeps the `.vst` ending (`src/ui/src/visio/viewer-legacy-template.test.ts`).
      Not checked with a template that Visio saved. `.vss` stays out: a stencil holds masters, which
      the reader does not read.

- [x] **P1** A signed drawing shows its verified signature state (signed, signer not verified,
      invalid, not verified) in the status bar, a load notice and File > Info, translated, and is
      never called signed unless the signature verifies
      (`src/ui/src/visio/signature-status.test.ts`). The viewer does not sign drawings.

- [x] **P1** Save as template (`.vsdx` to `.vstx` and `.vsdm` to `.vstm`) and removal of
      non-standard signature relationships on edit are covered by `visio/package-kinds.test.ts`.
      [Visio 16 reopened both edited macro-enabled files](../visio/parity.md) with the original
      VBA project intact. Undeclared VBA remains refused.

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
      in `ooxml-ui`). A closed path, and setbacks that overlap on a short line, keep the line
      whole. One exploratory interpolated spline exported untrimmed while another
      was cut; that difference is not modelled.

- [x] **P1** Arrowheads keep Visio's size on every line. A line shorter than its arrowheads, a path
      with a move-to row beside its only drawn row and a closed outline used to get a stand-in
      marker about twice as long and wide, or none for style 6; they now get the measured glyph. A
      geometry section that can be filled, and a line without extent, get no arrowhead, as in Visio.
      Drawing scale, resized groups and size cells (inherited, themed, outside 0 to 6) were
      measured too and were already right. Evidence: `visio/arrow-sizes-native.test.ts` against
      `__fixtures__/arrow-sizes-native.*` (`record-visio-arrow-sizes.ps1`, Visio 16, 2026-12-27).

- [x] **P1** Glow and soft edges follow Visio's PNG exports. Glow is the outline, arrowheads included,
      widened by 0.45 of GlowSize with round corners and blurred by a sixth of it, instead of a halo
      reaching far past GlowSize; soft edges shrink the shape by 0.86 of SoftEdgesSize and blur by a
      third of it, over all its outlines together. SVG export uses the same painting; PDF differs
      where a line has flat or extended caps, dashes or arrowheads (see the checklist).
      Evidence: `render-effects-native.test.ts` in `ooxml-ui` against
      `__fixtures__/glow-soft-edges-native.*` (`record-visio-glow.ps1`, 300 and 600 pixels per inch,
      2026-12-27).

- [x] **P1** Line patterns, fill patterns and line ends a drawing defines itself (value 254 with
      `USE("name")`) are drawn from their master instead of as a plain line, a flat fill or no end
      (`visio/custom-patterns.ts`, loaded only for drawings that have one). Bent, tiled, stretched and
      annotated line patterns, tiled, centred and stretched fills, upright and scaled variants, the seven
      sizes of a line end, recolouring, corners, mirrored and turned shapes and the drawing scale
      follow Visio 16. The result is plain outlines, so the canvas, SVG, print and PDF show the same.
      Repeats, outlines, gradient stops and output are bounded; a pattern over a limit, or whose
      master is missing, falls back with a notice. Evidence: `visio/custom-patterns-native.test.ts`
      compares colours point by point with `__fixtures__/custom-patterns-native.*`
      (`record-visio-patterns.ps1`, 2026-12-27); `visio/custom-patterns.test.ts` and
      `render-pattern.test.ts` in `ooxml-ui` cover limits, saving and painting.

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

- [x] **P2** Validation rules run the ordinary ShapeSheet functions for rounding, powers,
      logarithms, trigonometry, bits and text, and OnLayer of a page gives the error Visio 16 gave.
      Evidence: `src/core/visio/validation-check.test.ts`.

- [x] **P2** A shape on several layers shows while any of them is visible, and a group's hidden
      layers hide what the group draws but not its members, as Visio 16 paints both. Rendering, SVG,
      PDF and print, search, the alternative text check, fonts, Select All and the selection
      rectangle follow the same rule (`visibility.ts`; `layer-visibility-native.test.ts` with a
      drawing from `record-visio-layer-visibility.ps1`, `viewer-layers.test.ts`).

- [x] **P2** Shapes are painted in the color of their layers as Visio 16 paints them, themed shapes,
      groups, pictures, connectors and stencil shapes included: on several layers of the same color,
      black behind white on a white layer, white behind text that has a background, and in the parts
      of a fill pattern the drawing defines. View, SVG, PDF and print share it (`layer-paint.ts`;
      `layer-paint-native.test.ts` with a drawing from `record-visio-layer-paint.ps1`). Formatting
      is read from the shape's own cells, so Color by Value, Format Painter, the Format Shape pane and
      the Text dialog never take the color of the layer for the shape's (`ui/own-paint.test.ts`).

- [x] **P2** Pictures are clipped to the outline their `ClippingPath` cell names, such as the round
      portraits of Visio's org charts: raster and metafile pictures, with rotation, flips, crop and
      transparency, on screen and in SVG, PDF and print. 35 generated pictures were compared with
      Visio 16's export (`picture-clip.ts`, `render-picture-clip.ts`; `picture-clip.test.ts` with a
      drawing from `record-visio-picture-clipping.ps1`, `foreign-vector-scene.test.ts`).

### Editing and behaviour

- [x] **P2** Visio's Print flag of a layer and a shape's own `NonPrinting` apply to print, its
      preview, PDF and PNG; SVG follows the screen. A shape on a hidden layer that prints is on
      paper, as in Visio 16. Evidence: `visio/print-flags-native.test.ts` (2026-12-27).
- [x] **P2** A Visio group whose layers are hidden can be moved, formatted, grouped and ungrouped
      while a member shows, and Fit to Drawing counts it; a group with anything on a locked layer
      stays together, as in Visio. Evidence: `visio/hidden-groups-native.test.ts`,
      `visio/edit-group.test.ts` (2026-12-27).
- [x] **P1** A shared Visio drawing opens for those who join it, whatever they had open: 52 of 57
      test drawings did not. Evidence: `visio/collab/join.test.ts` (2026-12-27).
- [x] **P1** Region gradients in a Visio PDF are drawn as one clipped axial shading for each region,
      in fills and outlines, instead of turning the page into a picture (`pdf-svg-regions.ts`; at
      most 1024 regions). A page that is still a picture (a pattern that cannot be decoded, or text
      no font covers) carries its text as an invisible layer that can be selected and searched,
      right-to-left text included (`pdf-svg-text-layer.ts`; widths are approximate).
      `scripts/checks/pdfa-validate.mjs` checks three Visio files beside the Word ones: veraPDF
      1.30.4 passed them for PDF/A-2b and 2u. Limits: no structure tree, so not 2a or PDF/UA; no
      XPS. Tests: `pdf-svg-regions.test.ts`, `pdf-svg-text-layer.test.ts`,
      `render-fill-pattern.test.ts`, `viewer-pdf-archive.test.ts`,
      `src/ui/src/visio/pdfa-corpus.test.ts`, `pdfa-validate.test.mjs`.

- [x] **P2** Retyping the text of a stencil shape in the in-place editor keeps the format of every
      character that stays, as on an ordinary shape: new text takes the format of the first
      character it replaces, text after a new line break that of the character that follows, and a
      joined paragraph the format of the first one. Line breaks and whole runs can be replaced
      (`edit-text-range-plan.ts`, `edit-text-instance.ts`). Recorded from Visio 16 with
      `Characters.Text` (`scripts/office/visio/record-visio-text-runs.ps1`, 56 cases). Limits: the
      editor is still a plain text area, and a stencil shape whose formula reads its own text is
      refused. Tests: `edit-text-runs.test.ts`, `edit-text-ranges.test.ts`,
      `edit-text-instance.test.ts`, `edit-text-recalculate.test.ts`, `ui/text-draft.test.ts`,
      `viewer-inline-text.test.ts`.

- [x] **P1** PDF export embeds CID-keyed CFF fonts, as many East Asian OpenType fonts are, from an
      `.otf` or the first font of a collection. The codes are the CIDs of the font's charset (ISO
      32000-1 9.7.4.2), with its character collection, widths by CID and a ToUnicode map. The CFF
      table is cut to the glyphs used, with their subroutines written out, or kept whole when the
      licence forbids subsets; a licence that forbids embedding still refuses the font
      (`text/truetype/cff-cid.ts`, `cff-charstring.ts`, `cff-cid.test.ts`,
      `pdf-opentype-font.test.ts`). Checked 2026-12-23 on Noto Sans CJK and Noto Serif CJK (16 and
      26 MB; three lines of text make a PDF of about 10 KB) with `pdftotext`, and with `pdftoppm`,
      which draws the subset and the whole table alike. Not compared with Visio.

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

- [x] **P1** A group holding an instance of a group master moves, turns and resizes: the
      instance is scaled as any member and its sub-shapes follow by their master's formulas, with
      the cells they get when that instance is resized on the page (`edit-instance-group.test.ts`).
      The combination itself was not recorded in Visio.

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

- [x] **P1** A shape glued to a custom Dynamic connector can move when the master computes
      the same midpoint pins and signed extents using equivalent sums, differences and halves.
      Local midpoint formulas and neutral orientation overrides survive rerouting. A save and
      reopen test checks a bend, a vertical run and an unchanged master
      (`visio/edit-stencil-connector.test.ts`).

- [x] **P1** Shapes glued to a routable connector master with a transform of its own (a pin at
      BeginX+Width/2, a box turned along the run, a flipped box) can move. Since 2027-01-02 as Visio does it,
      see the item on connectors of custom line masters: the first version drew the stock connector's path
      also where the master guards its transform, which Visio does not.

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

- [x] **P1** Data graphics of stencil shapes, groups and instances of group masters are Visio data
      graphics too, not separate marked shapes. Recorded from Visio 16: the shape stays an instance
      with its own cells, text and data, and becomes a group of the callouts; there is no copy of
      the shape in it. On five kinds of owner Visio 16 reads all 15 of our callouts as callouts of
      the graphic, at our places and with our values, before and after data and widths change
      there. Moving, sizing, turning, formatting, gluing, grouping, copying, pasting and deleting
      such a shape does what it does without the graphic; removing the graphic gives the page XML
      it had (`data-graphic-owners.test.ts`, `data-graphic-owners-native.md`; ledger 2026-12-29).

- [x] **P2** The Data Graphics dialog has a choice of styles, drawn here: framed, plain or underlined
      text; a bar, five steps or a slider; coloured circles, arrows or signal bars. Visio 16 shows
      and hides the same parts of all 15 callouts of a test drawing as our file says, before and
      after the data change there, and its export looks like our page (`data-graphic-designs.ts`,
      `designs` in `data-graphic-owners-native.json`; ledger 2026-12-29). The dialog is worded in
      every language.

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

- [x] **P2** Visio's PDF options have a PDF/A compliant box. The file declares PDF/A-2u through the
      shared archive writer when every page allows it: text takes a supplied font, with a note for
      each typeface that is replaced, a page no supplied font covers is a picture, and a page over
      200 inches keeps the claim out of the file, with the reason in the report. Visio's documented
      automation names ISO 19005-1, which forbids transparency; part 2 is written, as in Word and
      PowerPoint. The
      output has not been run through a PDF/A validator (`pdf-archive-pages.test.ts`,
      `viewer-pdf-archive.test.ts`, `viewer-pdf-options.test.ts`).

- [x] **P2** Page tabs drag to reorder, background pages only among themselves
      (`chrome/tab-drag.ts`, shared with Excel's sheet tabs; `e2e/visio/page-tab-drag.spec.ts`).

- [x] **P2** Developer > Show ShapeSheet (the tab is off until Options > Customize Ribbon shows it, as
      in Visio) lists every section of the sheet of a shape, the page or the document with formulas or
      values, and types a value or a formula into a cell of a top-level shape, group or picture through the guarded
      cell writer (`core/visio/shape-sheet.ts`, `edit-sheet-cell-write.ts`,
      `ui/src/visio/shape-sheet-window.ts`; `shape-sheet.test.ts`, `shape-sheet-native.test.ts`,
      `viewer-shape-sheet.test.ts`, `e2e/visio/shape-sheet.spec.ts`).

- [x] **P2** Developer > Shape Name renames the selected shape under the name rules Microsoft
      documents, and Developer > Protection sets and clears the 18 locks of Visio's Protection dialog
      for one or several shapes in one undo step, also inside a group and over a master. What reads a
      lock is recalculated; a guarded or formula lock is refused with the reason. That the universal
      name follows the first rename is read from drawings Visio saved; refusing a name in use, or a
      rename while a link names the shape, was not measured against Visio
      (`edit-shape-design.test.ts`, `viewer-shape-design.test.ts`).

- [x] **P2** While text is edited on a shape, the Text dialog and Review > Language format the
      selected characters, and line spacing, the other paragraph fields and tab stops the paragraphs
      the selection or the insertion point is in, with what was typed as one undo step. The tab stops
      of a paragraph are a Tabs row of their own behind a `tp` marker, as [MS-VSDX] describes; no
      drawing with such rows saved by Visio was at hand to compare with
      (`edit-formatting-range.test.ts`, `viewer-text-dialog-range.test.ts`).

- [x] **P2** While text is edited on a shape, a paste keeps the formats a shape can store: bold,
      italic, underline, strikethrough, super- and subscript, capitals, colour, size, font, alignment
      and bullets, from HTML or RTF of other apps and from text copied in this editor. Ctrl+Shift+V and
      Paste Special > Unformatted text take the text alone; Home > Paste, Copy and Cut act on the text
      too. Clipboard HTML is read without a DOM, within limits, and only these properties come out of
      it; lines and tabs that its style preserves stay. A word copied from within a paragraph leaves the
      bullet of its new line alone. It works in a shape that had no text too. The paste is one step of
      the editor's undo and is stored with the text as one change, as few commands as it needs; when
      storing the formats takes too long, the text is saved without them, with a message. The editor
      also shows the character scale, in vertical text along the
      line. Checked in Chromium on native drawings; not compared with what Visio puts on the clipboard
      (`src/core/visio/text-clipboard.test.ts`, `src/core/visio/ui/text-format-changes.test.ts`,
      `inline-text-clipboard.test.ts`, `formatted-text.test.ts`, the security corpus case
      `visio-text-clipboard.ts`, `e2e/visio/formatted-text-editing.spec.ts`).

- [x] **P2** The ShapeSheet window also changes plain cells of shapes inside a group, hyperlinks, and
      values of the page (`set-page-cell`): grid, layout and print cells, user-defined cells, Shape
      Data, actions and links. A group is worked out as a whole, and shapes on the page that read a
      number of the page are recalculated; a cell whose reader would keep its old result is refused
      with the reason. The placement of a shape in a group, and the size, scale and layers of the page,
      stay with their own commands. The refusals follow this editor's own rule, not a measurement of
      Visio (`edit-page-cell.test.ts`, `edit-sheet-member.test.ts`, `viewer-shape-sheet.test.ts`).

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

- [x] **P2** Change Position Type on the Org Chart tab turns a position into another of the four
      Belt types in its place, keeping all it holds. Evidence:
      `src/core/visio/ui/org-chart-belt.test.ts`, `src/ui/src/visio/ribbon-org-chart.test.ts`,
      `e2e/visio/org-chart.spec.ts`.

- [x] **P1** A batch of edits may delete a group among other edits, run as several transactions
      within the time of one. Evidence: `src/core/visio/edit-delete-runs.test.ts`.

- [x] **P1** Lines and connectors with a free end can be grouped (including collinear horizontal
      or vertical lines with zero combined height or width, which receive a zero-height or
      zero-width group box centered at their midpoint as measured in Visio 16.0 via COM) and move,
      turn and resize with the group (free ends scale proportionally with the group's width and
      height as measured in Visio 16.0 via COM, `Sheet.N!Width*frac` / `Sheet.N!Height*frac`, while
      glued ends follow their glued siblings; `edit-group.ts`, `edit-group-resize.ts`,
      `edit-connector-world.ts`, `edit-group-rotation.ts`, `edit-geometry-admission.ts`,
      `ui/shape-group.ts`, `ui/shape-rotation.ts`, `ui/shape-resize.ts`), and stencil shapes leave
      a turned or flipped group with their pin, angle and flips on the page. Evidence:
      `src/core/visio/edit-group-free-ends.test.ts`, `src/core/visio/ui/shape-group.test.ts`,
      `src/core/visio/ui/shape-resize.test.ts`.

- [x] **P2** Visio's Developer > Shape Name dialog edits the shape's Language (`LangID`) alongside
      name and special text in one undoable batch, across all seven locales
      (`src/ui/src/visio/shape-design-dialogs.ts`, `src/ui/src/visio/locales/shape-design.ts`).
      Evidence: `src/ui/src/visio/viewer-shape-design.test.ts`.

### Ribbon

- [x] **P1** The compact phone Quick Access Toolbar keeps Save, Undo and Redo reachable.

- [x] **P1** The contextual Shape Format tab exposes solid WordArt Text Fill using the same
      native text color edit as Home. Shape Styles, Arrange and Size are shared with Home.

- [x] **P1** Visio Shape Format offers a solid Text Outline and Text Effects for glyph shadow
      and glow. VSDX saves these controls in ShapeSheet User cells and the viewer draws them.

- [x] **P1** Picture Format, Container Format and Chart Design contextual tabs replace Shape Format
      for a lone picture, container or chart; Chart Design opens the chart editor
      (`ribbon-contextual-formats.ts`).

- [x] **P1** Picture Format > Compression downsamples a selected embedded PNG or JPEG and keeps
      the crop, format and PNG transparency. Auto Balance measures the visible picture and writes
      editable Brightness and Contrast cells. All six demos exercise undo, redo and reopening
      (`picture-adjustments.spec.ts`, `edit-picture-raster.test.ts`).

- [x] **P1** Design > More Variants: Colors, Fonts, Effects and Connectors apply one scheme each and
      mark the current one; Visio 16 opens the result and keeps the four scheme cells.

- [x] **P1** Insert > Get Add-ins opens the shared Office Add-ins dialog; the Marketplace handoff
      is available when the host enables it (2026-11-27).

- [x] **P2** Visio's Text dialog at a collapsed insertion point applies character properties to the
      text typed next (while paragraph and text-block properties still apply to the paragraph/shape)
      instead of overwriting the whole shape's existing characters
      (`src/core/visio/ui/text-range-format.ts`, `src/ui/src/visio/text-dialog-targets.ts`,
      `src/ui/src/visio/viewer-text-features.ts`). Evidence:
      `src/ui/src/visio/viewer-inline-text.test.ts`.

- [x] **P1** Fill, line, text and effect cells that follow the theme take the value Visio 16 gives
      them, cell by cell: Quick Style colors, matrices and variants, pattern fills, gradients with an
      angle, direction or stop of their own, line weight, cap, pattern, rounding and line ends, and
      the scheme of the group a shape is in. A shape without a format, a color scheme chosen alone
      and a scheme the drawing lacks look as in Visio too. A fill style passes on glow, soft edges,
      reflection, bevel and every Quick Style choice. Evidence: `src/core/visio/theme-paint-native.test.ts`, recorded from Visio 16
      (`theme-paint-native.md`).

- [x] **P2** The glow of a group is painted once around all it draws (members, their text, pictures,
      arrowheads, shadows and own effects), and a reflection, of a group or of one shape, mirrors all of
      that towards the bottom of the page however the shape is turned, for effects from the theme, a style or
      a master too. A group with a shadow of its own geometry casts that of all it draws once it has a glow
      or a reflection, the glow included and beneath it. The mirrored bevel of a shape is lit as in the
      shape. Soft edges of a group change its own geometry only, as before. Evidence:
      `src/ui/src/visio/render-copies.test.ts` and, against Visio 16's PNG exports,
      `e2e/visio/group-effects.spec.ts` (`group-effects-native.md`).

- [x] **P2** The shadow of a group holds the reflections of its members, a shape with soft edges casts a
      soft shadow, the glow of a group turned in 3-D is turned with it, a glow around a reflection goes
      round the corners where that ends, glows inside each other are as wide as in Visio 16, and soft
      shadows leave room for the glows of a page. In a PDF, glows follow the opaque part of a picture and
      the letters of a standard font and surround the reflections of members, and a blurred reflection of
      such is blurred; what is simplified past the limits is named in the report. Small groups have their
      effects in WebKit too. Evidence: `src/ui/src/visio/render-effects-edges.test.ts`,
      `src/ui/src/visio/pdf-effect-pictures.test.ts` and, against Visio 16's PNG exports, the `edges`
      page of `e2e/visio/group-effects.spec.ts` (`group-effects-native.md`).

- [x] **P1** Visio 16 follows our six built-in themes in a drawing made here (fill and line colors
      read back through COM). Evidence: `src/core/visio/edit-page-theme.test.ts`.

- [x] **P1** The Brightness, Contrast, Gamma and Transparency cells of a Visio picture, its own or
      from its master, give a PNG or JPEG the colours of Visio 16's PNG export, on the page, in SVG
      and in PDF. Evidence: `src/core/visio/picture-cells.test.ts` and
      `e2e/visio/picture-adjust-native.spec.ts` (page, SVG and the pixels in the PDF), recorded from
      Visio 16 (`picture-adjust-native.md`).

- [x] **P3** In a classic EMF drawn as shapes, a zero-width pen stays one pixel wide on screen
      and in raster export when the picture is enlarged. A one-unit pen grows with the picture.
      `src/ui/src/visio/metafile-lines-native.test.ts` checks Visio 16's measurements at 96 and
      192 pixels per inch. `e2e/visio/metafile-lines-native.spec.ts` measures the ink in Chromium.
      `src/core/visio/convert-metafile.test.ts` covers clipping, null pens, saved state and reused
      handles. Plain SVG and print keep their existing widths.

- [x] **P2** Thin lines of a metafile picture that is shown smaller than it was drawn stay at least a
      pixel wide, as in Visio 16, on the page at every zoom and in PNG export, also in a picture that
      is stretched unevenly or turned; they used to fade to grey. SVG, PDF and print keep the true
      width, as Visio's PDF does. The dashes of a line without a width are counted from a pixel, on
      screen and in a PNG. Evidence: `src/core/visio/ui/thin-line.test.ts`,
      `src/ui/src/visio/metafile-lines-native.test.ts`, `src/ui/src/visio/viewer-export.test.ts`, `e2e/visio/metafile-lines-native.spec.ts`,
      recorded from Visio 16 (`metafile-lines-native.md`).

- [x] **P2** Metafile pictures with text, bitmaps, EMF+ or many records, and WMF pictures, are drawn in a
      Visio drawing, on the page, in SVG and in PDF, in the frame their header declares, as in Visio 16;
      so are the simple ones drawn as shapes, whose ink used to fill the whole shape. 0.2 to 1.2% of the
      pixels differ from Visio's PNG. Evidence: `src/core/visio/metafile-pictures-native.test.ts`,
      `metafile-adjustments-native.test.ts`, `metafile-limits.test.ts` and `metafile-drawing.test.ts`, recorded from Visio 16
      (`metafile-pictures-native.md`), `convert-metafile.test.ts` and the security corpus
      (`cases/visio-metafiles.ts`).

- [x] **P2** A bitmap with an opacity in its fourth byte is shown with it, as in Visio 16, for every version
      of the header. Evidence: `src/core/visio/bitmap-transparency-native.test.ts`
      (`bitmap-transparency-native.md`).

- [x] **P3** A metafile picture that clips its own contents is drawn as vectors in a Visio PDF. The
      PDF writer places a clip path by its `transform` and that of its shape, and cuts it by the clip
      paths they name in turn, for every product that writes PDFs from SVG. A clip path of several
      shapes, or clips that need more than a million path segments on a page (half a million in all
      the drawings of a mail), still make the page, or that part of it, a picture. Evidence:
      `src/core/pdf/write/pdf-svg-clip.test.ts` and the security corpus (`cases/email-drawings.ts`).

- [x] **P2** The Blur, Sharpen and Denoise cells of a Visio picture, its own or from its master, change
      its pixels as in Visio 16's PNG export, for a JPEG and for a PNG without a palette: on the page, in
      print, PNG and PDF, and in SVG once the page shows them (File > Export waits for them). They are
      worked out in a worker when the picture is painted, so reading and saving a drawing never touch
      them, and once for all uses of a picture with the same cells. The plain picture shows until then.
      The limits, and Denoise with a palette, are in the open list. Evidence:
      `src/core/visio/picture-filters.test.ts` (27 settings of a PNG recorded from Visio 16, mean
      difference under 1.5 of 255 levels), `e2e/visio/picture-filters.spec.ts` (those and 7 of a JPEG on
      the page, in SVG and in the pixels of a PDF; edits, undo, Compress Pictures, freed URLs),
      `src/ui/src/visio/picture-filter.test.ts` and `src/ui/src/visio/viewer-filtered-pictures.test.ts`
      (the commands of the File tab).

- [x] **P2** A Visio shape made with Combine (one outline with a hole, from two geometry sections)
      keeps its hole, in the view and in every export, as in Visio 16. All filled sections of a shape are
      one even-odd area under all of its lines, and so is an outline that crosses itself. The hole
      stays open in the shadow, glow, soft edges, bevel, contour, extrusion (which has walls inside
      it) and custom fill pattern, of the shape and of a group around it, and a click in it misses the
      shape. Within a section the fill goes on across a MoveTo, and after an ellipse from where that
      starts. Evidence, recorded from Visio 16: `src/ui/src/visio/geometry-holes-native.test.ts`,
      `src/ui/src/visio/fill-gaps-native.test.ts`, `src/ui/src/visio/fill-under-lines-native.test.ts`,
      `src/ui/src/visio/hole-effects-native.test.ts`; `src/core/visio/extrusion-walls.test.ts`.

- [x] **P2** The shadows of Visio shapes, all kinds of them. Scaled, oblique and inner shadows, those of the
      page included, and what casts one: text where the fill pattern is 0, what is opaque in a picture,
      arrowheads, fill and line one over the other, and all that a group draws. A blur is as wide as in Visio
      (its deviation is a third of the cell; it was half). The same in SVG and PDF, where the browser
      paints blurred hatches, blurred text, pictures and inner shadows. Evidence:
      `src/ui/src/visio/shadow-kinds-native.test.ts` with `shadow-kinds-native.vsdx`, recorded from Visio 16 by
      `record-visio-shadow-kinds.ps1` (the boxes of ten shadows within 0.05 inch); `src/core/visio/shadow.test.ts`,
      `src/core/visio/ui/effect-boxes.test.ts`.

- [x] **P2** Visio line gradients of every direction (`LineGradientDir` 1 to 13), over the outline and the
      width of the line, or cut off at the outline beside a fill gradient; rectangular fill gradients that
      stay upright in a turned shape; and gradients short of stops in a drawing without a theme: white
      without stops of its own, no line with one, neither fill nor line with none. The same in SVG and as
      vectors in PDF. Beside a fill gradient the colors go on as their mirror image outside the outline.
      Evidence: `src/core/visio/gradient-kinds-native.test.ts` (the colors of 27 gradients
      within 16 of 255) with `gradient-kinds-native.vsdx`, recorded from Visio 16 by
      `record-visio-gradient-kinds.ps1`; `src/ui/src/visio/gradient-kinds-native.test.ts` (SVG and PDF).

- [x] **P2** Compound lines of Visio shapes (`CompoundType` 1 to 4: double, thick and thin, thin and thick, triple),
      with clear gaps, round ends that are not split, dashes and arrowheads; the start of the dashes of a closed outline;
      and mitred corners with flat and extended line ends. The same on the page, in SVG and as vectors in PDF. Evidence:
      `src/core/visio/ui/line-outlines-native.test.ts`, `src/ui/src/visio/line-outlines-native.test.ts` and
      `e2e/visio/line-outlines-native.spec.ts` with `line-outlines-native.vsdx`, recorded from Visio 16 by
      `record-visio-line-outlines.ps1` (76 cases, 48 by 48 samples each: none differs in more than 3).

- [x] **P2** Arrowheads of unusual Visio outlines: two that overlap on a short arc, stray move-to rows before and after a line,
      rows that repeat the end point, and lines without extent, which paint nothing. A section with a line and
      a closed outline has one pair of arrowheads in Visio too; the checklist said two. The glow of a filled shape with a
      dashed outline follows the dashes. Evidence: the page `arrows` of the same recording; `src/core/visio/arrow-path.test.ts`.

- [x] **P3** Thin lines of Visio drawings: a solid line under one and a half pixels is one pixel wide, a pixel of the screen and
      not of CSS, also in presentation mode and in the pictures of masters; very fine dashed lines are drawn as dark as in Visio.
      Evidence: `src/core/visio/ui/thin-lines-native.test.ts` with `thin-lines-native.vsdx`, recorded from Visio 16 by
      `record-visio-thin-lines.ps1`; `src/ui/src/visio/viewer-presentation.test.ts`, `shapes-document.test.ts`.

- [x] **P3** The classic gradients of Visio (fill patterns 25 to 40) have the colors of Visio's page and PDF, no longer those of its
      SVG export, and the reflections of see-through shapes and of text, which were right already, are held to a
      recording. Evidence: `src/core/visio/gradient-area-native.test.ts` and `e2e/visio/half-transparent-native.spec.ts`
      (45 cases within 10 of 255) with `half-transparent-native.vsdx`, recorded by `record-visio-half-transparent.ps1`.

- [x] **P2** The area of a Visio line gradient: the whole width of the line around the outline with flat and extended ends, half of
      it with round ones; one color across a straight line beside a fill gradient; and stops saved without a transparency.
      Evidence: `src/core/visio/line-gradient-ends-native.test.ts` with `line-gradient-ends-native.vsdx`, recorded from Visio 16
      by `record-visio-line-gradient-ends.ps1` (40 cases within 16 of 255).

- [x] **P2** The arrowheads of a Visio line with a gradient are painted with it, over an area that reaches as far as they do; the
      same in SVG, in PDF and in shadows. Evidence: `src/core/visio/line-gradient-arrows-native.test.ts` (56 cases within
      5 of 255) with `line-gradient-arrows-native.vsdx`, recorded from Visio 16 by
      `record-visio-line-gradient-arrows.ps1`; `src/ui/src/visio/line-gradient-arrows-native.test.ts`.

- [x] **P2** The lines under, over and through the letters of a Visio shape are those of Visio 16, on the page
      and in SVG, PDF and print: overlines (`Char.Overline`), double underlines (`Char.DblUnderline`)
      and double strikethroughs, which were not drawn, and every line at the place and thickness of the
      font (a strikethrough was 2 pt too high in Arial at 30 pt), in steps through several fonts.
      Letters side by side share one underline, also where the line is distributed or has right-to-left
      letters. Within 0.3 pt of Visio's own PDF on 29 recorded texts:
      `src/ui/src/visio/text-decorations-native.test.ts`. Not in `.vsd` files, whose text formats are not read.
- [x] **P2** Lines of mixed directions in Visio shapes have the order of Visio 16: words of right-to-left
      scripts from the right, everything else from the left, in the direction of the paragraph (Hebrew
      words in a left-to-right paragraph ran from the right here). Tab stops and bullets of right-to-left
      lines are measured from the right, and justified and distributed lines share out their room as in
      Visio, after their last tab and between two directions. Within 0.6 pt of Visio's own PDF on 31
      recorded texts, in Chromium and in the PDF export: `src/ui/src/visio/mixed-direction-native.test.ts`.
- [x] **P2** Initial capitals in Visio shapes start a word where Visio 16 does: after spaces, breaks, hyphens,
      `!`, `?`, `|` and `}`, no longer after quotation marks, brackets, slashes, full stops, underscores or
      combining accents. Recorded with 104 characters: `src/core/visio/text-case.test.ts`.
- [x] **P2** Vertical text in Visio shapes (`TextDirection`), which was drawn horizontally, runs down its lines as in
      Visio 16, on the page, in SVG, PDF and print, and in the in-place editor: Latin letters turned, Chinese,
      Japanese and Korean ones upright with the forms of their font, with margins, alignment, tabs, lines at
      the letters, rotation and flips. Within 0.4 pt of Visio's own PDF on 35 recorded texts, and compared on 110 more in 16 fonts:
      `src/ui/src/visio/vertical-text-native.test.ts`, `src/core/visio/__fixtures__/vertical-text-native.md`.
      Underlines and overlines beside mixed fonts and sizes are within 0.1 pt on 24 more
      (`src/ui/src/visio/vertical-lines-native.test.ts`). Visio's PNG and PDF exports turn arrows of Asian fonts
      differently; the PNG is followed. Not in `.vsd` files. The elements of a page's text are bounded
      (`src/ui/src/visio/text-drawing-budget.test.ts`).
- [x] **P2** Helvetica, Times, Courier, MS Sans Serif and MS Serif in Visio drawings are drawn in Calibri, as Visio 16
      draws them where they are not installed; a browser on Windows took them for Arial, Times New Roman and so
      on, up to 30% wider. Aptos Serif and Aptos Mono fall back to Calibri too. The PDF export writes such fonts in
      the Calibri or Carlito supplied to it, and Carlito is requested for them when font downloads are on. 38 font names
      were recorded, and Chromium gives each text the width Visio gives it: `src/ui/src/visio/font-stack.test.ts`,
      `src/ui/src/visio/viewer-google-fonts.test.ts`.
- [x] **P3** 56 more fonts of Windows and Office (Book Antiqua, Bookman Old Style, Rockwell, Century, Lucida Sans,
      Segoe Print, Bahnschrift, Ebrima, MingLiU-ExtB and others) have Visio 16's line heights, superscripts and lines at
      the letters in Visio drawings, where they counted as Calibri: lines that mix them were up to 18% off. Recorded at
      100 pt with every one within 0.15 pt, and the lines at the letters within 0.15 pt at 72 pt:
      `scripts/office/visio/make-visio-font-measures.py`, `src/core/visio/font-measures.test.ts`.

- [x] **P3** Layer Properties changes the color of a Visio layer and its transparency, with No Color, the
      theme and standard colors and More Colors. As in Visio 16, the new color takes the place of any
      formula in the cell but `GUARD`, which is refused with the reason; so is a layer whose color a
      formula on the page reads. One OK is one undo step, and it reaches the others in a shared drawing.
      Evidence: `src/core/visio/edit-layer-color.test.ts` against `layer-edit-native.json` (recorded by
      `scripts/office/visio/record-visio-layer-edit.ps1`), and the edited drawing opens in Visio 16
      with the same formulas; `src/ui/src/visio/layer-properties-dialog.test.ts`.

- [x] **P1** A stencil shape in a Visio drawing is deleted together with other kinds of edits in one call
      and one undo step (it was refused unless every edit was a deletion), and so is a shape that a
      stencil connector is glued to. A shape on the page with Visio's Dynamic connector glued to it can be
      deleted at all (it was refused), also when that connector sits in a group: the end stays where it is
      with plain values, its trigger becomes 2 and the Connect row goes. A group goes the same way when
      the connector is glued to a shape inside it, at any depth (`edit-limits-native.test.ts`). Evidence:
      `src/core/visio/edit-delete-runs.test.ts` and the deletions recorded from Visio 16 in
      `src/core/visio/edit-group-glue-kept.test.ts` (15 connectors, on the page and in a group); Visio 16
      opens the drawings edited here with the same ends and glue.

- [x] **P1** Group takes a connector in a Visio drawing whatever its ends are glued to: nothing, a shape
      outside the selection or a shape inside another group. The glue is kept and the ends stay in place.
      Ungroup works on a group that connectors are glued to: only that glue goes, and those ends stay as
      free ends. Evidence: 40 recorded cases (`scripts/office/visio/record-visio-group-glue.ps1`), compared in
      `src/core/visio/edit-group-glue-kept.test.ts` with the ends and Connect rows of Visio 16 after the
      command and after the shapes at both ends have moved (but for one end that slides, in the checklist).
      Visio 16 opens the drawings grouped here with the same glue, and moving the shapes there gives the
      recorded ends in all 115 readings. Before, dynamic glue inside a group made here was dead in Visio:
      the group lacked the `ObjType` 8 that Visio gives its groups.

- [x] **P1** A straight Dynamic connector of a Visio drawing that is glued to a whole shape or group ends on
      what the shape draws, not on its box: at the first outline the line through the middle meets, the
      members of a group included and also beyond the middle, and at the middle when it meets none. What
      has neither a line nor a fill, lies on a hidden layer or is a connector does not count. The line
      shown during a drag ends in the same place (on the box until the code for it has loaded, once). Evidence: 31 kinds of target with the other end in 9
      places, recorded in Visio 16 (`scripts/office/visio/record-visio-straight-glue.ps1`) and compared,
      saved and shown, within 0.0002 in in `src/core/visio/edit-straight-glue-native.test.ts`.

- [x] **P2** A straight Visio connector that was bent by hand keeps its bends when one of its ends, a shape it
      is glued to, both its shapes or the whole line move, when a shape is resized and when an end is glued.
      Both its shapes take it along whole when they move by the same way: selected together, in a group, or one
      of them in a group.
      Where Visio makes it a straight line again (the line comes to run through its own shape, or
      `ConFixedCode` lets Visio lay it out), it becomes one here too, with the code Visio writes. The preview
      while dragging a glued shape shows the bends; it shows them also where the release then straightens the
      line. What could not be explained is refused or listed in the checklist. Evidence: 62 steps on 38 pages
      recorded in Visio 16 (`scripts/office/visio/record-visio-bent-straight-moves.ps1`), compared in
      `src/core/visio/edit-connector-bend.test.ts`.

- [x] **P1** Connectors of custom line masters that are not built like Visio's Dynamic connector follow the shapes
      they are glued to as in Visio. Of a routable master (ObjType 2), Visio replaces the width, the height and
      the first path, and each other cell of the transform that the master does not guard; a guarded turn, flip
      or pin stays in effect, also where it draws the line away from its ends. Such connectors can be made
      curved and straight; a further path that reads the first one is cut off at the curve, as in Visio. A line that
      Visio does not route (ObjType 0), glued to connection points, is computed by its formulas alone and
      its constants stay where they are. Evidence: 115 steps on 16 pages recorded in Visio 16
      (`scripts/office/visio/record-visio-line-masters.ps1`), compared in
      `src/core/visio/edit-stencil-masters.test.ts`, and the 15 masters of `edit-stencil-routable.test.ts`, of which
      two were refused before. What is still refused is in the checklist.

- [x] **P1** What follows a Visio edit by formula is recalculated on the edited page instead of refusing
      the edit: a line weight or fill that a `CONTAINERSHEETREF(...)!` or `LISTSHEETREF()!` formula
      names (the lanes of a cross-functional flowchart take the weight of the chart, also in chart
      styles other than 1 to 3), a fill or line that another part of a stencil shape copies, a
      stencil shape placed, sized or turned by the shape that is moved, resized, turned or flipped,
      with the cells only its master defines, and shapes that read a stencil shape or a cell typed in
      the ShapeSheet window. A formula keeps its text and gets the new value, and an inherited one
      gets a refreshed cache, as Visio saves it. A page that holds an unglued connector no longer
      refuses formatting. A formula that follows more of a shape than the cells it names (a point
      through `PAR`, the length of a path, the size of a text) is refused where that changes and cannot be
      worked out (`edit-follow-unnamed.test.ts`, with the values of Visio 16). A data cell (`User`, `Prop`)
      of the edited shape that reads another shape is worked out with it, and one that cannot be is
      named in a `FORMULA_STALE` notice, as is what follows it on the page
      (`edit-other-sheets.test.ts`, with the values of Visio 16, and `edit-stale-cells.test.ts`). A text field that shows a number
      which follows is saved with its new words (`edit-field-words.test.ts`). What stays refused is in the
      checklist. Evidence: 41 edits of 41 pages and
      31 edits of five drawings recorded in Visio 16
      (`scripts/office/visio/record-visio-followed-formulas.ps1`), compared cell by cell in
      `src/core/visio/edit-follow.test.ts`; lookups in `edit-follow-lookups.test.ts`. Seven more edits
      (`record-visio-follower-reach.ps1`, `edit-follow-reach.test.ts`) cover a line glued to a part that
      follows, a container that follows and is looked up in turn, cells typed into a container, a
      resized stencil container, a container with a member that cannot be merged with its master, and
      lookups on another page than the formatted shape.

- [x] **P1** A Visio shape slides along its free axis past any pin that ends at a guard: through a chain
      of `SETATREF` cells, with a set expression, on another sheet or the page, with a plain `GUARD`,
      on stencil shapes, and when the other pin has a formula of its own. A `SETATREF` with a set
      expression (`SETATREFEXPR`, `SETATREFEVAL`) and one inside arithmetic take a new line weight or
      pin as Visio writes it. Evidence: the same recording (23 moves and the line weights on pages
      26 to 28) in `src/core/visio/edit-follow.test.ts`. A move that two guarded pins stop is refused
      where Visio changes nothing.

- [x] **P1** An ordinary Visio shape can move along its free axis when the other pin points
      straight to a guarded User value or `GUARD` wraps that `SETATREF`. Visio 16 confirmed
      both formulas, the resulting pin values and their readers on pages 7 and 16 of
      `redirected-values-native.vsdx`, including a save and reopen. The tests include glued
      connectors, undo, locks and stale caches (`edit-redirected-values.test.ts`,
      `edit-replaced-formulas.test.ts`, [native checks](../visio/parity.md#moving-on-one-axis-with-a-guarded-redirect)).

- [x] **P1** A move, resize, turn, flip, line end, format or page setting of a Visio drawing goes into a
      `BOUND` or `SETATREF` formula as Visio writes it: into the first argument of `BOUND`, held to its
      limits, and into the cell `SETATREF` names, through a chain, to several cells, to the page or to
      a value cell of another shape. Lines, groups and stencil shapes take part, and a stencil shape
      that shares its master's pin can be moved. What stays refused is in the checklist. Evidence: 63
      operations recorded in Visio 16
      (`scripts/office/visio/record-visio-redirected-values.ps1`) and the recorded format cells and
      page sizes, compared cell by cell in `src/core/visio/edit-redirected-values.test.ts` and
      `edit-replaced-format-formulas.test.ts`; Visio 16 opened the drawings edited here and read back
      the recorded formulas and values, apart from the spelling of a unit (0.0416 in for 3 pt) and a
      constant local pin after a handle resize, where Visio writes `Width*0.3333` and this editor
      keeps the pin centered. Copies of such a shape, on the same page or another, do not stand in the
      way of formatting one of them, and two values that go to one cell leave the later one in all
      (`scripts/office/visio/record-visio-shared-targets.ps1`, `edit-shared-targets.test.ts`). A resize
      by a side goes by the size a limit leaves, one by a corner puts the pin where the full size
      would, as Visio's `Shape.Resize` does in all eight directions, level, turned, flipped and with
      an off-center local pin, and in four of them for groups (`scripts/office/visio/record-visio-edit-limits.ps1`,
      `edit-limits-native.test.ts`).

- [x] **P3** Picture Format > Format Picture sets Brightness, Contrast, Gamma, Transparency, Blur, Sharpen
      and Denoise of a Visio picture, as one edit and one undo step, with Reset. A value takes the place of
      any formula but `GUARD`. On a metafile the button is disabled and says why (Visio 16 draws one the
      same whatever these cells say). Evidence: `src/core/visio/edit-picture-adjust.test.ts`,
      `src/ui/src/visio/viewer-picture-format.test.ts`, `e2e/visio/picture-layer-dialogs.spec.ts` (by
      keyboard, saved and reopened); Visio 16 opens the drawing and reads back the same seven values.

- [x] **P3** Picture Format > Crop works on EMF and WMF pictures of a Visio drawing, and a WMF can be moved
      and resized. The crop is saved as a share of the frame, the form Visio gives an imported picture, so
      a cropped picture grows with its frame; before, it kept its size. `LockCrop` refuses it. Evidence:
      `src/core/visio/edit-picture-adjust.test.ts`; Visio 16 opens the cropped EMF, WMF and PNG, reads the
      formulas back and scales the picture with the frame in its own resize. A flipped picture with a
      local pin away from the middle also stays in place, for Crop to Square and Reset Crop.

- [x] **P1** Right-angle connectors of a Visio drawing take the places Visio gives them: lines between the
      same shapes spread along the facing sides (turned shapes too, at any angle, and on the outline an oval
      draws) or go over another side when their connection point is taken; bends get lanes by the routing
      style of the page or connector (all 22), Separate and Overlap (`LineAdjustFrom`, `LineAdjustTo`), line
      spacing, avenue and block size; a connector with free ends passes the shapes in its way, also when it
      is dropped. Connectors that move with a shape are placed in page order. Before, two of these settings
      were not read, ends on turned shapes and connection points stayed on each other, and a level connector
      of a metric drawing (its box is 0.2 in or 5 mm, not 0.25 in) stopped its shapes from being moved.
      A line between two whole shapes jogs from middle to middle in the page styles that spread no lines and
      takes one straight line through the shared part of the sides in the others; in the styles 4, 6, 9, 11
      and 13 (6 is the flowchart template's) it turns near its begin while the shapes above each other share
      enough of their sides, and near its end otherwise; the space between lines is halved when a side is
      full. The box across a level or plumb run keeps the sign Visio gives it (`GUARD(-0.25DL)`), so a line
      that runs slightly down or to the left no longer stops its shapes either.
      Evidence: 549 drawings recorded in Visio 16
      (`scripts/office/visio/record-visio-connector-lanes.ps1`), 541 of them equal within 0.001 in
      (`src/core/visio/connector-lanes.test.ts`); 34 connectors on 11 pages Visio drew, moved there and here:
      32 end in the same place, one on an oval takes another of the free places and one differs by 0.001 in.
      What stays open is in the checklist.

- [x] **P1** Connectors of a routable custom master (ObjType 2) that draws more than its route, holds
      constants in its path or guards its text pin can be moved, rerouted and switched to the curved route.
      The route goes into the first path, the others follow by their formulas or stay with their
      constants, and a label keeps its place along the line and its distance from it, on curves too.
      Before, 12 of the 15 recorded masters blocked every move of their shapes, and one more the
      curved route. Evidence: Visio 16 (`scripts/office/visio/record-visio-routable-masters.ps1`), 13 of 15
      masters equal over six moves and one curve, cells within 0.00001 in and labels within 0.001 in
      (`src/core/visio/edit-stencil-routable.test.ts`), with one curve
      refused and, for the master glued to connection points, the route itself not compared. What stays open is
      in the checklist.

- [x] **P1** A list closes up around its items as Visio's does, also when `msvSDContainerResize` is 0 or 1; turned
      items take the room of the box around them; a flipped list or one turned by half a turn is laid out by
      the page's directions. A shape that is refused as an item becomes a member of the list's container when the
      `msvSDContainer...Categories` cells let it (`DEPENDSON` kind 1 on the list, 4 on the shape). Category names
      are compared with their case. A locked list keeps its order with or without `msvSDListNoReorder`.
      Before, a list never shrank unless set to, one turned item stopped the layout, such a shape joined
      neither way and names that differ in case were refused. Evidence: Visio 16
      (`scripts/office/visio/record-visio-list-layout.ps1`): 38 layouts, each with three items placed and one
      moved to the end, 11 category rules and 3 locks, all equal within 0.00001 in
      (`src/core/visio/edit-list-layout.test.ts`). COM calls, not a drag, were recorded.

- [x] **P2** The line of an org chart assistant is glued to the manager's Bottom point and to the side of the assistant
      that faces the line: Left for one to the right of its manager, Right for one to the left. Adding, importing,
      deleting and changing positions do so, and Layout glues it again when it moves an assistant to the other
      side. Before, both ends were glued to the whole shapes. A Manager Belt that loses its last subordinate
      stays one, and a Position Belt that gains some by glued lines stays one, here and in Visio. Evidence: charts
      of 7 and 12 people built on 2026-12-29 by Visio 16's Organization Chart Wizard through its documented
      command line (`/S-INIT`, `/S-ARGSTR`, `/S-RUN`), edited through COM while its add-in ran
      (`User.HasSubordinates` followed) and laid out by it. The wizard built nothing in later runs, so there is
      no recording script (`src/core/visio/ui/org-chart-belt.test.ts`).

- [x] **P1** 3-D shapes in Visio have the light of Visio 16, not an approximation of it: the shine on bevels, balls and
      faces, the colors of the fifteen lights on every side, the eleven materials on faces and on the walls of a depth, the wire frame, the walls seen through the clear ones, mitred corners, bevels
      that narrow with a side, beveled lines, arrowheads and thick outlines, the outline of a turned shape in its place, contours
      around flat and deep shapes and along the edges, the closed back, and sides whose color runs with a perspective. Text and
      pictures converge with the perspective. PDF export has all of it. A depth without `BevelTopType` stays flat in Visio
      too, unless a light or a material is set; the checklist said otherwise. Evidence:
      `src/ui/src/visio/solids-native.test.ts` and `e2e/visio/solids-native.spec.ts` with `solids-native.vsdx`,
      recorded from Visio 16 by `record-visio-solids.ps1` (80 shapes, 6 by 6 places each); the materials 4, 6 and 9 to 11 with
      a colored depth in six turns and lights in `solid-sides-native.test.ts` with `solid-sides-native.vsdx`, recorded by
      `record-visio-solid-sides.ps1` (30 plates: 4 of 255 off on average, 9 in the worst; before, single walls were up to 129 off);
      `src/core/visio/relief/solid-parts.test.ts`, `converge.test.ts`.

- [x] **P2** Visio groups turned in 3-D use the centre of the drawing, including a group's own label and
      nested members. An empty member or hidden geometry no longer shifts the whole group. A transparent
      fill or a member hidden by its layer still counts. A label follows the flips of enclosing groups,
      paragraph indents and alignment. Spaces alone add no ink. The 66 panel bounds in
      `scene-centre-native.test.ts` agree within 2.6 pixels with Visio 16's 144 dpi PNG exports
      (`src/core/visio/__fixtures__/scene-centre-native.md`, `record-visio-scene-centre.ps1`).

- [x] **P2** In a turned group a beveled picture without a painted frame keeps its drawing order
      against a flat panel. Adding a frame fill or line lets depth decide. The front member in
      `scene-3d.test.ts` matches all twelve Visio 16 tiles, up from eight
      (`src/core/visio/__fixtures__/scene-order-native.md`, `record-visio-scene-order.ps1`).

- [x] **P2** Custom patterns of Visio with pictures, round gradients and arrowheads, and on shapes in 3-D. The picture of a
      pattern is drawn where and as large as in Visio 16, in fills, tiled lines and line ends (before: left out);
      the round gradients 36 to 40 repeat as discs with gaps between them (before: one gradient in each repeat); lines with
      arrowheads inside a pattern are cut back for them without a head; no repeat of a fill starts before the box of
      the shape; and custom fills, lines and ends turn with a shape in 3-D and converge with its perspective (before: a
      plain fill and line). The gradients 31 to 35 and the distance of a hatch were right already: Visio's hatch has a line
      every 8 pixels of an export, which is ours at 96 pixels to an inch. The start of a closed stretched line is a defect
      in Visio and is not copied. Evidence: `custom-patterns-native.test.ts` (35 shapes: every even place within 24 of
      255, 6 on average), `pattern-parts-native.test.ts` in `ooxml-ui` and `e2e/visio/solids-native.spec.ts` with
      `pattern-parts-native.vsdx`, recorded by `record-visio-pattern-parts.ps1`; limits in `custom-pattern-limits.test.ts`.

- [x] **P2** Rounded corners of any Visio outline: triangles, diamonds, stars, outlines with holes or several parts, arcs,
      ellipses, polylines and NURBS (before: only rectangles and connectors at right angles, the rest stayed sharp with a
      notice), with the radii Visio 16 gives corners that have too little room. Rows before an infinite line are not
      painted, a periodic NURBS after a line goes on from it, NURBS whose knots or weights do not fit are a straight
      line, and edges that lie on each other have no glow without a line. Evidence: `outlines-native.test.ts` (97 shapes:
      every arc of Visio's own SVG export within 0.002 in, and the fill of its PNG on 9 by 9 places each),
      `outlines-glow-native.test.ts` in `ooxml-ui`, with `outlines-native.vsdx`, recorded by
      `record-visio-outlines.ps1`; hostile outlines in `rounded-corners.test.ts` and `single-edges.test.ts`.

- [x] **P3** The glow and the soft edges of Visio lines keep dashes, caps and arrowheads, on the page and in a PDF (before:
      a glow was round at every dash and in a PDF ran on over the gaps, soft edges left arrowheads out there, and
      arrowheads at a stray move-to row were missing), and the glow of a shape in 3-D lies in the plane of the shape, or of its back if
      it has a bevel or a depth. Soft edges are left out on turned solids, as in Visio.
      Evidence: `line-glows-native.test.ts` in `ooxml-ui` (32 shapes; the opacity on a grid of 0.06 in, recorded in
      tenths, within 0.045 of Visio 16's PNG on average) with `line-glows-native.vsdx`, recorded by
      `record-visio-line-glows.ps1`; `solid-sides-native.test.ts` (8 glows and 14 soft edges in 3-D);
      `turned-glow.test.ts`, `pdf-blur-mask.test.ts` and `pdf-svg-effects.test.ts`.

- [x] **P1** Formatting a part of a Visio text opens in Visio with the same letters formatted. The rows
      were saved with only the changed cells and out of order, so Visio showed another letter bold, black
      and 12 pt. Characters, paragraphs and tabs are now saved as Visio saves them, also after typing
      over a stencil text of several formats and after Change Shape, and files of other programs with such
      rows show the letters that Visio shows (`incomplete-text-format` tells of letters that Visio piles
      up). Evidence: `src/core/visio/partial-formats.test.ts`, `__fixtures__/partial-formats-native.md`,
      `scripts/office/visio/record-visio-partial-formats.ps1`: Visio 16 reads the same formats in all 17
      texts edited here and in Visio, and exports the same pixels.

- [x] **P2** The text of a Visio shape shows its fonts, sizes, colours, styles, alignment, bullets and
      tabs while it is edited, in place of a plain text area, and a format chosen on the ribbon shows at
      once. Selecting, undo, copy, cut and paste, composed text and vertical text work, and a text of
      400 paragraphs takes a letter in about 11 ms (median of 30, was 76 ms before the last change of
      this work). What is shown is what is saved, by the same rules (`visioDraftShape`). Evidence:
      `e2e/visio/formatted-text-editing.spec.ts` (Chromium), `src/ui/src/visio/formatted-text.test.ts`.

- [x] **P2** The ShapeSheet window takes formulas that build text or colours, the double-click and drop
      events, formulas in the named values of the page and the drawing, and new rows in seven sections;
      it traces the cells a cell reads and is read by, and shows style sheets and masters. Evidence:
      `src/core/visio/sheet-values.test.ts`, `__fixtures__/sheet-values-native.md`,
      `scripts/office/visio/record-visio-sheet-values.ps1`: after 46 edits, made here and in Visio 16,
      104 of 104 formulas, results and errors are the same in Visio, also after it changes the width of
      the shapes. Before, such a shape could not even be resized here.

- [x] **P2** A formula of an ordinary Visio shape that reads its connection points, handles or scratch
      cells (`Connections.X1`, `Controls.Row_1`, `Scratch.A1`) follows a resize; it kept its old
      result, without a warning, or refused the edit. A master with two named handles no longer stops
      every edit of its page. Evidence: `src/core/visio/formula-cell-names.test.ts`.

- [x] **P2** Developer > Operations has Union, Combine, Fragment, Intersect, Subtract, Join, Trim and
      Offset, with circles, ellipses, arcs, Beziers, rounded corners, turned and flipped shapes and
      groups. Evidence: `src/core/visio/edit-operation.test.ts`,
      `src/core/visio/__fixtures__/operations-native.md`,
      `scripts/office/visio/record-visio-operations.ps1`: on 25 pages 197 of the 200 results have the
      outlines that Visio 16 makes, counting those that Visio empties and we refuse; two are offsets of
      ellipses within 0.001 inch, one is hidden geometry that we do not offset. Visio resizes our
      results to the same outlines as its own.

- [x] **P2** Developer > Behavior shows and changes eleven settings of a shape or group. Evidence:
      `src/core/visio/edit-shape-design.test.ts`, `scripts/office/visio/record-visio-behavior.ps1`:
      Visio 16 reads every value set here on a stencil shape, a group and a shape in a group, and what
      we show where nothing is set is what Visio holds.

- [x] **P2** PowerPoint's "Show accessibility status in the status bar" (File > Options >
      Accessibility) works in all five viewers: the status bar checks the slides once the work pauses
      and a click opens the findings. The checker finds a title by its placeholder instead of the
      element's id, so slides from real files are no longer all reported as missing one; it skips
      pictures marked as decorative and compares text with the shape under it. Limits: Vanilla's open
      pane keeps the findings it was opened with; not compared with PowerPoint's own results.
      Evidence: `src/core/pptx/core/utils/accessibility-checker.test.ts`,
      `src/ui/src/pptx/web-components/status-bar.test.ts`, a status bar test per viewer and
      `e2e/pptx/accessibility-status.spec.ts`.

- [x] **P2** Excel's band along the active row and column is drawn on the pages of Page Layout view
      too. Evidence: `src/ui/src/xlsx/page-views/page-views.test.ts`.

- [x] **P2** File > Options > Accessibility works in Excel, Word and Visio: the checker can run while
      the user works and report in the status bar (which opens the results), sounds, ScreenTip style
      and shortcut keys, reduced motion, a thicker focus outline and, in Excel, function ScreenTips, a
      band along the active cell's row and column, and which of the header, formula and comment a
      screen reader hears. Evidence: `src/ui/src/chrome/accessibility.test.ts`,
      `src/ui/src/dialog/options-accessibility.test.ts`, `src/ui/src/xlsx/accessibility-follow.test.ts`,
      `src/ui/src/docx/accessibility-follow.test.ts`, `src/ui/src/visio/viewer-options.test.ts`.

- [x] **P2** The User name of File > Options is one name for every Office app on the device, and in the
      suite it is the profile's or the signed-in account's name when none is typed. Evidence:
      `viewers/office-suite/src/identity.test.js`, `src/ui/src/xlsx/accessibility-follow.test.ts`,
      `src/ui/src/docx/accessibility-follow.test.ts`.

## Review history

- 2026-10-30: first edition, from a fan-out code review of all four products and the shared
  layer. The stale claims it found were corrected in the product trackers in the same change.
- 2026-10-31: recorded completed work on signature cleanup, PowerPoint automation saves and
  equation ownership, Excel selection persistence, x14 validations, threaded comment editing and
  preservation, and FILTERXML. Added native and browser evidence for Word comment preservation,
  comment whitespace, solid theme backgrounds and Visio infinite-line stencil previews. Kept
  remaining work explicit, including new mention authoring, untranslated function descriptions,
  exact Word tint rounding, rich comments, non-solid backgrounds and periodic NURBS.
