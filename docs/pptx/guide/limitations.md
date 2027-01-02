---
title: Limitations
description: What is not supported across the core engine and the viewer bindings - read before adopting the library.
---

# Limitations

::: warning Read this before adopting
`pptx-viewer` covers a large surface of the OpenXML specification, but some things are approximated, read-only, or bounded by the browser platform. This page records known limitations; it is not an exhaustive compatibility guarantee for every Office feature or third-party extension. Check `data.warnings` after loading a deck and see [OpenXML conformance](/architecture/openxml-conformance) for the formal coverage manifest.
:::

The [Office parity checklist](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/parity-checklist.md) is the one list of open gaps for PowerPoint, Word, Excel and Visio.

## Core engine (`pptx-viewer-core`, a thin entry over `ooxml-core/pptx`)

| Feature         | Status                             | Notes                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                          |
| --------------- | ---------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| SmartArt layout | Approximate without cached drawing | Decks saved without the cached `dsp:drawing` are laid out by a per-point DiagramML engine (143 layouts) or the older family interpreter. Against 229 COM-authored gallery fixtures, 228 produce PowerPoint's set of shapes, 143 match its geometry within 1% (181 within 5%) and 129 match every font size. Name and Title Organization Chart, the labelled and table hierarchies, horizontal org charts with assistants and three layouts (Arrow Ribbon, Balance, Varying Width List) remain inexact. See [OpenXML conformance](/architecture/openxml-conformance#smartart-layout-ground-truth) for the measurement evidence. |

### OpenDocument presentations

The `.odp` importer reads ZIP packages with simple text frames. It keeps slide order, hidden slides, frame positions and plain text. Frames need explicit dimensions. Names must be unique within a slide, and slide names must be unique within the deck. Pictures, groups, links, transformed frames and ambiguous stacking order prevent import.

The PowerPoint copy uses a new slide layout. Review line breaks and frame positions, especially if the original used a different slide size. Formatting, notes, effects and Basic modules stay in the original file. Opening a deck never enables macros. To run a supported Basic macro, open **Macros**, select only the modules you trust, continue and choose **Enable Content** before running it.

The importer accepts up to 50 MiB of input, 100 MiB of uncompressed entries, 1,024 slides and 4,096 text frames in total. Stricter application limits still apply.

### WordArt in headless exports

SVG export places Arch Up, Arch Down, Button and Circle text on curved paths. The
36 envelope presets, including Wave, Inflate and Can Up, use the editor's curves and
line positioning. The exporter fits text to those curves in narrow slices. Glyph
outlines, descenders and joins between letters can differ from PowerPoint, especially
with substitute fonts and scripts that connect neighbouring characters. Supply
`measureText` to improve the advance widths.

For readers without SVG text paths, clipping or `<use>` support, pass `textPaths: false`
to `SvgExporter`. This draws ordinary positioned text, as headless PDF does.

### Animation authoring

The animation panel and ribbon write into the slide's existing PresentationML timing tree.

- **Effect Options.** Split, Zoom, Blinds, Box, Circle, Diamond and Plus expose their direction variants. The writer updates the preset subtype and the corresponding behaviour tree. Zoom follows the file's slide-relative scale and position. Blinds uses sampled CSS masks.
- **Entrance and exit playback.** Effects play the deck's formulas, behaviour timing, easing, motion paths, fades and wipes. In the existing frame-by-frame comparison of 116 variants against PowerPoint's CreateVideo output (a 200 pt shape over 2 s), the visible shape stayed within about 15 px of PowerPoint's on average. Swivel and Faded Swivel differed only at the instant their width crossed zero, and Arc Up drifted up to 75 px early in its curve.
- **Emphasis and text playback.** Supported emphasis behaviours use the file's own transform, opacity and colour timing. Unsupported property and trigger combinations can still use preset keyframes. Color Typewriter uses substitute playback and shows a compatibility warning when a deck loads. PowerPoint 16's Blink saves a discrete hidden stop at 0% and a visible stop at 50%. In a CreateVideo export requested at 60 fps (encoded at about 62.5 fps), a 1 s Blink with a 1 s delay kept the test rectangle hidden for 32 frames (about 512 ms).
- **Partially supported:** a `p14:bounceEnd` of 100% (no travel left, which PowerPoint itself renders erratically) is clamped to 95%. Media-bookmark triggers ("On bookmark"), the p15 transitions with their direction options, and the Zoom transition's In/Out direction are authored in all five bindings, and the Bounce End settle curve is fitted to PowerPoint's own frames.

### Detecting gaps at runtime

The automation save path now forwards sections, slideshow properties and custom shows to the
core writer. `manage_sections` changes and `update_presentation_properties` settings survive
reload, including `showSlidesCustomShowId`; deleting the selected custom show restores all-slide
playback. Registered-tool round-trip coverage is in
`src/core/pptx/automation/__tests__/presentation-save.test.ts` in the workspace. This closes the
automation persistence gap, not the remaining slide-show and authoring gaps in the parity checklist.
The reader also recognises empty `present`, `browse` and `kiosk` elements, so those slideshow
modes survive a save and reload without requiring extra attributes.
Saving an existing kiosk slide show can update its restart interval without changing its mode, and keeps the authored interval when none is supplied.

You do not have to guess whether a file hit a limitation. The load pipeline reports many unsupported or approximated constructs (not all: animation substitutes, for example, raise no warning) on `data.warnings`, typed as `PptxCompatibilityWarning`:

```ts
interface PptxCompatibilityWarning {
	code: string; // stable machine-readable code
	message: string;
	severity: 'info' | 'warning';
	scope: 'presentation' | 'slide' | 'element' | 'save';
	slideId?: string; // present for slide/element-scoped warnings
	elementId?: string;
	xmlPath?: string; // where in the package the construct lives
}
```

Check `data.warnings` after `load()` (and after `save()`) if your application needs to surface fidelity notices to users or gate features per file.

See [Runtime Environments](/guide/runtime-environments) for where each part of `pptx-viewer` runs (browser / Node.js / Web Worker) and platform-specific behaviour that follows from the browser sandbox rather than from a missing feature.

## Framework viewers (React, Vue 3, Angular, Svelte 5, Vanilla JS)

::: warning CSS-based rendering trades some visual effects for fidelity elsewhere
Slides render as HTML/CSS rather than Canvas, giving sharp text at any zoom, native accessibility, and DOM interactivity. The tradeoff is that a few PowerPoint effects have no exact CSS equivalent and are approximated.
:::

### Editing while a deck opens

For presentations of 40 slides or more, Find searches the slides already loaded and adds the
matches of the others as they arrive; the bar says that the search is not complete yet. Replace All,
a theme or colour variant, Slide Size, Header & Footer, Set Up Slide Show and the transition's Apply
to All wait for the whole presentation. They then run one after the other, in the order asked, each
once and as one undo step; the same command asked for again replaces the one that waits. A command that
opens a dialog opens it then, and the next one does not wait for the dialog to close. The line with the progress names what waits and takes it back with **Cancel**;
in the Find bar, Replace All turns into **Cancel Replace All**. A waiting command is dropped when
loading fails, when another presentation is opened, and when the presentation becomes read-only, and
a waiting Replace All also when the search or the replacement text changes or the bar closes. The
progress line or the Find bar names a command that could not run. Commands also wait while text is
being edited. New slides, slide layouts, the menus of these groups and
recording are not available until every slide has loaded. Save, print and export
wait for every slide and for the commands asked before them, but at most ten seconds for a command
that text editing holds back: the file then lacks that command, and the presentation has unsaved
changes again once it has run. If
loading fails,
the editor can offer a separate copy of the loaded slides only if that copy opens successfully.

[Recovery during loading](/react/props#session-restore) requires the same tab, available
browser storage and local AutoRecover. Edits made since the last successful write may be lost.
The early edits do not appear in Version History or carry undo history across a reload. This
feature excludes host storage, protected presentations and files with macros.

### Visual effect approximations

| Effect                                                                                      | Status                             | Notes                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                          |
| ------------------------------------------------------------------------------------------- | ---------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| 3-D shapes and scenes (`a:sp3d` / `a:scene3d`)                                              | Metal residual                     | Metal materials used to wash out under high-elevation light rigs; the specular light now has its own capped elevation, re-fit against 134 PowerPoint renders (mean absolute error 75.0 to 36.4 on a 0-255 scale), so a smaller residual remains. The 2026-09-16 relaxedInset/slope/hardEdge bevel fix has not yet been re-verified against a fresh PowerPoint render. See [Visual Effect Fidelity](/guide/visual-effects) for the provenance.                                                                                                                                                                                                                                                                                                                                  |
| WordArt envelope warps (`inflate` / `deflate` / `can` / `slant` / `fade` / `cascade` / ...) | Can presets inexact at some depths | Glyphs are placed by arc length along the top and bottom curves. Re-measured against PowerPoint `Slide.Export` (1920 px wide, Noto Sans, Verdana and Arial, 2026-09-25): the can presets score ink IoU 0.94-0.97 with a mean contour error of 0.8-1.7 px (95th percentile 1.5-6 px) at most depths, and `inflate` / `deflate` 0.96-0.97. At 9 of 20 swept `adj` values (`textCanUp` 80000-93333, `textCanDown` 3333-23333) PowerPoint ends one or both text rows about 1.2% of the box width short and leans the glyphs; that is not modelled (IoU 0.73-0.86 there). Fonts whose file is not obtainable use an outline traced from the browser's own rendering, which agrees with the real font file to within 0.002 IoU. See [Visual Effect Fidelity](/guide/visual-effects). |

Reflections, soft edges and path gradients are also approximations, but hold up well against real PowerPoint; see [Visual Effect Fidelity](/guide/visual-effects) for the technique and the COM-measured evidence behind each one.

### Pasting into a layout

Copy a chart from a slide, turn on **View > Templates** and paste it onto the layout. Undo and
Redo still work after you save, even on a blank layout or after opening the layout gallery. A
save after Undo can leave an unused chart part in the file. Several pasted objects can change
stacking order, especially when you mix shapes and charts.

### Known rendering and editing gaps

First found by a September 2026 audit against real PowerPoint and re-checked against the code on 2026-10-30; these are still open:

- **Saving an edited slide can still touch minor markup.** Equations, line breaks, inherited formatting, master text styles, theme backgrounds, comment timestamps, picture fills, media click actions, run languages and properties, ruby runs, outline widths, inner-shadow colours, gradient insets, bullet colours on an inherited bullet, tab alignment, animation and audio metadata and untouched charts round-trip, and `docProps` is refreshed on save as PowerPoint does. An empty `<a:pPr/>`, a bare `<a:p/>`, notes `endParaRPr` and `prstTxWarp/avLst` survive a rewritten slide, and the Words and Paragraphs counts in `docProps/app.xml` are recomputed from slide, notes and SmartArt text the way PowerPoint counts them (COM-verified). Unedited slides round-trip cleanly.
- **Chart saving.** Shared source-backed save families now cover title/legend/axis text and formatting, labels, series/point paint, structure, analysis, markers and admitted category-axis combinations. ChartEx has neutral model/edit/create/save paths for admitted families. The data of a ChartEx chart without a workbook is saved as literal data once it is edited; with a linked or missing workbook it is read-only, and the data sheet says why. Unclaimed or rejected edits retain explicit compatibility paths; wider adapter removal and exhaustive corpus/native acceptance remain in progress. Formatting-only edits preserve embedded workbook cells. PowerPoint 16 opened and saved 35 fresh chart cases on each of the SDK's 11 built-in slide layouts. The native [chart template check](https://github.com/ChristopherVR/ooxml/blob/main/src/ui/scripts/pptx-chart-templates.ps1) reloads the 385 charts to verify types, titles and data. Custom templates and arbitrary combinations of edits need separate testing. Shared controls do not imply native typography, effect, 3D or preview pixel fidelity. See the [shared delivery ledger](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/parity-done.md).
- **Charts:** outside pie labels at the `bestFit` position that collide are nudged apart vertically within their side of the pie, with a leader line to each moved label; the spacing rule is an approximation, not COM-measured. The automatic pie plot area carries a fixed 6.7 px inset fitted to PowerPoint's size rather than measured, so a pie can still differ by a pixel or two.
- **3D models** apply the camera (perspective or orthographic, position, up vector, look-at target, field of view), the model transform (scale, rotation, post-translation, metres per model unit) and the ambient, point, spot and directional lights authored in PowerPoint; a model without them keeps the default framing and lights. This is not yet verified against PowerPoint renders: the handedness of `am3d:rot`, the `am3d:preTrans` offset (parsed, not applied), the orthographic scale, light intensity units and spot cone angles are best-effort, and the model is centred on its bounding box rather than on its authored origin.
- **Editor coverage** is a subset of PowerPoint's. The ribbon style galleries (Shape Styles, Shape Effects, WordArt Styles, Picture Styles, the Picture Format > Adjust Corrections, Color and Artistic Effects galleries, the Bullets and Numbering libraries, Table Styles, Chart Styles, Chart Colors and Quick Layout, SmartArt Styles and Change Colors, and the Design > Variants Colors, Fonts, Effects and Background Styles, and SmartArt Design > Layouts) and the contextual Shape Format, Picture Format, Table Design, Chart Design and SmartArt Design tabs are available in all five bindings. Edit Points (with the Freeform: Shape and Curve drawing tools), Merge Shapes, on-canvas picture cropping (crop handles, Crop to Aspect Ratio, Fill, Fit), Paste Special, the empty-canvas and element context menus, slides-pane multi-select, real in-place animation preview and the standard editing shortcuts are available in all five bindings.
- **Local capture and file insertion:** The browser supplies the screen, window and tab options for Screenshot and Screen Recording. Screen Recording has a floating dock inside the browser. Insert 3D Models accepts GLB 2.0, OBJ, STL, PLY and 3MF files (converted to GLB in the browser; select an OBJ together with its MTL and pictures; FBX is not supported) with an optional interactive view and a fallback image. Insert Object creates a worksheet, presentation, document or Visio drawing, or embeds an XLSX, PPTX, DOCX or VSDX file, shown by its content or as an icon. An embedded presentation shows its first visible slide, or the first slide if all are hidden. The preview includes local pictures such as PNG, EMF and WMF. Linked pictures stay offline. EMF pictures in previews of Word documents and Excel worksheets can still appear as gray frames. The object opens for editing in an editor that the [host supplies](../../shared/embedding.md#office-files-inside-a-document); without one the user can save a copy, or change its text with Edit content. Linking to a file is not offered. Desktop OLE activation and stock 3D assets remain open.
- **Animation authoring.** Select an imported effect in the Animation Pane to edit its duration or delay in the ribbon. Start changes support plain main-sequence groups. Editor-authored entries with more than one effect still share timing, and imported effects cannot be reordered from the ribbon. Animation Painter copies the chosen imported effect and carries its embedded audio across slides with a new relationship. Unsupported source-bound behaviours can fall back to the matching preset.
- **Contextual tools.** The contextual media tabs include poster, formatting and playback controls. Playback edits the clip start mode. SmartArt Format offers styles and geometry for supported nodes. Remove Background supports local PNG and JPEG; editing PowerPoint HD Photo originals is still open. Convert to SmartArt keeps the words and levels of a text box, not its bold, colours or links; text with an equation or more than 300 paragraphs is not converted.
- **Design Ideas** arranges a title with one list, one to four pictures, a table or a chart by built-in rules; it has no photos, icons or illustrations of its own, does not switch the slide's layout, works on the slide on screen only, and opens only when you choose it. A list becomes one of PowerPoint's built-in SmartArt layouts.
- **Rehearse with Coach** measures pauses, pitch and loudness from the sound alone. Filler words, repeated words, wording and reading from the slide need speech recognition, which works only where the browser recognises speech on the device or the host adds a service; the report says what it could not measure. Without it the pace is an estimate, for English only. The word lists cover English, German, French and Spanish. It does not judge pronunciation or body language, steady background speech or music can pass for the speaker, and the report is not kept. Slides that Keep Slides Updated brings in during a rehearsal are counted but not compared with what is said.
- **Recording a slide show** (Record > From Beginning and From Current Slide) keeps the sound of the microphone and the time of each slide; it needs a browser that can record and a presentation that can be edited. The sound is a WAV file of about 2.9 MB for each minute, so a long narration makes a large file. In a shared session a sound that is larger than the room takes stays in your own copy, and the dialog says so. The pen, the laser pointer and the moments of clicks within a slide are not recorded: effects that wait for a click are spread evenly over the time of a narrated slide. Clear Recording and Play Narrations know a narration by the mark PowerPoint itself writes (`p:audio/@isNarration`), so a sound without it is never cleared.
- **Not yet in the editor:** recording the camera while a slide show runs (a camera clip is recorded for one slide at a time, in Record > Cameo, and takes the place, frame and style of the Cameo there; a free-form frame becomes a rectangle), moving objects on a single slide's notes page, an object's own Grayscale or Black and White setting (`bwMode`, kept but not applied to the View colour modes), and proofing beyond the browser's own spellcheck. See the [ribbon parity review](/guide/ribbon-parity) for every command.
- **Edit coverage.** Every construct with at least one assessed capability has a dirty-save test for `preserve` and construct-level evidence for `edit`. Some of those edit grades are partial or passthrough: an animation's behaviour attributes (`accumulate`, `xfrmType` and the others) are set only from code, with `editNativeBehaviorAttributes` (`xfrmType` takes the schema's `pt` or `img`; the type of `cBhvrXfrmType` said `point` for `pt` before), and a whole-diagram build entry, a theme's alternate colour schemes and a layout's theme override are kept but not editable.

## Related reading

- [Introduction](/guide/introduction) - what the project supports overall.
- [Architecture](/guide/architecture) - why these tradeoffs exist.
- [OpenXML conformance](/architecture/openxml-conformance) - the formal definition of "supported" used by the coverage manifest.
- [Visual Effect Fidelity](/guide/visual-effects) - CSS/SVG effect approximations confirmed against real PowerPoint.
- [`@christophervr/ole2`](https://github.com/ChristopherVR/ole2#known-limitations-of-the-ppt-writer) - owns the legacy `.ppt` writer and documents its limits.
- [Runtime Environments](/guide/runtime-environments) - where each part of `pptx-viewer` runs, and browser-sandbox platform notes.
