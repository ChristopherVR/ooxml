# Ribbon parity: Home, Insert, Draw and Design

This page records an audit of the Home, Insert, Draw and Design tabs against Microsoft PowerPoint
(Microsoft 365, Windows, 144 DPI, window 1440 CSS px wide) and what was changed. It does not claim
pixel parity: icons, tooltips and several galleries still differ, and the gap table says which.
It is a point-in-time audit (October 2026): the "Not fixed" rows are findings from then, not a live status.

Reconciled 2026-10-26: current chart/SmartArt controls and implementation evidence are tracked in
the [shared delivery ledger](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/parity-done.md).
Missing dedicated ribbon placement must be distinguished from commands already available through
the shared Format pane, inspector or SmartArt text pane.

Evidence lives in `/assets/ribbon-parity/<tab>/`:

- `powerpoint.png`: PowerPoint, captured from a throwaway presentation (nothing saved).
- `viewer-before-<binding>.png` and `viewer-after-<binding>.png`: all five bindings at 1440 px.
- `viewer-after-narrow-<binding>.png`: 1000 px, groups collapsed (React, Vue).

| Tab    | PowerPoint                                       | Before (React)                                            | After (React)                                            |
| ------ | ------------------------------------------------ | --------------------------------------------------------- | -------------------------------------------------------- |
| Home   | ![](/assets/ribbon-parity/home/powerpoint.png)   | ![](/assets/ribbon-parity/home/viewer-before-react.png)   | ![](/assets/ribbon-parity/home/viewer-after-react.png)   |
| Insert | ![](/assets/ribbon-parity/insert/powerpoint.png) | ![](/assets/ribbon-parity/insert/viewer-before-react.png) | ![](/assets/ribbon-parity/insert/viewer-after-react.png) |
| Draw   | ![](/assets/ribbon-parity/draw/powerpoint.png)   | ![](/assets/ribbon-parity/draw/viewer-before-react.png)   | ![](/assets/ribbon-parity/draw/viewer-after-react.png)   |
| Design | ![](/assets/ribbon-parity/design/powerpoint.png) | ![](/assets/ribbon-parity/design/viewer-before-react.png) | ![](/assets/ribbon-parity/design/viewer-after-react.png) |

## How the fixes are shared

Everything visual is one change reaching all five bindings, because every binding already emits the same
`data-ribbon-group`, `data-ribbon-control` and `data-pptx-chrome` hooks:

- `src/ui/src/pptx/render/editor-chrome/` (`controls-css`, `home-layout-css`, `font-picker-css`,
  `cluster-css`, `ribbon-collapse-css`): flat Office buttons, small rows (22-24px) and large tiles (66px),
  two-row Font and Paragraph via `order` plus a zero-height line break, stacked Editing and Drawing
  columns, group shells that stretch the ribbon with an inset hairline and an 11px caption. The ribbon
  content row is 92px (was 82px).
- `ribbon-group` (shared element): hairline separator, 11px caption, optional launcher, collapsed face.
  `ribbon-command`: 32px glyph over a caption, `dropdown` chevron, `tall` icon-only tiles (Draw).
- Home families (`ribbon-home-families.ts`): `large` and `stack` flags and visible captions.
- Insert view: large commands, Shapes and Chart as gallery menus, SmartArt before Chart.
- `attachRibbonOverflow(content, { launchers })` (`ribbon-overflow.ts`, `ribbon-launchers.ts`): see below.

Binding edits are small: one Font group (family and size moved into the Font group), caption and row hooks,
Drawing before Editing, the overflow hookup (React ref callback, Vue function ref, Angular
`[pptxRibbonOverflow]`, Svelte `use:ribbonOverflow`, Vanilla per pane) and the Design commands no longer
`compact`.

### Narrow windows

At 800px and 1280px, the Insert command row and tab strip fit across the viewer in all five demos.
Insert scales commands and collapses groups by priority. Each collapsed group opens beside its button.
Escape, a press outside the popup, or a direct command closes it. Opening a nested menu keeps the group open.
Home, Draw, Design, Video Format, Audio Format and SmartArt Format also collapse groups through `ribbon-overflow.ts`.

### Dialog launchers

Font, Paragraph and Drawing show the corner launcher glyph. The viewer has no modal Font or Paragraph
dialogs, so each opens the Properties pane and says so in its tooltip. Clipboard has no equivalent pane.

## Gap table

Severity: H = obvious at a glance, M = noticeable, L = detail.

### Home

| Gap vs PowerPoint                                                               | Sev | Status       | Notes / next step                                                                                                                                                                                                                                                       |
| ------------------------------------------------------------------------------- | --- | ------------ | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Single 28px row of icon buttons on muted pills; ribbon 82px                     | H   | Fixed        | Flat buttons, hover/pressed/focus states, 92px row                                                                                                                                                                                                                      |
| Paste small and icon-only                                                       | H   | Fixed        | Large Paste (no caret: Paste has no menu here)                                                                                                                                                                                                                          |
| Cut, Copy, Format Painter icon-only in a strip                                  | H   | Fixed        | Labelled three-row stack                                                                                                                                                                                                                                                |
| New Slide small split; Layout, Reset, Section small                             | H   | Fixed        | Large tiles; New Slide has the Office split (glyph over a menu strip)                                                                                                                                                                                                   |
| Font split into two groups with two captions                                    | H   | Fixed        | One group: family, size, grow, shrink, clear above B I U shadow strike spacing case highlight colour                                                                                                                                                                    |
| Font colour bar beside the glyph                                                | M   | Fixed        | Bar under the glyph                                                                                                                                                                                                                                                     |
| Paragraph one row                                                               | H   | Fixed        | Row 1 lists, indents, line spacing; row 2 alignment, direction, columns                                                                                                                                                                                                 |
| Paragraph: Text Direction, Align Text, Convert to SmartArt as a labelled column | M   | Partly fixed | Both exist as icons, as Text Direction does; the labelled column is not drawn                                                                                                                                                                                           |
| Editing before Drawing                                                          | M   | Fixed        | Drawing, then Editing (all five bindings)                                                                                                                                                                                                                               |
| Find, Replace, Select icon-only in a row                                        | M   | Fixed        | Labelled stack (Select now has a caption in all bindings)                                                                                                                                                                                                               |
| Drawing: inline Shapes gallery, scroll arrows, Quick Styles gallery             | H   | Partly       | Shapes and Quick Styles are large tiles that open menus. The Shapes menu is now the categorised PowerPoint gallery (Recently Used Shapes, nine categories, ScreenTips, real geometry thumbnails). Still missing: the inline tile strip with scroll arrows               |
| Shapes gallery categories, Recently Used Shapes, ScreenTips (Insert and Home)   | H   | Fixed        | `shape-gallery.ts` in `ooxml-ui/pptx`, fed by the core catalogue `shape-gallery-catalog.ts`; every preset the renderer draws appears once. Home lists the Freeform tools disabled (they are drawn from Insert)                                                          |
| Slide Templates button on Home                                                  | M   | Fixed        | PowerPoint has none: it is now the last entry of the New Slide menu (Home) and raises the same request                                                                                                                                                                  |
| Shape Fill, Outline, Effects as a stacked column with colour bar                | M   | Fixed        | Column of labelled rows; no colour bar under the glyph yet                                                                                                                                                                                                              |
| Group captions 9px, full-height separators                                      | M   | Fixed        | 11px captions, inset hairlines                                                                                                                                                                                                                                          |
| Dialog launchers                                                                | M   | Partly       | Font, Paragraph, Drawing open Properties; none for Clipboard (needs a clipboard pane)                                                                                                                                                                                   |
| Collapse to dropdowns when narrow, with Office priorities                       | H   | Partly       | Right-to-left collapse with popups. Office first shrinks large tiles to small ones and uses a per-group priority table                                                                                                                                                  |
| Home > Drawing > Arrange                                                        | L   | Updated      | Drawing contains order, group, size and position, alignment, rotation, flip and Selection Pane commands. Shape Format and Picture Format carry the contextual Arrange tools. Format Painter is in Clipboard. The context menu and keyboard expose Duplicate and Delete. |
| Rich ScreenTips (title, description, shortcut)                                  | M   | Not fixed    | Native `title` only; needs a shared ScreenTip component and copy                                                                                                                                                                                                        |
| Icon style (Fluent colour glyphs)                                               | M   | Not fixed    | Lucide outline glyphs with the accent colour; a style decision                                                                                                                                                                                                          |
| Light Office theme                                                              | L   | Not changed  | Themes are the viewer's own presets                                                                                                                                                                                                                                     |

### Insert

| Gap vs PowerPoint                                           | Sev | Status  | Notes / next step                                                                                                                                                                                                                                                                                                                                                              |
| ----------------------------------------------------------- | --- | ------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| Compact 24px rows                                           | H   | Fixed   | Large 66px tiles, chevron under dropdown commands                                                                                                                                                                                                                                                                                                                              |
| Shape and Chart pickers were native selects beside a button | H   | Fixed   | Shapes (8-column glyph grid) and Chart (list) galleries; a pick stages then inserts, as Office does                                                                                                                                                                                                                                                                            |
| Chart before SmartArt                                       | L   | Fixed   | SmartArt, then Chart                                                                                                                                                                                                                                                                                                                                                           |
| Missing groups: Slides (New Slide), Camera, Comments        | M   | Fixed   | Twelve groups in Office order. New Slide, Cameo and Comment are wired in all five bindings. Forms inserts a response link that can open in the slide show. Get Add-ins and My Add-ins open Office Add-ins. Admin Managed lists host entries, My Add-ins manages installed tabs and Store follows host configuration.                                                           |
| Media and file insertion                                    | M   | Partial | Screenshot, Screen Clipping, Photo Album, Reuse Slides, Icons, WordArt, Symbol and Zoom work from Insert. Local 3D Models and Office file objects carry fallback images. Screen Recording has a floating browser dock with Pause, Resume, Stop and Pin. Record Audio embeds up to ten minutes from the microphone as a WAV sound. The system-wide recording dock remains open. |
| Labels: Pictures, Link, Video and Audio                     | L   | Fixed   | Pictures, Table, Video and Audio open dropdowns like Office (This Device works; stock and online sources are disabled)                                                                                                                                                                                                                                                         |
| Freeform: Shape and Curve                                   | L   | Updated | Both Insert > Illustrations tools have visible localized labels and ScreenTips.                                                                                                                                                                                                                                                                                                |

Upload My Add-in accepts local task-pane XML manifests and unified JSON or ZIP files.
Confirmed installs stay in the editor session and appear in My Add-ins with execution
unavailable. My Add-ins can remove the local record.

### Draw

| Gap vs PowerPoint                              | Sev | Status | Notes / next step                                                                                                                                                                                       |
| ---------------------------------------------- | --- | ------ | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Tools were 28px icon buttons                   | H   | Fixed  | Tall icon-only tiles with an active highlight                                                                                                                                                           |
| Colour and width controls cramped              | M   | Fixed  | Colour swatch tile with chevron, width slider and presets beside the tools                                                                                                                              |
| Pen presets and Lasso                          | H   | Partly | Add Pen saves colour, width and type. Lasso selects top-level ink strokes for conversion or deletion. Action Pen activates Lasso. Office's preset tiles and additional Action Pen gestures remain open. |
| Ruler, Ink to Shape, Ink Replay                | M   | Partly | A keyboard-adjustable ruler snaps nearby strokes. Ink to Shape recognises rectangles, ellipses, triangles, lines and arrows. Replay supports play, pause and seek and uses InkML timing when available. |
| Ink to Math, Draw Undo/Redo group and Ink Help | M   | Partly | Ink to Math opens the equation editor with LaTeX from an opt-in host recognizer. Built-in recognition and the Draw Undo/Redo and Help groups remain open.                                               |

### Design

| Gap vs PowerPoint                                    | Sev | Status        | Notes / next step                                                                                                                                                                                |
| ---------------------------------------------------- | --- | ------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| Compact commands                                     | H   | Fixed         | Large Browse Themes, Edit Theme, Slide Size, Format Background                                                                                                                                   |
| Variants Colors and Fonts as bordered pills in a row | M   | Fixed         | Borderless small dropdowns stacked in a column                                                                                                                                                   |
| Inline theme gallery (thumbnails, scroll, more)      | H   | Partly        | Four inline tiles and the More dropdown over the ten built-in themes; a pick applies colours, fonts and name. No live preview on hover (the shared gallery has no hover event)                   |
| Variants gallery                                     | M   | Fixed         | Four variants computed from the theme colours (original, light and dark inverted, accents shifted by two and by four)                                                                            |
| Variants: Colors, Fonts, Effects, Background Styles  | M   | Fixed         | Colors, Fonts, Effects and Background Styles all apply (`theme-effects-gallery.ts`, `theme-backgrounds-gallery.ts`). They are sibling dropdowns beside the Variants gallery, not nested submenus |
| Designer                                             | M   | Not supported | Listed disabled: Design Ideas needs an online service the viewer does not have                                                                                                                   |

## Tests

- `e2e/pptx/ribbon-parity-home-insert.spec.ts` (all five bindings): group order and captions per tab, large and
  small command structure, two-row Font and Paragraph, 11px captions, Insert galleries, Draw tiles,
  Design stacking. Home runs at 1920px because the Home groups collapse below that.
- Unit: `ribbon-overflow.test.ts`, group, command and Home view tests in `src/ui/src/pptx`, plus each
  binding's Insert and Font tests.
- Updated specs that encoded the old look: `editor-first-screen-parity`, `ribbon-compact-layout`,
  `ribbon-insert-migration`, `insert-chart-bar-category-labels`, `ribbon-home-migration` and
  `ribbon-control-effects` (viewport).

## Gotchas for the next pass

- The shared `ribbon-command` must not have instance fields named like its attributes (`label`): React 19
  assigns `element.label = ...` when the property exists and silently breaks the element.
- The viewer's baseline `button { min-height: 24px }` outranks 22px rows in Svelte; the Home rules repeat
  `[data-pptx-chrome]` on the content hook to win.
- React and Angular read shared UI from its built `dist`: rebuild
  (`bun run --cwd src/ui build`, `bun run --filter pptx-angular-viewer build`), then restart
  the Angular demo after clearing `demos/pptx/demo-angular/node_modules/.vite`.
- Collapse is opt-in per group id prefix; extend `COLLAPSING_GROUPS` when the other tabs get their pass, and
  update `ribbon-compact-layout` for Transitions.
