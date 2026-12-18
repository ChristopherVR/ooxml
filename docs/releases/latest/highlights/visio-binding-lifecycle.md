---
title: Visio bindings report saves and permission, and theme one viewer
product: visio
date: 2026-12-18
---

Every Visio binding now reports two new events: `dirty-change` when a drawing gains unsaved
changes or is saved again, and `mode-change` when it turns editable or read-only (permission, a
collaboration `viewer` role, a read-only cloud file or a legacy drawing). Each fires once per
change, so a Save button or a read-only banner no longer has to watch every edit. React, Vue,
Svelte and Solid take them through `events`, Vue also emits them, and Angular has `dirtyChange`
and `modeChange` outputs.

New `theme` (`light`, `dark` or `auto`) and `themeColors` properties theme one viewer without
touching the page or the drawing. The building blocks gain `toolbarProps.actions`, which says for
every action whether it can run and, when not, why (`read-only`, `no-selection`, `not-ready` and
so on) as a code your app can translate. The vanilla package adds `createVisioViewer`, a controller
object with the handle, `getState()`, `subscribe()`, `on()`, setters and an idempotent `destroy()`.

Every binding also offers the standard lifecycle callbacks the Word, Excel and PowerPoint bindings
use: `onReady`, `onLoad`, `onError`, `onDirtyChange`, `onModeChange`, `onZoomChange` and
`onSelectionChange` (Vue `@ready` with its kebab events, Angular `(ready)` with its outputs).
Angular gains `<visio-viewer-signals>`, the same viewer written with signal inputs and outputs,
beside the existing component, Svelte gains the runes helper `useVisioViewerState`, and the Solid
component runs on the shared binding kit. Existing templates and handles keep working.

Learn more: [Visio framework bindings](../../../visio/bindings.md)
