---
title: Excel editor lifecycle in every framework
product: excel
date: 2026-12-17
---

The Excel editor now tells a host when a file has finished opening (`onLoad`, with the workbook,
its name and sheet count), when Editing / Viewing changes (`onModeChange`) and when the zoom
changes (`onZoomChange`), in React, Vue, Angular, Svelte, Solid, plain JavaScript and on the
`<xlsx-editor>` element itself. The handle gained `undo()`, `redo()`, `canUndo()`, `canRedo()`,
`getZoom()`, `setZoom()`, `getMode()`, `setMode()` and `getActiveSheet()`, so toolbar buttons
outside the editor can drive it.

Building blocks report why an action cannot run now: `availability` gives a code such as
`read-only`, `protected` or `nothing-to-undo` for each action, the library toolbar writes it as
`data-reason` on a disabled control, and `runBlockAction` returns `{ ok, code }`. Each framework
guide now documents every prop, event and handle member.

Every framework can also follow the editor's state reactively: React and Vue have
`useSpreadsheetEditorState`, Solid `createSpreadsheetEditorState`, Svelte the component's
`editorState`, and both Angular components a `state()` signal. Angular adds
`<spreadsheet-editor-signals>`, written with signal inputs, outputs and a `model()` for
`[(readOnly)]`, and Svelte's building blocks gain a runes form, `useViewerBuildingBlocks`.

**Upgrading:** in Solid, the handle from `editorRef` now throws "not mounted" when it is called
after the editor has unmounted, instead of acting on a destroyed editor. In Angular and Vue, `error` on the editor now carries
the editor's own error, the same one as `workbookError`, not a DOM event that bubbled up.

Learn more: [React guide](../../../xlsx/frameworks/react.md)
