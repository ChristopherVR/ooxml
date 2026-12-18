---
title: Drive the Word editor from your own code
product: word
date: 2026-12-17
---

Every Word binding (React, Vue, Angular, Svelte, Solid, vanilla JavaScript and the `<docx-editor>`
element itself) now hands you the same handle for pages, zoom, history and mode: `goToPage`,
`getPageCount`, `setZoom`, `zoomIn`, `undo`, `redo`, `canUndo`, `getSelection`, `setMode('view')`,
`setView('draft')` and more. Three new events tell you when to read them again:
`document-load` once a document is shown and ready, `zoom-change` and `mode-change` (editing mode
and document view). Each framework spells them its own way (`onDocumentLoad`, `@zoom-change`,
`(modeChange)`, `onmodechange`).

The building blocks now keep `dirty`, `selection` and `collaboration` as native reactive values,
and add an `actions` object whose `availability` says which of Undo, Redo, zoom, page navigation,
Save and Download can run now, so your own buttons enable and disable themselves.

One accessor per framework follows the whole editor state (dirty, mode, view, zoom, page, history,
selection and sharing) and changes only when a value does: `useWordEditorState` in React and Vue,
`createWordEditorState` in Solid and vanilla JavaScript, the Angular component's `state` signal and,
in Svelte, the `getState()` store or the runes in `docx-svelte-viewer/runes`. Every binding also
takes the callbacks the other products share: `onReady` once after mount, `onLoad` and `onError`.

**Upgrading:** in Solid, the handle from `editorRef` now throws "not mounted" when it is called
after the editor has unmounted, instead of acting on a destroyed editor.

Learn more: [The imperative handle](../../../docx/bindings.md#the-imperative-handle) and
[Reactive state](../../../docx/bindings.md#reactive-state)
