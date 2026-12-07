---
title: Apply a new model to the open document in place
product: word
date: 2026-12-07
---

`<docx-editor>` has a new method, `applyDocumentModel(model)`, for hosts that compute a new
document from the one on screen, such as a form beside the editor that fills a content control
template again on every keystroke. Where assigning `documentModel` rebuilds the editor, this
changes only the blocks that differ: the selection, the scroll position, the page shown, the zoom
and the user's undo history stay, locked controls are filled, and the edit is reported through
`document-change` and `dirty-change` as any other.

Learn more: [Applying a model in place](../../../docx/api.md#apply-document-model)
