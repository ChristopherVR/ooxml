---
title: The selection in the positions the automation tools take
product: word
date: 2026-12-10
---

A host that offers its own commands on the user's selection, such as inserting a merge field where
the caret is or wrapping the selected words in a content control, can now hand that selection
straight to the Word automation tools. `getSelectionRange()` on `<docx-editor>` gives each end as a
paragraph id, a run index and an offset in that run's text, counted as the tools count them in the
file the editor saves, and the new `selection-change` event (`onSelectionChange` in the bindings)
reports the same value each time the selection moves.

Learn more: [the element API](../../../docx/api.md)
