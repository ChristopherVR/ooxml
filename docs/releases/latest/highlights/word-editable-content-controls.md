---
title: Show where a reader can type in a template
product: word
date: 2026-12-10
---

A host that fills a template's content controls and lets the reader type in some of them can now
show which ones. With the new `highlightEditableControls` option, Print Layout shades the
text of every content control in the body whose content can be edited (no lock, or locked against
deletion only), and leaves the content-locked ones, and anything inside them, unshaded. The shading
follows edits, relayout, scrolling and `applyDocumentModel`, lets clicks through, is hidden while
the editor is read-only or restricted to reading or comments, and takes its colour from `--dve-editable-control`.

Learn more: [the element API](../../../docx/api.md)
